//************************************************************************************************
// Copyright © 2021 Steven M Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Commands
{
	using Microsoft.Win32;
	using River.OneMoreAddIn.Models;
	using River.OneMoreAddIn.Settings;
	using System;
	using System.Collections.Generic;
	using System.IO;
	using System.Linq;
	using System.Threading.Tasks;
	using Windows.UI.Notifications;
	using Resx = Properties.Resources;


	internal class ReminderService : Loggable
	{
		private static string logoFile;

		// reminders whose paragraph was not found on the page, remembered for the session so
		// their pages are not re-read every scan; the key is the page ID and the value is the
		// page's lastModifiedTime when it was found broken. The scan skips the page read while
		// the time is unchanged; any edit on the page changes the time, and the reminder is
		// re-tested once more.
		private readonly Dictionary<string, string> broken = new();


		public void Startup()
		{
			// the five-minute scan is the heaviest recurring work OneMore does by default:
			// every tick reads the full hierarchy of every open notebook (one GetHierarchy at
			// page scope, serviced on OneNote's UI thread) plus one page read per reminder
			// candidate. On large notebooks that shows up as OneNote stuttering while the scan
			// runs. The scan is therefore off by default in this build; a user who relies on
			// reminder notifications can turn it on in Settings (General or _badr sheet). The
			// Reminders menu and its commands keep working either way - only the automatic
			// scan stops.
			var settings = new SettingsProvider().GetCollection("GeneralSheet");
			if (settings.Get("disableReminderService", true))
			{
				logger.WriteLine("Startup: reminder service is disabled");
				return;
			}

			logger.WriteLine("Startup: starting reminder service");

			ServiceLoop.Start(
				nameof(ReminderService), logger, () => RemindScheduler.SleepyTime, _ => Scan());
		}


		private async Task Scan()
		{
			await using var one = new OneNote();
			var hierarchy = await one.SearchMeta(string.Empty, MetaNames.Reminder);
			if (hierarchy == null)
			{
				// may need to restart OneNote
				return;
			}

			var ns = hierarchy.GetNamespaceOfPrefix(OneNote.Prefix);

			var metas = hierarchy.Descendants(ns + "Meta").Where(e =>
				e.Attribute("name").Value == MetaNames.Reminder &&
				e.Attribute("content").Value.Length > 0);

			if (!metas.Any())
			{
				return;
			}

			// the hierarchy dump each scan carries every page's lastModifiedTime; drop the
			// skip of any broken reminder whose page was edited since it was flagged, so the
			// reminder is re-tested after a real change
			var times = new Dictionary<string, string>();
			foreach (var meta in metas)
			{
				if (meta.Parent.Attribute("ID")?.Value is string pid &&
					meta.Parent.Attribute("lastModifiedTime")?.Value is string modified)
				{
					times[pid] = modified;
				}
			}

			foreach (var pageID in broken.Keys.ToList())
			{
				if (times.TryGetValue(pageID, out var modified) && modified != broken[pageID])
				{
					broken.Remove(pageID);
				}
			}

			var serializer = new ReminderSerializer();
			foreach (var meta in metas)
			{
				var reminders = serializer.DecodeContent(meta.Attribute("content").Value);
				var pageID = meta.Parent.Attribute("ID").Value;
				foreach (var reminder in reminders)
				{
					if (reminder.Silent)
					{
						continue;
					}

					if (reminder.Snooze != SnoozeRange.None &&
						DateTime.UtcNow.CompareTo(reminder.SnoozeTime) < 0)
					{
						continue;
					}

					if (RemindScheduler.WaitingOn(reminder))
					{
						continue;
					}

					// a reminder already known to be broken (its paragraph was not on the
					// page) is skipped until its page is edited, which the loop above detects
					// by a changed lastModifiedTime
					if (broken.ContainsKey(pageID))
					{
						continue;
					}

					await Test(reminder, pageID, one);
				}
			}
		}


		private async Task Test(Reminder reminder, string pageID, OneNote one)
		{
			// is it not started but after the planned start date?
			if (reminder.Status == ReminderStatus.NotStarted ||
				reminder.Status == ReminderStatus.Waiting)
			{
				if (DateTime.UtcNow.CompareTo(reminder.Start) > 0 &&
					await ReminderIsValid(reminder, pageID, one))
				{
					Send(
						string.Format(
							Resx.Reminder_PastStart,
							reminder.Start.ToShortFriendlyString(),
							reminder.Due.ToShortFriendlyString(),
							reminder.Subject
							),
						$"{pageID};{reminder.ObjectId}"
						);

					RemindScheduler.ScheduleNotification(reminder, false);
				}
			}
			// is it not completed but after the planned due date?
			else if (reminder.Status == ReminderStatus.InProgress)
			{
				if (DateTime.UtcNow.CompareTo(reminder.Due) > 0 &&
					await ReminderIsValid(reminder, pageID, one))
				{
					Send(
						string.Format(
							Resx.Reminder_PastDue,
							reminder.Due.ToShortFriendlyString(),
							reminder.Subject
							),
						$"{pageID};{reminder.ObjectId}"
						);

					RemindScheduler.ScheduleNotification(reminder, true);
				}
			}
		}


		// if the user deletes the paragraph containing a reminder, its anchor Meta is
		// deleted along with it, so this verifies that the paragraph still exists
		private async Task<bool> ReminderIsValid(Reminder reminder, string pageID, OneNote one)
		{
			var page = await one.GetPage(pageID, OneNote.PageDetail.Basic);
			if (page == null)
			{
				// must be an error?
				logger.WriteLine($"reminder page not found {pageID}");
				return false;
			}

			var hadAnchor = !string.IsNullOrEmpty(reminder.AnchorId);
			var oe = new ReminderLocator(one, page, null).Locate(reminder);

			if (oe != null)
			{
				if (!hadAnchor && !string.IsNullOrEmpty(reminder.AnchorId))
				{
					// legacy pre-anchor record just migrated in place; persist it
					new ReminderSerializer().StoreReminder(page, reminder);
					await one.Update(page);
				}

				// reminder is valid, keep it!
				return true;
			}

			// the anchor travels with the paragraph's own Meta, so a page moved to another
			// section (which changes pageID and native object IDs) self-heals on the next
			// scan once the reminder has been migrated to the anchor scheme. What remains
			// unresolved (documented as a known limitation, out of scope here) is the
			// same-page concurrent-edit race: two machines editing the same page's reminder
			// Meta blob before sync completes can still produce a OneNote page-conflict copy.
			// Either way we don't want to silently delete the reminder, only flag it here.

			logger.WriteLine($"reminder paragraph not found, flagging as broken \"{reminder.Subject}\"");

			// remember the broken reminder with the page's lastModifiedTime, so the scan
			// skips it (no page read) until the page is edited; the edit changes the time,
			// which re-tests the reminder below
			broken[pageID] = page.Root.Attribute("lastModifiedTime")?.Value ?? string.Empty;

			return false;
		}


		private bool warned;
		private void Send(string message, string args)
		{
			// this is for debugging; if SilentReminders value exists then only log
			using var key = Registry.ClassesRoot.OpenSubKey(@"River.OneMoreAddIn", false);
			if (key is not null && (string)key.GetValue("SilentReminders") == "true")
			{
				if (!warned)
				{
					logger.WriteLine("HKCR::River.OneMoreAddin SilentReminders is set to true");
					warned = true;
				}

				logger.WriteLine($"Toast: {message}");
				return;
			}

			// toast notifications require the Windows.UI.Notifications WinRT APIs, which
			// exist only on Windows 8 and later; on Windows 7 the type load itself fails
			// when the using-method is JIT-compiled, so the actual toast code is pushed
			// into a separate method (ShowToast) that is never reached on Windows 7, and
			// the reminder is logged instead
			if (Environment.OSVersion.Version.Major < 6 ||
				(Environment.OSVersion.Version.Major == 6 && Environment.OSVersion.Version.Minor < 2))
			{
				logger.WriteLine($"toast unavailable on this OS: {message}");
				ShowBalloonTip(message, args);
				return;
			}

			ShowToast(message, args);
		}


		private void ShowToast(string message, string args)
		{
			/*
			<toast launch="onemore://RemindCommand/{pageid};{objectid}" activationType="protocol">
			  <visual>
				<binding template="ToastImageAndText01">
				  <image id="1" src="C:\Users\steve\AppData\Local\Temp\ylgs0dca.wry" />
				  <text id="1">Task is past its start date of Nov 1, 2021 9:05 AM, "Now is the time". Click here to navigate to this task</text>
				</binding>
			  </visual>
			</toast>
			*/

			// get a toast XML template
			var doc = ToastNotificationManager
				.GetTemplateContent(ToastTemplateType.ToastImageAndText01);

			// fill in the text elements
			var texts = doc.GetElementsByTagName("text");
			texts[0].AppendChild(doc.CreateTextNode(message));

			// fill the image...
			if (logoFile == null || !File.Exists(logoFile))
			{
				logoFile = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
				Resx.Logo.Save(logoFile);
			}

			// this should work with a pack:// resource but I can't figure out the URI!
			var images = doc.GetElementsByTagName("image");
			images[0].Attributes.GetNamedItem("src").NodeValue = logoFile;

			// launch arguments; setting protocol is key to making this work with onemore://
			// and not having to register a Start Menu application with an AppID
			doc.DocumentElement.SetAttribute("launch", $"onemore://RemindCommand/{args}");
			doc.DocumentElement.SetAttribute("activationType", "protocol");

			//logger.WriteLine(System.Xml.Linq.XElement.Parse(doc.DocumentElement.GetXml()));

			// send the notification
			ToastNotificationManager
				.CreateToastNotifier(Resx.Reminder_ToastTitle)
				.Show(new ToastNotification(doc));
		}


		// Windows 7 fallback for reminders; the OS has no WinRT so no toast is possible.
		// The reminder is logged so it is still recorded and not silently swallowed
		private void ShowBalloonTip(string message, string args)
		{
			logger.WriteLine($"reminder balloon: {message} ({args})");
		}
	}
}
