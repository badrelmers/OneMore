//************************************************************************************************
// Copyright © 2026 Steven M Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Settings
{
	using River.OneMoreAddIn.Services.TextIndex;
	using System;
	using System.Diagnostics;
	using System.Threading;
	using System.Threading.Tasks;
	using System.Windows.Forms;


	/// <summary>
	/// A single place for the win7-fixes build's performance switches. Every checkbox here
	/// reads and writes the same setting its own sheet uses, so the two views can never
	/// disagree; this sheet only adds the convenience of having them all in one place, all
	/// off by default, plus the manual rebuild of the search index.
	/// </summary>
	internal partial class BadrSheet : SheetBase
	{
		private CancellationTokenSource rebuildSource;


		public BadrSheet(SettingsProvider provider) : base(provider)
		{
			InitializeComponent();

			Name = "BadrSheet";
			Title = "_badr";

			// no NeedsLocalizing: this sheet exists for one user's build and is English only

			var general = provider.GetCollection("GeneralSheet");
			disableStartupScanBox.Checked = general.Get("disableStartupScan", true);
			disableRemindersBox.Checked = general.Get("disableReminderService", true);

			var hashtags = provider.GetCollection("HashtagSheet");
			disableHashtagsBox.Checked = hashtags.Get("disabled", true);

			var navigator = provider.GetCollection("NavigatorSheet");
			disableNavigationBox.Checked = navigator.Get("disabled", true);

			var index = provider.GetCollection("IndexSheet");
			// same default logic as IndexSheet: the installer may have turned indexing on
			disableIndexBox.Checked =
				!index.Get("enabled", IndexConsumer.InstalledDefault());

			var backup = provider.GetCollection("BackupSheet");
			disableBackupBox.Checked = !backup.Get("enabled", false);
		}


		public override bool CollectSettings()
		{
			var general = provider.GetCollection("GeneralSheet");
			var updated =
				general.Add("disableStartupScan", disableStartupScanBox.Checked) ||
				general.Add("disableReminderService", disableRemindersBox.Checked);

			var hashtags = provider.GetCollection("HashtagSheet");
			updated = hashtags.Add("disabled", disableHashtagsBox.Checked) || updated;

			var navigator = provider.GetCollection("NavigatorSheet");
			updated = navigator.Add("disabled", disableNavigationBox.Checked) || updated;

			var index = provider.GetCollection("IndexSheet");
			if (disableIndexBox.Checked == IndexConsumer.InstalledDefault())
			{
				updated = index.Remove("enabled") || updated;
			}
			else
			{
				updated = index.Add("enabled", !disableIndexBox.Checked) || updated;
			}

			var backup = provider.GetCollection("BackupSheet");
			updated = disableBackupBox.Checked
				? backup.Remove("enabled") || updated
				: backup.Add("enabled", true) || updated;

			if (updated)
			{
				provider.SetCollection(general);
				provider.SetCollection(hashtags);
				provider.SetCollection(navigator);
				provider.SetCollection(index);
				provider.SetCollection(backup);
			}

			// the switches are read once at startup (service loops) or per cycle (pipeline),
			// so most take effect the next time OneNote starts
			return updated;
		}


		// - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		private void RebuildIndex(object sender, EventArgs e)
		{
			if (rebuildSource is not null)
			{
				// a rebuild is already running; this click cancels it
				rebuildButton.Text = "Cancelling...";
				rebuildSource.Cancel();
				return;
			}

			rebuildButton.Text = "Cancel rebuild";
			statusLabel.Text = "Reading notebooks, indexing changed pages...";
			statusLabel.Visible = true;

			var clock = Stopwatch.StartNew();
			rebuildSource = new CancellationTokenSource();
			var token = rebuildSource.Token;

			// the whole build runs on the thread pool: IndexBuilder reads the hierarchy and
			// every changed page through COM, which would freeze this dialog if it ran on
			// the UI thread; the sheet only receives progress through the synchronization
			// context
			Task.Run(async () =>
			{
				IndexBuildResult result = null;
				Exception error = null;
				try
				{
					// indexAll: false - a manual refresh indexes what changed since the last
					// run, exactly what the background consumer would have done
					result = await IndexBuilder.Build((done, expected) =>
					{
						// progress comes in on the pool thread; marshal to the UI thread
						if (statusLabel.InvokeRequired)
						{
							statusLabel.BeginInvoke(new Action(() =>
								statusLabel.Text =
									$"Indexing... {done} of {expected} pages"));
						}
					}, token, indexAll: false);
				}
				catch (OperationCanceledException)
				{
					// reported below as cancelled
				}
				catch (Exception exc)
				{
					error = exc;
				}

				clock.Stop();

				void Done()
				{
					if (error is not null)
					{
						statusLabel.Text = $"Rebuild failed: {error.Message}";
					}
					else if (result?.Failed == true)
					{
						statusLabel.Text = "Rebuild failed: OneNote could not be read.";
					}
					else if (result is not null)
					{
						var what = result.Cancelled ? "cancelled after" : "finished:";
						statusLabel.Text =
							$"Rebuild {what} {result.Indexed} pages indexed in " +
							$"{clock.Elapsed.TotalSeconds:0.0}s.";
					}
					else
					{
						statusLabel.Text = "Rebuild cancelled.";
					}

					rebuildSource.Dispose();
					rebuildSource = null;
					rebuildButton.Text = "Rebuild search index now";
				}

					if (statusLabel.IsDisposed)
					{
						return;
					}

					if (statusLabel.InvokeRequired)
					{
						statusLabel.BeginInvoke(new Action(Done));
					}
					else
					{
						Done();
					}
				});
		}


		// a UserControl has no FormClosed; Dispose runs when the settings dialog closes,
		// and that is the place to not leave a build running behind a closed sheet
		protected override void Dispose(bool disposing)
		{
			if (disposing)
			{
				rebuildSource?.Cancel();
				rebuildSource?.Dispose();
				rebuildSource = null;
			}

			base.Dispose(disposing);
		}
	}
}
