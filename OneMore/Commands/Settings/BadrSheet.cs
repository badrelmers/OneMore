//************************************************************************************************
// Copyright © 2026 Steven M. Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Settings
{
	using River.OneMoreAddIn.TextIndex;
	using River.OneMoreAddIn.UI;
	using System;
	using System.Diagnostics;
	using System.Linq;
	using System.Threading;
	using System.Threading.Tasks;
	using System.Windows.Forms;


	/// <summary>
	/// A single place for the win7-fixes build's performance switches. Every checkbox here
	/// reads and writes the same setting its own sheet uses, so the two views can never
	/// disagree; this sheet only adds the convenience of having them all in one place, all
	/// off by default, plus the manual tools for the search index: rebuild it now, over every
	/// notebook or a chosen few, see what it holds, and delete it.
	/// </summary>
	internal partial class BadrSheet : SheetBase
	{
		private const double Megabyte = 1024d * 1024d;

		private CancellationTokenSource rebuildSource;
		private bool statusPending;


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
			allBox.Checked = index.Get("all", IndexConsumer.InstalledDefault());

			var backup = provider.GetCollection("BackupSheet");
			disableBackupBox.Checked = !backup.Get("enabled", false);

			// the index tools work the same whether the service is on or off; they only need
			// the SQLite piece that could not be loaded in a broken installation
			var available = IndexProvider.IsAvailable;
			rebuildButton.Enabled = available;
			deleteLink.Enabled = available;
			allBox.Enabled = available;
			selectLink.Enabled = available && !allBox.Checked;
			selectLink.Text = "Select the notebooks to index";

			// what the index holds is read on the thread pool: on a large catalog the size
			// statistics are a full dbstat scan, which would freeze the settings dialog
			if (available)
			{
				Loaded += (s, e) => RefreshStatus();
			}
			else
			{
				statusLabel.Text =
					"The search index needs a component that could not be loaded in this " +
					"installation, so it cannot be used.";
			}

			UpdateTools();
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
			// the navigation service reads its switch once when it starts, so a change here is
			// the one thing on this sheet that needs OneNote to be restarted
			var restart = navigator.Add("disabled", disableNavigationBox.Checked);
			updated = restart || updated;

			var index = provider.GetCollection("IndexSheet");
			if (disableIndexBox.Checked == IndexConsumer.InstalledDefault())
			{
				updated = index.Remove("enabled") || updated;
			}
			else
			{
				updated = index.Add("enabled", !disableIndexBox.Checked) || updated;
			}

			// the notebook scope is the same setting the Search index sheet saves; kept only
			// when it differs from what the installer set up, as that sheet does. Neither the
			// switch nor the scope needs a restart: the index stage reads both again every
			// cycle, so an unchecked "all" with a specific notebook chosen takes effect the
			// next time the stage runs, and a rebuild reads the choice directly
			if (allBox.Checked == IndexConsumer.InstalledDefault())
			{
				updated = index.Remove("all") || updated;
			}
			else
			{
				updated = index.Add("all", allBox.Checked) || updated;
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

			return restart;
		}


		// - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		// Index tools

		private void UpdateTools()
		{
			selectLink.Enabled = IndexProvider.IsAvailable && !allBox.Checked;
		}


		private void ToggleAllNotebooks(object sender, EventArgs e)
		{
			UpdateTools();
		}


		private void SelectNotebooks(object sender, LinkLabelLinkClickedEventArgs e)
		{
			// the same picker the Search index sheet uses; it writes the notebook choices
			// to the index itself, so there is nothing to collect here
			using var dialog = new NotebooksDialog(forIndex: true);
			dialog.ShowDialog(this);
		}


		// says what the index holds, if anything; read on the thread pool and shown when done,
		// the pattern the Search index sheet uses
		private void RefreshStatus()
		{
			if (statusPending)
			{
				return;
			}

			statusPending = true;
			statusLabel.Text = "Reading the index file, please wait...";

			var all = allBox.Checked;

			_ = Task.Run(() =>
			{
				string text = null;

				try
				{
					if (IndexProvider.CatalogExists())
					{
						using var index = new IndexProvider();

						var chosen = new System.Collections.Generic.HashSet<string>(
							index.ReadNotebooks()
								.Where(n => n.Included)
								.Select(n => n.NotebookKey));

						var stats = index.ReadStatistics(key => all || chosen.Contains(key));

						if (stats.TotalPages > 0)
						{
							text = string.Format(
								"{0:N0} of {1:N0} pages ({2:N0} paragraphs) are indexed, using {3:N1} MB",
								stats.Pages, Math.Max(stats.TotalPages, stats.Pages),
								stats.Paragraphs, stats.Bytes / Megabyte);
						}
						else if (stats.Pages > 0)
						{
							text = string.Format(
								"{0:N0} pages and {1:N0} paragraphs are indexed, using {2:N1} MB",
								stats.Pages, stats.Paragraphs, stats.Bytes / Megabyte);
						}
					}
				}
				catch (Exception exc)
				{
					logger.WriteLine("error reading the text index status", exc);
				}

				if (IsDisposed || !IsHandleCreated)
				{
					return;
				}

				BeginInvoke(new MethodInvoker(() =>
				{
					statusPending = false;
					statusLabel.Text = text ?? "No pages are indexed yet";
				}));
			});
		}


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

			// the scope the rebuild covers: every notebook, or only those chosen in the
			// picker, exactly as the Search index sheet's build does
			var indexAll = allBox.Checked;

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
					result = await IndexBuilder.Build((done, expected) =>
					{
						// progress comes in on the pool thread; marshal to the UI thread
						if (statusLabel.InvokeRequired)
						{
							statusLabel.BeginInvoke(new Action(() =>
								statusLabel.Text =
									$"Indexing... {done} of {expected} pages"));
						}
					}, token, indexAll);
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

					// what the index holds has changed; show the new numbers
					RefreshStatus();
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


		private void DeleteIndex(object sender, LinkLabelLinkClickedEventArgs e)
		{
			if (!IndexProvider.IsAvailable)
			{
				return;
			}

			if (MoreMessageBox.ShowQuestion(this,
				"Delete everything that has been indexed? The file is emptied and the space " +
				"given back; your pages are not changed. Search will read your notebooks " +
				"directly until you rebuild the index.") != DialogResult.Yes)
			{
				return;
			}

			var pages = 0;
			var cursor = Cursor;
			Cursor = Cursors.WaitCursor;

			try
			{
				// a background pass already in progress is not working through pages while
				// this runs
				using (IndexConsumer.SuspendBackground())
				using (var index = new IndexProvider())
				{
					pages = index.Clear();
				}
			}
			catch (Exception exc)
			{
				logger.WriteLine("error deleting the text index", exc);
				Cursor = cursor;
				MoreMessageBox.ShowError(this, exc.Message);
				return;
			}

			Cursor = cursor;

			RefreshStatus();

			MoreMessageBox.Show(this, $"The index was deleted. {pages:N0} pages were removed.");
		}


		// a UserControl has no FormClosed; Dispose runs when the settings dialog closes,
		// and that is the place to not leave a build running behind a closed sheet
		protected override void Dispose(bool disposing)
		{
			if (disposing)
			{
				// a rebuild still running is cancelled; its task observes the token and ends
				rebuildSource?.Cancel();
				rebuildSource?.Dispose();
				rebuildSource = null;

				// the designer's container, as every designer file disposes it
				components?.Dispose();
			}

			base.Dispose(disposing);
		}
	}
}
