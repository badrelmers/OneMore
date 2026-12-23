//************************************************************************************************
// Copyright © 2026 Steven M Cohn. All Rights Reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Settings
{
	using River.OneMoreAddIn.Commands;
	using River.OneMoreAddIn.TextIndex;
	using River.OneMoreAddIn.UI;
	using System;
	using System.Collections.Generic;
	using System.Diagnostics;
	using System.Linq;
	using System.Threading.Tasks;
	using System.Windows.Forms;
	using Resx = Properties.Resources;


	/// <summary>
	/// The options of the text index that makes the Search command fast.
	/// </summary>
	internal partial class IndexSheet : SheetBase
	{
		private const double Megabyte = 1024d * 1024d;

		// pages to build before the time remaining is estimated
		private const int EstimateAfter = 3;

		private readonly bool available;
		private bool hasIndex;


		public IndexSheet(SettingsProvider provider) : base(provider)
		{
			InitializeComponent();

			Name = nameof(IndexSheet);
			Title = Resx.IndexSheet_Title;

			if (NeedsLocalizing())
			{
				Localize(new string[]
				{
					"introBox",
					"enabledBox",
					"allBox",
					"selectLink",
					"buildLink",
					"buildNote",
					"deleteLink"
				});
			}

			var settings = provider.GetCollection(Name);

			// what the installer was told if the user has not chosen in Settings
			enabledBox.Checked = settings.Get("enabled", IndexConsumer.InstalledDefault());
			allBox.Checked = settings.Get("all", IndexConsumer.InstalledDefault());

			available = IndexProvider.IsAvailable;
			if (!available)
			{
				// the index needs a component that could not be loaded in this installation
				enabledBox.Checked = false;
				enabledBox.Enabled = false;
				statusLabel.Text = Resx.IndexSheet_unavailable;
			}
			else
			{
				// the catalog's statistics — which on a large index mean a full dbstat scan —
				// are read on the thread pool once the sheet is on screen, so opening the
				// sheet never freezes the settings dialog
				statusLabel.Text = Resx.IndexSheet_statusReading;
				Loaded += (s, e) => RefreshStatus();
			}

			UpdateControls();
		}


		private void UpdateControls()
		{
			var enabled = available && enabledBox.Checked;

			allBox.Enabled = enabled;
			selectLink.Enabled = enabled && !allBox.Checked;

			// a deliberate build works with the service off too: it runs once now, on the
			// spot, instead of a little at a time in the background (the _badr sheet has its
			// own rebuild button that does the same)
			buildLink.Enabled = available;

			// only when the index is off; while it is on, the next background pass would just
			// start building it again
			deleteLink.Enabled = available && !enabledBox.Checked && hasIndex;
		}


		// says what the index holds, if anything has been indexed. The reading runs on the
		// thread pool — on a large catalog the size statistics are a full dbstat scan, which
		// would freeze the settings dialog for minutes if it ran on the UI thread — and the
		// label is updated when it is done. Toggling the check boxes schedules a refresh the
		// same way, coalescing behind refreshPending so rapid toggles read the catalog once.
		private void RefreshStatus()
		{
			if (refreshPending)
			{
				return;
			}

			refreshPending = true;
			statusLabel.Text = Resx.IndexSheet_statusReading;

			var all = allBox.Checked;

			_ = Task.Run(() =>
			{
				string text = null;
				bool haveIndex = false;

				try
				{
					haveIndex = IndexProvider.CatalogExists();
					if (haveIndex)
					{
						using var index = new IndexProvider();

						// what the index is for is the notebooks that are chosen, as the check
						// boxes show them now, even if their pages are not yet gone from the index
						var chosen = new HashSet<string>(index.ReadNotebooks()
							.Where(n => n.Included)
							.Select(n => n.NotebookKey));

						var stats = index.ReadStatistics(key => all || chosen.Contains(key));

						if (stats.TotalPages > 0)
						{
							text = string.Format(
								Resx.IndexSheet_statusOf,
								stats.Pages, Math.Max(stats.TotalPages, stats.Pages),
								stats.Paragraphs, stats.Bytes / Megabyte);
						}
						else if (stats.Pages > 0)
						{
							text = string.Format(
								Resx.IndexSheet_status,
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
					// the dialog closed while the catalog was being read; nothing to update
					return;
				}

				BeginInvoke(new MethodInvoker(() =>
				{
					refreshPending = false;
					hasIndex = haveIndex;

					// enabledBox/allBox may have been toggled while the catalog was being
					// read; refresh the links against the state now on screen
					UpdateControls();
					statusLabel.Text = text ?? Resx.IndexSheet_statusNone;
				}));
			});
		}


		private bool refreshPending;


		private void ToggleEnabled(object sender, EventArgs e)
		{
			UpdateControls();

			// what counts as indexed depends on whether every notebook is chosen
			if (available)
			{
				RefreshStatus();
			}
		}


		private void SelectNotebooks(object sender, LinkLabelLinkClickedEventArgs e)
		{
			using var dialog = new NotebooksDialog(forIndex: true);
			if (dialog.ShowDialog(this) == DialogResult.OK)
			{
				RefreshStatus();
			}
		}


		private void DeleteIndex(object sender, LinkLabelLinkClickedEventArgs e)
		{
			if (!available || enabledBox.Checked)
			{
				return;
			}

			if (MoreMessageBox.ShowQuestion(this, Resx.IndexSheet_deleteConfirm) != DialogResult.Yes)
			{
				return;
			}

			// The setting that is saved is what the background indexing goes by. Save the choice
			// now, so that cancelling the dialog does not leave indexing on to refill the index.
			CollectSettings();

			var pages = 0;
			var cursor = Cursor;
			Cursor = Cursors.WaitCursor;

			try
			{
				// a pass already in progress is not working through pages while this runs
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
			UpdateControls();

			MoreMessageBox.Show(this, string.Format(Resx.IndexSheet_deleteDone, pages));
		}


		private void BuildNow(object sender, LinkLabelLinkClickedEventArgs e)
		{
			// available is enough: the build is a deliberate one-shot and does not need the
			// background service to be on
			if (!available)
			{
				return;
			}

			// the check box is what the user sees, even if OK has not been clicked yet
			var all = allBox.Checked;
			IndexBuildResult result = null;
			Exception error = null;
			var maximum = 0;
			var clock = new Stopwatch();
			var lastShown = TimeSpan.Zero;

			using (var progress = new ProgressDialog())
			{
				progress.SetMessage(Resx.IndexSheet_buildMessage);
				progress.SetHint(Resx.IndexSheet_buildHint);

				progress.ShowDialogWithCancel(async (dialog, token) =>
				{
					try
					{
						result = await IndexBuilder.Build((done, expected) =>
						{
							if (expected != maximum)
							{
								maximum = expected;
								dialog.SetMaximum(Math.Max(expected, 1));
							}

							if (!clock.IsRunning)
							{
								clock.Start();
							}

							// the estimate needs a few pages to average, and is refreshed about once
							// a second so that it does not flicker
							var elapsed = clock.Elapsed;
							if (done >= EstimateAfter && expected > done
								&& elapsed - lastShown >= TimeSpan.FromSeconds(1))
							{
								lastShown = elapsed;
								var remaining = TimeSpan.FromTicks(
									elapsed.Ticks / done * (expected - done));

								dialog.SetMessage(string.Format(
									Resx.IndexSheet_buildEta, done, expected, FormatRemaining(remaining)));
							}
							else if (done < EstimateAfter)
							{
								dialog.SetMessage(
									string.Format(Resx.IndexSheet_buildProgress, done, expected));
							}

							dialog.Increment();
						},
						token, all);

						return true;
					}
					catch (OperationCanceledException)
					{
						return false;
					}
					catch (Exception exc)
					{
						error = exc;
						return false;
					}
				}, cancelable: true);
			}

			RefreshStatus();

			if (error is not null)
			{
				logger.WriteLine("error building the text index", error);
				MoreMessageBox.ShowError(this, error.Message);
			}
			else if (result is not null && result.Failed)
			{
				MoreMessageBox.ShowError(this, Resx.IndexSheet_buildFailed);
			}
			else if (result is not null)
			{
				MoreMessageBox.Show(this, result.Cancelled
					? string.Format(Resx.IndexSheet_buildCancelled, result.Indexed)
					: string.Format(Resx.IndexSheet_buildDone, result.Indexed));
			}
		}


		internal static string FormatRemaining(TimeSpan remaining)
		{
			if (remaining < TimeSpan.FromMinutes(1))
			{
				return Resx.IndexSheet_etaLessMinute;
			}

			if (remaining < TimeSpan.FromHours(1))
			{
				return string.Format(Resx.IndexSheet_etaMinutes, Math.Ceiling(remaining.TotalMinutes));
			}

			var minutes = (int)Math.Round(remaining.TotalMinutes);
			return string.Format(Resx.IndexSheet_etaHours, minutes / 60, minutes % 60);
		}


		public override bool CollectSettings()
		{
			var settings = provider.GetCollection(Name);

			// neither requires a restart; the pipeline reads them again every cycle
			// The choice is only kept when it differs from what the installer set up, so that the
			// installer's default is still followed otherwise. Nothing is changed when indexing
			// cannot be used here, as the box was forced off.
			var save = false;
			if (available)
			{
				save = enabledBox.Checked == IndexConsumer.InstalledDefault()
					? settings.Remove("enabled")
					: settings.Add("enabled", enabledBox.Checked);
			}

			// kept only when it differs from the installer's default, as "enabled" is
			if (available)
			{
				save = allBox.Checked == IndexConsumer.InstalledDefault()
					? settings.Remove("all") || save
					: settings.Add("all", allBox.Checked) || save;
			}

			if (save)
			{
				provider.SetCollection(settings);
			}

			return false;
		}
	}
}
