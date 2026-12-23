//************************************************************************************************
// Copyright © 2026 Steven M Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Identity
{
	using System;
	using System.Collections.Generic;
	using System.Diagnostics;
	using System.Linq;
	using System.Threading;
	using System.Threading.Tasks;
	using System.Xml.Linq;


	/// <summary>
	/// The part of OneNote the identity pass reads, so the pass can be tested with fixtures.
	/// </summary>
	internal interface IHierarchySource
	{
		/// <summary>Gets the list of open notebooks, or null if OneNote cannot be read.</summary>
		Task<XElement> GetNotebooks();

		/// <summary>Gets one notebook with its sections and pages, or null if it cannot be read.</summary>
		Task<XElement> GetNotebookPages(string notebookID);

		/// <summary>
		/// Gets the page GUID of a hyperlink to the page, or null if it cannot be read. This is a call
		/// to OneNote per page, but it loads no content and changes nothing.
		/// </summary>
		Task<string> GetPageGuid(string pageID);
	}


	/// <summary>
	/// Reads the hierarchy from OneNote.
	/// </summary>
	internal sealed class OneNoteHierarchySource : IHierarchySource, IAsyncDisposable
	{
		private readonly OneNote one = new OneNote();


		public Task<XElement> GetNotebooks()
		{
			return one.GetNotebooks();
		}


		public Task<XElement> GetNotebookPages(string notebookID)
		{
			return one.GetNotebook(notebookID, OneNote.Scope.Pages);
		}


		public Task<string> GetPageGuid(string pageID)
		{
			return Task.FromResult(LinkGuids.PageGuid(one.GetHyperlink(pageID, string.Empty)));
		}


		public async ValueTask DisposeAsync()
		{
			await one.DisposeAsync();
		}
	}


	/// <summary>
	/// Remembers the pages whose hyperlink GUID could not be read, so that the backfill does not
	/// spend its budget on them every pass. A page is skipped for a growing number of passes after
	/// each failure, and is given up on for the session after <see cref="MaxAttempts"/>. Lives as long
	/// as the stage, because every pass is a new <see cref="IdentityPass"/>.
	/// </summary>
	internal sealed class GuidRetryLedger
	{
		public const int MaxAttempts = 5;
		private const int MaxSkip = 64;

		private readonly Dictionary<long, (string PageID, int Attempts, int RetryAt)> failures = new();
		private int pass;


		/// <summary>Gets the number of pages being skipped or given up on.</summary>
		public int Count => failures.Count;


		/// <summary>Starts a pass; call once per pass before asking about any page.</summary>
		public void NextPass()
		{
			pass++;
		}


		/// <summary>Gets whether the page should not be tried again yet.</summary>
		public bool ShouldSkip(long pageKey, string pageID)
		{
			if (!failures.TryGetValue(pageKey, out var entry))
			{
				return false;
			}

			// OneNote gave the page a new ID, so it deserves a fresh try
			if (entry.PageID != pageID)
			{
				failures.Remove(pageKey);
				return false;
			}

			return entry.Attempts >= MaxAttempts || pass < entry.RetryAt;
		}


		public void Failed(long pageKey, string pageID)
		{
			var attempts = failures.TryGetValue(pageKey, out var entry) && entry.PageID == pageID
				? entry.Attempts + 1
				: 1;

			var skip = Math.Min(1 << attempts, MaxSkip);
			failures[pageKey] = (pageID, attempts, pass + skip);
		}


		public void Succeeded(long pageKey)
		{
			failures.Remove(pageKey);
		}
	}


	/// <summary>
	/// Reads the hierarchy of every open notebook, without loading any page, and reconciles
	/// the pages found with the stored identities. This is the one place that keeps the identity
	/// catalog current; everything else asks it what a page is now.
	/// </summary>
	internal sealed class IdentityPass : Loggable
	{
		/// <summary>
		/// How long a page may be missing before it is considered deleted. A notebook that was
		/// closed or has not finished reopening is missing its pages for a while, and they must
		/// keep their identities when they return.
		/// </summary>
		public static readonly TimeSpan MissingGrace = TimeSpan.FromHours(6);

		/// <summary>
		/// How long one pass may spend reading the GUIDs of pages that have none yet. Reading one
		/// costs about 14 ms, so a catalog of two thousand pages fills in over a few dozen passes
		/// without anyone noticing.
		/// </summary>
		public static readonly TimeSpan BackfillBudget = TimeSpan.FromMilliseconds(1500);

		/// <summary>
		/// How long one pass may spend reading the GUIDs of pages that might be matched by them.
		/// Generous, because a page that is not matched is given a new identity, and then everything
		/// recorded against its old one is lost.
		/// </summary>
		public static readonly TimeSpan RescueBudget = TimeSpan.FromSeconds(10);

		/// <summary>
		/// The pause between two GetHyperlink reads. Every read is a COM call onto OneNote's UI
		/// thread; without a pause, a burst of them queues in front of OneNote's own input
		/// processing, which shows up as the OneNote window stuttering or the ribbon lagging
		/// while a pass runs.
		/// </summary>
		public static readonly TimeSpan GuidReadPacing = TimeSpan.FromMilliseconds(50);

		private readonly PageIdentityProvider provider;
		private readonly IHierarchySource source;
		private readonly GuidRetryLedger ledger;
		private readonly Dictionary<string, CachedNotebook> cache;


		// internal because the add-in holds one between passes (startup pass and any
		// future on-demand pass); the constructor signature is the only place the type
		// escapes this class
		internal sealed class CachedNotebook
		{
			public string Modified;   // lastModifiedTime from the notebook listing
			public XElement Hierarchy;
		}


		/// <param name="ledger">Optional. Remembers pages whose GUID could not be read across
		/// passes; a caller that runs more than one pass should keep one and pass it every time.</param>
		/// <param name="cache">Optional. Remembers each notebook's hierarchy between passes so a
		/// pass does not re-read the full hierarchy of a notebook whose lastModifiedTime has not
		/// changed. A caller that runs more than one pass should keep one and pass it every time;
		/// re-reading every page of every notebook on every pass floods OneNote's UI thread with
		/// COM calls, which is what makes OneNote itself stutter while a pass runs.</param>
		public IdentityPass(
			PageIdentityProvider provider,
			IHierarchySource source,
			GuidRetryLedger ledger = null,
			Dictionary<string, CachedNotebook> cache = null)
		{
			this.provider = provider;
			this.source = source;
			this.ledger = ledger ?? new GuidRetryLedger();
			this.cache = cache ?? new Dictionary<string, CachedNotebook>();
		}


		/// <summary>
		/// Reads every open notebook and brings the identity catalog up to date.
		/// </summary>
		/// <param name="token">Optional token to cancel the pass between notebooks</param>
		/// <param name="fillGuids">True to also spend up to the backfill budget reading the hyperlink
		/// GUIDs of pages that have none. A caller that is waiting for the result, such as a search,
		/// passes false so the pass stays short; reading the GUIDs a page needs in order to be matched
		/// is never skipped.</param>
		/// <returns>What was found, or null if OneNote could not be read, in which case the
		/// catalog is left alone.</returns>
		public async Task<IdentitySnapshot> Run(CancellationToken token = default, bool fillGuids = true)
		{
			var clock = Stopwatch.StartNew();
			var phase = Stopwatch.StartNew();
			ledger.NextPass();

			var root = await source.GetNotebooks();
			if (root is null)
			{
				logger.WriteLine("error identity pass could not list notebooks");
				return null;
			}

			var listMs = phase.ElapsedMilliseconds;
			phase.Restart();

			var ns = root.Name.Namespace;
			var skipped = new List<string>();
			var notebooks = new List<IdentityNotebook>();

			// the ids listed this pass, used to drop closed notebooks from the cache
			var listedIds = new HashSet<string>();

			foreach (var listing in root.Elements(ns + "Notebook"))
			{
				token.ThrowIfCancellationRequested();

				var id = listing.Attribute("ID")?.Value;
				if (id is not null)
				{
					listedIds.Add(id);
				}

				// a notebook whose lastModifiedTime is unchanged since the last pass cannot
				// have different pages, so reuse the hierarchy read then instead of pushing
				// another whole-notebook GetHierarchy through OneNote's UI thread
				var modified = listing.Attribute("lastModifiedTime")?.Value;
				if (id is not null &&
					cache.TryGetValue(id, out var cached) &&
					cached.Modified is not null &&
					cached.Modified == modified &&
					cached.Hierarchy is not null)
				{
					notebooks.Add(IdentityGatherer.Gather(listing, cached.Hierarchy, skipped));
					continue;
				}

				var hierarchy = await source.GetNotebookPages(id);
				if (hierarchy is null)
				{
					logger.WriteLine(
						$"error identity pass could not read notebook \"{listing.Attribute("name")?.Value}\"");
				}

				if (id is not null)
				{
					cache[id] = new CachedNotebook { Modified = modified, Hierarchy = hierarchy };
				}

				notebooks.Add(IdentityGatherer.Gather(listing, hierarchy, skipped));
			}

			// forget closed notebooks; a reopened one is re-read because its listing (and likely
			// its lastModifiedTime) is different
			if (cache.Count > 0)
			{
				var stale = cache.Keys.Where(k => !listedIds.Contains(k)).ToList();
				foreach (var key in stale)
				{
					cache.Remove(key);
				}
			}

			// only notebooks that could be read are fully represented; for the others, not
			// being able to see pages is not evidence they are gone
			var listed = notebooks.Where(n => n.Listed).ToList();
			var pages = listed.SelectMany(n => n.Pages).ToList();

			var keys = listed.Select(n => n.Key).Distinct().ToList();
			var refs = pages.Select(p => p.Ref).ToList();

			var readMs = phase.ElapsedMilliseconds;
			phase.Restart();

			// a page that no stored identity matches may still be one whose name, section and
			// creation time were all changed; its hyperlink GUID can tell. Read those before the
			// write lock is taken, so a slow call to OneNote never holds up the database
			var rescue = provider.FindPagesNeedingGuid(keys, refs, skipped);
			var findMs = phase.ElapsedMilliseconds;
			phase.Restart();

			var read = rescue.Count > 0 ? await ReadGuids(rescue, token) : 0;
			var rescueMs = phase.ElapsedMilliseconds;
			phase.Restart();

			var resolutions = provider.Reconcile(keys, refs, skipped);
			var reconcileMs = phase.ElapsedMilliseconds;
			phase.Restart();

			for (var i = 0; i < pages.Count; i++)
			{
				pages[i].Resolution = resolutions[i];
				pages[i].PageGuid = pages[i].Ref.PageGuid ?? resolutions[i].Row?.PageGuid;
			}

			var backfill = new BackfillResult();
			if (fillGuids)
			{
				backfill = await BackfillGuids(pages, token);
				read += backfill.Found;
			}

			var backfillMs = phase.ElapsedMilliseconds;
			phase.Restart();

			var purged = provider.PurgeMissing(MissingGrace);
			var purgeMs = phase.ElapsedMilliseconds;

			clock.Stop();

			var pending = pages.Count(p => p.PageGuid is null);
			var snapshot = new IdentitySnapshot(
				notebooks, skipped, purged, clock.Elapsed, pending);

			var moved = pages.Count(p => p.Resolution.Kind != ResolutionKind.Known &&
				p.Resolution.Kind != ResolutionKind.SameLocation && p.Resolution.Kind != ResolutionKind.New);

			if (moved > 0 || purged.Count > 0 || read > 0 || backfill.Calls > 0 || logger.IsDebug)
			{
				logger.WriteLine(
					$"identity pass {pages.Count} pages in {listed.Count} of {notebooks.Count} notebooks, " +
					$"{moved} moved or renamed, {purged.Count} purged, {skipped.Count} sections skipped, " +
					$"{read} GUIDs read, {pending} pending, in {clock.ElapsedMilliseconds}ms");

			}

			// every pass, so a quiet pass can be compared with a busy one
			logger.Verbose(
				$"identity pass phases: list {listMs}ms, read {readMs}ms, find {findMs}ms, " +
				$"rescue {rescueMs}ms, reconcile {reconcileMs}ms, " +
				$"backfill {backfillMs}ms ({backfill.Calls} calls, {backfill.Failed} failed, " +
				$"{backfill.Skipped} skipped, {ledger.Count} remembered), purge {purgeMs}ms, " +
				$"{pages.Count} pages in {listed.Count} notebooks");

			return snapshot;
		}


		// reads the GUIDs of pages the matcher needs them for, within a time budget
		private async Task<int> ReadGuids(IReadOnlyList<PageRef> refs, CancellationToken token)
		{
			var clock = Stopwatch.StartNew();
			var count = 0;

			foreach (var page in refs)
			{
				token.ThrowIfCancellationRequested();

				if (clock.Elapsed > RescueBudget)
				{
					logger.WriteLine(
						$"identity pass ran out of time reading page GUIDs, {refs.Count - count} not read");

					break;
				}

				page.PageGuid = await source.GetPageGuid(page.PageID);
				count++;

				// each GetHyperlink is a COM call marshaled to OneNote's UI thread; a short
				// pause after each lets OneNote pump its own messages (ribbon clicks, tab
				// switches, repaints) instead of falling behind a burst of reads
				await Task.Delay(GuidReadPacing, token);
			}

			return count;
		}


		private struct BackfillResult
		{
			public int Found;
			public int Calls;
			public int Failed;
			public int Skipped;
		}


		// fills in the GUIDs of pages that have none, a few at a time, and records them; a page
		// that cannot be read is remembered so it does not use the budget every pass
		private async Task<BackfillResult> BackfillGuids(IReadOnlyList<IdentityPage> pages, CancellationToken token)
		{
			var clock = Stopwatch.StartNew();
			var found = new List<(long PageKey, string PageGuid)>();
			var result = new BackfillResult();

			foreach (var page in pages)
			{
				if (page.PageGuid is not null || page.PageKey == 0)
				{
					continue;
				}

				token.ThrowIfCancellationRequested();

				if (ledger.ShouldSkip(page.PageKey, page.Ref.PageID))
				{
					result.Skipped++;
					continue;
				}

				if (clock.Elapsed > BackfillBudget)
				{
					break;
				}

				result.Calls++;
				var guid = await source.GetPageGuid(page.Ref.PageID);

				// same pacing as ReadGuids: give OneNote's UI thread a beat between COM calls
				await Task.Delay(GuidReadPacing, token);

				if (guid is not null)
				{
					page.PageGuid = guid;
					found.Add((page.PageKey, guid));
					ledger.Succeeded(page.PageKey);
				}
				else
				{
					result.Failed++;
					ledger.Failed(page.PageKey, page.Ref.PageID);
				}
			}

			provider.WritePageGuids(found);
			result.Found = found.Count;
			return result;
		}
	}
}