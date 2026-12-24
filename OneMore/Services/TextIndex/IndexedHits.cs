//************************************************************************************************
// Copyright © 2026 Steven M Cohn. All Rights Reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.TextIndex
{
	using River.OneMoreAddIn.Commands;
	using System;
	using System.Collections.Generic;
	using System.Diagnostics;
	using System.Text.RegularExpressions;
	using System.Threading;
	using System.Threading.Tasks;
	using System.Web;


	/// <summary>
	/// Where a load of the text index has got to, so the user can follow it while it runs.
	/// </summary>
	internal sealed class IndexLoadStatus
	{
		/// <summary>Gets whether the list of indexed pages has been read and the paragraphs
		/// are being tested.</summary>
		public bool Ready { get; set; }

		/// <summary>Gets how many pages the index holds.</summary>
		public int Pages { get; set; }

		/// <summary>Gets how many paragraphs have been tested so far.</summary>
		public long Tested { get; set; }

		/// <summary>Gets how many paragraphs matched so far.</summary>
		public long Matched { get; set; }

		/// <summary>Gets how many seconds the load has taken so far.</summary>
		public double Seconds { get; set; }
	}


	/// <summary>
	/// The answer of the text index to one search, for the pages whose index entries are current.
	/// A page that was changed since it was indexed, or was never indexed, is not answered here
	/// and must be read from OneNote.
	/// </summary>
	/// <remarks>
	/// The index only narrows what is tested; every paragraph it returns is tested with the same
	/// regular expression the live search uses, so what is found is what a scan would find.
	/// </remarks>
	internal sealed class IndexedHits
	{
		private static readonly IList<SearchHit> NoHits = Array.Empty<SearchHit>();

		// what was indexed, by the OneNote page ID the page had when it was indexed
		private readonly Dictionary<string, (long Key, string Modified)> pages =
			new Dictionary<string, (long, string)>(StringComparer.Ordinal);

		private readonly Dictionary<long, List<SearchHit>> hits = new Dictionary<long, List<SearchHit>>();


		private IndexedHits()
		{
		}


		/// <summary>
		/// Gets how many pages have an index entry, current or not.
		/// </summary>
		public int Pages => pages.Count;


		/// <summary>
		/// Gets how many paragraphs matched.
		/// </summary>
		public int Paragraphs { get; private set; }


		/// <summary>
		/// Asks the index for a search, if there is one. The background indexing service does not
		/// have to be on: an index built once, by the service or by a deliberate rebuild, can be
		/// searched whenever its file is on the disk.
		/// </summary>
		/// <param name="builder">Translates the query for the index</param>
		/// <param name="query">The text the user entered</param>
		/// <param name="finder">The expression that tests each paragraph, from the same builder</param>
		/// <param name="token">Cancels the search</param>
		/// <param name="includeOcr">True to include the text recognized in images</param>
		/// <param name="indexOnly">True to accept the answer as the whole answer, without reading
		/// pages the index does not know; the caller decides what a page the index cannot answer
		/// is worth</param>
		/// <param name="onStatus">Optional. Called now and then with how far the load has got,
		/// so the user can be told what is happening while a large index is read</param>
		/// <returns>The answer, or null if there is no index to ask and every page must be read</returns>
		public static Task<IndexedHits> Load(
			TextMatchBuilder builder, string query, Regex finder, CancellationToken token,
			bool includeOcr = false, bool indexOnly = false,
			Func<IndexLoadStatus, bool> onStatus = null)
		{
			return Task.Run(() =>
			{
				try
				{
					// the file, not the service: an index that exists can be searched
					if (!IndexProvider.IsAvailable || !IndexProvider.CatalogExists())
					{
						return null;
					}

					using var provider = new IndexProvider();
					return Load(
						provider, builder.BuildIndexQuery(query), finder, token, includeOcr, indexOnly, onStatus);
				}
				catch (OperationCanceledException)
				{
					throw;
				}
				catch (Exception exc)
				{
					// not being able to use the index is never a reason for a search to fail
					Logger.Current.WriteLine("error using the text index, searching pages instead", exc);
					return null;
				}
			}, token);
		}


		/// <summary>
		/// Asks an index for a search.
		/// </summary>
		/// <param name="provider">The index</param>
		/// <param name="match">An FTS5 expression that finds a superset of the paragraphs that
		/// match, or null if every paragraph must be tested</param>
		/// <param name="finder">The expression that tests each paragraph</param>
		/// <param name="token">Cancels the search</param>
		/// <param name="includeOcr">True to include the text recognized in images</param>
		/// <param name="indexOnly">True to mark the answer as the whole answer</param>
		/// <param name="onStatus">Optional, told how far the load has got</param>
		internal static IndexedHits Load(
			IndexProvider provider, string match, Regex finder, CancellationToken token,
			bool includeOcr = false, bool indexOnly = false,
			Func<IndexLoadStatus, bool> onStatus = null)
		{
			return Load(provider, match, finder.IsMatch, token, includeOcr, indexOnly, onStatus);
		}


		/// <summary>
		/// Asks the index for a prefilter built by the caller from an FTS5 expression, if there is
		/// one. Unlike the query-text overload, nothing is parsed so the caller can look up a
		/// literal phrase or word list. The background indexing service does not have to be on.
		/// </summary>
		/// <param name="match">An FTS5 expression that finds a superset of the paragraphs that
		/// match</param>
		/// <param name="test">Tests the raw text of each paragraph the index returns</param>
		/// <param name="token">Cancels the search</param>
		/// <returns>The answer, or null if there is no index to ask and every page must be read</returns>
		public static Task<IndexedHits> Load(
			string match, Func<string, bool> test, CancellationToken token)
		{
			return Task.Run(() =>
			{
				try
				{
					// the file, not the service: an index that exists can be searched
					if (match is null || !IndexProvider.IsAvailable || !IndexProvider.CatalogExists())
					{
						return null;
					}

					using var provider = new IndexProvider();
					return Load(provider, match, test, token);
				}
				catch (OperationCanceledException)
				{
					throw;
				}
				catch (Exception exc)
				{
					Logger.Current.WriteLine("error using the text index, reading pages instead", exc);
					return null;
				}
			}, token);
		}


		internal static IndexedHits Load(
			IndexProvider provider, string match, Func<string, bool> test, CancellationToken token,
			bool includeOcr = false, bool indexOnly = false,
			Func<IndexLoadStatus, bool> onStatus = null)
		{
			var result = new IndexedHits { IndexOnly = indexOnly };

			foreach (var stamp in provider.ReadStamps())
			{
				result.pages[stamp.Value.PageID] = (stamp.Key, stamp.Value.Modified);
			}

			// a full scan, as for a regular expression or a query of only short terms, has no
			// match expression to look up; every paragraph is a candidate and is tested
			var clock = Stopwatch.StartNew();
			var status = new IndexLoadStatus
			{
				Ready = true,
				Pages = result.pages.Count
			};

			// the first report says the page list is ready and how many pages there are; later
			// ones say how far the paragraphs have been read, at most about twice a second so
			// that reporting itself stays cheap
			Report();
			var nextReport = clock.Elapsed.Add(TimeSpan.FromMilliseconds(500));

			foreach (var paragraph in provider.Query(match, includeOcr))
			{
				token.ThrowIfCancellationRequested();

				status.Tested++;

				if (!test(paragraph.Text))
				{
					ContinueReporting();
					continue;
				}

				status.Matched++;

				if (!result.hits.TryGetValue(paragraph.PageKey, out var list))
				{
					list = new List<SearchHit>();
					result.hits.Add(paragraph.PageKey, list);
				}

				var isImage = paragraph.Kind == ParagraphKind.Image;

				list.Add(new SearchHit
				{
					// decoded for display, as the live search does; the match was on the raw text.
					// Text recognized in an image is plain text and has no markup to decode.
					PlainText = isImage ? paragraph.Text : HttpUtility.HtmlDecode(paragraph.Text),
					ObjectId = paragraph.ObjectID,
					IsImageText = isImage
				});

				result.Paragraphs++;
				ContinueReporting();
			}

			status.Seconds = clock.Elapsed.TotalSeconds;
			Report();
			return result;


			void ContinueReporting()
			{
				if (clock.Elapsed >= nextReport)
				{
					status.Seconds = clock.Elapsed.TotalSeconds;
					Report();
					nextReport = clock.Elapsed.Add(TimeSpan.FromMilliseconds(500));
				}
			}

			// the caller may return false to say the load should stop; it surfaces as the same
			// cancellation the token would raise, so the search unwinds one way
			void Report()
			{
				if (onStatus is not null && !onStatus(status))
				{
					throw new OperationCanceledException(token);
				}
			}
		}


		/// <summary>
		/// Gets whether this answer was asked for as the whole answer, so that a page it cannot
		/// answer is skipped rather than read from OneNote.
		/// </summary>
		public bool IndexOnly { get; private set; }


		/// <summary>
		/// Gets what the index found on a page, if its entry is current.
		/// </summary>
		/// <param name="pageID">The OneNote page ID of the page now</param>
		/// <param name="modified">When OneNote says the page was last modified</param>
		/// <param name="found">The paragraphs found, none if nothing on the page matched</param>
		/// <returns>True if the index knows the page as it is now; false if it was changed or never
		/// indexed, in which case the page must be read</returns>
		public bool TryGet(string pageID, string modified, out IList<SearchHit> found)
		{
			found = NoHits;

			if (pageID is null || modified is null ||
				!pages.TryGetValue(pageID, out var entry) ||
				!string.Equals(entry.Modified, modified, StringComparison.Ordinal))
			{
				return false;
			}

			if (hits.TryGetValue(entry.Key, out var list))
			{
				found = list;
			}

			return true;
		}
	}
}
