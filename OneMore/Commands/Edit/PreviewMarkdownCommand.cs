//************************************************************************************************
// Copyright © 2024 Steven M Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Commands
{
	using River.OneMoreAddIn.Models;
	using River.OneMoreAddIn.Settings;
	using River.OneMoreAddIn.Styles;
	using River.OneMoreAddIn.UI;
	using System.Collections.Generic;
	using System.IO;
	using System.Text.RegularExpressions;
	using System.Threading.Tasks;
	using System.Xml.Linq;
	using Resx = Properties.Resources;


	/// <summary>
	/// Preview the selected markdown text in a separate window.
	/// </summary>
	internal class PreviewMarkdownCommand : Command
	{
		// HKLM key registered by the Edge WebView2 Evergreen runtime installer; matches
		// the check in ImportWebCommand
		private const string ClientKey =
			@"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";


		public PreviewMarkdownCommand()
		{
		}


		public override async Task Execute(params object[] args)
		{
			// WebView2 preview is not available without the Edge WebView2 runtime, which
			// is not installed (and no longer distributed) on Windows 7; show a clear
			// message instead of an empty window that closes immediately
			var key = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(ClientKey);
			if (key is null)
			{
				ShowError(Resx.PreviewMarkdownCommand_WebViewUnavailable);
				return;
			}
			key.Dispose();

			using var one = new OneNote(out var page, out var ns);
			var bounds = one.GetCurrentMainWindowBounds();

			var range = new SelectionRange(page);
			range.GetSelection();

			var editor = new PageEditor(page)
			{
				AllContent = (range.Scope != SelectionScope.Range)
			};

			var paragraphs = new List<XElement>();
			PageNamespace.Set(ns);

			// collect all outlines on page, in document-order
			foreach (var outline in page.BodyOutlines)
			{
				var content = editor.ExtractSelectedContent(outline);
				if (content != null)
				{
					if (paragraphs.Count >= 1)
					{
						// insert horizontal line in between outlines
						paragraphs.Add(new Paragraph(string.Empty));
						paragraphs.Add(new Paragraph("---"));
						paragraphs.Add(new Paragraph(string.Empty));
					}

					paragraphs.AddRange(content.Elements(ns + "OE"));
				}
			}

			var reader = new PageReader(page)
			{
				// configure to read for markdown
				IndentationPrefix = "\n",
				Indentation = ">",
				ColumnDivider = "|",
				ParagraphDivider = "<br>",
				TableSides = "|"
			};

			var text = reader.ReadTextFrom(paragraphs, range.Scope != SelectionScope.Range);

			// solves the ``` end of code block being on a new line, which markdown doesn't like;
			// also strips trailing <br> when selection ends at the fence (ReadTextFrom strips EOL)
			text = Regex.Replace(text, @"<br>([\n\r]+|$)", "$1");

			logger.Verbose("preview raw text:");
			logger.Verbose(text);

			var title = editor.AllContent
				? $"<p style=\"font-family:{StyleBase.DefaultFontFamily};font-size:20pt\">{page.Title}</p>"
				: string.Empty;

			var markdownSettings = new SettingsProvider().GetCollection(nameof(MarkdownSheet));
			var gfmLineBreaks = markdownSettings.Get("gfmLineBreaks", false);
			var singleSpacing = markdownSettings.Get("singleSpacing", false);
			var blankBeforeHeadings = markdownSettings.Get("blankBeforeHeadings", false);

			var filepath = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
			var body = title + OneMoreDig.ConvertMarkdownToHtml(
				filepath, text, gfmLineBreaks, singleSpacing, blankBeforeHeadings);

			filepath = Path.Combine(
				Path.GetDirectoryName(filepath),
				Path.GetFileNameWithoutExtension(filepath)) + ".htm";

			logger.WriteLine($"markdown preview saved to {filepath}");
			File.WriteAllText(filepath, $"<html><body>{body}</body></html>");

			await SingleThreaded.Invoke(() =>
			{
				// WebView2 needs a message pump so host in its own invisible worker dialog
				using var form = new WebViewDialog(new System.Uri(filepath))
				{
					Width = bounds.Width / 2 + 100,
					Height = bounds.Height - 200,
					Left = bounds.Left + (bounds.Width / 2) - 80,
					Top = bounds.Top + 100,
					TopMost = true,

					Text = Resx.PreviewMarkdownCommand_Title
				};

				form.ShowDialog(owner);
			});
		}
	}
}
