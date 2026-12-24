//************************************************************************************************
// Copyright © 2026 Steven M. Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Commands.Favorites
{
	using System;
	using System.Collections.Generic;
	using System.IO;
	using System.Linq;
	using System.Xml.Linq;
	using Resx = Properties.Resources;

	/// <summary>
	/// A plain-XML copy of the favorites, kept in its own file beside the database rather than
	/// as tables inside it, so that losing OneMore.db — a deleted or corrupted file takes every
	/// catalog in it, favorites and text index alike — does not take the favorites with it.
	/// The database remains the single source of truth: every change made through
	/// <see cref="FavoritesProvider"/> writes through to the mirror, and the mirror is read
	/// only when the database has just been created empty, to restore what it holds. The ids
	/// in the mirror are those of the database at write time and are not reused when it is
	/// restored; the restore writes folders first and then the favorites with their new
	/// folder ids, skipping any target the database already has.
	/// </summary>
	internal sealed class FavoritesMirror : Loggable
	{
		private static readonly object padlock = new object();

		private readonly string path;


		public FavoritesMirror()
		{
			path = Path.Combine(PathHelper.GetLocalAppDataPath(), Resx.FavoritesMirrorFilename);
		}


		/// <summary>
		/// Test-only constructor allowing the mirror path to be overridden.
		/// </summary>
		internal FavoritesMirror(string path)
		{
			this.path = path;
		}


		/// <summary>
		/// Gets whether the mirror file exists.
		/// </summary>
		public bool Exists => File.Exists(path);


		/// <summary>
		/// Writes the full collection to the mirror, replacing what is there. The write is
		/// atomic — to a temp file first — so that a crash mid-write can never leave a
		/// half-written mirror behind, and is skipped when nothing would change.
		/// </summary>
		/// <param name="collection">The folders and favorites to write</param>
		public void Write(FavoritesCollection collection)
		{
			if (collection is null)
			{
				return;
			}

			var root = new XElement("favorites");

			foreach (var folder in collection.Folders)
			{
				root.Add(new XElement("folder",
					new XAttribute("id", folder.FolderID),
					new XAttribute("name", folder.Name ?? string.Empty)));
			}

			foreach (var favorite in collection.Folders.SelectMany(f => f.Items)
				.Concat(collection.Items))
			{
				root.Add(FavoriteElement(favorite));
			}

			try
			{
				lock (padlock)
				{
					var folder = Path.GetDirectoryName(path);
					if (!string.IsNullOrEmpty(folder))
					{
						Directory.CreateDirectory(folder);
					}

					var temp = path + ".tmp";
					root.Save(temp, SaveOptions.DisableFormatting);
					File.Copy(temp, path, overwrite: true);
					File.Delete(temp);
				}
			}
			catch (Exception exc)
			{
				logger.WriteLine("error writing the favorites mirror", exc);
			}
		}


		/// <summary>
		/// Reads the collection held by the mirror, or null when there is no mirror or it
		/// cannot be read. A favorite that is missing a required attribute is skipped rather
		/// than failing the whole file.
		/// </summary>
		public FavoritesCollection Read()
		{
			if (!File.Exists(path))
			{
				return null;
			}

			try
			{
				var root = XElement.Load(path, LoadOptions.None);
				var collection = new FavoritesCollection();

				var folders = new Dictionary<int, FavoritesFolder>();
				foreach (var element in root.Elements("folder"))
				{
					var id = (int?)element.Attribute("id");
					var name = (string)element.Attribute("name");
					if (id is null || name is null)
					{
						continue;
					}

					var folder = new FavoritesFolder { FolderID = id.Value, Name = name };
					collection.Folders.Add(folder);
					folders[folder.FolderID] = folder;
				}

				foreach (var element in root.Elements("favorite"))
				{
					var favorite = ReadFavorite(element);
					if (favorite is null)
					{
						continue;
					}

					if (favorite.FolderID != 0 && folders.TryGetValue(favorite.FolderID, out var folder))
					{
						folder.Items.Add(favorite);
					}
					else
					{
						favorite.FolderID = 0;
						collection.Items.Add(favorite);
					}
				}

				return collection;
			}
			catch (Exception exc)
			{
				logger.WriteLine("error reading the favorites mirror", exc);
				return null;
			}
		}


		/// <summary>
		/// Deletes the mirror. Called when the user deliberately drops the favorites schema, so
		/// that starting over is not undone by the next restore.
		/// </summary>
		public void Delete()
		{
			try
			{
				lock (padlock)
				{
					if (File.Exists(path))
					{
						File.Delete(path);
					}
				}
			}
			catch (Exception exc)
			{
				logger.WriteLine("error deleting the favorites mirror", exc);
			}
		}


		private static XElement FavoriteElement(Favorite favorite)
		{
			// nullable columns are written as empty attributes so the element shape is fixed
			return new XElement("favorite",
				new XAttribute("id", favorite.ID),
				new XAttribute("folder", favorite.FolderID),
				new XAttribute("name", favorite.Name ?? string.Empty),
				new XAttribute("alias", favorite.Alias ?? string.Empty),
				new XAttribute("location", favorite.Location ?? string.Empty),
				new XAttribute("uri", favorite.Uri ?? string.Empty),
				new XAttribute("notebookID", favorite.NotebookID ?? string.Empty),
				new XAttribute("sectionID", favorite.SectionID ?? string.Empty),
				new XAttribute("pageID", favorite.PageID ?? string.Empty),
				new XAttribute("kind", favorite.Kind ?? string.Empty),
				new XAttribute("sortOrder", favorite.SortOrder),
				new XAttribute("pageKey",
					favorite.PageKey.HasValue ? favorite.PageKey.Value.ToString() : string.Empty),
				new XAttribute("notebookKey", favorite.NotebookKey ?? string.Empty),
				new XAttribute("sectionKey", favorite.SectionKey ?? string.Empty));
		}


		private static Favorite ReadFavorite(XElement element)
		{
			// name, location, uri, notebookID and sectionID are NOT NULL in the database; a
			// favorite without them cannot be restored
			var name = (string)element.Attribute("name");
			var location = (string)element.Attribute("location");
			var uri = (string)element.Attribute("uri");
			var notebookID = (string)element.Attribute("notebookID");
			var sectionID = (string)element.Attribute("sectionID");

			if (name is null || location is null || uri is null ||
				notebookID is null || sectionID is null)
			{
				return null;
			}

			string Optional(string attribute)
			{
				var value = (string)element.Attribute(attribute);
				return string.IsNullOrEmpty(value) ? null : value;
			}

			return new Favorite
			{
				ID = (int?)element.Attribute("id") ?? 0,
				FolderID = (int?)element.Attribute("folder") ?? 0,
				Name = name,
				Alias = Optional("alias"),
				Location = location,
				Uri = uri,
				NotebookID = notebookID,
				SectionID = sectionID,
				PageID = Optional("pageID"),
				Kind = Optional("kind"),
				SortOrder = (int?)element.Attribute("sortOrder") ?? 0,
				PageKey = long.TryParse(Optional("pageKey"), out var key) ? key : (long?)null,
				NotebookKey = Optional("notebookKey"),
				SectionKey = Optional("sectionKey")
			};
		}
	}
}
