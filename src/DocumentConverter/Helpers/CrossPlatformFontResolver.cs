namespace DocumentConverter.Helpers
{
	using System;
	using System.Collections.Generic;
	using System.IO;

	/// <summary>
	/// Cross-platform TrueType font locator that resolves system fonts across Windows, Linux, and macOS.
	/// </summary>
	internal static class CrossPlatformFontResolver
	{
		private static readonly object SyncLock = new object();
		private static readonly Dictionary<string, byte[]> FontDataCache = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
		private static readonly List<string> FontDirectories = new List<string>();

		static CrossPlatformFontResolver()
		{
			// Windows fonts directory
			try
			{
				string winFonts = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
				if (!string.IsNullOrEmpty(winFonts) && Directory.Exists(winFonts))
				{
					FontDirectories.Add(winFonts);
				}
			}
			catch
			{
				// Ignore platform folder lookup errors
			}

			// Standard Linux font directories
			string[] linuxDirs =
			{
				"/usr/share/fonts",
				"/usr/local/share/fonts",
				"/usr/share/fonts/truetype",
				"/usr/share/fonts/truetype/dejavu",
				"/usr/share/fonts/truetype/liberation",
				"/usr/share/fonts/truetype/msttcorefonts",
				"/usr/share/fonts/truetype/noto"
			};
			foreach (var dir in linuxDirs)
			{
				try
				{
					if (Directory.Exists(dir))
					{
						FontDirectories.Add(dir);
					}
				}
				catch
				{
					// Ignore inaccessible directories
				}
			}

			// macOS font directories
			string[] macDirs =
			{
				"/System/Library/Fonts",
				"/System/Library/Fonts/Supplemental",
				"/Library/Fonts"
			};
			foreach (var dir in macDirs)
			{
				try
				{
					if (Directory.Exists(dir))
					{
						FontDirectories.Add(dir);
					}
				}
				catch
				{
					// Ignore inaccessible directories
				}
			}
		}

		/// <summary>
		/// Resolves and caches TrueType (.ttf) font bytes for the requested family and style.
		/// Returns null if no compatible system TrueType font is found.
		/// </summary>
		public static byte[] ResolveFontBytes(string familyName, bool isBold, bool isItalic)
		{
			string name = familyName?.Trim();
			if (string.IsNullOrEmpty(name))
			{
				name = "Arial";
			}

			string cacheKey = $"{name}|{(isBold ? 1 : 0)}|{(isItalic ? 1 : 0)}";

			lock (SyncLock)
			{
				if (FontDataCache.TryGetValue(cacheKey, out byte[] cached))
				{
					return cached;
				}

				byte[] bytes = TryLoadFont(name, isBold, isItalic);

				if (bytes == null && !name.Equals("Arial", StringComparison.OrdinalIgnoreCase))
				{
					bytes = TryLoadFont("Arial", isBold, isItalic);
				}

				if (bytes == null)
				{
					string fallbackFile = FindAnyTtfFile();
					if (fallbackFile != null)
					{
						bytes = TryReadFile(fallbackFile);
					}
				}

				FontDataCache[cacheKey] = bytes;
				return bytes;
			}
		}

		private static byte[] TryLoadFont(string familyName, bool isBold, bool isItalic)
		{
			string prefix = familyName.ToLowerInvariant();
			string suffix;

			if (isBold && isItalic) suffix = "bi";
			else if (isBold) suffix = "bd";
			else if (isItalic) suffix = "i";
			else suffix = "";

			var candidates = new List<string>();

			if (prefix == "arial")
			{
				if (suffix == "bi")
				{
					candidates.AddRange(new[]
					{
						"arialbi.ttf",
						"Arial Bold Italic.ttf",
						"LiberationSans-BoldItalic.ttf",
						"DejaVuSans-BoldOblique.ttf",
						"NotoSans-BoldItalic.ttf"
					});
				}
				else if (suffix == "bd")
				{
					candidates.AddRange(new[]
					{
						"arialbd.ttf",
						"Arial Bold.ttf",
						"LiberationSans-Bold.ttf",
						"DejaVuSans-Bold.ttf",
						"NotoSans-Bold.ttf"
					});
				}
				else if (suffix == "i")
				{
					candidates.AddRange(new[]
					{
						"ariali.ttf",
						"Arial Italic.ttf",
						"LiberationSans-Italic.ttf",
						"DejaVuSans-Oblique.ttf",
						"NotoSans-Italic.ttf"
					});
				}
				else
				{
					candidates.AddRange(new[]
					{
						"arial.ttf",
						"Arial.ttf",
						"LiberationSans-Regular.ttf",
						"DejaVuSans.ttf",
						"NotoSans-Regular.ttf"
					});
				}
			}
			else
			{
				candidates.Add($"{prefix}{suffix}.ttf");
				candidates.Add($"{prefix}.ttf");
			}

			foreach (var candidate in candidates)
			{
				string path = FindFontFile(candidate);
				if (path != null)
				{
					byte[] data = TryReadFile(path);
					if (data != null)
					{
						return data;
					}
				}
			}

			return null;
		}

		private static string FindAnyTtfFile()
		{
			foreach (var dir in FontDirectories)
			{
				try
				{
					if (Directory.Exists(dir))
					{
						var files = Directory.GetFiles(dir, "*.ttf", SearchOption.TopDirectoryOnly);
						if (files.Length > 0)
						{
							return files[0];
						}
					}
				}
				catch
				{
					// Ignore inaccessible directories
				}
			}

			return null;
		}

		private static string FindFontFile(string fileName)
		{
			foreach (var dir in FontDirectories)
			{
				try
				{
					string directPath = Path.Combine(dir, fileName);
					if (File.Exists(directPath))
					{
						return directPath;
					}

					var files = Directory.GetFiles(dir, fileName, SearchOption.AllDirectories);
					if (files.Length > 0)
					{
						return files[0];
					}
				}
				catch
				{
					// Ignore search errors
				}
			}

			return null;
		}

		private static byte[] TryReadFile(string path)
		{
			try
			{
				return File.ReadAllBytes(path);
			}
			catch
			{
				return null;
			}
		}
	}
}
