namespace DocumentConverter.Converters
{
	using System;
	using System.Collections.Generic;
	using System.Globalization;
	using System.IO;
	using System.Linq;
	using System.Security.Cryptography;
	using System.Text;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Helpers;
	using DocumentConverter.Models;
	using DocumentFormat.OpenXml.Packaging;
	using DocumentFormat.OpenXml.Spreadsheet;
	using ExcelDataReader;
	using A = DocumentFormat.OpenXml.Drawing;
	using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

	/// <summary>
	/// Converts legacy (.xls) and modern (.xlsx) Excel documents to HTML format using DocumentFormat.OpenXml and ExcelDataReader.
	/// </summary>
	public class ExcelToHtmlConverter : IDocumentConverter
	{
		private readonly bool _includeHtmlWrapper;

		static ExcelToHtmlConverter()
		{
			try
			{
				Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
			}
			catch
			{
				// Ignore if already registered
			}
		}

		public ExcelToHtmlConverter(bool includeHtmlWrapper = false)
		{
			_includeHtmlWrapper = includeHtmlWrapper;
		}

		private sealed class CellModel
		{
			public string Text { get; set; }
			public string BackgroundColor { get; set; }
			public string FontColor { get; set; }
			public bool IsBold { get; set; }
			public bool IsItalic { get; set; }
			public bool IsUnderline { get; set; }
			public double FontSize { get; set; }
			public string FontFamily { get; set; }
			public string Alignment { get; set; }
		}

		private sealed class MergedRange
		{
			public int FirstRow { get; set; }
			public int LastRow { get; set; }
			public int FirstColumn { get; set; }
			public int LastColumn { get; set; }

			public bool IsInRange(int row, int col)
			{
				return row >= FirstRow && row <= LastRow && col >= FirstColumn && col <= LastColumn;
			}
		}

		private sealed class PictureModel
		{
			public byte[] Data { get; set; }
			public string Mime { get; set; }
			public string RawHash { get; set; }
		}

		private sealed class SheetModel
		{
			public Dictionary<int, Dictionary<int, CellModel>> Rows { get; } = new Dictionary<int, Dictionary<int, CellModel>>();
			public List<MergedRange> MergedRegions { get; } = new List<MergedRange>();
			public Dictionary<string, PictureModel> Pictures { get; } = new Dictionary<string, PictureModel>();
			public int LastRowNum { get; set; } = -1;
			public int MaxCols { get; set; }
		}

		// Standard Excel 64-entry indexed color palette (RGB hex)
		private static readonly string[] IndexedColorPalette =
		{
			"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
			"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
			"800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
			"9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
			"000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
			"00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
			"3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
			"003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"
		};

		// Default Office theme colors
		private static readonly string[] DefaultThemeColors =
		{
			"FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31",
			"A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"
		};

		public Result<string> Convert(Stream stream)
		{
			if (stream == null)
			{
				return Result<string>.Failure("Excel conversion failed: Stream cannot be null.");
			}

			try
			{
				byte[] rawBytes;
				using (var memoryStream = new MemoryStream())
				{
					stream.CopyTo(memoryStream);
					rawBytes = memoryStream.ToArray();
				}

				if (rawBytes.Length < 4)
				{
					return Result<string>.Failure("Excel conversion failed: Input stream is empty or invalid.");
				}

				List<SheetModel> sheets;
				bool isZip = rawBytes[0] == 0x50 && rawBytes[1] == 0x4B && rawBytes[2] == 0x03 && rawBytes[3] == 0x04;
				if (isZip)
				{
					sheets = ReadXlsxWorkbook(rawBytes);
				}
				else
				{
					sheets = ReadXlsWorkbook(rawBytes);
				}

				return Result<string>.Success(RenderSheetsToHtml(sheets));
			}
			catch (Exception ex)
			{
				return Result<string>.Failure($"Excel conversion failed: {ex.Message}");
			}
		}

		private List<SheetModel> ReadXlsxWorkbook(byte[] rawBytes)
		{
			var sheets = new List<SheetModel>();

			using (var ms = new MemoryStream(rawBytes))
			using (var doc = SpreadsheetDocument.Open(ms, false))
			{
				var workbookPart = doc.WorkbookPart;
				if (workbookPart?.Workbook?.Sheets == null)
				{
					return sheets;
				}

				var sharedStrings = ReadSharedStrings(workbookPart);
				var stylesheet = workbookPart.WorkbookStylesPart?.Stylesheet;
				var themeColors = ReadThemeColors(workbookPart);
				var customNumFmts = ReadCustomNumberFormats(stylesheet);

				foreach (var sheet in workbookPart.Workbook.Sheets.Elements<Sheet>())
				{
					string relId = sheet.Id?.Value;
					if (string.IsNullOrEmpty(relId)) continue;

					if (!(workbookPart.GetPartById(relId) is WorksheetPart wsPart) || wsPart.Worksheet == null)
					{
						continue;
					}

					var model = new SheetModel();

					// 1. Merged cells
					var mergeCells = wsPart.Worksheet.Elements<MergeCells>().FirstOrDefault();
					if (mergeCells != null)
					{
						foreach (var mc in mergeCells.Elements<MergeCell>())
						{
							if (TryParseMergeReference(mc.Reference?.Value, out MergedRange range))
							{
								model.MergedRegions.Add(range);
								if (range.LastRow > model.LastRowNum) model.LastRowNum = range.LastRow;
								if (range.LastColumn + 1 > model.MaxCols) model.MaxCols = range.LastColumn + 1;
							}
						}
					}

					// 2. Rows and cells
					var sheetData = wsPart.Worksheet.Elements<SheetData>().FirstOrDefault();
					if (sheetData != null)
					{
						int autoRowIndex = 0;
						foreach (var row in sheetData.Elements<Row>())
						{
							int rIdx = row.RowIndex != null ? (int)row.RowIndex.Value - 1 : autoRowIndex;
							autoRowIndex = rIdx + 1;
							if (rIdx < 0) continue;

							var rowDict = new Dictionary<int, CellModel>();
							int autoColIndex = 0;

							foreach (var cell in row.Elements<Cell>())
							{
								int cIdx = autoColIndex;
								if (!string.IsNullOrEmpty(cell.CellReference?.Value) &&
									TryParseCellReference(cell.CellReference.Value, out _, out int parsedCol))
								{
									cIdx = parsedCol;
								}
								autoColIndex = cIdx + 1;
								if (cIdx < 0) continue;

								var cellModel = ExtractXlsxCell(cell, sharedStrings, stylesheet, themeColors, customNumFmts);
								rowDict[cIdx] = cellModel;

								if (cIdx + 1 > model.MaxCols) model.MaxCols = cIdx + 1;
							}

							if (rowDict.Count > 0)
							{
								model.Rows[rIdx] = rowDict;
								if (rIdx > model.LastRowNum) model.LastRowNum = rIdx;
							}
						}
					}

					// 3. Drawings / embedded pictures
					ExtractXlsxPictures(wsPart, model.Pictures);

					sheets.Add(model);
				}
			}

			return sheets;
		}

		private List<SheetModel> ReadXlsWorkbook(byte[] rawBytes)
		{
			var sheets = new List<SheetModel>();

			using (var ms = new MemoryStream(rawBytes))
			using (var reader = ExcelReaderFactory.CreateBinaryReader(ms))
			{
				do
				{
					var model = new SheetModel();

					var mergeCells = reader.MergeCells;
					if (mergeCells != null)
					{
						foreach (var mc in mergeCells)
						{
							var range = new MergedRange
							{
								FirstRow = mc.FromRow,
								LastRow = mc.ToRow,
								FirstColumn = mc.FromColumn,
								LastColumn = mc.ToColumn
							};
							model.MergedRegions.Add(range);
							if (range.LastRow > model.LastRowNum) model.LastRowNum = range.LastRow;
							if (range.LastColumn + 1 > model.MaxCols) model.MaxCols = range.LastColumn + 1;
						}
					}

					int rowIndex = 0;
					while (reader.Read())
					{
						int fieldCount = reader.FieldCount;
						if (fieldCount > model.MaxCols) model.MaxCols = fieldCount;

						var rowDict = new Dictionary<int, CellModel>();
						for (int c = 0; c < fieldCount; c++)
						{
							object val = reader.GetValue(c);
							if (val == null || val == DBNull.Value) continue;

							string formatted = FormatXlsValue(val, reader.GetNumberFormatString(c));
							string align = null;
							try
							{
								var style = reader.GetCellStyle(c);
								if (style != null)
								{
									switch (style.HorizontalAlignment)
									{
										case ExcelDataReader.HorizontalAlignment.Center:
										case ExcelDataReader.HorizontalAlignment.CenteredAcrossSelection:
											align = "text-align: center;";
											break;
										case ExcelDataReader.HorizontalAlignment.Right:
											align = "text-align: right;";
											break;
										case ExcelDataReader.HorizontalAlignment.Justified:
										case ExcelDataReader.HorizontalAlignment.Distributed:
											align = "text-align: justify;";
											break;
										case ExcelDataReader.HorizontalAlignment.Left:
											align = "text-align: left;";
											break;
									}
								}
							}
							catch
							{
								// Ignore optional cell style retrieval issues
							}

							rowDict[c] = new CellModel
							{
								Text = formatted,
								Alignment = align
							};
						}

						if (rowDict.Count > 0)
						{
							model.Rows[rowIndex] = rowDict;
							if (rowIndex > model.LastRowNum) model.LastRowNum = rowIndex;
						}

						rowIndex++;
					}

					sheets.Add(model);
				}
				while (reader.NextResult());
			}

			return sheets;
		}

		private static string FormatXlsValue(object value, string numberFormat)
		{
			if (value == null || value == DBNull.Value) return string.Empty;

			if (value is DateTime dt)
			{
				if (dt.TimeOfDay == TimeSpan.Zero)
				{
					return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
				}
				return dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
			}

			if (value is double d)
			{
				if (!string.IsNullOrEmpty(numberFormat) && numberFormat.IndexOf('%') >= 0)
				{
					return FormatPercentage(d, numberFormat);
				}
				return d.ToString(CultureInfo.InvariantCulture);
			}

			if (value is bool b)
			{
				return b ? "TRUE" : "FALSE";
			}

			return System.Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
		}

		private static List<string> ReadSharedStrings(WorkbookPart workbookPart)
		{
			var result = new List<string>();
			var sst = workbookPart.SharedStringTablePart?.SharedStringTable;
			if (sst == null) return result;

			foreach (var item in sst.Elements<SharedStringItem>())
			{
				result.Add(item.InnerText ?? string.Empty);
			}
			return result;
		}

		private static string[] ReadThemeColors(WorkbookPart workbookPart)
		{
			var colors = (string[])DefaultThemeColors.Clone();
			try
			{
				var colorScheme = workbookPart.ThemePart?.Theme?.ThemeElements?.ColorScheme;
				if (colorScheme == null) return colors;

				string ExtractSchemeColor(A.Color2Type schemeColor)
				{
					if (schemeColor == null) return null;
					string rgb = schemeColor.RgbColorModelHex?.Val?.Value;
					if (!string.IsNullOrEmpty(rgb)) return rgb;
					return schemeColor.SystemColor?.LastColor?.Value;
				}

				string[] extracted =
				{
					ExtractSchemeColor(colorScheme.Light1Color),
					ExtractSchemeColor(colorScheme.Dark1Color),
					ExtractSchemeColor(colorScheme.Light2Color),
					ExtractSchemeColor(colorScheme.Dark2Color),
					ExtractSchemeColor(colorScheme.Accent1Color),
					ExtractSchemeColor(colorScheme.Accent2Color),
					ExtractSchemeColor(colorScheme.Accent3Color),
					ExtractSchemeColor(colorScheme.Accent4Color),
					ExtractSchemeColor(colorScheme.Accent5Color),
					ExtractSchemeColor(colorScheme.Accent6Color),
					ExtractSchemeColor(colorScheme.Hyperlink),
					ExtractSchemeColor(colorScheme.FollowedHyperlinkColor)
				};

				for (int i = 0; i < extracted.Length && i < colors.Length; i++)
				{
					if (!string.IsNullOrEmpty(extracted[i]))
					{
						colors[i] = extracted[i];
					}
				}
			}
			catch
			{
				// Fallback to default Office theme colors
			}
			return colors;
		}

		private static Dictionary<uint, string> ReadCustomNumberFormats(Stylesheet stylesheet)
		{
			var dict = new Dictionary<uint, string>();
			var numFmts = stylesheet?.NumberingFormats;
			if (numFmts == null) return dict;

			foreach (var nf in numFmts.Elements<NumberingFormat>())
			{
				if (nf.NumberFormatId != null && nf.FormatCode != null)
				{
					dict[nf.NumberFormatId.Value] = nf.FormatCode.Value;
				}
			}
			return dict;
		}

		private static CellModel ExtractXlsxCell(
			Cell cell,
			List<string> sharedStrings,
			Stylesheet stylesheet,
			string[] themeColors,
			Dictionary<uint, string> customNumFmts)
		{
			var model = new CellModel();

			CellFormat cellFormat = null;
			if (cell.StyleIndex != null && stylesheet?.CellFormats != null)
			{
				int idx = (int)cell.StyleIndex.Value;
				if (idx >= 0 && idx < stylesheet.CellFormats.ChildElements.Count)
				{
					cellFormat = stylesheet.CellFormats.ChildElements[idx] as CellFormat;
				}
			}

			// Extract value
			model.Text = ExtractXlsxCellValue(cell, sharedStrings, cellFormat, customNumFmts);

			// Extract styles
			if (cellFormat != null && stylesheet != null)
			{
				// Fill / background color
				if (cellFormat.FillId != null && stylesheet.Fills != null)
				{
					int fillIdx = (int)cellFormat.FillId.Value;
					if (fillIdx >= 0 && fillIdx < stylesheet.Fills.ChildElements.Count)
					{
						var fill = stylesheet.Fills.ChildElements[fillIdx] as Fill;
						var patternFill = fill?.PatternFill;
						if (patternFill != null && patternFill.PatternType != null && patternFill.PatternType.Value != PatternValues.None)
						{
							string bgHex = ResolveColorHex(patternFill.ForegroundColor, themeColors);
							if (!string.IsNullOrEmpty(bgHex))
							{
								model.BackgroundColor = bgHex;
							}
						}
					}
				}

				// Font
				if (cellFormat.FontId != null && stylesheet.Fonts != null)
				{
					int fontIdx = (int)cellFormat.FontId.Value;
					if (fontIdx >= 0 && fontIdx < stylesheet.Fonts.ChildElements.Count)
					{
						var font = stylesheet.Fonts.ChildElements[fontIdx] as Font;
						if (font != null)
						{
							model.IsBold = font.Bold != null && (font.Bold.Val == null || font.Bold.Val.Value);
							model.IsItalic = font.Italic != null && (font.Italic.Val == null || font.Italic.Val.Value);
							model.IsUnderline = font.Underline != null && (font.Underline.Val == null || font.Underline.Val.Value != UnderlineValues.None);
							if (font.FontSize?.Val != null)
							{
								model.FontSize = font.FontSize.Val.Value;
							}
							model.FontFamily = font.FontName?.Val?.Value;
							model.FontColor = ResolveColorHex(font.Color, themeColors);
						}
					}
				}

				// Horizontal alignment
				var hAlign = cellFormat.Alignment?.Horizontal?.Value;
				if (hAlign == HorizontalAlignmentValues.Center || hAlign == HorizontalAlignmentValues.CenterContinuous)
				{
					model.Alignment = "text-align: center;";
				}
				else if (hAlign == HorizontalAlignmentValues.Right)
				{
					model.Alignment = "text-align: right;";
				}
				else if (hAlign == HorizontalAlignmentValues.Justify || hAlign == HorizontalAlignmentValues.Distributed)
				{
					model.Alignment = "text-align: justify;";
				}
				else if (hAlign == HorizontalAlignmentValues.Left)
				{
					model.Alignment = "text-align: left;";
				}
			}

			return model;
		}

		private static string ExtractXlsxCellValue(
			Cell cell,
			List<string> sharedStrings,
			CellFormat cellFormat,
			Dictionary<uint, string> customNumFmts)
		{
			if (cell.DataType != null)
			{
				var dt = cell.DataType.Value;
				if (dt == CellValues.SharedString)
				{
					if (int.TryParse(cell.CellValue?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int ssIdx) &&
						ssIdx >= 0 && ssIdx < sharedStrings.Count)
					{
						return sharedStrings[ssIdx];
					}
					return string.Empty;
				}
				if (dt == CellValues.InlineString)
				{
					return cell.InlineString?.Text?.Text ?? cell.InlineString?.InnerText ?? string.Empty;
				}
				if (dt == CellValues.Boolean)
				{
					return cell.CellValue?.Text == "1" ? "TRUE" : "FALSE";
				}
				if (dt == CellValues.String || dt == CellValues.Error || dt == CellValues.Date)
				{
					return cell.CellValue?.Text ?? string.Empty;
				}
			}

			string raw = cell.CellValue?.Text;
			if (string.IsNullOrEmpty(raw))
			{
				return string.Empty;
			}

			if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
			{
				if (cellFormat?.NumberFormatId != null)
				{
					uint fmtId = cellFormat.NumberFormatId.Value;
					if (IsDateNumberFormat(fmtId, customNumFmts))
					{
						try
						{
							DateTime dt = DateTime.FromOADate(num);
							return dt.TimeOfDay == TimeSpan.Zero
								? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
								: dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
						}
						catch
						{
							// Fallback to numeric representation
						}
					}

					if (fmtId == 9)
					{
						return (num * 100.0).ToString("0", CultureInfo.InvariantCulture) + "%";
					}
					if (fmtId == 10)
					{
						return (num * 100.0).ToString("0.00", CultureInfo.InvariantCulture) + "%";
					}
					if (customNumFmts.TryGetValue(fmtId, out string customFmt) &&
						!string.IsNullOrEmpty(customFmt) &&
						customFmt.IndexOf('%') >= 0)
					{
						return FormatPercentage(num, customFmt);
					}
				}
				return num.ToString(CultureInfo.InvariantCulture);
			}

			return raw;
		}

		private static bool IsDateNumberFormat(uint numFmtId, Dictionary<uint, string> customNumFmts)
		{
			// Standard Excel built-in date/time format IDs
			if ((numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47))
			{
				return true;
			}

			if (customNumFmts.TryGetValue(numFmtId, out string fmt) && !string.IsNullOrEmpty(fmt))
			{
				// Strip quoted literals and bracketed locale/color tokens before inspecting
				var sb = new StringBuilder(fmt.Length);
				bool inQuotes = false;
				bool inBrackets = false;
				for (int i = 0; i < fmt.Length; i++)
				{
					char ch = fmt[i];
					if (ch == '"') { inQuotes = !inQuotes; continue; }
					if (inQuotes) continue;
					if (ch == '[') { inBrackets = true; continue; }
					if (ch == ']') { inBrackets = false; continue; }
					if (inBrackets) continue;
					sb.Append(char.ToLowerInvariant(ch));
				}

				string clean = sb.ToString();
				return clean.IndexOf('y') >= 0 || clean.IndexOf('d') >= 0 ||
					   clean.IndexOf('h') >= 0 || clean.IndexOf("mm") >= 0;
			}

			return false;
		}

		private static string FormatPercentage(double num, string formatString)
		{
			int dotIdx = formatString.IndexOf('.');
			int pctIdx = formatString.IndexOf('%');
			int decimals = 0;
			if (dotIdx >= 0 && pctIdx > dotIdx)
			{
				for (int i = dotIdx + 1; i < pctIdx; i++)
				{
					if (formatString[i] == '0' || formatString[i] == '#')
					{
						decimals++;
					}
				}
			}

			string fmt = decimals > 0 ? "0." + new string('0', decimals) : "0";
			return (num * 100.0).ToString(fmt, CultureInfo.InvariantCulture) + "%";
		}

		private static string ResolveColorHex(ColorType color, string[] themeColors)
		{
			if (color == null || (color.Auto != null && color.Auto.Value))
			{
				return null;
			}

			if (color.Rgb != null && !string.IsNullOrEmpty(color.Rgb.Value))
			{
				string rgb = color.Rgb.Value.Trim();
				if (rgb.Length == 8)
				{
					return $"#{rgb.Substring(2)}";
				}
				if (rgb.Length == 6)
				{
					return $"#{rgb}";
				}
			}

			if (color.Theme != null)
			{
				int themeIdx = (int)color.Theme.Value;
				if (themeIdx >= 0 && themeIdx < themeColors.Length)
				{
					string baseHex = themeColors[themeIdx];
					if (color.Tint != null && Math.Abs(color.Tint.Value) > 0.0001)
					{
						baseHex = ApplyTint(baseHex, color.Tint.Value);
					}
					return $"#{baseHex}";
				}
			}

			if (color.Indexed != null)
			{
				int idx = (int)color.Indexed.Value;
				if (idx >= 0 && idx < IndexedColorPalette.Length)
				{
					return $"#{IndexedColorPalette[idx]}";
				}
			}

			return null;
		}

		private static string ApplyTint(string hexRgb, double tint)
		{
			if (string.IsNullOrEmpty(hexRgb) || hexRgb.Length != 6) return hexRgb;
			try
			{
				int r = System.Convert.ToInt32(hexRgb.Substring(0, 2), 16);
				int g = System.Convert.ToInt32(hexRgb.Substring(2, 2), 16);
				int b = System.Convert.ToInt32(hexRgb.Substring(4, 2), 16);

				if (tint < 0)
				{
					double factor = 1.0 + tint;
					r = (int)Math.Round(r * factor);
					g = (int)Math.Round(g * factor);
					b = (int)Math.Round(b * factor);
				}
				else
				{
					r = (int)Math.Round(r * (1.0 - tint) + 255.0 * tint);
					g = (int)Math.Round(g * (1.0 - tint) + 255.0 * tint);
					b = (int)Math.Round(b * (1.0 - tint) + 255.0 * tint);
				}

				r = Math.Max(0, Math.Min(255, r));
				g = Math.Max(0, Math.Min(255, g));
				b = Math.Max(0, Math.Min(255, b));
				return $"{r:X2}{g:X2}{b:X2}";
			}
			catch
			{
				return hexRgb;
			}
		}

		private static void ExtractXlsxPictures(WorksheetPart wsPart, Dictionary<string, PictureModel> dict)
		{
			try
			{
				var drawingsPart = wsPart.DrawingsPart;
				if (drawingsPart?.WorksheetDrawing == null) return;

				int fallbackIndex = 0;
				foreach (var element in drawingsPart.WorksheetDrawing.ChildElements)
				{
					int r = fallbackIndex++;
					int c = 0;
					A.Blip blip = null;

					if (element is Xdr.TwoCellAnchor twoCell)
					{
						if (int.TryParse(twoCell.FromMarker?.RowId?.Text, out int rowVal)) r = rowVal;
						if (int.TryParse(twoCell.FromMarker?.ColumnId?.Text, out int colVal)) c = colVal;
						blip = twoCell.Descendants<A.Blip>().FirstOrDefault();
					}
					else if (element is Xdr.OneCellAnchor oneCell)
					{
						if (int.TryParse(oneCell.FromMarker?.RowId?.Text, out int rowVal)) r = rowVal;
						if (int.TryParse(oneCell.FromMarker?.ColumnId?.Text, out int colVal)) c = colVal;
						blip = oneCell.Descendants<A.Blip>().FirstOrDefault();
					}
					else if (element is Xdr.AbsoluteAnchor absAnchor)
					{
						blip = absAnchor.Descendants<A.Blip>().FirstOrDefault();
					}

					string relId = blip?.Embed?.Value;
					if (string.IsNullOrEmpty(relId)) continue;

					if (drawingsPart.TryGetPartById(relId, out OpenXmlPart part) && part is ImagePart imagePart)
					{
						using (var imgStream = imagePart.GetStream(FileMode.Open, FileAccess.Read))
						using (var ms = new MemoryStream())
						{
							imgStream.CopyTo(ms);
							byte[] rawBytes = ms.ToArray();
							if (rawBytes.Length == 0) continue;

							string ext = Path.GetExtension(imagePart.Uri.OriginalString)?.TrimStart('.');
							if (string.IsNullOrEmpty(ext)) ext = "png";

							byte[] processed = ImageHelper.ProcessImage(rawBytes, ext, out string mime);
							dict[$"{r}_{c}"] = new PictureModel
							{
								Data = processed,
								Mime = mime,
								RawHash = GetPictureHash(rawBytes)
							};
						}
					}
				}
			}
			catch
			{
				// Ignore drawing extraction failures
			}
		}

		private string RenderSheetsToHtml(List<SheetModel> sheets)
		{
			var htmlBuilder = new StringBuilder();

			if (_includeHtmlWrapper)
			{
				htmlBuilder.AppendLine("<!DOCTYPE html>");
				htmlBuilder.AppendLine("<html>");
				htmlBuilder.AppendLine("<head>");
				htmlBuilder.AppendLine("<meta charset=\"utf-8\" />");
				htmlBuilder.AppendLine("<title>Converted Excel Document</title>");
				htmlBuilder.AppendLine("<style>");
				htmlBuilder.AppendLine("  body { font-family: -apple-system, BlinkMacSystemFont, \"Segoe UI\", Roboto, Helvetica, Arial, sans-serif; color: #334155; padding: 20px; max-width: 1200px; margin: 0 auto; }");
				htmlBuilder.AppendLine("  h2 { color: #0f172a; font-size: 1.5rem; font-weight: 600; margin-top: 24px; margin-bottom: 12px; }");
				htmlBuilder.AppendLine("  h3 { color: #1e293b; font-size: 1.2rem; font-weight: 600; margin-top: 20px; margin-bottom: 8px; }");
				htmlBuilder.AppendLine("  p { line-height: 1.6; margin-bottom: 16px; }");
				htmlBuilder.AppendLine("  table { border-collapse: collapse; width: auto; margin: 24px auto; min-width: 60%; box-shadow: 0 1px 3px 0 rgba(0, 0, 0, 0.1), 0 1px 2px 0 rgba(0, 0, 0, 0.06); border-radius: 4px; overflow: hidden; }");
				htmlBuilder.AppendLine("  th, td { padding: 12px 16px; min-width: 60px; vertical-align: middle; font-size: 0.9rem; border-bottom: 1px solid #e2e8f0; text-align: left; }");
				htmlBuilder.AppendLine("  th { background-color: #f8fafc; font-weight: 600; color: #334155; border-bottom: 2px solid #cbd5e1; }");
				htmlBuilder.AppendLine("  tr:last-child td { border-bottom: none; }");
				htmlBuilder.AppendLine("  tr:hover td { background-color: #f8fafc; }");
				htmlBuilder.AppendLine("</style>");
				htmlBuilder.AppendLine("</head>");
				htmlBuilder.AppendLine("<body>");
			}

			var renderedPicHashes = new HashSet<string>();

			foreach (var sheet in sheets)
			{
				if (sheet.LastRowNum < 0)
				{
					htmlBuilder.AppendLine("  <p><em>This sheet is empty.</em></p>");
					continue;
				}

				var activeRows = new List<int>();
				for (int r = 0; r <= sheet.LastRowNum; r++)
				{
					if (IsRowNeeded(sheet, r))
					{
						activeRows.Add(r);
					}
				}

				if (activeRows.Count == 0)
				{
					htmlBuilder.AppendLine("  <p><em>This sheet is empty.</em></p>");
					continue;
				}

				int minCol = sheet.MaxCols;
				int maxCol = -1;
				foreach (int r in activeRows)
				{
					if (!sheet.Rows.TryGetValue(r, out var rowDict)) continue;
					foreach (var kvp in rowDict)
					{
						if (!string.IsNullOrWhiteSpace(kvp.Value?.Text))
						{
							if (kvp.Key < minCol) minCol = kvp.Key;
							if (kvp.Key > maxCol) maxCol = kvp.Key;
						}
					}
				}

				if (minCol > maxCol)
				{
					htmlBuilder.AppendLine("  <p><em>This sheet is empty.</em></p>");
					continue;
				}

				htmlBuilder.AppendLine("  <table>");
				foreach (int r in activeRows)
				{
					sheet.Rows.TryGetValue(r, out var rowDict);
					htmlBuilder.AppendLine("    <tr>");

					int cellCount = 0;
					CellModel singleCell = null;
					int singleCellCol = -1;

					if (rowDict != null)
					{
						for (int c = minCol; c <= maxCol; c++)
						{
							if (rowDict.TryGetValue(c, out var cell) && !string.IsNullOrWhiteSpace(cell?.Text))
							{
								cellCount++;
								singleCell = cell;
								singleCellCol = c;
							}
						}
					}

					bool isSingleCellMerged = false;
					if (cellCount == 1 && singleCell != null)
					{
						foreach (var region in sheet.MergedRegions)
						{
							if (region.IsInRange(r, singleCellCol))
							{
								isSingleCellMerged = true;
								break;
							}
						}
					}

					if (cellCount == 1 && singleCell != null && !isSingleCellMerged)
					{
						for (int c = minCol; c < singleCellCol; c++)
						{
							htmlBuilder.AppendLine("      <td></td>");
						}

						string encodedText = SafeHtmlEncode(singleCell.Text);
						int colSpan = maxCol - singleCellCol + 1;
						string spans = colSpan > 1 ? $" colspan=\"{colSpan}\"" : "";
						string styleAttr = BuildCellStyleAttribute(singleCell);
						htmlBuilder.AppendLine($"      <td{spans}{styleAttr}>{encodedText}</td>");
					}
					else
					{
						for (int c = minCol; c <= maxCol; c++)
						{
							if (GetMergedCellInfo(sheet, activeRows, minCol, maxCol, r, c, out int rowSpan, out int colSpan, out bool isTopLeft))
							{
								if (!isTopLeft)
								{
									continue;
								}
							}

							CellModel cell = null;
							rowDict?.TryGetValue(c, out cell);
							string encodedText = SafeHtmlEncode(cell?.Text ?? string.Empty);

							string spans = "";
							if (rowSpan > 1) spans += $" rowspan=\"{rowSpan}\"";
							if (colSpan > 1) spans += $" colspan=\"{colSpan}\"";

							string styleAttr = BuildCellStyleAttribute(cell);
							htmlBuilder.AppendLine($"      <td{spans}{styleAttr}>{encodedText}</td>");
						}
					}

					htmlBuilder.AppendLine("    </tr>");
				}
				htmlBuilder.AppendLine("  </table>");

				if (sheet.Pictures.Count > 0)
				{
					foreach (var pic in sheet.Pictures.Values)
					{
						if (!renderedPicHashes.Contains(pic.RawHash))
						{
							string base64 = System.Convert.ToBase64String(pic.Data);
							htmlBuilder.AppendLine("  <div style=\"text-align: center; margin: 24px 0;\">");
							htmlBuilder.AppendLine($"    <img src=\"data:{pic.Mime};base64,{base64}\" style=\"max-width: 100%; height: auto; display: inline-block;\" />");
							htmlBuilder.AppendLine("  </div>");
							renderedPicHashes.Add(pic.RawHash);
						}
					}
				}
			}

			if (_includeHtmlWrapper)
			{
				htmlBuilder.AppendLine("</body>");
				htmlBuilder.AppendLine("</html>");
			}

			return htmlBuilder.ToString();
		}

		private static bool IsCellInvisible(CellModel cell)
		{
			if (cell == null || string.IsNullOrWhiteSpace(cell.Text)) return true;

			if (!string.IsNullOrEmpty(cell.FontColor) &&
				cell.FontColor.Equals("#FFFFFF", StringComparison.OrdinalIgnoreCase))
			{
				if (string.IsNullOrEmpty(cell.BackgroundColor) ||
					cell.BackgroundColor.Equals("#FFFFFF", StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}

			return false;
		}

		private static bool IsRowNeeded(SheetModel sheet, int rowIdx)
		{
			if (sheet.Rows.TryGetValue(rowIdx, out var rowDict))
			{
				foreach (var cell in rowDict.Values)
				{
					if (!IsCellInvisible(cell))
					{
						return true;
					}
				}
			}

			foreach (var region in sheet.MergedRegions)
			{
				if (rowIdx >= region.FirstRow && rowIdx <= region.LastRow)
				{
					if (sheet.Rows.TryGetValue(region.FirstRow, out var topRow) &&
						topRow.TryGetValue(region.FirstColumn, out var topLeftCell) &&
						!IsCellInvisible(topLeftCell))
					{
						return true;
					}
				}
			}

			return false;
		}

		private static bool GetMergedCellInfo(
			SheetModel sheet,
			List<int> activeRows,
			int minCol,
			int maxCol,
			int rowIdx,
			int colIdx,
			out int rowSpan,
			out int colSpan,
			out bool isTopLeft)
		{
			rowSpan = 1;
			colSpan = 1;
			isTopLeft = true;

			foreach (var region in sheet.MergedRegions)
			{
				if (region.IsInRange(rowIdx, colIdx))
				{
					int countActive = 0;
					foreach (int ar in activeRows)
					{
						if (ar >= region.FirstRow && ar <= region.LastRow)
						{
							countActive++;
						}
					}
					rowSpan = Math.Max(1, countActive);

					int firstCol = Math.Max(region.FirstColumn, minCol);
					int lastCol = Math.Min(region.LastColumn, maxCol);
					colSpan = Math.Max(1, lastCol - firstCol + 1);

					isTopLeft = (region.FirstRow == rowIdx && firstCol == colIdx);
					return true;
				}
			}

			return false;
		}

		private static string BuildCellStyleAttribute(CellModel cell)
		{
			if (cell == null) return string.Empty;

			var styles = new List<string>();
			if (!string.IsNullOrEmpty(cell.BackgroundColor))
			{
				styles.Add($"background-color: {cell.BackgroundColor};");
			}
			if (cell.IsBold) styles.Add("font-weight: bold;");
			if (cell.IsItalic) styles.Add("font-style: italic;");
			if (cell.IsUnderline) styles.Add("text-decoration: underline;");
			if (cell.FontSize > 0) styles.Add($"font-size: {cell.FontSize.ToString(CultureInfo.InvariantCulture)}pt;");
			if (!string.IsNullOrEmpty(cell.FontFamily)) styles.Add($"font-family: '{SafeHtmlEncode(cell.FontFamily)}', sans-serif;");
			if (!string.IsNullOrEmpty(cell.FontColor)) styles.Add($"color: {cell.FontColor};");
			if (!string.IsNullOrEmpty(cell.Alignment)) styles.Add(cell.Alignment);

			return styles.Count > 0 ? $" style=\"{string.Join(" ", styles)}\"" : string.Empty;
		}

		private static string GetPictureHash(byte[] rawBytes)
		{
			using (var sha = SHA256.Create())
			{
				return System.Convert.ToBase64String(sha.ComputeHash(rawBytes));
			}
		}

		private static bool TryParseMergeReference(string reference, out MergedRange range)
		{
			range = null;
			if (string.IsNullOrEmpty(reference)) return false;

			string[] parts = reference.Split(':');
			if (parts.Length != 2) return false;

			if (TryParseCellReference(parts[0], out int r1, out int c1) &&
				TryParseCellReference(parts[1], out int r2, out int c2))
			{
				range = new MergedRange
				{
					FirstRow = Math.Min(r1, r2),
					LastRow = Math.Max(r1, r2),
					FirstColumn = Math.Min(c1, c2),
					LastColumn = Math.Max(c1, c2)
				};
				return true;
			}

			return false;
		}

		private static bool TryParseCellReference(string cellRef, out int rowIndex, out int colIndex)
		{
			rowIndex = 0;
			colIndex = 0;
			if (string.IsNullOrEmpty(cellRef)) return false;

			int i = 0;
			int col = 0;
			while (i < cellRef.Length && char.IsLetter(cellRef[i]))
			{
				col = (col * 26) + (char.ToUpperInvariant(cellRef[i]) - 'A' + 1);
				i++;
			}

			if (col <= 0 || i >= cellRef.Length) return false;

			if (!int.TryParse(cellRef.Substring(i), NumberStyles.Integer, CultureInfo.InvariantCulture, out int row) || row <= 0)
			{
				return false;
			}

			rowIndex = row - 1;
			colIndex = col - 1;
			return true;
		}

		private static string SafeHtmlEncode(string text)
		{
			if (string.IsNullOrEmpty(text)) return text;
			return text.Replace("&", "&amp;")
					   .Replace("<", "&lt;")
					   .Replace(">", "&gt;")
					   .Replace("\"", "&quot;")
					   .Replace("'", "&#39;");
		}
	}
}
