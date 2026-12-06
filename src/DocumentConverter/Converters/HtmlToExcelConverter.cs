namespace DocumentConverter.Converters
{
	using System;
	using System.Collections.Generic;
	using System.Globalization;
	using System.IO;
	using System.Linq;
	using System.Text;
	using System.Text.RegularExpressions;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Helpers;
	using DocumentConverter.Models;
	using DocumentFormat.OpenXml;
	using DocumentFormat.OpenXml.Packaging;
	using DocumentFormat.OpenXml.Spreadsheet;
	using HtmlAgilityPack;
	using A = DocumentFormat.OpenXml.Drawing;
	using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

	/// <summary>
	/// Converts HTML content containing table elements back to Excel document (.xlsx) format using DocumentFormat.OpenXml.
	/// </summary>
	public class HtmlToExcelConverter : IHtmlToDocumentConverter
	{
		private sealed class StyleBuilder
		{
			private readonly Fonts _fonts = new Fonts();
			private readonly Fills _fills = new Fills();
			private readonly Borders _borders = new Borders();
			private readonly CellFormats _cellFormats = new CellFormats();
			private readonly Dictionary<string, uint> _fontCache = new Dictionary<string, uint>();
			private readonly Dictionary<string, uint> _fillCache = new Dictionary<string, uint>();
			private readonly Dictionary<string, uint> _styleCache = new Dictionary<string, uint>();

			public uint WrapTextStyleIndex { get; }

			public StyleBuilder()
			{
				// Index 0: Default font
				_fonts.AppendChild(new Font(
					new FontSize { Val = 11 },
					new FontName { Val = "Calibri" }
				));
				_fontCache["False|False"] = 0U;

				// Index 0 & 1: Required Excel default fills (None, Gray125)
				_fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.None }));
				_fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
				_fillCache[""] = 0U;

				// Index 0: No border
				_borders.AppendChild(new Border(
					new LeftBorder(),
					new RightBorder(),
					new TopBorder(),
					new BottomBorder(),
					new DiagonalBorder()
				));

				// Index 1: Thin border on all four sides
				_borders.AppendChild(new Border(
					new LeftBorder { Style = BorderStyleValues.Thin },
					new RightBorder { Style = BorderStyleValues.Thin },
					new TopBorder { Style = BorderStyleValues.Thin },
					new BottomBorder { Style = BorderStyleValues.Thin },
					new DiagonalBorder()
				));

				// Index 0: Default cell format
				_cellFormats.AppendChild(new CellFormat
				{
					NumberFormatId = 0U,
					FontId = 0U,
					FillId = 0U,
					BorderId = 0U
				});

				// Index 1: Default wrapped text format (for non-table fallback)
				_cellFormats.AppendChild(new CellFormat
				{
					NumberFormatId = 0U,
					FontId = 0U,
					FillId = 0U,
					BorderId = 0U,
					ApplyAlignment = true,
					Alignment = new Alignment { WrapText = true }
				});
				WrapTextStyleIndex = 1U;
			}

			public uint GetOrCreateCellStyle(bool isHeader, string styleAttr, bool isDate)
			{
				string key = $"{isHeader}|{styleAttr}|{isDate}";
				if (_styleCache.TryGetValue(key, out uint existing))
				{
					return existing;
				}

				bool isBold = isHeader;
				bool isItalic = false;
				HorizontalAlignmentValues? alignment = null;
				string bgHex = isHeader ? "C0C0C0" : null;

				if (!string.IsNullOrEmpty(styleAttr))
				{
					if (styleAttr.IndexOf("font-weight: bold", StringComparison.OrdinalIgnoreCase) >= 0 ||
						styleAttr.IndexOf("font-weight:bold", StringComparison.OrdinalIgnoreCase) >= 0 ||
						styleAttr.IndexOf("font-weight: 700", StringComparison.OrdinalIgnoreCase) >= 0 ||
						styleAttr.IndexOf("font-weight:700", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						isBold = true;
					}

					if (styleAttr.IndexOf("font-style: italic", StringComparison.OrdinalIgnoreCase) >= 0 ||
						styleAttr.IndexOf("font-style:italic", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						isItalic = true;
					}

					if (styleAttr.IndexOf("text-align: center", StringComparison.OrdinalIgnoreCase) >= 0 ||
						styleAttr.IndexOf("text-align:center", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						alignment = HorizontalAlignmentValues.Center;
					}
					else if (styleAttr.IndexOf("text-align: right", StringComparison.OrdinalIgnoreCase) >= 0 ||
							 styleAttr.IndexOf("text-align:right", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						alignment = HorizontalAlignmentValues.Right;
					}
					else if (styleAttr.IndexOf("text-align: left", StringComparison.OrdinalIgnoreCase) >= 0 ||
							 styleAttr.IndexOf("text-align:left", StringComparison.OrdinalIgnoreCase) >= 0)
					{
						alignment = HorizontalAlignmentValues.Left;
					}

					var bgMatch = Regex.Match(styleAttr, @"background(-color)?\s*:\s*(?<val>[^;]+)", RegexOptions.IgnoreCase);
					if (bgMatch.Success)
					{
						string parsedHex = NormalizeHexColor(bgMatch.Groups["val"].Value);
						if (!string.IsNullOrEmpty(parsedHex))
						{
							bgHex = parsedHex;
						}
					}
				}

				uint fontId = GetOrCreateFont(isBold, isItalic);
				uint fillId = GetOrCreateFill(bgHex);

				var cf = new CellFormat
				{
					NumberFormatId = isDate ? 14U : 0U,
					FontId = fontId,
					FillId = fillId,
					BorderId = 1U,
					ApplyFont = fontId > 0,
					ApplyFill = fillId > 0,
					ApplyBorder = true,
					ApplyNumberFormat = isDate
				};

				if (alignment.HasValue)
				{
					cf.ApplyAlignment = true;
					cf.Alignment = new Alignment { Horizontal = alignment.Value };
				}

				uint styleIdx = (uint)_cellFormats.ChildElements.Count;
				_cellFormats.AppendChild(cf);
				_styleCache[key] = styleIdx;
				return styleIdx;
			}

			private uint GetOrCreateFont(bool isBold, bool isItalic)
			{
				string key = $"{isBold}|{isItalic}";
				if (_fontCache.TryGetValue(key, out uint existing))
				{
					return existing;
				}

				var font = new Font();
				if (isBold) font.AppendChild(new Bold());
				if (isItalic) font.AppendChild(new Italic());
				font.AppendChild(new FontSize { Val = 11 });
				font.AppendChild(new FontName { Val = "Calibri" });

				uint idx = (uint)_fonts.ChildElements.Count;
				_fonts.AppendChild(font);
				_fontCache[key] = idx;
				return idx;
			}

			private uint GetOrCreateFill(string rgbHex)
			{
				string key = rgbHex ?? "";
				if (_fillCache.TryGetValue(key, out uint existing))
				{
					return existing;
				}

				var fill = new Fill(
					new PatternFill(
						new ForegroundColor { Rgb = new HexBinaryValue("FF" + key) }
					)
					{ PatternType = PatternValues.Solid }
				);

				uint idx = (uint)_fills.ChildElements.Count;
				_fills.AppendChild(fill);
				_fillCache[key] = idx;
				return idx;
			}

			public Stylesheet Build()
			{
				_fonts.Count = (uint)_fonts.ChildElements.Count;
				_fills.Count = (uint)_fills.ChildElements.Count;
				_borders.Count = (uint)_borders.ChildElements.Count;
				_cellFormats.Count = (uint)_cellFormats.ChildElements.Count;

				return new Stylesheet(_fonts, _fills, _borders, _cellFormats);
			}
		}

		private sealed class SharedStringBuilder
		{
			private readonly Dictionary<string, int> _indexMap = new Dictionary<string, int>(StringComparer.Ordinal);
			private readonly List<string> _strings = new List<string>();

			public int GetOrAdd(string value)
			{
				value = value ?? string.Empty;
				if (_indexMap.TryGetValue(value, out int existing))
				{
					return existing;
				}

				int idx = _strings.Count;
				_strings.Add(value);
				_indexMap[value] = idx;
				return idx;
			}

			public void WriteTo(WorkbookPart workbookPart)
			{
				if (_strings.Count == 0) return;

				var sstPart = workbookPart.AddNewPart<SharedStringTablePart>();
				var sst = new SharedStringTable
				{
					Count = (uint)_strings.Count,
					UniqueCount = (uint)_strings.Count
				};

				foreach (var s in _strings)
				{
					sst.AppendChild(new SharedStringItem(new Text(s) { Space = SpaceProcessingModeValues.Preserve }));
				}

				sstPart.SharedStringTable = sst;
				sstPart.SharedStringTable.Save();
			}
		}

		private sealed class WorksheetContext
		{
			public Dictionary<int, Dictionary<int, Cell>> RowCells { get; } = new Dictionary<int, Dictionary<int, Cell>>();
			public Dictionary<int, double> RowHeights { get; } = new Dictionary<int, double>();
			public Dictionary<int, double> ColumnWidths { get; } = new Dictionary<int, double>();
			public List<string> MergeRefs { get; } = new List<string>();
			public List<ImagePlacement> Images { get; } = new List<ImagePlacement>();
		}

		private sealed class ImagePlacement
		{
			public byte[] Data { get; set; }
			public string Extension { get; set; }
			public int Col1 { get; set; }
			public int Row1 { get; set; }
			public int Col2 { get; set; }
			public int Row2 { get; set; }
		}

		public Result<byte[]> Convert(string html)
		{
			if (string.IsNullOrEmpty(html))
			{
				return Result<byte[]>.Failure("HTML content cannot be null or empty.");
			}

			try
			{
				var htmlDoc = new HtmlDocument();
				htmlDoc.LoadHtml(html);

				using (var ms = new MemoryStream())
				{
					using (var doc = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook, true))
					{
						var workbookPart = doc.AddWorkbookPart();
						workbookPart.Workbook = new Workbook();
						var sheetsElement = workbookPart.Workbook.AppendChild(new Sheets());

						var styles = new StyleBuilder();
						var sharedStrings = new SharedStringBuilder();
						var existingSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

						var tableNodes = htmlDoc.DocumentNode.SelectNodes("//table");
						uint nextSheetId = 1;

						if (tableNodes == null || tableNodes.Count == 0)
						{
							var ctx = new WorksheetContext();
							string plainText = HtmlEntity.DeEntitize(htmlDoc.DocumentNode.InnerText)?.Trim() ?? string.Empty;

							var cell = CreateStringCell(0, 0, plainText, styles.WrapTextStyleIndex, sharedStrings);
							SetCell(ctx, 0, 0, cell);
							ctx.ColumnWidths[0] = 40;

							var allImgNodes = htmlDoc.DocumentNode.SelectNodes("//img");
							if (allImgNodes != null && allImgNodes.Count > 0)
							{
								var images = new List<(byte[] Data, string Extension)>();
								foreach (var imgNode in allImgNodes)
								{
									var imageData = ExtractImageData(imgNode);
									if (imageData.HasValue)
									{
										images.Add(imageData.Value);
									}
								}
								if (images.Count > 0)
								{
									AddImagesBelowRow(images, ctx, 1);
								}
							}

							string sheetName = SanitizeSheetName("Sheet1", existingSheetNames);
							WriteWorksheet(workbookPart, sheetsElement, sheetName, nextSheetId++, ctx);
						}
						else
						{
							int sheetIndex = 1;
							for (int tIdx = 0; tIdx < tableNodes.Count; tIdx++)
							{
								var tableNode = tableNodes[tIdx];
								string sheetName = tableNode.GetAttributeValue("name", "");
								if (string.IsNullOrEmpty(sheetName))
								{
									var captionNode = tableNode.SelectSingleNode(".//caption");
									if (captionNode != null)
									{
										sheetName = HtmlEntity.DeEntitize(captionNode.InnerText)?.Trim();
									}
								}

								if (string.IsNullOrEmpty(sheetName))
								{
									sheetName = $"Sheet{sheetIndex++}";
								}

								sheetName = SanitizeSheetName(sheetName, existingSheetNames);

								var ctx = new WorksheetContext();
								int lastDataRow = ProcessTableToContext(tableNode, ctx, styles, sharedStrings);

								if (tIdx == 0)
								{
									var imagesBefore = CollectImagesFromSiblings(tableNode, false, null);
									if (imagesBefore.Count > 0)
									{
										int nextRow = AddImagesBelowRow(imagesBefore, ctx, lastDataRow + 1);
										lastDataRow = nextRow - 1;
									}
								}

								var imagesAfter = CollectImagesFromSiblings(tableNode, true, tIdx < tableNodes.Count - 1 ? tableNodes[tIdx + 1] : null);
								if (imagesAfter.Count > 0)
								{
									AddImagesBelowRow(imagesAfter, ctx, lastDataRow + 1);
								}

								WriteWorksheet(workbookPart, sheetsElement, sheetName, nextSheetId++, ctx);
							}
						}

						var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
						stylesPart.Stylesheet = styles.Build();
						stylesPart.Stylesheet.Save();

						sharedStrings.WriteTo(workbookPart);
						workbookPart.Workbook.Save();
					}

					return Result<byte[]>.Success(ms.ToArray());
				}
			}
			catch (Exception ex)
			{
				return Result<byte[]>.Failure($"HTML to Excel conversion failed: {ex.Message}");
			}
		}

		private int ProcessTableToContext(
			HtmlNode tableNode,
			WorksheetContext ctx,
			StyleBuilder styles,
			SharedStringBuilder sharedStrings)
		{
			var rows = tableNode.SelectNodes(".//tr");
			if (rows == null || rows.Count == 0) return 0;

			var occupied = new HashSet<(int r, int c)>();
			var cellImagesWithCoords = new List<(HtmlNode ImgNode, int RowIndex, int ColIndex, int ColSpan, int RowSpan)>();

			for (int rIndex = 0; rIndex < rows.Count; rIndex++)
			{
				var rowNode = rows[rIndex];
				var cells = rowNode.SelectNodes("th|td");
				if (cells == null) continue;

				int cIndex = 0;
				foreach (var cellNode in cells)
				{
					while (occupied.Contains((rIndex, cIndex)))
					{
						cIndex++;
					}

					int colspan = Math.Max(1, cellNode.GetAttributeValue("colspan", 1));
					int rowspan = Math.Max(1, cellNode.GetAttributeValue("rowspan", 1));

					if (colspan > 1 || rowspan > 1)
					{
						int lastRow = rIndex + rowspan - 1;
						int lastCol = cIndex + colspan - 1;
						for (int r = rIndex; r <= lastRow; r++)
						{
							for (int c = cIndex; c <= lastCol; c++)
							{
								occupied.Add((r, c));
							}
						}

						string mergeRef = $"{GetCellReference(rIndex, cIndex)}:{GetCellReference(lastRow, lastCol)}";
						ctx.MergeRefs.Add(mergeRef);
					}
					else
					{
						occupied.Add((rIndex, cIndex));
					}

					var imgNodes = cellNode.SelectNodes(".//img");
					if (imgNodes != null)
					{
						foreach (var imgNode in imgNodes)
						{
							cellImagesWithCoords.Add((imgNode, rIndex, cIndex, colspan, rowspan));
						}
					}

					bool isHeader = cellNode.Name.Equals("th", StringComparison.OrdinalIgnoreCase);
					string text = HtmlEntity.DeEntitize(cellNode.InnerText)?.Trim() ?? string.Empty;
					string styleAttr = cellNode.GetAttributeValue("style", "");

					var cell = CreateTypedCell(rIndex, cIndex, text, isHeader, styleAttr, styles, sharedStrings);
					SetCell(ctx, rIndex, cIndex, cell);

					// Track estimated auto-fit column width for single-column cells
					if (colspan == 1)
					{
						double width = Math.Min(60, Math.Max(10, text.Length + 4));
						if (!ctx.ColumnWidths.TryGetValue(cIndex, out double currentWidth) || width > currentWidth)
						{
							ctx.ColumnWidths[cIndex] = width;
						}
					}

					cIndex += colspan;
				}
			}

			// Embed cell-anchored images
			foreach (var (imgNode, rowIdx, colIdx, colSpan, rowSpan) in cellImagesWithCoords)
			{
				var imageData = ExtractImageData(imgNode);
				if (!imageData.HasValue) continue;

				int imgHeightPx = 200;
				if (ImageHelper.TryGetImageDimensions(imageData.Value.Data, out _, out int h))
				{
					imgHeightPx = h;
				}

				for (int r = rowIdx; r < rowIdx + rowSpan; r++)
				{
					double neededHeight = Math.Max(15, (imgHeightPx * 0.75) / rowSpan);
					if (!ctx.RowHeights.TryGetValue(r, out double currentH) || neededHeight > currentH)
					{
						ctx.RowHeights[r] = neededHeight;
					}
				}

				ctx.Images.Add(new ImagePlacement
				{
					Data = imageData.Value.Data,
					Extension = imageData.Value.Extension,
					Col1 = colIdx,
					Row1 = rowIdx,
					Col2 = colIdx + colSpan,
					Row2 = rowIdx + rowSpan
				});
			}

			return rows.Count - 1;
		}

		private static int AddImagesBelowRow(List<(byte[] Data, string Extension)> images, WorksheetContext ctx, int startRow)
		{
			int currentRow = startRow;
			foreach (var (data, ext) in images)
			{
				int imgWidthPx = 300;
				int imgHeightPx = 200;
				if (ImageHelper.TryGetImageDimensions(data, out int w, out int h))
				{
					imgWidthPx = w;
					imgHeightPx = h;
				}

				const int maxWidth = 800;
				if (imgWidthPx > maxWidth)
				{
					double ratio = (double)maxWidth / imgWidthPx;
					imgWidthPx = maxWidth;
					imgHeightPx = (int)(imgHeightPx * ratio);
				}

				int colSpan = Math.Max(1, (imgWidthPx / 64) + 1);
				int rowSpan = Math.Max(1, (imgHeightPx / 20) + 1);

				for (int r = currentRow; r < currentRow + rowSpan; r++)
				{
					double neededHeight = Math.Max(15, (imgHeightPx * 0.75) / rowSpan);
					if (!ctx.RowHeights.TryGetValue(r, out double currentH) || neededHeight > currentH)
					{
						ctx.RowHeights[r] = neededHeight;
					}
				}

				ctx.Images.Add(new ImagePlacement
				{
					Data = data,
					Extension = ext,
					Col1 = 0,
					Row1 = currentRow,
					Col2 = colSpan,
					Row2 = currentRow + rowSpan
				});

				currentRow += rowSpan + 1;
			}
			return currentRow;
		}

		private static void WriteWorksheet(
			WorkbookPart workbookPart,
			Sheets sheetsElement,
			string sheetName,
			uint sheetId,
			WorksheetContext ctx)
		{
			var wsPart = workbookPart.AddNewPart<WorksheetPart>();
			var worksheet = new Worksheet();

			// 1. Columns (must precede SheetData per OOXML spec)
			if (ctx.ColumnWidths.Count > 0)
			{
				var columns = new Columns();
				foreach (var kvp in ctx.ColumnWidths.OrderBy(k => k.Key))
				{
					uint colNum = (uint)(kvp.Key + 1);
					columns.AppendChild(new Column
					{
						Min = colNum,
						Max = colNum,
						Width = kvp.Value,
						CustomWidth = true
					});
				}
				worksheet.AppendChild(columns);
			}

			// 2. SheetData
			var sheetData = new SheetData();
			var allRowIndices = new SortedSet<int>(ctx.RowCells.Keys);
			foreach (int r in ctx.RowHeights.Keys)
			{
				allRowIndices.Add(r);
			}

			foreach (int rIdx in allRowIndices)
			{
				var row = new Row { RowIndex = (uint)(rIdx + 1) };
				if (ctx.RowHeights.TryGetValue(rIdx, out double height))
				{
					row.Height = height;
					row.CustomHeight = true;
				}

				if (ctx.RowCells.TryGetValue(rIdx, out var cellsDict))
				{
					foreach (var kvp in cellsDict.OrderBy(k => k.Key))
					{
						row.AppendChild(kvp.Value);
					}
				}

				sheetData.AppendChild(row);
			}
			worksheet.AppendChild(sheetData);

			// 3. MergeCells (must follow SheetData)
			if (ctx.MergeRefs.Count > 0)
			{
				var mergeCells = new MergeCells { Count = (uint)ctx.MergeRefs.Count };
				foreach (string mergeRef in ctx.MergeRefs)
				{
					mergeCells.AppendChild(new MergeCell { Reference = mergeRef });
				}
				worksheet.AppendChild(mergeCells);
			}

			// 4. Drawings / Images (must follow MergeCells)
			if (ctx.Images.Count > 0)
			{
				var drawingsPart = wsPart.AddNewPart<DrawingsPart>();
				var wsDrawing = new Xdr.WorksheetDrawing();

				uint picId = 1;
				foreach (var img in ctx.Images)
				{
					var imagePart = drawingsPart.AddImagePart(MapExtensionToPartType(img.Extension));
					using (var imgStream = new MemoryStream(img.Data))
					{
						imagePart.FeedData(imgStream);
					}
					string imgRelId = drawingsPart.GetIdOfPart(imagePart);

					uint currentId = picId++;
					var anchor = new Xdr.TwoCellAnchor(
						new Xdr.FromMarker(
							new Xdr.ColumnId(img.Col1.ToString(CultureInfo.InvariantCulture)),
							new Xdr.ColumnOffset("0"),
							new Xdr.RowId(img.Row1.ToString(CultureInfo.InvariantCulture)),
							new Xdr.RowOffset("0")
						),
						new Xdr.ToMarker(
							new Xdr.ColumnId(img.Col2.ToString(CultureInfo.InvariantCulture)),
							new Xdr.ColumnOffset("0"),
							new Xdr.RowId(img.Row2.ToString(CultureInfo.InvariantCulture)),
							new Xdr.RowOffset("0")
						),
						new Xdr.Picture(
							new Xdr.NonVisualPictureProperties(
								new Xdr.NonVisualDrawingProperties { Id = currentId, Name = $"Picture {currentId}" },
								new Xdr.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true })
							),
							new Xdr.BlipFill(
								new A.Blip { Embed = imgRelId },
								new A.Stretch(new A.FillRectangle())
							),
							new Xdr.ShapeProperties(
								new A.Transform2D(
									new A.Offset { X = 0L, Y = 0L },
									new A.Extents { Cx = 0L, Cy = 0L }
								),
								new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }
							)
						),
						new Xdr.ClientData()
					)
					{ EditAs = Xdr.EditAsValues.TwoCell };

					wsDrawing.AppendChild(anchor);
				}

				drawingsPart.WorksheetDrawing = wsDrawing;
				drawingsPart.WorksheetDrawing.Save();

				string drawingRelId = wsPart.GetIdOfPart(drawingsPart);
				worksheet.AppendChild(new Drawing { Id = drawingRelId });
			}

			wsPart.Worksheet = worksheet;
			wsPart.Worksheet.Save();

			sheetsElement.AppendChild(new Sheet
			{
				Id = workbookPart.GetIdOfPart(wsPart),
				SheetId = sheetId,
				Name = sheetName
			});
		}

		private static Cell CreateTypedCell(
			int rowIdx,
			int colIdx,
			string text,
			bool isHeader,
			string styleAttr,
			StyleBuilder styles,
			SharedStringBuilder sharedStrings)
		{
			string cellRef = GetCellReference(rowIdx, colIdx);

			if (string.IsNullOrEmpty(text))
			{
				uint emptyStyle = styles.GetOrCreateCellStyle(isHeader, styleAttr, isDate: false);
				return CreateStringCell(rowIdx, colIdx, string.Empty, emptyStyle, sharedStrings);
			}

			if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double dVal) &&
				!double.IsNaN(dVal) && !double.IsInfinity(dVal))
			{
				uint numStyle = styles.GetOrCreateCellStyle(isHeader, styleAttr, isDate: false);
				return new Cell
				{
					CellReference = cellRef,
					DataType = CellValues.Number,
					StyleIndex = numStyle,
					CellValue = new CellValue(dVal.ToString(CultureInfo.InvariantCulture))
				};
			}

			if (bool.TryParse(text, out bool bVal))
			{
				uint boolStyle = styles.GetOrCreateCellStyle(isHeader, styleAttr, isDate: false);
				return new Cell
				{
					CellReference = cellRef,
					DataType = CellValues.Boolean,
					StyleIndex = boolStyle,
					CellValue = new CellValue(bVal ? "1" : "0")
				};
			}

			if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dtVal))
			{
				uint dateStyle = styles.GetOrCreateCellStyle(isHeader, styleAttr, isDate: true);
				return new Cell
				{
					CellReference = cellRef,
					StyleIndex = dateStyle,
					CellValue = new CellValue(dtVal.ToOADate().ToString(CultureInfo.InvariantCulture))
				};
			}

			uint strStyle = styles.GetOrCreateCellStyle(isHeader, styleAttr, isDate: false);
			return CreateStringCell(rowIdx, colIdx, text, strStyle, sharedStrings);
		}

		private static Cell CreateStringCell(int rowIdx, int colIdx, string text, uint styleIndex, SharedStringBuilder sharedStrings)
		{
			int ssIdx = sharedStrings.GetOrAdd(text);
			return new Cell
			{
				CellReference = GetCellReference(rowIdx, colIdx),
				DataType = CellValues.SharedString,
				StyleIndex = styleIndex,
				CellValue = new CellValue(ssIdx.ToString(CultureInfo.InvariantCulture))
			};
		}

		private static void SetCell(WorksheetContext ctx, int rowIdx, int colIdx, Cell cell)
		{
			if (!ctx.RowCells.TryGetValue(rowIdx, out var rowDict))
			{
				rowDict = new Dictionary<int, Cell>();
				ctx.RowCells[rowIdx] = rowDict;
			}
			rowDict[colIdx] = cell;
		}

		private static List<(byte[] Data, string Extension)> CollectImagesFromSiblings(HtmlNode startNode, bool forward, HtmlNode stopAtNode = null)
		{
			var images = new List<(byte[] Data, string Extension)>();
			try
			{
				var sibling = forward ? startNode.NextSibling : startNode.PreviousSibling;
				var imgNodesFound = new List<HtmlNode>();

				while (sibling != null)
				{
					if (sibling == stopAtNode) break;
					if (sibling.Name != null && sibling.Name.Equals("table", StringComparison.OrdinalIgnoreCase)) break;

					if (sibling.Name != null && sibling.Name.Equals("img", StringComparison.OrdinalIgnoreCase))
					{
						imgNodesFound.Add(sibling);
					}
					else
					{
						var nestedImgs = sibling.SelectNodes(".//img");
						if (nestedImgs != null)
						{
							imgNodesFound.AddRange(nestedImgs);
						}
					}

					sibling = forward ? sibling.NextSibling : sibling.PreviousSibling;
				}

				if (!forward)
				{
					imgNodesFound.Reverse();
				}

				foreach (var imgNode in imgNodesFound)
				{
					var imageData = ExtractImageData(imgNode);
					if (imageData.HasValue)
					{
						images.Add(imageData.Value);
					}
				}
			}
			catch
			{
				// Ignore errors in image collection
			}

			return images;
		}

		private static (byte[] Data, string Extension)? ExtractImageData(HtmlNode imgNode)
		{
			string src = imgNode.GetAttributeValue("src", "");
			if (string.IsNullOrEmpty(src)) return null;

			try
			{
				byte[] imageBytes = ImageHelper.GetImageBytes(src);
				if (imageBytes != null && imageBytes.Length > 0)
				{
					string extension = "png";
					if (src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
					{
						var match = Regex.Match(src, @"data:image/(?<ext>[^;]+);base64,(?<data>.+)", RegexOptions.IgnoreCase);
						if (match.Success)
						{
							extension = match.Groups["ext"].Value.ToLowerInvariant();
						}
					}
					else
					{
						string pathOnly = src.Split('?')[0];
						extension = Path.GetExtension(pathOnly).TrimStart('.').ToLowerInvariant();
						if (string.IsNullOrEmpty(extension))
						{
							extension = "png";
						}
					}

					return (imageBytes, extension);
				}
			}
			catch
			{
				// Ignore individual image extraction errors
			}

			return null;
		}

		private static PartTypeInfo MapExtensionToPartType(string ext)
		{
			switch ((ext ?? "png").ToLowerInvariant())
			{
				case "jpeg":
				case "jpg":
					return ImagePartType.Jpeg;
				case "gif":
					return ImagePartType.Gif;
				case "bmp":
				case "x-bmp":
					return ImagePartType.Bmp;
				case "tiff":
				case "tif":
					return ImagePartType.Tiff;
				case "emf":
				case "x-emf":
					return ImagePartType.Emf;
				case "wmf":
				case "x-wmf":
					return ImagePartType.Wmf;
				default:
					return ImagePartType.Png;
			}
		}

		private static string NormalizeHexColor(string value)
		{
			if (string.IsNullOrEmpty(value)) return null;
			string hex = value.Trim();
			if (!hex.StartsWith("#")) return null;
			hex = hex.Substring(1);

			if (hex.Length == 3 && hex.All(IsHexDigit))
			{
				return new string(new[] { hex[0], hex[0], hex[1], hex[1], hex[2], hex[2] }).ToUpperInvariant();
			}

			if (hex.Length == 6 && hex.All(IsHexDigit))
			{
				return hex.ToUpperInvariant();
			}

			return null;
		}

		private static bool IsHexDigit(char c)
		{
			return (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
		}

		private static string GetCellReference(int rowIndex, int colIndex)
		{
			return GetColumnName(colIndex) + (rowIndex + 1).ToString(CultureInfo.InvariantCulture);
		}

		private static string GetColumnName(int colIndex)
		{
			int dividend = colIndex + 1;
			var sb = new StringBuilder();
			while (dividend > 0)
			{
				int modulo = (dividend - 1) % 26;
				sb.Insert(0, (char)('A' + modulo));
				dividend = (dividend - modulo) / 26;
			}
			return sb.ToString();
		}

		private static string SanitizeSheetName(string name, HashSet<string> existingNames)
		{
			if (string.IsNullOrEmpty(name)) name = "Sheet";

			string clean = Regex.Replace(name, @"[\\/\?\*\:\[\]]", "").Trim();
			if (string.IsNullOrEmpty(clean)) clean = "Sheet";

			if (clean.Length > 30)
			{
				clean = clean.Substring(0, 30);
			}

			string uniqueName = clean;
			int counter = 1;
			while (existingNames.Contains(uniqueName))
			{
				string suffix = $"({counter++})";
				uniqueName = clean.Length + suffix.Length > 30
					? clean.Substring(0, 30 - suffix.Length) + suffix
					: clean + suffix;
			}

			existingNames.Add(uniqueName);
			return uniqueName;
		}
	}
}
