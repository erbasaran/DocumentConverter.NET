namespace DocumentConverter.Converters
{
	using System;
	using System.Globalization;
	using System.IO;
	using System.Linq;
	using System.Text.RegularExpressions;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Helpers;
	using DocumentConverter.Models;
	using DocumentFormat.OpenXml;
	using DocumentFormat.OpenXml.Packaging;
	using DocumentFormat.OpenXml.Wordprocessing;
	using HtmlAgilityPack;
	using A = DocumentFormat.OpenXml.Drawing;
	using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
	using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

	/// <summary>
	/// Converts HTML content back to Word document (.docx) format using DocumentFormat.OpenXml.
	/// </summary>
	public class HtmlToDocxConverter : IHtmlToDocumentConverter
	{
		private uint _drawingIdCounter;

		public Result<byte[]> Convert(string html)
		{
			if (string.IsNullOrEmpty(html))
			{
				return Result<byte[]>.Failure("HTML content cannot be null or empty.");
			}

			try
			{
				_drawingIdCounter = 1;

				var htmlDoc = new HtmlDocument();
				htmlDoc.LoadHtml(html);

				using (var ms = new MemoryStream())
				{
					using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
					{
						var mainPart = doc.AddMainDocumentPart();
						mainPart.Document = new Document();
						var body = mainPart.Document.AppendChild(new Body());

						EnsureHeadingStyles(mainPart);

						var bodyNode = htmlDoc.DocumentNode.SelectSingleNode("//body") ?? htmlDoc.DocumentNode;
						ProcessNodes(bodyNode.ChildNodes, body, mainPart);

						mainPart.Document.Save();
					}

					return Result<byte[]>.Success(ms.ToArray());
				}
			}
			catch (Exception ex)
			{
				return Result<byte[]>.Failure($"HTML to DOCX conversion failed: {ex.Message}");
			}
		}

		private static void EnsureHeadingStyles(MainDocumentPart mainPart)
		{
			var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
			var styles = new Styles();

			int[] headingHalfPointSizes = { 40, 32, 28, 24, 22, 20 };
			for (int level = 1; level <= 6; level++)
			{
				var style = new Style
				{
					Type = StyleValues.Paragraph,
					StyleId = $"Heading{level}"
				};
				style.Append(new StyleName { Val = $"heading {level}" });
				style.Append(new StyleRunProperties(
					new Bold(),
					new FontSize { Val = headingHalfPointSizes[level - 1].ToString(CultureInfo.InvariantCulture) }
				));
				styles.Append(style);
			}

			stylesPart.Styles = styles;
			stylesPart.Styles.Save();
		}

		private void ProcessNodes(HtmlNodeCollection nodes, OpenXmlCompositeElement container, MainDocumentPart mainPart)
		{
			if (nodes == null) return;

			foreach (var node in nodes)
			{
				if (node.NodeType == HtmlNodeType.Comment)
				{
					continue;
				}

				if (node.NodeType == HtmlNodeType.Text)
				{
					string text = HtmlEntity.DeEntitize(node.InnerText)?.Trim();
					if (string.IsNullOrEmpty(text)) continue;

					var p = container.AppendChild(new Paragraph());
					var run = p.AppendChild(new Run());
					run.AppendChild(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
					continue;
				}

				string tagName = node.Name.ToLowerInvariant();
				switch (tagName)
				{
					case "head":
					case "style":
					case "script":
						break;
					case "p":
					case "h1":
					case "h2":
					case "h3":
					case "h4":
					case "h5":
					case "h6":
					case "div":
						{
							var p = container.AppendChild(new Paragraph());
							ApplyParagraphStyles(node, p);
							if (tagName.Length == 2 && tagName[0] == 'h' && char.IsDigit(tagName[1]))
							{
								EnsureParagraphProperties(p).ParagraphStyleId = new ParagraphStyleId { Val = "Heading" + tagName.Substring(1) };
							}
							ProcessInlineNodes(node.ChildNodes, p, mainPart);
							break;
						}
					case "ul":
					case "ol":
						{
							ProcessList(node, container, mainPart, tagName == "ol");
							break;
						}
					case "table":
						{
							ProcessTable(node, container, mainPart);
							break;
						}
					case "img":
						{
							var p = container.AppendChild(new Paragraph());
							ProcessImageNode(node, p, mainPart);
							break;
						}
					case "br":
						{
							container.AppendChild(new Paragraph());
							break;
						}
					default:
						if (IsInlineElement(node))
						{
							var p = container.AppendChild(new Paragraph());
							ProcessInlineNode(node, p, mainPart, new TextStyle());
						}
						else
						{
							ProcessNodes(node.ChildNodes, container, mainPart);
						}
						break;
				}
			}
		}

		private void ProcessList(HtmlNode listNode, OpenXmlCompositeElement container, MainDocumentPart mainPart, bool isOrdered)
		{
			int index = 1;
			foreach (var li in listNode.SelectNodes(".//li") ?? Enumerable.Empty<HtmlNode>())
			{
				var p = container.AppendChild(new Paragraph());
				var run = p.AppendChild(new Run());
				string prefix = isOrdered ? $"{index++}. " : "• ";
				run.AppendChild(new Text(prefix) { Space = SpaceProcessingModeValues.Preserve });
				ProcessInlineNodes(li.ChildNodes, p, mainPart);
			}
		}

		private void ProcessTable(HtmlNode tableNode, OpenXmlCompositeElement container, MainDocumentPart mainPart)
		{
			var rows = tableNode.SelectNodes(".//tr");
			if (rows == null || rows.Count == 0) return;

			int maxCols = 0;
			foreach (var row in rows)
			{
				var cells = row.SelectNodes("th|td");
				if (cells != null)
				{
					int colCount = 0;
					foreach (var cell in cells)
					{
						int colspan = Math.Max(1, cell.GetAttributeValue("colspan", 1));
						colCount += colspan;
					}
					maxCols = Math.Max(maxCols, colCount);
				}
			}

			if (maxCols == 0) maxCols = 1;

			var table = new Table();
			var tblPr = new TableProperties(
				new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" },
				new TableBorders(
					new TopBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
					new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
					new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
					new RightBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
					new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" },
					new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "CBD5E1" }
				)
			);
			table.AppendChild(tblPr);

			var grid = new TableGrid();
			for (int c = 0; c < maxCols; c++)
			{
				grid.AppendChild(new GridColumn());
			}
			table.AppendChild(grid);

			foreach (var rowNode in rows)
			{
				var cellNodes = rowNode.SelectNodes("th|td");
				if (cellNodes == null) continue;

				var tableRow = new TableRow();

				foreach (var cellNode in cellNodes)
				{
					int colspan = Math.Max(1, cellNode.GetAttributeValue("colspan", 1));
					var tableCell = new TableCell();
					var tcPr = new TableCellProperties();

					if (colspan > 1)
					{
						tcPr.AppendChild(new GridSpan { Val = colspan });
					}

					string styleAttr = cellNode.GetAttributeValue("style", "");
					string bgHex = ExtractHexColor(styleAttr, @"background(-color)?\s*:\s*(?<val>[^;]+)");
					if (!string.IsNullOrEmpty(bgHex))
					{
						tcPr.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = bgHex });
					}

					tableCell.AppendChild(tcPr);

					bool isHeader = cellNode.Name.Equals("th", StringComparison.OrdinalIgnoreCase);
					var p = tableCell.AppendChild(new Paragraph());
					ApplyParagraphStyles(cellNode, p);

					var style = new TextStyle { IsBold = isHeader };
					ParseInlineStyle(styleAttr, style);

					if (cellNode.HasChildNodes)
					{
						ProcessInlineNodes(cellNode.ChildNodes, p, mainPart, style);
					}
					else
					{
						string text = HtmlEntity.DeEntitize(cellNode.InnerText);
						if (!string.IsNullOrEmpty(text))
						{
							var run = p.AppendChild(new Run());
							ApplyTextStyleToRun(run, style);
							run.AppendChild(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
						}
					}

					tableRow.AppendChild(tableCell);
				}

				table.AppendChild(tableRow);
			}

			container.AppendChild(table);
		}

		private void ProcessInlineNodes(HtmlNodeCollection nodes, Paragraph p, MainDocumentPart mainPart, TextStyle inheritedStyle = null)
		{
			if (nodes == null) return;
			var style = inheritedStyle ?? new TextStyle();

			foreach (var node in nodes)
			{
				ProcessInlineNode(node, p, mainPart, style);
			}
		}

		private void ProcessInlineNode(HtmlNode node, Paragraph p, MainDocumentPart mainPart, TextStyle currentStyle)
		{
			if (node.NodeType == HtmlNodeType.Comment)
			{
				return;
			}

			if (node.NodeType == HtmlNodeType.Text)
			{
				string text = HtmlEntity.DeEntitize(node.InnerText);
				if (string.IsNullOrEmpty(text)) return;

				var run = p.AppendChild(new Run());
				ApplyTextStyleToRun(run, currentStyle);
				run.AppendChild(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
				return;
			}

			string tagName = node.Name.ToLowerInvariant();
			switch (tagName)
			{
				case "strong":
				case "b":
					{
						var nextStyle = currentStyle.Clone();
						nextStyle.IsBold = true;
						ProcessInlineNodes(node.ChildNodes, p, mainPart, nextStyle);
						break;
					}
				case "em":
				case "i":
					{
						var nextStyle = currentStyle.Clone();
						nextStyle.IsItalic = true;
						ProcessInlineNodes(node.ChildNodes, p, mainPart, nextStyle);
						break;
					}
				case "u":
					{
						var nextStyle = currentStyle.Clone();
						nextStyle.IsUnderline = true;
						ProcessInlineNodes(node.ChildNodes, p, mainPart, nextStyle);
						break;
					}
				case "del":
				case "s":
				case "strike":
					{
						var nextStyle = currentStyle.Clone();
						nextStyle.IsStrikeThrough = true;
						ProcessInlineNodes(node.ChildNodes, p, mainPart, nextStyle);
						break;
					}
				case "span":
					{
						var nextStyle = currentStyle.Clone();
						ParseInlineStyle(node.GetAttributeValue("style", ""), nextStyle);
						ProcessInlineNodes(node.ChildNodes, p, mainPart, nextStyle);
						break;
					}
				case "br":
					{
						var run = p.AppendChild(new Run());
						run.AppendChild(new Break());
						break;
					}
				case "img":
					{
						ProcessImageNode(node, p, mainPart);
						break;
					}
				default:
					ProcessInlineNodes(node.ChildNodes, p, mainPart, currentStyle);
					break;
			}
		}

		private void ProcessImageNode(HtmlNode node, Paragraph p, MainDocumentPart mainPart)
		{
			string src = node.GetAttributeValue("src", "");
			if (string.IsNullOrEmpty(src)) return;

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
							extension = match.Groups["ext"].Value;
						}
					}
					else
					{
						string pathOnly = src.Split('?')[0];
						extension = Path.GetExtension(pathOnly).TrimStart('.');
						if (string.IsNullOrEmpty(extension))
						{
							extension = "png";
						}
					}

					var partType = MapExtensionToPartType(extension);
					var imagePart = mainPart.AddImagePart(partType);
					using (var imgStream = new MemoryStream(imageBytes))
					{
						imagePart.FeedData(imgStream);
					}
					string relId = mainPart.GetIdOfPart(imagePart);

					// Default width and height (EMU: English Metric Unit. 1 pixel = 9525 EMU)
					int widthPx = node.GetAttributeValue("width", 300);
					int heightPx = node.GetAttributeValue("height", 200);

					string styleAttr = node.GetAttributeValue("style", "");
					if (!string.IsNullOrEmpty(styleAttr))
					{
						var wMatch = Regex.Match(styleAttr, @"width\s*:\s*(?<val>\d+)px", RegexOptions.IgnoreCase);
						if (wMatch.Success) int.TryParse(wMatch.Groups["val"].Value, out widthPx);

						var hMatch = Regex.Match(styleAttr, @"height\s*:\s*(?<val>\d+)px", RegexOptions.IgnoreCase);
						if (hMatch.Success) int.TryParse(hMatch.Groups["val"].Value, out heightPx);
					}

					if (widthPx == 300 && heightPx == 200)
					{
						if (ImageHelper.TryGetImageDimensions(imageBytes, out int w, out int h))
						{
							widthPx = w;
							heightPx = h;
						}
					}

					long widthEmu = Math.Max(1, widthPx) * 9525L;
					long heightEmu = Math.Max(1, heightPx) * 9525L;

					uint id = _drawingIdCounter++;
					var drawing = CreateDrawingElement(relId, $"image_{id}.{extension}", id, widthEmu, heightEmu);

					var run = p.AppendChild(new Run());
					run.AppendChild(drawing);
				}
			}
			catch (Exception ex)
			{
				var run = p.AppendChild(new Run());
				run.RunProperties = new RunProperties(new Italic());
				run.AppendChild(new Text($"[Error loading image: {ex.Message}]") { Space = SpaceProcessingModeValues.Preserve });
			}
		}

		private static Drawing CreateDrawingElement(string relationshipId, string imageName, uint id, long widthEmu, long heightEmu)
		{
			return new Drawing(
				new DW.Inline(
					new DW.Extent { Cx = widthEmu, Cy = heightEmu },
					new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
					new DW.DocProperties { Id = id, Name = imageName },
					new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
					new A.Graphic(
						new A.GraphicData(
							new PIC.Picture(
								new PIC.NonVisualPictureProperties(
									new PIC.NonVisualDrawingProperties { Id = id, Name = imageName },
									new PIC.NonVisualPictureDrawingProperties()
								),
								new PIC.BlipFill(
									new A.Blip { Embed = relationshipId },
									new A.Stretch(new A.FillRectangle())
								),
								new PIC.ShapeProperties(
									new A.Transform2D(
										new A.Offset { X = 0L, Y = 0L },
										new A.Extents { Cx = widthEmu, Cy = heightEmu }
									),
									new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }
								)
							)
						)
						{ Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
					)
				)
				{
					DistanceFromTop = 0U,
					DistanceFromBottom = 0U,
					DistanceFromLeft = 0U,
					DistanceFromRight = 0U
				}
			);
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
				case "tiff":
				case "tif":
					return ImagePartType.Tiff;
				case "bmp":
					return ImagePartType.Bmp;
				default:
					return ImagePartType.Png;
			}
		}

		private static bool IsInlineElement(HtmlNode node)
		{
			string name = node.Name.ToLowerInvariant();
			return name == "span" || name == "strong" || name == "b" || name == "em" || name == "i" || name == "u" || name == "a" || name == "br" || name == "font" || name == "del" || name == "s";
		}

		private static ParagraphProperties EnsureParagraphProperties(Paragraph p)
		{
			if (p.ParagraphProperties == null)
			{
				p.PrependChild(new ParagraphProperties());
			}
			return p.ParagraphProperties;
		}

		private static void ApplyParagraphStyles(HtmlNode node, Paragraph p)
		{
			string style = node.GetAttributeValue("style", "");
			if (string.IsNullOrEmpty(style)) return;

			if (style.IndexOf("text-align: center", StringComparison.OrdinalIgnoreCase) >= 0 ||
				style.IndexOf("text-align:center", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				EnsureParagraphProperties(p).Justification = new Justification { Val = JustificationValues.Center };
			}
			else if (style.IndexOf("text-align: right", StringComparison.OrdinalIgnoreCase) >= 0 ||
					 style.IndexOf("text-align:right", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				EnsureParagraphProperties(p).Justification = new Justification { Val = JustificationValues.Right };
			}
			else if (style.IndexOf("text-align: justify", StringComparison.OrdinalIgnoreCase) >= 0 ||
					 style.IndexOf("text-align:justify", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				EnsureParagraphProperties(p).Justification = new Justification { Val = JustificationValues.Both };
			}
		}

		private static void ParseInlineStyle(string styleAttr, TextStyle style)
		{
			if (string.IsNullOrEmpty(styleAttr)) return;

			if (styleAttr.IndexOf("font-weight: bold", StringComparison.OrdinalIgnoreCase) >= 0 ||
				styleAttr.IndexOf("font-weight:bold", StringComparison.OrdinalIgnoreCase) >= 0 ||
				styleAttr.IndexOf("font-weight: 700", StringComparison.OrdinalIgnoreCase) >= 0 ||
				styleAttr.IndexOf("font-weight:700", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				style.IsBold = true;
			}
			if (styleAttr.IndexOf("font-style: italic", StringComparison.OrdinalIgnoreCase) >= 0 ||
				styleAttr.IndexOf("font-style:italic", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				style.IsItalic = true;
			}
			if (styleAttr.IndexOf("text-decoration: underline", StringComparison.OrdinalIgnoreCase) >= 0 ||
				styleAttr.IndexOf("text-decoration:underline", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				style.IsUnderline = true;
			}

			string colorHex = ExtractHexColor(styleAttr, @"(?<!background-)color\s*:\s*(?<val>[^;]+)");
			if (!string.IsNullOrEmpty(colorHex))
			{
				style.ColorHex = colorHex;
			}

			var sizeMatch = Regex.Match(styleAttr, @"font-size\s*:\s*(?<val>\d+(?:\.\d+)?)(?<unit>px|pt)", RegexOptions.IgnoreCase);
			if (sizeMatch.Success)
			{
				if (double.TryParse(sizeMatch.Groups["val"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double size))
				{
					style.FontSize = sizeMatch.Groups["unit"].Value.Equals("px", StringComparison.OrdinalIgnoreCase)
						? size * 0.75
						: size;
				}
			}
		}

		private static string ExtractHexColor(string styleAttr, string pattern)
		{
			if (string.IsNullOrEmpty(styleAttr)) return null;
			var match = Regex.Match(styleAttr, pattern, RegexOptions.IgnoreCase);
			if (!match.Success) return null;

			string val = match.Groups["val"].Value.Trim();
			if (val.StartsWith("#"))
			{
				val = val.Substring(1);
			}

			if (val.Length == 3 && val.All(IsHexDigit))
			{
				return new string(new[] { val[0], val[0], val[1], val[1], val[2], val[2] }).ToUpperInvariant();
			}

			if (val.Length == 6 && val.All(IsHexDigit))
			{
				return val.ToUpperInvariant();
			}

			return null;
		}

		private static bool IsHexDigit(char c)
		{
			return (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
		}

		private static void ApplyTextStyleToRun(Run run, TextStyle style)
		{
			if (!style.HasAnyStyle) return;

			var rPr = new RunProperties();
			if (style.IsBold) rPr.AppendChild(new Bold());
			if (style.IsItalic) rPr.AppendChild(new Italic());
			if (style.IsUnderline) rPr.AppendChild(new Underline { Val = UnderlineValues.Single });
			if (style.IsStrikeThrough) rPr.AppendChild(new Strike());
			if (!string.IsNullOrEmpty(style.ColorHex)) rPr.AppendChild(new Color { Val = style.ColorHex });
			if (style.FontSize > 0)
			{
				int halfPoints = (int)Math.Round(style.FontSize * 2.0);
				string val = halfPoints.ToString(CultureInfo.InvariantCulture);
				rPr.AppendChild(new FontSize { Val = val });
				rPr.AppendChild(new FontSizeComplexScript { Val = val });
			}
			run.PrependChild(rPr);
		}

		private class TextStyle
		{
			public bool IsBold { get; set; }
			public bool IsItalic { get; set; }
			public bool IsUnderline { get; set; }
			public bool IsStrikeThrough { get; set; }
			public string ColorHex { get; set; }
			public double FontSize { get; set; }

			public bool HasAnyStyle =>
				IsBold || IsItalic || IsUnderline || IsStrikeThrough || !string.IsNullOrEmpty(ColorHex) || FontSize > 0;

			public TextStyle Clone()
			{
				return new TextStyle
				{
					IsBold = this.IsBold,
					IsItalic = this.IsItalic,
					IsUnderline = this.IsUnderline,
					IsStrikeThrough = this.IsStrikeThrough,
					ColorHex = this.ColorHex,
					FontSize = this.FontSize
				};
			}
		}
	}
}
