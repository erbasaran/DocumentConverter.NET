namespace DocumentConverter.Converters
{
	using System;
	using System.Collections.Generic;
	using System.Globalization;
	using System.IO;
	using System.Text;
	using System.Text.RegularExpressions;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Helpers;
	using DocumentConverter.Models;
	using HtmlAgilityPack;
	using UglyToad.PdfPig.Content;
	using UglyToad.PdfPig.Core;
	using UglyToad.PdfPig.Fonts.Standard14Fonts;
	using UglyToad.PdfPig.Writer;

	/// <summary>
	/// Converts HTML content back to a PDF document using UglyToad.PdfPig.
	/// </summary>
	public class HtmlToPdfConverter : IHtmlToDocumentConverter
	{
		private const double MarginLeft = 50;
		private const double MarginRight = 50;
		private const double MarginTop = 50;
		private const double MarginBottom = 50;

		private sealed class ResolvedFont
		{
			public PdfDocumentBuilder.AddedFont Font { get; }
			public bool IsTrueType { get; }

			public ResolvedFont(PdfDocumentBuilder.AddedFont font, bool isTrueType)
			{
				Font = font;
				IsTrueType = isTrueType;
			}
		}

		private sealed class FontPalette
		{
			public ResolvedFont Regular { get; }
			public ResolvedFont Bold { get; }
			public ResolvedFont Italic { get; }

			public FontPalette(PdfDocumentBuilder builder)
			{
				Regular = RegisterFont(builder, isBold: false, isItalic: false, Standard14Font.Helvetica);
				Bold = RegisterFont(builder, isBold: true, isItalic: false, Standard14Font.HelveticaBold);
				Italic = RegisterFont(builder, isBold: false, isItalic: true, Standard14Font.HelveticaOblique);
			}

			private static ResolvedFont RegisterFont(PdfDocumentBuilder builder, bool isBold, bool isItalic, Standard14Font fallback)
			{
				try
				{
					byte[] fontBytes = CrossPlatformFontResolver.ResolveFontBytes("Arial", isBold, isItalic);
					if (fontBytes != null && fontBytes.Length > 0 && builder.CanUseTrueTypeFont(fontBytes, out _))
					{
						return new ResolvedFont(builder.AddTrueTypeFont(fontBytes), isTrueType: true);
					}
				}
				catch
				{
					// Fall back to built-in Standard14 PDF font
				}

				return new ResolvedFont(builder.AddStandard14Font(fallback), isTrueType: false);
			}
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

				using (var builder = new PdfDocumentBuilder())
				{
					var fonts = new FontPalette(builder);
					PdfPageBuilder page = builder.AddPage(PageSize.A4);
					double currentY = MarginTop;

					var bodyNode = htmlDoc.DocumentNode.SelectSingleNode("//body") ?? htmlDoc.DocumentNode;
					ProcessNodes(bodyNode.ChildNodes, builder, fonts, ref page, ref currentY);

					return Result<byte[]>.Success(builder.Build());
				}
			}
			catch (Exception ex)
			{
				return Result<byte[]>.Failure($"HTML to PDF conversion failed: {ex.Message}");
			}
		}

		private void ProcessNodes(
			HtmlNodeCollection nodes,
			PdfDocumentBuilder builder,
			FontPalette fonts,
			ref PdfPageBuilder page,
			ref double currentY)
		{
			if (nodes == null) return;

			double printableWidth = page.PageSize.Width - MarginLeft - MarginRight;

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

					DrawParagraph(text, fonts.Regular, 10, builder, ref page, ref currentY, printableWidth);
					continue;
				}

				string tagName = node.Name.ToLowerInvariant();

				if (tagName == "head" || tagName == "style" || tagName == "script")
				{
					continue;
				}

				// Explicit Page Divider handling for round-trip fidelity
				if (tagName == "div" && node.GetAttributeValue("class", "") == "page-divider")
				{
					page = builder.AddPage(PageSize.A4);
					currentY = MarginTop;
					continue;
				}

				switch (tagName)
				{
					case "h1":
					case "h2":
					case "h3":
					case "h4":
					case "h5":
					case "h6":
						{
							double size = 18;
							if (tagName == "h1") size = 20;
							else if (tagName == "h2") size = 16;
							else if (tagName == "h3") size = 14;
							else if (tagName == "h4") size = 12;
							else if (tagName == "h5" || tagName == "h6") size = 11;

							currentY += 8;
							string headingText = HtmlEntity.DeEntitize(node.InnerText)?.Trim() ?? string.Empty;
							DrawParagraph(headingText, fonts.Bold, size, builder, ref page, ref currentY, printableWidth);
							currentY += 6;
							break;
						}
					case "p":
					case "div":
						{
							currentY += 4;

							bool hasImages = node.SelectNodes(".//img") != null;
							if (hasImages)
							{
								ProcessNodes(node.ChildNodes, builder, fonts, ref page, ref currentY);
							}
							else
							{
								string styleAttr = node.GetAttributeValue("style", "");
								bool isBold = styleAttr.IndexOf("font-weight: bold", StringComparison.OrdinalIgnoreCase) >= 0 ||
											  styleAttr.IndexOf("font-weight:bold", StringComparison.OrdinalIgnoreCase) >= 0;
								var font = isBold ? fonts.Bold : fonts.Regular;
								string paragraphText = HtmlEntity.DeEntitize(node.InnerText)?.Trim() ?? string.Empty;

								DrawParagraph(paragraphText, font, 10, builder, ref page, ref currentY, printableWidth);
							}

							currentY += 4;
							break;
						}
					case "ul":
					case "ol":
						{
							int index = 1;
							var liNodes = node.SelectNodes(".//li");
							if (liNodes != null)
							{
								foreach (var li in liNodes)
								{
									string bullet = tagName == "ol"
										? $"{index++}. "
										: (fonts.Regular.IsTrueType ? "• " : "- ");
									string text = bullet + (HtmlEntity.DeEntitize(li.InnerText)?.Trim() ?? string.Empty);
									DrawParagraph(text, fonts.Regular, 10, builder, ref page, ref currentY, printableWidth, indent: 15);
								}
							}
							break;
						}
					case "table":
						{
							ProcessTableNode(node, builder, fonts, ref page, ref currentY, printableWidth);
							break;
						}
					case "img":
						{
							ProcessImageNode(node, builder, fonts, ref page, ref currentY, printableWidth);
							break;
						}
					case "br":
						{
							currentY += 12;
							break;
						}
					default:
						if (node.HasChildNodes)
						{
							ProcessNodes(node.ChildNodes, builder, fonts, ref page, ref currentY);
						}
						break;
				}
			}
		}

		private void DrawParagraph(
			string text,
			ResolvedFont font,
			double fontSize,
			PdfDocumentBuilder builder,
			ref PdfPageBuilder page,
			ref double currentY,
			double printableWidth,
			double indent = 0)
		{
			if (string.IsNullOrEmpty(text)) return;

			string safeText = SanitizeForFont(text, font);
			double drawWidth = printableWidth - indent;
			var lines = WrapText(safeText, font, fontSize, page, drawWidth);
			double lineHeight = fontSize * 1.25;

			foreach (var line in lines)
			{
				EnsureVerticalSpace(lineHeight, builder, ref page, ref currentY);
				double baselineY = page.PageSize.Height - (currentY + fontSize);
				page.SetTextAndFillColor(0, 0, 0);
				page.AddText(line, fontSize, new PdfPoint(MarginLeft + indent, baselineY), font.Font);
				currentY += lineHeight;
			}
		}

		private void ProcessTableNode(
			HtmlNode tableNode,
			PdfDocumentBuilder builder,
			FontPalette fonts,
			ref PdfPageBuilder page,
			ref double currentY,
			double printableWidth)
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
						colCount += Math.Max(1, cell.GetAttributeValue("colspan", 1));
					}
					maxCols = Math.Max(maxCols, colCount);
				}
			}

			if (maxCols == 0) return;

			double colWidth = printableWidth / maxCols;
			const double cellPadding = 4;
			const double tableFontSize = 9;

			currentY += 10;

			foreach (var row in rows)
			{
				var cells = row.SelectNodes("th|td");
				if (cells == null) continue;

				double maxRowHeight = 0;
				var cellLinesList = new List<List<string>>();

				for (int i = 0; i < cells.Count; i++)
				{
					var cell = cells[i];
					bool isHeader = cell.Name.Equals("th", StringComparison.OrdinalIgnoreCase);
					var font = isHeader ? fonts.Bold : fonts.Regular;
					int colspan = Math.Max(1, cell.GetAttributeValue("colspan", 1));
					double cellWidth = colWidth * colspan;

					string text = SanitizeForFont(HtmlEntity.DeEntitize(cell.InnerText)?.Trim() ?? string.Empty, font);
					var lines = WrapText(text, font, tableFontSize, page, cellWidth - (cellPadding * 2));
					cellLinesList.Add(lines);

					double cellHeight = (lines.Count * tableFontSize * 1.25) + (cellPadding * 2);

					var imgNodes = cell.SelectNodes(".//img");
					if (imgNodes != null)
					{
						foreach (var imgNode in imgNodes)
						{
							double imgHeight = GetImageHeightForCell(imgNode, cellWidth - (cellPadding * 2));
							cellHeight += imgHeight + 4;
						}
					}

					maxRowHeight = Math.Max(maxRowHeight, Math.Max(cellHeight, tableFontSize * 1.25 + cellPadding * 2));
				}

				if (cellLinesList.Count == 0) continue;

				EnsureVerticalSpace(maxRowHeight, builder, ref page, ref currentY);

				double currentX = MarginLeft;
				for (int i = 0; i < cells.Count; i++)
				{
					var cell = cells[i];
					bool isHeader = cell.Name.Equals("th", StringComparison.OrdinalIgnoreCase);
					var font = isHeader ? fonts.Bold : fonts.Regular;
					var lines = cellLinesList[i];
					int colspan = Math.Max(1, cell.GetAttributeValue("colspan", 1));
					double cellWidth = colWidth * colspan;

					// Draw cell border
					double rectBottomY = page.PageSize.Height - (currentY + maxRowHeight);
					page.SetStrokeColor(169, 169, 169);
					page.DrawRectangle(new PdfPoint(currentX, rectBottomY), cellWidth, maxRowHeight, 0.5);

					// Draw cell text
					double textY = currentY + cellPadding;
					double lineHeight = tableFontSize * 1.25;
					page.SetTextAndFillColor(0, 0, 0);
					foreach (var line in lines)
					{
						double baselineY = page.PageSize.Height - (textY + tableFontSize);
						page.AddText(line, tableFontSize, new PdfPoint(currentX + cellPadding, baselineY), font.Font);
						textY += lineHeight;
					}

					// Draw cell images below text
					var imgNodes = cell.SelectNodes(".//img");
					if (imgNodes != null)
					{
						double imgY = textY;
						foreach (var imgNode in imgNodes)
						{
							DrawImageInCell(imgNode, page, currentX + cellPadding, ref imgY, cellWidth - (cellPadding * 2));
						}
					}

					currentX += cellWidth;
				}

				currentY += maxRowHeight;
			}

			currentY += 10;
		}

		private void ProcessImageNode(
			HtmlNode node,
			PdfDocumentBuilder builder,
			FontPalette fonts,
			ref PdfPageBuilder page,
			ref double currentY,
			double printableWidth)
		{
			if (TryGetImageDimensions(node, out byte[] imageBytes, out double width, out double height))
			{
				try
				{
					if (width > printableWidth)
					{
						double ratio = printableWidth / width;
						width = printableWidth;
						height *= ratio;
					}

					double maxContentHeight = page.PageSize.Height - MarginTop - MarginBottom;
					if (height > maxContentHeight)
					{
						double ratio = maxContentHeight / height;
						height = maxContentHeight;
						width *= ratio;
					}

					currentY += 8;
					EnsureVerticalSpace(height, builder, ref page, ref currentY);

					var rect = new PdfRectangle(
						MarginLeft,
						page.PageSize.Height - (currentY + height),
						MarginLeft + width,
						page.PageSize.Height - currentY);

					AddImageToPage(page, imageBytes, rect);
					currentY += height + 8;
				}
				catch (Exception ex)
				{
					DrawParagraph($"[Image layout error: {ex.Message}]", fonts.Italic, 9, builder, ref page, ref currentY, printableWidth);
				}
			}
		}

		private static bool AddImageToPage(PdfPageBuilder page, byte[] imageBytes, PdfRectangle placementRect)
		{
			if (imageBytes == null || imageBytes.Length < 4) return false;

			// PNG signature: 89 50 4E 47
			if (imageBytes.Length >= 8 &&
				imageBytes[0] == 0x89 && imageBytes[1] == 0x50 && imageBytes[2] == 0x4E && imageBytes[3] == 0x47)
			{
				page.AddPng(imageBytes, placementRect);
				return true;
			}

			// JPEG signature: FF D8 FF
			if (imageBytes[0] == 0xFF && imageBytes[1] == 0xD8 && imageBytes[2] == 0xFF)
			{
				page.AddJpeg(imageBytes, placementRect);
				return true;
			}

			return false;
		}

		private static bool TryGetImageDimensions(HtmlNode node, out byte[] imageBytes, out double width, out double height)
		{
			imageBytes = null;
			width = 0;
			height = 0;

			string src = node.GetAttributeValue("src", "");
			if (string.IsNullOrEmpty(src)) return false;

			try
			{
				imageBytes = ImageHelper.GetImageBytes(src);

				if (imageBytes != null && imageBytes.Length > 0)
				{
					width = node.GetAttributeValue("width", 0);
					height = node.GetAttributeValue("height", 0);

					string styleAttr = node.GetAttributeValue("style", "");
					if (!string.IsNullOrEmpty(styleAttr))
					{
						var wMatch = Regex.Match(styleAttr, @"width\s*:\s*(?<val>\d+)px", RegexOptions.IgnoreCase);
						if (wMatch.Success) double.TryParse(wMatch.Groups["val"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out width);

						var hMatch = Regex.Match(styleAttr, @"height\s*:\s*(?<val>\d+)px", RegexOptions.IgnoreCase);
						if (hMatch.Success) double.TryParse(hMatch.Groups["val"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out height);
					}

					if (width <= 0 || height <= 0)
					{
						if (ImageHelper.TryGetImageDimensions(imageBytes, out int w, out int h))
						{
							width = w;
							height = h;
						}
						else
						{
							if (width <= 0) width = 300;
							if (height <= 0) height = 200;
						}
					}
					return true;
				}
			}
			catch
			{
				// Ignore invalid image dimensions
			}

			return false;
		}

		private static double GetImageHeightForCell(HtmlNode node, double cellWidth)
		{
			if (TryGetImageDimensions(node, out _, out double width, out double height))
			{
				if (width > cellWidth && width > 0)
				{
					double ratio = cellWidth / width;
					height *= ratio;
				}
				return height;
			}
			return 0;
		}

		private static void DrawImageInCell(HtmlNode node, PdfPageBuilder page, double x, ref double y, double cellWidth)
		{
			if (TryGetImageDimensions(node, out byte[] imageBytes, out double width, out double height))
			{
				if (width > cellWidth && width > 0)
				{
					double ratio = cellWidth / width;
					width = cellWidth;
					height *= ratio;
				}

				try
				{
					var rect = new PdfRectangle(
						x,
						page.PageSize.Height - (y + height),
						x + width,
						page.PageSize.Height - y);

					if (AddImageToPage(page, imageBytes, rect))
					{
						y += height + 4;
					}
				}
				catch
				{
					// Skip unsupported image formats in cell
				}
			}
		}

		private static double MeasureTextWidth(string text, ResolvedFont font, double fontSize, PdfPageBuilder page)
		{
			if (string.IsNullOrEmpty(text)) return 0;

			try
			{
				var letters = page.MeasureText(text, fontSize, PdfPoint.Origin, font.Font);
				if (letters == null || letters.Count == 0) return 0;
				return letters[letters.Count - 1].EndBaseLine.X - letters[0].StartBaseLine.X;
			}
			catch
			{
				// Conservative character-width fallback
				return text.Length * fontSize * 0.55;
			}
		}

		private static List<string> WrapText(string text, ResolvedFont font, double fontSize, PdfPageBuilder page, double maxWidth)
		{
			var lines = new List<string>();
			if (string.IsNullOrEmpty(text)) return lines;

			string[] words = text.Split(new[] { ' ', '\r', '\n', '\t' }, StringSplitOptions.RemoveEmptyEntries);
			if (words.Length == 0) return lines;

			var currentLine = new StringBuilder();

			foreach (var word in words)
			{
				int prevLen = currentLine.Length;
				if (prevLen > 0) currentLine.Append(' ');
				currentLine.Append(word);

				string testLine = currentLine.ToString();
				double width = MeasureTextWidth(testLine, font, fontSize, page);

				if (width > maxWidth)
				{
					if (prevLen > 0)
					{
						currentLine.Length = prevLen;
						lines.Add(currentLine.ToString());
						currentLine.Clear();
						currentLine.Append(word);
					}
					else
					{
						lines.Add(word);
						currentLine.Clear();
					}
				}
			}

			if (currentLine.Length > 0)
			{
				lines.Add(currentLine.ToString());
			}

			return lines;
		}

		private static void EnsureVerticalSpace(double heightNeeded, PdfDocumentBuilder builder, ref PdfPageBuilder page, ref double currentY)
		{
			double maxAvailableY = page.PageSize.Height - MarginBottom;
			if (currentY + heightNeeded > maxAvailableY && currentY > MarginTop)
			{
				page = builder.AddPage(PageSize.A4);
				currentY = MarginTop;
			}
		}

		private static string SanitizeForFont(string text, ResolvedFont font)
		{
			if (string.IsNullOrEmpty(text)) return text;

			if (font.IsTrueType)
			{
				return text;
			}

			// Standard14 built-in PDF fonts support WinAnsi (ASCII + basic Latin-1) only
			var sb = new StringBuilder(text.Length);
			foreach (char c in text)
			{
				if (c >= 0x20 && c <= 0x7E)
				{
					sb.Append(c);
				}
				else
				{
					switch (c)
					{
						case '\u2022': sb.Append('-'); break;
						case '\u2013':
						case '\u2014': sb.Append('-'); break;
						case '\u2018':
						case '\u2019': sb.Append('\''); break;
						case '\u201C':
						case '\u201D': sb.Append('"'); break;
						case '\u00A0': sb.Append(' '); break;
						case 'ğ': sb.Append('g'); break;
						case 'Ğ': sb.Append('G'); break;
						case 'ş': sb.Append('s'); break;
						case 'Ş': sb.Append('S'); break;
						case 'ı': sb.Append('i'); break;
						case 'İ': sb.Append('I'); break;
						default:
							if (c >= 0xA0 && c <= 0xFF)
							{
								sb.Append(c);
							}
							else if (!char.IsControl(c))
							{
								sb.Append('?');
							}
							break;
					}
				}
			}

			return sb.ToString();
		}
	}
}
