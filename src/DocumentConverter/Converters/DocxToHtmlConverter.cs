namespace DocumentConverter.Converters
{
	using System;
	using System.Collections.Generic;
	using System.Globalization;
	using System.IO;
	using System.Linq;
	using System.Text;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Helpers;
	using DocumentConverter.Models;
	using DocumentFormat.OpenXml;
	using DocumentFormat.OpenXml.Packaging;
	using DocumentFormat.OpenXml.Wordprocessing;
	using A = DocumentFormat.OpenXml.Drawing;
	using V = DocumentFormat.OpenXml.Vml;

	/// <summary>
	/// Converts modern Word processing (.docx) documents to HTML format using DocumentFormat.OpenXml.
	/// </summary>
	public class DocxToHtmlConverter : IDocumentConverter
	{
		private readonly bool _includeHeaderFooter;
		private readonly bool _includeHtmlWrapper;

		public DocxToHtmlConverter(bool includeHeaderFooter = false, bool includeHtmlWrapper = false)
		{
			_includeHeaderFooter = includeHeaderFooter;
			_includeHtmlWrapper = includeHtmlWrapper;
		}

		/// <summary>
		/// Converts the given DOCX stream to an HTML string.
		/// </summary>
		/// <param name="stream">The DOCX document stream.</param>
		/// <returns>A successful result with the HTML string, or a failed result with an error message.</returns>
		public Result<string> Convert(Stream stream)
		{
			if (stream == null)
			{
				return Result<string>.Failure("DOCX conversion failed: Stream cannot be null.");
			}

			try
			{
				using (var buffer = new MemoryStream())
				{
					stream.CopyTo(buffer);
					buffer.Position = 0;

					using (var doc = WordprocessingDocument.Open(buffer, false))
					{
						var mainPart = doc.MainDocumentPart;
						if (mainPart?.Document?.Body == null)
						{
							return Result<string>.Failure("DOCX conversion failed: Document body not found.");
						}

						var htmlBuilder = new StringBuilder();

						if (_includeHtmlWrapper)
						{
							htmlBuilder.AppendLine("<!DOCTYPE html>");
							htmlBuilder.AppendLine("<html>");
							htmlBuilder.AppendLine("<head>");
							htmlBuilder.AppendLine("<meta charset=\"utf-8\" />");
							htmlBuilder.AppendLine("<title>Converted Word Document</title>");
							htmlBuilder.AppendLine("<style>");
							htmlBuilder.AppendLine("  body { font-family: -apple-system, BlinkMacSystemFont, \"Segoe UI\", Roboto, Helvetica, Arial, sans-serif; color: #334155; line-height: 1.6; padding: 20px; max-width: 800px; margin: 0 auto; }");
							htmlBuilder.AppendLine("  p { margin-bottom: 16px; text-align: justify; }");
							htmlBuilder.AppendLine("  td p, th p { margin: 0 0 8px 0; }");
							htmlBuilder.AppendLine("  td p:last-child, th p:last-child { margin: 0; }");
							htmlBuilder.AppendLine("  h1, h2, h3, h4, h5, h6 { color: #0f172a; margin-top: 24px; margin-bottom: 12px; font-weight: 600; }");
							htmlBuilder.AppendLine("  table { border-collapse: collapse; width: 100%; margin: 20px 0; }");
							htmlBuilder.AppendLine("  th, td { border: 1px solid #cbd5e1; padding: 10px; text-align: left; }");
							htmlBuilder.AppendLine("  th { background-color: #f1f5f9; font-weight: 600; }");
							htmlBuilder.AppendLine("  img { max-width: 100%; height: auto; display: block; margin: 24px auto; border-radius: 4px; }");
							htmlBuilder.AppendLine("</style>");
							htmlBuilder.AppendLine("</head>");
							htmlBuilder.AppendLine("<body>");
						}

						if (_includeHeaderFooter)
						{
							foreach (var headerPart in mainPart.HeaderParts)
							{
								if (headerPart.Header != null)
								{
									RenderBlockElements(headerPart.Header.ChildElements, headerPart, htmlBuilder);
								}
							}
						}

						RenderBlockElements(mainPart.Document.Body.ChildElements, mainPart, htmlBuilder);

						if (_includeHeaderFooter)
						{
							foreach (var footerPart in mainPart.FooterParts)
							{
								if (footerPart.Footer != null)
								{
									RenderBlockElements(footerPart.Footer.ChildElements, footerPart, htmlBuilder);
								}
							}
						}

						if (_includeHtmlWrapper)
						{
							htmlBuilder.AppendLine("</body>");
							htmlBuilder.AppendLine("</html>");
						}

						return Result<string>.Success(htmlBuilder.ToString());
					}
				}
			}
			catch (Exception ex)
			{
				return Result<string>.Failure($"DOCX conversion failed: {ex.Message}");
			}
		}

		private class ProcessedRun
		{
			public string Text { get; set; }
			public byte[] PictureBytes { get; set; }
			public string PictureMime { get; set; }
			public bool IsBold { get; set; }
			public bool IsItalic { get; set; }
			public bool IsUnderline { get; set; }
			public bool IsStrikeThrough { get; set; }
			public double FontSize { get; set; }
			public string FontFamily { get; set; }
			public string Color { get; set; }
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

		private void RenderBlockElements(OpenXmlElementList elements, OpenXmlPart ownerPart, StringBuilder sb)
		{
			foreach (var element in elements)
			{
				if (element is Paragraph paragraph)
				{
					RenderParagraph(paragraph, ownerPart, sb);
				}
				else if (element is Table table)
				{
					RenderTable(table, ownerPart, sb);
				}
				else if (element is SdtBlock sdtBlock && sdtBlock.SdtContentBlock != null)
				{
					RenderBlockElements(sdtBlock.SdtContentBlock.ChildElements, ownerPart, sb);
				}
			}
		}

		private void RenderParagraph(Paragraph paragraph, OpenXmlPart ownerPart, StringBuilder sb)
		{
			string style = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
			string tag = "p";

			if (!string.IsNullOrEmpty(style) && style.StartsWith("Heading", StringComparison.OrdinalIgnoreCase))
			{
				char num = style[style.Length - 1];
				if (char.IsDigit(num) && num >= '1' && num <= '6')
				{
					tag = $"h{num}";
				}
				else
				{
					tag = "h1";
				}
			}

			// Paragraph alignment mapping
			string alignStyle = "";
			var jc = paragraph.ParagraphProperties?.Justification?.Val?.Value;
			if (jc == JustificationValues.Center)
			{
				alignStyle = "text-align: center;";
			}
			else if (jc == JustificationValues.Right || jc == JustificationValues.End)
			{
				alignStyle = "text-align: right;";
			}
			else if (jc == JustificationValues.Both || jc == JustificationValues.Distribute)
			{
				alignStyle = "text-align: justify;";
			}

			string styleAttr = !string.IsNullOrEmpty(alignStyle) ? $" style=\"{alignStyle}\"" : "";

			var processedRuns = new List<ProcessedRun>();
			CollectRunsFromParagraph(paragraph.ChildElements, ownerPart, processedRuns);

			// Merge adjacent text runs with identical styles
			var mergedRuns = new List<ProcessedRun>();
			foreach (var run in processedRuns)
			{
				if (mergedRuns.Count > 0 && run.Text != null && mergedRuns[mergedRuns.Count - 1].Text != null)
				{
					var prev = mergedRuns[mergedRuns.Count - 1];
					if (prev.IsBold == run.IsBold &&
						prev.IsItalic == run.IsItalic &&
						prev.IsUnderline == run.IsUnderline &&
						prev.IsStrikeThrough == run.IsStrikeThrough &&
						Math.Abs(prev.FontSize - run.FontSize) < 0.01 &&
						prev.FontFamily == run.FontFamily &&
						prev.Color == run.Color)
					{
						prev.Text += run.Text;
						continue;
					}
				}
				mergedRuns.Add(run);
			}

			if (mergedRuns.Count == 0 && tag == "p")
			{
				return;
			}

			sb.Append($"<{tag}{styleAttr}>");

			foreach (var run in mergedRuns)
			{
				if (run.PictureBytes != null)
				{
					string base64 = System.Convert.ToBase64String(run.PictureBytes);
					sb.Append($"<img src=\"data:{run.PictureMime};base64,{base64}\" />");
				}
				else
				{
					var inlineStyles = new List<string>();
					if (!string.IsNullOrEmpty(run.Color)) inlineStyles.Add($"color: #{run.Color};");
					if (run.FontSize > 0) inlineStyles.Add($"font-size: {run.FontSize.ToString(CultureInfo.InvariantCulture)}pt;");
					if (!string.IsNullOrEmpty(run.FontFamily)) inlineStyles.Add($"font-family: '{SafeHtmlEncode(run.FontFamily)}', sans-serif;");

					string spanOpen = inlineStyles.Count > 0 ? $"<span style=\"{string.Join(" ", inlineStyles)}\">" : "";
					string spanClose = inlineStyles.Count > 0 ? "</span>" : "";

					string boldOpen = run.IsBold ? "<strong>" : "";
					string boldClose = run.IsBold ? "</strong>" : "";

					string italicOpen = run.IsItalic ? "<em>" : "";
					string italicClose = run.IsItalic ? "</em>" : "";

					string underlineOpen = run.IsUnderline ? "<u>" : "";
					string underlineClose = run.IsUnderline ? "</u>" : "";

					string strikeOpen = run.IsStrikeThrough ? "<del>" : "";
					string strikeClose = run.IsStrikeThrough ? "</del>" : "";

					sb.Append(spanOpen).Append(boldOpen).Append(italicOpen).Append(underlineOpen).Append(strikeOpen);

					string encodedText = SafeHtmlEncode(run.Text);
					encodedText = encodedText.Replace("\r\n", "<br/>").Replace("\n", "<br/>").Replace("\r", "<br/>");
					sb.Append(encodedText);

					sb.Append(strikeClose).Append(underlineClose).Append(italicClose).Append(boldClose).Append(spanClose);
				}
			}

			sb.AppendLine($"</{tag}>");
		}

		private void CollectRunsFromParagraph(OpenXmlElementList elements, OpenXmlPart ownerPart, List<ProcessedRun> output)
		{
			foreach (var element in elements)
			{
				if (element is Run run)
				{
					ExtractRun(run, ownerPart, output);
				}
				else if (element is Hyperlink hyperlink)
				{
					CollectRunsFromParagraph(hyperlink.ChildElements, ownerPart, output);
				}
				else if (element is SdtRun sdtRun && sdtRun.SdtContentRun != null)
				{
					CollectRunsFromParagraph(sdtRun.SdtContentRun.ChildElements, ownerPart, output);
				}
				else if (element is InsertedRun insertedRun)
				{
					CollectRunsFromParagraph(insertedRun.ChildElements, ownerPart, output);
				}
			}
		}

		private void ExtractRun(Run run, OpenXmlPart ownerPart, List<ProcessedRun> output)
		{
			// 1. Check for embedded pictures (DrawingML Blip and legacy VML ImageData)
			bool foundPicture = false;

			foreach (var blip in run.Descendants<A.Blip>())
			{
				string relId = blip.Embed?.Value;
				if (!string.IsNullOrEmpty(relId) && TryExtractImagePart(ownerPart, relId, out byte[] bytes, out string mime))
				{
					output.Add(new ProcessedRun { PictureBytes = bytes, PictureMime = mime });
					foundPicture = true;
				}
			}

			if (!foundPicture)
			{
				foreach (var vmlImg in run.Descendants<V.ImageData>())
				{
					string relId = vmlImg.RelationshipId?.Value;
					if (!string.IsNullOrEmpty(relId) && TryExtractImagePart(ownerPart, relId, out byte[] bytes, out string mime))
					{
						output.Add(new ProcessedRun { PictureBytes = bytes, PictureMime = mime });
						foundPicture = true;
					}
				}
			}

			// 2. Extract text and inline breaks
			var textBuilder = new StringBuilder();
			foreach (var child in run.ChildElements)
			{
				if (child is Text textElem)
				{
					textBuilder.Append(textElem.Text);
				}
				else if (child is Break || child is CarriageReturn)
				{
					textBuilder.Append('\n');
				}
				else if (child is TabChar)
				{
					textBuilder.Append('\t');
				}
			}

			if (textBuilder.Length == 0)
			{
				return;
			}

			string rawText = textBuilder.ToString();
			var clean = new StringBuilder(rawText.Length);
			for (int i = 0; i < rawText.Length; i++)
			{
				char c = rawText[i];
				if (c == '\x0b')
				{
					clean.Append('\n');
					continue;
				}
				if (char.IsControl(c) && c != '\t' && c != '\n' && c != '\r')
				{
					continue;
				}
				clean.Append(c);
			}

			string cleaned = clean.ToString();
			if (string.IsNullOrEmpty(cleaned))
			{
				return;
			}

			var rPr = run.RunProperties;
			bool isBold = rPr?.Bold != null && (rPr.Bold.Val == null || rPr.Bold.Val.Value);
			bool isItalic = rPr?.Italic != null && (rPr.Italic.Val == null || rPr.Italic.Val.Value);
			bool isUnderline = rPr?.Underline?.Val != null && rPr.Underline.Val.Value != UnderlineValues.None;
			bool isStrike = (rPr?.Strike != null && (rPr.Strike.Val == null || rPr.Strike.Val.Value)) ||
							(rPr?.DoubleStrike != null && (rPr.DoubleStrike.Val == null || rPr.DoubleStrike.Val.Value));

			string color = rPr?.Color?.Val?.Value;
			if (!string.IsNullOrEmpty(color) && color.Equals("auto", StringComparison.OrdinalIgnoreCase))
			{
				color = null;
			}

			double fontSize = 0;
			string szVal = rPr?.FontSize?.Val?.Value;
			if (!string.IsNullOrEmpty(szVal) && double.TryParse(szVal, NumberStyles.Any, CultureInfo.InvariantCulture, out double halfPoints))
			{
				fontSize = halfPoints / 2.0;
			}

			string fontFamily = rPr?.RunFonts?.Ascii?.Value
				?? rPr?.RunFonts?.HighAnsi?.Value
				?? rPr?.RunFonts?.ComplexScript?.Value;

			output.Add(new ProcessedRun
			{
				Text = cleaned,
				IsBold = isBold,
				IsItalic = isItalic,
				IsUnderline = isUnderline,
				IsStrikeThrough = isStrike,
				Color = color,
				FontSize = fontSize,
				FontFamily = fontFamily
			});
		}

		private static bool TryExtractImagePart(OpenXmlPart ownerPart, string relId, out byte[] processedBytes, out string mimeType)
		{
			processedBytes = null;
			mimeType = null;

			if (ownerPart == null || string.IsNullOrEmpty(relId))
			{
				return false;
			}

			try
			{
				if (ownerPart.TryGetPartById(relId, out OpenXmlPart part) && part is ImagePart imagePart)
				{
					using (var partStream = imagePart.GetStream(FileMode.Open, FileAccess.Read))
					using (var ms = new MemoryStream())
					{
						partStream.CopyTo(ms);
						byte[] rawData = ms.ToArray();
						if (rawData.Length == 0)
						{
							return false;
						}

						string ext = Path.GetExtension(imagePart.Uri.OriginalString)?.TrimStart('.');
						if (string.IsNullOrEmpty(ext))
						{
							ext = GetExtensionFromContentType(imagePart.ContentType);
						}

						processedBytes = ImageHelper.ProcessImage(rawData, ext, out mimeType);
						return processedBytes != null && processedBytes.Length > 0;
					}
				}
			}
			catch
			{
				// Ignore unreadable or external relationship images
			}

			return false;
		}

		private static string GetExtensionFromContentType(string contentType)
		{
			if (string.IsNullOrEmpty(contentType)) return "png";
			switch (contentType.ToLowerInvariant())
			{
				case "image/jpeg":
				case "image/jpg":
					return "jpg";
				case "image/gif":
					return "gif";
				case "image/bmp":
					return "bmp";
				case "image/tiff":
					return "tiff";
				case "image/x-emf":
					return "emf";
				case "image/x-wmf":
					return "wmf";
				case "image/svg+xml":
					return "svg";
				case "image/webp":
					return "webp";
				default:
					return "png";
			}
		}

		private void RenderTable(Table table, OpenXmlPart ownerPart, StringBuilder sb)
		{
			var rows = table.Elements<TableRow>().ToList();
			if (rows.Count == 0) return;

			// Compute vertical merge rowspans cleanly across table rows
			var rowCells = new List<List<(TableCell Cell, int ColStart, int ColSpan)>>();
			foreach (var row in rows)
			{
				var cellsInfo = new List<(TableCell, int, int)>();
				int colCursor = 0;
				foreach (var cell in row.Elements<TableCell>())
				{
					int colSpan = cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1;
					if (colSpan < 1) colSpan = 1;
					cellsInfo.Add((cell, colCursor, colSpan));
					colCursor += colSpan;
				}
				rowCells.Add(cellsInfo);
			}

			sb.AppendLine("<table>");
			for (int r = 0; r < rowCells.Count; r++)
			{
				sb.AppendLine("  <tr>");
				foreach (var (cell, colStart, colSpan) in rowCells[r])
				{
					var vMerge = cell.TableCellProperties?.VerticalMerge;
					if (vMerge != null && (vMerge.Val == null || vMerge.Val.Value == MergedCellValues.Continue))
					{
						// Covered by a cell above with VerticalMerge = Restart
						continue;
					}

					int rowSpan = 1;
					if (vMerge != null && vMerge.Val != null && vMerge.Val.Value == MergedCellValues.Restart)
					{
						for (int nextR = r + 1; nextR < rowCells.Count; nextR++)
						{
							var matchingCell = rowCells[nextR].FirstOrDefault(c => c.ColStart == colStart && c.ColSpan == colSpan);
							if (matchingCell.Cell != null)
							{
								var nextVMerge = matchingCell.Cell.TableCellProperties?.VerticalMerge;
								if (nextVMerge != null && (nextVMerge.Val == null || nextVMerge.Val.Value == MergedCellValues.Continue))
								{
									rowSpan++;
									continue;
								}
							}
							break;
						}
					}

					string fill = cell.TableCellProperties?.Shading?.Fill?.Value;
					string bgStyle = (!string.IsNullOrEmpty(fill) && !fill.Equals("auto", StringComparison.OrdinalIgnoreCase))
						? $"background-color: #{fill};"
						: "";

					string spans = "";
					if (colSpan > 1) spans += $" colspan=\"{colSpan}\"";
					if (rowSpan > 1) spans += $" rowspan=\"{rowSpan}\"";

					sb.Append($"    <td{spans} style=\"{bgStyle}\">");
					RenderBlockElements(cell.ChildElements, ownerPart, sb);
					sb.AppendLine("</td>");
				}
				sb.AppendLine("  </tr>");
			}
			sb.AppendLine("</table>");
		}
	}
}
