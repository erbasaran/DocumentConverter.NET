namespace DocumentConverter.Tests
{
	using System;
	using System.IO;
	using System.Linq;
	using System.Text;
	using DocumentFormat.OpenXml;
	using DocumentFormat.OpenXml.Packaging;
	using DocumentFormat.OpenXml.Spreadsheet;
	using DocumentFormat.OpenXml.Validation;
	using DocumentFormat.OpenXml.Wordprocessing;
	using Xunit;
	using WpParagraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;
	using WpParagraphProperties = DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties;
	using WpRun = DocumentFormat.OpenXml.Wordprocessing.Run;
	using WpRunProperties = DocumentFormat.OpenXml.Wordprocessing.RunProperties;
	using WpTable = DocumentFormat.OpenXml.Wordprocessing.Table;
	using WpTableCell = DocumentFormat.OpenXml.Wordprocessing.TableCell;
	using WpTableRow = DocumentFormat.OpenXml.Wordprocessing.TableRow;
	using WpText = DocumentFormat.OpenXml.Wordprocessing.Text;
	using WpBold = DocumentFormat.OpenXml.Wordprocessing.Bold;
	using WpFontSize = DocumentFormat.OpenXml.Wordprocessing.FontSize;

	public class NonClosingMemoryStream : MemoryStream
	{
		public override void Close()
		{
			// Do not close
		}

		protected override void Dispose(bool disposing)
		{
			// Do not dispose
		}

		public void ReallyDispose()
		{
			base.Dispose(true);
		}
	}

	public class ConversionTests
	{
		private string GetWorkspaceRoot()
		{
			string? root = AppDomain.CurrentDomain.BaseDirectory;
			while (!string.IsNullOrEmpty(root))
			{
				if (File.Exists(Path.Combine(root, "DocumentConverter.slnx")))
				{
					return root;
				}
				string? parent = Path.GetDirectoryName(root);
				if (string.IsNullOrEmpty(parent)) break;
				root = parent;
			}
			throw new FileNotFoundException("Workspace root with solution not found.");
		}

		private string GetTestFilePath(string fileName)
		{
			string root = GetWorkspaceRoot();
			string filesPath = Path.Combine(root, "tests", "DocumentConverter.Tests", "Files", fileName);
			if (File.Exists(filesPath))
			{
				return filesPath;
			}
			return Path.Combine(root, fileName);
		}

		[Fact]
		public void TestConvertDocToHtml()
		{
			string root = GetWorkspaceRoot();
			string docPath = GetTestFilePath("test.doc");
			string outputPath = Path.Combine(root, "test_doc_output.html");

			if (File.Exists(docPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(docPath);

				Assert.True(result.IsSuccess, $"Failed to convert DOC file: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.NotEmpty(result.Value);

				File.WriteAllText(outputPath, result.Value);
			}
		}

		[Fact]
		public void TestConvertDoc2ToHtml()
		{
			string root = GetWorkspaceRoot();
			string docPath = GetTestFilePath("test2.doc");
			string outputPath = Path.Combine(root, "test2_doc_output.html");

			if (File.Exists(docPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(docPath);

				Assert.True(result.IsSuccess, $"Failed to convert DOC2 file: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.NotEmpty(result.Value);

				File.WriteAllText(outputPath, result.Value);
			}
		}

		[Fact]
		public void TestConvertDocToHtmlWithHeaderFooter()
		{
			string root = GetWorkspaceRoot();
			string docPath = GetTestFilePath("test.doc");
			string outputPath = Path.Combine(root, "test_doc_header_footer_output.html");

			if (File.Exists(docPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(docPath, includeHeaderFooter: true);

				Assert.True(result.IsSuccess, $"Failed to convert DOC file with header/footer: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.NotEmpty(result.Value);

				File.WriteAllText(outputPath, result.Value);
			}
		}

		[Fact]
		public void TestConvertXlsToHtml()
		{
			string root = GetWorkspaceRoot();
			string xlsPath = GetTestFilePath("test.xls");
			string outputPath = Path.Combine(root, "test_xls_output.html");

			if (File.Exists(xlsPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(xlsPath);

				Assert.True(result.IsSuccess, $"Failed to convert XLS file: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.NotEmpty(result.Value);

				File.WriteAllText(outputPath, result.Value);
			}
		}

		[Fact]
		public void TestConvertDocxToHtml()
		{
			var ms = new NonClosingMemoryStream();
			try
			{
				using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
				{
					var mainPart = doc.AddMainDocumentPart();
					mainPart.Document = new Document(new Body());
					var body = mainPart.Document.Body!;

					var p1 = new WpParagraph(
						new WpParagraphProperties(new Justification { Val = JustificationValues.Center }),
						new WpRun(
							new WpRunProperties(new WpBold(), new WpFontSize { Val = "28" }),
							new WpText("Hello World from DOCX")
						)
					);
					body.AppendChild(p1);

					var table = new WpTable(
						new WpTableRow(
							new WpTableCell(new WpParagraph(new WpRun(new WpText("Cell 1-1")))),
							new WpTableCell(new WpParagraph(new WpRun(new WpText("Cell 1-2"))))
						),
						new WpTableRow(
							new WpTableCell(new WpParagraph(new WpRun(new WpText("Cell 2-1")))),
							new WpTableCell(new WpParagraph(new WpRun(new WpText("Cell 2-2"))))
						)
					);
					body.AppendChild(table);
					mainPart.Document.Save();
				}

				ms.Position = 0;

				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(ms, ".docx");

				Assert.True(result.IsSuccess, $"Failed to convert DOCX stream: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.Contains("Hello World from DOCX", result.Value);
				Assert.Contains("Cell 1-1", result.Value);
			}
			finally
			{
				ms.ReallyDispose();
			}
		}

		[Fact]
		public void TestConvertDocxToHtmlWithHeaderFooter()
		{
			var ms = new NonClosingMemoryStream();
			try
			{
				using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
				{
					var mainPart = doc.AddMainDocumentPart();
					mainPart.Document = new Document(new Body());
					var body = mainPart.Document.Body!;

					var headerPart = mainPart.AddNewPart<HeaderPart>();
					headerPart.Header = new DocumentFormat.OpenXml.Wordprocessing.Header(new WpParagraph(new WpRun(new WpText("Header Content"))));
					headerPart.Header.Save();

					var footerPart = mainPart.AddNewPart<FooterPart>();
					footerPart.Footer = new DocumentFormat.OpenXml.Wordprocessing.Footer(new WpParagraph(new WpRun(new WpText("Footer Content"))));
					footerPart.Footer.Save();

					body.AppendChild(new WpParagraph(new WpRun(new WpText("Body Content"))));
					body.AppendChild(new SectionProperties(
						new HeaderReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(headerPart) },
						new FooterReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(footerPart) }
					));
					mainPart.Document.Save();
				}

				ms.Position = 0;

				var service = new DocumentConverterService();

				// Test without header/footer (default)
				var resultDefault = service.ConvertToHtml(ms, ".docx");
				Assert.True(resultDefault.IsSuccess);
				Assert.Contains("Body Content", resultDefault.Value);
				Assert.DoesNotContain("Header Content", resultDefault.Value);
				Assert.DoesNotContain("Footer Content", resultDefault.Value);

				// Test with header/footer
				ms.Position = 0;
				var resultWithHeaderFooter = service.ConvertToHtml(ms, ".docx", includeHeaderFooter: true);
				Assert.True(resultWithHeaderFooter.IsSuccess);
				Assert.Contains("Body Content", resultWithHeaderFooter.Value);
				Assert.Contains("Header Content", resultWithHeaderFooter.Value);
				Assert.Contains("Footer Content", resultWithHeaderFooter.Value);
			}
			finally
			{
				ms.ReallyDispose();
			}
		}

		[Fact]
		public void TestConvertXlsxToHtml()
		{
			var ms = new NonClosingMemoryStream();
			try
			{
				using (var workbook = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook, true))
				{
					var wbPart = workbook.AddWorkbookPart();
					wbPart.Workbook = new Workbook();
					var wsPart = wbPart.AddNewPart<WorksheetPart>();

					var sheetData = new SheetData(
						new Row(
							new Cell { CellReference = "A1", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Header 1")) },
							new Cell { CellReference = "B1", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Header 2")) }
						) { RowIndex = 1 },
						new Row(
							new Cell { CellReference = "A2", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Data 1")) },
							new Cell { CellReference = "B2", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Data 2")) }
						) { RowIndex = 2 },
						new Row(
							new Cell { CellReference = "A3", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Merged Cell")) }
						) { RowIndex = 3 }
					);

					var mergeCells = new MergeCells(new MergeCell { Reference = "A3:B3" }) { Count = 1 };
					wsPart.Worksheet = new Worksheet(sheetData, mergeCells);
					wsPart.Worksheet.Save();

					var sheets = wbPart.Workbook.AppendChild(new Sheets());
					sheets.AppendChild(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1, Name = "TestSheet" });
					wbPart.Workbook.Save();
				}

				ms.Position = 0;

				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(ms, ".xlsx");

				Assert.True(result.IsSuccess, $"Failed to convert XLSX stream: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.Contains("Header 1", result.Value);
				Assert.Contains("Data 2", result.Value);
				Assert.Contains("Merged Cell", result.Value);
			}
			finally
			{
				ms.ReallyDispose();
			}
		}

		[Fact]
		public void TestXlsPictures()
		{
			string root = GetWorkspaceRoot();
			string xlsPath = GetTestFilePath("test.xls");

			if (File.Exists(xlsPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(xlsPath);

				Assert.True(result.IsSuccess, $"Failed to convert XLS file: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.DoesNotContain("<img src=\"data:", result.Value);

				File.WriteAllText(Path.Combine(root, "test_xls_output.html"), result.Value);
			}
		}

		[Fact]
		public void TestConvertPdfToHtml()
		{
			string root = GetWorkspaceRoot();
			string pdfPath = GetTestFilePath("test.pdf");
			string outputPath = Path.Combine(root, "test_pdf_output.html");

			if (File.Exists(pdfPath))
			{
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(pdfPath);

				Assert.True(result.IsSuccess, $"Failed to convert PDF file: {result.ErrorMessage}");
				Assert.NotNull(result.Value);
				Assert.NotEmpty(result.Value);

				File.WriteAllText(outputPath, result.Value);
			}
		}

		[Fact]
		public void TestMoveAndConvertFiles()
		{
			string root = GetWorkspaceRoot();
			string filesDir = Path.Combine(root, "tests", "DocumentConverter.Tests", "Files");
			string outputDir = Path.Combine(root, "output");

			Directory.CreateDirectory(filesDir);
			Directory.CreateDirectory(outputDir);

			// Move documents from root to Files directory
			string[] extensions = { ".doc", ".docx", ".xls", ".xlsx", ".pdf" };
			foreach (var file in Directory.GetFiles(root))
			{
				string ext = Path.GetExtension(file).ToLower();
				if (extensions.Contains(ext))
				{
					string dest = Path.Combine(filesDir, Path.GetFileName(file));
					if (File.Exists(dest)) File.Delete(dest);
					File.Move(file, dest);
				}
			}

			// Convert all files in Files directory to output folder
			var service = new DocumentConverterService();
			foreach (var file in Directory.GetFiles(filesDir))
			{
				string ext = Path.GetExtension(file).ToLower();
				if (extensions.Contains(ext))
				{
					var result = service.ConvertToHtml(file);
					Assert.True(result.IsSuccess, $"Failed to convert {Path.GetFileName(file)}: {result.ErrorMessage}");
					Assert.NotEmpty(result.Value);

					string extName = ext.TrimStart('.');
					string outputFileName = $"{Path.GetFileNameWithoutExtension(file)}_{extName}.html";
					string outputPath = Path.Combine(outputDir, outputFileName);
					File.WriteAllText(outputPath, result.Value);
				}
			}
		}

		[Fact]
		public void TestHtmlWrapperOption()
		{
			var ms = new NonClosingMemoryStream();
			try
			{
				using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
				{
					var mainPart = doc.AddMainDocumentPart();
					mainPart.Document = new Document(
						new Body(
							new WpParagraph(new WpRun(new WpText("Test paragraph content")))
						)
					);
					mainPart.Document.Save();
				}

				ms.Position = 0;

				var service = new DocumentConverterService();

				// 1. Test default behavior (should be false, no wrapper)
				var resultDefault = service.ConvertToHtml(ms, ".docx");
				Assert.True(resultDefault.IsSuccess);
				Assert.Contains("Test paragraph content", resultDefault.Value);
				Assert.DoesNotContain("<!DOCTYPE html>", resultDefault.Value);
				Assert.DoesNotContain("<html>", resultDefault.Value);
				Assert.DoesNotContain("</html>", resultDefault.Value);

				// 2. Test explicit true (should include wrapper)
				ms.Position = 0;
				var resultWrapped = service.ConvertToHtml(ms, ".docx", includeHtmlWrapper: true);
				Assert.True(resultWrapped.IsSuccess);
				Assert.Contains("Test paragraph content", resultWrapped.Value);
				Assert.Contains("<!DOCTYPE html>", resultWrapped.Value);
				Assert.Contains("<html>", resultWrapped.Value);
				Assert.Contains("</html>", resultWrapped.Value);
			}
			finally
			{
				ms.ReallyDispose();
			}
		}

		[Fact]
		public void TestHtmlToDocx()
		{
			string html = "<h1>Title</h1><p style=\"text-align: center;\">Paragraph with <strong>bold</strong> and <em>italic</em>.</p><p><img src=\"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=\" width=\"100\" height=\"100\" /></p>";
			var service = new DocumentConverterService();
			var result = service.ConvertFromHtml(html, ".docx");

			Assert.True(result.IsSuccess, $"Failed to convert HTML to DOCX: {result.ErrorMessage}");
			Assert.NotNull(result.Value);
			Assert.NotEmpty(result.Value);

			// Verify we can read it back
			using (var ms = new MemoryStream(result.Value))
			{
				var readResult = service.ConvertToHtml(ms, ".docx");
				Assert.True(readResult.IsSuccess);
				Assert.Contains("Title", readResult.Value);
				Assert.Contains("Paragraph with", readResult.Value);
				Assert.Contains("<img src=\"data:image/png;base64,", readResult.Value);
			}
		}

		[Fact]
		public void TestHtmlToExcel()
		{
			string html = "<table name=\"TestTable\"><tr><th>Header 1</th><th>Header 2</th></tr><tr><td>Row 1 Col 1</td><td>123.45</td></tr><tr><td colspan=\"2\">Merged cell content</td></tr></table>";
			var service = new DocumentConverterService();
			var result = service.ConvertFromHtml(html, ".xlsx");

			Assert.True(result.IsSuccess, $"Failed to convert HTML to Excel: {result.ErrorMessage}");
			Assert.NotNull(result.Value);
			Assert.NotEmpty(result.Value);

			// Verify we can read it back
			using (var ms = new MemoryStream(result.Value))
			{
				var readResult = service.ConvertToHtml(ms, ".xlsx");
				Assert.True(readResult.IsSuccess);
				Assert.Contains("Header 1", readResult.Value);
				Assert.True(readResult.Value.Contains("123.45") || readResult.Value.Contains("123,45"), $"Expected '123.45' or '123,45' in output, but got:\n{readResult.Value}");
				Assert.Contains("Merged cell content", readResult.Value);
			}
		}

		[Fact]
		public void TestHtmlToPdf()
		{
			string html = "<h1>PDF Title</h1><p>This is a PDF test paragraph.</p><div class=\"page-divider\"><span class=\"page-number\">Page 2</span></div><p>This is on page 2.</p>";
			var service = new DocumentConverterService();
			var result = service.ConvertFromHtml(html, ".pdf");

			Assert.True(result.IsSuccess, $"Failed to convert HTML to PDF: {result.ErrorMessage}");
			Assert.NotNull(result.Value);
			Assert.NotEmpty(result.Value);

			// Verify we can read it back
			using (var ms = new MemoryStream(result.Value))
			{
				var readResult = service.ConvertToHtml(ms, ".pdf");
				Assert.True(readResult.IsSuccess);
				Assert.Contains("PDF Title", readResult.Value);
				Assert.Contains("This is a PDF test paragraph.", readResult.Value);
				Assert.Contains("This is on page 2.", readResult.Value);
			}
		}

		[Fact]
		public void TestHtmlToPdfWithTableListAndImage()
		{
			string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";
			string html = $@"
				<h1>Report Heading</h1>
				<ul><li>First bullet item</li><li>Second bullet item</li></ul>
				<table>
					<tr><th>Col A</th><th>Col B</th></tr>
					<tr><td>Alpha Value</td><td>Beta Value</td></tr>
				</table>
				<p><img src=""data:image/png;base64,{pngBase64}"" width=""32"" height=""32"" /></p>";

			var service = new DocumentConverterService();
			var pdfResult = service.ConvertFromHtml(html, ".pdf");
			Assert.True(pdfResult.IsSuccess, $"Failed to convert rich HTML to PDF: {pdfResult.ErrorMessage}");
			Assert.NotEmpty(pdfResult.Value);

			using (var ms = new MemoryStream(pdfResult.Value))
			{
				var readResult = service.ConvertToHtml(ms, ".pdf");
				Assert.True(readResult.IsSuccess, $"Failed to read generated PDF: {readResult.ErrorMessage}");
				Assert.Contains("Report Heading", readResult.Value);
				Assert.Contains("First bullet item", readResult.Value);
				Assert.Contains("Alpha Value", readResult.Value);
				Assert.Contains("Beta Value", readResult.Value);
			}
		}

		[Fact]
		public void TestConvertLegacyBiffXlsStreamToHtml()
		{
			// Build a valid minimal BIFF2 .xls binary stream (BOF + LABEL + NUMBER + EOF)
			using (var ms = new MemoryStream())
			using (var bw = new BinaryWriter(ms, Encoding.ASCII, leaveOpen: true))
			{
				// BOF record (BIFF2: opcode 0x0009, len 4, version=0x0002, type=0x0010 worksheet)
				bw.Write((ushort)0x0009);
				bw.Write((ushort)4);
				bw.Write((ushort)0x0002);
				bw.Write((ushort)0x0010);

				// LABEL record at (0, 0): opcode 0x0004
				byte[] labelBytes = Encoding.ASCII.GetBytes("LegacyXlsHeader");
				bw.Write((ushort)0x0004);
				bw.Write((ushort)(8 + labelBytes.Length));
				bw.Write((ushort)0); // row
				bw.Write((ushort)0); // col
				bw.Write((byte)0);   // rgbAttr0
				bw.Write((byte)0);   // rgbAttr1
				bw.Write((byte)0);   // rgbAttr2
				bw.Write((byte)labelBytes.Length);
				bw.Write(labelBytes);

				// NUMBER record at (0, 1): opcode 0x0003
				bw.Write((ushort)0x0003);
				bw.Write((ushort)15);
				bw.Write((ushort)0); // row
				bw.Write((ushort)1); // col
				bw.Write((byte)0);   // rgbAttr0
				bw.Write((byte)0);   // rgbAttr1
				bw.Write((byte)0);   // rgbAttr2
				bw.Write(42.5d);

				// EOF record: opcode 0x000A, len 0
				bw.Write((ushort)0x000A);
				bw.Write((ushort)0);
				bw.Flush();

				ms.Position = 0;
				var service = new DocumentConverterService();
				var result = service.ConvertToHtml(ms, ".xls");

				Assert.True(result.IsSuccess, $"Failed to convert legacy XLS stream: {result.ErrorMessage}");
				Assert.Contains("LegacyXlsHeader", result.Value);
				Assert.Contains("42.5", result.Value);
			}
		}

		[Fact]
		public void TestRoundTripFile()
		{
			string root = GetWorkspaceRoot();
			string testHtml = "<h1>Roundtrip Title</h1><p>Hello from roundtrip test!</p>";
			string tempPath = Path.Combine(root, "temp_roundtrip.docx");

			var service = new DocumentConverterService();

			// HTML -> DOCX (File)
			var writeResult = service.ConvertFromHtml(testHtml, ".docx", tempPath);
			Assert.True(writeResult.IsSuccess, $"Failed to write roundtrip file: {writeResult.ErrorMessage}");
			Assert.True(File.Exists(tempPath));

			// DOCX -> HTML (File)
			var readResult = service.ConvertToHtml(tempPath);
			Assert.True(readResult.IsSuccess, $"Failed to read roundtrip file: {readResult.ErrorMessage}");
			Assert.Contains("Roundtrip Title", readResult.Value);
			Assert.Contains("Hello from roundtrip test!", readResult.Value);

			// Clean up
			try
			{
				if (File.Exists(tempPath)) File.Delete(tempPath);
			}
			catch { }
		}

		[Fact]
		public void TestConvertHtmlToDocumentsFromFiles()
		{
			string root = GetWorkspaceRoot();
			string htmlPath = GetTestFilePath("test.html");
			string outputDir = Path.Combine(root, "output");
			Directory.CreateDirectory(outputDir);

			if (File.Exists(htmlPath))
			{
				string htmlContent = File.ReadAllText(htmlPath);
				var service = new DocumentConverterService();

				// Convert to DOCX
				string docxPath = Path.Combine(outputDir, "test_html_output.docx");
				var docxResult = service.ConvertFromHtml(htmlContent, ".docx", docxPath);
				Assert.True(docxResult.IsSuccess, $"Failed to convert HTML to DOCX: {docxResult.ErrorMessage}");
				Assert.True(File.Exists(docxPath));

				// Convert to XLSX
				string xlsxPath = Path.Combine(outputDir, "test_html_output.xlsx");
				var xlsxResult = service.ConvertFromHtml(htmlContent, ".xlsx", xlsxPath);
				Assert.True(xlsxResult.IsSuccess, $"Failed to convert HTML to XLSX: {xlsxResult.ErrorMessage}");
				Assert.True(File.Exists(xlsxPath));

				// Convert to PDF
				string pdfPath = Path.Combine(outputDir, "test_html_output.pdf");
				var pdfResult = service.ConvertFromHtml(htmlContent, ".pdf", pdfPath);
				Assert.True(pdfResult.IsSuccess, $"Failed to convert HTML to PDF: {pdfResult.ErrorMessage}");
				Assert.True(File.Exists(pdfPath));
			}
		}

		[Fact]
		public void TestImageHelperRemoteUrlImageLoading()
		{
			string url = "https://www.google.com/images/branding/googlelogo/1x/googlelogo_color_272x92dp.png";
			byte[] bytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes(url);
			if (bytes != null)
			{
				Assert.True(bytes.Length > 0);
				bool parsed = DocumentConverter.Helpers.ImageHelper.TryGetImageDimensions(bytes, out int w, out int h);
				if (parsed)
				{
					Assert.Equal(272, w);
					Assert.Equal(92, h);
				}
			}
		}

		[Fact]
		public void TestImageHelperBlocksSsrfInternalAddresses()
		{
			// Loopback IPv4
			byte[] loopbackBytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://127.0.0.1:8080/admin/secret.png");
			Assert.Null(loopbackBytes);

			// Localhost name
			byte[] localhostBytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://localhost:5000/logo.png");
			Assert.Null(localhostBytes);

			// Cloud metadata IP (AWS/GCP/Azure)
			byte[] metadataBytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://169.254.169.254/latest/meta-data/credentials");
			Assert.Null(metadataBytes);

			// Private RFC 1918 addresses
			byte[] private10 = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://10.0.0.1/logo.png");
			Assert.Null(private10);

			byte[] private192 = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://192.168.1.1/logo.png");
			Assert.Null(private192);

			byte[] private172 = DocumentConverter.Helpers.ImageHelper.GetImageBytes("http://172.16.0.1/logo.png");
			Assert.Null(private172);
		}

		[Fact]
		public void TestImageHelperBlocksNonImageLocalFiles()
		{
			string root = GetWorkspaceRoot();

			// 1. Trying to read a solution file or text file directly should be blocked
			string slnPath = Path.Combine(root, "DocumentConverter.slnx");
			byte[] slnBytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes(slnPath);
			Assert.Null(slnBytes);

			// 2. Even if renamed to an image extension, non-image content is rejected by magic byte validation
			string fakeImgPath = Path.Combine(root, "fake_test_exploit.png");
			try
			{
				File.WriteAllText(fakeImgPath, "SECRET_API_KEY=ABC1234567890_THIS_IS_NOT_A_PNG");
				byte[] fakeBytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes(fakeImgPath);
				Assert.Null(fakeBytes);
			}
			finally
			{
				if (File.Exists(fakeImgPath)) File.Delete(fakeImgPath);
			}
		}

		[Fact]
		public void TestImageHelperAllowsValidImages()
		{
			// 1x1 valid PNG transparent pixel
			string validPngDataUri = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";
			byte[] bytes = DocumentConverter.Helpers.ImageHelper.GetImageBytes(validPngDataUri);
			Assert.NotNull(bytes);
			Assert.True(bytes.Length > 0);
			Assert.True(DocumentConverter.Helpers.ImageHelper.IsValidImage(bytes));
		}

		[Fact]
		public void TestGeneratedDocxAndXlsxPassOpenXmlValidation()
		{
			string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";
			string html = $@"
				<h1>Validation Title</h1>
				<p style=""text-align: center;"">Text with <strong>bold</strong>, <em>italic</em>, <u>underline</u>, and <span style=""color: #ff0000; font-size: 14pt;"">red</span>.</p>
				<ul><li>Item 1</li><li>Item 2</li></ul>
				<table name=""ValidationSheet"">
					<tr><th>Name</th><th>Amount</th><th>Active</th><th>Date</th></tr>
					<tr><td>Widget</td><td>99.95</td><td>true</td><td>2026-06-15</td></tr>
					<tr><td colspan=""4"" style=""background-color: #D9E1F2; text-align: center;"">Summary</td></tr>
				</table>
				<p><img src=""data:image/png;base64,{pngBase64}"" width=""40"" height=""40"" /></p>";

			var service = new DocumentConverterService();
			var validator = new OpenXmlValidator(FileFormatVersions.Office2019);

			// 1. Validate generated DOCX against OpenXML schema
			var docxResult = service.ConvertFromHtml(html, ".docx");
			Assert.True(docxResult.IsSuccess, $"DOCX generation failed: {docxResult.ErrorMessage}");
			using (var docxMs = new MemoryStream(docxResult.Value))
			using (var wordDoc = WordprocessingDocument.Open(docxMs, false))
			{
				var docxErrors = validator.Validate(wordDoc, TestContext.Current.CancellationToken).ToList();
				Assert.True(docxErrors.Count == 0,
					$"Generated DOCX has OpenXML validation errors: {string.Join("; ", docxErrors.Select(e => $"{e.Path?.XPath}: {e.Description}"))}");
			}

			// 2. Validate generated XLSX against OpenXML schema
			var xlsxResult = service.ConvertFromHtml(html, ".xlsx");
			Assert.True(xlsxResult.IsSuccess, $"XLSX generation failed: {xlsxResult.ErrorMessage}");
			using (var xlsxMs = new MemoryStream(xlsxResult.Value))
			using (var sheetDoc = SpreadsheetDocument.Open(xlsxMs, false))
			{
				var xlsxErrors = validator.Validate(sheetDoc, TestContext.Current.CancellationToken).ToList();
				Assert.True(xlsxErrors.Count == 0,
					$"Generated XLSX has OpenXML validation errors: {string.Join("; ", xlsxErrors.Select(e => $"{e.Path?.XPath}: {e.Description}"))}");
			}
		}

		[Fact]
		public void TestTurkishUnicodeRoundTripAcrossFormats()
		{
			string sampleText = "Şanlıurfa İstanbul Öğrenci Çalışma Gümüş";
			string html = $"<h1>{sampleText}</h1><table><tr><th>Başlık</th></tr><tr><td>{sampleText}</td></tr></table>";
			var service = new DocumentConverterService();

			// DOCX roundtrip
			var docxBytes = service.ConvertFromHtml(html, ".docx");
			Assert.True(docxBytes.IsSuccess, docxBytes.ErrorMessage);
			using (var ms = new MemoryStream(docxBytes.Value))
			{
				var back = service.ConvertToHtml(ms, ".docx");
				Assert.True(back.IsSuccess, back.ErrorMessage);
				Assert.Contains(sampleText, back.Value);
			}

			// XLSX roundtrip
			var xlsxBytes = service.ConvertFromHtml(html, ".xlsx");
			Assert.True(xlsxBytes.IsSuccess, xlsxBytes.ErrorMessage);
			using (var ms = new MemoryStream(xlsxBytes.Value))
			{
				var back = service.ConvertToHtml(ms, ".xlsx");
				Assert.True(back.IsSuccess, back.ErrorMessage);
				Assert.Contains(sampleText, back.Value);
			}

			// PDF roundtrip
			var pdfBytes = service.ConvertFromHtml(html, ".pdf");
			Assert.True(pdfBytes.IsSuccess, pdfBytes.ErrorMessage);
			using (var ms = new MemoryStream(pdfBytes.Value))
			{
				var back = service.ConvertToHtml(ms, ".pdf");
				Assert.True(back.IsSuccess, back.ErrorMessage);
				Assert.Contains("İstanbul", back.Value);
				Assert.Contains("Çalışma", back.Value);
			}
		}

		[Fact]
		public void TestDocToHtmlHandlesDocxFallbackAndInvalidStream()
		{
			var service = new DocumentConverterService();

			// 1. Valid DOCX content passed with .doc extension should still convert cleanly
			var docxResult = service.ConvertFromHtml("<p>Doc fallback content</p>", ".docx");
			Assert.True(docxResult.IsSuccess);
			using (var ms = new MemoryStream(docxResult.Value))
			{
				var docReadResult = service.ConvertToHtml(ms, ".doc");
				Assert.True(docReadResult.IsSuccess, docReadResult.ErrorMessage);
				Assert.Contains("Doc fallback content", docReadResult.Value);
			}

			// 2. Corrupt/invalid stream should return a clean failure without throwing
			using (var invalidMs = new MemoryStream(Encoding.UTF8.GetBytes("not a valid doc binary")))
			{
				var failResult = service.ConvertToHtml(invalidMs, ".doc");
				Assert.False(failResult.IsSuccess);
				Assert.Contains("DOC conversion failed", failResult.ErrorMessage);
			}
		}
	}
}
