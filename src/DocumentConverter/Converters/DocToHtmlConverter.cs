namespace DocumentConverter.Converters
{
	using System;
	using System.IO;
	using System.Text;
	using b2xtranslator.DocFileFormat;
	using b2xtranslator.OpenXmlLib;
	using b2xtranslator.StructuredStorage.Reader;
	using DocumentConverter.Abstractions;
	using DocumentConverter.Models;
	using B2xConverter = b2xtranslator.WordprocessingMLMapping.Converter;
	using B2xWordprocessingDocument = b2xtranslator.OpenXmlLib.WordprocessingML.WordprocessingDocument;

	/// <summary>
	/// Converts legacy Word processing (.doc) documents to HTML format using b2xtranslator and DocumentFormat.OpenXml.
	/// </summary>
	public class DocToHtmlConverter : IDocumentConverter
	{
		private readonly bool _includeHeaderFooter;
		private readonly bool _includeHtmlWrapper;

		static DocToHtmlConverter()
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

		public DocToHtmlConverter(bool includeHeaderFooter = false, bool includeHtmlWrapper = false)
		{
			_includeHeaderFooter = includeHeaderFooter;
			_includeHtmlWrapper = includeHtmlWrapper;
		}

		/// <summary>
		/// Converts the given DOC stream to an HTML string.
		/// </summary>
		/// <param name="stream">The DOC document stream.</param>
		/// <returns>A successful result with the HTML string, or a failed result with an error message.</returns>
		public Result<string> Convert(Stream stream)
		{
			if (stream == null)
			{
				return Result<string>.Failure("DOC conversion failed: Stream cannot be null.");
			}

			string tempDocxPath = null;
			try
			{
				byte[] rawBytes;
				using (var buffer = new MemoryStream())
				{
					stream.CopyTo(buffer);
					rawBytes = buffer.ToArray();
				}

				if (rawBytes.Length < 4)
				{
					return Result<string>.Failure("DOC conversion failed: Input stream is empty or invalid.");
				}

				// If a modern DOCX (ZIP archive) was supplied with a .doc extension, convert directly
				if (rawBytes[0] == 0x50 && rawBytes[1] == 0x4B && rawBytes[2] == 0x03 && rawBytes[3] == 0x04)
				{
					using (var docxMs = new MemoryStream(rawBytes))
					{
						var directConverter = new DocxToHtmlConverter(_includeHeaderFooter, _includeHtmlWrapper);
						return directConverter.Convert(docxMs);
					}
				}

				tempDocxPath = Path.Combine(Path.GetTempPath(), $"documentconverter_{Guid.NewGuid():N}.docx");

				using (var ms = new MemoryStream(rawBytes))
				using (var reader = new StructuredStorageReader(ms))
				{
					var wordDoc = new WordDocument(reader);
					var outputType = OpenXmlPackage.DocumentType.Document;
					try
					{
						outputType = B2xConverter.DetectOutputType(wordDoc);
					}
					catch
					{
						// Default to standard Document output type
					}

					using (var docx = B2xWordprocessingDocument.Create(tempDocxPath, outputType))
					{
						B2xConverter.Convert(wordDoc, docx);
					}
				}

				using (var docxStream = new FileStream(tempDocxPath, FileMode.Open, FileAccess.Read, FileShare.Read))
				{
					var docxConverter = new DocxToHtmlConverter(_includeHeaderFooter, _includeHtmlWrapper);
					var result = docxConverter.Convert(docxStream);
					return result.IsSuccess
						? result
						: Result<string>.Failure($"DOC conversion failed: {result.ErrorMessage}");
				}
			}
			catch (Exception ex)
			{
				return Result<string>.Failure($"DOC conversion failed: {ex.Message}");
			}
			finally
			{
				TryDeleteTempFile(tempDocxPath);
			}
		}

		private static void TryDeleteTempFile(string path)
		{
			if (string.IsNullOrEmpty(path)) return;
			try
			{
				if (File.Exists(path))
				{
					File.Delete(path);
				}
			}
			catch
			{
				// Ignore temp cleanup errors
			}
		}
	}
}
