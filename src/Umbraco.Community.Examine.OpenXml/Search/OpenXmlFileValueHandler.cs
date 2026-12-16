using System.IO.Compression;
using System.Xml;
using Microsoft.Extensions.Logging;
using Umbraco.Cms.Search.Extension.FileToText.FileIndexing;

namespace Umbraco.Community.Examine.OpenXml
{
    /// <summary>
    /// Extracts text from .docx, .pptx and .xlsx files for the Umbraco Search FileToText extension.
    /// </summary>
    public class OpenXmlFileValueHandler : IFileValueHandler
    {
        private const string ContentTypesEntryName = "[Content_Types].xml";
        private const long MaxContentTypesLength = 1024 * 1024; // 1MB
        private const int CopyBufferSize = 81920;

        private static readonly HashSet<string> SupportedExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            "." + OpenXmlIndexConstants.WordProcessingDocumentFileExtension,
            "." + OpenXmlIndexConstants.PresentationDocumentFileExtension,
            "." + OpenXmlIndexConstants.SpreadsheetDocumentFileExtension
        };

        // FileToText does not pass the file extension to GetFileContentsAsync, so the document
        // type is read from the main part's content type in the package instead.
        private static readonly Dictionary<string, string> MainPartContentTypes = new(StringComparer.OrdinalIgnoreCase)
        {
            { "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", OpenXmlIndexConstants.WordProcessingDocumentFileExtension },
            { "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml", OpenXmlIndexConstants.PresentationDocumentFileExtension },
            { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", OpenXmlIndexConstants.SpreadsheetDocumentFileExtension }
        };

        private readonly IOpenXmlTextExtractorFactory _openXmlTextExtractorFactory;
        private readonly ILogger<OpenXmlFileValueHandler> _logger;

        public OpenXmlFileValueHandler(
            IOpenXmlTextExtractorFactory openXmlTextExtractorFactory,
            ILogger<OpenXmlFileValueHandler> logger)
        {
            _openXmlTextExtractorFactory = openXmlTextExtractorFactory;
            _logger = logger;
        }

        /// <inheritdoc />
        public bool CanHandle(string extension)
            => !string.IsNullOrEmpty(extension) && SupportedExtensions.Contains(extension);

        /// <inheritdoc />
        public async Task<string> GetFileContentsAsync(Stream stream, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();

            MemoryStream? bufferedStream = null;

            try
            {
                var fileStream = stream;

                if (stream.CanSeek)
                {
                    if (stream.Length > OpenXmlIndexConstants.MaxFileSize)
                    {
                        _logger.LogWarning("Skipping OpenXml file: it exceeds the maximum size limit of {MaxSize} bytes", OpenXmlIndexConstants.MaxFileSize);
                        return string.Empty;
                    }
                }
                else
                {
                    bufferedStream = await CopyWithLimitAsync(stream, cancellationToken);

                    if (bufferedStream == null)
                    {
                        _logger.LogWarning("Skipping OpenXml file: it exceeds the maximum size limit of {MaxSize} bytes", OpenXmlIndexConstants.MaxFileSize);
                        return string.Empty;
                    }

                    fileStream = bufferedStream;
                }

                var startPosition = fileStream.Position;
                var extension = GetDocumentExtension(fileStream);

                if (extension == null)
                {
                    _logger.LogWarning("Skipping file: it is not a Word, PowerPoint or Excel OpenXml document");
                    return string.Empty;
                }

                cancellationToken.ThrowIfCancellationRequested();

                fileStream.Position = startPosition;
                return _openXmlTextExtractorFactory.GetOpenXmlTextExtractor(extension).GetText(fileStream);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                throw;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error extracting text from OpenXml file");
                return string.Empty;
            }
            finally
            {
                if (bufferedStream != null)
                {
                    await bufferedStream.DisposeAsync();
                }
            }
        }

        /// <summary>
        /// Copies a non-seekable stream into memory, or returns null if it exceeds the size limit.
        /// </summary>
        private static async Task<MemoryStream?> CopyWithLimitAsync(Stream source, CancellationToken cancellationToken)
        {
            var memoryStream = new MemoryStream();
            var buffer = new byte[CopyBufferSize];
            int read;

            try
            {
                while ((read = await source.ReadAsync(buffer, cancellationToken)) > 0)
                {
                    if (memoryStream.Length + read > OpenXmlIndexConstants.MaxFileSize)
                    {
                        await memoryStream.DisposeAsync();
                        return null;
                    }

                    await memoryStream.WriteAsync(buffer.AsMemory(0, read), cancellationToken);
                }
            }
            catch
            {
                await memoryStream.DisposeAsync();
                throw;
            }

            memoryStream.Position = 0;
            return memoryStream;
        }

        /// <summary>
        /// Reads [Content_Types].xml and returns the extension matching the main part, or null.
        /// </summary>
        private static string? GetDocumentExtension(Stream fileStream)
        {
            using (var archive = new ZipArchive(fileStream, ZipArchiveMode.Read, leaveOpen: true))
            {
                var entry = archive.GetEntry(ContentTypesEntryName);

                if (entry == null || entry.Length > MaxContentTypesLength)
                {
                    return null;
                }

                var settings = new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = MaxContentTypesLength
                };

                using (var entryStream = entry.Open())
                using (var reader = XmlReader.Create(entryStream, settings))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Override")
                        {
                            var contentType = reader.GetAttribute("ContentType");

                            if (contentType != null && MainPartContentTypes.TryGetValue(contentType, out var extension))
                            {
                                return extension;
                            }
                        }
                    }
                }
            }

            return null;
        }
    }
}
