using Microsoft.Extensions.DependencyInjection;
using Umbraco.Cms.Core.DependencyInjection;
using Umbraco.Cms.Search.Extension.FileToText.FileIndexing;
using Umbraco.Extensions;

namespace Umbraco.Community.Examine.OpenXml
{
    public static class OpenXmlSearchBuilderExtensions
    {
        /// <summary>
        /// Registers the OpenXml text extractors and adds a FileToText handler for .docx, .pptx and .xlsx files.
        /// </summary>
        public static IUmbracoBuilder AddExamineOpenXml(this IUmbracoBuilder builder)
        {
            if (builder.Services.Any(x => x.ServiceType == typeof(IOpenXmlTextExtractorFactory)))
            {
                // Assume that Examine.OpenXml is already composed if any implementation of IOpenXmlTextExtractorFactory is registered.
                return builder;
            }

            builder.Services.AddUnique<IWordProcessingDocumentTextExtractor, WordProcessingDocumentTextExtractor>();
            builder.Services.AddUnique<IPresentationDocumentTextExtractor, PresentationDocumentTextExtractor>();
            builder.Services.AddUnique<ISpreadsheetDocumentTextExtractor, SpreadsheetDocumentTextExtractor>();
            builder.Services.AddUnique<IOpenXmlTextExtractorFactory, OpenXmlTextExtractorFactory>();
            builder.Services.AddSingleton<OpenXmlService>();
            builder.Services.AddTransient<IFileValueHandler, OpenXmlFileValueHandler>();

            return builder;
        }
    }
}
