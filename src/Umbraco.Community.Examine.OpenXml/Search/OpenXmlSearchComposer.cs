using Umbraco.Cms.Core.Composing;
using Umbraco.Cms.Core.DependencyInjection;

namespace Umbraco.Community.Examine.OpenXml
{
    /// <summary>
    /// Registers the OpenXml text extractors and the FileToText handler for Umbraco Search.
    /// </summary>
    public class OpenXmlSearchComposer : IComposer
    {
        public void Compose(IUmbracoBuilder builder) => builder.AddExamineOpenXml();
    }
}
