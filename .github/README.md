# Examine OpenXml

[![Downloads](https://img.shields.io/nuget/dt/Umbraco.Community.Examine.OpenXml?color=cc9900)](https://www.nuget.org/packages/Umbraco.Community.Examine.OpenXml/)
[![NuGet](https://img.shields.io/nuget/vpre/Umbraco.Community.Examine.OpenXml?color=0273B3)](https://www.nuget.org/packages/Umbraco.Community.Examine.OpenXml)
[![GitHub license](https://img.shields.io/github/license/justin-nevitech/Umbraco.Community.Examine.OpenXml?color=8AB803)](../LICENSE)

An Umbraco package that extracts text content from OpenXml documents (`.docx`, `.pptx`, `.xlsx`) uploaded to the media library and indexes it using [Examine](https://github.com/Shazwazza/Examine), making the content of your Office documents fully searchable.

## Compatibility

The package major tracks the Umbraco major, so you install the release line that matches your site:

| Umbraco | .NET | Package version | Status |
|---|---|---|---|
| 13.x | .NET 8 | `13.x` (no further releases) | Not supported (EOL) |
| 14.x | .NET 8 | — | Not supported (EOL) |
| 15.x | .NET 9 | — | Not supported (EOL) |
| 16.x | .NET 9 | — | Not supported (EOL) |
| 17.x | .NET 10 | `17.x` | Supported |
| 18.x | .NET 10 | `18.x` | Supported |
| 19.x | .NET 11 | `19.x` | Supported (via Umbraco Search, see [Umbraco 19](#umbraco-19-and-umbraco-search)) |

**Versioning.** This package deliberately does not follow semantic versioning at the major
level. The major number tracks the **Umbraco major** the release targets, not breaking changes in
the package itself — so `17.x`, `18.x` and `19.x` are parallel release lines of the same code
rather than successive rewrites. Within a line, minor and patch keep their usual meaning: minor
for new functionality, patch for fixes.

> **Pin the major when installing.** All the lines publish under the same package ID, and NuGet
> resolves the *latest* version rather than the one matching your Umbraco major — so a bare
> `dotnet add package` on an Umbraco 17 or 18 site pulls the `19.x` package and fails with an
> `NU1107` version conflict. Specify the major you need (see [Installation](#installation)).

Every release line is built from the same sources — see [BUILDING.md](../docs/BUILDING.md) for how
the three variants are produced. The older `1.x` releases remain on NuGet but are superseded by
the version-aligned lines above. The `13.x` line also remains on NuGet, but Umbraco 13 is end of
life and gets no further releases of this package.

## How It Works

On Umbraco 17 and 18, when OpenXml media files are uploaded or updated in Umbraco, this package:

1. Detects the file type (Word, PowerPoint, or Excel)
2. Extracts the text content using the [DocumentFormat.OpenXml](https://github.com/dotnet/Open-XML-SDK) SDK
3. Indexes the extracted text into a dedicated Lucene-based Examine index called `OpenXmlIndex`

The index stores the following fields for each document:

| Field | Description |
|---|---|
| `nodeName` | The name of the media item |
| `id` | The media item ID |
| `path` | The content tree path |
| `fileTextContent` | The extracted text content from the document |

The index is automatically kept in sync when media items are created, updated, or deleted. It can also be rebuilt from the Examine Management dashboard in the Umbraco backoffice.

## Supported File Types

| Extension | Type |
|---|---|
| `.docx` | Word documents |
| `.pptx` | PowerPoint presentations |
| `.xlsx` | Excel spreadsheets |

## Installation

Add the package to an existing Umbraco website from NuGet, choosing the version that matches your
Umbraco major:

```bash
# Umbraco 17
dotnet add package Umbraco.Community.Examine.OpenXml --version 17.*

# Umbraco 18
dotnet add package Umbraco.Community.Examine.OpenXml --version 18.*

# Umbraco 19
dotnet add package Umbraco.Community.Examine.OpenXml --version 19.*
```

The package auto-registers via an Umbraco composer, so no additional startup configuration is needed. The `OpenXmlIndex` will be available immediately after restarting the site. On Umbraco 19 there is no `OpenXmlIndex`; see [Umbraco 19 and Umbraco Search](#umbraco-19-and-umbraco-search).

## Searching the Index

On Umbraco 17 and 18 you can query the `OpenXmlIndex` from any Razor view or controller using Examine's `IExamineManager`. Here is an example Razor view that searches the index for text content:

```csharp
@using Examine
@using Examine.Search
@using Umbraco.Community.Examine.OpenXml

@inject IExamineManager ExamineManager

@{
    var searchQuery = Context.Request.Query["q"].ToString();
}

@if (!string.IsNullOrWhiteSpace(searchQuery))
{
    if (ExamineManager.TryGetIndex(OpenXmlIndexConstants.OpenXmlIndexName, out var index))
    {
        var searcher = index.Searcher;
        var query = searcher.CreateQuery(OpenXmlIndexConstants.OpenXmlCategory)
            .GroupedOr(new[] { OpenXmlIndexConstants.OpenXmlContentFieldName, "nodeName" }, searchQuery);

        var results = query.Execute();

        <p>Found @results.TotalItemCount result(s) for "@searchQuery"</p>

        foreach (var result in results)
        {
            var name = result.Values.ContainsKey("nodeName")
                ? result.Values["nodeName"]
                : "Unknown";

            <div>
                <h2>@name</h2>
                <p>Score: @result.Score.ToString("F2")</p>
            </div>
        }
    }
}
```

### Available Constants

The `OpenXmlIndexConstants` class provides strongly-typed constants for querying the index:

| Constant | Value | Usage |
|---|---|---|
| `OpenXmlIndexName` | `"OpenXmlIndex"` | Index name for `IExamineManager.TryGetIndex()` |
| `OpenXmlContentFieldName` | `"fileTextContent"` | Field name containing the extracted document text |
| `OpenXmlCategory` | `"openxml"` | Category to scope queries to OpenXml documents |

## Umbraco 19 and Umbraco Search

Umbraco 19 replaced the built-in Examine integration with [Umbraco Search](https://github.com/umbraco/Umbraco.Cms.Search).
On Umbraco 19 the package no longer owns an index. Instead it plugs the same text extractors into
Umbraco Search's FileToText extension (`Umbraco.Cms.Search.Extension.FileToText`, installed as a
dependency), so `.docx`, `.pptx` and `.xlsx` text is indexed by Umbraco's own pipeline:

- The text goes into Umbraco's standard indexes as a text field named `{propertyAlias}_FileText`,
  for example `umbracoFile_FileText` on a media item in `Umb_Media`.
- Indexing follows Umbraco Search: media changes, trash/restore and rebuilds from the Search
  section of Settings are all handled by Umbraco, with no `OpenXmlIndex` of its own.
- The limits below still apply. If FileToText hands the package a stream that cannot seek, it is
  buffered in memory up to the 100 MB file size limit.

### Searching on Umbraco 19

A full-text query matches the `_FileText` field alongside the item's other text fields:

```csharp
@using Umbraco.Cms.Core.Search

@inject ISearcherResolver SearcherResolver

@{
    var searchQuery = Context.Request.Query["q"].ToString();
    var indexAlias = global::Umbraco.Cms.Core.Constants.Search.IndexAliases.DraftMedia; // "Umb_Media"
}

@if (!string.IsNullOrWhiteSpace(searchQuery) && SearcherResolver.GetSearcher(indexAlias) is { } searcher)
{
    var results = await searcher.SearchAsync(
        indexAlias,
        query: searchQuery,
        filters: null,
        facets: null,
        sorters: null,
        culture: null,
        segment: null,
        accessContext: null,
        skip: 0,
        take: 50,
        maxSuggestions: 0,
        cancellationToken: Context.RequestAborted);

    <p>Found @results.Total result(s) for "@searchQuery"</p>

    foreach (var document in results.Documents)
    {
        var media = Umbraco.Media(document.Id);

        <div>
            <h2>@(media?.Name)</h2>
        </div>
    }
}
```

### FileToText side effects

Installing the package brings in FileToText, which is self-registering and has its own defaults.
The package does not change them:

- PDF, Markdown and plain-text files are indexed too, by FileToText's built-in handlers.
- Files on **document** (content) upload properties are indexed as well as media
  (`IncludeContent` and `IncludeMedia` both default to `true`).
- FileToText applies no file size limit of its own by default (`MaxFileSize`, in KB).

To change any of these, configure FileToText's `IndexingOptions` in code:

```csharp
using Umbraco.Cms.Search.Extension.FileToText.Configuration;

builder.Services.Configure<IndexingOptions>(options =>
{
    options.IncludeContent = false; // media only
});
```

### Migrating from 18.x

- Install the `19.*` package line (see [Installation](#installation)).
- Queries against `OpenXmlIndex` through `IExamineManager`, and the `fileTextContent` field, no longer
  exist. Rewrite them against Umbraco Search as above, using the `umbracoFile_FileText` field in
  `Umb_Media`. The `OpenXmlIndexName`, `OpenXmlContentFieldName` and `OpenXmlCategory` constants are
  still present but are not used on 19.
- The old index folder (`OpenXmlIndex` under `umbraco/Data/TEMP/ExamineIndexes`) is no longer used
  and can be deleted.
- `AddExamineOpenXml()` still exists, so code that calls it keeps compiling. The extractor
  interfaces, `IOpenXmlTextExtractorFactory`, `OpenXmlService` and `OpenXmlIndexConstants` are
  unchanged. The Examine-specific types (`OpenXmlLuceneIndex`, `OpenXmlIndexPopulator`,
  `OpenXmlIndexValueSetBuilder`, `OpenXmlValueSetValidator`, `OpenXmlCacheNotificationHandler`) are
  not in the 19.x assembly.


To protect against malicious or oversized documents, the following limits are applied during text extraction:

| Limit | Value | Description |
|---|---|---|
| Max file size | 100 MB | Files exceeding this size are skipped entirely |
| Max extracted content | 10 MB | Text extraction stops once this limit is reached |
| Max characters per part | 10,000,000 | Limits characters per OpenXml document part to prevent decompression bombs |
| Max shared strings (Excel) | 1,000,000 | Caps the number of shared string entries loaded from `.xlsx` files |

Documents that exceed these limits are logged as warnings and excluded from the index. These values are defined in the `OpenXmlIndexConstants` class.

## Author

Created and maintained by [Justin Neville](https://www.nevitech.co.uk) at
[Nevitech IT Solutions Ltd](https://www.nevitech.co.uk).

## Contributing

Contributions to this package are most welcome! Please read the [Contributing Guidelines](CONTRIBUTING.md), and [BUILDING.md](../docs/BUILDING.md) for how the per-Umbraco-major projects fit together.

## Acknowledgments

This package is based on [UmbracoExamine.PDF](https://github.com/umbraco/UmbracoExamine.PDF) by the Umbraco team. Thank you to the Umbraco HQ developers and contributors for providing the foundation and patterns that made this package possible.

[Files and folders icons created by kawalanicon - Flaticon](https://www.flaticon.com/free-icons/files-and-folders)
