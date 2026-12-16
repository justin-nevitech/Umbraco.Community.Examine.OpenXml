# Building & multi-major (Umbraco 17 / 18 / 19) support

This package supports Umbraco **17**, **18** and **19** from a single set of sources. Umbraco 17
and 18 both run on `net10.0`, so plain TFM-based multi-targeting cannot express the difference
between them. Instead there are **three package projects that compile the same source files**
against different Umbraco package ranges.

## Layout

| Project | TFM | Umbraco.Cms.Web.Common | Produces |
| ------- | --- | ---------------------- | -------- |
| `src/Umbraco.Community.Examine.OpenXml.v17` | `net10.0` | `[17.0.0, 18.0.0)` | package `17.x` |
| `src/Umbraco.Community.Examine.OpenXml.v18` | `net10.0` | `[18.0.0, 19.0.0)` | package `18.x` |
| `src/Umbraco.Community.Examine.OpenXml.v19` | `net11.0` | — (`Umbraco.Cms.Search.Extension.FileToText [19.0.0, 20.0.0)`) | package `19.x` |

**`src/Umbraco.Community.Examine.OpenXml` is not a project — it is the shared source folder.**
It holds all the C# sources, but no `.csproj`.

The three wrapper projects above own no sources of their own. Each imports
`Examine.OpenXml.Shared.props` from that folder, which declares the shared compile items and the
package metadata using `$(MSBuildThisFileDirectory)`-anchored paths. Add new files to the shared
folder and every variant for that integration picks them up automatically. All three produce the
same assembly name and the same `PackageId`; the differences are the target framework, the Umbraco
range above and, for 19, the integration (see below).

The sources are **identical** across every major that shares an integration — there are no `#if`
preprocessor directives. The Examine integration only uses Umbraco and Examine APIs that are
unchanged between 17 and 18.

### Integrations: Examine (17–18) and Umbraco Search (19+)

Umbraco 19 replaced the built-in Examine integration with Umbraco Search, and removed the types the
Examine integration is built on (`IndexPopulator`, `IValueSetBuilder`, `ContentValueSetValidator`,
`IIndexDiagnostics`; `Umbraco.Cms.Examine.Lucene` has no 19.x release). The shared folder is
therefore split into three sub-folders:

| Folder | Contents | Compiled into |
| ------ | -------- | ------------- |
| `Common/` | Text extractors, their interfaces, the factory, `OpenXmlService`, `OpenXmlIndexConstants` | every variant |
| `Examine/` | The `OpenXmlIndex` Lucene index, populator, value set builder, validator, notification handler, composer | `.v17`, `.v18` |
| `Search/` | `OpenXmlFileValueHandler` (an `IFileValueHandler` for Umbraco Search's FileToText extension), its builder extension and composer | `.v19` |

Each wrapper picks its integration by setting `ExamineOpenXmlIntegration` to `Examine` or
`Search` before importing `Examine.OpenXml.Shared.props`. The build fails if the property is
missing or has any other value. Namespaces are the same in every folder, so moving a file between
them does not change the public API.

On 19 the package owns no index. It registers `OpenXmlFileValueHandler`, and FileToText writes the
extracted text into Umbraco's own indexes as `{propertyAlias}_FileText` (for example
`umbracoFile_FileText` in `Umb_Media`). FileToText does not pass the file extension to the handler,
so the handler reads the document type from the main part's content type in
`[Content_Types].xml` and then routes through `IOpenXmlTextExtractorFactory` as before. The v19
project references `Umbraco.Cms.Search.Extension.FileToText` only; `Umbraco.Cms.Core` arrives
through it.

Each floor is the lowest release of its major (`17.0.0`, `18.0.0`, `19.0.0`) so that every patch
release of that major is a valid host.

Build/pack each variant:

```bash
# Umbraco 17
dotnet build src/Umbraco.Community.Examine.OpenXml.v17/Umbraco.Community.Examine.OpenXml.v17.csproj -c Release
dotnet pack  src/Umbraco.Community.Examine.OpenXml.v17/Umbraco.Community.Examine.OpenXml.v17.csproj -c Release /p:Version=17.0.0

# Umbraco 18
dotnet build src/Umbraco.Community.Examine.OpenXml.v18/Umbraco.Community.Examine.OpenXml.v18.csproj -c Release
dotnet pack  src/Umbraco.Community.Examine.OpenXml.v18/Umbraco.Community.Examine.OpenXml.v18.csproj -c Release /p:Version=18.0.0

# Umbraco 19 (needs the .NET 11 SDK)
dotnet build src/Umbraco.Community.Examine.OpenXml.v19/Umbraco.Community.Examine.OpenXml.v19.csproj -c Release
dotnet pack  src/Umbraco.Community.Examine.OpenXml.v19/Umbraco.Community.Examine.OpenXml.v19.csproj -c Release /p:Version=19.0.0
```

The version ranges flow into the packed `.nuspec` dependency nodes, so a `17.x` release depends
on Umbraco `[17.0.0, 18.0.0)`, an `18.x` release on `[18.0.0, 19.0.0)` and a `19.x` release on
`Umbraco.Cms.Search.Extension.FileToText [19.0.0, 20.0.0)`.

## Why three projects instead of one multi-targeted project

The original layout was a single project with `<TargetFrameworks>net8.0;net9.0;net10.0</TargetFrameworks>`
and a conditional `PackageReference` per TFM. That works only while each supported Umbraco major
sits on its own .NET version. Umbraco 17 and 18 both target `net10.0`, so a TFM list has no way
to say "net10.0 against Umbraco 17" *and* "net10.0 against Umbraco 18" in the same project.

A single project could only express the difference with an MSBuild property such as
`-p:UmbracoMajor=18`, and that fails for the development workflow: **NuGet restore evaluates each
project once with its default properties**, ignoring `AdditionalProperties` metadata on a
`ProjectReference`. One solution could therefore never restore the shared project at both majors
simultaneously, and the v17 and v18 test sites could not coexist in the solution (`NU1107`).

Separate project files give each major its own restore, so the whole solution — every package
variant and every test site — builds together and every site can run side by side.

> A package with no version-specific code *can* avoid the split for two adjacent majors by
> declaring one wide range such as `[17.0.0, 19.0.0)`. That is deliberately not done here: each
> major gets its own release line, so a future Umbraco 19 or a 17-only fix can be shipped
> without disturbing the others.

## Packaging model: version-aligned, one PackageId

There is **one** PackageId (`Umbraco.Community.Examine.OpenXml`). The package major tracks the
Umbraco major:

- Install on Umbraco 17 → `17.x` of this package.
- Install on Umbraco 18 → `18.x` of this package.
- Install on Umbraco 19 → `19.x` of this package.

This means the package **does not follow semantic versioning at the major level**: the major
communicates the target Umbraco major, not a breaking change in this package. The lines are
parallel, not successive — `19.0.0` is not "newer work" than `17.4.0`, it is the same code built
against a different Umbraco. Minor and patch keep their semantic meaning within a line.

A consequence worth repeating in the READMEs: because all the lines share one PackageId, NuGet
resolves a bare `dotnet add package` to the highest version, which is wrong for anyone not on the
newest Umbraco major. Consumers must pin the major.

The release workflow (`.github/workflows/release.yml`) selects the project to pack from the
leading major of the pushed tag, so tagging `17.2.3` packs the `.v17` project and `18.0.0` packs
the `.v18` project. A tag whose major is not 17, 18 or 19 fails the build rather than publishing
the wrong variant.

Publishing uses [NuGet trusted publishing](https://learn.microsoft.com/nuget/nuget-org/trusted-publishing):
the job has `id-token: write`, and the `NuGet/login` action exchanges its GitHub OIDC token for an
API key that lasts one hour. No long-lived key is stored. One-off setup:

1. On nuget.org, add a trusted publishing policy for this repository's owner and name, with the
   workflow file `release.yml` (no environment).
2. In the repository, add the Actions secret `NUGET_USER` set to the nuget.org profile name (not
   the email address).
3. The old `NUGET_API_KEY` secret is no longer used and can be deleted (and its key revoked on
   nuget.org).

The previously published `1.x` releases (a single package multi-targeting `net8.0`/`net9.0`/`net10.0`)
remain on NuGet and are unaffected.

Umbraco 13 support was dropped when Umbraco 13 reached end of life (December 2026). The
published `13.x` releases remain on NuGet, but the `.v13` projects and test site have been removed,
so no further `13.x` releases can be built and a `13.*` tag fails the release workflow.

## Tests

The test suite mirrors the package layout. `src/Umbraco.Community.Examine.OpenXml.Tests` is a
**shared source folder, not a project**; three wrapper projects compile the same test files
against their respective package variant. The test sources are split the same way as the package
(`Common/`, `Examine/`, `Search/`, chosen by the same `ExamineOpenXmlIntegration` property); files at
the root of the folder are compiled into every wrapper:

| Project | TFM | Compiles against |
| ------- | --- | ---------------- |
| `src/Umbraco.Community.Examine.OpenXml.Tests.v17` | `net10.0` | `Umbraco.Community.Examine.OpenXml.v17` |
| `src/Umbraco.Community.Examine.OpenXml.Tests.v18` | `net10.0` | `Umbraco.Community.Examine.OpenXml.v18` |
| `src/Umbraco.Community.Examine.OpenXml.Tests.v19` | `net11.0` | `Umbraco.Community.Examine.OpenXml.v19` |

All 119 tests therefore run on each of 17 and 18, and the 62 shared tests plus 25
`OpenXmlFileValueHandler` tests (87) run on 19, against the same Umbraco assemblies the shipped
package is compiled against.

```bash
dotnet test src/Umbraco.Community.Examine.OpenXml.slnx          # all three majors
dotnet test src/Umbraco.Community.Examine.OpenXml.Tests.v17     # Umbraco 17 only
dotnet test src/Umbraco.Community.Examine.OpenXml.Tests.v18     # Umbraco 18 only
dotnet test src/Umbraco.Community.Examine.OpenXml.Tests.v19     # Umbraco 19 only
```

Add new tests to the shared folder; every wrapper for that integration picks them up automatically. The sample
`.docx`/`.pptx`/`.xlsx` documents in `TestFiles` are linked from the shared folder by
`Examine.OpenXml.Tests.Shared.props` and copied next to each test assembly.

One construction detail is major-dependent and is handled in `TestHelper.CreateMediaFileManager`:
from Umbraco 18 the public `MediaFileManager` constructor resolves `Lazy<ICoreScopeProvider>` from
`StaticServiceProvider`, which Umbraco populates during boot. Unit tests never boot Umbraco, so
the helper seeds that locator with a stub. On Umbraco 17 the constructor does not touch the
locator and the assignment is inert. From Umbraco 19 the constructor takes the
`Lazy<ICoreScopeProvider>` directly, so the helper picks the public constructor by reflection: the
one with the most parameters it can supply. The one helper is therefore valid on every major.

The suite builds clean: the only warnings in a full build are NuGet vulnerability advisories
(`NU1902`/`NU1903`) for packages that arrive transitively through Umbraco's own dependency tree.

The release workflow runs the suite for the major being published before it packs, so a failing
test blocks the push to NuGet.

## Test sites

All three test sites are in the solution and can run at the same time:

| Site | Umbraco | URL | References |
| ---- | ------- | --- | ---------- |
| `TestSite.v17` | 17 (latest 17.x) | `https://localhost:44379` | `Umbraco.Community.Examine.OpenXml.v17` |
| `TestSite.v18` | 18 (latest 18.x) | `https://localhost:44381` | `Umbraco.Community.Examine.OpenXml.v18` |
| `TestSite.v19` | 19 (latest 19.x) | `https://localhost:44382` | `Umbraco.Community.Examine.OpenXml.v19` |

```bash
dotnet run --project src/Umbraco.Community.Examine.OpenXml.TestSite.v17
dotnet run --project src/Umbraco.Community.Examine.OpenXml.TestSite.v18
dotnet run --project src/Umbraco.Community.Examine.OpenXml.TestSite.v19
```

Unlike the package projects, the test sites track the **newest** release of their Umbraco major,
so each one exercises the package against the latest CMS it will actually be installed on.

All use the Clean starter kit, uSync for content import, the same unattended-install credentials
(admin@example.com / 1234567890) and a local SQLite database, and listen on different ports so all
three can run at once. The v17 site uses the uSync folder `uSync/v17`, v18 uses `uSync/v18` and
v19 uses `uSync/v19`.

The v19 site differs in three ways:

- Clean is on `19.0.0-rc04`, the latest on NuGet when the site was created; move it to `19.0.0` once
  released.
- `uSync/v19` only carries what this package adds on top of Clean (the OpenXml Search page, its
  template and doc type, Home's allowed children, and the `Samples` media folder with the three
  test documents), and is imported on first boot (`uSync:Settings:ImportOnFirstBoot`). Clean 19's
  doc types differ from Clean 18's, so importing the v18 definitions would break Clean's views.
- The OpenXml Search page (`/open-xml-search/?q=...`) queries the `Umb_Media` index through
  `ISearcherResolver` instead of `OpenXmlIndex`.

## Adding or dropping an Umbraco major

1. A package project `src/Umbraco.Community.Examine.OpenXml.vNN` setting `TargetFramework` and
   `ExamineOpenXmlIntegration`, importing the shared props, with the Umbraco reference floored at
   `NN.0.0`.
2. A test project `src/Umbraco.Community.Examine.OpenXml.Tests.vNN` with the same TFM and integration.
3. A test site `src/Umbraco.Community.Examine.OpenXml.TestSite.vNN` on its own port, with its own
   `uSync/vNN` folder.
4. The three projects in `src/Umbraco.Community.Examine.OpenXml.slnx`.
5. A case in `.github/workflows/release.yml`, its error text, and the SDK in `setup-dotnet`.
6. This file, `CLAUDE.md`, `docs/README_nuget.md` and `.github/README.md`.

If the new major changes an integration API, add a new folder beside `Examine/` and `Search/`
(and allow its name in both shared props files) rather than adding `#if` directives.
