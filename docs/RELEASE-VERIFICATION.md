# Verifying a published release

Because this package publishes [version-aligned release lines](BUILDING.md) — one PackageId, one
nupkg per Umbraco major — the thing most worth checking after a release is that **each package is
genuinely compiled against its own Umbraco major**. A nuspec dependency range can be right while
the assembly inside was built against the wrong one; only the assembly metadata proves it.

This document records the checks and the results for the current release.

## 1. Package contents and metadata

```bash
curl -sO https://api.nuget.org/v3-flatcontainer/umbraco.community.examine.openxml/13.1.0/umbraco.community.examine.openxml.13.1.0.nupkg
unzip -o umbraco.community.examine.openxml.13.1.0.nupkg -d x13
cat x13/*.nuspec
```

Each package must contain exactly one `lib/<tfm>/Umbraco.Community.Examine.OpenXml.dll`, plus
`README_nuget.md`, `icon.png` and `LICENSE`.

| Version | lib folder | Umbraco.Cms.Web.Common range | DocumentFormat.OpenXml |
| ------- | ---------- | ---------------------------- | ---------------------- |
| `13.1.0` | `lib/net8.0/`  | `[13.0.0, 14.0.0)` | 3.5.1 |
| `17.1.0` | `lib/net10.0/` | `[17.0.0, 18.0.0)` | 3.5.1 |
| `18.0.0` | `lib/net10.0/` | `[18.0.0, 19.0.0)` | 3.5.1 |

All three share `<id>Umbraco.Community.Examine.OpenXml</id>` and `<title>Examine OpenXml</title>`.

## 2. Assembly metadata — the check that actually matters

Read the CLI metadata of each shipped DLL (`System.Reflection.Metadata`'s `MetadataReader` over a
`PEReader` is enough — no need to resolve dependencies) and dump the `TargetFrameworkAttribute`
and the `AssemblyRef` table. The Umbraco assembly *versions* in that table are what prove which
major the code was compiled against.

|                          | 13.1.0 | 17.1.0 | 18.0.0 |
| ------------------------ | ------ | ------ | ------ |
| Built for                | `.NETCoreApp,v8.0` | `.NETCoreApp,v10.0` | `.NETCoreApp,v10.0` |
| Assembly version         | 13.1.0.0 | 17.1.0.0 | 18.0.0.0 |
| `Umbraco.Core`           | **13.0.0.0** | **17.0.0.0** | **18.0.0.0** |
| `Umbraco.Infrastructure` | 13.0.0.0 | 17.0.0.0 | 18.0.0.0 |
| `Umbraco.Examine.Lucene` | 13.0.0.0 | 17.0.0.0 | 18.0.0.0 |
| `Examine`                | 3.1.0.0 | 3.7.1.0 | 3.7.1.0 |

No cross-contamination. All three expose the **same 21 public types**, which is the shared-source
model working as intended: identical API on every line, only the Umbraco binding differs.

## 3. Real consumer install

Build a throwaway consumer per major against the **latest** Umbraco of that line — not the range
floor — so the check covers the whole major rather than just the pinned minimum. Reference the
published package and touch the public API (`OpenXmlIndexConstants`, `ExamineOpenXmlComposer`,
`AddExamineOpenXml()`).

| Consumer | Package | Resolved Umbraco | TFM | Result |
| -------- | ------- | ---------------- | --- | ------ |
| Umbraco 13 | 13.1.0 | 13.16.0 | net8.0  | Build succeeded |
| Umbraco 17 | 17.1.0 | 17.6.2  | net10.0 | Build succeeded |
| Umbraco 18 | 18.0.0 | 18.1.1  | net10.0 | Build succeeded |

No `NU1107` conflicts, no downgrades, no warnings.

## 4. The mismatch case

Installing the wrong major must fail loudly rather than half-work. Pinning `18.0.0` on an Umbraco
17.6.2 site gives:

```
error NU1605: Detected package downgrade: Umbraco.Cms.Web.Common from 18.0.0 to 17.6.2
```

Note this surfaces as **`NU1605`** (package downgrade), not the `NU1107` version conflict the
READMEs cite. NuGet reports it that way whenever the consumer pins Umbraco explicitly, which is the
normal case for an Umbraco site; `NU1107` appears in other resolution shapes. The advice in the
READMEs — pin the package major to match your Umbraco major — is unchanged either way.

This is exactly the failure the "Pin the major when installing" warning in the READMEs exists to
prevent, since NuGet resolves a bare `dotnet add package` to the highest version.
