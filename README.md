# SharePoint Page Migrator

Sanitized portfolio version of a `.NET 8` migration tool for moving classic SharePoint 2016 content into modern SharePoint Online pages.

## Overview

This project is more than a simple export/import script. It sits between two different SharePoint worlds:

- a legacy on-prem SharePoint 2016 source environment
- a modern SharePoint Online destination environment

The tool discovers source pages, reads content from multiple legacy representations, resolves page-template mappings, rewrites internal links, and creates modern destination pages while keeping the source environment read-only.

## Why This Project Is Interesting

The difficult part is that classic SharePoint content is not stored in one clean place. Depending on the page, useful information can live in:

- publishing or wiki page body HTML
- list item fields and metadata
- classic web part definitions
- rendered page HTML
- people fields that may need additional lookup calls

That means the migration pipeline has to combine API reads, HTML parsing, metadata normalization, and destination-side page assembly instead of relying on a single straightforward transformation.

## Migration Flow

```mermaid
flowchart LR
    A["SharePoint 2016 Source Site"] --> B["SourcePageEnumerator"]
    B --> C["SourceWebPartReader"]
    C --> D["Page body + Quick links + Metadata + Web parts"]
    D --> E["PageMappingResolver"]
    E --> F["PageMigrationService"]
    F --> G["SharePoint Online Modern Pages"]
    D --> H["Analysis Output and Run Logs"]
```

## What The Application Does

1. Connects to one or more legacy SharePoint 2016 source sites.
2. Enumerates available pages and skips source default pages by design.
3. Reads source metadata, page body content, quick links, and classic web parts.
4. Resolves source layouts/content types into modern destination templates.
5. Rewrites internal source links to destination-friendly modern URLs.
6. Optionally cleans the destination `Site Pages` library.
7. Creates modern pages and writes analysis artifacts for review and troubleshooting.

## Key Engineering Challenges

- Bridging different authentication models for on-prem SharePoint and SharePoint Online.
- Extracting useful content from inconsistent legacy page structures.
- Mapping old layouts and content types onto newer page templates.
- Preserving reviewer visibility with source links, page inventories, and analysis files.
- Making reruns safer by avoiding accidental source writes and handling destination name collisions.

## Architecture

Main components in the repo:

- `src/PageMigrator/Program.cs` orchestrates the end-to-end run and prints an operator-friendly summary.
- `src/PageMigrator/Auth/` contains the source and destination authentication helpers.
- `src/PageMigrator/Configuration/` loads settings and interactive run inputs.
- `src/PageMigrator/Services/SourcePageEnumerator.cs` lists source pages in a read-only way.
- `src/PageMigrator/Services/SourceWebPartReader.cs` extracts page body content, quick links, metadata, leaders, and classic web parts.
- `src/PageMigrator/Services/PageMappingResolver.cs` converts legacy page layouts/content types into destination mappings.
- `src/PageMigrator/Services/PageMigrationService.cs` builds modern pages, rewrites links, creates quick links, and applies migrated content.
- `src/PageMigrator/Services/AnalysisWriter.cs` and related services write run logs and analysis files for validation.
- `src/PageMigrator.Tests/` contains focused unit tests for parsing and link-rewrite logic.

## Tech Stack

- `.NET 8`
- `PnP.Framework` and SharePoint CSOM for SharePoint Online operations
- `HttpClient` against SharePoint 2016 REST endpoints
- `HtmlAgilityPack` for HTML cleanup and parsing
- `xUnit` for unit tests

## Public Copy Notes

- tenant URLs, user names, machine names, and secrets have been replaced with placeholders
- committed configuration files contain sample values only
- local overrides belong in `src/PageMigrator/appsettings.Development.json`, which is ignored
- generated output such as `bin/`, `obj/`, `Analysis/`, and `Logs/` is ignored
- organization-specific names and environment details were removed for this portfolio version

## Repo Layout

- `src/PageMigrator` - console application and migration logic
- `src/PageMigrator.Tests` - unit tests for URL rewriting, web-part parsing, and content formatting

For a more operator-focused runbook, see `src/PageMigrator/README.md`.

## Quick Start

```powershell
cd src/PageMigrator
dotnet build
dotnet run
```

Use a non-production destination site when testing cleanup or migration behavior.

## Testing

From the repo root:

```powershell
dotnet restore src/PageMigrator.Tests
dotnet test src/PageMigrator.Tests --no-restore
```

The tests cover targeted migration logic such as URL rewriting, web-part classification, and source HTML handling.

## License

This project is licensed under the [MIT License](LICENSE).
