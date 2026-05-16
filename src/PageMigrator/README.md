# PageMigrator

`PageMigrator` is a `.NET 8` console application for migrating classic SharePoint 2016 pages into modern SharePoint Online pages.

## What It Does

1. Reads pages and metadata from a legacy SharePoint 2016 source site.
2. Extracts page body content, quick links, and supported classic web-part content.
3. Optionally cleans the destination site's `Site Pages` library.
4. Creates modern destination pages and writes analysis output for review.

Important safety note:

- The source environment is treated as read-only.
- The destination environment can be modified.
- Leave `DeleteExistingPagesBeforeMigration` set to `false` unless you are intentionally testing cleanup.

## Prerequisites

- [.NET 8 SDK](https://dotnet.microsoft.com/en-us/download/dotnet/8.0)
- network access to the source SharePoint 2016 site
- access to the destination SharePoint Online site
- a browser for interactive Microsoft 365 sign-in

## Configuration

This public copy includes sample `appsettings.json` values only.

- `appsettings.json` contains safe placeholder defaults
- `appsettings.Development.json` is intended for local overrides and is gitignored
- secrets can also be supplied through environment variables with the `PageMigrator_` prefix

Useful keys:

- `SharePoint2016.SiteUrls`
- `SharePoint2016.UseWindowsAuth`
- `SharePoint2016.UserName`
- `SharePoint2016.Password`
- `SharePoint2016.Domain`
- `SharePointOnline.SiteUrl`
- `SharePointOnline.ClientId`
- `SharePointOnline.TenantId`
- `SharePointOnline.DeleteExistingPagesBeforeMigration`

## Build And Run

From this folder:

```powershell
dotnet build
dotnet run
```

The console prompts let you confirm or override the saved values for the current run.

## Output

The tool writes troubleshooting artifacts into `Analysis/`, including source page metadata and rendered-page snapshots used during migration review.

## Common Gotchas

- If browser sign-in does not open automatically, copy the printed URL into a browser manually.
- If cleanup is disabled and a page already exists, the tool may create a timestamped duplicate instead of overwriting it.
- If a warning appears after page creation, the destination page may still exist. Check the destination `Site Pages` library before retrying.
