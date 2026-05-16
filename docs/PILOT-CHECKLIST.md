# Pilot Checklist

Use this checklist when introducing the app to a new tester or team.

## Before The Run

1. Use a small source site or a limited initial scope.
2. Use a non-production SharePoint Online destination site.
3. Confirm `DeleteExistingPagesBeforeMigration` is set to `false`.
4. Verify source and destination credentials before the demo session.
5. Tell testers in advance that some classic structures may need mapping or follow-up cleanup.

## During The Run

1. Start with one source site, not many.
2. Watch the source enumeration output for skipped or failed pages.
3. Note any missing mapping errors immediately.
4. Save the run log location shown by the app.
5. Save the `Analysis/` folder if you see parsing or migration issues.

## After The Run

1. Review created pages in the destination `Site Pages` library.
2. Open a few migrated pages and compare them with the source.
3. Check quick links, page body content, and visible inventories of classic web parts.
4. Identify any layouts or content types that need new mapping rules.
5. Decide whether the next pilot should broaden the scope or focus on improving mappings first.

## Recommended Rollout Sequence

1. Run one-page or one-site sandbox pilots.
2. Improve mappings and formatting based on pilot results.
3. Package the app for testers who should not build from source.
4. Publish a GitHub release with setup notes and a sample configuration.
5. Collect feedback from the first few real users before wider promotion.

## Suggested `dotnet publish` Commands

For a framework-dependent build:

```powershell
dotnet publish src/PageMigrator/PageMigrator.csproj -c Release -o publish
```

For a self-contained Windows x64 build:

```powershell
dotnet publish src/PageMigrator/PageMigrator.csproj -c Release -r win-x64 --self-contained true -o publish/win-x64
```

For a self-contained macOS Apple Silicon build:

```powershell
dotnet publish src/PageMigrator/PageMigrator.csproj -c Release -r osx-arm64 --self-contained true -o publish/osx-arm64
```

If you publish releases, pair them with a short setup note and a sandbox-first warning.
