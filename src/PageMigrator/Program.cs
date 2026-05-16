using PageMigrator.Auth;
using PageMigrator.Configuration;
using PageMigrator.Services;

Console.Clear();

// Load configuration (use appsettings.Development.json when DOTNET_ENVIRONMENT=Development)
var config = ConfigurationLoader.BuildConfiguration();
var sp2016Settings = ConfigurationLoader.GetSharePoint2016Settings(config);
var spoSettings = ConfigurationLoader.GetSharePointOnlineSettings(config);
var pageMappings = ConfigurationLoader.GetPageMappings(config);

var workingDirectory = Directory.GetCurrentDirectory();
var analysisDirectory = Path.Combine(workingDirectory, "Analysis");
using var runLog = RunLogSession.Start(workingDirectory);
var sourceSiteCount = sp2016Settings.SiteUrls?.Count ?? 0;
var createdPagesCount = 0;

Console.WriteLine("PageMigrator - SharePoint 2016 -> SharePoint Online");
Console.WriteLine();
Console.WriteLine("Run log: {0}", runLog.LogPath);
Console.WriteLine("Analysis folder: {0}", analysisDirectory);
Console.WriteLine();
Console.WriteLine("Tip: most operators only need to confirm the source site, destination site, and cleanup setting below.");
Console.WriteLine();

try
{
    InteractiveRunConfigurator.Configure(sp2016Settings, spoSettings);
}
catch (OperationCanceledException)
{
    Console.WriteLine();
    Console.WriteLine("Run cancelled before migration started.");
    Console.WriteLine("Nothing was changed.");
    Console.WriteLine();
    return;
}

// --- 1) SOURCE: enumerate pages and web parts (read-only). Collect for migration. Never modify source. ---
var allSourcePagesWithContent = new List<PageMigrator.Models.SourcePageWithContent>();
if (sp2016Settings.SiteUrls is not { Count: > 0 })
{
    Console.WriteLine("No source site URLs configured under SharePoint2016:SiteUrls.");
}
else
{
    Console.WriteLine("--- SOURCE (SharePoint 2016, read-only) ---");
    foreach (var siteUrl in sp2016Settings.SiteUrls)
    {
        var root = SourcePageEnumerator.GetSiteRoot(siteUrl);
        Console.WriteLine();
        Console.WriteLine("  Site: {0}", root);
        try
        {
            using var client = SharePoint2016Auth.CreateAuthenticatedClient(sp2016Settings, root);
            await SharePoint2016Auth.ValidateConnectionAsync(client);
            var pages = await SourcePageEnumerator.GetPagesAsync(client, root);
            Console.WriteLine("  Pages ({0}):", pages.Count);
            foreach (var p in pages.OrderBy(x => x.RelativeUrl))
            {
                // Source default pages are usually managed separately on the destination site,
                // so skip migrating them by default.
                if (string.Equals(p.FileName, "default.aspx", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("      Skipped source default page '{0}' ({1}).", p.Title, p.FileName);
                    continue;
                }

                // Keep a single problematic source page from aborting the
                // entire site scan. We want the run to continue and log the
                // page that failed so the rest of the site can still migrate.
                try
                {
                    Console.WriteLine("    - [{0}] {1}  ({2})", p.Id, p.Title, p.FileName);
                    var serverRelativeUrl = p.RelativeUrl.StartsWith("/", StringComparison.Ordinal) ? p.RelativeUrl : "/" + p.RelativeUrl.TrimStart('/');
                    var analysisSiteSlug = AnalysisWriter.SanitizeSlug(root);
                    var webParts = await SourceWebPartReader.GetWebPartsAsync(client, serverRelativeUrl, CancellationToken.None, analysisSiteSlug);
                    var listItemResult = await SourceWebPartReader.GetPageListItemContentAsync(client, serverRelativeUrl, CancellationToken.None, analysisSiteSlug);
                    webParts = await SourceWebPartReader.EnrichWebPartsFromRenderedPageAsync(client, root, serverRelativeUrl, webParts, listItemResult.BodyHtml, analysisSiteSlug, CancellationToken.None);
                    if (!string.IsNullOrWhiteSpace(listItemResult.Metadata?.PageLayoutName))
                        Console.WriteLine("      Page layout: {0}", listItemResult.Metadata.PageLayoutName);
                    if (!string.IsNullOrWhiteSpace(listItemResult.Metadata?.ContentTypeName) || !string.IsNullOrWhiteSpace(listItemResult.Metadata?.ContentTypeId))
                    {
                        var contentTypeDisplay = listItemResult.Metadata?.ContentTypeName ?? "(name unavailable)";
                        if (!string.IsNullOrWhiteSpace(listItemResult.Metadata?.ContentTypeId))
                            contentTypeDisplay += $" [{listItemResult.Metadata.ContentTypeId}]";
                        Console.WriteLine("      Content type: {0}", contentTypeDisplay);
                    }

                    PageMappingSettings? resolvedMapping = null;

                    if (listItemResult.Metadata != null)
                    {
                        resolvedMapping = PageMappingResolver.Resolve(listItemResult.Metadata, pageMappings);

                        Console.WriteLine("      Destination template: {0} ({1})",
                            resolvedMapping.DestinationTemplateName,
                            resolvedMapping.DestinationTemplateFileName);

                        Console.WriteLine("      Destination content type: {0}",
                            resolvedMapping.DestinationContentType);
                    }

                    if (webParts.Count > 0)
                    {
                        Console.WriteLine("      Web part zones and web parts:");
                        foreach (var wp in webParts)
                            Console.WriteLine("        Zone: {0}, Index: {1}, Title: \"{2}\", Type: {3}{4}", wp.ZoneId, wp.ZoneIndex, wp.Title, wp.Type, wp.ContentEditorHtml != null ? " (has content)" : "");
                    }
                    if (!string.IsNullOrWhiteSpace(listItemResult.BodyHtml))
                        Console.WriteLine("      Page body (wiki/publishing): {0} chars", listItemResult.BodyHtml.Length);
                    if (listItemResult.QuickLinks.Count > 0)
                        Console.WriteLine("      Quick links (from list item): {0}", listItemResult.QuickLinks.Count);
                    allSourcePagesWithContent.Add(new PageMigrator.Models.SourcePageWithContent(
                        p,
                        root,
                        webParts,
                        listItemResult.BodyHtml,
                        listItemResult.QuickLinks,
                        listItemResult.Metadata,
                        resolvedMapping,
                        listItemResult.ServiceMetadata));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("      Failed to analyze page '{0}' ({1}): {2}", p.Title, p.FileName, ex.Message);
                }
            }
            if (pages.Count == 0)
                Console.WriteLine("    (none or list not found)");
        }
        catch (Exception ex)
        {
            Console.WriteLine("  Failed: {0}", ex.Message);
            Console.WriteLine("  This usually means the source site URL or source authentication settings need to be checked.");
        }
    }
}

if (allSourcePagesWithContent.Count > 0)
{
    var reportPath = SourcePageMetadataReportWriter.Write(allSourcePagesWithContent);
    Console.WriteLine("Source page metadata report: {0}", reportPath);
    Console.WriteLine();
}
else
{
    Console.WriteLine("No source pages were collected for migration.");
    Console.WriteLine("Check the source site URL and source authentication settings in the guided setup above.");
    Console.WriteLine();
}

Console.WriteLine();

// --- 2) CLEANUP: DESTINATION ONLY. Delete existing pages (except Home.aspx). Source is never modified. ---
Console.WriteLine("--- CLEANUP (destination SPO only) ---");
Console.WriteLine("  Site: {0}", spoSettings.SiteUrl);

if (!spoSettings.DeleteExistingPagesBeforeMigration)
{
    // Shared review sites should not be cleared automatically. This keeps
    // test runs safe unless we explicitly opt into destination cleanup.
    Console.WriteLine("  Skipped: destination cleanup is disabled in configuration.");
}
else
{
    try
    {
        using (var spoContext = SharePointOnlineAuth.CreateContext(spoSettings))
        {
            SharePointOnlineAuth.ValidateConnection(spoContext);
            DestinationCleanup.DeleteExistingPagesExceptHome(spoContext);
            Console.WriteLine("  Deleted existing pages (except Home.aspx).");
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine("  Failed: {0}", ex.Message);
        Console.WriteLine("  The destination site may not be reachable, or interactive sign-in may not have completed.");
    }
}

Console.WriteLine();

// --- 3) MIGRATE: create modern pages on destination with link to source + CEWP content. Destination only; source never modified. ---
Console.WriteLine("--- MIGRATE (destination SPO only: modern pages with source link + rich text from CEWPs) ---");
Console.WriteLine("  Site: {0}", spoSettings.SiteUrl);
try
{
    using (var spoContext = SharePointOnlineAuth.CreateContext(spoSettings))
    {
        SharePointOnlineAuth.ValidateConnection(spoContext);
        createdPagesCount = await PageMigrationService.CreateModernPagesWithContentAsync(spoContext, allSourcePagesWithContent);
        Console.WriteLine("  Created {0} modern page(s) with content.", createdPagesCount);
    }
}
catch (Exception ex)
{
    Console.WriteLine("  Failed: {0}", ex.Message);
    Console.WriteLine("  This usually means the SharePoint Online site URL or interactive sign-in did not complete successfully.");
}

Console.WriteLine();

// --- 4) DESTINATION: list pages after migration ---
Console.WriteLine("--- DESTINATION (SharePoint Online) ---");
Console.WriteLine("  Site: {0}", spoSettings.SiteUrl);
try
{
    using var spoContextForList = SharePointOnlineAuth.CreateContext(spoSettings);
    SharePointOnlineAuth.ValidateConnection(spoContextForList);
    var pages = DestinationPageEnumerator.GetPages(spoContextForList);
    Console.WriteLine("  Pages ({0}):", pages.Count);
    foreach (var p in pages.OrderBy(x => x.RelativeUrl))
        Console.WriteLine("    - [{0}] {1}  ({2})", p.Id, p.Title, p.FileName);
    if (pages.Count == 0)
        Console.WriteLine("    (none)");
}
catch (Exception ex)
{
    Console.WriteLine("  Failed: {0}", ex.Message);
}

Console.WriteLine();
Console.WriteLine("--- OPERATOR SUMMARY ---");
Console.WriteLine("  Source site(s) configured: {0}", sourceSiteCount);
Console.WriteLine("  Source page(s) collected for migration: {0}", allSourcePagesWithContent.Count);
Console.WriteLine("  Destination page(s) created this run: {0}", createdPagesCount);
Console.WriteLine("  Warning line(s): {0}", runLog.WarningCount);
Console.WriteLine("  Failure line(s): {0}", runLog.FailureCount);
Console.WriteLine("  Run log: {0}", runLog.LogPath);
Console.WriteLine("  Analysis folder: {0}", analysisDirectory);
if (runLog.WarningCount > 0 || runLog.FailureCount > 0)
{
    Console.WriteLine("  Recommendation: save the run log and relevant Analysis files for troubleshooting.");
}
else
{
    Console.WriteLine("  Recommendation: review a few migrated pages in SharePoint Online, then save the run log for records.");
}

Console.WriteLine();
Console.WriteLine("Run complete.");
Console.WriteLine("Saved run log: {0}", runLog.LogPath);
Console.WriteLine("Analysis folder: {0}", analysisDirectory);
Console.WriteLine("If something went wrong, keep both the run log and the relevant Analysis files with the test record.");
Console.WriteLine();
