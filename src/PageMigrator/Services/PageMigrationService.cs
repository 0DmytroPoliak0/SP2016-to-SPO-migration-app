using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.SharePoint.Client;
using PnP.Framework;
using PnP.Core.Model.SharePoint;
using PageMigrator.Models;
using PageMigrator.Configuration;
using PnP.Core.Services;
using HtmlAgilityPack;
using System.Text.RegularExpressions;



namespace PageMigrator.Services;

/// <summary>
/// Migrates the list of pages from source (classic) to destination (modern). Creates modern pages with link to source and CEWP content.
/// Source sites are never modified; only the destination SPO site is written to.
/// </summary>
public static class PageMigrationService
{
    /// <summary>
    /// Creates modern pages on the destination for each source page: first web part is a link to the source page,
    /// then a rich text part for each Content Editor Web Part from the source. Source is never modified.
    /// </summary>
    public static async Task<int> CreateModernPagesWithContentAsync(
        ClientContext context,
        IReadOnlyList<SourcePageWithContent> sourcePagesWithContent,
        CancellationToken cancellationToken = default)
    {
        if (sourcePagesWithContent.Count == 0)
            return 0;

        context.Load(context.Web, w => w.Url);
        context.ExecuteQuery();

        var destinationSiteUrl = context.Web.Url.TrimEnd('/');


        var pnpContext = PnPCoreSdk.Instance.GetPnPContext(context);
        if (pnpContext == null)
            throw new InvalidOperationException("Could not obtain PnPContext from ClientContext. Ensure PnP.Framework is configured.");

        var created = 0;
        var existingDestinationNames = DestinationPageEnumerator
            .GetPages(context)
            .Select(p => p.FileName)
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var reservedNames = new HashSet<string>(existingDestinationNames, StringComparer.OrdinalIgnoreCase);

        foreach (var item in sourcePagesWithContent)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var page = item.Page;
            var mapping = item.ResolvedMapping;

            if (mapping == null)
            {
                // Keep one unmapped page from aborting the whole migration run.
                // This lets the rest of the site continue while we log what needs fixing.
                Console.WriteLine(
                    "  Skipped source page '{0}' ({1}): no resolved mapping was available.",
                    page.Title,
                    page.FileName);
                continue;
            }


            var baseFileName = GetDestinationFileName(page.FileName);
            if (string.IsNullOrEmpty(baseFileName))
                continue;

            if (!baseFileName.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
                baseFileName += ".aspx";
            var fileName = baseFileName;

            // If the destination already has that file name, or another page in this run
            // already claimed it, add a timestamp and log the collision clearly.
            if (!reservedNames.Add(fileName))
            {
                fileName = GetTimestampedDestinationFileName(baseFileName, reservedNames);
                Console.WriteLine(
                    "  Destination name collision for '{0}'. Using '{1}' for source page '{2}'.",
                    baseFileName,
                    fileName,
                    page.Title);
            }

            try
            {
                var newPage = await CreatePageShellAsync(context, pnpContext, mapping, fileName).ConfigureAwait(false);
                //new
                CleanupTemplatePlaceholders(newPage, mapping);
                var column = GetContentTargetColumn(newPage, mapping);

                var collapsibleSection = GetTemplateCollapsibleSection(newPage, mapping);
                var collapsibleColumn = collapsibleSection?.Columns[0];


                var sourcePageUrl = BuildSourcePageUrl(item.SourceSiteRoot, page.RelativeUrl);
                // source link to read as "Source: [full url]" at the top of the page.
                // Add the source page link first so reviewers can always jump back to the original page.
                var encodedSourceUrl = System.Net.WebUtility.HtmlEncode(sourcePageUrl);
                var linkHtml = $"<p><strong>Source:</strong> <a href=\"{encodedSourceUrl}\" target=\"_blank\" rel=\"noopener\">{encodedSourceUrl}</a></p>";
                newPage.AddControl(newPage.NewTextPart(linkHtml), column);

                // For Contact pages, show the source service-page metadata near the top of the page.
                // This keeps phone/email/hours visible without mixing them into the main body content.
                /*
                var serviceMetadataHtml = BuildServicePageMetadataHtml(item.ServiceMetadata, mapping);
                if (!string.IsNullOrWhiteSpace(serviceMetadataHtml))
                {
                    newPage.AddControl(newPage.NewTextPart(serviceMetadataHtml), column);
                }
                */

                // A visible inventory of the classic source web parts so
                // reviewers can see what existed on the source page without recreating those
                // classic parts as modern content.
                //var webPartInventoryHtml = BuildWebPartInventoryHtml(item.WebParts);
                // Use the full source URL in the inventory section so editors can copy/paste it directly.
                // Show the source web part inventory after the source link and service metadata.
                // This gives reviewers a structured summary of what existed on the classic page.
                var webPartInventoryHtml = BuildWebPartInventoryHtml(item.SourceSiteRoot, destinationSiteUrl, sourcePageUrl, item.WebParts);
                if (!string.IsNullOrWhiteSpace(webPartInventoryHtml))
                {
                    newPage.AddControl(newPage.NewTextPart(webPartInventoryHtml), column);
                }

                /*
                // Build one reviewer-facing link table from every source we currently understand:
                // list-item quick links, page body links, and CEWP links from classic web parts.
                var sourceLinksHtml = BuildSourceLinksHtml(
                    item.SourceSiteRoot,
                    item.QuickLinks,
                    item.PageBodyHtml,
                    item.WebParts);

                if (!string.IsNullOrWhiteSpace(sourceLinksHtml))
                {
                    newPage.AddControl(newPage.NewTextPart(sourceLinksHtml), column);
                }
                */

                // Keep the reviewer-facing source-links table paused on Contact pages for now.
                // Those pages are currently mostly mailto links, so this reduces visual noise
                // while preserving the logic for other page types like landing/general pages.
                /*
                if (!string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase))
                {
                    var sourceLinksHtml = BuildSourceLinksHtml(
                        item.SourceSiteRoot,
                        item.QuickLinks,
                        item.PageBodyHtml,
                        item.WebParts);

                    if (!string.IsNullOrWhiteSpace(sourceLinksHtml))
                    {
                        newPage.AddControl(newPage.NewTextPart(sourceLinksHtml), column);
                    }
                }
                */


                if (item.QuickLinks is { Count: > 0 } quickLinks)
                {
                    try
                    {
                        var qlWebPart = await newPage.InstantiateDefaultWebPartAsync(DefaultWebPart.QuickLinks).ConfigureAwait(false);
                        qlWebPart.PropertiesJson = BuildQuickLinksWebPartJson(quickLinks, item.SourceSiteRoot, destinationSiteUrl);
                        newPage.AddControl(qlWebPart, column);
                    }
                    catch
                    {
                        // If Quick Links web part fails, continue without it
                    }
                }

                if (string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase))
                {
                    // AddContactPageBodyContent(newPage, column, item.ServiceMetadata, item.PageBodyHtml);
                    AddContactPageBodyContent(newPage, column, item.ServiceMetadata, item.PageBodyHtml, item.SourceSiteRoot, destinationSiteUrl);
                }
                else if (!string.IsNullOrWhiteSpace(item.PageBodyHtml))
                {
                    //var bodyFormatted = FormatSourceHtmlForModernText(item.PageBodyHtml, item.SourceSiteRoot);
                    var bodyFormatted = FormatSourceHtmlForModernText(item.PageBodyHtml, item.SourceSiteRoot, destinationSiteUrl);
                    if (!string.IsNullOrWhiteSpace(bodyFormatted))
                    {
                        var bodyBlock = "<p><strong>Publishing / Wiki content (from source page)</strong></p>" + bodyFormatted;
                        newPage.AddControl(newPage.NewTextPart(bodyBlock), column);
                    }
                }

                /*
                foreach (var wp in item.WebParts)
                {
                    if (wp.ContentEditorHtml != null && wp.ContentEditorHtml.Length > 0)
                    {
                        var formatted = ContentEditorHtmlFormatter.FormatForModernText(wp.ContentEditorHtml);
                        if (!string.IsNullOrWhiteSpace(formatted))
                            newPage.AddControl(newPage.NewTextPart(formatted), column);
                    }
                }
                */

                /*
                foreach (var wp in item.WebParts)
                {
                    if (string.IsNullOrWhiteSpace(wp.ContentEditorHtml))
                        continue;

                    // Build one clean text block for classic content so we can:
                    // 1. add the source web part title as an H3
                    // 2. remove leading empty paragraphs like <p>&nbsp;</p>
                    // 3. avoid duplicating the same heading from the source HTML
                    //var formatted = BuildClassicWebPartTextBlock(wp);
                    var formatted = BuildClassicWebPartTextBlock(wp, item.SourceSiteRoot, destinationSiteUrl);

                    if (!string.IsNullOrWhiteSpace(formatted))
                    {
                        newPage.AddControl(newPage.NewTextPart(formatted), column);
                    }
                }
                */

                foreach (var wp in item.WebParts)
                {
                    if (string.IsNullOrWhiteSpace(wp.ContentEditorHtml))
                        continue;

                    if (ShouldSkipClassicWebPartBodyMigration(wp))
                        continue;

                    var useTemplateCollapsibleSection =
                        collapsibleColumn != null &&
                        ShouldUseTemplateCollapsibleSection(item.WebParts, wp);

                    if (useTemplateCollapsibleSection && collapsibleSection != null)
                    {
                        collapsibleSection.DisplayName = wp.Title;
                    }

                    var formatted = BuildClassicWebPartTextBlock(
                        wp,
                        item.SourceSiteRoot,
                        destinationSiteUrl,
                        includeTitleHeading: !useTemplateCollapsibleSection);

                    if (!string.IsNullOrWhiteSpace(formatted))
                    {
                        newPage.AddControl(
                            newPage.NewTextPart(formatted),
                            useTemplateCollapsibleSection ? collapsibleColumn! : column);
                    }
                }



                var pageTitle = (page.Title ?? "").Trim();
                if (!string.IsNullOrWhiteSpace(pageTitle))
                    newPage.PageTitle = pageTitle;

                // Landing templates already include a hero/banner region. Remove the modern
                // page header again right before save so SharePoint is less likely to leave a
                // second standalone title above the template hero image.
                if (string.Equals(mapping.DestinationTemplateFileName, "Landing-page.aspx", StringComparison.OrdinalIgnoreCase))
                {
                    newPage.RemovePageHeader();
                }

                await newPage.SaveAsync(fileName).ConfigureAwait(false);
                created++;

                // Post-save steps should not make an already-created page look like a total failure.
                // If content type assignment or metadata copy fails, keep the page and log the issue.
                try
                {
                    ApplyDestinationContentType(context, fileName, mapping.DestinationContentType);

                    // After the Contact content type is applied, copy simple source service fields
                    // into the real Site Pages item so they appear in Page details.
                    ApplyContactPageMetadata(context, fileName, mapping, item.ServiceMetadata);
                }
                catch (Exception ex)
                {
                    Console.WriteLine(
                        "  Warning: destination page '{0}' was created, but post-save setup failed: {1}",
                        fileName,
                        ex.Message);
                }

            }
            catch (Exception ex)
            {
                Console.WriteLine(
                    "  Failed before destination page save '{0}' from source page '{1}' ({2}): {3}",
                    fileName,
                    page.Title,
                    page.FileName,
                    ex.Message);
            }
        }

        return created;
    }

    /// <summary>
    /// Builds the Quick Links web part PropertiesJson from extracted link items (e.g. from list item SP.FieldUrlValue fields).
    /// </summary>
    private static string BuildQuickLinksWebPartJson(IReadOnlyList<QuickLinkItem> links, string sourceSiteRoot, string destinationSiteUrl)
    {
        if (links == null || links.Count == 0) return "{}";
        var id = Guid.NewGuid().ToString("D");
        var webPartTitle = "Important links";
        //var searchablePlainTexts = new JsonObject { ["title"] = "Related links" };
        var searchablePlainTexts = new JsonObject { ["title"] = webPartTitle };
        var linksObj = new JsonObject { ["baseUrl"] = "" };
        var propertiesItems = new JsonArray();
        for (var i = 0; i < links.Count; i++)
        {
            var link = links[i];
            var resolvedUrl = ResolveMigratedLinkUrl(sourceSiteRoot, destinationSiteUrl, link.Url);

            var displayTitle = string.IsNullOrWhiteSpace(link.Title) ? resolvedUrl : link.Title.Trim();
            //var iconName = MapQuickLinkIconName(displayTitle);
            var iconName = MapQuickLinkIconName(displayTitle, link.Url);

            searchablePlainTexts[$"items[{i}].title"] = displayTitle;
            linksObj[$"items[{i}].sourceItem.url"] = resolvedUrl;

            propertiesItems.Add(new JsonObject
            {
                ["sourceItem"] = new JsonObject
                {
                    ["itemType"] = 2,
                    ["fileExtension"] = "",
                    ["progId"] = ""
                },
                ["title"] = displayTitle,
                ["thumbnailType"] = 2,
                ["fabricReactIcon"] = new JsonObject
                {
                    ["iconName"] = iconName
                },
                ["id"] = links.Count - i,
                ["description"] = "",
                ["altText"] = ""
            });

            /*
            searchablePlainTexts[$"items[{i}].title"] = link.Title ?? resolvedUrl;
            linksObj[$"items[{i}].sourceItem.url"] = resolvedUrl;
            propertiesItems.Add(new JsonObject
            {
                ["sourceItem"] = new JsonObject
                {
                    ["itemType"] = 2,
                    ["fileExtension"] = "",
                    ["progId"] = ""
                },
                ["thumbnailType"] = 3,
                ["id"] = links.Count - i,
                ["description"] = "",
                ["altText"] = ""
            });
            */
        }
        var serverProcessedContent = new JsonObject
        {
            ["htmlStrings"] = new JsonObject(),
            ["searchablePlainTexts"] = searchablePlainTexts,
            ["imageSources"] = new JsonObject(),
            ["links"] = linksObj,
            ["componentDependencies"] = new JsonObject { ["layoutComponentId"] = "706e33c8-af37-4e7b-9d22-6e5694d92a6f" }
        };
        var webPartData = new JsonObject
        {
            ["id"] = "c70391ea-0b10-4ee9-b2b4-006d3fcad0cd",
            ["instanceId"] = id,
            //  ["title"] = "Related links",
            ["title"] = webPartTitle,
            ["description"] = "Add links to important documents and pages.",
            ["serverProcessedContent"] = serverProcessedContent,
            ["dataVersion"] = "2.2",
            ["properties"] = new JsonObject
            {
                ["items"] = propertiesItems,
                ["title"] = webPartTitle,
                ["isMigrated"] = true,
                ["layoutId"] = "List",
                ["shouldShowThumbnail"] = true,
                ["listLayoutOptions"] = new JsonObject
                {
                    ["showDescription"] = false,
                    ["showIcon"] = true
                },
                ["hideWebPartWhenEmpty"] = true,
                ["dataProviderId"] = "QuickLinks",
                ["webId"] = "00000000-0000-0000-0000-000000000000",
                ["siteId"] = "00000000-0000-0000-0000-000000000000"
            }
        };
        var control = new JsonObject
        {
            ["controlType"] = 3,
            ["id"] = id,
            ["position"] = new JsonObject { ["zoneIndex"] = 1, ["sectionIndex"] = 1, ["controlIndex"] = 1, ["layoutIndex"] = 1 },
            ["webPartId"] = "c70391ea-0b10-4ee9-b2b4-006d3fcad0cd",
            ["webPartData"] = webPartData,
            ["emphasis"] = new JsonObject(),
            ["reservedHeight"] = 164,
            ["reservedWidth"] = 744,
            ["addedFromPersistedData"] = true
        };
        return control.ToJsonString(new JsonSerializerOptions { WriteIndented = false });
    }

    /// <summary>
    /// Builds HTML listing web part zones and web part names/types for display on the destination page (below the source link).
    /// </summary>
    /// <summary>
    /// Builds a cleaner HTML table for the classic source web part inventory.
    /// - a nicer table layout
    /// - the full source URL
    /// - no Description/summary column because it is hard to scan
    /// </summary>
    private static string BuildWebPartInventoryHtml(string sourceSiteRoot, string destinationSiteUrl, string sourcePageUrl, IReadOnlyList<ClassicWebPartInfo> webParts)
    {
        var safeSourceUrl = System.Net.WebUtility.HtmlEncode(sourcePageUrl ?? string.Empty);
        /*
        var html = new List<string>
        {
            "<p><strong>Source page web parts</strong></p>",
            "<table style=\"border-collapse:collapse;width:100%;margin-bottom:12px;\">",
            "<tbody>",
            "<tr>",
            "<td style=\"border:1px solid #d0d7de;padding:8px;font-weight:600;width:180px;\">Source page URL</td>",
            $"<td style=\"border:1px solid #d0d7de;padding:8px;\"><a href=\"{safeSourceUrl}\" target=\"_blank\" rel=\"noopener\">{safeSourceUrl}</a></td>",
            "</tr>",
            "</tbody>",
            "</table>"
        };
        */

        var html = new List<string>
        {
            "<p><strong>Source page web parts</strong></p>"
        };


        if (webParts == null || webParts.Count == 0)
        {
            html.Add("<p>No classic web parts detected on source page.</p>");
            return string.Join("", html);
        }

        html.Add("<table style=\"border-collapse:collapse;width:100%;\">");
        html.Add("<thead>");
        html.Add("<tr>");
        // Keep only the structural columns here; links will go in a separate table.
        html.Add("<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Zone</th>");
        html.Add("<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Index</th>");
        html.Add("<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Title</th>");
        html.Add("<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Type</th>");
        html.Add("<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">URL</th>");
        html.Add("</tr>");
        html.Add("</thead>");
        html.Add("<tbody>");

        foreach (var wp in webParts)
        {

            var zone = string.IsNullOrWhiteSpace(wp.ZoneId) ? "-" : System.Net.WebUtility.HtmlEncode(wp.ZoneId);
            var title = string.IsNullOrWhiteSpace(wp.Title) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Title);
            var type = string.IsNullOrWhiteSpace(wp.Type) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Type);

            // Normalize relative source URLs into full browser-ready links so editors
            // can copy and paste them directly into a browser.
            var fullTargetUrl = string.IsNullOrWhiteSpace(wp.TargetUrl)
                ? string.Empty
                : ResolveMigratedLinkUrl(sourceSiteRoot, destinationSiteUrl, wp.TargetUrl);
            //  : ResolveSourceLinkUrl(sourceSiteRoot, destinationSiteUrl, wp.TargetUrl);

            var safeUrlCell = string.IsNullOrWhiteSpace(fullTargetUrl)
                ? "-"
                : $"<a href=\"{System.Net.WebUtility.HtmlEncode(fullTargetUrl)}\" target=\"_blank\" rel=\"noopener\">{System.Net.WebUtility.HtmlEncode(fullTargetUrl)}</a>";

            html.Add("<tr>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{zone}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{wp.ZoneIndex}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{title}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{type}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{safeUrlCell}</td>");
            html.Add("</tr>");

            /*
            var zone = string.IsNullOrWhiteSpace(wp.ZoneId) ? "-" : System.Net.WebUtility.HtmlEncode(wp.ZoneId);
            var title = string.IsNullOrWhiteSpace(wp.Title) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Title);
            var type = string.IsNullOrWhiteSpace(wp.Type) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Type);

            // Use the stored source summary as reviewer-facing context.
            // Keep it short so the table stays readable, but do not remove it entirely.
            var detailsText = NormalizeTextContent(wp.InternalContentOrSummary);
            if (string.IsNullOrWhiteSpace(detailsText))
                detailsText = "-";
            else if (detailsText.Length > 220)
                detailsText = detailsText[..220] + "...";

            var safeDetails = System.Net.WebUtility.HtmlEncode(detailsText);

            html.Add("<tr>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{zone}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{wp.ZoneIndex}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{title}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{type}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{safeDetails}</td>");
            html.Add("</tr>");
            */
        }


        /* old one
        foreach (var wp in webParts)
        {
            var zone = string.IsNullOrWhiteSpace(wp.ZoneId) ? "-" : System.Net.WebUtility.HtmlEncode(wp.ZoneId);
            var title = string.IsNullOrWhiteSpace(wp.Title) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Title);
            var type = string.IsNullOrWhiteSpace(wp.Type) ? "-" : System.Net.WebUtility.HtmlEncode(wp.Type);

            // Keep this table easy to scan by omitting the Description/summary text.
            html.Add("<tr>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{zone}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{wp.ZoneIndex}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{title}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{type}</td>");
            html.Add("</tr>");
        }
        */

        html.Add("</tbody>");
        html.Add("</table>");
        return string.Join("", html);
    }

    /// <summary>
    /// Builds a reviewer-facing table of source links found on the classic page.
    /// This is broader than list-item quick links: it also includes links found
    /// in the page body and in Content Editor Web Parts.
    /// </summary>
    private static string BuildSourceLinksHtml(
        string sourceSiteRoot,
        IReadOnlyList<QuickLinkItem>? quickLinks,
        string? pageBodyHtml,
        IReadOnlyList<ClassicWebPartInfo> webParts)
    {
        var rows = new List<(string Source, string Title, string Url)>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void TryAddRow(string source, string? title, string? url)
        {
            if (string.IsNullOrWhiteSpace(url))
                return;

            var fullUrl = ResolveSourceLinkUrl(sourceSiteRoot, url);
            if (string.IsNullOrWhiteSpace(fullUrl))
                return;

            var cleanTitle = string.IsNullOrWhiteSpace(title) ? fullUrl : title.Trim();

            // Deduplicate repeated links so reviewers do not get noisy tables.
            var dedupeKey = $"{source}|{cleanTitle}|{fullUrl}";
            if (!seen.Add(dedupeKey))
                return;

            rows.Add((source, cleanTitle, fullUrl));
        }

        if (quickLinks != null)
        {
            foreach (var link in quickLinks)
            {
                TryAddRow("List item quick link", link.Title, link.Url);
            }
        }

        foreach (var link in ExtractLinksFromHtml(pageBodyHtml))
        {
            TryAddRow("Page body", link.Title, link.Url);
        }

        foreach (var wp in webParts)
        {
            if (string.IsNullOrWhiteSpace(wp.ContentEditorHtml))
                continue;

            var sourceLabel = string.IsNullOrWhiteSpace(wp.Title)
                ? "Content Editor Web Part"
                : $"Web part: {wp.Title}";

            foreach (var link in ExtractLinksFromHtml(wp.ContentEditorHtml))
            {
                TryAddRow(sourceLabel, link.Title, link.Url);
            }
        }

        if (rows.Count == 0)
            return string.Empty;

        var html = new List<string>
        {
            "<p><strong>Source links found on source page</strong></p>",
            "<table style=\"border-collapse:collapse;width:100%;margin-bottom:12px;\">",
            "<thead>",
            "<tr>",
            "<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Source</th>",
            "<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">Title</th>",
            "<th style=\"border:1px solid #d0d7de;padding:8px;text-align:left;\">URL</th>",
            "</tr>",
            "</thead>",
            "<tbody>"
        };

        foreach (var row in rows)
        {
            var safeSource = System.Net.WebUtility.HtmlEncode(row.Source);
            var safeTitle = System.Net.WebUtility.HtmlEncode(row.Title);
            var safeUrl = System.Net.WebUtility.HtmlEncode(row.Url);

            html.Add("<tr>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{safeSource}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\">{safeTitle}</td>");
            html.Add($"<td style=\"border:1px solid #d0d7de;padding:8px;\"><a href=\"{safeUrl}\" target=\"_blank\" rel=\"noopener\">{safeUrl}</a></td>");
            html.Add("</tr>");
        }

        html.Add("</tbody>");
        html.Add("</table>");

        return string.Join("", html);
    }

    /// <summary>
    /// Extracts anchor tags from source HTML and returns title + href pairs.
    /// Decode HTML entities in both the text and href so values like mailto&#58;
    /// become normal browser-ready links before we resolve them.
    /// </summary>
    private static IReadOnlyList<QuickLinkItem> ExtractLinksFromHtml(string? html)
    {
        if (string.IsNullOrWhiteSpace(html))
            return Array.Empty<QuickLinkItem>();

        var doc = new HtmlDocument();
        doc.LoadHtml(html);

        var anchors = doc.DocumentNode.SelectNodes("//a[@href]");
        if (anchors == null || anchors.Count == 0)
            return Array.Empty<QuickLinkItem>();

        var results = new List<QuickLinkItem>();

        foreach (var anchor in anchors)
        {
            var rawHref = anchor.GetAttributeValue("href", string.Empty)?.Trim();
            if (string.IsNullOrWhiteSpace(rawHref))
                continue;

            // Decode encoded href values like mailto&#58;someone@example.com.
            var href = HtmlEntity.DeEntitize(rawHref).Trim();
            if (string.IsNullOrWhiteSpace(href))
                continue;

            // Ignore empty page-jump links and javascript pseudo-links.
            if (href.StartsWith("#", StringComparison.OrdinalIgnoreCase) ||
                href.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var title = HtmlEntity.DeEntitize(anchor.InnerText ?? string.Empty).Trim();
            results.Add(new QuickLinkItem(title, href));
        }

        return results;
    }

    internal static string ResolveMigratedLinkUrl(string sourceSiteRoot, string destinationSiteUrl, string rawUrl)
    {
        if (string.IsNullOrWhiteSpace(rawUrl))
            return string.Empty;

        var url = HtmlEntity.DeEntitize(rawUrl).Trim();

        // Preserve non-page links exactly as they are.
        if (url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("tel:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("#", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase))
        {
            return url;
        }

        if (string.IsNullOrWhiteSpace(sourceSiteRoot) || string.IsNullOrWhiteSpace(destinationSiteUrl))
            return url;

        var sourceSiteUri = new Uri(sourceSiteRoot.TrimEnd('/') + "/", UriKind.Absolute);
        var destinationSiteUri = new Uri(destinationSiteUrl.TrimEnd('/') + "/", UriKind.Absolute);

        Uri candidateUri;
        if (Uri.TryCreate(url, UriKind.Absolute, out var absoluteUri))
        {
            candidateUri = absoluteUri;
        }
        else
        {
            candidateUri = new Uri(sourceSiteUri, url);
        }

        // If it is not on the same source host, leave it alone.
        if (!string.Equals(candidateUri.Host, sourceSiteUri.Host, StringComparison.OrdinalIgnoreCase))
            return candidateUri.ToString();

        var sourceSitePath = sourceSiteUri.AbsolutePath.TrimEnd('/');
        var candidatePath = candidateUri.AbsolutePath;

        // Only rewrite links that begin with the same source site path.
        if (!candidatePath.StartsWith(sourceSitePath, StringComparison.OrdinalIgnoreCase))
            return candidateUri.ToString();

        var relativePath = candidatePath.Substring(sourceSitePath.Length);
        if (string.IsNullOrEmpty(relativePath))
            relativePath = "/";
        if (!relativePath.StartsWith("/"))
            relativePath = "/" + relativePath;

        // Classic publishing pages become modern Site Pages.
        if (relativePath.StartsWith("/Pages/", StringComparison.OrdinalIgnoreCase))
        {
            relativePath = "/SitePages/" + relativePath.Substring("/Pages/".Length);
        }

        var rewrittenPath = destinationSiteUri.AbsolutePath.TrimEnd('/') + relativePath;

        return $"{destinationSiteUri.Scheme}://{destinationSiteUri.Authority}{rewrittenPath}{candidateUri.Query}{candidateUri.Fragment}";
    }



    /// <summary>
    /// Converts source links into full browser-ready URLs when possible.
    /// Keep non-http links like mailto: and tel: unchanged instead of incorrectly
    /// treating them as site-relative intranet URLs.
    /// </summary>
    private static string ResolveSourceLinkUrl(string sourceSiteRoot, string rawUrl)
    {
        if (string.IsNullOrWhiteSpace(rawUrl))
            return string.Empty;

        var url = rawUrl.Trim();

        // Preserve mailto/tel links exactly as links, not as intranet-relative paths.
        if (url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ||
            url.StartsWith("tel:", StringComparison.OrdinalIgnoreCase))
        {
            return url;
        }

        if (Uri.TryCreate(url, UriKind.Absolute, out var absoluteUri))
            return absoluteUri.ToString();

        if (string.IsNullOrWhiteSpace(sourceSiteRoot))
            return url;

        var baseUri = new Uri(sourceSiteRoot.TrimEnd('/') + "/", UriKind.Absolute);
        var resolved = new Uri(baseUri, url);

        return resolved.ToString();
    }



    /// <summary>
    /// Formats source HTML for a modern Text web part and rewrites relative links
    /// into full browser-ready URLs using the same source-link resolver we use for
    /// the reviewer tables.
    /// </summary>
    private static string FormatSourceHtmlForModernText(string? html, string sourceSiteRoot, string destinationSiteUrl)
    {
        var formatted = ContentEditorHtmlFormatter.FormatForModernText(html);
        if (string.IsNullOrWhiteSpace(formatted))
            return string.Empty;

        var doc = new HtmlDocument();
        doc.LoadHtml(formatted);

        var anchors = doc.DocumentNode.SelectNodes("//a[@href]");
        if (anchors == null || anchors.Count == 0)
            return doc.DocumentNode.InnerHtml;

        foreach (var anchor in anchors)
        {
            var rawHref = anchor.GetAttributeValue("href", string.Empty)?.Trim();
            if (string.IsNullOrWhiteSpace(rawHref))
                continue;

            var href = HtmlEntity.DeEntitize(rawHref).Trim();
            if (string.IsNullOrWhiteSpace(href))
                continue;

            // Leave page jumps and javascript pseudo-links alone.
            if (href.StartsWith("#", StringComparison.OrdinalIgnoreCase) ||
                href.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var resolvedHref = ResolveMigratedLinkUrl(sourceSiteRoot, destinationSiteUrl, href);
            if (!string.IsNullOrWhiteSpace(resolvedHref))
            {
                anchor.SetAttributeValue("href", resolvedHref);
            }
        }

        return doc.DocumentNode.InnerHtml;
    }

    /*
  private static string ResolveSourceLinkUrl(string sourceSiteRoot, string rawUrl)
  {
      if (string.IsNullOrWhiteSpace(rawUrl))
          return string.Empty;

      var url = rawUrl.Trim();

      if (url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ||
          url.StartsWith("tel:", StringComparison.OrdinalIgnoreCase))
      {
          return url;
      }

      if (Uri.TryCreate(url, UriKind.Absolute, out var absoluteUri))
          return absoluteUri.ToString();

      if (string.IsNullOrWhiteSpace(sourceSiteRoot))
          return url;

      var baseUri = new Uri(sourceSiteRoot.TrimEnd('/') + "/", UriKind.Absolute);
      var resolved = new Uri(baseUri, url);

      return resolved.ToString();
  }
  */




    /// <summary>
    /// Builds a small metadata table for Contact pages using service-page fields
    /// pulled from the classic source page.
    /// </summary>
    private static string BuildServicePageMetadataHtml(ServicePageMetadata? serviceMetadata, PageMappingSettings mapping)
    {
        // Only Contact pages should show this block.
        if (!string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase))
            return string.Empty;

        // If the source page did not have service metadata, render nothing.
        if (serviceMetadata == null)
            return string.Empty;

        var rows = new List<string>();

        void AddRow(string label, string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return;

            var safeLabel = System.Net.WebUtility.HtmlEncode(label);
            var safeValue = System.Net.WebUtility.HtmlEncode(value);

            // Render email as a clickable mailto link instead of plain text.
            if (label.Equals("Email", StringComparison.OrdinalIgnoreCase) && value.Contains("@"))
            {
                safeValue = $"<a href=\"mailto:{System.Net.WebUtility.HtmlEncode(value)}\">{System.Net.WebUtility.HtmlEncode(value)}</a>";
            }

            rows.Add(
                "<tr>" +
                $"<td style=\"border:1px solid #d0d7de;padding:8px;font-weight:600;width:180px;\">{safeLabel}</td>" +
                $"<td style=\"border:1px solid #d0d7de;padding:8px;\">{safeValue}</td>" +
                "</tr>");
        }

        // Add only fields that actually have values on the source page.
        AddRow("Phone", serviceMetadata.Phone);
        AddRow("Toll free", serviceMetadata.TollFree);
        AddRow("Fax", serviceMetadata.Fax);
        AddRow("Email", serviceMetadata.Email);
        AddRow("Hours", serviceMetadata.Hours);

        if (rows.Count == 0)
            return string.Empty;

        return string.Join("", new[]
        {
            "<p><strong>Source page metadata</strong></p>",
            "<table style=\"border-collapse:collapse;width:100%;margin-bottom:12px;\">",
            "<tbody>",
            string.Join("", rows),
            "</tbody>",
            "</table>"
        });
    }

    /* old one
    private static string BuildWebPartInventoryHtml(IReadOnlyList<ClassicWebPartInfo> webParts)
    {

        old one
        // this section on every migrated page so reviewers can always
        // see whether classic web parts were detected on the source page.
        var lines = new List<string> { "<p><strong>Source page web parts</strong></p>" };

        if (webParts == null || webParts.Count == 0)
        {
            lines.Add("<p>No classic web parts detected on source page.</p>");
            return string.Join("", lines);
        }

        lines.Add("<ul>");
        foreach (var wp in webParts)
        {
            var zone = string.IsNullOrWhiteSpace(wp.ZoneId) ? "—" : System.Net.WebUtility.HtmlEncode(wp.ZoneId);
            var title = string.IsNullOrWhiteSpace(wp.Title) ? "—" : System.Net.WebUtility.HtmlEncode(wp.Title);
            var type = string.IsNullOrWhiteSpace(wp.Type) ? "—" : System.Net.WebUtility.HtmlEncode(wp.Type);
            var summary = wp.InternalContentOrSummary ?? "";
            var detail = string.IsNullOrWhiteSpace(summary) ? "" : " — " + System.Net.WebUtility.HtmlEncode(summary.Length > 120 ? summary[..120] + "…" : summary);
            lines.Add($"<li>Zone: {zone}, Index: {wp.ZoneIndex}, Title: \"{title}\", Type: {type}{detail}</li>");
        }
        lines.Add("</ul>");
        return string.Join("", lines);
        
    }
    */

    /// <summary>
    /// Builds the full URL to the source page (read-only; used for the link on the destination).
    /// Uses authority (scheme + host) + path so the path is not duplicated when RelativeUrl is site-relative.
    /// </summary>
    private static string BuildSourcePageUrl(string sourceSiteRoot, string relativeOrServerRelativePath)
    {
        if (string.IsNullOrWhiteSpace(sourceSiteRoot)) return "";
        var baseUri = new Uri(sourceSiteRoot.TrimEnd('/') + "/", UriKind.Absolute);
        var authority = baseUri.GetLeftPart(UriPartial.Authority);
        var path = (relativeOrServerRelativePath ?? "").Trim().TrimStart('/');
        if (string.IsNullOrEmpty(path)) return sourceSiteRoot.TrimEnd('/');
        return authority + "/" + path;
    }

    private static string GetDestinationFileName(string sourceFileName)
    {
        if (string.IsNullOrWhiteSpace(sourceFileName))
            return string.Empty;
        var name = sourceFileName.Trim();
        if (name.Equals("Default.aspx", StringComparison.OrdinalIgnoreCase))
            return "Default.aspx";
        return name;
    }

    private static string GetTimestampedDestinationFileName(string baseFileName, ISet<string> reservedNames)
    {
        var baseName = System.IO.Path.GetFileNameWithoutExtension(baseFileName);
        var ext = System.IO.Path.GetExtension(baseFileName);

        for (var attempt = 0; ; attempt++)
        {
            var stamp = DateTime.Now.ToString("yyyyMMdd-HHmmssfff");
            var candidate = attempt == 0
                ? $"{baseName}-{stamp}{ext}"
                : $"{baseName}-{stamp}-{attempt}{ext}";

            if (reservedNames.Add(candidate))
            {
                return candidate;
            }
        }
    }

    /// <summary>
    /// Derives a filename-safe prefix from the source site URL (e.g. "https://legacy-portal.example/sites/policies" -> "policies_").
    /// </summary>
    private static string GetPrefixFromSourceSiteRoot(string? sourceSiteRoot)
    {
        if (string.IsNullOrWhiteSpace(sourceSiteRoot))
            return "";
        try
        {
            var uri = new Uri(sourceSiteRoot.TrimEnd('/'), UriKind.Absolute);
            var path = uri.AbsolutePath.Trim('/');
            if (string.IsNullOrEmpty(path))
                return "";
            var segment = path.Split('/').LastOrDefault()?.Trim();
            if (string.IsNullOrEmpty(segment))
                return "";
            var safe = new string(segment.Select(c => char.IsLetterOrDigit(c) || c == '-' ? c : '_').ToArray()).Trim('_');
            if (string.IsNullOrEmpty(safe))
                return "";
            return safe + "_";
        }
        catch
        {
            return "";
        }
    }

    private static async Task<IPage> CreatePageShellAsync(
        ClientContext context,
        PnPContext pnpContext,
        PageMappingSettings mapping,
        string fileName)
    {
        if (string.IsNullOrWhiteSpace(mapping.DestinationTemplateFileName))
        {
            var fallbackPage = await pnpContext.Web.NewPageAsync(PageLayoutType.Article).ConfigureAwait(false);
            fallbackPage.AddSection(CanvasSectionTemplate.OneColumn, 1);
            return fallbackPage;
        }

        var list = context.Web.Lists.GetByTitle("Site Pages");
        context.Load(list, l => l.RootFolder.ServerRelativeUrl);
        context.ExecuteQuery();

        var sitePagesUrl = list.RootFolder.ServerRelativeUrl.TrimEnd('/');
        var templateUrl = $"{sitePagesUrl}/Templates/{mapping.DestinationTemplateFileName}";
        var destinationUrl = $"{sitePagesUrl}/{fileName}";

        var templateFile = await pnpContext.Web.GetFileByServerRelativeUrlAsync(templateUrl).ConfigureAwait(false);
        await templateFile.CopyToAsync(destinationUrl, false, new PnP.Core.Model.SharePoint.MoveCopyOptions()).ConfigureAwait(false);

        var pages = await pnpContext.Web.GetPagesAsync(fileName).ConfigureAwait(false);
        var page = pages.FirstOrDefault(p => string.Equals(p.Name, fileName, StringComparison.OrdinalIgnoreCase));

        if (page == null)
        {
            throw new InvalidOperationException(
                $"Could not load copied template page '{fileName}' from template '{mapping.DestinationTemplateFileName}'.");
        }

        if (page.Sections.Count == 0)
        {
            page.AddSection(CanvasSectionTemplate.OneColumn, 1);
        }

        return page;
    }

    private static ICanvasColumn GetContentTargetColumn(IPage page, PageMappingSettings mapping)
    {
        if (page.Sections.Count == 0)
        {
            page.AddSection(CanvasSectionTemplate.OneColumn, 1);
            return page.Sections[0].Columns[0];
        }

        // General and Contact templates already have a useful main content area.
        // After placeholder cleanup, we want migrated content to flow into that area
        // instead of creating a disconnected section lower on the page.
        var usePrimaryTemplateColumn =
            string.Equals(mapping.DestinationTemplateFileName, "General-page.aspx", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase);

        if (usePrimaryTemplateColumn)
        {
            return page.Sections[0].Columns[0];
        }

        // When using saved templates, append migrated content in a fresh section at the bottom
        // instead of injecting it into the template's first available column.
        if (!string.IsNullOrWhiteSpace(mapping.DestinationTemplateFileName))
        {
            page.AddSection(CanvasSectionTemplate.OneColumn, 1);
        }

        return page.Sections[^1].Columns[0];
    }

    private static ICanvasSection? GetTemplateCollapsibleSection(IPage page, PageMappingSettings mapping)
    {
        if (!string.Equals(mapping.DestinationTemplateFileName, "General-page.aspx", StringComparison.OrdinalIgnoreCase))
            return null;

        return page.Sections.FirstOrDefault(s => s.Collapsible && s.Columns.Count > 0);
    }

    private static bool ShouldUseTemplateCollapsibleSection(
        IReadOnlyList<ClassicWebPartInfo> webParts,
        ClassicWebPartInfo candidate)
    {
        if (!string.Equals(candidate.Type, "Content Editor", StringComparison.OrdinalIgnoreCase))
            return false;

        var hasTabbedWebPart = webParts.Any(w =>
            string.Equals(w.Type, "Tabbed Web Part", StringComparison.OrdinalIgnoreCase));

        var contentEditors = webParts
            .Where(w => string.Equals(w.Type, "Content Editor", StringComparison.OrdinalIgnoreCase))
            .ToList();

        // Safe first rule:
        // if the source page has one tabbed/accordion wrapper and exactly one CEWP,
        // use the template's single collapsible section for that CEWP.
        return hasTabbedWebPart &&
            contentEditors.Count == 1 &&
            string.Equals(contentEditors[0].Title, candidate.Title, StringComparison.OrdinalIgnoreCase);
    }

    internal static bool ShouldSkipClassicWebPartBodyMigration(ClassicWebPartInfo wp)
    {
        // List and document-library web parts can leak noisy classic markup into
        // the modern page body. Keep them in the reviewer inventory table, but do
        // not recreate them as HTML body content.
        return string.Equals(wp.Type, "Document Library", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(wp.Type, "List", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(wp.Type, "List View", StringComparison.OrdinalIgnoreCase);
    }



    private static void CleanupTemplatePlaceholders(IPage page, PageMappingSettings mapping)
    {
        if (page == null)
            throw new ArgumentNullException(nameof(page));

        // Landing pages already carry a large visual banner inside the saved template.
        // Remove the modern page header so the page does not show a second, separate title region above it.
        if (string.Equals(mapping.DestinationTemplateFileName, "Landing-page.aspx", StringComparison.OrdinalIgnoreCase))
        {
            page.RemovePageHeader();
        }

        // Temporary diagnostics: inspect header controls separately from body controls.
        // Some template placeholder pieces may live in the page header collection rather than in normal sections.
        Console.WriteLine("Header controls count: {0}", page.HeaderControls.Count);

        foreach (var headerControl in page.HeaderControls.ToList())
        {
            Console.WriteLine("Header control type: {0}", headerControl.GetType().Name);

            if (headerControl is IPageText headerTextControl)
            {
                var normalizedHeaderText = NormalizeTextContent(headerTextControl.Text);
                Console.WriteLine("  Header text content: '{0}'", normalizedHeaderText);
            }
            else if (headerControl is IPageWebPart headerWebPartControl)
            {
                Console.WriteLine("  Header web part title: '{0}'", headerWebPartControl.Title ?? "");
            }
        }

        var placeholders = GetTemplatePlaceholderTexts(mapping);
        // testing
        /*
        if (placeholders.Count == 0)
            return;
            */

        foreach (var section in page.Sections.ToList())
        {
            Console.WriteLine(
                "Template section: Collapsible={0}, DisplayName='{1}', Columns={2}",
                section.Collapsible,
                section.DisplayName ?? "",
                section.Columns.Count);

            foreach (var column in section.Columns.ToList())
            {
                foreach (var control in column.Controls.ToList())
                {
                    Console.WriteLine("  Control type: {0}", control.GetType().Name);

                    if (control is IPageText textControl)
                    {
                        var normalizedText = NormalizeTextContent(textControl.Text);
                        Console.WriteLine("    Text control content: '{0}'", normalizedText);

                        var isNamedPlaceholder = placeholders.Any(p =>
                            normalizedText.Contains(p, StringComparison.OrdinalIgnoreCase));

                        var isDatePlaceholder = IsTemplateDatePlaceholder(normalizedText, mapping);

                        if (isNamedPlaceholder || isDatePlaceholder)
                        {
                            //column.Controls.Remove(control);
                            // Delete the template starter control from the page itself.
                            // Removing it from the collection was not enough to persist the change.
                            control.Delete();
                        }
                    }
                    else if (control is IPageWebPart webPartControl)
                    {
                        var webPartTitle = webPartControl.Title ?? "";
                        Console.WriteLine("    Web part title: '{0}'", webPartTitle);

                        // General and Contact templates include a Banner starter web part that
                        // duplicates the migrated page title/date area, so we remove it before
                        // inserting migrated content.
                        var shouldRemoveBanner =
                            string.Equals(webPartTitle, "Banner", StringComparison.OrdinalIgnoreCase) &&
                            (
                                string.Equals(mapping.DestinationTemplateFileName, "General-page.aspx", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase)
                            );

                        if (shouldRemoveBanner)
                        {
                            // General and Contact templates use a Banner starter web part that creates
                            // an extra title/date block, so remove the control from the page itself.
                            control.Delete();
                        }
                    }

                }
            }
        }
    }

    private static List<string> GetTemplatePlaceholderTexts(PageMappingSettings mapping)
    {
        if (string.Equals(mapping.DestinationTemplateFileName, "General-page.aspx", StringComparison.OrdinalIgnoreCase))
        {
            return new List<string>
            {
                "General page",
                "Text",
                "Collapsible section"
            };
        }

        if (string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase))
        {
            return new List<string>
            {
                "Contact page",
                "We help with"
            };
        }

        return new List<string>();
    }

    private static bool IsTemplateDatePlaceholder(string normalizedText, PageMappingSettings mapping)
    {
        if (string.IsNullOrWhiteSpace(normalizedText))
            return false;

        var isGeneralOrContact =
            string.Equals(mapping.DestinationTemplateFileName, "General-page.aspx", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase);

        if (!isGeneralOrContact)
            return false;

        return DateTime.TryParse(normalizedText, out _);
    }


    private static string NormalizeTextContent(string? html)
    {
        if (string.IsNullOrWhiteSpace(html))
            return string.Empty;

        var doc = new HtmlDocument();
        doc.LoadHtml(html);

        var text = HtmlEntity.DeEntitize(doc.DocumentNode.InnerText ?? string.Empty);
        return text.Trim();
    }

    /// <summary>
    /// Contact pages carry structured Bonzai service fields for "We help with"
    /// and the main contact body. Render those explicitly so the destination
    /// page follows the Contact template more closely than a generic body dump.
    /// </summary>
    private static void AddContactPageBodyContent(
        IPage page,
        ICanvasColumn column,
        ServicePageMetadata? serviceMetadata,
        string? fallbackBodyHtml,
        string sourceSiteRoot,
        string destinationSiteUrl)
    {
        if (!string.IsNullOrWhiteSpace(serviceMetadata?.HelpsWithHtml))
        {
            //var helpsWithFormatted = ContentEditorHtmlFormatter.FormatForModernText(serviceMetadata.HelpsWithHtml);
            var helpsWithFormatted = FormatSourceHtmlForModernText(serviceMetadata.HelpsWithHtml, sourceSiteRoot, destinationSiteUrl);
            if (!string.IsNullOrWhiteSpace(helpsWithFormatted))
            {
                var helpsWithBlock = "<p><strong>We help with</strong></p>" + helpsWithFormatted;
                page.AddControl(page.NewTextPart(helpsWithBlock), column);
            }
        }

        // Service pages store their real body in OwlServicePageContent, which is
        // cleaner than reusing the broad fallback that merges every HTML field.
        var primaryBodyHtml = !string.IsNullOrWhiteSpace(serviceMetadata?.ContentHtml)
            ? serviceMetadata.ContentHtml
            : fallbackBodyHtml;

        if (!string.IsNullOrWhiteSpace(primaryBodyHtml))
        {
            //var bodyFormatted = ContentEditorHtmlFormatter.FormatForModernText(primaryBodyHtml);
            var bodyFormatted = FormatSourceHtmlForModernText(primaryBodyHtml, sourceSiteRoot, destinationSiteUrl);
            if (!string.IsNullOrWhiteSpace(bodyFormatted))
            {
                page.AddControl(page.NewTextPart(bodyFormatted), column);
            }
        }
    }






    internal static string NormalizeDestinationContentTypeName(string? name)
    {
        if (string.IsNullOrWhiteSpace(name))
            return string.Empty;

        var value = name.Trim();

        var firstSpace = value.IndexOf(' ');
        if (firstSpace > 1)
        {
            var prefix = value[..firstSpace];
            if (prefix.Length <= 5 && prefix.All(char.IsUpper))
                value = value[(firstSpace + 1)..].Trim();
        }

        return value;
    }

    private static void ApplyDestinationContentType(ClientContext context, string fileName, string destinationContentTypeName)
    {
        // find the page item in Site Pages
        // find the matching destination content type
        // assign it
        // update the item
        var web = context.Web;
        var list = web.Lists.GetByTitle("Site Pages");

        context.Load(list,
            l => l.ContentTypes,
            l => l.RootFolder.ServerRelativeUrl);
        context.ExecuteQuery();

        // Find the matching destination content type on the Site Pages library
        var normalizedRequestedName = NormalizeDestinationContentTypeName(destinationContentTypeName);

        var targetContentType = list.ContentTypes
            .FirstOrDefault(ct =>
                string.Equals(ct.Name, destinationContentTypeName, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(
                    NormalizeDestinationContentTypeName(ct.Name),
                    normalizedRequestedName,
                    StringComparison.OrdinalIgnoreCase));
        
        if (targetContentType == null)
        {
            var availableNames = string.Join(", ", list.ContentTypes.Select(ct => ct.Name));

            Console.WriteLine(
                "  Warning: destination content type '{0}' was not found in Site Pages. Available content types: {1}. Leaving the page with its default content type.",
                destinationContentTypeName,
                availableNames);
            return;
        }
        /*
        if (targetContentType == null)
        {
            throw new InvalidOperationException(
                $"Destination content type '{destinationContentTypeName}' was not found in Site Pages.");
        }
        */

        // Find the newly created page item by file name
        var query = new CamlQuery
        {
            ViewXml = $@"
        <View>
        <Query>
            <Where>
            <Eq>
                <FieldRef Name='FileLeafRef' />
                <Value Type='File'>{System.Security.SecurityElement.Escape(fileName)}</Value>
            </Eq>
            </Where>
        </Query>
        <RowLimit>1</RowLimit>
        </View>"
        };

        var items = list.GetItems(query);
        context.Load(items);
        context.ExecuteQuery();

        var item = items.FirstOrDefault();
        if (item == null)
        {
            throw new InvalidOperationException(
                $"Could not find destination page item '{fileName}' in Site Pages.");
        }

        // Assign the content type and save
        item["ContentTypeId"] = targetContentType.StringId;
        item.Update();
        context.ExecuteQuery();

    }

    /// <summary>
    /// Copies simple source Service page fields into the destination Site Pages item.
    /// This is what makes values appear in the SharePoint Page details panel,
    /// instead of only showing them in the page body.
    /// </summary>
    private static void ApplyContactPageMetadata(
        ClientContext context,
        string fileName,
        PageMappingSettings mapping,
        ServicePageMetadata? serviceMetadata)
    {
        // Only Contact pages should receive these fields.
        if (!string.Equals(mapping.DestinationTemplateFileName, "Contact-page.aspx", StringComparison.OrdinalIgnoreCase))
            return;

        if (serviceMetadata == null)
            return;

        var web = context.Web;
        var list = web.Lists.GetByTitle("Site Pages");

        // Load field titles + internal names so we can map by display name safely.
        context.Load(list.Fields, fs => fs.Include(f => f.Title, f => f.InternalName));
        context.ExecuteQuery();

        var fieldMap = list.Fields
            .Where(f => !string.IsNullOrWhiteSpace(f.Title) && !string.IsNullOrWhiteSpace(f.InternalName))

            // Site Pages can contain duplicate display titles such as "Title".
            // Group first, then keep the first internal name for each display title
            // so we do not crash while building the lookup.
            .GroupBy(f => f.Title.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                g => g.Key,
                g => g.First().InternalName,
                StringComparer.OrdinalIgnoreCase);

        var query = new CamlQuery
        {
            ViewXml = $@"
    <View>
    <Query>
        <Where>
        <Eq>
            <FieldRef Name='FileLeafRef' />
            <Value Type='File'>{System.Security.SecurityElement.Escape(fileName)}</Value>
        </Eq>
        </Where>
    </Query>
    <RowLimit>1</RowLimit>
    </View>"
        };

        var items = list.GetItems(query);
        context.Load(items);
        context.ExecuteQuery();

        var pageItem = items.FirstOrDefault();
        if (pageItem == null)
            return;

        // Save only the simple Contact metadata fields for now.
        // Leaders is temporarily disabled because it is still interfering with the
        // destination Page details update and making phone/email disappear.
        SetTextFieldIfPresent(pageItem, fieldMap, "Phone", serviceMetadata.Phone);
        SetTextFieldIfPresent(pageItem, fieldMap, "Contact Toll free", serviceMetadata.TollFree);
        SetTextFieldIfPresent(pageItem, fieldMap, "Contact Fax", serviceMetadata.Fax);
        SetTextFieldIfPresent(pageItem, fieldMap, "Contact Email", serviceMetadata.Email);
        SetTextFieldIfPresent(pageItem, fieldMap, "Contact Hours", serviceMetadata.Hours);
        SetTextFieldIfPresent(pageItem, fieldMap, "Contact Address", NormalizeTextContent(serviceMetadata.AddressHtml));

        pageItem.Update();
        context.ExecuteQuery();

        // Contact Leaders is intentionally paused for now.
        //
        // We tested a PowerShell-style email-array approach in a separate
        // second pass, but SharePoint rejected it here with a generic
        // "Unknown Error". Keep the stable text metadata path working until we
        // have a safer destination-specific people-field mapping strategy.
    }

    /// <summary>
    /// Writes a text value only when the destination field exists and the source value is not blank.
    /// </summary>
    private static void SetTextFieldIfPresent(
        ListItem item,
        IReadOnlyDictionary<string, string> fieldMap,
        string displayName,
        string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return;

        if (!fieldMap.TryGetValue(displayName, out var internalName))
            return;

        item[internalName] = value.Trim();
    }

    /// <summary>
    /// Experimental Contact Leaders writer using a plain array of email strings.
    /// This mirrors an earlier PowerShell test, but the current CSOM update path still
    /// fails with a generic SharePoint error in this project, so it is not active.
    /// </summary>
    private static void SetUserMultiFieldFromEmailsIfPresent(
        ListItem item,
        IReadOnlyDictionary<string, string> fieldMap,
        string displayName,
        IReadOnlyList<ServicePageLeader>? leaders)
    {
        if (leaders == null || leaders.Count == 0)
            return;

        if (!fieldMap.TryGetValue(displayName, out var internalName))
            return;

        var emails = leaders
            .Select(l => l.Email?.Trim())
            .Where(e => !string.IsNullOrWhiteSpace(e))
            .Select(e => e!)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();

        if (emails.Length == 0)
            return;

        // Earlier PowerShell testing suggests this field may accept a plain multi-value
        // array of email strings. Keep it isolated from the stable text metadata
        // save so a failure here does not break Phone/Email/Hours again.
        item[internalName] = emails;
    }

    
    /// <summary>
    /// Writes a multi-person field when we have leader identity data from the source page.
    /// We prefer login name, then fall back to SPO membership claims built from email.
    /// </summary>
    private static void SetUserMultiFieldIfPresent(
        ClientContext context,
        ListItem item,
        IReadOnlyDictionary<string, string> fieldMap,
        string displayName,
        IReadOnlyList<ServicePageLeader>? leaders)
    {
        if (leaders == null || leaders.Count == 0)
            return;

        if (!fieldMap.TryGetValue(displayName, out var internalName))
            return;

        var values = new List<Microsoft.SharePoint.Client.FieldUserValue>();

        foreach (var leader in leaders)
        {
            string? identity = null;

            if (!string.IsNullOrWhiteSpace(leader.LoginName))
            {
                identity = leader.LoginName.Trim();
            }
            else if (!string.IsNullOrWhiteSpace(leader.Email))
            {
                // SPO people fields usually resolve Azure AD users through membership claims.
                identity = $"i:0#.f|membership|{leader.Email.Trim()}";
            }

            if (string.IsNullOrWhiteSpace(identity))
                continue;

            // Keep this simple and easy to follow: ensure one user at a time,
            // then store the resolved user ID in the people field value.
            var user = context.Web.EnsureUser(identity);
            context.Load(user, u => u.Id);
            context.ExecuteQuery();

            values.Add(new Microsoft.SharePoint.Client.FieldUserValue { LookupId = user.Id });
        }

        if (values.Count == 0)
            return;

        item[internalName] = values.ToArray();
    }

    private static string BuildClassicWebPartTextBlock(ClassicWebPartInfo wp, string sourceSiteRoot, string destinationSiteUrl, bool includeTitleHeading = true)
    {
        //var formatted = ContentEditorHtmlFormatter.FormatForModernText(wp.ContentEditorHtml);
        var formatted = FormatSourceHtmlForModernText(wp.ContentEditorHtml, sourceSiteRoot, destinationSiteUrl);
        if (string.IsNullOrWhiteSpace(formatted))
            return string.Empty;

        // Remove a leading blank paragraph such as <p>&nbsp;</p> before real content.
        formatted = Regex.Replace(
            formatted,
            @"^\s*<p>\s*(?:&nbsp;|\u00A0|<br\s*/?>|\s)*</p>\s*",
            "",
            RegexOptions.IgnoreCase);

        // CEWP title added as the first line of the modern Text web part.
        // Use H3, and remove the original first heading if it already repeats the title.
        if (includeTitleHeading && string.Equals(wp.Type, "Content Editor", StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrWhiteSpace(wp.Title))
        {
            var titleText = HtmlEntity.DeEntitize(wp.Title).Trim();
            var escapedTitle = Regex.Escape(titleText);

            // Strip a duplicated leading heading like:
            // <h2 ...>&nbsp;PharmaNet and lab rules</h2>
            formatted = Regex.Replace(
                formatted,
                $@"^\s*<h[1-6][^>]*>\s*(?:&nbsp;|\u00A0|\s)*{escapedTitle}\s*(?:<span[^>]*>\s*</span>\s*)*</h[1-6]>\s*",
                "",
                RegexOptions.IgnoreCase);

            var safeTitle = System.Net.WebUtility.HtmlEncode(titleText);
            formatted = $"<h3>{safeTitle}</h3>{formatted}";
        }

        return formatted;
    }
    
    internal static string MapQuickLinkIconName(string? title, string? rawUrl)
    {
            var cleanTitle = title?.Trim() ?? string.Empty;
            var cleanUrl = HtmlEntity.DeEntitize(rawUrl ?? string.Empty).Trim();

            // Match the first applicable condition from the current icon-mapping rules.
            if (cleanTitle.StartsWith("Contact", StringComparison.OrdinalIgnoreCase) &&
                (cleanUrl.StartsWith("https://legacy-portal.example", StringComparison.OrdinalIgnoreCase) ||
                cleanUrl.StartsWith("https://services.example", StringComparison.OrdinalIgnoreCase) ||
                cleanUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase) ||
                cleanUrl.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)))
            {
                return "Contact";
            }

            if (cleanUrl.StartsWith("https://legacy-portal.example/tools/document-approval/pages/default.aspx", StringComparison.OrdinalIgnoreCase))
            {
                return "DocumentApproval";
            }

            if (cleanUrl.StartsWith("https://legacy-portal.example", StringComparison.OrdinalIgnoreCase) ||
                cleanUrl.StartsWith("https://knowledge.example", StringComparison.OrdinalIgnoreCase))
            {
                return "PageRight";
            }

            return "Globe";
        /*
        if (string.IsNullOrWhiteSpace(title))
            return "Link";

        var firstWord = Regex.Match(title.Trim(), @"[A-Za-z]+").Value.ToLowerInvariant();

        return firstWord switch
        {
            "contact" => "Contact",
            "phone" => "Phone",
            "email" => "Mail",
            "form" => "PageEdit",
            "forms" => "PageEdit",
            "document" => "TextDocument",
            "documents" => "TextDocument",
            "policy" => "TextDocument",
            "policies" => "TextDocument",
            "guideline" => "TextDocument",
            "guidelines" => "TextDocument",
            "resource" => "TextDocument",
            "resources" => "TextDocument",
            "privacy" => "Lock",
            "information" => "Info",
            "education" => "ReadingMode",
            "training" => "ReadingMode",
            _ => "Link"
        };
        */
    }





            


}
