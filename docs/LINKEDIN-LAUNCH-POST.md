# LinkedIn Launch Post

## Main Version

I just published a public portfolio version of a project I built for a difficult migration problem: moving classic SharePoint 2016 pages into modern SharePoint Online pages.

What made the project interesting was that the source content was spread across multiple legacy structures, including page body HTML, list item metadata, quick links, classic web parts, and rendered page output. The migration flow had to extract, normalize, map, and rebuild that content into modern destination pages while keeping the source side read-only.

The app is built in `.NET 8` and includes:

- source page discovery for legacy SharePoint 2016 sites
- extraction of page body content, metadata, quick links, and supported classic web parts
- destination page creation in SharePoint Online
- analysis output and run logs for validation and troubleshooting

I sanitized the public repo so it can be shared safely as a portfolio project.

Repo:
`https://github.com/0DmytroPoliak0/SP2016-to-SPO-migration-app`

If you work with SharePoint modernization, migration tooling, or enterprise content transformation, I’d be glad to hear what you’d improve or extend.

## Shorter Version

Published a public portfolio version of a `.NET 8` SharePoint migration tool I built to move classic SharePoint 2016 pages into modern SharePoint Online pages.

It handles source-page discovery, metadata and HTML extraction, quick links, classic web-part analysis, link rewriting, and destination page creation, with logs and analysis output for review.

Repo:
`https://github.com/0DmytroPoliak0/SP2016-to-SPO-migration-app`

## Suggested Hashtags

`#dotnet #csharp #sharepoint #sharepointonline #microsoft365 #migration #softwareengineering`
