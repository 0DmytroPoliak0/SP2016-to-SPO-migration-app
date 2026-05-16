using PageMigrator.Models;
using PageMigrator.Services;
using Xunit;

namespace PageMigrator.Tests;

public class PageMigrationServiceTests
{
    [Fact]
    public void ResolveMigratedLinkUrl_Rewrites_Internal_Page_Link()
    {
        var result = PageMigrationService.ResolveMigratedLinkUrl(
            "https://legacy-portal.example/sites/policies",
            "https://tenant.sharepoint.com/sites/modern-portal-sandbox",
            "https://legacy-portal.example/sites/policies/Pages/Benefits.aspx");

        Assert.Equal(
            "https://tenant.sharepoint.com/sites/modern-portal-sandbox/SitePages/Benefits.aspx",
            result);
    }

    [Fact]
    public void ResolveMigratedLinkUrl_Rewrites_Internal_Document_Link()
    {
        var result = PageMigrationService.ResolveMigratedLinkUrl(
            "https://legacy-portal.example/sites/policies",
            "https://tenant.sharepoint.com/sites/modern-portal-sandbox",
            "https://legacy-portal.example/sites/policies/SharedDocuments/file.pdf");

        Assert.Equal(
            "https://tenant.sharepoint.com/sites/modern-portal-sandbox/SharedDocuments/file.pdf",
            result);
    }

    [Fact]
    public void ResolveMigratedLinkUrl_Leaves_External_Link_Alone()
    {
        var result = PageMigrationService.ResolveMigratedLinkUrl(
            "https://legacy-portal.example/sites/policies",
            "https://tenant.sharepoint.com/sites/modern-portal-sandbox",
            "https://www.example.com/page");

        Assert.Equal("https://www.example.com/page", result);
    }

    [Fact]
    public void NormalizeDestinationContentTypeName_Strips_Organization_Prefix()
    {
        Assert.Equal("Generic page", PageMigrationService.NormalizeDestinationContentTypeName("ORG Generic page"));
    }

    [Fact]
    public void MapQuickLinkIconName_Maps_Contact_To_Contact()
    {
        Assert.Equal(
            "Contact",
            PageMigrationService.MapQuickLinkIconName("Contact Service Desk", "https://legacy-portal.example/sites/policies/page.aspx"));
    }

    [Fact]
    public void MapQuickLinkIconName_Maps_Approval_Tool_To_DocumentApproval()
    {
        Assert.Equal(
            "DocumentApproval",
            PageMigrationService.MapQuickLinkIconName("Approval Tool", "https://legacy-portal.example/tools/document-approval/pages/default.aspx"));
    }

    [Fact]
    public void MapQuickLinkIconName_Maps_Internal_Portal_Link_To_PageRight()
    {
        Assert.Equal(
            "PageRight",
            PageMigrationService.MapQuickLinkIconName("Policies", "https://legacy-portal.example/sites/policies/page.aspx"));
    }

    [Fact]
    public void MapQuickLinkIconName_Maps_External_To_Globe()
    {
        Assert.Equal(
            "Globe",
            PageMigrationService.MapQuickLinkIconName("Google", "https://www.google.com"));
    }

    [Fact]
    public void ShouldSkipClassicWebPartBodyMigration_Skips_List_And_DocumentLibrary()
    {
        Assert.True(PageMigrationService.ShouldSkipClassicWebPartBodyMigration(
            new ClassicWebPartInfo("", 0, "Docs", "Document Library")));

        Assert.True(PageMigrationService.ShouldSkipClassicWebPartBodyMigration(
            new ClassicWebPartInfo("", 0, "List", "List")));

        Assert.False(PageMigrationService.ShouldSkipClassicWebPartBodyMigration(
            new ClassicWebPartInfo("", 0, "CEWP", "Content Editor")));
    }
}
