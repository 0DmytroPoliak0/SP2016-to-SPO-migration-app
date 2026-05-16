using Microsoft.SharePoint.Client;
using PnP.Framework;
using PageMigrator.Configuration;
using System.Diagnostics;

namespace PageMigrator.Auth;

/// <summary>
/// Creates and validates SharePoint Online (SPO) connection using PnP.Framework (works on .NET Core; CSOM .NET Standard does not expose SharePointOnlineCredentials).
/// </summary>
public static class SharePointOnlineAuth
{
    /// <summary>
    /// Creates a CSOM <see cref="ClientContext"/> for the given SPO site using interactive login.
    /// </summary>

    public static ClientContext CreateContext(SharePointOnlineSettings settings)
    {
        if (string.IsNullOrWhiteSpace(settings.SiteUrl))
            throw new ArgumentException("SharePointOnline:SiteUrl is required.", nameof(settings));
        if (string.IsNullOrWhiteSpace(settings.ClientId))
            throw new ArgumentException("SharePointOnline:ClientId is required.", nameof(settings));
        if (string.IsNullOrWhiteSpace(settings.TenantId))
            throw new ArgumentException("SharePointOnline:TenantId is required.", nameof(settings));

        var authManager = AuthenticationManager.CreateWithInteractiveLogin(
            settings.ClientId!,
            (url, port) =>
            {
                Console.WriteLine();
                Console.WriteLine("Open this URL to sign in:");
                Console.WriteLine(url);
                Console.WriteLine();

                Process.Start(new ProcessStartInfo
                {
                    FileName = url,
                    UseShellExecute = true
                });
            },
            settings.TenantId!);

        return authManager.GetContext(settings.SiteUrl);
    }





    /// <summary>
    /// Executes a single request to validate the connection (e.g. load web title).
    /// </summary>

    public static void ValidateConnection(ClientContext context)
    {
        context.Load(context.Web, w => w.Title);
        context.ExecuteQuery();
    }

}
