using System.Text;

namespace PageMigrator.Configuration;

/// <summary>
/// Simple operator-facing prompts so teammates can run the tool without editing JSON.
/// Values entered here are used for the current run only and do not modify appsettings.json.
/// </summary>
public static class InteractiveRunConfigurator
{
    public static void Configure(SharePoint2016Settings sp2016Settings, SharePointOnlineSettings spoSettings)
    {
        Console.WriteLine("Guided setup");
        Console.WriteLine("Press Enter to keep the current value shown in brackets.");
        Console.WriteLine("These answers are used for this run only. appsettings.json is not changed.");
        Console.WriteLine();

        var currentSourceSites = sp2016Settings.SiteUrls is { Count: > 0 }
            ? string.Join(", ", sp2016Settings.SiteUrls)
            : string.Empty;

        var sourceInput = ReadValue(
            "Source SharePoint 2016 site URL(s), separated by commas",
            currentSourceSites);

        var sourceSites = sourceInput
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        while (sourceSites.Count == 0)
        {
            Console.WriteLine("At least one source site URL is required.");
            sourceInput = ReadValue("Source SharePoint 2016 site URL(s), separated by commas", currentSourceSites);
            sourceSites = sourceInput
                .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        sp2016Settings.SiteUrls = sourceSites;

        spoSettings.SiteUrl = ReadRequiredValue(
            "Destination SharePoint Online site URL",
            spoSettings.SiteUrl);

        Console.WriteLine();
        Console.WriteLine("Source authentication");
        sp2016Settings.UseWindowsAuth = ReadYesNo(
            "Use your current Windows account for SharePoint 2016",
            sp2016Settings.UseWindowsAuth);

        if (!sp2016Settings.UseWindowsAuth)
        {
            sp2016Settings.UserName = ReadRequiredValue("Source user name", sp2016Settings.UserName);
            sp2016Settings.Domain = ReadValue("Source domain", sp2016Settings.Domain);
            sp2016Settings.Password = ReadSecret("Source password", sp2016Settings.Password);
        }
        else
        {
            Console.WriteLine("Using current Windows credentials for SharePoint 2016.");
        }

        Console.WriteLine();
        Console.WriteLine("Destination cleanup");
        spoSettings.DeleteExistingPagesBeforeMigration = ReadYesNo(
            "Delete existing destination pages before migration",
            spoSettings.DeleteExistingPagesBeforeMigration);

        Console.WriteLine();
        Console.WriteLine("SharePoint Online sign-in");
        Console.WriteLine("You do not need to enter a Microsoft 365 password here.");
        Console.WriteLine("A browser window will open during the run for interactive sign-in.");
        Console.WriteLine();

        Console.WriteLine("Run summary");
        Console.WriteLine("  Source site(s): {0}", string.Join(", ", sp2016Settings.SiteUrls));
        Console.WriteLine("  Destination site: {0}", spoSettings.SiteUrl);
        Console.WriteLine("  Source auth: {0}", sp2016Settings.UseWindowsAuth ? "Current Windows account" : "Configured user name and password");
        Console.WriteLine("  Destination cleanup: {0}", spoSettings.DeleteExistingPagesBeforeMigration ? "Enabled" : "Disabled");
        Console.WriteLine();

        if (!ReadYesNo("Continue with migration", true))
            throw new OperationCanceledException("Run cancelled by operator before migration started.");
    }

    private static string ReadRequiredValue(string label, string? currentValue)
    {
        while (true)
        {
            var value = ReadValue(label, currentValue);
            if (!string.IsNullOrWhiteSpace(value))
                return value;

            Console.WriteLine("This value is required.");
        }
    }

    private static string ReadValue(string label, string? currentValue)
    {
        var display = string.IsNullOrWhiteSpace(currentValue) ? "" : $" [{currentValue}]";
        Console.Write("{0}{1}: ", label, display);
        var input = Console.ReadLine();

        return string.IsNullOrWhiteSpace(input)
            ? currentValue?.Trim() ?? string.Empty
            : input.Trim();
    }

    private static bool ReadYesNo(string label, bool currentValue)
    {
        var display = currentValue ? "Y" : "N";

        while (true)
        {
            Console.Write("{0} [Y/N] [{1}]: ", label, display);
            var input = Console.ReadLine();

            if (string.IsNullOrWhiteSpace(input))
                return currentValue;

            input = input.Trim();
            if (input.Equals("y", StringComparison.OrdinalIgnoreCase) ||
                input.Equals("yes", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (input.Equals("n", StringComparison.OrdinalIgnoreCase) ||
                input.Equals("no", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            Console.WriteLine("Please answer Y or N.");
        }
    }

    private static string? ReadSecret(string label, string? currentValue)
    {
        var hasCurrentValue = !string.IsNullOrEmpty(currentValue);
        Console.Write("{0}{1}: ", label, hasCurrentValue ? " [press Enter to keep current saved value]" : "");

        var builder = new StringBuilder();
        while (true)
        {
            var key = Console.ReadKey(intercept: true);

            if (key.Key == ConsoleKey.Enter)
            {
                Console.WriteLine();
                if (builder.Length == 0)
                    return currentValue;

                return builder.ToString();
            }

            if (key.Key == ConsoleKey.Backspace)
            {
                if (builder.Length > 0)
                {
                    builder.Length--;
                    Console.Write("\b \b");
                }
                continue;
            }

            if (!char.IsControl(key.KeyChar))
            {
                builder.Append(key.KeyChar);
                Console.Write("*");
            }
        }
    }
}
