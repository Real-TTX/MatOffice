using MatOffice.CloudModule;

namespace MatOffice.CloudModule.Tests;

/// <summary>The icons the module names (MatCloud shows them in the Drive's menus) are icons of MatUi's sprite.</summary>
public sealed class IconTests
{
    [Fact]
    public void Every_handler_names_an_icon_of_MatUis_sprite()
    {
        var sprite = File.ReadAllText(Sprite());
        Assert.All(new OfficeModule().FileHandlers, h => Assert.Contains($"id=\"mat-i-{h.Icon}\"", sprite, StringComparison.Ordinal));
    }

    [Fact]
    public void The_start_page_names_icons_of_MatUis_sprite_only()
    {
        // the start page of /Office lives in MatCloud's layout: only MatUi's sprite is on the page
        var sprite = File.ReadAllText(Sprite());
        string[] page = ["home", "folder", "plus", "search", "clock", "info", "arrow-right"];
        Assert.All(page, i => Assert.Contains($"id=\"mat-i-{i}\"", sprite, StringComparison.Ordinal));
        Assert.All(MatOffice.Office.OfficeStart.Apps, a => Assert.Contains($"id=\"mat-i-{a.Icon}\"", sprite, StringComparison.Ordinal));
        Assert.All(MatOffice.Office.OfficeStart.Starters(), s => Assert.Contains($"id=\"mat-i-{s.Icon}\"", sprite, StringComparison.Ordinal));
    }

    private static string Sprite()
    {
        var version = typeof(MatUi.Razor.UiAssets).Assembly.GetName().Version!;
        var root = Environment.GetEnvironmentVariable("NUGET_PACKAGES") ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".nuget", "packages");
        return Directory.EnumerateFiles(Path.Combine(root, "matui"), "matui-icons.svg", SearchOption.AllDirectories)
            .OrderByDescending(f => f.Contains($"{version.Major}.{version.Minor}.{version.Build}", StringComparison.Ordinal)).First();
    }
}
