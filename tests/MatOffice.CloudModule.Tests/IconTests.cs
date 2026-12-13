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

    private static string Sprite()
    {
        var version = typeof(MatUi.Razor.UiAssets).Assembly.GetName().Version!;
        var root = Environment.GetEnvironmentVariable("NUGET_PACKAGES") ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".nuget", "packages");
        return Directory.EnumerateFiles(Path.Combine(root, "matui"), "matui-icons.svg", SearchOption.AllDirectories)
            .OrderByDescending(f => f.Contains($"{version.Major}.{version.Minor}.{version.Build}", StringComparison.Ordinal)).First();
    }
}
