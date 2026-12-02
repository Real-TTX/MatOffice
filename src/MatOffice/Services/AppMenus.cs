using System.Text.Json;
using System.Text.Json.Serialization;
using MatOffice.Localization;
using MatOffice.Services.Formats;

namespace MatOffice.Services;

/// <summary>One menu of the menus a shell shows for the page (MatDesign docs/PLATFORM.md "The menus of the window in front").</summary>
public sealed record AppMenu(string Label, IReadOnlyList<AppMenuItem> Items);

/// <summary>An entry: a link (<see cref="Href"/>, a path of MatOffice) or a line.</summary>
public sealed record AppMenuItem(string? Label = null, string? Href = null, bool Separator = false)
{
    public static AppMenuItem Line { get; } = new(Separator: true);
}

/// <summary>
/// The menus of MatOffice's pages in a shell's bar (MatOS shows them in its status bar while MatOffice's window is in front, like the menu bar of a Mac): MatOffice
/// (about, settings, administration), File (a new document) and Go (the start, the four apps, the scopes). <c>_Layout</c> writes them into
/// <c>&lt;template data-app-menu&gt;</c>; the editors build theirs from the ribbon in the browser (wwwroot/js/editor/frame.js, <c>ShellMenus</c>). matui.js gives them
/// to the shell, and MatPlatform's <c>MatAppMenuTagHelper</c> names the shells (<c>data-app-shell</c> from <c>MAT_FRAME_ANCESTORS</c>).
/// </summary>
public static class AppMenus
{
    private static readonly JsonSerializerOptions Json = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingDefault,
    };

    public static IReadOnlyList<AppMenu> For(bool admin)
    {
        var app = new List<AppMenuItem>
        {
            new(Text.T("About.Title"), "/About"),
            AppMenuItem.Line,
            new(Text.T("Settings.Title"), "/Account"),
        };
        if (admin)
        {
            app.Add(new AppMenuItem(Text.T("Admin.Title"), "/Admin/Users"));
        }

        var go = new List<AppMenuItem> { new(Text.T("Menu.Home"), "/home"), AppMenuItem.Line };
        go.AddRange(Kinds.All.Select(k => new AppMenuItem(Text.T("Kinds." + k.Kind), "/" + k.Slug)));
        go.Add(AppMenuItem.Line);
        go.AddRange(new[] { "starred", "shared", "recent", "trash" }.Select(scope => new AppMenuItem(Text.T("Documents.Scope." + scope), "/home?scope=" + scope)));

        return
        [
            new AppMenu(Ui.AppName, app),
            new AppMenu(Text.T("AppMenu.File"), [new AppMenuItem(Text.T("Documents.New"), "/Documents/New")]),
            new AppMenu(Text.T("AppMenu.Go"), go),
        ];
    }

    /// <summary>
    /// The JSON of the template: <c>{"menus": [...]}</c>. The default encoder writes <c>&lt;</c>, <c>&gt;</c> and <c>&amp;</c> as <c><</c> and so on, so no text can
    /// close the template.
    /// </summary>
    public static string ToJson(IReadOnlyList<AppMenu> menus) => JsonSerializer.Serialize(new { menus }, Json);
}
