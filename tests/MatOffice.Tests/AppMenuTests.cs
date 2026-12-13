using System.Text.Json;
using MatOffice.Services;

namespace MatOffice.Tests;

/// <summary>
/// The menus of MatOffice in a shell's bar (MatDesign docs/PLATFORM.md "The menus of the window in front"): the JSON of the template cannot close it, both layouts
/// carry the template (the editors fill theirs from the ribbon, js/editor/shellmenus.js, with Node tests in tests/js/editor), and the editor frame sends them again
/// after every refresh of the ribbon.
/// </summary>
public sealed class AppMenuTests
{
    private static string Read(params string[] parts)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "MatOffice.slnx")))
        {
            dir = dir.Parent;
        }

        // the editors and their frame are in MatOffice.Web, the rest of the app in MatOffice
        var web = Path.Combine([dir!.FullName, "src", "MatOffice.Web", .. parts]);
        return File.ReadAllText(File.Exists(web) ? web : Path.Combine([dir.FullName, "src", "MatOffice", .. parts]));
    }

    [Fact]
    public void A_text_can_never_close_the_template()
    {
        var json = AppMenus.ToJson([new AppMenu("Go", [new AppMenuItem("</template><script>alert(1)</script> & co", "/home")])]);
        Assert.DoesNotContain("<", json, StringComparison.Ordinal);
        Assert.DoesNotContain("&", json, StringComparison.Ordinal);
        using var doc = JsonDocument.Parse(json);
        var item = doc.RootElement.GetProperty("menus")[0].GetProperty("items")[0];
        Assert.Equal("</template><script>alert(1)</script> & co", item.GetProperty("label").GetString());
        Assert.False(item.TryGetProperty("separator", out _));
    }

    [Fact]
    public void Both_layouts_carry_the_menus_and_the_editor_frame_keeps_them_current()
    {
        Assert.Contains("<template data-app-menu>@Html.Raw(AppMenus.ToJson(AppMenus.For(Me.IsAdmin)))</template>", Read("Pages", "Shared", "_Layout.cshtml"), StringComparison.Ordinal);
        Assert.Contains("<template data-app-menu>{\"menus\":[]}</template>", Read("Pages", "Shared", "_EditorHostEnd.cshtml"), StringComparison.Ordinal);
        Assert.Contains("<partial name=\"_EditorHostEnd\" optional=\"true\" />", Read("Pages", "Shared", "_LayoutEditor.cshtml"), StringComparison.Ordinal);
        var frame = Read("wwwroot", "js", "editor", "frame.js");
        Assert.Contains("ribbon.changed = () => shellMenus.update();", frame, StringComparison.Ordinal);
        Assert.Contains("    this.changed?.();\n  }", frame.Replace("\r\n", "\n", StringComparison.Ordinal), StringComparison.Ordinal);
        var menus = Read("wwwroot", "js", "editor", "shellmenus.js");
        // a chosen entry runs only when the ribbon's own rule lets it, and the menus go to the shell only through MatUi
        Assert.Contains("if (!entry || !entry.can()) return;", menus, StringComparison.Ordinal);
        Assert.Contains("window.MatUi.appMenu.set(menus);", menus, StringComparison.Ordinal);
        Assert.DoesNotContain("postMessage", menus, StringComparison.Ordinal);
    }
}
