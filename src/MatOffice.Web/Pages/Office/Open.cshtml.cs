using MatOffice.Hosting;
using MatOffice.Office;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MatOffice.Pages.Office;

/// <summary>
/// A host's file in its editor: <c>/Office/Open?file=&lt;the host's token&gt;</c> (MatCloud: a click on a file of the Drive). The page only says which editor and
/// where it reads (<c>/live/office/files/{token}</c>); the editor loads the file itself. 404 without a host that hands over files, or for a token that is not the
/// person's.
/// </summary>
public sealed class OpenModel(IOfficeShell shell, IServiceProvider services) : PageModel
{
    public async Task<IActionResult> OnGetAsync(string? file)
    {
        if (string.IsNullOrEmpty(file) || services.GetService<IOfficeFiles>() is not { } files || await files.FindAsync(file, HttpContext.RequestAborted) is not { } found
            || OfficeFiles.KindOf(found.Name) is not { } kind)
        {
            return NotFound();
        }

        OfficeWeb.UseLanguage(shell);
        ViewData["Editor"] = new EditorPage(kind.Handler.Kind, Path.GetFileNameWithoutExtension(found.Name), $"{OfficeWeb.FilesApi}/{Uri.EscapeDataString(file)}", "host",
            found.BackUrl);
        Response.Headers.CacheControl = "no-store";
        Response.Headers["Referrer-Policy"] = "no-referrer";
        return Page();
    }
}
