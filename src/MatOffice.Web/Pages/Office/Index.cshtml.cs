using MatOffice.Hosting;
using MatOffice.Office;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MatOffice.Pages.Office;

/// <summary>The start of <c>/Office</c> in a host that hands over its files: what opens where. 404 without such a host.</summary>
public sealed class IndexModel(IOfficeShell shell, IServiceProvider services) : PageModel
{
    public IActionResult OnGet()
    {
        if (services.GetService<IOfficeFiles>() is null)
        {
            return NotFound();
        }

        OfficeWeb.UseLanguage(shell);
        return Page();
    }
}
