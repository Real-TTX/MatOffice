using MatOffice.Hosting;
using MatOffice.Localization;
using MatOffice.Office;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MatOffice.Pages.OfficeHost;

/// <summary>
/// The start of <c>/Office</c> in a host that hands over its files (<see cref="OfficeStart"/>): "Neu" (a blank file or a template of Texte, Tabellen,
/// Präsentationen, made at the person's place and opened in its editor), the office files used last, a search and a filter per app (<c>?kind=</c>,
/// <c>?q=</c>). 404 without such a host.
/// </summary>
public sealed class IndexModel(IServiceProvider services) : PageModel
{
    public IReadOnlyList<OfficeStarter> Starters { get; private set; } = [];

    public IReadOnlyList<OfficeRecentFile> Files { get; private set; } = [];

    /// <summary>Where new files go; null: the host has none (then there is no row "Neu").</summary>
    public OfficePlace? Place { get; private set; }

    /// <summary>The app of the filter, or null for all.</summary>
    public OfficeApp? Filter { get; private set; }

    public string? Search { get; private set; }

    public string? Error { get; private set; }

    public async Task<IActionResult> OnGetAsync(string? kind, string? q)
    {
        if (services.GetService<IOfficeFiles>() is not { } files)
        {
            return NotFound();
        }

        await LoadAsync(files, kind, q);
        return Page();
    }

    /// <summary>"Neu": the file is made at the person's place and opens in its editor; else the page again with the reason.</summary>
    public async Task<IActionResult> OnPostNewAsync(string? kind, string? template)
    {
        if (services.GetService<IOfficeFiles>() is not { } files)
        {
            return NotFound();
        }

        if (services.GetService<IOfficeShell>() is { } shell)
        {
            OfficeWeb.UseLanguage(shell);
        }

        var made = await OfficeStart.CreateAsync(files, kind, template, HttpContext.RequestAborted);
        if (made is { Status: OfficeSaveStatus.Saved, OpenUrl: { } url } && Url.IsLocalUrl(url))
        {
            return Redirect(url);
        }

        Error = made.Status == OfficeSaveStatus.Failed && made.Error is { Length: > 0 } reason ? reason : Text.T("Office.New.Failed");
        await LoadAsync(files, null, null);
        return Page();
    }

    private async Task LoadAsync(IOfficeFiles files, string? kind, string? q)
    {
        if (services.GetService<IOfficeShell>() is { } shell)
        {
            OfficeWeb.UseLanguage(shell);
        }

        var ct = HttpContext.RequestAborted;
        Filter = OfficeStart.AppOf(kind);
        Search = string.IsNullOrWhiteSpace(q) ? null : q.Trim();
        Place = await files.HomeAsync(ct);
        Starters = Place is null ? [] : OfficeStart.Starters();
        Files = await OfficeStart.RecentAsync(files, Filter?.Filter, Search, DateTimeOffset.UtcNow, ct);
        Response.Headers.CacheControl = "no-store";
    }

    /// <summary>The address of the list with a filter (and the search kept).</summary>
    public string FilterUrl(OfficeApp? app)
    {
        var query = new List<string>();
        if (app is not null)
        {
            query.Add("kind=" + app.Filter);
        }

        if (Search is not null)
        {
            query.Add("q=" + Uri.EscapeDataString(Search));
        }

        return OfficeWeb.Home + (query.Count == 0 ? string.Empty : "?" + string.Join('&', query));
    }
}
