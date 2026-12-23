using System.Globalization;
using MatOffice.Data;
using MatOffice.Services.Formats;
using MatOffice.Hosting;
using MatOffice.Localization;

namespace MatOffice.Office;

/// <summary>One app of the start page of <c>/Office</c>: its kind, the extensions of the host's files it opens (the first one is what a new file is) and its filter.</summary>
/// <param name="Kind">The kind of the editor.</param>
/// <param name="Filter">The value of <c>?kind=</c> that shows only its files (<c>text</c>, <c>table</c>, <c>presentation</c>: the names of the file handlers).</param>
/// <param name="Extensions">The extensions it opens, lower case without the dot; the first is the extension of a new file.</param>
public sealed record OfficeApp(DocumentKind Kind, string Filter, IReadOnlyList<string> Extensions)
{
    /// <summary>The editor of the kind (colour, slug, templates).</summary>
    public IKindHandler Handler => Kinds.Of(Kind);

    /// <summary>The icon of MatUi's sprite (a host's sprite has no icons of MatOffice's editors).</summary>
    public string Icon => Kind switch
    {
        DocumentKind.Sheets => "table",
        DocumentKind.Slides => "presentation",
        DocumentKind.Base => "database",
        _ => "file-text",
    };

    /// <summary>The name of the app for people: Texte, Tabellen, Präsentationen.</summary>
    public string Name => Text.T(Kind == DocumentKind.Base ? "Office.App.Databases" : "Kinds." + Kind);
}

/// <summary>A card of the row "Neu": a blank file or a template of one app.</summary>
/// <param name="App">The app it makes a file of.</param>
/// <param name="Template">The template (<c>blank</c> first).</param>
public sealed record OfficeStarter(OfficeApp App, KindTemplate Template)
{
    public bool IsBlank => Template.Id == "blank";

    /// <summary>What the card says ("Leeres Dokument", "Geschäftsbrief"); also the name of the new file.</summary>
    public string Title => IsBlank ? Text.T("Documents.Blank." + App.Kind) : Text.T(Template.Name);

    /// <summary>The line under it: the app of a blank file, the description of a template.</summary>
    public string Meta => IsBlank ? App.Name : Text.T(Template.Description);

    /// <summary>The icon on the paper: a plus for a blank file, the template's own (MatUi's sprite) else.</summary>
    public string Icon => IsBlank ? "plus" : Template.Icon;
}

/// <summary>A file of the list "Zuletzt verwendet", ready for the page.</summary>
public sealed record OfficeRecentFile(OfficeEntry Entry, OfficeApp App, string When)
{
    public string Title => Path.GetFileNameWithoutExtension(Entry.Name);

    public string Extension => Path.GetExtension(Entry.Name).TrimStart('.').ToUpperInvariant();
}

/// <summary>
/// The start page of <c>/Office</c> in a host that hands over its files (MatCloud): new files from a blank page or a template, written as a real file of its type
/// into the person's place (<see cref="IOfficeFiles.HomeAsync"/>) and opened in its editor; the person's office files used last, or found by name; a filter per app.
/// Everything goes through <see cref="IOfficeFiles"/>: the host checks the person and their rights.
/// </summary>
public static class OfficeStart
{
    /// <summary>How many files the list shows.</summary>
    public const int RecentLimit = 24;

    /// <summary>How many templates of each app the row "Neu" shows after the blank files.</summary>
    public const int TemplatesPerApp = 1;

    /// <summary>The apps of a host's files: the same extensions MatCloud's file handlers name.</summary>
    public static IReadOnlyList<OfficeApp> Apps { get; } =
    [
        new(DocumentKind.Docs, "text", ["docx"]),
        new(DocumentKind.Sheets, "table", ["xlsx", "csv", "tsv"]),
        new(DocumentKind.Slides, "presentation", ["pptx"]),
        new(DocumentKind.Base, "database", ["accdb", "mdb"]),
    ];

    /// <summary>The app of a filter (<c>?kind=</c>), or null for all.</summary>
    public static OfficeApp? AppOf(string? filter) => Apps.FirstOrDefault(a => string.Equals(a.Filter, filter, StringComparison.OrdinalIgnoreCase));

    /// <summary>The app that opens a file of this name, or null.</summary>
    public static OfficeApp? AppForFile(string? fileName)
    {
        var extension = Path.GetExtension(fileName ?? string.Empty).TrimStart('.').ToLowerInvariant();
        return Apps.FirstOrDefault(a => a.Extensions.Contains(extension, StringComparer.Ordinal));
    }

    /// <summary>The cards of the row "Neu": the three blank files first, then <see cref="TemplatesPerApp"/> templates of each app.</summary>
    public static IReadOnlyList<OfficeStarter> Starters()
    {
        var blank = Apps.Select(a => new OfficeStarter(a, a.Handler.Templates[0]));
        var templates = Apps.SelectMany(a => a.Handler.Templates.Skip(1).Take(TemplatesPerApp).Select(t => new OfficeStarter(a, t)));
        return [.. blank, .. templates];
    }

    /// <summary>The person's office files (all apps or the one of <paramref name="filter"/>), used last first, or those whose name holds <paramref name="search"/>.</summary>
    public static async Task<IReadOnlyList<OfficeRecentFile>> RecentAsync(IOfficeFiles files, string? filter, string? search, DateTimeOffset now, CancellationToken ct = default)
    {
        string[] extensions = AppOf(filter) is { } app ? [.. app.Extensions] : [.. Apps.SelectMany(a => a.Extensions)];
        var query = string.IsNullOrWhiteSpace(search) ? null : search.Trim();
        var entries = await files.ListAsync(extensions, query, RecentLimit, ct);
        return [.. entries.Select(e => AppForFile(e.Name) is { } of ? new OfficeRecentFile(e, of, When(e.LastUsed, now)) : null).OfType<OfficeRecentFile>()];
    }

    /// <summary>
    /// A new file of an app from a template (<c>blank</c> or one of <see cref="IKindHandler.Templates"/>): written as a real file of its type (docx, xlsx, pptx) in
    /// the language of the request, named like the card ("Leeres Dokument.docx": a taken name gets a number at the host), at the person's place. The answer
    /// carries the address of its editor; Missing for an unknown app or template or when the host has no place.
    /// </summary>
    public static async Task<OfficeSave> CreateAsync(IOfficeFiles files, string? filter, string? templateId, CancellationToken ct = default)
    {
        if (AppOf(filter) is not { } app || app.Handler.Templates.FirstOrDefault(t => t.Id == templateId) is not { } template)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var handler = app.Handler;
        var content = handler.Normalize(handler.Create(template.Id, Languages.Current));
        if (!content.Ok)
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: content.Error);
        }

        var name = OfficeFiles.SafeFileName(new OfficeStarter(app, template).Title);
        var extension = app.Extensions[0];
        using var bytes = new MemoryStream(Kinds.Write(handler, content.Json!, "." + extension, name));
        return await files.CreateAsync($"{name}.{extension}", bytes, ct);
    }

    /// <summary>When, for people: "gerade eben", "vor 5 Minuten", "vor 3 Stunden", "gestern", "vor 4 Tagen", else the date.</summary>
    public static string When(DateTimeOffset at, DateTimeOffset now)
    {
        var ago = now - at;
        if (ago < TimeSpan.FromMinutes(1))
        {
            return Text.T("Office.When.Now");
        }

        if (ago < TimeSpan.FromHours(1))
        {
            var minutes = (int)ago.TotalMinutes;
            return minutes == 1 ? Text.T("Office.When.Minute") : Text.T("Office.When.Minutes", minutes);
        }

        if (ago < TimeSpan.FromDays(1))
        {
            var hours = (int)ago.TotalHours;
            return hours == 1 ? Text.T("Office.When.Hour") : Text.T("Office.When.Hours", hours);
        }

        var days = (int)ago.TotalDays;
        return days switch
        {
            1 => Text.T("Office.When.Yesterday"),
            < 7 => Text.T("Office.When.Days", days),
            _ => at.ToString("d", CultureInfo.CurrentUICulture),
        };
    }
}
