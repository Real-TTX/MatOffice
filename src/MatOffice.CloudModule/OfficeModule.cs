using MatCloud.Modules;
using MatOffice.Hosting;
using MatOffice.Office;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;

namespace MatOffice.CloudModule;

/// <summary>
/// The MatCloud module office (docs/OFFICE-IN-MATCLOUD.md in MatCloud): MatOffice's editors open the files other modules offer (the Drive's Word, Excel, CSV and
/// PowerPoint files) through MatCloud.Modules' file handlers: to read, to edit and save back (If-Match: a file saved elsewhere meanwhile is never overwritten), and
/// new ones ("Neues Dokument" in the Drive). It keeps nothing of its own: no tables, no files, no general sync.
/// </summary>
public sealed class OfficeModule : ICloudModule
{
    /// <summary>The app id of the module (MatCloud's contract 1.31.0: <c>CloudApps.Office</c>).</summary>
    public const string App = "office";

    /// <summary>The kinds of files it opens: Texts, Tables, Presentations, Databases (Access). A click on such a file in the Drive opens it here (rank over the Drive's preview).</summary>
    private const FileAction Actions = FileAction.View | FileAction.Edit | FileAction.Create;

    public static readonly IReadOnlyList<FileHandler> Handlers =
    [
        new($"{App}.text", "Texte", ["docx"], Actions, OfficeWeb.OpenPath, Icon: "file-text", Rank: 10, NewLabel: "Neues Dokument", NewExtension: "docx"),
        new($"{App}.table", "Tabellen", ["xlsx", "csv", "tsv"], Actions, OfficeWeb.OpenPath, Icon: "table", Rank: 10, NewLabel: "Neue Tabelle", NewExtension: "xlsx"),
        new($"{App}.presentation", "Präsentationen", ["pptx"], Actions, OfficeWeb.OpenPath, Icon: "presentation", Rank: 10, NewLabel: "Neue Präsentation", NewExtension: "pptx"),
        new($"{App}.database", "Datenbanken", ["accdb", "mdb"], Actions, OfficeWeb.OpenPath, Icon: "database", Rank: 10, NewLabel: "Neue Datenbank", NewExtension: "accdb"),
    ];

    public string AppId => App;

    public string Home => OfficeWeb.Home;

    public string Icon => "briefcase";

    public string MenuTitle => "Office";

    public string MenuPartial => "_OfficeMenu";

    public IReadOnlyList<FileHandler> FileHandlers => Handlers;

    public IReadOnlyList<string> EditorPages => [OfficeWeb.OpenPath];

    /// <summary>The look of the start page (<c>mo-home-</c>); the editors bring their own in their frame.</summary>
    public IReadOnlyList<string> Stylesheets => [OfficeWeb.HomeStylesheet];

    public void AddServices(IServiceCollection services)
    {
        services.AddOfficeWeb();
        services.AddScoped<IOfficeShell, MatCloudOfficeShell>();
        services.AddScoped<IOfficeFiles, MatCloudOfficeFiles>();
    }

    public void MapEndpoints(IEndpointRouteBuilder routes) => routes.MapOfficeFileRoutes().RequireAuthorization();

    public Task<int> MaintainAsync(IServiceProvider services, CancellationToken ct) => Task.FromResult(0);

    public Task DeleteDataAsync(IServiceProvider services, long userId, CancellationToken ct) => Task.CompletedTask;

    public Task<AppUsage> UsageAsync(IServiceProvider services, long userId, CancellationToken ct) => Task.FromResult(AppUsage.None);

    public Task<AppUsage> TotalUsageAsync(IServiceProvider services, CancellationToken ct) => Task.FromResult(AppUsage.None);
}

/// <summary>MatCloud around MatOffice's pages: the person in the browser (by their account), MatCloud's layout, German.</summary>
internal sealed class MatCloudOfficeShell(ICloudAccounts accounts, IModuleShell shell) : IOfficeShell
{
    public async Task<OfficeViewer?> ViewerAsync(CancellationToken ct = default)
        => accounts.Current is { DeviceId: null } actor && await accounts.FindAsync(actor.UserId, ct) is { } account
            ? new OfficeViewer(account.DisplayName, "/")
            : null;

    public string PageLayout => shell.Layout;

    public string? Language => shell.Language;
}

/// <summary>The files MatCloud hands over (<see cref="ICloudFiles"/>): the token of <c>?file=</c> is MatCloud's, read back for the person in the browser.</summary>
internal sealed class MatCloudOfficeFiles(ICloudFiles files, ICloudAccounts accounts) : IOfficeFiles
{
    public async Task<OfficeFile?> FindAsync(string token, CancellationToken ct)
    {
        if (Resolve(token) is not { } found || await files.InfoAsync(found.Actor, found.File, ct) is not { } info)
        {
            return null;
        }

        return File(info);
    }

    public async Task<Stream?> OpenReadAsync(string token, CancellationToken ct)
        => Resolve(token) is { } found ? await files.OpenReadAsync(found.Actor, found.File, ct) : null;

    public async Task<OfficeSave> SaveAsync(string token, Stream content, string? ifMatch, CancellationToken ct)
    {
        if (Resolve(token) is not { } found)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        // "overwrite": against the version as it is now (MatCloud's source always takes an If-Match)
        if (ifMatch is null)
        {
            if (await files.InfoAsync(found.Actor, found.File, ct) is not { } now)
            {
                return new OfficeSave(OfficeSaveStatus.Missing);
            }

            ifMatch = now.ETag;
        }

        return Answer(await files.SaveAsync(found.Actor, found.File, content, ifMatch, OfficeModule.App, ct));
    }

    public async Task<OfficeSave> SaveCopyAsync(string token, string name, Stream content, CancellationToken ct)
    {
        if (Resolve(token) is not { } found)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var saved = await files.CreateAsync(found.Actor, found.File, name, content, OfficeModule.App, ct);
        var answer = Answer(saved);
        return saved.Saved is { } copy && answer.Status == OfficeSaveStatus.Saved
            ? answer with { OpenUrl = await files.OpenUrlAsync(found.Actor, copy.Ref, copy.Name, null, ct) }
            : answer;
    }

    public async Task<IReadOnlyList<OfficeEntry>> ListAsync(IReadOnlyList<string> extensions, string? search, int limit, CancellationToken ct)
    {
        if (Person() is not { } actor)
        {
            return [];
        }

        var found = await files.FilesAsync(actor, new CloudFileQuery(extensions, search, limit), ct);
        var entries = new List<OfficeEntry>(found.Count);
        foreach (var entry in found)
        {
            if (await files.OpenUrlAsync(actor, entry.Ref, entry.Name, null, ct) is { } url)
            {
                entries.Add(new OfficeEntry(entry.Name, entry.Size, entry.LastUsed, url, entry.Place));
            }
        }

        return entries;
    }

    public async Task<OfficePlace?> HomeAsync(CancellationToken ct)
        => Person() is { } actor && await files.HomeAsync(actor, ct) is { } home ? new OfficePlace(home.Name, home.Url) : null;

    public async Task<OfficeSave> CreateAsync(string name, Stream content, CancellationToken ct)
    {
        if (Person() is not { } actor || await files.HomeAsync(actor, ct) is not { } home)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var saved = await files.CreateAsync(actor, home.Ref, name, content, OfficeModule.App, ct);
        var answer = Answer(saved);
        return saved.Saved is { } made && answer.Status == OfficeSaveStatus.Saved
            ? answer with { OpenUrl = await files.OpenUrlAsync(actor, made.Ref, made.Name, null, ct) }
            : answer;
    }

    /// <summary>The person in the browser (never a device).</summary>
    private Actor? Person() => accounts.Current is { DeviceId: null } actor ? actor : null;

    private static OfficeSave Answer(CloudFileSave save)
        => save.Ok ? new OfficeSave(OfficeSaveStatus.Saved, File(save.Saved!))
            : save.IsConflict ? new OfficeSave(OfficeSaveStatus.Changed, File(save.Current!))
            : save.NotFound ? new OfficeSave(OfficeSaveStatus.Missing)
            : new OfficeSave(OfficeSaveStatus.Failed, Error: save.Error);

    private static OfficeFile File(CloudFileInfo info) => new(info.Name, info.Size, info.CanWrite, info.PlaceUrl ?? "/", info.Place, info.ETag);

    private (Actor Actor, CloudFileRef File)? Resolve(string token)
        => accounts.Current is { DeviceId: null } actor && files.Resolve(token, actor, OfficeModule.App) is { } file ? (actor, file) : null;
}
