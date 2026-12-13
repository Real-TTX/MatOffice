using MatCloud.Modules;
using MatOffice.Hosting;
using MatOffice.Office;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.DependencyInjection;

namespace MatOffice.CloudModule;

/// <summary>
/// The MatCloud module office (docs/OFFICE-IN-MATCLOUD.md in MatCloud): MatOffice's editors open the files other modules offer (the Drive's Word, Excel, CSV and
/// PowerPoint files) through MatCloud.Modules' file handlers. It keeps nothing of its own: no tables, no files, no general sync. Phase 2 opens every file to read.
/// </summary>
public sealed class OfficeModule : ICloudModule
{
    /// <summary>The app id of the module (MatCloud's contract 1.31.0: <c>CloudApps.Office</c>).</summary>
    public const string App = "office";

    /// <summary>The kinds of files it opens: Texts, Tables, Presentations. A click on such a file in the Drive opens it here (rank over the Drive's preview).</summary>
    public static readonly IReadOnlyList<FileHandler> Handlers =
    [
        new($"{App}.text", "Texte", ["docx"], FileAction.View, OfficeWeb.OpenPath, Icon: "file-doc", Rank: 10),
        new($"{App}.table", "Tabellen", ["xlsx", "csv", "tsv"], FileAction.View, OfficeWeb.OpenPath, Icon: "file-sheet", Rank: 10),
        new($"{App}.presentation", "Präsentationen", ["pptx"], FileAction.View, OfficeWeb.OpenPath, Icon: "file-slides", Rank: 10),
    ];

    public string AppId => App;

    public string Home => OfficeWeb.Home;

    public string Icon => "briefcase";

    public string MenuTitle => "Office";

    public string MenuPartial => "_OfficeMenu";

    public IReadOnlyList<FileHandler> FileHandlers => Handlers;

    public IReadOnlyList<string> EditorPages => [OfficeWeb.OpenPath];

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

        return new OfficeFile(info.Name, info.Size, info.CanWrite, info.PlaceUrl ?? "/", info.Place);
    }

    public async Task<Stream?> OpenReadAsync(string token, CancellationToken ct)
        => Resolve(token) is { } found ? await files.OpenReadAsync(found.Actor, found.File, ct) : null;

    private (Actor Actor, CloudFileRef File)? Resolve(string token)
        => accounts.Current is { DeviceId: null } actor && files.Resolve(token, actor, OfficeModule.App) is { } file ? (actor, file) : null;
}
