using MatCloud.Modules;
using MatOffice.CloudModule;
using MatOffice.Hosting;
using MatOffice.Office;
using Microsoft.Extensions.DependencyInjection;

namespace MatOffice.CloudModule.Tests;

/// <summary>The adapter of the MatCloud module office: its facts for MatCloud, the translation of MatCloud's files and accounts, and that it knows only the SDK.</summary>
public sealed class OfficeModuleTests
{
    private static readonly Actor Anna = new(1, false);

    [Fact]
    public void The_module_tells_MatCloud_what_it_opens_and_where()
    {
        var module = new OfficeModule();
        Assert.Equal("office", module.AppId);
        Assert.Equal("/Office", module.Home);
        Assert.Equal(["/Office/Open"], module.EditorPages);
        Assert.Equal(["office.text", "office.table", "office.presentation", "office.database"], module.FileHandlers.Select(h => h.Id));
        Assert.All(module.FileHandlers, h =>
        {
            Assert.StartsWith(module.AppId + ".", h.Id, StringComparison.Ordinal);
            Assert.Equal(OfficeWeb.OpenPath, h.OpenPath);
            Assert.StartsWith(module.Home + "/", h.OpenPath, StringComparison.Ordinal);
            Assert.True(h.Can(FileAction.View | FileAction.Edit | FileAction.Create));   // phase 3: read, edit, new files
            Assert.False(string.IsNullOrEmpty(h.NewLabel));
            Assert.Contains(h.NewExtension, h.Extensions);
            Assert.All(h.Extensions, e => Assert.Equal(e.ToLowerInvariant().TrimStart('.'), e));
            Assert.All(h.Extensions, e => Assert.NotNull(OfficeFiles.KindOf("x." + e)));   // MatOffice really opens what it claims
        });
        Assert.Equal("office.table", module.FileHandlers.Single(h => h.Opens("Liste.CSV")).Id);
        Assert.DoesNotContain(module.FileHandlers, h => h.Opens("Notiz.txt"));          // the Drive's own text editor keeps those
    }

    [Fact]
    public void The_adapter_references_nothing_of_MatCloud_but_the_contract()
    {
        var references = typeof(OfficeModule).Assembly.GetReferencedAssemblies().Select(a => a.Name!).ToList();
        Assert.Contains("MatCloud.Modules", references);
        Assert.DoesNotContain(references, r => r.StartsWith("MatCloud", StringComparison.Ordinal) && r != "MatCloud.Modules");
        Assert.DoesNotContain(typeof(OfficeWeb).Assembly.GetReferencedAssemblies(), a => a.Name!.StartsWith("MatCloud", StringComparison.Ordinal));
    }

    [Fact]
    public async Task A_file_MatCloud_hands_over_opens_for_the_person_in_the_browser_only()
    {
        var accounts = new Accounts { Current = Anna };
        var files = Services(accounts).GetRequiredService<IOfficeFiles>();

        var found = await files.FindAsync("gut", default);
        Assert.Equal(new OfficeFile("Bericht.docx", 4, true, "/Drive?folder=7", "Meine Dateien", "\"1\""), found);
        await using (var stream = await files.OpenReadAsync("gut", default))
        {
            Assert.Equal(4, stream!.Length);
        }

        Assert.Null(await files.FindAsync("fremd", default));
        accounts.Current = Anna with { DeviceId = 3, App = "write" };
        Assert.Null(await files.FindAsync("gut", default));
        Assert.Null(await files.OpenReadAsync("gut", default));
        accounts.Current = null;
        Assert.Null(await files.FindAsync("gut", default));
    }

    [Fact]
    public async Task A_save_goes_to_MatCloud_with_the_version_and_a_copy_comes_back_with_its_address()
    {
        var accounts = new Accounts { Current = Anna };
        var files = Services(accounts).GetRequiredService<IOfficeFiles>();

        var saved = await files.SaveAsync("gut", new MemoryStream([5]), "\"1\"", default);
        Assert.Equal((OfficeSaveStatus.Saved, "\"2\""), (saved.Status, saved.File!.Version));
        Assert.Equal(OfficeSaveStatus.Changed, (await files.SaveAsync("gut", new MemoryStream([5]), "\"0\"", default)).Status);
        Assert.Equal(OfficeSaveStatus.Saved, (await files.SaveAsync("gut", new MemoryStream([5]), null, default)).Status);   // overwrite: against the version now
        Assert.Equal(OfficeSaveStatus.Missing, (await files.SaveAsync("fremd", new MemoryStream([5]), "\"1\"", default)).Status);

        var copy = await files.SaveCopyAsync("gut", "Bericht (Kopie).docx", new MemoryStream([5]), default);
        Assert.Equal((OfficeSaveStatus.Saved, "Bericht (Kopie).docx", "/Office/Open?file=c8"), (copy.Status, copy.File!.Name, copy.OpenUrl));
    }

    [Fact]
    public async Task The_start_page_lists_the_persons_files_and_makes_new_ones_at_their_place()
    {
        var accounts = new Accounts { Current = Anna };
        var cloud = new Files();
        var files = Services(accounts, cloud).GetRequiredService<IOfficeFiles>();

        // the person's files with the address that opens each (a file no handler opens is left out)
        var listed = await files.ListAsync(["docx", "xlsx"], " Bericht ", 12, default);
        Assert.Equal((" Bericht ", 12), (cloud.LastQuery!.Search, cloud.LastQuery.Limit));
        Assert.Equal(["docx", "xlsx"], cloud.LastQuery!.Extensions);
        Assert.Equal([new OfficeEntry("Bericht.docx", 4, Monday, "/Office/Open?file=c7", "Meine Ablage")], listed);

        // the place and a new file there, with its editor
        Assert.Equal(new OfficePlace("Meine Ablage", "/Drive/drive"), await files.HomeAsync(default));
        var made = await files.CreateAsync("Leeres Dokument.docx", new MemoryStream([5]), default);
        Assert.Equal((OfficeSaveStatus.Saved, "Leeres Dokument.docx", "/Office/Open?file=c9"), (made.Status, made.File!.Name, made.OpenUrl));
        Assert.Equal(("my", "office"), (cloud.LastCreatedAt, cloud.LastApp));

        // a device or nobody: nothing
        accounts.Current = Anna with { DeviceId = 3, App = "write" };
        Assert.Empty(await files.ListAsync(["docx"], null, 12, default));
        Assert.Null(await files.HomeAsync(default));
        Assert.Equal(OfficeSaveStatus.Missing, (await files.CreateAsync("x.docx", new MemoryStream(), default)).Status);
    }

    [Fact]
    public void The_start_page_shows_the_files_the_handlers_open_and_its_look_comes_with_the_module()
    {
        var module = new OfficeModule();
        Assert.Equal(module.FileHandlers.Select(h => h.Extensions), OfficeStart.Apps.Select(a => a.Extensions));
        Assert.Equal(module.FileHandlers.Select(h => h.Id), OfficeStart.Apps.Select(a => $"{OfficeModule.App}.{a.Filter}"));
        Assert.Equal(module.FileHandlers.Select(h => h.NewExtension), OfficeStart.Apps.Select(a => a.Extensions[0]));
        Assert.Equal(["/_content/MatOffice.Web/css/office-home.css"], ((ICloudModule)module).Stylesheets);
    }

    [Fact]
    public async Task The_shell_is_MatClouds()
    {
        var accounts = new Accounts { Current = Anna };
        var shell = Services(accounts).GetRequiredService<IOfficeShell>();
        Assert.Equal(new OfficeViewer("Anna Beispiel", "/"), await shell.ViewerAsync());
        Assert.Equal("_Layout", shell.PageLayout);
        Assert.Equal("de", shell.Language);
        accounts.Current = null;
        Assert.Null(await shell.ViewerAsync());
    }

    private static readonly DateTimeOffset Monday = new(2026, 12, 14, 9, 0, 0, TimeSpan.Zero);

    private static ServiceProvider Services(Accounts accounts, Files? cloud = null)
    {
        var services = new ServiceCollection();
        services.AddSingleton<ICloudAccounts>(accounts);
        services.AddSingleton<ICloudFiles>(cloud ?? new Files());
        services.AddSingleton<IModuleShell>(new Shell());
        services.AddSingleton<Microsoft.AspNetCore.Hosting.IWebHostEnvironment>(new Environment());
        new OfficeModule().AddServices(services);
        return services.BuildServiceProvider();
    }

    private sealed class Files : ICloudFiles
    {
        private static readonly CloudFileRef Report = new("drive", "7");

        public CloudFileRef? Resolve(string? token, Actor actor, string app) => token == "gut" && app == "office" && actor.DeviceId is null ? Report : null;

        public Task<CloudFileInfo?> InfoAsync(Actor actor, CloudFileRef file, CancellationToken ct = default)
            => Task.FromResult<CloudFileInfo?>(file == Report ? new CloudFileInfo(file, "Bericht.docx", 4, "\"1\"", true, "Meine Dateien", "/Drive?folder=7") : null);

        public Task<Stream?> OpenReadAsync(Actor actor, CloudFileRef file, CancellationToken ct = default)
            => Task.FromResult<Stream?>(file == Report ? new MemoryStream([1, 2, 3, 4]) : null);

        public Task<IReadOnlyList<FileHandler>> HandlersForAsync(string fileName, FileAction action = FileAction.View, CancellationToken ct = default) => throw new NotSupportedException();

        public Task<IReadOnlyList<FileHandler>> CreatorsAsync(CancellationToken ct = default) => throw new NotSupportedException();

        public Task<string?> OpenUrlAsync(Actor actor, CloudFileRef file, string fileName, string? handlerId = null, CancellationToken ct = default)
            => Task.FromResult(fileName.EndsWith(".png", StringComparison.Ordinal) ? null : "/Office/Open?file=c" + file.Id);

        public Task<CloudFileSave> SaveAsync(Actor actor, CloudFileRef file, Stream content, string ifMatch, string app, CancellationToken ct = default)
            => Task.FromResult(file != Report || app != "office" ? CloudFileSave.Missing()
                : ifMatch == "\"1\"" ? CloudFileSave.Success(new CloudFileInfo(file, "Bericht.docx", 1, "\"2\"", true, "Meine Dateien", "/Drive?folder=7"))
                : CloudFileSave.Changed(new CloudFileInfo(file, "Bericht.docx", 4, "\"1\"", true, "Meine Dateien", "/Drive?folder=7")));

        public Task<CloudFileSave> CreateAsync(Actor actor, CloudFileRef nextTo, string name, Stream content, string app, CancellationToken ct = default)
        {
            LastCreatedAt = nextTo.Id;
            LastApp = app;
            return Task.FromResult(nextTo == Report ? CloudFileSave.Success(new CloudFileInfo(new CloudFileRef("drive", "8"), name, 1, "\"1\"", true, "Meine Dateien", "/Drive?folder=7"))
                : nextTo == Home.Ref ? CloudFileSave.Success(new CloudFileInfo(new CloudFileRef("drive", "9"), name, 1, "\"1\"", true, "Meine Ablage", "/Drive/drive"))
                : CloudFileSave.Missing());
        }

        public CloudFileQuery? LastQuery { get; private set; }

        public string? LastCreatedAt { get; private set; }

        public string? LastApp { get; private set; }

        private static readonly CloudFilePlace Home = new(new CloudFileRef("drive", "my"), "Meine Ablage", "/Drive/drive");

        public Task<IReadOnlyList<CloudFileEntry>> FilesAsync(Actor actor, CloudFileQuery query, CancellationToken ct = default)
        {
            LastQuery = query;
            IReadOnlyList<CloudFileEntry> found = [new(Report, "Bericht.docx", 4, Monday.AddDays(-2), Monday, "Meine Ablage"), new(new CloudFileRef("drive", "11"), "Bild.png", 9, Monday)];
            return Task.FromResult(found);
        }

        public Task<CloudFilePlace?> HomeAsync(Actor actor, CancellationToken ct = default) => Task.FromResult<CloudFilePlace?>(Home);
    }

    private sealed class Accounts : ICloudAccounts
    {
        public Actor? Current { get; set; }

        public Task<CloudAccount?> FindAsync(long id, CancellationToken ct = default)
            => Task.FromResult<CloudAccount?>(id == Anna.UserId ? new CloudAccount(id, "anna", "Anna Beispiel", false, true) : null);

        public Task<IReadOnlyDictionary<long, CloudAccount>> FindManyAsync(IEnumerable<long> ids, CancellationToken ct = default) => throw new NotSupportedException();

        public Task<CloudAccount?> FindBySignInNameAsync(string signInName, CancellationToken ct = default) => throw new NotSupportedException();

        public Task<CloudAccount?> FindToShareWithAsync(string typed, CancellationToken ct = default) => throw new NotSupportedException();
    }

    private sealed class Shell : IModuleShell
    {
        public string Layout => "_Layout";

        public string Language => "de";

        public TimeZoneInfo TimeZone => TimeZoneInfo.Utc;

        public Task<string?> PublicUrlAsync(Microsoft.AspNetCore.Http.HttpContext? http, CancellationToken ct = default) => Task.FromResult<string?>(null);
    }

    private sealed class Environment : Microsoft.AspNetCore.Hosting.IWebHostEnvironment
    {
        public string WebRootPath { get; set; } = string.Empty;

        public Microsoft.Extensions.FileProviders.IFileProvider WebRootFileProvider { get; set; } = new Microsoft.Extensions.FileProviders.NullFileProvider();

        public string ApplicationName { get; set; } = "test";

        public Microsoft.Extensions.FileProviders.IFileProvider ContentRootFileProvider { get; set; } = new Microsoft.Extensions.FileProviders.NullFileProvider();

        public string ContentRootPath { get; set; } = string.Empty;

        public string EnvironmentName { get; set; } = "Test";
    }
}
