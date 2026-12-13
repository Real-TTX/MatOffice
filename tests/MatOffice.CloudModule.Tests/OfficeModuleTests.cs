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
        Assert.Equal(["office.text", "office.table", "office.presentation"], module.FileHandlers.Select(h => h.Id));
        Assert.All(module.FileHandlers, h =>
        {
            Assert.StartsWith(module.AppId + ".", h.Id, StringComparison.Ordinal);
            Assert.Equal(OfficeWeb.OpenPath, h.OpenPath);
            Assert.StartsWith(module.Home + "/", h.OpenPath, StringComparison.Ordinal);
            Assert.True(h.Can(FileAction.View));
            Assert.False(h.Can(FileAction.Edit));          // phase 2: to read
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
        Assert.Equal(new OfficeFile("Bericht.docx", 4, true, "/Drive?folder=7", "Meine Dateien"), found);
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

    private static ServiceProvider Services(Accounts accounts)
    {
        var services = new ServiceCollection();
        services.AddSingleton<ICloudAccounts>(accounts);
        services.AddSingleton<ICloudFiles>(new Files());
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

        public Task<string?> OpenUrlAsync(Actor actor, CloudFileRef file, string fileName, string? handlerId = null, CancellationToken ct = default) => throw new NotSupportedException();

        public Task<CloudFileSave> SaveAsync(Actor actor, CloudFileRef file, Stream content, string ifMatch, string app, CancellationToken ct = default) => throw new NotSupportedException();

        public Task<CloudFileSave> CreateAsync(Actor actor, CloudFileRef nextTo, string name, Stream content, string app, CancellationToken ct = default) => throw new NotSupportedException();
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
