using System.Net;
using System.Text.Json.Nodes;
using MatOffice.Hosting;
using MatOffice.Office;
using MatOffice.Services.Hosts;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace MatOffice.Tests;

/// <summary>
/// A host's file in the editors (MatOffice.Web, phase 2 of MatCloud's docs/OFFICE-IN-MATCLOUD.md): read through the seam IOfficeFiles, converted by the
/// formats, shown read-only; the page /Office/Open and the routes under /live/office/files in a host of their own.
/// </summary>
public sealed class OfficeFilesTests
{
    [Theory]
    [InlineData("Bericht.docx", "docs")]
    [InlineData("Zahlen.xlsx", "sheets")]
    [InlineData("Liste.csv", "sheets")]
    [InlineData("Vortrag.pptx", "slides")]
    public async Task A_file_opens_in_the_editor_of_its_kind_to_read(string name, string slug)
    {
        var files = new FakeFiles().With("t1", name, Blank(name));
        var opened = await OfficeFiles.OpenAsync(files, "t1");
        Assert.True(opened.Ok, opened.Error);
        Assert.Equal(slug, MatOffice.Services.Formats.Kinds.SlugOf(opened.Value!.Kind));
        Assert.Equal(Path.GetFileNameWithoutExtension(name), opened.Value.Name);

        var json = OfficeFiles.EditorJson(opened.Value, "/live/office/files/t1", "Anna");
        Assert.Equal("host", (string?)json["mode"]);
        Assert.False((bool)json["canEdit"]!);
        Assert.Equal("viewer", (string?)json["role"]);
        Assert.Equal("/Drive?folder=7", (string?)json["returnUrl"]);
        Assert.Equal("Anna", (string?)json["user"]!["name"]);
        Assert.NotNull(json["content"]);
    }

    [Fact]
    public async Task A_token_that_is_not_the_persons_an_unknown_type_or_a_large_file_do_not_open()
    {
        var files = new FakeFiles().With("t1", "Bild.png", [1, 2, 3]).With("big", "Groß.docx", [], size: OfficeFiles.MaxFileBytes + 1);
        Assert.True((await OfficeFiles.OpenAsync(files, "fremd")).NotAllowed);
        Assert.False((await OfficeFiles.OpenAsync(files, "t1")).Ok);
        Assert.False((await OfficeFiles.OpenAsync(files, "big")).Ok);
        Assert.Null(OfficeFiles.KindOf("Bild.png"));
    }

    [Fact]
    public async Task An_empty_file_opens_blank_and_a_file_downloads_in_another_format()
    {
        var files = new FakeFiles().With("leer", "Neu.docx", []).With("t2", "Zahlen.xlsx", Blank("Zahlen.xlsx"));
        Assert.True((await OfficeFiles.OpenAsync(files, "leer")).Ok);

        var csv = await OfficeFiles.ExportAsync(files, "t2", ".csv");
        Assert.True(csv.Ok, csv.Error);
        Assert.Equal("Zahlen.csv", csv.Value!.FileName);
        Assert.False((await OfficeFiles.ExportAsync(files, "t2", ".pptx")).Ok);
        Assert.True((await OfficeFiles.ExportAsync(files, "fremd", ".csv")).NotAllowed);
    }

    [Fact]
    public async Task The_page_and_the_routes_open_a_file_in_a_host_and_answer_404_for_anything_else()
    {
        var files = new FakeFiles().With("t1", "Bericht.docx", Blank("Bericht.docx"));
        // the request starts in English (as on a Linux runner): the host's German must win
        System.Globalization.CultureInfo.CurrentUICulture = System.Globalization.CultureInfo.GetCultureInfo("en");
        await using var app = await StartAsync(files);
        var client = app.GetTestClient();

        var page = await client.GetAsync("/Office/Open?file=t1");
        Assert.True(page.StatusCode == HttpStatusCode.OK, await page.Content.ReadAsStringAsync());
        var html = await page.Content.ReadAsStringAsync();
        Assert.Contains("data-api=\"/live/office/files/t1\"", html, StringComparison.Ordinal);
        Assert.Contains("data-back=\"/Drive?folder=7\"", html, StringComparison.Ordinal);
        Assert.Contains("/_content/MatOffice.Web/js/docs/app.js", html, StringComparison.Ordinal);
        Assert.Contains("lang=\"de\"", html, StringComparison.Ordinal);
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync("/Office/Open?file=fremd")).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync("/Office/Open")).StatusCode);

        var data = JsonNode.Parse(await client.GetStringAsync("/live/office/files/t1"))!;
        Assert.Equal("docs", (string?)data["kind"]);
        Assert.False((bool)data["canEdit"]!);
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync("/live/office/files/fremd")).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/live/office/files/t1/export?format=.html")).StatusCode);
        Assert.Equal(HttpStatusCode.NoContent, (await client.PostAsync("/live/office/files/t1/close", null)).StatusCode);

        // the start page: with a host that hands over files
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/Office")).StatusCode);
    }

    [Fact]
    public async Task Without_a_host_that_hands_over_files_the_pages_are_not_there()
    {
        await using var app = await StartAsync(null);
        var client = app.GetTestClient();
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync("/Office")).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await client.GetAsync("/Office/Open?file=t1")).StatusCode);
    }

    private static byte[] Blank(string name)
    {
        var kind = OfficeFiles.KindOf(name)!.Value;
        var blank = HostSessionService.Blank(kind.Handler.Slug, Path.GetExtension(name), "Blank", "de");
        Assert.True(blank.Ok, blank.Error);
        return blank.Value!;
    }

    private static async Task<WebApplication> StartAsync(IOfficeFiles? files)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions { EnvironmentName = "Development" });
        builder.WebHost.UseTestServer();
        builder.Services.AddRazorPages().AddApplicationPart(typeof(OfficeWeb).Assembly);
        builder.Services.AddAntiforgery();
        builder.Services.AddOfficeWeb();
        builder.Services.AddSingleton<IOfficeShell>(new TestShell());
        if (files is not null)
        {
            builder.Services.AddSingleton(files);
        }

        var app = builder.Build();
        app.UseRouting();
        app.UseAntiforgery();
        app.MapRazorPages();
        if (files is not null)
        {
            app.MapOfficeFileRoutes();
        }

        await app.StartAsync();
        return app;
    }

    private sealed class TestShell : IOfficeShell
    {
        public Task<OfficeViewer?> ViewerAsync(CancellationToken ct = default) => Task.FromResult<OfficeViewer?>(new OfficeViewer("Anna", "/"));

        // no layout of a host around the start page (an empty name is none)
        public string PageLayout => string.Empty;

        public string? Language => "de";
    }

    /// <summary>The files of a host: a token per file; every other token is not the person's.</summary>
    private sealed class FakeFiles : IOfficeFiles
    {
        private readonly Dictionary<string, (OfficeFile File, byte[] Bytes)> _files = new(StringComparer.Ordinal);

        public FakeFiles With(string token, string name, byte[] bytes, long? size = null)
        {
            _files[token] = (new OfficeFile(name, size ?? bytes.Length, false, "/Drive?folder=7", "Meine Dateien"), bytes);
            return this;
        }

        public Task<OfficeFile?> FindAsync(string token, CancellationToken ct) => Task.FromResult(_files.TryGetValue(token, out var f) ? f.File : null);

        public Task<Stream?> OpenReadAsync(string token, CancellationToken ct)
            => Task.FromResult<Stream?>(_files.TryGetValue(token, out var f) ? new MemoryStream(f.Bytes) : null);
    }
}
