using System.IO.Compression;
using System.Net;
using System.Text;
using System.Text.Json.Nodes;
using MatOffice.Localization;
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
/// formats; saved back with If-Match (phase 3: a conflict, overwrite, a copy), a file that would lose something opens to read with "edit a copy"; the page
/// /Office/Open and the routes under /live/office/files in a host of their own.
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
    public async Task An_Access_file_is_saved_into_itself_and_never_over_another_version()
    {
        // "Neue Datenbank" of the Drive: an empty file becomes a real Access file at once and knows its parts
        var files = new FakeFiles().With("db", "Kasse.accdb", [], writable: true);
        var opened = await OfficeFiles.OpenAsync(files, "db");
        Assert.True(opened.Ok, opened.Error);
        Assert.True(opened.Value!.CanEdit);
        Assert.True(ThixData.Core.Formats.AccessFiles.IsAccess(files.Bytes("db")));
        var content = (JsonObject)JsonNode.Parse(opened.Value.Content)!;
        Assert.NotNull(content["source"]);
        var first = opened.Value.File.Version;

        content["tables"]!.AsArray().Add(JsonNode.Parse("""{ "id": "t1", "name": "Belege", "fields": [{ "id": "f1", "name": "Text", "type": "text" }], "rows": [{ "id": 1, "v": { "f1": "eins" } }] }"""));
        var saved = await OfficeFiles.SaveAsync(files, "db", first, content.ToJsonString(), overwrite: false);
        Assert.Equal(OfficeSaveStatus.Saved, saved.Status);
        Assert.NotNull(saved.Source);
        Assert.NotEqual(first, saved.File!.Version);

        // the old version again: a conflict, no overwriting, a copy
        Assert.Equal(OfficeSaveStatus.Changed, (await OfficeFiles.SaveAsync(files, "db", first, content.ToJsonString(), overwrite: false)).Status);
        Assert.Equal(OfficeSaveStatus.Failed, (await OfficeFiles.SaveAsync(files, "db", first, content.ToJsonString(), overwrite: true)).Status);
        var copy = await OfficeFiles.CopyAsync(files, "db", content.ToJsonString());
        Assert.Equal(Text.T("Office.Files.CopyName", "Kasse") + ".accdb", copy.File!.Name);

        // a copy in a conflict that is a new file says so; one made from the file itself, and a download, keep everything
        Assert.NotNull(copy.Notice);
        var whole = await OfficeFiles.CopyAsync(files, "db", null);
        Assert.Null(whole.Notice);
        Assert.Equal(files.Bytes("db"), files.Bytes("copy2"));
        Assert.Equal(files.Bytes("db"), (await OfficeFiles.ExportAsync(files, "db", "accdb")).Value!.Bytes);
        Assert.DoesNotContain("\"source\"", System.Text.Encoding.UTF8.GetString((await OfficeFiles.ExportAsync(files, "db", "matbase")).Value!.Bytes), StringComparison.Ordinal);

        // nothing but the view changed: no new version
        content["source"] = JsonNode.Parse(saved.Source.ToJsonString());
        Assert.Equal(saved.File.Version, (await OfficeFiles.SaveAsync(files, "db", saved.File.Version, content.ToJsonString(), overwrite: false)).File!.Version);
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

    [Fact]
    public async Task A_writable_file_saves_with_its_version_and_a_file_changed_in_between_is_not_overwritten()
    {
        var files = new FakeFiles().With("t1", "Bericht.docx", Blank("Bericht.docx"), writable: true);
        var opened = (await OfficeFiles.OpenAsync(files, "t1")).Value!;
        var json = OfficeFiles.EditorJson(opened, "/live/office/files/t1", "Anna");
        Assert.Equal((true, "editor", "\"v1\"", false), ((bool)json["canEdit"]!, (string?)json["role"], (string?)json["version"], (bool)json["copyToEdit"]!));

        var saved = await OfficeFiles.SaveAsync(files, "t1", "\"v1\"", opened.Content, overwrite: false);
        Assert.Equal((OfficeSaveStatus.Saved, "\"v2\""), (saved.Status, saved.File!.Version));
        Assert.True((await OfficeFiles.OpenAsync(files, "t1")).Ok);

        // somebody saved meanwhile: the stale version is refused, until the person chooses to overwrite
        var stale = await OfficeFiles.SaveAsync(files, "t1", "\"v1\"", opened.Content, overwrite: false);
        Assert.Equal(OfficeSaveStatus.Changed, stale.Status);
        Assert.False(string.IsNullOrEmpty(stale.Error));
        Assert.Equal(OfficeSaveStatus.Saved, (await OfficeFiles.SaveAsync(files, "t1", "\"v1\"", opened.Content, overwrite: true)).Status);

        // nonsense is never written; a file to read only is never written
        Assert.Equal(OfficeSaveStatus.Failed, (await OfficeFiles.SaveAsync(files, "t1", "\"v3\"", "{\"x\":", overwrite: false)).Status);
        files.With("ro", "Zahlen.xlsx", Blank("Zahlen.xlsx"));
        Assert.Equal(OfficeSaveStatus.Failed, (await OfficeFiles.SaveAsync(files, "ro", "\"v1\"", "{}", overwrite: false)).Status);
        Assert.Equal(OfficeSaveStatus.Missing, (await OfficeFiles.SaveAsync(files, "fremd", null, "{}", overwrite: false)).Status);
    }

    [Fact]
    public async Task A_file_the_editor_would_lose_something_of_opens_to_read_and_a_copy_of_it_is_editable()
    {
        System.Globalization.CultureInfo.CurrentUICulture = System.Globalization.CultureInfo.GetCultureInfo("de");
        var files = new FakeFiles().With("t1", "Bericht.docx", With(Blank("Bericht.docx"), "word/charts/chart1.xml"), writable: true);
        var opened = (await OfficeFiles.OpenAsync(files, "t1")).Value!;
        Assert.Equal(["Office.Lossy.Charts"], opened.Losses);
        var json = OfficeFiles.EditorJson(opened, "/live/office/files/t1", "Anna");
        Assert.Equal((false, true), ((bool)json["canEdit"]!, (bool)json["copyToEdit"]!));
        Assert.Contains("Diagramme", (string?)json["lastError"], StringComparison.Ordinal);

        var copy = await OfficeFiles.CopyAsync(files, "t1", content: null);
        Assert.Equal((OfficeSaveStatus.Saved, "Bericht (Kopie).docx", "/Office/Open?file=copy1"), (copy.Status, copy.File!.Name, copy.OpenUrl));
        var copied = (await OfficeFiles.OpenAsync(files, "copy1")).Value!;
        Assert.Empty(copied.Losses);
        Assert.True(copied.CanEdit);

        // the other guarded parts and tracked changes
        Assert.Equal(["Office.Lossy.Macros", "Office.Lossy.Pivot"], OfficeFidelity.Losses(".xlsx", new MemoryStream(With(Blank("Z.xlsx"), "xl/vbaProject.bin", "xl/pivotTables/p1.xml"))));
        Assert.Equal(["Office.Lossy.Media"], OfficeFidelity.Losses("pptx", new MemoryStream(With(Blank("V.pptx"), "ppt/media/clip.mp4", "ppt/media/image1.png"))));
        Assert.Empty(OfficeFidelity.Losses("pptx", new MemoryStream(With(Blank("V.pptx"), "ppt/media/image1.png"))));
        Assert.Empty(OfficeFidelity.Losses("csv", new MemoryStream([1, 2])));
    }

    [Fact]
    public async Task An_empty_writable_file_is_written_as_a_blank_one_of_its_type_at_once()
    {
        var files = new FakeFiles().With("neu", "Neue Tabelle.xlsx", [], writable: true);
        var opened = await OfficeFiles.OpenAsync(files, "neu");
        Assert.True(opened.Ok, opened.Error);
        Assert.Equal("\"v2\"", opened.Value!.File.Version);
        Assert.NotEmpty(files.Bytes("neu"));
        Assert.True(opened.Value.CanEdit);
    }

    [Fact]
    public async Task The_routes_save_and_copy_only_with_the_token_of_the_page()
    {
        var files = new FakeFiles().With("t1", "Bericht.docx", Blank("Bericht.docx"), writable: true);
        await using var app = await StartAsync(files);
        var client = app.GetTestClient();
        var page = await client.GetAsync("/Office/Open?file=t1");
        var html = await page.Content.ReadAsStringAsync();
        var token = System.Text.RegularExpressions.Regex.Match(html, "name=\"__RequestVerificationToken\" type=\"hidden\" value=\"([^\"]+)\"").Groups[1].Value;
        Assert.NotEmpty(token);
        var cookie = string.Join("; ", page.Headers.GetValues("Set-Cookie").Select(c => c.Split(';')[0]));
        var data = JsonNode.Parse(await client.GetStringAsync("/live/office/files/t1"))!;

        HttpRequestMessage Put(string version, bool withToken) => new HttpRequestMessage(HttpMethod.Put, "/live/office/files/t1")
        {
            Content = new StringContent(new JsonObject { ["revision"] = 1, ["version"] = version, ["content"] = data["content"]!.DeepClone() }.ToJsonString(), Encoding.UTF8, "application/json"),
            Headers = { { "Cookie", cookie } },
        }.With(withToken ? token : null);

        Assert.Equal(HttpStatusCode.BadRequest, (await client.SendAsync(Put("\"v1\"", withToken: false))).StatusCode);
        var saved = await client.SendAsync(Put("\"v1\"", withToken: true));
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);
        Assert.Equal("\"v2\"", (string?)JsonNode.Parse(await saved.Content.ReadAsStringAsync())!["version"]);
        var conflict = await client.SendAsync(Put("\"v1\"", withToken: true));
        Assert.Equal(HttpStatusCode.PreconditionFailed, conflict.StatusCode);
        Assert.True((bool)JsonNode.Parse(await conflict.Content.ReadAsStringAsync())!["canCopy"]!);

        var copy = new HttpRequestMessage(HttpMethod.Post, "/live/office/files/t1/copy")
        {
            Content = new StringContent("{}", Encoding.UTF8, "application/json"),
            Headers = { { "Cookie", cookie } },
        }.With(token);
        var copied = await client.SendAsync(copy);
        Assert.Equal(HttpStatusCode.OK, copied.StatusCode);
        Assert.Equal("/Office/Open?file=copy1", (string?)JsonNode.Parse(await copied.Content.ReadAsStringAsync())!["openUrl"]);
    }

    /// <summary>A package with more (empty) parts in it.</summary>
    private static byte[] With(byte[] package, params string[] parts)
    {
        using var buffer = new MemoryStream();
        buffer.Write(package);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var part in parts)
            {
                using var writer = new StreamWriter(zip.CreateEntry(part).Open());
                writer.Write("<x/>");
            }
        }

        return buffer.ToArray();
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

    /// <summary>The files of a host: a token per file; every other token is not the person's. Versions "v1", "v2" …; a copy gets the token copy1, copy2 ….</summary>
    private sealed class FakeFiles : IOfficeFiles
    {
        private readonly Dictionary<string, (OfficeFile File, byte[] Bytes)> _files = new(StringComparer.Ordinal);
        private int _copies;

        public FakeFiles With(string token, string name, byte[] bytes, long? size = null, bool writable = false)
        {
            _files[token] = (new OfficeFile(name, size ?? bytes.Length, writable, "/Drive?folder=7", "Meine Dateien", "\"v1\""), bytes);
            return this;
        }

        public byte[] Bytes(string token) => _files[token].Bytes;

        public Task<OfficeSave> SaveAsync(string token, Stream content, string? ifMatch, CancellationToken ct)
        {
            if (!_files.TryGetValue(token, out var f))
            {
                return Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));
            }

            if (ifMatch is not null && ifMatch != f.File.Version)
            {
                return Task.FromResult(new OfficeSave(OfficeSaveStatus.Changed, f.File));
            }

            var bytes = ((MemoryStream)content).ToArray();
            var next = int.Parse(f.File.Version!.Trim('"')[1..], System.Globalization.CultureInfo.InvariantCulture) + 1;
            var file = f.File with { Size = bytes.Length, Version = $"\"v{next}\"" };
            _files[token] = (file, bytes);
            return Task.FromResult(new OfficeSave(OfficeSaveStatus.Saved, file));
        }

        public Task<OfficeSave> SaveCopyAsync(string token, string name, Stream content, CancellationToken ct)
        {
            if (!_files.ContainsKey(token))
            {
                return Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));
            }

            var copy = "copy" + ++_copies;
            With(copy, name, ((MemoryStream)content).ToArray(), writable: true);
            return Task.FromResult(new OfficeSave(OfficeSaveStatus.Saved, _files[copy].File, OpenUrl: "/Office/Open?file=" + copy));
        }

        public Task<OfficeFile?> FindAsync(string token, CancellationToken ct) => Task.FromResult(_files.TryGetValue(token, out var f) ? f.File : null);

        public Task<Stream?> OpenReadAsync(string token, CancellationToken ct)
            => Task.FromResult<Stream?>(_files.TryGetValue(token, out var f) ? new MemoryStream(f.Bytes) : null);
    }
}

internal static class RequestExtensions
{
    /// <summary>The anti-forgery header of the page, when there is one.</summary>
    public static HttpRequestMessage With(this HttpRequestMessage request, string? token)
    {
        if (token is not null)
        {
            request.Headers.Add("RequestVerificationToken", token);
        }

        return request;
    }
}
