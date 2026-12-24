using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using MatOffice.Data;
using MatOffice.Hosting;
using MatOffice.Office;
using MatOffice.Services.Formats;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Abstractions;
using Microsoft.AspNetCore.Mvc.ModelBinding;
using Microsoft.AspNetCore.Mvc.Rendering;
using Microsoft.AspNetCore.Mvc.ViewEngines;
using Microsoft.AspNetCore.Mvc.ViewFeatures;
using Microsoft.AspNetCore.Routing;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace MatOffice.Tests;

/// <summary>
/// The start page of /Office in a host that hands over its files (MatCloud): new files from a blank page or a template, written as real files of their type at the
/// person's place and opened in their editor; the office files used last, a search and a filter per app.
/// </summary>
public sealed partial class OfficeStartTests
{
    private static readonly DateTimeOffset Now = new(2026, 12, 15, 12, 0, 0, TimeSpan.Zero);

    [Fact]
    public void The_row_New_has_the_blank_file_of_each_app_first_then_a_template_of_each()
    {
        var starters = OfficeStart.Starters();
        Assert.Equal(["docs", "sheets", "slides", "base"], starters.Take(4).Select(s => s.App.Handler.Slug));
        Assert.All(starters.Take(4), s => Assert.True(s.IsBlank));
        Assert.All(starters.Skip(4), s => Assert.False(s.IsBlank));
        Assert.Equal(OfficeStart.Apps.Count * (1 + OfficeStart.TemplatesPerApp), starters.Count);
        Assert.Equal(starters.Count, starters.Select(s => (s.App.Filter, s.Template.Id)).Distinct().Count());

        using (Culture("de"))
        {
            Assert.Equal(("Leeres Dokument", "Texte", "plus"), (starters[0].Title, starters[0].Meta, starters[0].Icon));
            Assert.Equal("Leere Tabelle", starters[1].Title);
            Assert.Equal("Tabellen", OfficeStart.AppOf("TABLE")!.Name);
            Assert.Equal(("Leere Datenbank", "Datenbanken"), (starters[3].Title, starters[3].App.Name));
        }

        Assert.Null(OfficeStart.AppOf("base"));
        Assert.Null(OfficeStart.AppOf(null));
        Assert.Equal(DocumentKind.Sheets, OfficeStart.AppForFile("Liste.CSV")!.Kind);
        Assert.Equal(DocumentKind.Base, OfficeStart.AppForFile("Kasse.accdb")!.Kind);
        Assert.Null(OfficeStart.AppForFile("Bild.png"));
    }

    [Theory]
    [InlineData(0, "gerade eben")]
    [InlineData(1, "vor einer Minute")]
    [InlineData(5, "vor 5 Minuten")]
    [InlineData(60, "vor einer Stunde")]
    [InlineData(3 * 60, "vor 3 Stunden")]
    [InlineData(25 * 60, "gestern")]
    [InlineData(4 * 24 * 60, "vor 4 Tagen")]
    [InlineData(9 * 24 * 60, "06.12.2026")]
    public void When_is_said_like_people_say_it(int minutesAgo, string expected)
    {
        using (Culture("de"))
        {
            Assert.Equal(expected, OfficeStart.When(Now.AddMinutes(-minutesAgo), Now));
        }
    }

    [Theory]
    [InlineData("text", "blank", "Leeres Dokument.docx")]
    [InlineData("table", "blank", "Leere Tabelle.xlsx")]
    [InlineData("presentation", "blank", "Leere Präsentation.pptx")]
    [InlineData("text", "letter", "Geschäftsbrief.docx")]
    [InlineData("table", "budget", "Monatsbudget.xlsx")]
    [InlineData("presentation", "pitch", "Pitch-Deck.pptx")]
    public async Task A_new_file_is_a_real_file_of_its_type_at_the_persons_place_and_opens_in_its_editor(string kind, string template, string name)
    {
        var files = new StartFiles();
        OfficeSave made;
        using (Culture("de"))
        {
            made = await OfficeStart.CreateAsync(files, kind, template);
        }

        Assert.Equal(OfficeSaveStatus.Saved, made.Status);
        Assert.Equal("/Office/Open?file=new1", made.OpenUrl);
        var (createdName, bytes) = files.Created.Single();
        Assert.Equal(name, createdName);

        // MatOffice reads it back as a file of its kind
        var app = OfficeStart.AppOf(kind)!;
        var read = Kinds.Read(app.Handler, new MemoryStream(bytes), Path.GetExtension(name));
        Assert.True(read.Ok, read.Error);
    }

    [Fact]
    public async Task Nothing_is_made_for_an_unknown_app_or_template_or_without_a_place()
    {
        var files = new StartFiles();
        Assert.Equal(OfficeSaveStatus.Missing, (await OfficeStart.CreateAsync(files, "base", "blank")).Status);
        Assert.Equal(OfficeSaveStatus.Missing, (await OfficeStart.CreateAsync(files, "text", "nope")).Status);
        Assert.Equal(OfficeSaveStatus.Missing, (await OfficeStart.CreateAsync(files, null, null)).Status);
        Assert.Empty(files.Created);

        var nowhere = new StartFiles { Place = null };
        Assert.Equal(OfficeSaveStatus.Missing, (await OfficeStart.CreateAsync(nowhere, "text", "blank")).Status);
    }

    [Fact]
    public async Task The_list_asks_for_the_files_of_all_apps_or_of_one_and_keeps_only_what_the_editors_open()
    {
        var files = new StartFiles();
        var all = await OfficeStart.RecentAsync(files, null, "  Bericht ", Now);
        Assert.Equal(["docx", "xlsx", "csv", "tsv", "pptx", "accdb", "mdb"], files.LastExtensions);
        Assert.Equal("Bericht", files.LastSearch);
        Assert.Equal(OfficeStart.RecentLimit, files.LastLimit);
        Assert.Equal(["Bericht", "Zahlen", "Vortrag"], all.Select(f => f.Title));
        Assert.Equal(["docs", "sheets", "slides"], all.Select(f => f.App.Handler.Slug));
        Assert.Equal("XLSX", all[1].Extension);

        await OfficeStart.RecentAsync(files, "presentation", " ", Now);
        Assert.Equal(["pptx"], files.LastExtensions);
        Assert.Null(files.LastSearch);
    }

    [Fact]
    public async Task The_page_offers_new_files_lists_the_recent_ones_and_a_new_one_opens_in_its_editor()
    {
        var files = new StartFiles();
        await using var app = await StartAsync(files);
        var client = app.GetTestClient();

        var page = await client.GetAsync("/Office");
        Assert.Equal(HttpStatusCode.OK, page.StatusCode);
        var html = WebUtility.HtmlDecode(await page.Content.ReadAsStringAsync());

        // the row New: a form per card, posting to /Office with the page's token; where the files go
        var actions = FormActions(html);
        Assert.Equal(OfficeStart.Starters().Count, actions.Count);
        Assert.All(actions, a => Assert.Equal("/Office?handler=New", a));
        Assert.Contains("href=\"/Drive/drive\"", html, StringComparison.Ordinal);
        Assert.Contains("Neu beginnen", html, StringComparison.Ordinal);

        // the recent files open in their editors; the filter "Alle" is on
        Assert.Contains("href=\"/Office/Open?file=f1\"", html, StringComparison.Ordinal);
        Assert.Contains("mo-home__file mo-home--sheets", html, StringComparison.Ordinal);
        Assert.Matches("class=\"mat-tab is-active\" aria-current=\"page\" href=\"/Office\"", html);

        // a filter and a search: the list asks for them; the filter keeps the search
        var filtered = WebUtility.HtmlDecode(await client.GetStringAsync("/Office?kind=table&q=Zahl"));
        Assert.Equal(["xlsx", "csv", "tsv"], files.LastExtensions);
        Assert.Equal("Zahl", files.LastSearch);
        Assert.Contains("Gefundene Dateien", filtered, StringComparison.Ordinal);
        Assert.Contains("href=\"/Office?kind=presentation&q=Zahl\"", filtered, StringComparison.Ordinal);
        Assert.Contains("name=\"kind\" value=\"table\"", filtered, StringComparison.Ordinal);

        // a card: the file is made and its editor opens
        var token = Regex.Match(html, "name=\"__RequestVerificationToken\" type=\"hidden\" value=\"([^\"]+)\"").Groups[1].Value;
        var cookie = string.Join("; ", page.Headers.GetValues("Set-Cookie").Select(c => c.Split(';')[0]));
        using var post = new HttpRequestMessage(HttpMethod.Post, "/Office?handler=New")
        {
            Content = new FormUrlEncodedContent([new("kind", "presentation"), new("template", "blank"), new("__RequestVerificationToken", token)]),
            Headers = { { "Cookie", cookie } },
        };
        var made = await client.SendAsync(post);
        Assert.Equal(HttpStatusCode.Redirect, made.StatusCode);
        Assert.Equal("/Office/Open?file=new1", made.Headers.Location!.OriginalString);
        Assert.Equal("Leere Präsentation.pptx", files.Created.Single().Name);

        // without the token nothing is made
        using var forged = new HttpRequestMessage(HttpMethod.Post, "/Office?handler=New") { Content = new FormUrlEncodedContent([new("kind", "text"), new("template", "blank")]) };
        Assert.Equal(HttpStatusCode.BadRequest, (await client.SendAsync(forged)).StatusCode);
        Assert.Single(files.Created);
    }

    [Fact]
    public async Task A_person_without_office_files_or_a_host_without_a_place_gets_a_friendly_page()
    {
        var files = new StartFiles { Entries = [], Place = null };
        await using var app = await StartAsync(files);
        var html = WebUtility.HtmlDecode(await app.GetTestClient().GetStringAsync("/Office"));
        Assert.Empty(FormActions(html));
        Assert.Contains("Noch keine Office-Dateien", html, StringComparison.Ordinal);
        Assert.Contains("Öffne eine Word-, Excel- oder PowerPoint-Datei", html, StringComparison.Ordinal);

        var none = WebUtility.HtmlDecode(await app.GetTestClient().GetStringAsync("/Office?q=xyz"));
        Assert.Contains("Nichts gefunden", none, StringComparison.Ordinal);
    }

    [Fact]
    public async Task The_menu_speaks_the_language_of_the_host_wherever_the_host_draws_it()
    {
        await using var app = await StartAsync(new StartFiles());
        using var scope = app.Services.CreateScope();
        using var english = Culture("en");

        // MatCloud draws the menu in its own layout, on every page: apart from the page of /Office, which sets the language for itself
        var http = new DefaultHttpContext { RequestServices = scope.ServiceProvider };
        http.Request.Path = "/Office";
        http.Request.QueryString = new QueryString("?kind=database");
        var action = new ActionContext(http, new RouteData(), new ActionDescriptor());
        var view = scope.ServiceProvider.GetRequiredService<ICompositeViewEngine>().GetView(null, "/Pages/Shared/_OfficeMenu.cshtml", false).View!;
        await using var html = new StringWriter();
        await view.RenderAsync(new ViewContext(action, view, new ViewDataDictionary<bool>(new EmptyModelMetadataProvider(), new ModelStateDictionary()) { Model = true },
            new TempDataDictionary(http, scope.ServiceProvider.GetRequiredService<ITempDataProvider>()), html, new HtmlHelperOptions()));

        var names = Regex.Matches(WebUtility.HtmlDecode(html.ToString()), "<span>([^<]+)</span>").Select(m => m.Groups[1].Value);
        Assert.Equal(["Übersicht", "Texte", "Tabellen", "Präsentationen", "Datenbanken"], names);
        Assert.Equal("en-GB", CultureInfo.CurrentUICulture.Name);   // the rest of the host's page keeps its own
    }

    [Fact]
    public async Task Without_a_host_that_hands_over_files_the_page_is_not_there()
    {
        await using var app = await StartAsync(null);
        Assert.Equal(HttpStatusCode.NotFound, (await app.GetTestClient().GetAsync("/Office")).StatusCode);
    }

    [GeneratedRegex("<form method=\"post\"[^>]*action=\"([^\"]*)\"")]
    private static partial Regex FormAction();

    private static List<string> FormActions(string html) => [.. FormAction().Matches(html).Select(m => WebUtility.HtmlDecode(m.Groups[1].Value))];

    private static IDisposable Culture(string language)
    {
        var before = CultureInfo.CurrentUICulture;
        var culture = CultureInfo.GetCultureInfo(language == "de" ? "de-DE" : "en-GB");
        CultureInfo.CurrentUICulture = culture;
        var beforeCulture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = culture;
        return new Restore(() =>
        {
            CultureInfo.CurrentUICulture = before;
            CultureInfo.CurrentCulture = beforeCulture;
        });
    }

    private sealed class Restore(Action restore) : IDisposable
    {
        public void Dispose() => restore();
    }

    private static async Task<WebApplication> StartAsync(IOfficeFiles? files)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions { EnvironmentName = "Development" });
        builder.WebHost.UseTestServer();
        builder.Services.AddRazorPages().AddApplicationPart(typeof(OfficeWeb).Assembly);
        builder.Services.AddAntiforgery();
        builder.Services.AddOfficeWeb();
        builder.Services.AddSingleton<IOfficeShell>(new Shell());
        if (files is not null)
        {
            builder.Services.AddSingleton(files);
        }

        var app = builder.Build();
        app.UseRouting();
        app.UseAntiforgery();
        app.MapRazorPages();
        await app.StartAsync();
        return app;
    }

    private sealed class Shell : IOfficeShell
    {
        public Task<OfficeViewer?> ViewerAsync(CancellationToken ct = default) => Task.FromResult<OfficeViewer?>(new OfficeViewer("Anna", "/"));

        public string PageLayout => string.Empty;

        public string? Language => "de";
    }

    /// <summary>A host with a place for new files and three office files and a picture of the person.</summary>
    private sealed class StartFiles : IOfficeFiles
    {
        public OfficePlace? Place { get; set; } = new("Meine Ablage", "/Drive/drive");

        public IReadOnlyList<OfficeEntry> Entries { get; set; } =
        [
            new("Bericht.docx", 1200, Now.AddMinutes(-3), "/Office/Open?file=f1", "Meine Ablage"),
            new("Zahlen.xlsx", 800, Now.AddHours(-5), "/Office/Open?file=f2", "Team › Finanzen"),
            new("Bild.png", 50, Now.AddHours(-6), "/Drive/x"),
            new("Vortrag.pptx", 9000, Now.AddDays(-3), "/Office/Open?file=f3"),
        ];

        public List<(string Name, byte[] Bytes)> Created { get; } = [];

        public IReadOnlyList<string>? LastExtensions { get; private set; }

        public string? LastSearch { get; private set; }

        public int LastLimit { get; private set; }

        public Task<IReadOnlyList<OfficeEntry>> ListAsync(IReadOnlyList<string> extensions, string? search, int limit, CancellationToken ct)
        {
            (LastExtensions, LastSearch, LastLimit) = (extensions, search, limit);
            return Task.FromResult(Entries);
        }

        public Task<OfficePlace?> HomeAsync(CancellationToken ct) => Task.FromResult(Place);

        public Task<OfficeSave> CreateAsync(string name, Stream content, CancellationToken ct)
        {
            if (Place is null)
            {
                return Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));
            }

            var bytes = new MemoryStream();
            content.CopyTo(bytes);
            Created.Add((name, bytes.ToArray()));
            return Task.FromResult(new OfficeSave(OfficeSaveStatus.Saved, new OfficeFile(name, bytes.Length, true, "/Drive/drive", "Meine Ablage", "\"1\""),
                OpenUrl: "/Office/Open?file=new" + Created.Count));
        }

        public Task<OfficeFile?> FindAsync(string token, CancellationToken ct) => Task.FromResult<OfficeFile?>(null);

        public Task<Stream?> OpenReadAsync(string token, CancellationToken ct) => Task.FromResult<Stream?>(null);

        public Task<OfficeSave> SaveAsync(string token, Stream content, string? ifMatch, CancellationToken ct) => Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));

        public Task<OfficeSave> SaveCopyAsync(string token, string name, Stream content, CancellationToken ct) => Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));
    }
}
