using System.Net;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.EntityFrameworkCore;

namespace MatOffice.Tests;

/// <summary>
/// The start page /home and the start pages of the apps (/docs …) are one page with two routes. Their forms must post back to the address they were shown at:
/// with AddPageRoute the route /home made no links, every form on /home had action="" and the post answered 500 (14.12.2026).
/// </summary>
public sealed partial class StartPageTests
{
    [DbFact]
    public async Task The_forms_of_home_and_of_each_app_post_to_their_own_address_and_a_tile_of_home_makes_the_document()
    {
        await using var t = await TestDatabase.CreateAsync();
        var data = Directory.CreateTempSubdirectory("matoffice-tests-");
        try
        {
            await using var factory = new WebApplicationFactory<Program>().WithWebHostBuilder(b => b
                .UseEnvironment("Testing")
                .UseSetting("ConnectionStrings:Default", t.Db.Database.GetConnectionString())
                .UseSetting("DataDirectory", data.FullName));
            var client = factory.CreateClient(new WebApplicationFactoryClientOptions { AllowAutoRedirect = false });

            // the first account of a fresh instance
            var register = await client.GetStringAsync("/Account/Register");
            var signedUp = await client.PostAsync("/Account/Register", Form(register, ("DisplayName", "Admin"), ("Email", "admin@example.com"), ("Password", "Start12345")));
            Assert.Equal(HttpStatusCode.Redirect, signedUp.StatusCode);

            // the start row of /home: the blank document of each app, posted to /home
            var home = await client.GetStringAsync("/home");
            Assert.Equal(4, StarterActions(home).Count);
            Assert.All(StarterActions(home), a => Assert.Equal("/home?handler=Create", a));

            // the start row of an app stays at its address
            Assert.All(StarterActions(await client.GetStringAsync("/slides")), a => Assert.Equal("/slides?handler=Create", a));

            // each tile of /home makes its document and opens its editor
            foreach (var kind in new[] { "docs", "sheets", "slides", "base" })
            {
                var created = await client.PostAsync("/home?handler=Create", Form(home, ("kind", kind), ("template", "blank")));
                Assert.Equal(HttpStatusCode.Redirect, created.StatusCode);
                Assert.Matches($"^/{kind}/\\d+$", created.Headers.Location?.OriginalString);
            }

            // the forms of a document's tile too (star, copy …)
            home = await client.GetStringAsync("/home");
            Assert.Contains("action=\"/home?handler=Star\"", home, StringComparison.Ordinal);
            Assert.DoesNotContain("action=\"\"", home, StringComparison.Ordinal);
            Assert.Contains("action=\"/docs?handler=Star\"", await client.GetStringAsync("/docs"), StringComparison.Ordinal);
        }
        finally
        {
            data.Delete(recursive: true);
        }
    }

    private static List<string> StarterActions(string html)
        => StarterForm().Matches(html).Select(m => WebUtility.HtmlDecode(m.Groups[1].Value)).ToList();

    private static FormUrlEncodedContent Form(string page, params (string Name, string Value)[] fields)
    {
        var token = Token().Match(page);
        Assert.True(token.Success, "the page has no anti-forgery token");
        return new FormUrlEncodedContent(fields.Select(f => KeyValuePair.Create(f.Name, f.Value)).Append(KeyValuePair.Create("__RequestVerificationToken", token.Groups[1].Value)));
    }

    [GeneratedRegex("<form method=\"post\" class=\"mo-starter\" action=\"([^\"]*)\"")]
    private static partial Regex StarterForm();

    [GeneratedRegex("name=\"__RequestVerificationToken\" type=\"hidden\" value=\"([^\"]+)\"")]
    private static partial Regex Token();
}
