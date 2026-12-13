using System.Globalization;
using MatOffice.Hosting;
using MatOffice.Localization;
using MatOffice.Services;

namespace MatOffice.Office;

/// <summary>
/// The entry of MatOffice.Web for a host that hands over its files (MatCloud through its adapter): the services, the routes of the editor
/// (<c>/live/office/files/{token}</c>) and the facts the adapter tells MatCloud. The pages are <c>/Office</c> (start) and <c>/Office/Open?file=</c> (an editor).
/// </summary>
public static class OfficeWeb
{
    /// <summary>The address of the pages.</summary>
    public const string Home = "/Office";

    /// <summary>The page that opens a file (<c>?file=</c> the host's token).</summary>
    public const string OpenPath = "/Office/Open";

    /// <summary>Where the editor reads a file (plus the token).</summary>
    public const string FilesApi = "/live/office/files";

    /// <summary>The services MatOffice.Web needs in a host that does not register them itself (the sprites). The host adds <see cref="IOfficeShell"/> and <see cref="IOfficeFiles"/>.</summary>
    public static IServiceCollection AddOfficeWeb(this IServiceCollection services)
    {
        services.AddSingleton<Assets>();
        return services;
    }

    /// <summary>
    /// The routes the editor of a file talks to: read (GET), the revision (always 1 while it only reads), "download as" (GET /export?format=) and close (POST).
    /// The host guards the group (signed in); the token decides the rest (<see cref="IOfficeFiles"/>).
    /// </summary>
    public static RouteGroupBuilder MapOfficeFileRoutes(this IEndpointRouteBuilder routes)
    {
        var group = routes.MapGroup(FilesApi + "/{token}");

        group.MapGet(string.Empty, async (string token, HttpContext http, IOfficeFiles files, IOfficeShell shell) =>
        {
            UseLanguage(shell);
            http.Response.Headers.CacheControl = "no-store";
            var opened = await OfficeFiles.OpenAsync(files, token, http.RequestAborted);
            if (opened.NotAllowed)
            {
                return Results.Json(new { error = Text.T("Office.Files.Gone") }, statusCode: StatusCodes.Status404NotFound);
            }

            return opened.Ok
                ? Results.Text(OfficeFiles.EditorJson(opened.Value!, $"{FilesApi}/{Uri.EscapeDataString(token)}", (await shell.ViewerAsync(http.RequestAborted))?.DisplayName).ToJsonString(), "application/json")
                : Results.Json(new { error = opened.Error }, statusCode: StatusCodes.Status422UnprocessableEntity);
        });

        group.MapGet("/revision", (HttpContext http) =>
        {
            http.Response.Headers.CacheControl = "no-store";
            return Results.Json(new { revision = 1, by = (string?)null });
        });

        group.MapGet("/export", async (string token, string? format, HttpContext http, IOfficeFiles files, IOfficeShell shell) =>
        {
            UseLanguage(shell);
            var download = await OfficeFiles.ExportAsync(files, token, format ?? string.Empty, http.RequestAborted);
            return download.NotAllowed ? Results.NotFound()
                : download.Ok ? Results.File(download.Value!.Bytes, download.Value.MimeType, download.Value.FileName)
                : Results.Json(new { error = download.Error }, statusCode: StatusCodes.Status422UnprocessableEntity);
        });

        // nothing is kept for a file that is only read: closing is just the way back
        group.MapPost("/close", () => Results.NoContent());
        return group;
    }

    /// <summary>The language the host asks for (<see cref="IOfficeShell.Language"/>) for the texts of this request.</summary>
    public static void UseLanguage(IOfficeShell shell)
    {
        if (shell.Language is { } code && Languages.IsSupported(code))
        {
            CultureInfo.CurrentUICulture = Languages.UiCulture(code);
        }
    }
}
