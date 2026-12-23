using System.Globalization;
using System.Text.Json;
using Microsoft.AspNetCore.Antiforgery;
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

    /// <summary>The look of the start page (<c>/Office</c>): the host links it in the head of the module's pages.</summary>
    public const string HomeStylesheet = "/_content/MatOffice.Web/css/office-home.css";

    /// <summary>The services MatOffice.Web needs in a host that does not register them itself (the sprites). The host adds <see cref="IOfficeShell"/> and <see cref="IOfficeFiles"/>.</summary>
    public static IServiceCollection AddOfficeWeb(this IServiceCollection services)
    {
        services.AddSingleton<Assets>();
        return services;
    }

    /// <summary>
    /// The routes the editor of a file talks to: read (GET), save (PUT: 412 when the file was changed in between, with the choice of a copy or overwriting), a copy
    /// next to it (POST /copy), the revision (always 1: the editor polls nothing of a host's file), "download as" (GET /export?format=) and close (POST). The host
    /// guards the group (signed in); the token decides the rest (<see cref="IOfficeFiles"/>); a change needs the anti-forgery token of the page.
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

        group.MapPut(string.Empty, async (string token, SaveBody body, HttpContext http, IOfficeFiles files, IOfficeShell shell) =>
        {
            UseLanguage(shell);
            var content = body.Content.ValueKind == JsonValueKind.Undefined ? string.Empty : body.Content.GetRawText();
            var saved = await OfficeFiles.SaveAsync(files, token, body.Version, content, body.Overwrite, http.RequestAborted);
            return saved.Status switch
            {
                OfficeSaveStatus.Saved => Results.Json(new { revision = 1, version = saved.File?.Version, savedAt = DateTime.UtcNow, source = saved.Source }),
                OfficeSaveStatus.Changed => Results.Json(new { revision = 1, error = saved.Error, hostChanged = true, canCopy = true, canOverwrite = saved.File is { CanWrite: true } changed && !OfficeFiles.IsIntoFile(changed.Name) },
                    statusCode: StatusCodes.Status412PreconditionFailed),
                OfficeSaveStatus.Failed => Results.Json(new { error = saved.Error }, statusCode: StatusCodes.Status422UnprocessableEntity),
                _ => Results.Json(new { error = Text.T("Office.Files.Gone") }, statusCode: StatusCodes.Status404NotFound),
            };
        }).AddEndpointFilter(Antiforgery);

        group.MapPost("/copy", async (string token, CopyBody? body, HttpContext http, IOfficeFiles files, IOfficeShell shell) =>
        {
            UseLanguage(shell);
            var content = body is null || body.Content.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null ? null : body.Content.GetRawText();
            var copy = await OfficeFiles.CopyAsync(files, token, content, http.RequestAborted);
            return copy.Status == OfficeSaveStatus.Saved && copy.OpenUrl is { } url
                ? Results.Json(new { openUrl = url, name = copy.File?.Name, notice = copy.Notice })
                : copy.Status == OfficeSaveStatus.Missing ? Results.Json(new { error = Text.T("Office.Files.Gone") }, statusCode: StatusCodes.Status404NotFound)
                : Results.Json(new { error = copy.Error ?? Text.T("Office.Files.Invalid") }, statusCode: StatusCodes.Status422UnprocessableEntity);
        }).AddEndpointFilter(Antiforgery);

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

        // nothing is kept here (every save went to the host): closing is just the way back
        group.MapPost("/close", () => Results.NoContent());
        return group;
    }

    /// <summary>What the editor saves: the content, the version it started from, and whether to overwrite a newer one (the person's choice).</summary>
    public sealed record SaveBody(long Revision, string? Version, JsonElement Content, bool Overwrite = false);

    /// <summary>A copy: with what the editor holds, or (no content) the file as the editor reads it.</summary>
    public sealed record CopyBody(JsonElement Content);

    /// <summary>The anti-forgery token of the page (header <c>RequestVerificationToken</c>) for every change.</summary>
    private static async ValueTask<object?> Antiforgery(EndpointFilterInvocationContext context, EndpointFilterDelegate next)
    {
        var antiforgery = context.HttpContext.RequestServices.GetRequiredService<IAntiforgery>();
        try
        {
            await antiforgery.ValidateRequestAsync(context.HttpContext);
        }
        catch (AntiforgeryValidationException)
        {
            return Results.StatusCode(StatusCodes.Status400BadRequest);
        }

        return await next(context);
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
