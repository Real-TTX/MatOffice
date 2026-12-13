using System.Text.Json.Nodes;
using MatOffice.Data;
using MatOffice.Hosting;
using MatOffice.Localization;
using MatOffice.Services;
using MatOffice.Services.Formats;

namespace MatOffice.Office;

/// <summary>A host's file opened in an editor: what the editor reads.</summary>
public sealed record OfficeFileContent(DocumentKind Kind, string Name, string FileName, string Format, string Content, OfficeFile File);

/// <summary>A file to download (export in another format).</summary>
public sealed record OfficeDownload(byte[] Bytes, string FileName, string MimeType);

/// <summary>
/// The business layer of a host's file in the editors (<c>/Office/Open</c>, <c>/live/office/files/{token}</c>): read through <see cref="IOfficeFiles"/>, converted
/// into the content of its kind by <see cref="Kinds"/>. Phase 2 of docs/OFFICE-IN-MATCLOUD.md (MatCloud): every file opens to read; nothing is written back.
/// </summary>
public static class OfficeFiles
{
    /// <summary>The largest file the editors open.</summary>
    public const long MaxFileBytes = 100L * 1024 * 1024;

    /// <summary>The kind and format of a file name, or null when no editor opens it.</summary>
    public static (IKindHandler Handler, FileFormat Format)? KindOf(string fileName) => Kinds.ForExtension(Path.GetExtension(fileName));

    /// <summary>The file of a token, read and converted for its editor; Missing for a token that is not the person's, Fail for a file no editor can read.</summary>
    public static async Task<Outcome<OfficeFileContent>> OpenAsync(IOfficeFiles files, string token, CancellationToken ct = default)
    {
        if (await files.FindAsync(token, ct) is not { } file)
        {
            return Outcome<OfficeFileContent>.Denied();
        }

        if (KindOf(file.Name) is not { } kind)
        {
            return Outcome<OfficeFileContent>.Fail(Text.T("Office.Files.Unknown", Path.GetExtension(file.Name)));
        }

        if (file.Size > MaxFileBytes)
        {
            return Outcome<OfficeFileContent>.Fail(Text.T("Host.TooLarge"));
        }

        await using var stream = await files.OpenReadAsync(token, ct);
        if (stream is null)
        {
            return Outcome<OfficeFileContent>.Denied();
        }

        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        int read;
        while ((read = await stream.ReadAsync(chunk, ct)) > 0)
        {
            if (buffer.Length + read > MaxFileBytes)
            {
                return Outcome<OfficeFileContent>.Fail(Text.T("Host.TooLarge"));
            }

            buffer.Write(chunk, 0, read);
        }

        buffer.Position = 0;
        var ext = Kinds.NormalizeExtension(Path.GetExtension(file.Name));
        var handler = kind.Handler;

        // an empty file (just made somewhere else) opens as a blank one of its kind
        var check = buffer.Length == 0 ? handler.Normalize(handler.Create("blank", Languages.Current)) : Kinds.Read(handler, buffer, ext);
        return check.Ok
            ? Outcome<OfficeFileContent>.Success(new OfficeFileContent(handler.Kind, Path.GetFileNameWithoutExtension(file.Name), file.Name, ext, check.Json!, file))
            : Outcome<OfficeFileContent>.Fail(check.Error!);
    }

    /// <summary>The file in another format of its kind ("Herunterladen als …").</summary>
    public static async Task<Outcome<OfficeDownload>> ExportAsync(IOfficeFiles files, string token, string extension, CancellationToken ct = default)
    {
        var opened = await OpenAsync(files, token, ct);
        if (!opened.Ok)
        {
            return opened.NotAllowed ? Outcome<OfficeDownload>.Denied() : Outcome<OfficeDownload>.Fail(opened.Error!);
        }

        var data = opened.Value!;
        var handler = Kinds.Of(data.Kind);
        var ext = Kinds.NormalizeExtension(extension);
        if (!Kinds.ExportFormats(handler).Any(f => f.Extension == ext))
        {
            return Outcome<OfficeDownload>.Fail(Text.T("Office.Files.NoExport", ext));
        }

        try
        {
            var bytes = Kinds.Write(handler, data.Content, ext, data.Name);
            return Outcome<OfficeDownload>.Success(new OfficeDownload(bytes, SafeFileName(data.Name) + ext, Kinds.MimeOf(handler, ext)));
        }
        catch (Services.Formats.FormatException ex)
        {
            return Outcome<OfficeDownload>.Fail(ex.Message);
        }
    }

    /// <summary>What the editor reads (the same shape as a host session of <c>office.edit</c>: mode "host"), for reading only.</summary>
    public static JsonObject EditorJson(OfficeFileContent data, string api, string? userName)
    {
        var handler = Kinds.Of(data.Kind);
        var formats = new JsonArray();
        foreach (var f in Kinds.ExportFormats(handler))
        {
            formats.Add(new JsonObject { ["ext"] = f.Extension, ["label"] = f.Label, ["mime"] = f.MimeType });
        }

        return new JsonObject
        {
            ["mode"] = "host",
            ["id"] = null,
            ["kind"] = handler.Slug,
            ["name"] = data.Name,
            ["fileName"] = data.FileName,
            ["format"] = data.Format,
            ["revision"] = 1,
            ["role"] = "viewer",
            ["canEdit"] = false,
            ["signedIn"] = false,
            ["host"] = data.File.Place,
            ["returnUrl"] = data.File.BackUrl,
            ["lastError"] = null,
            ["api"] = api,
            ["formats"] = formats,
            ["user"] = new JsonObject { ["id"] = null, ["name"] = userName },
            ["content"] = JsonNode.Parse(data.Content),
        };
    }

    /// <summary>A file name without characters that file systems refuse.</summary>
    public static string SafeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars().Concat(['/', '\\', ':', '*', '?', '"', '<', '>', '|']).ToHashSet();
        var clean = new string(name.Select(c => invalid.Contains(c) || char.IsControl(c) ? '_' : c).ToArray()).Trim().TrimEnd('.');
        return clean.Length == 0 ? "document" : clean;
    }
}
