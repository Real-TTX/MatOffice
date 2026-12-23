using System.Text.Json.Nodes;
using MatOffice.Data;
using MatOffice.Hosting;
using MatOffice.Localization;
using MatOffice.Services;
using MatOffice.Services.Formats;

namespace MatOffice.Office;

/// <summary>A host's file opened in an editor: what the editor reads.</summary>
/// <param name="Losses">The text keys of what the file holds that the editor cannot write back (<see cref="OfficeFidelity"/>): then it opens to read only.</param>
public sealed record OfficeFileContent(DocumentKind Kind, string Name, string FileName, string Format, string Content, OfficeFile File, IReadOnlyList<string> Losses)
{
    /// <summary>The editor may save it in place: the person may write, the format can be written and nothing would be lost.</summary>
    public bool CanEdit => File.CanWrite && Losses.Count == 0 && OfficeFiles.CanWriteFormat(Kind, Format);
}

/// <summary>A file to download (export in another format).</summary>
public sealed record OfficeDownload(byte[] Bytes, string FileName, string MimeType);

/// <summary>
/// The business layer of a host's file in the editors (<c>/Office/Open</c>, <c>/live/office/files/{token}</c>), MatCloud docs/OFFICE-IN-MATCLOUD.md: the file is
/// read through <see cref="IOfficeFiles"/> and converted into the content of its kind by <see cref="Kinds"/>; a save converts the content back and writes a new
/// version only while the file is still the version the editor started from (If-Match). The working copy is the editor's (and, while the network is gone, the
/// browser's): every save goes to the host, which keeps the saves of a few minutes as one version. A file the editor cannot write back without loss opens to
/// read; "edit a copy" writes what the editor shows into a new file next to it.
/// </summary>
public static class OfficeFiles
{
    /// <summary>The largest file the editors open.</summary>
    public const long MaxFileBytes = 100L * 1024 * 1024;

    /// <summary>The kind and format of a file name, or null when no editor opens it.</summary>
    public static (IKindHandler Handler, FileFormat Format)? KindOf(string fileName) => Kinds.ForExtension(Path.GetExtension(fileName));

    /// <summary>Whether an editor of the kind writes files of the format (the one it was opened in).</summary>
    public static bool IsIntoFile(string fileName) => KindOf(fileName) is { Format.IntoFile: true };

    public static bool CanWriteFormat(DocumentKind kind, string format) => Kinds.ExportFormats(Kinds.Of(kind)).Any(f => f.Extension == format);

    /// <summary>
    /// The file of a token, read and converted for its editor; Denied for a token that is not the person's, Fail for a file no editor can read. An empty file (just
    /// made in the Drive with "Neu") opens as a blank one of its kind and is written at once, so it is a real file of its type from the start.
    /// </summary>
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

        using var buffer = new MemoryStream();
        await using (var stream = await files.OpenReadAsync(token, ct))
        {
            if (stream is null)
            {
                return Outcome<OfficeFileContent>.Denied();
            }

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
        }

        var ext = Kinds.NormalizeExtension(Path.GetExtension(file.Name));
        var handler = kind.Handler;
        var name = Path.GetFileNameWithoutExtension(file.Name);
        if (buffer.Length == 0)
        {
            var blank = handler.Normalize(handler.Create("blank", Languages.Current));
            if (!blank.Ok)
            {
                return Outcome<OfficeFileContent>.Fail(blank.Error!);
            }

            if (file.CanWrite && CanWriteFormat(handler.Kind, ext))
            {
                var made = Kinds.Write(handler, blank.Json!, ext, name);
                using var bytes = new MemoryStream(made);
                if (await files.SaveAsync(token, bytes, file.Version, ct) is { Status: OfficeSaveStatus.Saved, File: { } written })
                {
                    file = written;
                    if (Kinds.IsIntoFile(handler, ext))
                    {
                        blank = Kinds.Read(handler, new MemoryStream(made), ext, forSaving: true);
                    }
                }
            }

            return Outcome<OfficeFileContent>.Success(new OfficeFileContent(handler.Kind, name, file.Name, ext, blank.Json!, file, []));
        }

        buffer.Position = 0;
        var losses = file.CanWrite ? OfficeFidelity.Losses(ext, buffer) : [];
        buffer.Position = 0;
        var check = Kinds.Read(handler, buffer, ext, forSaving: true);
        return check.Ok
            ? Outcome<OfficeFileContent>.Success(new OfficeFileContent(handler.Kind, name, file.Name, ext, check.Json!, file, losses))
            : Outcome<OfficeFileContent>.Fail(check.Error!);
    }

    /// <summary>
    /// Saves what the editor holds as a new version of the file, only while it is still <paramref name="version"/> (the version the editor started from or saved
    /// last); <paramref name="overwrite"/> saves over whatever is there now (the person chose it after a conflict). The content is checked like every content of
    /// MatOffice (<see cref="IKindHandler.Normalize"/>).
    /// </summary>
    public static async Task<OfficeSave> SaveAsync(IOfficeFiles files, string token, string? version, string content, bool overwrite, CancellationToken ct = default)
    {
        if (await files.FindAsync(token, ct) is not { } file || KindOf(file.Name) is not { } kind)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var ext = Kinds.NormalizeExtension(Path.GetExtension(file.Name));
        if (!file.CanWrite || !CanWriteFormat(kind.Handler.Kind, ext))
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: Text.T("Office.Files.ReadOnly"));
        }

        if (Kinds.IsIntoFile(kind.Handler, ext))
        {
            return await SaveIntoAsync(files, token, file, kind.Handler, ext, version, content, overwrite, ct);
        }

        if (Write(kind.Handler, content, ext, Path.GetFileNameWithoutExtension(file.Name)) is not { } bytes)
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: Text.T("Office.Files.Invalid"));
        }

        using var stream = new MemoryStream(bytes);
        var saved = await files.SaveAsync(token, stream, overwrite ? null : version ?? file.Version, ct);
        return saved.Status == OfficeSaveStatus.Changed ? saved with { Error = Text.T("Office.Files.Changed") } : saved;
    }

    /// <summary>
    /// Saves into a file that holds more than the editor shows (an Access file): the version the editor started from is read and only what differs is changed.
    /// Another version has other rows, so it cannot be overwritten: the person keeps their state as a copy or takes the new one.
    /// </summary>
    private static async Task<OfficeSave> SaveIntoAsync(IOfficeFiles files, string token, OfficeFile file, IKindHandler handler, string extension, string? version, string content,
        bool overwrite, CancellationToken ct)
    {
        if (version is not null && version != file.Version)
        {
            return overwrite
                ? new OfficeSave(OfficeSaveStatus.Failed, Error: Text.T("Office.Files.NoOverwrite"))
                : new OfficeSave(OfficeSaveStatus.Changed, file, Error: Text.T("Office.Files.Changed"));
        }

        using var original = new MemoryStream();
        await using (var stream = await files.OpenReadAsync(token, ct))
        {
            if (stream is null)
            {
                return new OfficeSave(OfficeSaveStatus.Missing);
            }

            await stream.CopyToAsync(original, ct);
        }

        var check = handler.Normalize(content);
        if (!check.Ok)
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: check.Error);
        }

        (byte[] File, JsonObject Source)? result;
        try
        {
            result = handler.WriteInto(original.ToArray(), check.Json!, extension);
        }
        catch (Services.Formats.FormatException ex)
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: ex.Message);
        }

        if (result is not { } changed)
        {
            return new OfficeSave(OfficeSaveStatus.Saved, file);
        }

        using var bytes = new MemoryStream(changed.File);
        var saved = await files.SaveAsync(token, bytes, file.Version, ct);
        return saved.Status switch
        {
            OfficeSaveStatus.Saved => saved with { Source = changed.Source },
            OfficeSaveStatus.Changed => saved with { Error = Text.T("Office.Files.Changed") },
            _ => saved,
        };
    }

    /// <summary>
    /// A copy next to the file ("Bericht (Kopie).docx"), with what the editor holds (<paramref name="content"/>) or, without it, with the file as the editor reads it
    /// ("edit a copy" of a file that would lose something). Answers the address that opens the copy.
    /// </summary>
    public static async Task<OfficeSave> CopyAsync(IOfficeFiles files, string token, string? content, CancellationToken ct = default)
    {
        if (await files.FindAsync(token, ct) is { } source && KindOf(source.Name) is { } from && Kinds.IsIntoFile(from.Handler, Path.GetExtension(source.Name)))
        {
            return await CopyOfFileAsync(files, token, source, from.Handler, content, ct);
        }

        if (content is null)
        {
            var opened = await OpenAsync(files, token, ct);
            if (!opened.Ok)
            {
                return opened.NotAllowed ? new OfficeSave(OfficeSaveStatus.Missing) : new OfficeSave(OfficeSaveStatus.Failed, Error: opened.Error);
            }

            content = opened.Value!.Content;
        }

        if (await files.FindAsync(token, ct) is not { } file || KindOf(file.Name) is not { } kind)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var ext = Kinds.NormalizeExtension(Path.GetExtension(file.Name));
        if (!CanWriteFormat(kind.Handler.Kind, ext))
        {
            ext = kind.Handler.NewFileExtension;
        }

        var name = Text.T("Office.Files.CopyName", Path.GetFileNameWithoutExtension(file.Name));
        if (Write(kind.Handler, content, ext, name) is not { } bytes)
        {
            return new OfficeSave(OfficeSaveStatus.Failed, Error: Text.T("Office.Files.Invalid"));
        }

        using var stream = new MemoryStream(bytes);
        return await files.SaveCopyAsync(token, SafeFileName(name) + ext, stream, ct);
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
            byte[] bytes;
            if (Kinds.IsIntoFile(handler, data.Format) && await BytesAsync(files, token, ct) is { } original)
            {
                // from the file itself: an Access file as it is, another format without the marks of the file
                bytes = Kinds.IsIntoFile(handler, ext)
                    ? handler.SaveAs(original, null, ext).File
                    : Kinds.Write(handler, Kinds.Read(handler, new MemoryStream(original), data.Format).Json ?? data.Content, ext, data.Name);
            }
            else
            {
                bytes = Kinds.Write(handler, data.Content, ext, data.Name);
            }

            return Outcome<OfficeDownload>.Success(new OfficeDownload(bytes, SafeFileName(data.Name) + ext, Kinds.MimeOf(handler, ext)));
        }
        catch (Services.Formats.FormatException ex)
        {
            return Outcome<OfficeDownload>.Fail(ex.Message);
        }
    }

    /// <summary>
    /// What the editor reads (the same shape as a host session of <c>office.edit</c>: mode "host"). <c>version</c> is the host's ETag the next save names;
    /// <c>copyToEdit</c> offers "edit a copy" for a file that would lose something (<c>lastError</c> says what).
    /// </summary>
    public static JsonObject EditorJson(OfficeFileContent data, string api, string? userName)
    {
        var handler = Kinds.Of(data.Kind);
        var formats = new JsonArray();
        // an Access file is downloaded as it is; as the other Access format it would lose its forms without a word
        foreach (var f in Kinds.ExportFormats(handler).Where(f => !f.IntoFile || !Kinds.IsIntoFile(handler, data.Format) || f.Extension == Kinds.NormalizeExtension(data.Format)))
        {
            formats.Add(new JsonObject { ["ext"] = f.Extension, ["label"] = f.Label, ["mime"] = f.MimeType });
        }

        string? notice = null;
        if (data.Losses.Count > 0)
        {
            notice = Text.T("Office.Files.Lossy", string.Join(", ", data.Losses.Select(k => Text.T(k))));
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
            ["version"] = data.File.Version,
            ["role"] = data.CanEdit ? "editor" : "viewer",
            ["canEdit"] = data.CanEdit,
            ["canCopy"] = data.File.CanWrite,
            ["copyToEdit"] = data.File.CanWrite && !data.CanEdit,
            ["signedIn"] = false,
            ["host"] = data.File.Place,
            ["returnUrl"] = data.File.BackUrl,
            ["lastError"] = notice,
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

    /// <summary>The content checked and written in the format, or null when it is not a content of the kind or cannot be written.</summary>
    /// <summary>
    /// A copy of a file that holds more than the editor shows (an Access file): made from the file itself, so nothing is missing. When the content belongs to
    /// another version of it (a conflict), the copy is a new file with what the editor has, and the answer says what it lacks.
    /// </summary>
    private static async Task<OfficeSave> CopyOfFileAsync(IOfficeFiles files, string token, OfficeFile file, IKindHandler handler, string? content, CancellationToken ct)
    {
        if (await BytesAsync(files, token, ct) is not { } original)
        {
            return new OfficeSave(OfficeSaveStatus.Missing);
        }

        var ext = Kinds.NormalizeExtension(Path.GetExtension(file.Name));
        var name = Text.T("Office.Files.CopyName", Path.GetFileNameWithoutExtension(file.Name));
        if (content is not null)
        {
            var check = handler.Normalize(content);
            if (!check.Ok)
            {
                return new OfficeSave(OfficeSaveStatus.Failed, Error: check.Error);
            }

            content = check.Json!;
        }

        byte[] bytes;
        bool complete;
        try
        {
            (bytes, complete) = handler.SaveAs(original, content, ext);
        }
        catch (Services.Formats.FormatException ex)
        {
            if (content is null)
            {
                return new OfficeSave(OfficeSaveStatus.Failed, Error: ex.Message);
            }

            try
            {
                (bytes, complete) = (Kinds.Write(handler, content, ext, name), false);
            }
            catch (Services.Formats.FormatException again)
            {
                return new OfficeSave(OfficeSaveStatus.Failed, Error: again.Message);
            }
        }

        using var stream = new MemoryStream(bytes);
        var saved = await files.SaveCopyAsync(token, SafeFileName(name) + ext, stream, ct);
        return complete || saved.Status != OfficeSaveStatus.Saved ? saved : saved with { Notice = Text.T("Office.Files.CopyLess") };
    }

    private static async Task<byte[]?> BytesAsync(IOfficeFiles files, string token, CancellationToken ct)
    {
        await using var stream = await files.OpenReadAsync(token, ct);
        if (stream is null)
        {
            return null;
        }

        using var buffer = new MemoryStream();
        await stream.CopyToAsync(buffer, ct);
        return buffer.ToArray();
    }

    private static byte[]? Write(IKindHandler handler, string content, string extension, string name)
    {
        var check = handler.Normalize(content);
        if (!check.Ok)
        {
            return null;
        }

        try
        {
            return Kinds.Write(handler, check.Json!, extension, name);
        }
        catch (Services.Formats.FormatException)
        {
            return null;
        }
    }
}
