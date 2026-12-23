namespace MatOffice.Hosting;

/// <summary>A file a host hands over to MatOffice's editors, as the host tells it.</summary>
/// <param name="Name">Its name with the extension ("Bericht.docx"); the extension chooses the editor.</param>
/// <param name="Size">Its size in bytes.</param>
/// <param name="CanWrite">Whether the person may save a new version of it.</param>
/// <param name="BackUrl">Where the editor's back button leads (the folder of the file).</param>
/// <param name="Place">Where it is, for people ("Meine Ablage › Berichte"), or null.</param>
/// <param name="Version">The host's ETag of the current content: a save names it (If-Match), so a file changed in between is never overwritten.</param>
public sealed record OfficeFile(string Name, long Size, bool CanWrite, string BackUrl, string? Place = null, string? Version = null);

/// <summary>How a save to the host ended.</summary>
public enum OfficeSaveStatus
{
    /// <summary>Saved: <see cref="OfficeSave.File"/> is the file with its new version.</summary>
    Saved,

    /// <summary>Somebody saved in between (If-Match): <see cref="OfficeSave.File"/> is the file as it is now.</summary>
    Changed,

    /// <summary>Not saved, <see cref="OfficeSave.Error"/> says why (no right, the space is full, too large).</summary>
    Failed,

    /// <summary>The token or the file is gone.</summary>
    Missing,
}

/// <summary>The answer of a save; for a copy also the address that opens it in the editor.</summary>
public sealed record OfficeSave(OfficeSaveStatus Status, OfficeFile? File = null, string? Error = null, string? OpenUrl = null)
{
    /// <summary>A file saved into itself (Access): which part of the file is which part of the content now; the editor passes it back with the next save.</summary>
    public System.Text.Json.Nodes.JsonObject? Source { get; init; }

    /// <summary>What the person should know about the saved file (a copy that could not take everything), in words.</summary>
    public string? Notice { get; init; }
}

/// <summary>
/// The files a host hands over to the editors (<c>/Office/Open?file=…</c>): MatCloud's adapter answers it over the files of other modules (the Drive). The token
/// is the host's own: MatOffice only hands it back. Every answer is for the person of the request; a token that is not theirs answers null. Without a registered
/// <see cref="IOfficeFiles"/> the pages of <c>/Office</c> answer 404 (standalone MatOffice opens a host's files through <c>office.edit</c> instead).
/// </summary>
public interface IOfficeFiles
{
    /// <summary>The file of a token, or null (unknown, expired, not the person's, gone).</summary>
    Task<OfficeFile?> FindAsync(string token, CancellationToken ct);

    /// <summary>Its current content, or null (like <see cref="FindAsync"/>). The caller disposes it.</summary>
    Task<Stream?> OpenReadAsync(string token, CancellationToken ct);

    /// <summary>A new version of the file: only when its version is still <paramref name="ifMatch"/> (null: whatever it is now – "overwrite").</summary>
    Task<OfficeSave> SaveAsync(string token, Stream content, string? ifMatch, CancellationToken ct);

    /// <summary>A new file next to it (a taken name gets a number), with the address that opens the copy in the same editor.</summary>
    Task<OfficeSave> SaveCopyAsync(string token, string name, Stream content, CancellationToken ct);

    /// <summary>
    /// The person's files of these extensions (lower case, no dot), opened or changed last first, or those whose name holds <paramref name="search"/>; at most
    /// <paramref name="limit"/>. The start page of <c>/Office</c>. Empty by default (a host that cannot list).
    /// </summary>
    Task<IReadOnlyList<OfficeEntry>> ListAsync(IReadOnlyList<string> extensions, string? search, int limit, CancellationToken ct)
        => Task.FromResult<IReadOnlyList<OfficeEntry>>([]);

    /// <summary>Where a new file of the person goes ("Meine Ablage"), or null when the host has no such place (then the start page offers no new files).</summary>
    Task<OfficePlace?> HomeAsync(CancellationToken ct) => Task.FromResult<OfficePlace?>(null);

    /// <summary>A new file at <see cref="HomeAsync"/> (a taken name gets a number), with the address that opens it in its editor.</summary>
    Task<OfficeSave> CreateAsync(string name, Stream content, CancellationToken ct) => Task.FromResult(new OfficeSave(OfficeSaveStatus.Missing));
}

/// <summary>A file of the start page (<see cref="IOfficeFiles.ListAsync"/>).</summary>
/// <param name="Name">Its name with the extension.</param>
/// <param name="Size">Its size in bytes.</param>
/// <param name="LastUsed">When the person opened or changed it last.</param>
/// <param name="OpenUrl">The address that opens it in its editor.</param>
/// <param name="Place">Where it is, for people ("Meine Ablage › Berichte"), or null.</param>
public sealed record OfficeEntry(string Name, long Size, DateTimeOffset LastUsed, string OpenUrl, string? Place = null);

/// <summary>Where new files go (<see cref="IOfficeFiles.HomeAsync"/>): its name for people and its page in the browser, or null.</summary>
public sealed record OfficePlace(string Name, string? Url = null);
