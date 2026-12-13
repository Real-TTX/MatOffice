namespace MatOffice.Hosting;

/// <summary>A file a host hands over to MatOffice's editors, as the host tells it.</summary>
/// <param name="Name">Its name with the extension ("Bericht.docx"); the extension chooses the editor.</param>
/// <param name="Size">Its size in bytes.</param>
/// <param name="CanWrite">Whether the person may save a new version (from phase 3 on; phase 2 opens every file to read).</param>
/// <param name="BackUrl">Where the editor's back button leads (the folder of the file).</param>
/// <param name="Place">Where it is, for people ("Meine Dateien › Berichte"), or null.</param>
public sealed record OfficeFile(string Name, long Size, bool CanWrite, string BackUrl, string? Place = null);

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
}
