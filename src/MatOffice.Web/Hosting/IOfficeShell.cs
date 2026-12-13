namespace MatOffice.Hosting;

/// <summary>Who looks at an editor, as the frame shows them: their name (the avatar), their light/dark choice and their colour scheme.</summary>
/// <param name="DisplayName">The name of the person.</param>
/// <param name="HomeUrl">Where the avatar leads (their start page), or null for no link.</param>
/// <param name="Theme">"light", "dark" or null (the system's).</param>
/// <param name="Scheme">The colour scheme of MatUi ("standard" …).</param>
public sealed record OfficeViewer(string DisplayName, string? HomeUrl, string? Theme = null, string Scheme = "standard");

/// <summary>
/// The host around MatOffice's pages (MatOffice itself, or MatCloud through its adapter): who is signed in, the layout of its ordinary pages and the language
/// of the texts. The frame of the editors (<c>_LayoutEditor</c>) and the pages of <c>Pages/Office</c> ask only this, never a host's account directly.
/// </summary>
public interface IOfficeShell
{
    /// <summary>The person in this request, or null for nobody (a guest of a link, a host session).</summary>
    Task<OfficeViewer?> ViewerAsync(CancellationToken ct = default);

    /// <summary>The layout of the host for the pages that are not an editor (the start page of <c>/Office</c>).</summary>
    string PageLayout { get; }

    /// <summary>The language of the texts ("de", "en"), or null to keep the culture of the request.</summary>
    string? Language { get; }
}
