using MatOffice.Hosting;

namespace MatOffice.Services;

/// <summary>MatOffice as the host of its own editors (<see cref="IOfficeShell"/>): the person of the session, MatOffice's layout, the language of the request.</summary>
public sealed class MatOfficeShell(CurrentUser me) : IOfficeShell
{
    public OfficeViewer? Viewer => me.Snapshot is { } user ? new OfficeViewer(user.DisplayName, "/home", user.Theme, user.Scheme) : null;

    public string PageLayout => "_Layout";

    // the request's culture (AccountLanguageProvider) stays as it is
    public string? Language => null;
}
