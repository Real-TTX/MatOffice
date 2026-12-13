namespace MatOffice.Data;

/// <summary>The four apps of the suite. The number is stored; the name is the address (<c>/docs</c>, <c>/sheets</c> ...).</summary>
public enum DocumentKind
{
    /// <summary>Text documents (like Word): MatOffice Docs.</summary>
    Docs = 1,

    /// <summary>Spreadsheets (like Excel): MatOffice Sheets.</summary>
    Sheets = 2,

    /// <summary>Presentations (like PowerPoint): MatOffice Slides.</summary>
    Slides = 3,

    /// <summary>Desktop databases (like Access): MatOffice Base.</summary>
    Base = 4,
}
