using System.IO.Compression;
using System.Text.RegularExpressions;
using MatOffice.Services.Formats.Base;

namespace MatOffice.Office;

/// <summary>
/// The guard of a host's file (MatCloud docs/OFFICE-IN-MATCLOUD.md 4.3 "never destroy a file"): what an Office file contains that the editors read but cannot
/// write back – charts, SmartArt, embedded objects, video and audio, macros, pivot tables, links to other workbooks, tracked changes. Such a file opens to read;
/// "edit a copy" makes an editable copy of what the editor shows. Found by the parts of the package (and the marks of tracked changes in a Word document), so a
/// file that has none of them is saved in place.
/// </summary>
public static partial class OfficeFidelity
{
    /// <summary>The text keys (<c>Office.Lossy.*</c>) of what would be lost, in a fixed order; empty when the file can be saved in place.</summary>
    public static IReadOnlyList<string> Losses(string extension, Stream content)
    {
        var ext = extension.TrimStart('.').ToLowerInvariant();
        if (ext == "mdb")
        {
            var header = new byte[32];
            return BaseAccess.IsAccess97(header.AsSpan(0, content.ReadAtLeast(header, header.Length, throwOnEndOfStream: false))) ? ["Office.Lossy.Access97"] : [];
        }

        if (ext is not ("docx" or "xlsx" or "pptx"))
        {
            return [];
        }

        var found = new SortedSet<string>(StringComparer.Ordinal);
        try
        {
            using var zip = new ZipArchive(content, ZipArchiveMode.Read, leaveOpen: true);
            foreach (var entry in zip.Entries)
            {
                var name = entry.FullName.Replace('\\', '/').ToLowerInvariant();
                if (Kind(ext, name) is { } loss)
                {
                    found.Add(loss);
                }

                if (ext == "docx" && name == "word/document.xml" && entry.Length < 64L * 1024 * 1024)
                {
                    using var reader = new StreamReader(entry.Open());
                    if (TrackedChange().IsMatch(reader.ReadToEnd()))
                    {
                        found.Add("Tracked");
                    }
                }
            }
        }
        catch (InvalidDataException)
        {
            // not a package: the reader of the kind says what is wrong with it
            return [];
        }

        return [.. found.Select(f => "Office.Lossy." + f)];
    }

    private static string? Kind(string ext, string name)
    {
        var root = ext switch { "docx" => "word/", "xlsx" => "xl/", _ => "ppt/" };
        if (!name.StartsWith(root, StringComparison.Ordinal))
        {
            return null;
        }

        var part = name[root.Length..];
        return part switch
        {
            _ when part.StartsWith("charts/", StringComparison.Ordinal) => "Charts",
            _ when part.StartsWith("diagrams/", StringComparison.Ordinal) => "SmartArt",
            _ when part.StartsWith("embeddings/", StringComparison.Ordinal) || part.StartsWith("activex/", StringComparison.Ordinal) => "Embedded",
            _ when part.EndsWith("vbaproject.bin", StringComparison.Ordinal) => "Macros",
            _ when part.StartsWith("pivottables/", StringComparison.Ordinal) || part.StartsWith("pivotcache/", StringComparison.Ordinal) => "Pivot",
            _ when part.StartsWith("externallinks/", StringComparison.Ordinal) => "Links",
            _ when part.StartsWith("media/", StringComparison.Ordinal) && MediaFile().IsMatch(part) => "Media",
            _ => null,
        };
    }

    [GeneratedRegex(@"<w:(ins|del|moveFrom|moveTo)\b", RegexOptions.CultureInvariant)]
    private static partial Regex TrackedChange();

    [GeneratedRegex(@"\.(mp4|m4v|mov|wmv|avi|mpg|mpeg|webm|mkv|mp3|m4a|wav|wma|aac|ogg|flac)$", RegexOptions.CultureInvariant)]
    private static partial Regex MediaFile();
}
