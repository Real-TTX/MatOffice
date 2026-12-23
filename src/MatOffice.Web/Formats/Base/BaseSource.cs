using System.Text.Json;
using System.Text.Json.Nodes;

namespace MatOffice.Services.Formats.Base;

/// <summary>A table of the file a database was read from: the editor's id, the file's name, the fields (id, name) and the editor's row ids in the file's order.</summary>
public sealed record SourceTable(string Id, string Name, IReadOnlyDictionary<string, string> Fields, IReadOnlyList<long> Rows);

/// <summary>
/// The <c>source</c> of a content that belongs to an Access file (<see cref="BaseAccess"/>): which table, field, query and row of the file the editor's ids mean.
/// <code>{ "kept": 3, "tables": { "t1": { "name": "Kunden", "fields": { "f1": "ID" }, "rows": [[1, 40], [42, 50]] } }, "queries": { "q1": "Offene Posten" } }</code>
/// <c>rows</c> are runs of ids in the order of the file; <c>kept</c> counts the forms, reports, macros, modules and linked tables the file has besides.
/// It is made by the server and only passed back by the editor; a wrong one makes a save fail, never a wrong file.
/// </summary>
public sealed class BaseSource
{
    public IReadOnlyList<SourceTable> Tables { get; init; } = [];

    public IReadOnlyDictionary<string, string> Queries { get; init; } = new Dictionary<string, string>();

    public int Kept { get; init; }

    public JsonObject ToJson()
    {
        var tables = new JsonObject();
        foreach (var table in Tables)
        {
            var runs = new JsonArray();
            for (var i = 0; i < table.Rows.Count;)
            {
                var end = i;
                while (end + 1 < table.Rows.Count && table.Rows[end + 1] == table.Rows[end] + 1)
                {
                    end++;
                }

                runs.Add(new JsonArray(table.Rows[i], table.Rows[end]));
                i = end + 1;
            }

            tables[table.Id] = new JsonObject { ["name"] = table.Name, ["fields"] = Names(table.Fields), ["rows"] = runs };
        }

        return new JsonObject { ["kept"] = Kept, ["tables"] = tables, ["queries"] = Names(Queries) };
    }

    /// <summary>The source of a content, or null when it has none or it is not one.</summary>
    public static BaseSource? Parse(JsonNode? node)
    {
        if (node is not JsonObject root)
        {
            return null;
        }

        try
        {
            var tables = new List<SourceTable>();
            long records = 0;
            foreach (var (id, value) in root["tables"]?.AsObject() ?? [])
            {
                var rows = new List<long>();
                foreach (var run in value!["rows"]!.AsArray())
                {
                    var (first, last) = (run![0]!.GetValue<long>(), run[1]!.GetValue<long>());
                    records += last - first + 1;
                    if (first < 1 || last < first || records > BaseNormalizer.MaxRecords)
                    {
                        return null;
                    }

                    for (var n = first; n <= last; n++)
                    {
                        rows.Add(n);
                    }
                }

                if (rows.Distinct().Count() != rows.Count)
                {
                    return null;
                }

                tables.Add(new SourceTable(id, (string)value["name"]!, Read(value["fields"]), rows));
            }

            return new BaseSource { Tables = tables, Queries = Read(root["queries"]), Kept = root["kept"]?.GetValue<int>() ?? 0 };
        }
        catch (Exception ex) when (ex is InvalidOperationException or NullReferenceException or ArgumentException or FormatException or JsonException or System.FormatException)
        {
            return null;
        }
    }

    private static JsonObject Names(IReadOnlyDictionary<string, string> names) => new(names.Select(n => KeyValuePair.Create(n.Key, (JsonNode?)n.Value)));

    private static Dictionary<string, string> Read(JsonNode? node) => (node?.AsObject() ?? []).ToDictionary(n => n.Key, n => (string)n.Value!, StringComparer.Ordinal);
}
