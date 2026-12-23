using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using MatOffice.Localization;
using ThixData.Access;
using ThixData.Core.Editing;
using ThixData.Core.Formats;
using ThixData.Core.Model;
using ThixData.Core.Store;
using ThixOffice.Core.Models;

namespace MatOffice.Services.Formats.Base;

/// <summary>
/// Access files (.accdb, .mdb) in Base, through ThixData's engine (the packages ThixData.Core and ThixData.Access, no Access needed).
/// <para>
/// Reading makes Base's content of the tables, relationships and queries. The content's <c>source</c> says which table, field, query and row of the file each
/// of them is (<see cref="BaseSource"/>), so a save is a COMPARISON: the file is read again, what the editor holds is compared with it, and only the
/// differences go into the file. Everything Base does not show stays as it is – forms, reports, macros, modules, linked tables, attachments, field properties.
/// </para>
/// <para>
/// A field whose values Base cannot show unchanged (attachments, OLE objects, GUIDs, large numbers, calculated fields, rich text, a text that is too long) is
/// <c>locked</c>: shown, never changed. After writing, the file is read back and compared once more; a file that does not hold what the editor holds is
/// never handed out.
/// </para>
/// </summary>
public static class BaseAccess
{
    /// <summary>The largest Access file that opens here: every save reads and writes it whole.</summary>
    public const int MaxFileBytes = 60 * 1024 * 1024;

    private const long MaxExact = 9_007_199_254_740_991;

    public static bool IsAccess(string extension) => extension is ".accdb" or ".mdb";

    /// <summary>Access 97 and older (Jet 3): the engine reads such a file but writes only newer ones.</summary>
    public static bool IsAccess97(ReadOnlySpan<byte> file) => file.Length > 0x14 && AccessFiles.IsAccess(file) && file[0x14] == 0;

    /// <summary>The content of a file, with its <c>source</c>.</summary>
    public static string Import(Stream input) => Guarded(() =>
    {
        using var session = Open(Bytes(input));
        return Snapshot.Of(session, null).Content.ToJsonString();
    });

    /// <summary>
    /// The file as another one, with the changes of the content when there is one. In the same format it keeps everything; in the other one (and for Access 97)
    /// the tables with all their values, the relationships and the queries go into a new file, which then lacks forms, reports and macros (not complete).
    /// </summary>
    public static (byte[] File, bool Complete) SaveAs(byte[] original, string? content, string extension) => Guarded(() =>
    {
        var format = extension == ".mdb" ? DatabaseFormat.Mdb : DatabaseFormat.Accdb;
        using var session = Open(original);
        var same = session.Format == format;
        if (content is null && same)
        {
            return (original, true);
        }

        if (content is not null)
        {
            var root = Kinds.ParseObject(content);
            new Change(session, root, BaseSource.Parse(root["source"]) ?? throw new FormatException(Text.T("Base.Access.NoSource"))).Apply();
        }

        return (AccessFiles.Write(session, same ? original : null, format), same || session.Schema.Objects.Count == 0);
    });

    /// <summary>
    /// A new file with what the content holds of tables, relationships and queries (like the Excel export: without forms, reports and lookups). Where the content
    /// only says that a value is there (a picture, an attachment), the field stays empty.
    /// </summary>
    public static byte[] Export(string content, string extension) => Guarded(() =>
    {
        var format = extension == ".mdb" ? DatabaseFormat.Mdb : DatabaseFormat.Accdb;
        using var session = new DataSession(DataStore.CreateEmpty(), new DatabaseSchema(format, []));
        var root = Kinds.ParseObject(content);
        root.Remove("forms");
        root.Remove("reports");
        foreach (var field in root["tables"]!.AsArray().SelectMany(t => t!["fields"]!.AsArray()))
        {
            field!["lookup"] = null;
        }

        string[] stands = [Text.T("Base.Access.Object"), Text.T("Base.Access.Attachment")];
        foreach (var table in root["tables"]!.AsArray())
        {
            foreach (var id in table!["fields"]!.AsArray().Where(f => f!["locked"]?.GetValue<bool>() == true).Select(f => (string)f!["id"]!).ToList())
            {
                foreach (var values in table["rows"]!.AsArray().Select(r => r!["v"]!.AsObject()))
                {
                    if (values[id] is JsonValue value && value.TryGetValue<string>(out var text) && stands.Contains(text))
                    {
                        values.Remove(id);
                    }
                }
            }
        }

        new Change(session, root, new BaseSource()).Apply();
        return AccessFiles.Write(session, null, format);
    });

    /// <summary>
    /// The content written into the file it was read from; null when the file holds it already (only the view changed). The source describes the new file and
    /// belongs into the content the editor goes on with. Throws <see cref="FormatException"/> when something cannot be written.
    /// </summary>
    public static (byte[] File, JsonObject Source)? WriteInto(byte[] original, string content) => Guarded<(byte[], JsonObject)?>(() =>
    {
        var root = Kinds.ParseObject(content);
        var source = BaseSource.Parse(root["source"]) ?? throw new FormatException(Text.T("Base.Access.NoSource"));
        using var session = Open(original);
        if (session.Format == DatabaseFormat.Mdb97)
        {
            throw new FormatException(Text.T("Office.Lossy.Access97"));
        }

        var objects = session.Schema.Objects.Count;
        var change = new Change(session, root, source);
        change.Apply();
        if (session.ChangedTables.Count == 0 && !session.RelationshipsChanged && !session.QueriesChanged && session.Schema.Tables.Count == change.TablesBefore)
        {
            return null;
        }

        var file = AccessFiles.Write(session, original, session.Format);
        using var written = Open(file);
        change.Verify(written, objects);
        return (file, change.Written(written));
    });

    private static DataSession Open(byte[] file)
    {
        if (file.Length > MaxFileBytes)
        {
            throw new FormatException(Text.T("Base.Access.TooLarge", MaxFileBytes / 1024 / 1024));
        }

        return AccessFiles.Read(file).Session;
    }

    private static byte[] Bytes(Stream input)
    {
        using var buffer = new MemoryStream();
        input.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>The engine's worded problems as the problems of a format.</summary>
    private static T Guarded<T>(Func<T> work)
    {
        try
        {
            return work();
        }
        catch (BusinessException ex)
        {
            throw new FormatException(ex.Message);
        }
        catch (Exception ex) when (ex is InvalidDataException or AccessQueryException or Microsoft.Data.Sqlite.SqliteException or OverflowException or IndexOutOfRangeException)
        {
            throw new FormatException(Text.T("Base.Access.Unreadable"));
        }
    }

    // ---- values -----------------------------------------------------------------------------------------------------------------

    /// <summary>A field as Base shows it: its property set, and whether Base may change its values.</summary>
    private sealed record Field(string Id, FieldSchema Schema, JsonObject Json, bool Locked);

    private static bool IsForeign(FieldSchema f)
        => f.Expression is not null || f.Type is FieldType.Attachment or FieldType.OleObject or FieldType.Binary or FieldType.ReplicationId or FieldType.BigInt;

    /// <summary>A value of the file in Base's content; <paramref name="exact"/> turns false when Base would show something else than the file holds.</summary>
    private static JsonNode? ToJson(FieldSchema field, object? value, bool multiline, ref bool exact)
    {
        switch (value)
        {
            case null when field.Type == FieldType.YesNo:
                return false;
            case null:
                return null;
            case bool flag:
                return flag;
            case DateTime date:
            {
                var seconds = new DateTime((date.Ticks + (TimeSpan.TicksPerSecond / 2)) / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond);
                exact &= Math.Abs((seconds - date).TotalMilliseconds) < 5;
                return seconds.ToString(seconds.TimeOfDay == TimeSpan.Zero && seconds.Date != FieldValues.DayZero ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);
            }

            case byte[]:
                return Text.T("Base.Access.Object");
            case Guid guid:
                return guid.ToString("B").ToUpperInvariant();
            case long id when field.Type == FieldType.Attachment:
                return id == 0 ? null : Text.T("Base.Access.Attachment");
            case long large when field.Type == FieldType.BigInt:
                return large.ToString(CultureInfo.InvariantCulture);
            case long whole:
                exact &= Math.Abs(whole) <= MaxExact;
                return (double)whole;
            case decimal exactNumber:
            {
                var number = (double)exactNumber;
                exact &= Math.Abs(number) < 7.9e27 && (decimal)number == exactNumber;
                return number;
            }

            case double real:
                exact &= double.IsFinite(real);
                return double.IsFinite(real) ? real : null;
            case string text when field.Type == FieldType.Hyperlink:
            {
                var address = FieldValues.HyperlinkAddress(text);
                return Clean(address.Length > 0 ? address : text, 2048, false, ref exact);
            }

            case string text when FieldTypes.IsText(field.Type):
                return Clean(text.Replace("\r\n", "\n", StringComparison.Ordinal), BaseNormalizer.MaxMemo, multiline, ref exact);
            default:
                // a value that does not fit its field (a SQLite curiosity): shown as nothing, never touched
                exact = false;
                return null;
        }
    }

    private static JsonNode? Clean(string text, int max, bool multiline, ref bool exact)
    {
        var clean = BaseNormalizer.CleanText(text, max, multiline);
        exact &= clean == text;
        return clean.Length == 0 ? null : JsonValue.Create(clean);
    }

    /// <summary>A value of Base as the file's field takes it.</summary>
    private static object? FromJson(FieldSchema field, JsonNode? node)
    {
        if (node is not JsonValue value)
        {
            return field.Type == FieldType.YesNo ? false : null;
        }

        switch (value.GetValueKind())
        {
            case JsonValueKind.True or JsonValueKind.False:
                return value.GetValue<bool>();
            case JsonValueKind.Number:
            {
                var number = value.GetValue<double>();
                return field.Type switch
                {
                    FieldType.Byte or FieldType.Integer or FieldType.Long => (long)number,
                    FieldType.Currency => Math.Round((decimal)number, 4),
                    FieldType.Decimal => Math.Round((decimal)number, Math.Clamp(field.Scale, 0, 28)),
                    FieldType.Single => (float)number,
                    _ => number,
                };
            }

            default:
            {
                var text = value.GetValue<string>();
                return field.Type switch
                {
                    FieldType.DateTime => DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.None),
                    FieldType.Hyperlink => $"#{text}#",
                    _ => text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "\r\n", StringComparison.Ordinal),
                };
            }
        }
    }

    /// <summary>A value of Base as it comes back from the file (rounded to what the field holds).</summary>
    private static string Canonical(FieldSchema field, JsonNode? node, bool multiline)
    {
        var exact = true;
        var stored = FieldValues.FromStorage(field, FieldValues.ToStorage(field, FromJson(field, node), oleDates: true));
        return Key(ToJson(field, stored, multiline, ref exact));
    }

    private static string Key(JsonNode? node) => node is null ? string.Empty : node.GetValueKind() == JsonValueKind.Number
        ? "n" + node.GetValue<double>().ToString("R", CultureInfo.InvariantCulture)
        : node.ToJsonString();

    // ---- fields -----------------------------------------------------------------------------------------------------------------

    private static bool ValidName(string name)
        => name.Trim() == name && name.Length is > 0 and <= BaseNormalizer.MaxName && name.IndexOfAny(['.', '!', '`', '[', ']', '<', '>', '"']) < 0 && BaseNormalizer.CleanText(name, 1000) == name;

    private static string Cut(string? text, int max) => text is null ? string.Empty : text.Length > max ? text[..max] : text;

    private static JsonObject FieldJson(string id, FieldSchema f, IReadOnlyList<JsonNode?> values, bool isKey, bool multiline, bool locked, long next, FieldIndexing indexing)
    {
        var json = new JsonObject { ["id"] = id, ["name"] = f.Name };
        if (IsForeign(f) && f.Type is not (FieldType.ShortText or FieldType.Byte or FieldType.Integer or FieldType.Long or FieldType.Single or FieldType.Double or FieldType.Decimal
                or FieldType.Currency or FieldType.DateTime or FieldType.YesNo))
        {
            json["type"] = f.Type == FieldType.LongText ? "memo" : "text";
        }
        else if (f is { IsAutoNumber: true, Type: FieldType.Long } && !locked)
        {
            json["type"] = "autonumber";
            json["next"] = Math.Clamp(next, 1, int.MaxValue);
        }
        else
        {
            json["type"] = f.Type switch
            {
                FieldType.ShortText => multiline ? "memo" : "text",
                FieldType.LongText => "memo",
                FieldType.Hyperlink => "hyperlink",
                FieldType.Currency => "currency",
                FieldType.DateTime => "datetime",
                FieldType.YesNo => "yesno",
                _ => "number",
            };
            json["size"] = Math.Clamp(f.Size, 1, 255);
            json["numberSize"] = f.Type switch
            {
                FieldType.Byte => "byte",
                FieldType.Integer => "integer",
                FieldType.Single => "single",
                FieldType.Double => "double",
                FieldType.Decimal => "decimal",
                _ => "long",
            };
        }

        json["description"] = Cut(f.Description, 255);
        json["format"] = Cut(f.Format, 64);
        json["decimals"] = f.DecimalPlaces is >= 0 and <= 15 ? f.DecimalPlaces : null;
        json["default"] = Cut(f.DefaultValue, 255) == (f.DefaultValue ?? string.Empty) ? f.DefaultValue ?? string.Empty : string.Empty;
        json["required"] = f.Required && !isKey && !locked && values.All(v => v is not null);
        json["indexed"] = locked ? "no" : indexing switch { FieldIndexing.Unique => "unique", FieldIndexing.Duplicates => "dup", _ => "no" };
        json["caption"] = Cut(f.Caption, 255);
        json["validationRule"] = Cut(f.ValidationRule, 2048) == (f.ValidationRule ?? string.Empty) ? f.ValidationRule ?? string.Empty : string.Empty;
        json["validationText"] = Cut(f.ValidationText, 255);
        json["inputMask"] = Cut(f.InputMask, 64);
        if (locked)
        {
            json["locked"] = true;
        }

        return json;
    }

    // ---- the file as Base shows it ------------------------------------------------------------------------------------------------

    /// <summary>A table of the file in Base: its fields, and its rows in the order of their rowids with the ids the editor knows them by.</summary>
    private sealed record Table(string Id, TableSchema Schema, IReadOnlyList<Field> Fields, IReadOnlyList<long> RowIds, IReadOnlyList<long> EditorIds, JsonObject Json);

    /// <summary>The file as Base shows it, with new ids or with those of a <see cref="BaseSource"/>.</summary>
    private sealed class Snapshot
    {
        public required JsonObject Content { get; init; }

        public required IReadOnlyList<Table> Tables { get; init; }

        /// <summary>The relationships Base shows, by their key, and the names of those it does not (several fields, a hidden table).</summary>
        public required IReadOnlyDictionary<string, RelationshipSchema> Relationships { get; init; }

        public required IReadOnlyList<string> HiddenRelationships { get; init; }

        public static Snapshot Of(DataSession session, BaseSource? source)
        {
            var tables = new List<Table>();
            long records = 0;
            foreach (var schema in session.Schema.Tables)
            {
                var known = source?.Tables.FirstOrDefault(t => string.Equals(t.Name, schema.Name, StringComparison.OrdinalIgnoreCase));
                if (source is null ? !ValidName(schema.Name) || schema.Fields.Count > BaseNormalizer.MaxFields : known is null)
                {
                    continue;
                }

                records += session.CountRows(schema.Name, RowQuery.All);
                if (records > BaseNormalizer.MaxRecords)
                {
                    throw new FormatException(Text.T("Base.Invalid.TooMany", BaseNormalizer.MaxRecords));
                }

                tables.Add(TableOf(session, schema, known, "t" + (tables.Count + 1).ToString(CultureInfo.InvariantCulture)));
            }

            var relationships = new Dictionary<string, RelationshipSchema>(StringComparer.Ordinal);
            var hidden = new List<string>();
            var relationshipNodes = new JsonArray();
            foreach (var r in session.Schema.Relationships)
            {
                if (RelationshipJson(tables, r, "rel" + (relationshipNodes.Count + 1).ToString(CultureInfo.InvariantCulture)) is { } json && relationships.TryAdd(RelationshipKey(json), r))
                {
                    relationshipNodes.Add(json);
                }
                else
                {
                    hidden.Add(r.Name);
                }
            }

            var queries = new JsonArray();
            foreach (var query in session.Schema.Queries)
            {
                var id = source is null ? "q" + (queries.Count + 1).ToString(CultureInfo.InvariantCulture)
                    : source.Queries.FirstOrDefault(q => string.Equals(q.Value, query.Name, StringComparison.OrdinalIgnoreCase)).Key;
                if (id is null || !Shows(query))
                {
                    continue;
                }

                queries.Add(new JsonObject { ["id"] = id, ["name"] = query.Name, ["sql"] = query.Sql });
            }

            var content = new JsonObject
            {
                ["version"] = 1,
                ["tables"] = new JsonArray([.. tables.Select(t => (JsonNode)t.Json)]),
                ["relationships"] = relationshipNodes,
                ["queries"] = queries,
            };
            content["source"] = SourceOf(tables.Select(t => new SourceTable(t.Id, t.Schema.Name, t.Fields.ToDictionary(f => f.Id, f => f.Schema.Name), t.EditorIds)),
                queries.Select(q => KeyValuePair.Create((string)q!["id"]!, (string)q["name"]!)), session.Schema.Objects.Count);
            return new Snapshot { Content = content, Tables = tables, Relationships = relationships, HiddenRelationships = hidden };
        }

        private static bool Shows(QuerySchema query)
            => query.Kind != QueryKind.PassThrough && ValidName(query.Name) && query.Sql.Length <= BaseNormalizer.MaxSql && BaseNormalizer.CleanExpr(query.Sql) == query.Sql;

        private static JsonObject? RelationshipJson(List<Table> tables, RelationshipSchema r, string id)
        {
            var parent = tables.FirstOrDefault(t => string.Equals(t.Schema.Name, r.PrimaryTable, StringComparison.OrdinalIgnoreCase));
            var child = tables.FirstOrDefault(t => string.Equals(t.Schema.Name, r.ForeignTable, StringComparison.OrdinalIgnoreCase));
            if (r.PrimaryFields.Count != 1 || parent?.Fields.FirstOrDefault(f => string.Equals(f.Schema.Name, r.PrimaryFields[0], StringComparison.OrdinalIgnoreCase)) is not { Locked: false } pf
                || child?.Fields.FirstOrDefault(f => string.Equals(f.Schema.Name, r.ForeignFields[0], StringComparison.OrdinalIgnoreCase)) is not { Locked: false } cf)
            {
                return null;
            }

            var isKey = parent.Json["primaryKey"] is JsonArray { Count: 1 } key && (string?)key[0] == pf.Id;
            if (r.EnforceIntegrity && !isKey && (string?)pf.Json["indexed"] != "unique")
            {
                return null;
            }

            return new JsonObject
            {
                ["id"] = id,
                ["parent"] = new JsonObject { ["table"] = parent.Id, ["field"] = pf.Id },
                ["child"] = new JsonObject { ["table"] = child.Id, ["field"] = cf.Id },
                ["integrity"] = r.EnforceIntegrity,
                ["cascadeUpdate"] = r is { EnforceIntegrity: true, CascadeUpdates: true },
                ["cascadeDelete"] = r is { EnforceIntegrity: true, CascadeDeletes: true },
                ["join"] = r.Join switch { RelationshipJoin.LeftOuter => 2, RelationshipJoin.RightOuter => 3, _ => 1 },
            };
        }
    }

    private static string RelationshipKey(JsonNode r) => string.Join('|', r["parent"]!["table"], r["parent"]!["field"], r["child"]!["table"], r["child"]!["field"], r["integrity"], r["cascadeUpdate"],
        r["cascadeDelete"], r["join"]);

    private static Table TableOf(DataSession session, TableSchema schema, SourceTable? known, string newId)
    {
        var rows = session.ReadRows(schema.Name, RowQuery.All, 0, int.MaxValue).OrderBy(r => r.RowId).ToList();
        if (known is not null && known.Rows.Count != rows.Count)
        {
            throw new FormatException(Text.T("Base.Access.Stale"));
        }

        var id = known?.Id ?? newId;
        var key = schema.PrimaryKeyFields;
        var fields = new List<Field>();
        var columns = new List<JsonNode?[]>();
        for (var i = 0; i < schema.Fields.Count; i++)
        {
            var f = schema.Fields[i];
            var fieldId = known is null ? "f" + (fields.Count + 1).ToString(CultureInfo.InvariantCulture)
                : known.Fields.FirstOrDefault(x => string.Equals(x.Value, f.Name, StringComparison.OrdinalIgnoreCase)).Key;
            if (fieldId is null || !ValidName(f.Name))
            {
                continue;
            }

            var isKey = key.Contains(f.Name, StringComparer.OrdinalIgnoreCase);
            var multiline = IsMultiline(f, isKey, rows.Select(r => r.Values[i]));
            var exact = true;
            var values = new JsonNode?[rows.Count];
            for (var r = 0; r < values.Length; r++)
            {
                values[r] = ToJson(f, rows[r].Values[i], multiline, ref exact);
            }

            var locked = !exact || IsForeign(f) || (f.IsAutoNumber && (f.Type != FieldType.Long || values.Any(v => v is null || v.GetValue<double>() < 1)));
            var next = session.AutoNumbers.TryGetValue(schema.Name, out var seed) ? seed : 1;
            fields.Add(new Field(fieldId, f, FieldJson(fieldId, f, values, isKey, multiline, locked, next, schema.IndexingOf(f.Name)), locked));
            columns.Add(values);
        }

        // a key Base cannot hold (an empty value, a field it does not show) is the file's business alone
        var keyFields = key.Select(k => fields.FindIndex(f => string.Equals(f.Schema.Name, k, StringComparison.OrdinalIgnoreCase))).ToList();
        var primaryKey = new JsonArray();
        if (keyFields.All(k => k >= 0 && (string?)fields[k].Json["type"] != "memo" && columns[k].All(v => v is not null)))
        {
            foreach (var k in keyFields)
            {
                primaryKey.Add(fields[k].Id);
            }
        }

        var editorIds = known?.Rows ?? [.. Enumerable.Range(1, rows.Count).Select(n => (long)n)];
        var nodes = new JsonArray();
        for (var r = 0; r < rows.Count; r++)
        {
            var values = new JsonObject();
            for (var f = 0; f < fields.Count; f++)
            {
                if (columns[f][r] is { } value)
                {
                    values[fields[f].Id] = value;
                }
            }

            nodes.Add(new JsonObject { ["id"] = editorIds[r], ["v"] = values });
        }

        var json = new JsonObject
        {
            ["id"] = id,
            ["name"] = schema.Name,
            ["description"] = Cut(schema.Description, 1000),
            ["fields"] = new JsonArray([.. fields.Select(f => (JsonNode)f.Json)]),
            ["primaryKey"] = primaryKey,
            ["rows"] = nodes,
        };
        return new Table(id, schema, fields, [.. rows.Select(r => r.RowId)], editorIds, json);
    }

    /// <summary>A short text with line breaks (addresses) is shown as a long one, so the breaks stay.</summary>
    private static bool IsMultiline(FieldSchema f, bool isKey, IEnumerable<object?> values)
        => f.Type == FieldType.LongText || (f.Type == FieldType.ShortText && !isKey && values.Any(v => v is string s && s.Contains('\n', StringComparison.Ordinal)));

    private static JsonObject SourceOf(IEnumerable<SourceTable> tables, IEnumerable<KeyValuePair<string, string>> queries, int kept) => new BaseSource
    {
        Tables = [.. tables],
        Queries = queries.ToDictionary(q => q.Key, q => q.Value, StringComparer.Ordinal),
        Kept = kept,
    }.ToJson();

    // ---- the comparison -----------------------------------------------------------------------------------------------------------

    /// <summary>What the editor holds, compared with the file and brought into the session.</summary>
    private sealed class Change
    {
        private static readonly string[] DesignKeys =
            ["name", "type", "size", "numberSize", "description", "format", "decimals", "default", "required", "indexed", "caption", "validationRule", "validationText", "inputMask"];

        private readonly DataSession _session;
        private readonly JsonObject _now;
        private readonly Snapshot _before;
        private readonly JsonObject _beforeJson;
        private readonly BaseSource _source;

        /// <summary>The editor's ids of the rows of each table (by its id), in the order of the rowids after the change.</summary>
        private readonly Dictionary<string, IReadOnlyList<long>> _rows = new(StringComparer.Ordinal);

        public Change(DataSession session, JsonObject now, BaseSource source)
        {
            _session = session;
            _now = now;
            _source = source;
            _before = Snapshot.Of(session, source);
            TablesBefore = session.Schema.Tables.Count;

            // both sides in the form of the content check, so that equal is equal
            _beforeJson = (JsonObject)JsonNode.Parse(BaseNormalizer.Normalize((JsonObject)JsonNode.Parse(_before.Content.ToJsonString())!).ToJsonString())!;
        }

        public int TablesBefore { get; }

        private JsonArray NowTables => _now["tables"]!.AsArray();

        public void Apply()
        {
            if (_now["forms"] is JsonArray { Count: > 0 } || _now["reports"] is JsonArray { Count: > 0 })
            {
                throw new FormatException(Text.T("Base.Access.NoForms"));
            }

            var nowIds = NowTables.Select(t => (string)t!["id"]!).ToHashSet(StringComparer.Ordinal);
            var nowQueries = (_now["queries"] as JsonArray ?? []).Select(q => q!.AsObject()).ToDictionary(q => (string)q["id"]!, StringComparer.Ordinal);
            foreach (var (_, name) in _source.Queries.Where(q => !nowQueries.ContainsKey(q.Key)))
            {
                _session.DeleteQuery(name);
            }

            // relationships that go make room for the design changes; new ones come at the end
            var wanted = (_now["relationships"] as JsonArray ?? []).Select(r => r!).GroupBy(RelationshipKey).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
            var relationshipsChange = wanted.Count != _before.Relationships.Count || wanted.Keys.Any(k => !_before.Relationships.ContainsKey(k));
            if (relationshipsChange && _before.Relationships.Keys.Any(k => !wanted.ContainsKey(k)))
            {
                var gone = _before.Relationships.Where(r => !wanted.ContainsKey(r.Key)).Select(r => r.Value.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                _session.SetRelationships([.. _session.Schema.Relationships.Where(r => !gone.Contains(r.Name))]);
            }

            foreach (var table in _before.Tables.Where(t => !nowIds.Contains(t.Id)))
            {
                _session.DeleteTable(table.Schema.Name);
            }

            var related = false;
            foreach (var node in NowTables)
            {
                var table = node!.AsObject();
                var before = _before.Tables.FirstOrDefault(t => t.Id == (string)table["id"]!);
                if (before is null)
                {
                    _session.CreateTable(Design(null, null, table, out _));
                }
                else if (_beforeJson["tables"]!.AsArray().Select(t => t!.AsObject()).First(t => (string)t["id"]! == before.Id) is { } old && !SameDesign(old, table))
                {
                    var design = Design(before, old, table, out var sources);
                    if (!string.Equals(before.Schema.Name, design.Name, StringComparison.Ordinal))
                    {
                        _session.RenameTable(before.Schema.Name, design.Name);
                    }

                    _session.ChangeTable(design.Name, design, sources);
                    related |= _session.Schema.Relationships.Any(r => string.Equals(r.PrimaryTable, design.Name, StringComparison.OrdinalIgnoreCase));
                }
            }

            if (related)
            {
                // the related tables name the key of a table that was built anew
                _session.SetRelationships([.. _session.Schema.Relationships]);
            }

            ApplyRows();

            if (relationshipsChange && wanted.Any(w => !_before.Relationships.ContainsKey(w.Key)))
            {
                var all = _session.Schema.Relationships.ToList();
                foreach (var (_, r) in wanted.Where(w => !_before.Relationships.ContainsKey(w.Key)))
                {
                    all.Add(RelationshipOf(r, all));
                }

                _session.SetRelationships(all);
            }

            foreach (var (id, query) in nowQueries)
            {
                ApplyQuery(id, (string)query["name"]!, ((string?)query["sql"] ?? string.Empty).Trim());
            }
        }

        /// <summary>The file as written holds what the editor holds, and everything Base does not show is still there.</summary>
        public void Verify(DataSession written, int objects)
        {
            if (written.Schema.Objects.Count != objects || written.Schema.Relationships.Count != _session.Schema.Relationships.Count
                || written.Schema.Queries.Count != _session.Schema.Queries.Count || written.Schema.Tables.Count != _session.Schema.Tables.Count)
            {
                throw new FormatException(Text.T("Base.Access.Verify"));
            }

            foreach (var table in _session.Schema.Tables)
            {
                var other = written.Schema.Table(table.Name) ?? throw new FormatException(Text.T("Base.Access.Verify"));
                var rows = _session.ReadRows(table.Name, RowQuery.All, 0, int.MaxValue).OrderBy(r => r.RowId).ToList();
                var back = written.ReadRows(other.Name, RowQuery.All, 0, int.MaxValue).OrderBy(r => r.RowId).ToList();
                if (rows.Count != back.Count || table.Fields.Count != other.Fields.Count)
                {
                    throw new FormatException(Text.T("Base.Access.Verify"));
                }

                for (var f = 0; f < table.Fields.Count; f++)
                {
                    var field = table.Fields[f];
                    var column = other.IndexOf(field.Name);
                    if (column < 0 || rows.Zip(back).Any(p => !Same(field, p.First.Values[f], p.Second.Values[column])))
                    {
                        throw new FormatException(Text.T("Base.Access.Verify"));
                    }
                }
            }
        }

        private static bool Same(FieldSchema field, object? a, object? b) => (a, b) switch
        {
            // the engine numbers attachments anew; what they hold is its own business
            _ when field.Type is FieldType.Attachment => (a is null or 0L) == (b is null or 0L),
            (byte[] x, byte[] y) => x.AsSpan().SequenceEqual(y),
            (DateTime x, DateTime y) => Math.Abs((x - y).TotalMilliseconds) < 5,
            (double x, double y) => x.Equals(y) || (field.Type == FieldType.Single && ((float)x).Equals((float)y)),
            (null, false) or (false, null) => field.Type == FieldType.YesNo,
            _ => Equals(a, b),
        };

        /// <summary>The source of the file just written, with the ids the editor holds.</summary>
        public JsonObject Written(DataSession written) => SourceOf(
            NowTables.Select(node =>
            {
                var table = node!.AsObject();
                var id = (string)table["id"]!;
                return new SourceTable(id, (string)table["name"]!, table["fields"]!.AsArray().ToDictionary(f => (string)f!["id"]!, f => (string)f!["name"]!), _rows[id]);
            }),
            (_now["queries"] as JsonArray ?? []).Select(q => KeyValuePair.Create((string)q!["id"]!, (string)q["name"]!)),
            written.Schema.Objects.Count);

        // ---- design ---------------------------------------------------------------------------------------------------------------

        private static string DesignOf(JsonObject field) => string.Join('\u0001', DesignKeys.Select(k => field[k]?.ToJsonString() ?? "null"));

        private static bool SameDesign(JsonObject old, JsonObject now)
            => (string)old["name"]! == (string)now["name"]! && (string?)old["description"] == (string?)now["description"]
               && old["primaryKey"]!.ToJsonString() == now["primaryKey"]!.ToJsonString()
               && old["fields"]!.AsArray().Select(f => (string)f!["id"]! + DesignOf(f.AsObject())).SequenceEqual(now["fields"]!.AsArray().Select(f => (string)f!["id"]! + DesignOf(f.AsObject())))
               && now["fields"]!.AsArray().All(f => f!["lookup"] is null);

        /// <summary>The table as the editor designed it: only what differs from the file changes, a new table starts from nothing.</summary>
        private static TableSchema Design(Table? before, JsonObject? old, JsonObject now, out Dictionary<string, string> sources)
        {
            sources = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var fields = new List<FieldSchema>();
            var ids = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var node in now["fields"]!.AsArray())
            {
                var f = node!.AsObject();
                if (f["lookup"] is not null)
                {
                    throw new FormatException(Text.T("Base.Access.NoLookup", (string)f["name"]!));
                }

                var id = (string)f["id"]!;
                var was = before?.Fields.FirstOrDefault(x => x.Id == id);
                var field = FieldOf(was, old?["fields"]!.AsArray().FirstOrDefault(x => (string)x!["id"]! == id)?.AsObject(), f);
                fields.Add(field);
                ids[id] = field.Name;
                if (was is not null)
                {
                    sources[field.Name] = was.Schema.Name;
                    renamed[was.Schema.Name] = field.Name;
                }
            }

            // fields Base does not show stay where they were
            if (before is not null)
            {
                for (var i = 0; i < before.Schema.Fields.Count; i++)
                {
                    var hidden = before.Schema.Fields[i];
                    if (before.Fields.All(f => f.Schema != hidden))
                    {
                        fields.Insert(Math.Min(i, fields.Count), hidden);
                        sources[hidden.Name] = renamed[hidden.Name] = hidden.Name;
                    }
                }
            }

            // the file's indexes, with the new names; those of deleted fields go
            var indexes = (before?.Schema.Indexes ?? []).Where(i => i.Columns.All(c => renamed.ContainsKey(c.Field)))
                .Select(i => i with { Columns = [.. i.Columns.Select(c => c with { Field = renamed[c.Field] })] }).ToList();
            var key = now["primaryKey"]!.AsArray().Select(k => ids[(string)k!]).ToList();
            if (old is null || old["primaryKey"]!.ToJsonString() != now["primaryKey"]!.ToJsonString())
            {
                indexes.RemoveAll(i => i.IsPrimary);
                if (key.Count > 0)
                {
                    indexes.Insert(0, new IndexSchema("PrimaryKey", [.. key.Select(k => new IndexColumn(k))], IsUnique: true, IsPrimary: true));
                }
            }

            foreach (var node in now["fields"]!.AsArray())
            {
                var id = (string)node!["id"]!;
                var name = ids[id];
                var indexed = (string?)node["indexed"] ?? "no";
                var oldIndexed = (string?)old?["fields"]!.AsArray().FirstOrDefault(x => (string)x!["id"]! == id)?["indexed"] ?? "no";
                if (indexed == oldIndexed || (key.Count == 1 && key[0] == name))
                {
                    continue;
                }

                indexes.RemoveAll(i => i is { IsPrimary: false, IsForeignKey: false, Columns.Count: 1 } && string.Equals(i.Columns[0].Field, name, StringComparison.OrdinalIgnoreCase));
                if (indexed != "no")
                {
                    var indexName = name;
                    for (var n = 1; indexes.Any(i => string.Equals(i.Name, indexName, StringComparison.OrdinalIgnoreCase)); n++)
                    {
                        indexName = name + n.ToString(CultureInfo.InvariantCulture);
                    }

                    indexes.Add(new IndexSchema(indexName, [new IndexColumn(name)], IsUnique: indexed == "unique"));
                }
            }

            var description = (string?)now["description"];
            var table = before?.Schema ?? new TableSchema(string.Empty, []);
            return table with
            {
                Name = (string)now["name"]!,
                Fields = fields,
                Indexes = indexes,
                Description = old is not null && (string?)old["description"] == description ? table.Description : string.IsNullOrEmpty(description) ? null : description,
            };
        }

        private static FieldSchema FieldOf(Field? before, JsonObject? old, JsonObject now)
        {
            var name = (string)now["name"]!;
            bool Changed(string key) => old is null || (old[key]?.ToJsonString() ?? "null") != (now[key]?.ToJsonString() ?? "null");
            string? Property(string key) => (string?)now[key] is { Length: > 0 } text ? text : null;

            var field = before?.Schema ?? new FieldSchema(name, FieldType.ShortText);
            if (before is { Locked: true } && DesignKeys.Any(k => k is not ("name" or "caption" or "description") && Changed(k)))
            {
                throw new FormatException(Text.T("Base.Access.Locked", name));
            }

            field = field with { Name = name };
            if (Changed("type") || Changed("numberSize"))
            {
                field = (string)now["type"]! switch
                {
                    "memo" => field with { Type = FieldType.LongText },
                    "hyperlink" => field with { Type = FieldType.Hyperlink },
                    "currency" => field with { Type = FieldType.Currency },
                    "datetime" => field with { Type = FieldType.DateTime },
                    "yesno" => field with { Type = FieldType.YesNo },
                    "autonumber" => field with { Type = FieldType.Long },
                    "number" => (string?)now["numberSize"] switch
                    {
                        "byte" => field with { Type = FieldType.Byte },
                        "integer" => field with { Type = FieldType.Integer },
                        "single" => field with { Type = FieldType.Single },
                        "double" => field with { Type = FieldType.Double },
                        "decimal" => field with { Type = FieldType.Decimal, Precision = 28, Scale = 10 },
                        _ => field with { Type = FieldType.Long },
                    },
                    _ => field with { Type = FieldType.ShortText },
                };
                field = field with { IsAutoNumber = (string)now["type"]! == "autonumber" };
            }

            field = Changed("size") && now["size"] is { } size ? field with { Size = size.GetValue<int>() } : field;
            field = Changed("description") ? field with { Description = Property("description") } : field;
            field = Changed("format") ? field with { Format = Property("format") } : field;
            field = Changed("decimals") ? field with { DecimalPlaces = now["decimals"]?.GetValue<int>() } : field;
            field = Changed("default") ? field with { DefaultValue = Property("default") } : field;
            field = Changed("required") ? field with { Required = now["required"]?.GetValue<bool>() == true } : field;
            field = Changed("caption") ? field with { Caption = Property("caption") } : field;
            field = Changed("validationRule") ? field with { ValidationRule = Property("validationRule") } : field;
            field = Changed("validationText") ? field with { ValidationText = Property("validationText") } : field;
            return Changed("inputMask") ? field with { InputMask = Property("inputMask") } : field;
        }

        // ---- rows -----------------------------------------------------------------------------------------------------------------

        private void ApplyRows()
        {
            var changes = new List<TableRowChanges>();
            var written = new List<(string Id, List<long> EditorIds, Dictionary<long, long> Kept)>();
            foreach (var node in NowTables)
            {
                var table = node!.AsObject();
                var id = (string)table["id"]!;
                var schema = _session.TableOf((string)table["name"]!);
                var before = _before.Tables.FirstOrDefault(t => t.Id == id);
                var rowIds = new Dictionary<long, long>();
                for (var i = 0; i < (before?.RowIds.Count ?? 0); i++)
                {
                    rowIds[before!.EditorIds[i]] = before.RowIds[i];
                }

                var fields = table["fields"]!.AsArray().Select(f => (Id: (string)f!["id"]!, Index: schema.IndexOf((string)f["name"]!), Multiline: (string)f["type"]! == "memo",
                    Locked: before?.Fields.FirstOrDefault(x => x.Id == (string)f["id"]!)?.Locked == true)).ToList();
                var current = before is null ? [] : _session.ReadRows(schema.Name, RowQuery.All, 0, int.MaxValue).ToDictionary(r => r.RowId, r => r.Values);
                var writes = new List<RowWrite>();
                var editorIds = new List<long>();
                var kept = new Dictionary<long, long>();
                foreach (var rowNode in table["rows"]!.AsArray())
                {
                    var editorId = rowNode!["id"]!.GetValue<long>();
                    var values = rowNode["v"]!.AsObject();
                    var set = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                    if (rowIds.Remove(editorId, out var rowId))
                    {
                        kept[rowId] = editorId;
                        var old = current[rowId];
                        foreach (var (fieldId, index, multiline, locked) in fields)
                        {
                            var field = schema.Fields[index];
                            var exact = true;
                            var was = Key(ToJson(field, old[index], multiline, ref exact));
                            if (was == Key(values[fieldId]))
                            {
                                continue;
                            }

                            if (locked)
                            {
                                throw new FormatException(Text.T("Base.Access.Locked", field.Name));
                            }

                            if (was != Canonical(field, values[fieldId], multiline))
                            {
                                set[field.Name] = FromJson(field, values[fieldId]);
                            }
                        }

                        if (set.Count > 0)
                        {
                            writes.Add(new RowWrite(rowId, set));
                            editorIds.Add(editorId);
                        }
                    }
                    else
                    {
                        foreach (var (fieldId, index, _, _) in fields)
                        {
                            if (values[fieldId] is { } value && !IsForeign(schema.Fields[index]))
                            {
                                set[schema.Fields[index].Name] = FromJson(schema.Fields[index], value);
                            }
                        }

                        writes.Add(new RowWrite(null, set));
                        editorIds.Add(editorId);
                    }
                }

                changes.Add(new TableRowChanges(schema.Name, [.. rowIds.Values], writes));
                written.Add((id, editorIds, kept));
            }

            var ids = changes.Any(c => c.Deleted.Count + c.Written.Count > 0) ? _session.ApplyRows(changes) : [.. changes.Select(_ => (IReadOnlyList<long>)[])];
            for (var i = 0; i < written.Count; i++)
            {
                var (id, editorIds, all) = written[i];
                foreach (var (rowId, editorId) in ids[i].Zip(editorIds))
                {
                    all[rowId] = editorId;
                }

                _rows[id] = [.. all.OrderBy(r => r.Key).Select(r => r.Value)];
                if (changes[i].Written.Count > 0 && NowTables[i]!["fields"]!.AsArray().FirstOrDefault(f => (string)f!["type"]! == "autonumber")?["next"] is { } next)
                {
                    _session.SeedAutoNumber(changes[i].Table, next.GetValue<long>());
                }
            }
        }

        // ---- relationships and queries ----------------------------------------------------------------------------------------------

        private RelationshipSchema RelationshipOf(JsonNode r, List<RelationshipSchema> others)
        {
            (string Table, string Field) Side(string side)
            {
                var table = NowTables.First(t => (string)t!["id"]! == (string)r[side]!["table"]!)!;
                return ((string)table["name"]!, (string)table["fields"]!.AsArray().First(f => (string)f!["id"]! == (string)r[side]!["field"]!)!["name"]!);
            }

            var (parent, parentField) = Side("parent");
            var (child, childField) = Side("child");
            var stem = parent + child;
            stem = stem.Length > 60 ? stem[..60] : stem;
            var name = stem;
            for (var n = 1; others.Any(o => string.Equals(o.Name, name, StringComparison.OrdinalIgnoreCase)); n++)
            {
                name = stem + n.ToString(CultureInfo.InvariantCulture);
            }

            return new RelationshipSchema(name, parent, [parentField], child, [childField], r["integrity"]!.GetValue<bool>(), r["cascadeUpdate"]!.GetValue<bool>(), r["cascadeDelete"]!.GetValue<bool>(),
                r["join"]!.GetValue<int>() switch { 2 => RelationshipJoin.LeftOuter, 3 => RelationshipJoin.RightOuter, _ => RelationshipJoin.Inner });
        }

        private void ApplyQuery(string id, string name, string sql)
        {
            var oldName = _source.Queries.GetValueOrDefault(id);
            var old = oldName is null ? null : _session.Schema.Query(oldName);
            if (old is not null && string.Equals(old.Name, name, StringComparison.Ordinal) && string.Equals(old.Sql.Trim(), sql, StringComparison.Ordinal))
            {
                return;
            }

            if ((old is null || !string.Equals(old.Sql.Trim(), sql, StringComparison.Ordinal)) && AccessEditor.QueryProblem(sql) is { } problem)
            {
                throw new FormatException(Text.T("Base.Access.Query", name, problem));
            }

            _session.SaveQuery(old is null ? new QuerySchema(name, sql) : old with { Name = name, Sql = string.Equals(old.Sql.Trim(), sql, StringComparison.Ordinal) ? old.Sql : sql }, oldName);
        }
    }
}
