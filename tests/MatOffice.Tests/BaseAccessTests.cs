using System.Text.Json.Nodes;
using MatOffice.Services.Formats;
using MatOffice.Services.Formats.Base;
using ThixData.Core.Editing;
using ThixData.Core.Formats;
using ThixData.Core.Model;
using ThixData.Core.Store;
using FormatException = MatOffice.Services.Formats.FormatException;

namespace MatOffice.Tests;

/// <summary>Access files in Base (BaseAccess): read, changed by comparison, everything Base does not show kept.</summary>
public sealed class BaseAccessTests
{
    private static readonly BaseHandler Handler = new();

    private static Dictionary<string, object?> Row(params (string Name, object? Value)[] values) => values.ToDictionary(v => v.Name, v => v.Value);

    /// <summary>Kunden (with a GUID, bytes, a large number, an address of two lines and rich text), Bestellungen, a hidden table, two relationships, two queries.</summary>
    private static byte[] Sample()
    {
        using var session = new DataSession(DataStore.CreateEmpty(), new DatabaseSchema(DatabaseFormat.Accdb, []));
        session.CreateTable(new TableSchema("Kunden",
        [
            new FieldSchema("ID", FieldType.Long) { IsAutoNumber = true },
            new FieldSchema("Firma", FieldType.ShortText) { Size = 60, Required = true, Caption = "Firmenname" },
            new FieldSchema("Anschrift", FieldType.ShortText),
            new FieldSchema("Notiz", FieldType.LongText),
            new FieldSchema("Umsatz", FieldType.Currency),
            new FieldSchema("Aktiv", FieldType.YesNo),
            new FieldSchema("Seit", FieldType.DateTime),
            new FieldSchema("Kennung", FieldType.ReplicationId),
            new FieldSchema("Bild", FieldType.OleObject),
            new FieldSchema("Zähler", FieldType.BigInt),
            new FieldSchema("Web", FieldType.Hyperlink),
        ])
        {
            Indexes = [new IndexSchema("PrimaryKey", [new IndexColumn("ID")], IsUnique: true, IsPrimary: true), new IndexSchema("Firma", [new IndexColumn("Firma")], IsUnique: true)],
        });
        session.CreateTable(new TableSchema("Bestellungen",
        [
            new FieldSchema("Nr", FieldType.Long) { IsAutoNumber = true },
            new FieldSchema("Kunde", FieldType.Long),
            new FieldSchema("Menge", FieldType.Integer),
        ])
        {
            Indexes = [new IndexSchema("PrimaryKey", [new IndexColumn("Nr")], IsUnique: true, IsPrimary: true)],
        });
        session.CreateTable(new TableSchema("Alt<1>", [new FieldSchema("Wert", FieldType.ShortText)]));
        foreach (var n in new[] { 1, 2, 3, 4 })
        {
            session.InsertRow("Kunden", Row(("Firma", "Firma " + n), ("Anschrift", n == 1 ? "Weg 1\r\n50667 Köln" : "Weg " + n), ("Notiz", n == 2 ? "<div>fett</div>" : "Notiz"), ("Umsatz", 10.25m * n),
                ("Aktiv", n % 2 == 0), ("Seit", new DateTime(2026, 12, n, 14, 30, 0)), ("Kennung", new Guid(n, 0, 0, [1, 2, 3, 4, 5, 6, 7, 8])), ("Bild", new byte[] { 1, 2, (byte)n }),
                ("Zähler", 9_007_199_254_740_993L + n), ("Web", "Seite#https://example.com/" + n + "#")));
            session.InsertRow("Bestellungen", Row(("Kunde", (long)n), ("Menge", 5L * n)));
        }

        session.InsertRow("Alt<1>", Row(("Wert", "bleibt")));
        session.SetRelationships([new RelationshipSchema("KundenBestellungen", "Kunden", ["ID"], "Bestellungen", ["Kunde"], EnforceIntegrity: true, CascadeDeletes: true)]);
        session.SaveQuery(new QuerySchema("Große", "SELECT Kunden.Firma FROM Kunden WHERE Kunden.Umsatz > 20;"));
        session.SaveQuery(new QuerySchema("Weg damit", "SELECT Bestellungen.Nr FROM Bestellungen;"));
        return AccessFiles.Write(session, null, DatabaseFormat.Accdb);
    }

    private static JsonObject Open(byte[] file)
    {
        var read = Kinds.Read(Handler, new MemoryStream(file), ".accdb", forSaving: true);
        Assert.True(read.Ok, read.Error);
        return (JsonObject)JsonNode.Parse(read.Json!)!;
    }

    /// <summary>What a save does: the content check, then into the file; the content goes on with the new source.</summary>
    private static byte[] Save(byte[] file, JsonObject content)
    {
        var check = Handler.Normalize(content.ToJsonString());
        Assert.True(check.Ok, check.Error);
        var result = Handler.WriteInto(file, check.Json!, ".accdb");
        Assert.NotNull(result);
        content["source"] = JsonNode.Parse(result.Value.Source.ToJsonString());
        return result.Value.File;
    }

    private static string Refused(byte[] file, JsonObject content)
    {
        var check = Handler.Normalize(content.ToJsonString());
        Assert.True(check.Ok, check.Error);
        return Assert.Throws<FormatException>(() => Handler.WriteInto(file, check.Json!, ".accdb")).Message;
    }

    private static JsonObject Table(JsonObject content, string name) => content["tables"]!.AsArray().Select(t => t!.AsObject()).First(t => (string)t["name"]! == name);

    private static string FieldId(JsonObject table, string name) => (string)Field(table, name)["id"]!;

    private static JsonObject Field(JsonObject table, string name) => table["fields"]!.AsArray().Select(f => f!.AsObject()).First(f => (string)f["name"]! == name);

    private static JsonNode? Value(JsonObject table, long row, string field)
        => table["rows"]!.AsArray().First(r => (string)r!["id"]!.ToJsonString() == row.ToString(System.Globalization.CultureInfo.InvariantCulture))!["v"]![FieldId(table, field)];

    private static void Set(JsonObject table, long row, string field, JsonNode? value)
        => table["rows"]!.AsArray().First(r => (string)r!["id"]!.ToJsonString() == row.ToString(System.Globalization.CultureInfo.InvariantCulture))!["v"]!.AsObject()[FieldId(table, field)] = value;

    private static void Remove(JsonObject table, long row)
        => table["rows"]!.AsArray().Remove(table["rows"]!.AsArray().First(r => (string)r!["id"]!.ToJsonString() == row.ToString(System.Globalization.CultureInfo.InvariantCulture)));

    [Fact]
    public void A_file_opens_with_its_tables_relationships_and_queries_and_locks_what_it_cannot_show_unchanged()
    {
        var content = Open(Sample());
        Assert.Equal(["Bestellungen", "Kunden"], content["tables"]!.AsArray().Select(t => (string)t!["name"]!).Order());
        Assert.Single(content["relationships"]!.AsArray());
        Assert.Equal(["Große", "Weg damit"], content["queries"]!.AsArray().Select(q => (string)q!["name"]!).Order());
        var customers = Table(content, "Kunden");
        Assert.Equal(["Notiz", "Kennung", "Bild", "Zähler"], customers["fields"]!.AsArray().Where(f => f!["locked"] is not null).Select(f => (string)f!["name"]!));
        Assert.Equal("autonumber", (string?)Field(customers, "ID")["type"]);
        Assert.Equal("memo", (string?)Field(customers, "Anschrift")["type"]);
        Assert.Equal("Weg 1\n50667 Köln", (string?)Value(customers, 1, "Anschrift"));
        Assert.Equal(20.5, Value(customers, 2, "Umsatz")!.GetValue<double>());
        Assert.Equal("2026-12-03T14:30:00", (string?)Value(customers, 3, "Seit"));
        Assert.Equal("https://example.com/4", (string?)Value(customers, 4, "Web"));
        Assert.Equal("9007199254740994", (string?)Value(customers, 1, "Zähler"));
    }

    [Fact]
    public void Nothing_changed_writes_nothing()
    {
        var file = Sample();
        var content = Open(file);
        content["ui"] = new JsonObject { ["nav"] = new JsonObject { ["width"] = 300 } };
        Assert.Null(Handler.WriteInto(file, Handler.Normalize(content.ToJsonString()).Json!, ".accdb"));
    }

    [Fact]
    public void Saves_one_after_the_other_change_only_what_the_editor_changed()
    {
        var file = Sample();
        var content = Open(file);
        var customers = Table(content, "Kunden");
        var orders = Table(content, "Bestellungen");

        // a changed, a deleted (with its order) and a new row; ids of the editor go on, those of the file do not
        Set(customers, 1, "Firma", "Neuer Name");
        Set(customers, 1, "Anschrift", "Weg 9\n50668 Köln");
        Remove(customers, 2);
        Remove(orders, 2);
        customers["rows"]!.AsArray().Add(new JsonObject { ["id"] = 5, ["v"] = new JsonObject { [FieldId(customers, "ID")] = 5, [FieldId(customers, "Firma")] = "Fünf" } });
        file = Save(file, content);
        Assert.Equal("[[1,1],[3,5]]", content["source"]!["tables"]![(string)customers["id"]!]!["rows"]!.ToJsonString());

        // the next save, in the same editor
        Set(customers, 5, "Umsatz", 7.5);
        Set(customers, 3, "Aktiv", true);
        file = Save(file, content);

        var (session, _) = AccessFiles.Read(file);
        using (session)
        {
            var rows = session.ReadRows("Kunden", RowQuery.All, 0, 10).OrderBy(r => r.Values[0]).Select(r => r.Values).ToList();
            Assert.Equal([1L, 3L, 4L, 5L], rows.Select(r => r[0]));
            Assert.Equal(["Neuer Name", "Firma 3", "Firma 4", "Fünf"], rows.Select(r => r[1]));
            Assert.Equal("Weg 9\r\n50668 Köln", rows[0][2]);
            Assert.Equal(7.5m, rows[3][4]);
            Assert.Equal(true, rows[1][5]);
            Assert.Equal(new Guid(3, 0, 0, [1, 2, 3, 4, 5, 6, 7, 8]), rows[1][7]);
            Assert.Equal(new byte[] { 1, 2, 4 }, rows[2][8]);
            Assert.Equal(9_007_199_254_740_996L, rows[1][9]);
            Assert.Equal("Seite#https://example.com/3#", rows[1][10]);
            Assert.Equal(6, session.AutoNumbers["Kunden"]);
            Assert.Equal(3, session.CountRows("Bestellungen", RowQuery.All));
            Assert.Equal("bleibt", session.ReadRows("Alt<1>", RowQuery.All, 0, 1)[0].Values[0]);
            Assert.True(session.Schema.Relationships.Single().CascadeDeletes);
            Assert.Equal("Firmenname", session.Schema.Table("Kunden")!.Field("Firma")!.Caption);
        }
    }

    [Fact]
    public void Design_changes_new_tables_relationships_and_queries_go_into_the_file()
    {
        var file = Sample();
        var content = Open(file);
        var customers = Table(content, "Kunden");
        customers["name"] = "Kundschaft";
        Field(customers, "Umsatz")["name"] = "Jahresumsatz";
        Field(customers, "Firma")["size"] = 80;
        customers["fields"]!.AsArray().Remove(Field(customers, "Seit"));
        customers["fields"]!.AsArray().Add(new JsonObject { ["id"] = "f90", ["name"] = "Rabatt", ["type"] = "number", ["numberSize"] = "double" });
        Set(customers, 3, "Rabatt", 0.15);
        content["tables"]!.AsArray().Add(JsonNode.Parse("""
            { "id": "t9", "name": "Orte", "primaryKey": ["f1"], "fields": [{ "id": "f1", "name": "PLZ", "type": "text", "size": 5 }, { "id": "f2", "name": "Ort", "type": "text", "size": 40, "indexed": "dup" }],
              "rows": [{ "id": 1, "v": { "f1": "50667", "f2": "Köln" } }, { "id": 7, "v": { "f1": "10115", "f2": "Berlin" } }] }
            """));
        var queries = content["queries"]!.AsArray();
        queries.Remove(queries.First(q => (string)q!["name"]! == "Weg damit"));
        queries[0]!["sql"] = "SELECT Kundschaft.Firma FROM Kundschaft WHERE Kundschaft.Jahresumsatz > 30;";
        queries.Add(new JsonObject { ["id"] = "q9", ["name"] = "Alle Orte", ["sql"] = "SELECT Orte.Ort FROM Orte ORDER BY Orte.Ort;" });
        file = Save(file, content);

        var again = Open(file);
        Assert.Equal(["Bestellungen", "Kundschaft", "Orte"], again["tables"]!.AsArray().Select(t => (string)t!["name"]!).Order());
        Assert.Equal(0.15, Value(Table(again, "Kundschaft"), 3, "Rabatt")!.GetValue<double>());
        Assert.Equal(["Alle Orte", "Große"], again["queries"]!.AsArray().Select(q => (string)q!["name"]!).Order());
        var (session, _) = AccessFiles.Read(file);
        using (session)
        {
            var table = session.Schema.Table("Kundschaft")!;
            Assert.Equal(80, table.Field("Firma")!.Size);
            Assert.Null(table.Field("Seit"));
            Assert.Equal(["ID"], table.PrimaryKeyFields);
            Assert.Equal("Kundschaft", session.Schema.Relationships.Single().PrimaryTable);
            Assert.Equal(2, session.RunQuery("Große").Rows.Count);
            Assert.Equal(FieldIndexing.Duplicates, session.Schema.Table("Orte")!.IndexingOf("Ort"));
        }

        // the same editor goes on: the new relationship, then without the table again
        content["relationships"]!.AsArray().Clear();
        content["tables"]!.AsArray().Remove(Table(content, "Orte"));
        queries.Remove(queries.First(q => (string)q!["name"]! == "Alle Orte"));
        again = Open(Save(file, content));
        Assert.Empty(again["relationships"]!.AsArray());
        Assert.Equal(["Bestellungen", "Kundschaft"], again["tables"]!.AsArray().Select(t => (string)t!["name"]!).Order());
    }

    [Fact]
    public void What_an_Access_file_cannot_take_is_refused_in_words()
    {
        var file = Sample();
        var locked = Open(file);
        Set(Table(locked, "Kunden"), 2, "Notiz", "anders");
        Assert.Contains("Notiz", Refused(file, locked), StringComparison.Ordinal);

        var lookup = Open(file);
        Field(Table(lookup, "Bestellungen"), "Menge")["lookup"] = new JsonObject { ["kind"] = "values", ["values"] = new JsonArray("1", "2") };
        Assert.Contains("Menge", Refused(file, lookup), StringComparison.Ordinal);

        var query = Open(file);
        query["queries"]!.AsArray().Add(new JsonObject { ["id"] = "q9", ["name"] = "Kaputt", ["sql"] = "SELECT FROM WHERE" });
        Assert.Contains("Kaputt", Refused(file, query), StringComparison.Ordinal);

        var stranger = Open(file);
        stranger.Remove("source");
        Refused(file, stranger);
    }

    [Fact]
    public void A_copy_keeps_every_value_and_a_new_file_never_holds_the_stand_in_of_a_picture()
    {
        var file = Sample();
        var content = Open(file);
        Set(Table(content, "Kunden"), 1, "Firma", "In der Kopie");
        var json = Handler.Normalize(content.ToJsonString()).Json!;
        foreach (var (extension, expected) in new[] { (".accdb", new byte[] { 1, 2, 1 }), (string.Empty, null) })
        {
            var copy = extension.Length > 0 ? Handler.SaveAs(file, json, extension).File : Kinds.Write(Handler, json, ".accdb", "Kopie");
            var (session, _) = AccessFiles.Read(copy);
            using (session)
            {
                var row = session.ReadRows("Kunden", RowQuery.All, 0, 10).First(r => Equals(r.Values[0], 1L)).Values;
                var at = session.Schema.Table("Kunden")!.Fields.ToList().FindIndex(f => f.Name == "Bild");
                Assert.Equal("In der Kopie", row[1]);
                Assert.Equal(expected, row[at]);
            }
        }

        var stale = Open(file);
        Remove(Table(stale, "Bestellungen"), 4);
        Assert.Throws<FormatException>(() => Handler.SaveAs(Save(file, stale), json, ".accdb"));
    }

    [Theory]
    [InlineData("jet4-types.mdb")]
    [InlineData("jet4-queries.mdb")]
    public void A_file_Access_made_opens_and_takes_a_new_table(string name)
    {
        var file = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", name));
        var content = Open(file);
        Assert.NotEmpty(content["tables"]!.AsArray());
        content["tables"]!.AsArray().Add(JsonNode.Parse("""{ "id": "t99", "name": "Neu hier", "fields": [{ "id": "f1", "name": "A", "type": "text" }], "rows": [{ "id": 1, "v": { "f1": "x" } }] }"""));
        var again = Open(Save(file, content));
        Assert.Equal("x", (string?)Value(Table(again, "Neu hier"), 1, "A"));
        Assert.Equal(content["queries"]!.AsArray().Count, again["queries"]!.AsArray().Count);
    }

    [Theory]
    [InlineData(".accdb")]
    [InlineData(".mdb")]
    public void Templates_become_new_Access_files_and_an_import_belongs_to_no_file(string extension)
    {
        foreach (var template in Handler.Templates)
        {
            var content = (JsonObject)JsonNode.Parse(Handler.Normalize(Handler.Create(template.Id, "de")).Json!)!;
            var file = Kinds.Write(Handler, content.ToJsonString(), extension, template.Id);
            var import = Kinds.Read(Handler, new MemoryStream(file), extension);
            Assert.True(import.Ok, template.Id + ": " + import.Error);
            var back = (JsonObject)JsonNode.Parse(import.Json!)!;
            Assert.Null(back["source"]);
            Assert.Equal(content["tables"]!.AsArray().Select(t => (string)t!["name"]! + t["rows"]!.AsArray().Count).Order(), back["tables"]!.AsArray().Select(t => (string)t!["name"]! + t["rows"]!.AsArray().Count).Order());
        }
    }
}
