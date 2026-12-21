using System.Globalization;

namespace Xlide.Vbe.Core.Library;

/// <summary>The kinds of code the library keeps, as stored.</summary>
public static class LibraryKinds
{
    /// <summary>A VBA module's code: a standard module, class or document module's text.</summary>
    public const string Vba = "vba";

    /// <summary>A defined name or LAMBDA: what it refers to, a formula.</summary>
    public const string Name = "name";

    /// <summary>A Power Query query's M.</summary>
    public const string PowerQuery = "pq";

    /// <summary>The code of a Python in Excel cell.</summary>
    public const string Python = "python";

    /// <summary>An Office Script's TypeScript.</summary>
    public const string Script = "script";

    public static readonly IReadOnlyList<string> All = [Vba, Name, PowerQuery, Python, Script];

    public static bool IsKnown(string? kind) => kind is not null && All.Contains(kind, StringComparer.Ordinal);

    /// <summary>How the editor names a kind.</summary>
    public static string Label(string kind) => kind switch
    {
        Vba => "VBA",
        Name => "Name",
        PowerQuery => "Power Query",
        Python => "Python",
        Script => "Office Script",
        _ => kind,
    };
}

/// <summary>One item in the library.</summary>
/// <param name="Source">Where it was saved from (a workbook, OneDrive), so its origin can be found again.</param>
/// <param name="Versions">How many earlier texts are kept for it.</param>
public sealed record LibraryItem(
    long Id,
    string Kind,
    string Name,
    string Content,
    string Description,
    string Source,
    string Created,
    string Modified,
    int Versions);

/// <summary>An earlier text of an item, kept when the item was saved over.</summary>
public sealed record LibraryVersion(long Id, long ItemId, string Content, string Saved);

/*
 * THE CODE LIBRARY: code kept in a local SQLite database, apart from any workbook.
 *
 * A workbook holds its own VBA, names, queries and Python; an Office Script lives in OneDrive. The
 * library holds copies of any of them under a name of the developer's choosing, so a LAMBDA or a
 * module written once can be put into the next workbook without opening the last one. Each kind
 * has its own names: a VBA module and a name may both be called Tools.
 *
 * Saving over an item keeps the text it held as a version, so nothing saved is lost to a later
 * save. The database is one file per Windows user (%LOCALAPPDATA%\xlide\library.db); the
 * schema's version is in user_version, so a later change can move an older file forward.
 */
public sealed class CodeLibrary : IDisposable
{
    public const string FileName = "library.db";

    /// <summary>The schema this code writes.</summary>
    public const int SchemaVersion = 1;

    /// <summary>The most earlier texts kept per item; the oldest go first.</summary>
    public const int MaxVersionsPerItem = 50;

    public const int MaxNameLength = 255;

    private readonly SqliteDatabase _database;
    private readonly Func<DateTime> _clock;

    private CodeLibrary(SqliteDatabase database, Func<DateTime> clock)
    {
        _database = database;
        _clock = clock;
    }

    public string Path { get; private init; } = string.Empty;

    /// <summary>Opens the library at <paramref name="path"/>, making it on first use.</summary>
    public static CodeLibrary Open(string path, Func<DateTime>? clock = null)
    {
        var database = SqliteDatabase.Open(path);
        try
        {
            var library = new CodeLibrary(database, clock ?? (() => DateTime.UtcNow)) { Path = path };
            library.Migrate();
            return library;
        }
        catch
        {
            database.Dispose();
            throw;
        }
    }

    private void Migrate()
    {
        var version = _database.Query("PRAGMA user_version", row => row.Number(0)).FirstOrDefault();
        if (version > SchemaVersion)
        {
            throw new SqliteException($"The library was written by a newer xlide (schema {version}; this one reads {SchemaVersion}). It was left untouched.");
        }

        _database.Execute("PRAGMA foreign_keys = ON");
        // WAL lets a second Office read while another writes.
        _database.Query("PRAGMA journal_mode = WAL", row => row.Text(0));
        if (version == SchemaVersion)
        {
            return;
        }

        _database.InTransaction(() =>
        {
            _database.Execute("""
                CREATE TABLE IF NOT EXISTS items (
                    id INTEGER PRIMARY KEY,
                    kind TEXT NOT NULL,
                    name TEXT NOT NULL COLLATE NOCASE,
                    content TEXT NOT NULL,
                    description TEXT NOT NULL DEFAULT '',
                    source TEXT NOT NULL DEFAULT '',
                    created TEXT NOT NULL,
                    modified TEXT NOT NULL,
                    UNIQUE (kind, name)
                )
                """);
            _database.Execute("""
                CREATE TABLE IF NOT EXISTS versions (
                    id INTEGER PRIMARY KEY,
                    item_id INTEGER NOT NULL REFERENCES items (id) ON DELETE CASCADE,
                    content TEXT NOT NULL,
                    saved TEXT NOT NULL
                )
                """);
            _database.Execute("CREATE INDEX IF NOT EXISTS versions_by_item ON versions (item_id, id)");
            _database.Execute($"PRAGMA user_version = {SchemaVersion}");
            return 0;
        });
    }

    private const string ItemColumns =
        "i.id, i.kind, i.name, i.content, i.description, i.source, i.created, i.modified, (SELECT COUNT(*) FROM versions v WHERE v.item_id = i.id)";

    private static LibraryItem ReadItem(SqliteRow row) => new(
        row.Number(0), row.Text(1), row.Text(2), row.Text(3), row.Text(4), row.Text(5), row.Text(6), row.Text(7), (int)row.Number(8));

    /// <summary>Every item, by kind and then name.</summary>
    public IReadOnlyList<LibraryItem> List() =>
        _database.Query($"SELECT {ItemColumns} FROM items i ORDER BY i.kind, i.name COLLATE NOCASE", ReadItem);

    public LibraryItem? Get(long id) =>
        _database.Query($"SELECT {ItemColumns} FROM items i WHERE i.id = ?", ReadItem, id).FirstOrDefault();

    public LibraryItem? Find(string kind, string name) =>
        _database.Query($"SELECT {ItemColumns} FROM items i WHERE i.kind = ? AND i.name = ?", ReadItem, kind, name.Trim()).FirstOrDefault();

    /// <summary>
    /// Saves code under a kind and name: a new item, or, when the kind already has that name, the
    /// same item with its old text kept as a version. A description or source left null keeps the
    /// item's own. Returns the item as it now stands.
    /// </summary>
    public LibraryItem Save(string kind, string name, string content, string? description = null, string? source = null)
    {
        var trimmed = CheckName(kind, name);
        var now = Stamp();
        content = Normalize(content);
        return _database.InTransaction(() =>
        {
            var existing = Find(kind, trimmed);
            if (existing is null)
            {
                _database.Execute(
                    "INSERT INTO items (kind, name, content, description, source, created, modified) VALUES (?, ?, ?, ?, ?, ?, ?)",
                    kind, trimmed, content, description ?? string.Empty, source ?? string.Empty, now, now);
                return Get(_database.LastInsertRowId)!;
            }

            KeepVersion(existing, content);
            _database.Execute(
                "UPDATE items SET content = ?, description = ?, source = ?, modified = ? WHERE id = ?",
                content, description ?? existing.Description, source ?? existing.Source, now, existing.Id);
            return Get(existing.Id)!;
        });
    }

    /// <summary>Changes an item's code, keeping the text it held as a version. Null when there is no such item.</summary>
    public LibraryItem? Update(long id, string content, string? description = null)
    {
        content = Normalize(content);
        return _database.InTransaction(() =>
        {
            var existing = Get(id);
            if (existing is null)
            {
                return null;
            }

            if (existing.Content == content && (description is null || description == existing.Description))
            {
                return existing;
            }

            KeepVersion(existing, content);
            _database.Execute("UPDATE items SET content = ?, description = ?, modified = ? WHERE id = ?",
                content, description ?? existing.Description, Stamp(), id);
            return Get(id);
        });
    }

    /// <summary>Renames an item within its kind. Throws when the kind already has the new name.</summary>
    public LibraryItem? Rename(long id, string newName)
    {
        return _database.InTransaction(() =>
        {
            var existing = Get(id);
            if (existing is null)
            {
                return null;
            }

            var trimmed = CheckName(existing.Kind, newName);
            var clash = Find(existing.Kind, trimmed);
            if (clash is not null && clash.Id != id)
            {
                throw new ArgumentException($"The library already has a {LibraryKinds.Label(existing.Kind)} item called '{clash.Name}'.");
            }

            _database.Execute("UPDATE items SET name = ?, modified = ? WHERE id = ?", trimmed, Stamp(), id);
            return Get(id);
        });
    }

    /// <summary>Removes an item and its versions. False when there was no such item.</summary>
    public bool Delete(long id) => _database.Execute("DELETE FROM items WHERE id = ?", id) > 0;

    /// <summary>An item's earlier texts, newest first.</summary>
    public IReadOnlyList<LibraryVersion> Versions(long id) =>
        _database.Query("SELECT id, item_id, content, saved FROM versions WHERE item_id = ? ORDER BY id DESC",
            row => new LibraryVersion(row.Number(0), row.Number(1), row.Text(2), row.Text(3)), id);

    /// <summary>Puts an earlier text back as the item's code; the text it replaces becomes a version in turn.</summary>
    public LibraryItem? Restore(long id, long versionId)
    {
        var version = Versions(id).FirstOrDefault(one => one.Id == versionId);
        return version is null ? null : Update(id, version.Content);
    }

    private void KeepVersion(LibraryItem existing, string incoming)
    {
        if (existing.Content == incoming)
        {
            return;
        }

        _database.Execute("INSERT INTO versions (item_id, content, saved) VALUES (?, ?, ?)", existing.Id, existing.Content, existing.Modified);
        _database.Execute(
            "DELETE FROM versions WHERE item_id = ? AND id NOT IN (SELECT id FROM versions WHERE item_id = ? ORDER BY id DESC LIMIT ?)",
            existing.Id, existing.Id, MaxVersionsPerItem);
    }

    private static string CheckName(string kind, string name)
    {
        if (!LibraryKinds.IsKnown(kind))
        {
            throw new ArgumentException($"'{kind}' is not a kind the library keeps.");
        }

        var trimmed = (name ?? string.Empty).Trim();
        if (trimmed.Length == 0)
        {
            throw new ArgumentException("A library item needs a name.");
        }

        if (trimmed.Length > MaxNameLength)
        {
            throw new ArgumentException($"A library item's name can be at most {MaxNameLength} characters.");
        }

        if (trimmed.Any(char.IsControl))
        {
            throw new ArgumentException("A library item's name cannot hold a line break or other control character.");
        }

        return trimmed;
    }

    /// <summary>Line endings as the library keeps them: LF.</summary>
    public static string Normalize(string? text) => (text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');

    private string Stamp() => _clock().ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);

    public void Dispose() => _database.Dispose();
}
