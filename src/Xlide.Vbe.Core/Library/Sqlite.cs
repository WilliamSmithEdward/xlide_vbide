using System.Runtime.InteropServices;

namespace Xlide.Vbe.Core.Library;

/*
 * SQLITE, from the copy Windows ships: winsqlite3.dll in System32 (and SysWOW64 for 32-bit
 * Office), present on every Windows 10 and 11. Using it means no native library to carry, nothing
 * to load beside the add-in, and nothing the ahead-of-time compiler cannot see through: a handful
 * of entry points called directly. Its exports use the Windows calling convention, which is what
 * LibraryImport assumes.
 *
 * Only what the code library needs is here: open, run a statement, bind text and integers, read
 * text and integers back. Every string crosses as UTF-8.
 */
internal static partial class SqliteNative
{
    private const string Library = "winsqlite3.dll";

    public const int Ok = 0;
    public const int Row = 100;
    public const int Done = 101;

    public const int OpenReadWrite = 0x00000002;
    public const int OpenCreate = 0x00000004;
    public const int OpenFullMutex = 0x00010000;

    public const int TypeNull = 5;

    /// <summary>SQLITE_TRANSIENT: SQLite copies the text, so the buffer may go when the call returns.</summary>
    public static readonly nint Transient = -1;

    [LibraryImport(Library, EntryPoint = "sqlite3_open_v2", StringMarshalling = StringMarshalling.Utf8)]
    public static partial int Open(string fileName, out nint database, int flags, nint vfs);

    [LibraryImport(Library, EntryPoint = "sqlite3_close_v2")]
    public static partial int Close(nint database);

    [LibraryImport(Library, EntryPoint = "sqlite3_errmsg")]
    public static partial nint ErrorMessage(nint database);

    [LibraryImport(Library, EntryPoint = "sqlite3_busy_timeout")]
    public static partial int BusyTimeout(nint database, int milliseconds);

    [LibraryImport(Library, EntryPoint = "sqlite3_prepare_v2")]
    public static partial int Prepare(nint database, byte[] sql, int length, out nint statement, nint tail);

    [LibraryImport(Library, EntryPoint = "sqlite3_step")]
    public static partial int Step(nint statement);

    [LibraryImport(Library, EntryPoint = "sqlite3_finalize")]
    public static partial int Finalize(nint statement);

    [LibraryImport(Library, EntryPoint = "sqlite3_bind_text")]
    public static partial int BindText(nint statement, int index, byte[] text, int length, nint destructor);

    [LibraryImport(Library, EntryPoint = "sqlite3_bind_int64")]
    public static partial int BindInt64(nint statement, int index, long value);

    [LibraryImport(Library, EntryPoint = "sqlite3_bind_null")]
    public static partial int BindNull(nint statement, int index);

    [LibraryImport(Library, EntryPoint = "sqlite3_column_text")]
    public static partial nint ColumnText(nint statement, int column);

    [LibraryImport(Library, EntryPoint = "sqlite3_column_bytes")]
    public static partial int ColumnBytes(nint statement, int column);

    [LibraryImport(Library, EntryPoint = "sqlite3_column_int64")]
    public static partial long ColumnInt64(nint statement, int column);

    [LibraryImport(Library, EntryPoint = "sqlite3_column_type")]
    public static partial int ColumnType(nint statement, int column);

    [LibraryImport(Library, EntryPoint = "sqlite3_changes")]
    public static partial int Changes(nint database);

    [LibraryImport(Library, EntryPoint = "sqlite3_last_insert_rowid")]
    public static partial long LastInsertRowId(nint database);
}

/// <summary>A failure SQLite reported, in its own words.</summary>
public sealed class SqliteException(string message) : Exception(message);

/// <summary>One open SQLite database file. Not thread-safe: one owner calls it.</summary>
public sealed class SqliteDatabase : IDisposable
{
    private nint _handle;

    private SqliteDatabase(nint handle)
    {
        _handle = handle;
    }

    /// <summary>Opens the file, making it (and its folder) when it is not there yet.</summary>
    public static SqliteDatabase Open(string path)
    {
        var folder = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(folder))
        {
            Directory.CreateDirectory(folder);
        }

        var result = SqliteNative.Open(path, out var handle,
            SqliteNative.OpenReadWrite | SqliteNative.OpenCreate | SqliteNative.OpenFullMutex, 0);
        if (result != SqliteNative.Ok)
        {
            var message = handle != 0 ? Utf8(SqliteNative.ErrorMessage(handle)) : $"error {result}";
            if (handle != 0)
            {
                _ = SqliteNative.Close(handle);
            }

            throw new SqliteException($"The database {path} could not be opened: {message}");
        }

        // Another process (a second Office) may hold the file a moment: wait rather than fail.
        _ = SqliteNative.BusyTimeout(handle, 3000);
        return new SqliteDatabase(handle);
    }

    /// <summary>Runs a statement that returns no rows. Returns how many rows it changed.</summary>
    public int Execute(string sql, params object?[] parameters)
    {
        using var statement = Prepare(sql, parameters);
        var step = SqliteNative.Step(statement.Handle);
        if (step is not SqliteNative.Done and not SqliteNative.Row)
        {
            throw Failure(sql);
        }

        return SqliteNative.Changes(Handle);
    }

    /// <summary>Runs a query and reads each row with <paramref name="read"/>.</summary>
    public List<T> Query<T>(string sql, Func<SqliteRow, T> read, params object?[] parameters)
    {
        using var statement = Prepare(sql, parameters);
        var rows = new List<T>();
        while (true)
        {
            var step = SqliteNative.Step(statement.Handle);
            if (step == SqliteNative.Done)
            {
                return rows;
            }

            if (step != SqliteNative.Row)
            {
                throw Failure(sql);
            }

            rows.Add(read(new SqliteRow(statement.Handle)));
        }
    }

    public long LastInsertRowId => SqliteNative.LastInsertRowId(Handle);

    /// <summary>Runs <paramref name="work"/> as one transaction: all of it, or none of it.</summary>
    public T InTransaction<T>(Func<T> work)
    {
        Execute("BEGIN IMMEDIATE");
        try
        {
            var result = work();
            Execute("COMMIT");
            return result;
        }
        catch
        {
            Execute("ROLLBACK");
            throw;
        }
    }

    private nint Handle => _handle != 0 ? _handle : throw new ObjectDisposedException(nameof(SqliteDatabase));

    private Statement Prepare(string sql, object?[] parameters)
    {
        var bytes = System.Text.Encoding.UTF8.GetBytes(sql);
        if (SqliteNative.Prepare(Handle, bytes, bytes.Length, out var handle, 0) != SqliteNative.Ok)
        {
            throw Failure(sql);
        }

        var statement = new Statement(handle);
        try
        {
            for (var i = 0; i < parameters.Length; i++)
            {
                var result = parameters[i] switch
                {
                    null => SqliteNative.BindNull(handle, i + 1),
                    string text => BindText(handle, i + 1, text),
                    int number => SqliteNative.BindInt64(handle, i + 1, number),
                    long number => SqliteNative.BindInt64(handle, i + 1, number),
                    bool flag => SqliteNative.BindInt64(handle, i + 1, flag ? 1 : 0),
                    var other => throw new ArgumentException($"A {other.GetType().Name} cannot be bound."),
                };
                if (result != SqliteNative.Ok)
                {
                    throw Failure(sql);
                }
            }
        }
        catch
        {
            statement.Dispose();
            throw;
        }

        return statement;
    }

    private static int BindText(nint statement, int index, string text)
    {
        var bytes = System.Text.Encoding.UTF8.GetBytes(text);
        return SqliteNative.BindText(statement, index, bytes, bytes.Length, SqliteNative.Transient);
    }

    private SqliteException Failure(string sql) =>
        new($"{Utf8(SqliteNative.ErrorMessage(Handle))} (in: {(sql.Length > 80 ? sql[..80] + "..." : sql)})");

    internal static string Utf8(nint text) => text == 0 ? string.Empty : Marshal.PtrToStringUTF8(text) ?? string.Empty;

    public void Dispose()
    {
        if (_handle != 0)
        {
            _ = SqliteNative.Close(_handle);
            _handle = 0;
        }
    }

    private sealed class Statement(nint handle) : IDisposable
    {
        public nint Handle { get; private set; } = handle;

        public void Dispose()
        {
            if (Handle != 0)
            {
                _ = SqliteNative.Finalize(Handle);
                Handle = 0;
            }
        }
    }
}

/// <summary>The row a query is on: read it before the next step.</summary>
public readonly struct SqliteRow
{
    private readonly nint _statement;

    internal SqliteRow(nint statement)
    {
        _statement = statement;
    }

    public string Text(int column)
    {
        var pointer = SqliteNative.ColumnText(_statement, column);
        if (pointer == 0)
        {
            return string.Empty;
        }

        var length = SqliteNative.ColumnBytes(_statement, column);
        unsafe
        {
            return System.Text.Encoding.UTF8.GetString((byte*)pointer, length);
        }
    }

    public long Number(int column) => SqliteNative.ColumnInt64(_statement, column);

    public bool IsNull(int column) => SqliteNative.ColumnType(_statement, column) == SqliteNative.TypeNull;
}
