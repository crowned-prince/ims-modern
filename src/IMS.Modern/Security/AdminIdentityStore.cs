using Microsoft.Data.Sqlite;

namespace IMS.Modern.Security;

/// <summary>
/// Stores the primary IMS administrator credential once per Windows profile.
/// The password is never stored in plaintext. The same salted PBKDF2 verifier
/// is mirrored into each connected business store's Users row so the legacy
/// workbook login can use the same credential as well.
/// </summary>
public sealed record AdminIdentity(string Username, string PasswordHash, string FullName, string Status);

public sealed class AdminIdentityStore
{
    private readonly string _path;
    private readonly string _connectionString;

    public AdminIdentityStore()
    {
        string folder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "IMS Modern", "Identity");
        Directory.CreateDirectory(folder);
        _path = Path.Combine(folder, "ims-admin-identity.db");
        _connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = _path,
            Mode = SqliteOpenMode.ReadWriteCreate,
            Pooling = true,
            DefaultTimeout = 8
        }.ToString();
    }

    private SqliteConnection Open()
    {
        var connection = new SqliteConnection(_connectionString);
        connection.Open();
        using var command = connection.CreateCommand();
        command.CommandText = "PRAGMA busy_timeout=8000; PRAGMA synchronous=FULL;";
        command.ExecuteNonQuery();
        return connection;
    }

    public void Initialize()
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            CREATE TABLE IF NOT EXISTS PrimaryAdmin (
                Id INTEGER NOT NULL PRIMARY KEY CHECK (Id = 1),
                Username TEXT NOT NULL COLLATE NOCASE UNIQUE,
                PasswordHash TEXT NOT NULL,
                FullName TEXT NOT NULL,
                Status TEXT NOT NULL,
                UpdatedAt TEXT NOT NULL
            );
            """;
        command.ExecuteNonQuery();
    }

    public AdminIdentity? Get()
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT Username, PasswordHash, FullName, Status FROM PrimaryAdmin WHERE Id=1;";
        using var reader = command.ExecuteReader();
        return reader.Read()
            ? new AdminIdentity(reader.GetString(0), reader.GetString(1), reader.GetString(2), reader.GetString(3))
            : null;
    }

    public bool TryCreate(AdminIdentity identity)
    {
        using var connection = Open();
        using var transaction = connection.BeginTransaction();
        using var command = connection.CreateCommand();
        command.Transaction = transaction;
        command.CommandText = """
            INSERT OR IGNORE INTO PrimaryAdmin(Id, Username, PasswordHash, FullName, Status, UpdatedAt)
            VALUES(1, $username, $hash, $fullName, $status, $updatedAt);
            """;
        AddParameters(command, identity);
        int changed = command.ExecuteNonQuery();
        transaction.Commit();
        return changed == 1;
    }

    public void Update(AdminIdentity identity)
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = """
            UPDATE PrimaryAdmin
            SET Username=$username, PasswordHash=$hash, FullName=$fullName,
                Status=$status, UpdatedAt=$updatedAt
            WHERE Id=1;
            """;
        AddParameters(command, identity);
        if (command.ExecuteNonQuery() != 1)
            throw new InvalidOperationException("The shared administrator identity is not initialized.");
    }

    public void DeleteIfUsernameMatches(string username)
    {
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = "DELETE FROM PrimaryAdmin WHERE Id=1 AND Username=$username;";
        command.Parameters.AddWithValue("$username", username);
        command.ExecuteNonQuery();
    }

    public string Location => _path;

    private static void AddParameters(SqliteCommand command, AdminIdentity identity)
    {
        command.Parameters.AddWithValue("$username", identity.Username);
        command.Parameters.AddWithValue("$hash", identity.PasswordHash);
        command.Parameters.AddWithValue("$fullName", identity.FullName);
        command.Parameters.AddWithValue("$status", identity.Status);
        command.Parameters.AddWithValue("$updatedAt", DateTimeOffset.UtcNow.ToString("O"));
    }
}
