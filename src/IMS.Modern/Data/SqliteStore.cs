using Microsoft.Data.Sqlite;
using System.Globalization;

namespace IMS.Modern.Data;

public sealed class SqliteStore : IImsStore
{
    private readonly string _path;
    private readonly string _connectionString;
    private bool _disposed;

    public string BackendName => "Local SQLite database";
    public string Location => _path;

    public SqliteStore(string path)
    {
        _path = Path.GetFullPath(path);
        Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
        _connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = _path,
            Mode = SqliteOpenMode.ReadWriteCreate,
            Cache = SqliteCacheMode.Shared,
            Pooling = true,
            ForeignKeys = true
        }.ToString();
    }

    private SqliteConnection Open()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        var connection = new SqliteConnection(_connectionString);
        connection.Open();
        using var pragma = connection.CreateCommand();
        pragma.CommandText = "PRAGMA foreign_keys=ON; PRAGMA busy_timeout=8000;";
        pragma.ExecuteNonQuery();
        return connection;
    }

    public void Initialize()
    {
        using var connection = Open();
        using (var pragma = connection.CreateCommand())
        {
            pragma.CommandText = "PRAGMA journal_mode=WAL; PRAGMA synchronous=FULL;";
            pragma.ExecuteNonQuery();
        }

        using var transaction = connection.BeginTransaction();
        foreach (var table in ImsSchema.Tables.Values)
        {
            var columns = table.Columns.Select(column =>
                $"\"{column}\" {SqlType(table, column)}{(column.Equals(table.KeyColumn, StringComparison.OrdinalIgnoreCase) ? " PRIMARY KEY" : "")}");
            var extraKey = string.IsNullOrEmpty(table.KeyColumn) ? "\"AuditId\" INTEGER PRIMARY KEY AUTOINCREMENT, " : "";
            using var command = connection.CreateCommand();
            command.Transaction = transaction;
            command.CommandText = $"CREATE TABLE IF NOT EXISTS \"{table.Name}\" ({extraKey}{string.Join(",", columns)});";
            command.ExecuteNonQuery();
        }
        using (var indexes = connection.CreateCommand())
        {
            indexes.Transaction = transaction;
            indexes.CommandText = "CREATE INDEX IF NOT EXISTS IX_Products_Name ON Products(ProductName);" +
                                  "CREATE INDEX IF NOT EXISTS IX_Sales_Date ON Sales(SaleDate);" +
                                  "CREATE INDEX IF NOT EXISTS IX_Purchases_Date ON Purchases(PurchaseDate);" +
                                  "CREATE INDEX IF NOT EXISTS IX_Inventory_Product ON Inventory(ProductID);" +
                                  "CREATE INDEX IF NOT EXISTS IX_SaleDetails_Product ON SaleDetails(ProductID);";
            indexes.ExecuteNonQuery();
        }
        transaction.Commit();
        SeedIfEmpty();
    }

    private static string SqlType(TableDefinition table, string column)
    {
        if (table.NumericColumns.Contains(column)) return "REAL";
        return "TEXT";
    }

    private void SeedIfEmpty()
    {
        if (Read("Categories").Count == 0)
        {
            var mutations = ImsSchema.SeedCategories.Select(line =>
            {
                var parts = line.Split('|');
                return new StoreMutation(MutationKind.Insert, "Categories", parts[0], new()
                {
                    ["CategoryID"] = parts[0], ["CategoryName"] = parts[1], ["Description"] = parts[2]
                });
            }).ToList();
            Apply(mutations);
        }
        if (Read("Settings").Count == 0)
        {
            var defaults = new Dictionary<string, string>
            {
                ["ShopName"] = "My Retail Shop", ["ShopAddress"] = "Main Street, Your City", ["ShopPhone"] = "0300-0000000",
                ["CurrencySymbol"] = "Rs.", ["TaxEnabled"] = "No", ["TaxRate"] = "0",
                ["SystemVersion"] = "1.1.0", ["LastProductNo"] = "0", ["LastCategoryNo"] = "7",
                ["LastSupplierNo"] = "0", ["LastCustomerNo"] = "0", ["LastSaleNo"] = "0", ["LastInvoiceNo"] = "0",
                ["LastSaleDetailNo"] = "0", ["LastPurchaseNo"] = "0", ["LastPurchaseDetailNo"] = "0",
                ["LastMovementNo"] = "0", ["LastExpenseNo"] = "0", ["LastUserNo"] = "0",
                ["RememberedUser"] = "", ["LastBackupDate"] = "", ["HideSheets"] = "Yes",
                ["AutoSave"] = "Yes", ["AutoBackup"] = "Yes", ["InvoiceFooter"] = "Thank you for shopping with us!",
                ["BackupFolder"] = "", ["AppMode"] = "No"
            };
            Apply(defaults.Select(x => new StoreMutation(MutationKind.Insert, "Settings", x.Key,
                new() { ["SettingKey"] = x.Key, ["SettingValue"] = x.Value })).ToList());
        }
    }

    public List<Dictionary<string, object?>> Read(string tableName)
    {
        var table = ImsSchema.Get(tableName);
        using var connection = Open();
        using var command = connection.CreateCommand();
        command.CommandText = $"SELECT {string.Join(",", table.Columns.Select(c => $"\"{c}\""))} FROM \"{table.Name}\";";
        using var reader = command.ExecuteReader();
        var rows = new List<Dictionary<string, object?>>();
        while (reader.Read())
        {
            var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < table.Columns.Length; i++)
                row[table.Columns[i]] = reader.IsDBNull(i) ? null : ConvertValue(reader.GetValue(i), table, table.Columns[i]);
            rows.Add(row);
        }
        return rows;
    }

    private static object? ConvertValue(object value, TableDefinition table, string column)
    {
        if (table.NumericColumns.Contains(column))
            return Convert.ToDouble(value, CultureInfo.InvariantCulture);
        if (table.DateColumns.Contains(column) && DateTime.TryParse(Convert.ToString(value), CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeLocal, out var date)) return date;
        return value;
    }

    public void Apply(IReadOnlyList<StoreMutation> mutations)
    {
        if (mutations.Count == 0) return;
        using var connection = Open();
        using var transaction = connection.BeginTransaction();
        foreach (var mutation in mutations)
        {
            var table = ImsSchema.Get(mutation.Table);
            using var command = connection.CreateCommand();
            command.Transaction = transaction;
            if (mutation.Kind == MutationKind.Insert)
            {
                var columns = mutation.Values.Keys.Where(c => table.Columns.Contains(c, StringComparer.OrdinalIgnoreCase)).ToArray();
                if (columns.Length == 0) continue;
                command.CommandText = $"INSERT INTO \"{table.Name}\" ({string.Join(",", columns.Select(c => $"\"{c}\""))}) VALUES ({string.Join(",", columns.Select((_, i) => $"$p{i}"))});";
                for (var i = 0; i < columns.Length; i++)
                    command.Parameters.AddWithValue($"$p{i}", ToDb(mutation.Values[columns[i]]));
            }
            else if (mutation.Kind == MutationKind.Update)
            {
                if (string.IsNullOrWhiteSpace(table.KeyColumn)) throw new InvalidOperationException($"{table.Name} cannot be updated by row key.");
                var columns = mutation.Values.Keys.Where(c => table.Columns.Contains(c, StringComparer.OrdinalIgnoreCase) &&
                    !c.Equals(table.KeyColumn, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (columns.Length == 0) continue;
                command.CommandText = $"UPDATE \"{table.Name}\" SET {string.Join(",", columns.Select((c, i) => $"\"{c}\"=$p{i}"))} WHERE \"{table.KeyColumn}\"=$key;";
                for (var i = 0; i < columns.Length; i++) command.Parameters.AddWithValue($"$p{i}", ToDb(mutation.Values[columns[i]]));
                command.Parameters.AddWithValue("$key", mutation.Key);
            }
            else
            {
                if (string.IsNullOrWhiteSpace(table.KeyColumn)) throw new InvalidOperationException($"{table.Name} rows cannot be deleted from this interface.");
                command.CommandText = $"DELETE FROM \"{table.Name}\" WHERE \"{table.KeyColumn}\"=$key;";
                command.Parameters.AddWithValue("$key", mutation.Key);
            }
            command.ExecuteNonQuery();
        }
        transaction.Commit();
    }

    private static object ToDb(object? value) => value switch
    {
        null => DBNull.Value,
        DateTime dt => dt.ToString("yyyy-MM-ddTHH:mm:ss.fffffff", CultureInfo.InvariantCulture),
        bool b => b ? "Yes" : "No",
        decimal d => (double)d,
        _ => value
    };

    public string CreateBackup(string backupDirectory)
    {
        Directory.CreateDirectory(backupDirectory);
        string target = Path.Combine(backupDirectory, $"IMS_SQLite_{DateTime.Now:yyyy-MM-dd_HHmmss}_{Guid.NewGuid():N}.db");
        using var source = Open();
        var destinationConnectionString = new SqliteConnectionStringBuilder
        {
            DataSource = target,
            Mode = SqliteOpenMode.ReadWriteCreate,
            ForeignKeys = true,
            Pooling = false
        }.ToString();
        using var destination = new SqliteConnection(destinationConnectionString);
        destination.Open();
        source.BackupDatabase(destination);
        return target;
    }

    public void Dispose()
    {
        _disposed = true;
        SqliteConnection.ClearAllPools();
    }
}
