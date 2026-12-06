using System.Globalization;
using System.Runtime.InteropServices;

namespace IMS.Modern.Data;

/// <summary>
/// Reads and writes the exact ListObject/table names exported from the user's IMS.xlsm.
/// A private Excel instance is created with AutomationSecurity=ForceDisable so the
/// legacy Workbook_Open event does not launch the old UserForms and no workbook macro
/// can be invoked by the modern front end. The VBA project is left unchanged.
/// </summary>
public sealed class ExcelComStore : IImsStore
{
    private dynamic? _excel;
    private dynamic? _workbook;
    private bool _disposed;
    private bool _faulted;

    public string BackendName => "Connected Excel workbook";
    public string Location { get; }

    public ExcelComStore(string workbookPath)
    {
        Location = Path.GetFullPath(workbookPath);
        if (!File.Exists(Location)) throw new FileNotFoundException("The selected IMS workbook was not found.", Location);
        if (!Location.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Select your macro-enabled IMS workbook (.xlsm).");
    }

    public void Initialize()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException("Excel connection is available on Windows only.");
        var excelType = Type.GetTypeFromProgID("Excel.Application", throwOnError: false);
        if (excelType is null) throw new InvalidOperationException("Microsoft Excel was not found. Choose the Local SQLite database option on computers without Excel.");

        try
        {
            _excel = Activator.CreateInstance(excelType) ?? throw new InvalidOperationException("Excel could not be started.");
            _excel.AutomationSecurity = 3; // ForceDisable: the legacy VBA project is not run by this connector.
            _excel.Visible = false;
            _excel.DisplayAlerts = false;
            _excel.AskToUpdateLinks = false;
            OpenWorkbook();
            ValidateWorkbookSchema();
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    private void OpenWorkbook()
    {
        dynamic workbooks = _excel.Workbooks;
        object?[] args =
        [
            Location, 0, false, Type.Missing, Type.Missing, Type.Missing,
            true, Type.Missing, Type.Missing, false, false, Type.Missing,
            false, true, 0
        ];
        try
        {
            _workbook = workbooks.Open(
                args[0]!, args[1]!, args[2]!, args[3]!, args[4]!, args[5]!, args[6]!,
                args[7]!, args[8]!, args[9]!, args[10]!, args[11]!, args[12]!, args[13]!, args[14]!);
        }
        finally { ReleaseCom(workbooks); }

        if ((bool)_workbook.ReadOnly)
            throw new IOException("Excel opened the workbook as read-only. Close the workbook in other Excel windows and try again.");
    }

    private void ValidateWorkbookSchema()
    {
        foreach (var def in ImsSchema.Tables.Values)
        {
            dynamic sheet = _workbook.Worksheets[def.SheetName];
            dynamic table = sheet.ListObjects[def.ExcelTableName];
            try
            {
                int actualCount = (int)table.ListColumns.Count;
                if (actualCount != def.Columns.Length)
                    throw new InvalidDataException($"The table {def.ExcelTableName} has {actualCount} columns; this IMS version expects {def.Columns.Length}. No data was changed.");
                for (int i = 0; i < def.Columns.Length; i++)
                {
                    dynamic col = table.ListColumns[i + 1];
                    try
                    {
                        string actualName = Convert.ToString(col.Name, CultureInfo.InvariantCulture) ?? "";
                        if (!actualName.Equals(def.Columns[i], StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException($"Column {i + 1} of {def.ExcelTableName} is '{actualName}', but '{def.Columns[i]}' is expected. No data was changed.");
                    }
                    finally { ReleaseCom(col); }
                }
            }
            finally { ReleaseCom(table); ReleaseCom(sheet); }
        }
    }

    public List<Dictionary<string, object?>> Read(string tableName)
    {
        EnsureConnected();
        var def = ImsSchema.Get(tableName);
        dynamic? sheet = null, table = null, body = null;
        try
        {
            sheet = _workbook.Worksheets[def.SheetName];
            table = sheet.ListObjects[def.ExcelTableName];
            body = table.DataBodyRange;
            if (body is null) return [];

            object? raw = body.Value2;
            int rowCount = (int)body.Rows.Count;
            int colCount = (int)body.Columns.Count;
            var rows = new List<Dictionary<string, object?>>();

            for (int r = 1; r <= rowCount; r++)
            {
                var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                bool hasData = false;
                for (int c = 1; c <= colCount; c++)
                {
                    object? value = GetArrayValue(raw, r, c, rowCount, colCount);
                    var column = def.Columns[c - 1];
                    value = ConvertFromExcel(value, def, column);
                    if (value is not null && !string.IsNullOrWhiteSpace(Convert.ToString(value, CultureInfo.InvariantCulture))) hasData = true;
                    row[column] = value;
                }
                if (hasData) rows.Add(row);
            }
            return rows;
        }
        finally
        {
            ReleaseCom(body); ReleaseCom(table); ReleaseCom(sheet);
        }
    }

    private static object? GetArrayValue(object? raw, int row, int col, int rows, int cols)
    {
        if (raw is Array array)
        {
            var lower0 = array.GetLowerBound(0);
            var lower1 = array.Rank > 1 ? array.GetLowerBound(1) : 0;
            if (array.Rank == 2) return array.GetValue(lower0 + row - 1, lower1 + col - 1);
            if (array.Rank == 1 && cols == 1) return array.GetValue(lower0 + row - 1);
        }
        return rows == 1 && cols == 1 ? raw : null;
    }

    private static object? ConvertFromExcel(object? value, TableDefinition def, string column)
    {
        if (value is null) return null;
        if (def.NumericColumns.Contains(column))
        {
            if (double.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var number)) return number;
            return 0d;
        }
        if (def.DateColumns.Contains(column))
        {
            if (value is DateTime date) return date;
            if (double.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var oa))
            {
                try { return DateTime.FromOADate(oa); } catch { return null; }
            }
            if (DateTime.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), CultureInfo.CurrentCulture, DateTimeStyles.AssumeLocal, out var parsed)) return parsed;
            return null;
        }
        return Convert.ToString(value, CultureInfo.InvariantCulture);
    }

    public void Apply(IReadOnlyList<StoreMutation> mutations)
    {
        EnsureConnected();
        if (mutations.Count == 0) return;

        // Excel ListObject edits are not transactional. Save a recoverable copy before
        // each logical batch so an exception can restore the last committed workbook.
        string checkpoint = Path.Combine(Path.GetTempPath(), $"IMS_rollback_{Guid.NewGuid():N}.xlsm");
        _workbook.SaveCopyAs(checkpoint);
        try
        {
            foreach (var mutation in mutations)
            {
                var def = ImsSchema.Get(mutation.Table);
                dynamic sheet = _workbook.Worksheets[def.SheetName];
                dynamic table = sheet.ListObjects[def.ExcelTableName];
                try
                {
                    switch (mutation.Kind)
                    {
                        case MutationKind.Insert:
                            InsertRow(table, def, mutation.Values);
                            break;
                        case MutationKind.Update:
                            UpdateRow(table, def, mutation.Key, mutation.Values);
                            break;
                        case MutationKind.Delete:
                            DeleteRow(table, def, mutation.Key);
                            break;
                        default:
                            throw new InvalidOperationException("Unsupported Excel table operation.");
                    }
                }
                finally { ReleaseCom(table); ReleaseCom(sheet); }
            }
            _workbook.Save();
            try { File.Delete(checkpoint); } catch { /* A stale recovery file is safer than risking a committed batch. */ }
        }
        catch (Exception ex)
        {
            try
            {
                try { _workbook.Close(false); } finally { ReleaseCom(_workbook); _workbook = null; }
                File.Copy(checkpoint, Location, overwrite: true);
                OpenWorkbook();
                ValidateWorkbookSchema();
                try { File.Delete(checkpoint); } catch { }
                throw new IOException("Excel could not apply the update. The workbook was restored to its pre-operation state; no part of this batch was kept. " + ex.Message, ex);
            }
            catch (IOException rollbackResult) when (rollbackResult.Message.StartsWith("Excel could not apply the update.", StringComparison.Ordinal))
            {
                throw;
            }
            catch (Exception rollbackError)
            {
                _faulted = true;
                throw new IOException($"The Excel update failed and automatic rollback could not be verified. Stop using this connection. A recovery copy was retained at: {checkpoint}. Original error: {ex.Message}. Rollback error: {rollbackError.Message}", new AggregateException(ex, rollbackError));
            }
        }
    }

    private static void InsertRow(dynamic table, TableDefinition def, Dictionary<string, object?> values)
    {
        int existingRows = (int)table.ListRows.Count;
        int targetRow = 0;
        if (existingRows > 0)
        {
            dynamic first = table.DataBodyRange.Rows[1];
            bool blank = true;
            for (int c = 1; c <= def.Columns.Length; c++)
            {
                object? value = first.Cells[1, c].Value2;
                if (value is not null && !string.IsNullOrWhiteSpace(Convert.ToString(value, CultureInfo.InvariantCulture))) { blank = false; break; }
            }
            ReleaseCom(first);
            if (blank) targetRow = 1;
        }

        dynamic row;
        if (targetRow == 1) row = table.ListRows[1];
        else row = table.ListRows.Add();
        try
        {
            dynamic range = row.Range;
            try
            {
                // Format identifiers and hashes as text BEFORE assignment so values
                // such as 000123 or a 16-digit legacy hash are not coerced to numbers.
                foreach (string textColumn in new[] { "Password", "Barcode" })
                {
                    int textIndex = Array.FindIndex(def.Columns, x => x.Equals(textColumn, StringComparison.OrdinalIgnoreCase));
                    if (textIndex >= 0) range.Cells[1, textIndex + 1].NumberFormat = "@";
                }
                object[,] data = new object[1, def.Columns.Length];
                for (int c = 0; c < def.Columns.Length; c++)
                    data[0, c] = ToExcelValue(values.TryGetValue(def.Columns[c], out var v) ? v : null, def, def.Columns[c]);
                range.Value2 = data;
            }
            finally { ReleaseCom(range); }
        }
        finally { ReleaseCom(row); }
    }

    private static void UpdateRow(dynamic table, TableDefinition def, string key, Dictionary<string, object?> values)
    {
        if (string.IsNullOrWhiteSpace(def.KeyColumn)) throw new InvalidOperationException($"{def.Name} rows do not support update.");
        int rowIndex = FindRow(table, def, key);
        if (rowIndex == 0) throw new KeyNotFoundException($"{def.Name} record '{key}' was not found.");
        dynamic body = table.DataBodyRange;
        try
        {
            foreach (var pair in values)
            {
                int colIndex = Array.FindIndex(def.Columns, c => c.Equals(pair.Key, StringComparison.OrdinalIgnoreCase)) + 1;
                if (colIndex <= 0 || pair.Key.Equals(def.KeyColumn, StringComparison.OrdinalIgnoreCase)) continue;
                dynamic cell = body.Cells[rowIndex, colIndex];
                try
                {
                    if (pair.Key.Equals("Password", StringComparison.OrdinalIgnoreCase) || pair.Key.Equals("Barcode", StringComparison.OrdinalIgnoreCase))
                        cell.NumberFormat = "@";
                    cell.Value2 = ToExcelValue(pair.Value, def, pair.Key);
                }
                finally { ReleaseCom(cell); }
            }
        }
        finally { ReleaseCom(body); }
    }

    private static void DeleteRow(dynamic table, TableDefinition def, string key)
    {
        int rowIndex = FindRow(table, def, key);
        if (rowIndex == 0) throw new KeyNotFoundException($"{def.Name} record '{key}' was not found.");
        dynamic row = table.ListRows[rowIndex];
        try { row.Delete(); }
        finally { ReleaseCom(row); }
    }

    private static int FindRow(dynamic table, TableDefinition def, string key)
    {
        if (string.IsNullOrWhiteSpace(def.KeyColumn)) return 0;
        dynamic? body = table.DataBodyRange;
        if (body is null) return 0;
        try
        {
            int colIndex = Array.FindIndex(def.Columns, c => c.Equals(def.KeyColumn, StringComparison.OrdinalIgnoreCase)) + 1;
            int count = (int)body.Rows.Count;
            for (int i = 1; i <= count; i++)
            {
                object? value = body.Cells[i, colIndex].Value2;
                if (string.Equals(Convert.ToString(value, CultureInfo.InvariantCulture), key, StringComparison.OrdinalIgnoreCase)) return i;
            }
            return 0;
        }
        finally { ReleaseCom(body); }
    }

    private static object ToExcelValue(object? value, TableDefinition def, string column)
    {
        if (value is null) return "";
        if (value is DateTime dt) return dt.ToOADate();
        if (def.DateColumns.Contains(column) && value is string dateText && dateText.Length > 0 &&
            DateTime.TryParse(dateText, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var parsedDate))
            return parsedDate.ToOADate();
        if (value is bool b) return b ? "Yes" : "No";
        if (value is string text)
        {
            // Prevent Excel formula injection in imported or user-entered text.
            if (text.Length > 0 && "=+-@".Contains(text[0])) return "'" + text;
            return text;
        }
        return value;
    }

    public string CreateBackup(string backupDirectory)
    {
        EnsureConnected();
        Directory.CreateDirectory(backupDirectory);
        string extension = Path.GetExtension(Location);
        string target = Path.Combine(backupDirectory, $"IMS_Excel_{DateTime.Now:yyyy-MM-dd_HHmmss}_{Guid.NewGuid():N}{extension}");
        _workbook.Save();
        _workbook.SaveCopyAs(target);
        return target;
    }

    private void EnsureConnected()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_faulted) throw new InvalidOperationException("The Excel connection is faulted after a rollback problem. Close the app and recover the workbook from the recovery copy before reconnecting.");
        if (_excel is null || _workbook is null) throw new InvalidOperationException("The Excel workbook is not connected.");
    }

    private static void ReleaseCom(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            try { Marshal.FinalReleaseComObject(value); } catch { }
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        try { if (_workbook is not null) _workbook.Close(false); } catch { }
        ReleaseCom(_workbook);
        try { if (_excel is not null) _excel.Quit(); } catch { }
        ReleaseCom(_excel);
        _workbook = null;
        _excel = null;
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }
}
