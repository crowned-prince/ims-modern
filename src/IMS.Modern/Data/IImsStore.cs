namespace IMS.Modern.Data;

public interface IImsStore : IDisposable
{
    string BackendName { get; }
    string Location { get; }
    void Initialize();
    List<Dictionary<string, object?>> Read(string tableName);
    void Apply(IReadOnlyList<StoreMutation> mutations);
    string CreateBackup(string backupDirectory);
}
