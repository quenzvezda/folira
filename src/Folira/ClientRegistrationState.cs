using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Folira;

// What Folira's own client-registration register wrote, per user and per client configuration
// file: %LOCALAPPDATA%\Folira\client-registrations.json, or FOLIRA_REGISTRATION_DIR. An entry
// counts as Folira-owned only while the client still holds exactly the entry recorded here, so
// an entry the user (or another tool) changed afterwards is never removed or overwritten
// silently. The same directory keeps a copy of each client configuration file taken before
// Folira changed it (registration-backups). Writers hold client-registrations.lock for the whole
// read-check-write sequence, so two registrations never interleave.
internal sealed class RegistrationState : IDisposable
{
    public const string DirectoryVariable = "FOLIRA_REGISTRATION_DIR";
    // Forces the elevated-process refusal, so tests can check it without an administrator token.
    public const string AssumeElevatedVariable = "FOLIRA_REGISTRATION_ASSUME_ELEVATED";
    const string FileName = "client-registrations.json";
    const string LockName = "client-registrations.lock";
    const string BackupFolder = "registration-backups";
    const int BackupsKeptPerClient = 20;
    const long MaxStateBytes = 16_000_000;

    internal sealed record Owned(string Client, string ConfigPath, string Engine, JsonNode Entry, DateTimeOffset RegisteredAt, JsonNode? PreviousEntry, string? Backup);

    readonly FileStream lockFile;
    readonly List<Owned> records;
    public string Root { get; }

    RegistrationState(string root, FileStream lockFile, List<Owned> records) { Root = root; this.lockFile = lockFile; this.records = records; }

    public static string Directory
    {
        get
        {
            string? configured = Environment.GetEnvironmentVariable(DirectoryVariable);
            if (configured is { Length: > 0 })
            {
                if (!Path.IsPathFullyQualified(configured))
                    throw new FoliraException("invalid_registration_dir", DirectoryVariable + " must name an absolute directory.", "Unset it to use %LOCALAPPDATA%\\Folira, or set an absolute directory.");
                return Path.GetFullPath(configured);
            }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Folira");
        }
    }

    public static string StateFile => Path.Combine(Directory, FileName);

    // Takes the registration lock and loads the records; a state file Folira cannot read is
    // refused rather than replaced, so recorded ownership is never lost silently.
    public static RegistrationState Acquire()
    {
        string root = Directory;
        System.IO.Directory.CreateDirectory(root);
        FileStream? held = null;
        var deadline = DateTime.UtcNow.AddSeconds(30);
        while (held is null)
        {
            try { held = new FileStream(Path.Combine(root, LockName), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException) when (DateTime.UtcNow < deadline) { Thread.Sleep(100); }
            catch (IOException) { throw new FoliraException("registration_busy", "Another Folira client registration is still running.", "Wait for it to finish, then retry."); }
        }
        try { return new(root, held, Load(Path.Combine(root, FileName)) ?? throw Unreadable()); }
        catch { held.Dispose(); throw; }
    }

    // Read-only view for status; null when the state file cannot be read.
    public static IReadOnlyList<Owned>? Peek()
    {
        try { return Load(StateFile); }
        catch (Exception e) when (e is FoliraException or IOException or UnauthorizedAccessException) { return null; }
    }

    static FoliraException Unreadable() => new("registration_state_unreadable", $"Folira's registration record {FileName} could not be read, so ownership of client entries is unknown.",
        $"Check or move {FileName} in the Folira registration directory; Folira does not overwrite it.");

    static List<Owned>? Load(string file)
    {
        if (!File.Exists(file)) return [];
        try
        {
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (stream.Length > MaxStateBytes) return null;
            var root = JsonNode.Parse(stream)?.AsObject();
            if (root?["schemaVersion"]?.GetValue<int>() != 1 || root["registrations"] is not JsonArray items) return null;
            var list = new List<Owned>();
            foreach (var item in items)
            {
                if (item is not JsonObject o || o["client"]?.GetValue<string>() is not { } client || o["configPath"]?.GetValue<string>() is not { } path
                    || o["engine"]?.GetValue<string>() is not { } engine || o["entry"] is not { } entry) return null;
                var at = o["registeredAt"]?.GetValue<DateTimeOffset>() ?? default;
                list.Add(new(client, path, engine, entry.DeepClone(), at, o["previousEntry"]?.DeepClone(), o["backup"]?.GetValue<string>()));
            }
            return list;
        }
        catch (Exception e) when (e is JsonException or InvalidOperationException or FormatException or ArgumentException) { return null; }
    }

    public static Owned? Find(IEnumerable<Owned>? records, string client, string configPath)
        => records?.FirstOrDefault(r => r.Client == client && string.Equals(r.ConfigPath, configPath, StringComparison.OrdinalIgnoreCase));

    public Owned? Find(string client, string configPath) => Find(records, client, configPath);

    public void Put(Owned record)
    {
        Drop(record.Client, record.ConfigPath);
        records.Add(record);
        Save();
    }

    public void Remove(string client, string configPath)
    {
        if (Drop(client, configPath)) Save();
    }

    bool Drop(string client, string configPath)
        => records.RemoveAll(r => r.Client == client && string.Equals(r.ConfigPath, configPath, StringComparison.OrdinalIgnoreCase)) > 0;

    void Save()
    {
        var items = new JsonArray();
        foreach (var r in records)
            items.Add(new JsonObject
            {
                ["client"] = r.Client,
                ["configPath"] = r.ConfigPath,
                ["engine"] = r.Engine,
                ["entry"] = r.Entry.DeepClone(),
                ["registeredAt"] = r.RegisteredAt,
                ["previousEntry"] = r.PreviousEntry?.DeepClone(),
                ["backup"] = r.Backup,
            });
        var root = new JsonObject { ["schemaVersion"] = 1, ["registrations"] = items };
        string file = Path.Combine(Root, FileName);
        string temp = Path.Combine(Root, "." + FileName + "." + Guid.NewGuid().ToString("N") + ".tmp");
        File.WriteAllText(temp, root.ToJsonString(Program.Json), new UTF8Encoding(false));
        try { File.Move(temp, file, overwrite: true); }
        catch { File.Delete(temp); throw; }
    }

    // A copy of the whole client configuration as Folira read it before changing it. The copy
    // can hold other servers' settings, so it stays in this per-user directory; the oldest
    // copies beyond the last 20 per client are deleted.
    public string Backup(string client, string configPath, byte[] content)
    {
        string folder = Path.Combine(Root, BackupFolder);
        System.IO.Directory.CreateDirectory(folder);
        string name = FormattableString.Invariant($"{client}-{DateTime.UtcNow:yyyyMMdd'T'HHmmssfff'Z'}-{Guid.NewGuid().ToString("N")[..8]}-{Path.GetFileName(configPath)}");
        string path = Path.Combine(folder, name);
        using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            stream.Write(content);
        foreach (string old in System.IO.Directory.EnumerateFiles(folder, client + "-*").Order(StringComparer.Ordinal).SkipLast(BackupsKeptPerClient))
        {
            try { File.Delete(old); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        }
        return path;
    }

    public void Dispose() => lockFile.Dispose();

    // Client configurations are per user. A UAC-elevated process (the full token of a split
    // administrator logon) may run as another account (over-the-shoulder elevation) or be an
    // installer's elevated phase, so its profile is not reliably the user's. Without UAC (no split
    // token, as on hosted CI images) there is no separate elevated identity and this is false.
    public static bool Elevated()
    {
        if (Environment.GetEnvironmentVariable(AssumeElevatedVariable) == "1") return true;
        using var identity = WindowsIdentity.GetCurrent();
        int size = sizeof(int);
        IntPtr buffer = Marshal.AllocHGlobal(size);
        try
        {
            if (!GetTokenInformation(identity.Token, TokenElevationType, buffer, size, out _)) throw new Win32Exception(Marshal.GetLastWin32Error());
            return Marshal.ReadInt32(buffer) == TokenElevationTypeFull;
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    const int TokenElevationType = 18, TokenElevationTypeFull = 2;
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool GetTokenInformation(IntPtr token, int informationClass, IntPtr information, int length, out int returnLength);
}
