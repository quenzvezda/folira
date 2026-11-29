namespace Folira;

public sealed class AccessOptions
{
    public bool LocalAccess { get; }
    public string[] Allow { get; }
    public string[] Deny { get; }
    public string[] Arguments { get; }
    AccessOptions(bool local, string[] allow, string[] deny)
    {
        LocalAccess = local; Allow = allow; Deny = deny;
        Arguments = new[] { "--access", local ? "local" : "restricted" }.Concat(allow.SelectMany(p => new[] { "--allow", p })).Concat(deny.SelectMany(p => new[] { "--deny", p })).ToArray();
    }
    public FilePolicy CreatePolicy() => new(LocalAccess, Allow, Deny);
    public static AccessOptions Parse(string[] args)
    {
        string? mode = null; bool roots = false; var allow = new List<string>(); var deny = new List<string>();
        for (int i = 0; i < args.Length; i++)
        {
            string option = args[i];
            if (option is not ("--access" or "--allow" or "--deny" or "--root") || ++i >= args.Length) throw new ArgumentException("Expected --access local|restricted, repeatable --allow/--deny, or compatible --root");
            string value = args[i];
            if (option == "--access") { if (mode is not null || value is not ("local" or "restricted")) throw new ArgumentException("Access mode must be local or restricted and specified once"); mode = value; }
            else if (option == "--deny") deny.Add(FilePolicy.Canonical(value));
            else { allow.Add(FilePolicy.Canonical(value)); roots |= option == "--root"; }
        }
        if (mode is null && allow.Count == 0)
            allow.AddRange((Environment.GetEnvironmentVariable("FOLIRA_ROOTS") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries).Select(FilePolicy.Canonical));
        if (mode == "local" && (roots || allow.Count != 0)) throw new ArgumentException("Local access does not combine with allow/root; use restricted mode for allow rules");
        bool local = mode == "local" || mode is null && allow.Count == 0;
        return new(local, allow.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(), deny.Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
    }
}
