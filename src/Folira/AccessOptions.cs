using System.Globalization;

namespace Folira;

public sealed class AccessOptions
{
    public bool LocalAccess { get; }
    public string[] Allow { get; }
    public string[] Deny { get; }
    public string[] Arguments { get; }
    readonly long? maxSourceBytes;
    AccessOptions(bool local, string[] allow, string[] deny, long? maxSourceBytes)
    {
        LocalAccess = local; Allow = allow; Deny = deny;
        this.maxSourceBytes = maxSourceBytes;
        var arguments = new[] { "--access", local ? "local" : "restricted" }.Concat(allow.SelectMany(p => new[] { "--allow", p })).Concat(deny.SelectMany(p => new[] { "--deny", p }));
        if (maxSourceBytes is long limit)
            arguments = arguments.Concat(["--max-source-bytes", limit.ToString(CultureInfo.InvariantCulture)]);
        Arguments = arguments.ToArray();
    }
    public FilePolicy CreatePolicy() => new(LocalAccess, Allow, Deny, maxSourceBytes ?? Contract.DefaultMaxSourceBytes);
    public static AccessOptions Parse(string[] args)
    {
        string? mode = null; bool roots = false; var allow = new List<string>(); var deny = new List<string>();
        long? maxSourceBytes = null;
        for (int i = 0; i < args.Length; i++)
        {
            string option = args[i];
            if (option == "--max-source-bytes")
            {
                if (maxSourceBytes.HasValue || ++i >= args.Length || !long.TryParse(args[i], NumberStyles.None, CultureInfo.InvariantCulture, out long limit) || limit <= 0)
                    throw new FoliraException("invalid_source_limit", "Specify --max-source-bytes once with a positive whole number of bytes.", "Use a value such as 250000000.");
                maxSourceBytes = limit;
                continue;
            }
            if (option is not ("--access" or "--allow" or "--deny" or "--root") || ++i >= args.Length) throw new ArgumentException("Expected --access local|restricted, repeatable --allow/--deny, compatible --root, or --max-source-bytes <bytes>");
            string value = args[i];
            if (option == "--access") { if (mode is not null || value is not ("local" or "restricted")) throw new ArgumentException("Access mode must be local or restricted and specified once"); mode = value; }
            else if (option == "--deny") deny.Add(FilePolicy.Canonical(value));
            else { allow.Add(FilePolicy.Canonical(value)); roots |= option == "--root"; }
        }
        if (mode is null && allow.Count == 0)
            allow.AddRange((Environment.GetEnvironmentVariable("FOLIRA_ROOTS") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries).Select(FilePolicy.Canonical));
        if (mode == "local" && (roots || allow.Count != 0)) throw new ArgumentException("Local access does not combine with allow/root; use restricted mode for allow rules");
        bool local = mode == "local" || mode is null && allow.Count == 0;
        return new(local, allow.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(), deny.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(), maxSourceBytes);
    }
}
