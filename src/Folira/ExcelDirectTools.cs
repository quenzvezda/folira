namespace Folira;

// Direct (OpenXML, no Office) Excel reading extensions; the existing tool methods route here.
public partial class Tools
{
    // The original exact find_rows path stays byte-for-byte unchanged unless a caller opts in.
    static bool IsExactLookup(string headerMatch, string keyMatch, ColumnFilter[]? filters)
        => headerMatch == "exact" && keyMatch == "exact" && (filters is null || filters.Length == 0);

    static string[] LookupLimitations(string headerMatch, string keyMatch, ColumnFilter[]? filters)
        => IsExactLookup(headerMatch, keyMatch, filters)
            ? []
            : ["Opt-in loose matching compares decoded stored/cache strings only; whitespace/case rules are stated per sheet in matching; colliding loose headers are reported as ambiguous_header"];
}
