using System.ComponentModel.DataAnnotations;

namespace Folira;

// Named value sets for enumerated tool arguments. The MCP SDK writes each as a JSON Schema
// "enum", so agents see the accepted values before calling; the tool's own validation still
// runs and reads the same list through Values(), so the schema and the checks cannot drift.

public sealed class HeaderModesAttribute() : AllowedValuesAttribute("exact", "trimmed", "caseInsensitive", "trimmedCaseInsensitive");

public sealed class ValueModesAttribute() : AllowedValuesAttribute("exact", "trimmed", "caseInsensitive", "trimmedCaseInsensitive", "contains", "containsCaseInsensitive");

public sealed class OutputFormatsAttribute() : AllowedValuesAttribute("compact", "detailed");

public sealed class RangeFormatsAttribute() : AllowedValuesAttribute("compact", "detailed", "table");

public sealed class StylePresetsAttribute() : AllowedValuesAttribute("plain", "report", "compact");

public sealed class RuleComparisonsAttribute() : AllowedValuesAttribute("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual");

public sealed class WordTextMatchesAttribute() : AllowedValuesAttribute("exact", "ignoreCase");

public sealed class CsvEncodingsAttribute() : AllowedValuesAttribute("utf-8", "utf-16le", "utf-16be", "windows-1252");

public sealed class WordScopesAttribute() : AllowedValuesAttribute("body", "all");

// read: the main content (workbook ranges, Word body) or one kind of related content.
public sealed class ReadPartsAttribute() : AllowedValuesAttribute("body", "comments", "headers", "footers", "notes", "related");

public sealed class WordEditActionsAttribute() : AllowedValuesAttribute("replace", "delete", "insertBefore", "insertAfter");

public sealed class ReportCategoriesAttribute() : AllowedValuesAttribute("refused", "wrong_result", "slow", "missing_capability", "confusing_contract", "other");

// Bounds of paged reads. The SDK writes each as JSON Schema minimum/maximum, and the
// validators read the same constants, so an agent sees the limits before calling.
public static class PageLimits
{
    public const int MinPageSize = 1, MaxPageSize = 200, MinPageBytes = 1024, MaxPageBytes = 220000;
    // Default soft budget of paged reads other than workbook ranges (see ReadPagination.Page).
    public const int SoftPageBytes = 40000;
}

public sealed class PageSizeAttribute() : RangeAttribute(PageLimits.MinPageSize, PageLimits.MaxPageSize);

public sealed class PageBytesAttribute() : RangeAttribute(PageLimits.MinPageBytes, PageLimits.MaxPageBytes);

internal static class AllowedValueSets
{
    internal static string[] Values(AllowedValuesAttribute attribute) => attribute.Values.OfType<string>().ToArray();
}
