using System.ComponentModel.DataAnnotations;

namespace Folira;

// Named value sets for enumerated tool arguments. The MCP SDK writes each as a JSON Schema
// "enum", so agents see the accepted values before calling; the tool's own validation still
// runs and reads the same list through Values(), so the schema and the checks cannot drift.

public sealed class HeaderModesAttribute() : AllowedValuesAttribute("exact", "trimmed", "caseInsensitive", "trimmedCaseInsensitive");

public sealed class ValueModesAttribute() : AllowedValuesAttribute("exact", "trimmed", "caseInsensitive", "trimmedCaseInsensitive", "contains", "containsCaseInsensitive");

public sealed class OutputFormatsAttribute() : AllowedValuesAttribute("compact", "detailed");

public sealed class StylePresetsAttribute() : AllowedValuesAttribute("plain", "report", "compact");

public sealed class RuleComparisonsAttribute() : AllowedValuesAttribute("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual");

public sealed class WordTextMatchesAttribute() : AllowedValuesAttribute("exact", "ignoreCase");

public sealed class WordScopesAttribute() : AllowedValuesAttribute("body", "all");

public sealed class WordEditActionsAttribute() : AllowedValuesAttribute("replace", "delete", "insertBefore", "insertAfter");

public sealed class ReportCategoriesAttribute() : AllowedValuesAttribute("refused", "wrong_result", "slow", "missing_capability", "confusing_contract", "other");

internal static class AllowedValueSets
{
    internal static string[] Values(AllowedValuesAttribute attribute) => attribute.Values.OfType<string>().ToArray();
}
