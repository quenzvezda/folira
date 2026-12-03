namespace Folira;

public static partial class ExcelEditingVerification
{
    static Task<object> AppendRowsChecks(string directory, Tools tools) => Task.FromResult<object>("pending");

    static Task<object> ReplaceValuesChecks(string directory, Tools tools) => Task.FromResult<object>("pending");
}
