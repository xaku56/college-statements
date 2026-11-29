using System.Globalization;

namespace CollegeStatements.Core;

public static class StudentNames
{
    private static readonly StringComparer Alphabetical =
        StringComparer.Create(CultureInfo.GetCultureInfo("ru-RU"), ignoreCase: true);

    public static string[] Sort(IEnumerable<string> names) =>
        names.OrderBy(name => name, Alphabetical).ToArray();
}
