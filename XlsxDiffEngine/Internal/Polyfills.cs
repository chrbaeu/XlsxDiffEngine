namespace XlsxDiffEngine;

#if NETSTANDARD2_0 || NET48_OR_GREATER

internal static class StringExtensions
{
    public static string Replace(this string s, string oldValue, string? newValue, StringComparison comparisonType)
    {
        return comparisonType switch
        {
            StringComparison.Ordinal => s.Replace(oldValue, newValue),
            _ => throw new ArgumentException("The string comparison type passed in is currently not supported.", nameof(comparisonType)),
        };
    }
}

#endif
