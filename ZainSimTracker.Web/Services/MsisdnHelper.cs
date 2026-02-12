using System.Text.RegularExpressions;

namespace ZainSimTracker.Web.Services;

public static class MsisdnHelper
{
    private static readonly Regex MsisdnRegex =
        new(@"(?<!\d)(?:964)?0?7\d{9}(?!\d)", RegexOptions.Compiled);

    public static string? Normalize(string? input)
    {
        if (string.IsNullOrWhiteSpace(input))
        {
            return null;
        }

        var digits = DigitsOnly(input);
        if (digits.StartsWith("9647", StringComparison.Ordinal) && digits.Length == 13)
        {
            return "0" + digits[3..];
        }

        if (digits.StartsWith("7", StringComparison.Ordinal) && digits.Length == 10)
        {
            return "0" + digits;
        }

        if (digits.StartsWith("07", StringComparison.Ordinal) && digits.Length == 11)
        {
            return digits;
        }

        return null;
    }

    public static string DigitsOnly(string? input)
    {
        if (string.IsNullOrWhiteSpace(input))
        {
            return "";
        }

        return Regex.Replace(input, @"\D", "");
    }

    public static bool TryFindMsisdn(string? input, out string? normalized)
    {
        normalized = null;
        if (string.IsNullOrWhiteSpace(input))
        {
            return false;
        }

        var match = MsisdnRegex.Match(input);
        if (!match.Success)
        {
            return false;
        }

        normalized = Normalize(match.Value);
        return normalized != null;
    }
}
