using System.Globalization;
using ClosedXML.Excel;

namespace ZainSimTracker.Web.Services;

public static class ExcelHelper
{
    public static Dictionary<string, int> BuildHeaderMap(IXLWorksheet ws, Dictionary<string, string[]> aliases)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var headerRow = ws.FirstRowUsed();
        if (headerRow == null)
        {
            return map;
        }

        foreach (var cell in headerRow.CellsUsed())
        {
            var raw = cell.GetString();
            if (string.IsNullOrWhiteSpace(raw))
            {
                continue;
            }

            var normalized = NormalizeHeader(raw);
            foreach (var pair in aliases)
            {
                if (map.ContainsKey(pair.Key))
                {
                    continue;
                }

                if (HeaderIs(normalized, pair.Value))
                {
                    map[pair.Key] = cell.Address.ColumnNumber;
                }
            }
        }

        return map;
    }

    public static string? GetString(IXLRow row, int? column)
    {
        if (column is null)
        {
            return null;
        }

        var cell = row.Cell(column.Value);
        if (cell.IsEmpty())
        {
            return null;
        }

        var value = cell.GetString();
        return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
    }

    public static decimal? GetDecimal(IXLRow row, int? column)
    {
        if (column is null)
        {
            return null;
        }

        var cell = row.Cell(column.Value);
        if (cell.IsEmpty())
        {
            return null;
        }

        var raw = cell.GetString();
        if (decimal.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var value))
        {
            return value;
        }

        if (decimal.TryParse(raw, NumberStyles.Any, CultureInfo.CurrentCulture, out value))
        {
            return value;
        }

        return null;
    }

    public static int? GetInt(IXLRow row, int? column)
    {
        if (column is null)
        {
            return null;
        }

        var cell = row.Cell(column.Value);
        if (cell.IsEmpty())
        {
            return null;
        }

        var raw = cell.GetString();
        if (int.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var value))
        {
            return value;
        }

        if (int.TryParse(raw, NumberStyles.Any, CultureInfo.CurrentCulture, out value))
        {
            return value;
        }

        return null;
    }

    public static DateTime? GetDate(IXLRow row, int? column)
    {
        if (column is null)
        {
            return null;
        }

        var cell = row.Cell(column.Value);
        if (cell.IsEmpty())
        {
            return null;
        }

        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime();
        }

        var raw = cell.GetString();
        if (DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, out var value))
        {
            return value;
        }

        if (DateTime.TryParse(raw, CultureInfo.CurrentCulture, DateTimeStyles.None, out value))
        {
            return value;
        }

        if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var number))
        {
            try
            {
                return DateTime.FromOADate(number);
            }
            catch
            {
                return null;
            }
        }

        return null;
    }

    private static string NormalizeHeader(string s)
    {
        s = s.Trim().ToLowerInvariant();
        s = string.Concat(s.Where(c => !char.IsWhiteSpace(c)));
        s = s.Replace("_", "").Replace("-", "");
        return s;
    }

    private static bool HeaderIs(string header, IEnumerable<string> keys)
    {
        foreach (var key in keys)
        {
            if (header.Contains(NormalizeHeader(key), StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }
}
