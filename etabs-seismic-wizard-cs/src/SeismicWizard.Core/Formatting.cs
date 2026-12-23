// Formatting.cs - turn values into nice text for the window and the reports.

using System.Globalization;

namespace SeismicWizard;

public static class Formatting
{
    /// <summary>
    ///     2345678.4  -> "2,345,678"   (big numbers: thousands separators, no decimals)
    ///     187.4567   -> "187.5"
    ///     9.80665    -> "9.807"
    ///     1.0        -> "1.000"
    ///     0.04876    -> "0.04876"     (small numbers: about 4 significant digits)
    ///     true       -> "Yes"
    /// </summary>
    public static string FormatValue(object? value)
    {
        switch (value)
        {
            case null:
                return "";
            case bool flag:
                return flag ? "Yes" : "No";
            case int whole:
                return whole.ToString("N0", CultureInfo.InvariantCulture);
            case long whole:
                return whole.ToString("N0", CultureInfo.InvariantCulture);
            case double number:
                return FormatDouble(number);
            case float number:
                return FormatDouble(number);
            default:
                return value.ToString() ?? "";
        }
    }

    private static string FormatDouble(double number)
    {
        double size = Math.Abs(number);
        CultureInfo culture = CultureInfo.InvariantCulture;
        if (size == 0) return "0";
        if (size >= 1000) return number.ToString("N0", culture);
        if (size >= 100) return number.ToString("N1", culture);
        if (size >= 1) return number.ToString("F3", culture);      // keep the zeros: 1.000
        return number.ToString("G4", culture);
    }

    /// <summary>Round for a table cell: Round(1.23456, 3) -> 1.235. null stays null.</summary>
    public static double? Round(double? value, int digits) => value == null ? null : Math.Round(value.Value, digits);
}
