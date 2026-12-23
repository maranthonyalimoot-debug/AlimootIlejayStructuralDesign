// NumberFormat.cs - make every number in messages and reports look the same on every PC.
//
// Windows uses the "regional settings" of the PC to write numbers: on a PC set to e.g. German,
// 0.025 would be written "0,025". Engineering reports must not change with the PC, so the
// program calls NumberFormat.UseInvariant() once at start-up (App and Cli Program.cs).
// After that, $"{value:F3}" always gives "0.025".

using System.Globalization;

namespace SeismicWizard;

public static class NumberFormat
{
    public static void UseInvariant()
    {
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
        CultureInfo.DefaultThreadCurrentUICulture = CultureInfo.InvariantCulture;
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        CultureInfo.CurrentUICulture = CultureInfo.InvariantCulture;
    }
}
