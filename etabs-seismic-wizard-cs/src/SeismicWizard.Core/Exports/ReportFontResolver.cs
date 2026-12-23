// ReportFontResolver.cs - tells PDFsharp which TrueType font file to use for the PDF report.
//
// Used by: PdfExport.cs (it calls ReportFontResolver.Install() before making a PDF).
//
// Why this file exists: PDFsharp 6 does not look for fonts by itself on every computer. It asks a
// "font resolver" for the bytes of a .ttf file. On Windows that could be Arial; on Linux there is
// often no Arial, but DejaVu Sans or Liberation Sans is. This resolver tries a short list of
// common font files (below) and uses the first one it finds, for EVERY font the report asks for.
// The fonts on the list have the Greek letters and ≤ ≥ the report uses (δ, Δ, θ, ρ).
//
// To use another font: put its regular and bold .ttf paths at the top of FontCandidates.

using PdfSharp.Fonts;

namespace SeismicWizard.Exports;

public class ReportFontResolver : IFontResolver
{
    /// <summary>The font name the report asks for (PdfExport uses it in its styles).</summary>
    public const string FamilyName = "ReportFont";

    private const string RegularFace = "ReportFont-Regular";
    private const string BoldFace = "ReportFont-Bold";

    // (regular file, bold file), tried in this order.
    private static readonly (string Regular, string Bold)[] FontCandidates =
    {
        (@"C:\Windows\Fonts\arial.ttf", @"C:\Windows\Fonts\arialbd.ttf"),                                  // Windows
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),   // Debian, Ubuntu
        ("/usr/share/fonts/dejavu/DejaVuSans.ttf", "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),         // Fedora
        ("/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),               // Arch
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        ("/usr/share/fonts/liberation-sans/LiberationSans-Regular.ttf", "/usr/share/fonts/liberation-sans/LiberationSans-Bold.ttf"),
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),                                     // macOS
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    };

    private static readonly object InstallLock = new();

    private readonly string _regularPath;
    private readonly string? _boldPath;          // null = no bold file: PDFsharp makes the letters thicker itself

    private ReportFontResolver(string regularPath, string? boldPath)
    {
        _regularPath = regularPath;
        _boldPath = boldPath;
    }

    /// <summary>The regular font file in use (written to the log).</summary>
    public string RegularPath => _regularPath;

    /// <summary>
    /// Give PDFsharp this resolver, once per program run. PDFsharp allows only ONE resolver, so if
    /// one is already set (by us earlier, or by the window program) it is left as it is.
    /// </summary>
    public static void Install()
    {
        lock (InstallLock)
        {
            if (GlobalFontSettings.FontResolver != null)
            {
                return;
            }
            ReportFontResolver resolver = FindFonts();
            GlobalFontSettings.FontResolver = resolver;
            Log.Write($"PDF font used: {resolver.RegularPath}");
        }
    }

    /// <summary>The first candidate with both files; else the first with only a regular file.</summary>
    private static ReportFontResolver FindFonts()
    {
        foreach ((string regular, string bold) in FontCandidates)
        {
            if (File.Exists(regular) && File.Exists(bold))
            {
                return new ReportFontResolver(regular, bold);
            }
        }
        foreach ((string regular, string _) in FontCandidates)
        {
            if (File.Exists(regular))
            {
                return new ReportFontResolver(regular, null);
            }
        }
        throw new InvalidOperationException(
            "No TrueType font was found for the PDF report. On Linux install DejaVu Sans or Liberation Sans " +
            "(for example: sudo apt install fonts-dejavu-core), or add a font file to FontCandidates " +
            "in ReportFontResolver.cs.");
    }

    // ------------------------------------------------------------------ IFontResolver
    /// <summary>PDFsharp asks: "which face for this family, bold or not?". We answer with our one
    /// font for every family name (so a style that asks for "Arial" still works on Linux).</summary>
    public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic)
    {
        if (isBold && _boldPath != null)
        {
            return new FontResolverInfo(BoldFace, false, isItalic);
        }
        // no bold file: use the regular one and let PDFsharp simulate bold / italic
        return new FontResolverInfo(RegularFace, isBold, isItalic);
    }

    /// <summary>PDFsharp asks for the bytes of a face we named in ResolveTypeface.</summary>
    public byte[]? GetFont(string faceName)
    {
        if (faceName == BoldFace && _boldPath != null)
        {
            return File.ReadAllBytes(_boldPath);
        }
        return File.ReadAllBytes(_regularPath);
    }
}
