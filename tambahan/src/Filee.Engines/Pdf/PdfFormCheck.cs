// Versi kita (bukan bagian Filee resmi): "Compress PDF" selalu mencoba Ghostscript juga dan menyimpan yang terkecil.
// Kecuali PDF dengan formulir isian atau tanda tangan digital: Ghostscript bisa mengubahnya menjadi gambar biasa, jadi di
// sana hanya dipakai kalau pengguna mencentangnya sendiri di preset.

using Filee.Core.Presets;
using PdfSharp.Pdf.IO;

namespace Filee.Engines.Pdf;

internal static class PdfFormCheck
{
    public static bool MayUseGhostscript(PdfOptions options, string path) => options.CompressWithGhostscript || !HasForm(path);

    /// <summary>True for a PDF with a form, and for one that can't be read.</summary>
    internal static bool HasForm(string path)
    {
        try
        {
            using var document = PdfReader.Open(path, PdfDocumentOpenMode.Import);
            return document.Internals.Catalog.Elements.ContainsKey("/AcroForm");
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            return true;
        }
    }
}
