using System;
using System.Text;

namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// The encodings VBA text arrives in outside the editor.
///
/// The Visual Basic Editor is an ANSI program. A module it exports, and the module streams it
/// writes into a saved package, are bytes in a code page: the system's active one for an export,
/// and the one PROJECTCODEPAGE records for a file ([MS-OVBA] 2.3.4.2.1.5). Read as Latin-1 the
/// bytes come back as the wrong characters for anything past ASCII - a curly quote in a
/// description is 0x92 on a Western machine and Latin-1 makes that a control character - so the
/// text this product compared with the live module never matched, and a description typed in a
/// non-Latin script was written into the file as question marks. Everything that touches such
/// bytes decodes and encodes with the code page they were written in, through here.
///
/// Latin-1 stays the fallback: every byte maps to a character and back, so a file whose code page
/// the machine cannot name is still carried through byte for byte where it is not edited.
/// </summary>
public static class AnsiText
{
    private static readonly object Gate = new();
    private static readonly UTF8Encoding StrictUtf8 = new(
        encoderShouldEmitUTF8Identifier: false,
        throwOnInvalidBytes: true
    );
    private static bool registered;

    /// <summary>The encoding for a Windows code page, or Latin-1 when it is zero or unknown here.</summary>
    public static Encoding For(int codePage)
    {
        if (codePage <= 0)
        {
            return Encoding.Latin1;
        }

        lock (Gate)
        {
            if (!registered)
            {
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                registered = true;
            }
        }

        try
        {
            return Encoding.GetEncoding(codePage);
        }

        catch (ArgumentException)
        {
            return Encoding.Latin1;
        }

        catch (NotSupportedException)
        {
            return Encoding.Latin1;
        }
    }

    /// <summary>
    /// Decodes a VBA source file that may be UTF-8 (with or without BOM), UTF-16 (with BOM),
    /// or encoded in the supplied Windows ANSI code page. Strict UTF-8 is tried first so valid
    /// UTF-8 files from Git or VS Code never mojibake, while legacy ANSI exports from VBE
    /// (such as Shift-JIS CP932 or Windows-1252) fall back cleanly to <paramref name="ansi"/>
    /// instead of producing U+FFFD replacement characters.
    /// </summary>
    public static string DecodeUtf8OrAnsi(ReadOnlySpan<byte> bytes, Encoding ansi, out bool wasUnicode)
    {
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
        {
            wasUnicode = true;
            return Encoding.UTF8.GetString(bytes[3..]);
        }

        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
        {
            wasUnicode = true;
            return Encoding.Unicode.GetString(bytes[2..]);
        }

        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
        {
            wasUnicode = true;
            return Encoding.BigEndianUnicode.GetString(bytes[2..]);
        }

        try
        {
            var decoded = StrictUtf8.GetString(bytes);
            wasUnicode = ContainsNonAscii(bytes);
            return decoded;
        }

        catch (DecoderFallbackException)
        {
            wasUnicode = false;
            return ansi.GetString(bytes);
        }
    }

    /// <summary>
    /// Reads a text file from disk using <see cref="DecodeUtf8OrAnsi"/>.
    /// </summary>
    public static string ReadText(string path, Encoding ansi)
    {
        var bytes = System.IO.File.ReadAllBytes(path);
        return DecodeUtf8OrAnsi(bytes, ansi, out _);
    }

    private static bool ContainsNonAscii(ReadOnlySpan<byte> bytes)
    {
        foreach (var b in bytes)
        {
            if (b >= 0x80)
            {
                return true;
            }
        }

        return false;
    }
}
