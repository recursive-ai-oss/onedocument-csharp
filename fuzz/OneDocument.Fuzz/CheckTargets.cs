using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Redaction.Check;

namespace RecursiveAI.OneDocument.Fuzz;

/// <summary>
/// The readers of the final redaction check: its own zip reader, and its picture and metafile readers, each given the input inside a
/// package. The check answers for every failure with a report, so what is looked for is a hang or memory without bound.
/// </summary>
internal static class CheckTargets
{
    public static void RunZip(ReadOnlySpan<byte> data) => Check(data.ToArray());

    public static void RunPicture(ReadOnlySpan<byte> data) => Check(Package("word/media/image1.bin", data));

    public static void RunMetafile(ReadOnlySpan<byte> data) => Check(Package("word/media/image1.emf", data));

    private static void Check(byte[] package)
    {
        var report = new RedactionReport { VerificationRan = true };
        FinalCheck.Run(package, [RedactionMatch.Literal("quokka")], new CheckTerms.Removed(), new OfficeLimits { MaxTotalUncompressedSize = 32 << 20, MaxPartSize = 8 << 20 }, report, default);
    }

    private static byte[] Package(string name, ReadOnlySpan<byte> content)
    {
        var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            using Stream entry = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
            entry.Write(content);
        }

        return buffer.ToArray();
    }

    public static int WriteZipSeeds(string dir)
    {
        Directory.CreateDirectory(dir);
        File.WriteAllBytes(Path.Combine(dir, "one.zip"), Package("a.xml", "<a>text</a>"u8));
        File.WriteAllBytes(Path.Combine(dir, "nested.zip"), Package("inner.zip", Package("a.bin", [1, 2, 3])));
        return 0;
    }

    public static int WritePictureSeeds(string dir)
    {
        Directory.CreateDirectory(dir);
        byte[] png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 4, .. Encoding.ASCII.GetBytes("tEXtk\0vvcrcc"), 0, 0, 0, 0, .. "IENDcrcc"u8];
        byte[] jpeg = [0xFF, 0xD8, 0xFF, 0xE0, 0, 4, 1, 2, 0xFF, 0xD9];
        byte[] gif = [.. "GIF89a"u8, 1, 0, 1, 0, 0, 0, 0, 0x21, 0xFE, 2, 65, 66, 0, 0x3B];
        byte[] tiff = [0x49, 0x49, 42, 0, 8, 0, 0, 0, 1, 0, 0x0E, 1, 2, 0, 4, 0, 0, 0, 65, 66, 67, 0, 0, 0, 0, 0];
        byte[] webp = [.. "RIFF"u8, 16, 0, 0, 0, .. "WEBPEXIF"u8, 2, 0, 0, 0, 65, 66];
        byte[] record = [0xA0, 0x46, 0x1D, 0xF0, 27, 0, 0, 0, .. new byte[17], .. jpeg];
        byte[] metafile = [0x40, 0x3D, 0x1A, 0xF0, 58, 0, 0, 0, .. new byte[48], 0, 0xFE, .. new byte[8]];
        int n = 0;
        foreach (byte[] seed in new[] { png, jpeg, gif, tiff, webp, [.. jpeg, .. record], [.. png, .. record, .. record], [.. jpeg, .. metafile] })
        {
            File.WriteAllBytes(Path.Combine(dir, "picture" + n++), seed);
        }

        return 0;
    }
}
