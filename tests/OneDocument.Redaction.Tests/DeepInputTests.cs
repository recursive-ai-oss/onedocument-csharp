using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Formats;
using RecursiveAI.OneDocument.Redaction;
using RecursiveAI.OneDocument.Spreadsheets;

namespace RecursiveAI.OneDocument.Redaction.Tests;

public sealed class DeepInputTests
{
    static DeepInputTests()
    {
        DocumentFormats.Register(FormatRegistry.Default);
        SpreadsheetFormats.Register(FormatRegistry.Default);
    }

    private enum Link
    {
        Left = 68,
        Right = 72,
        Child = 76,
    }

    // [MS-CFB] §2.2, §2.6: a compound file whose directory chains every entry to the one before through one of its three links.
    // The entries are empty streams, or storages for a chain of children.
    private static byte[] Chain(int entries, Link link)
    {
        const uint End = 0xFFFFFFFE, Free = 0xFFFFFFFF;
        int directory = (entries + 3) / 4;
        int fats = 1;
        while (fats * 128 < directory + fats)
        {
            fats++;
        }

        Assert.True(fats <= 109);
        var file = new byte[512 * (1 + directory + fats)];
        void U32(int at, uint v) => BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(at), v);
        new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }.CopyTo(file, 0);
        new byte[] { 0x3E, 0, 3, 0, 0xFE, 0xFF, 9, 0, 6, 0 }.CopyTo(file, 24);
        U32(44, (uint)fats);
        U32(56, 4096);
        U32(60, End);
        U32(68, End);
        for (int i = 0; i < 109; i++)
        {
            U32(76 + (i * 4), i < fats ? (uint)(directory + i) : Free);
        }

        for (int i = 0; i < directory * 4; i++)
        {
            int at = 512 + (i * 128);
            U32(at + 68, Free);
            U32(at + 72, Free);
            U32(at + 76, Free);
            if (i >= entries)
            {
                continue;
            }

            string name = i == 0 ? "Root Entry" : "e" + i.ToString("D6", System.Globalization.CultureInfo.InvariantCulture);
            Encoding.Unicode.GetBytes(name).CopyTo(file, at);
            BinaryPrimitives.WriteUInt16LittleEndian(file.AsSpan(at + 64), (ushort)((name.Length + 1) * 2));
            file[at + 66] = (byte)(i == 0 ? 5 : link == Link.Child ? 1 : 2);
            file[at + 67] = 1;
            U32(at + 116, End);
            if (i + 1 < entries)
            {
                U32(at + (i == 0 ? (int)Link.Child : (int)link), (uint)(i + 1));
            }
        }

        int table = 512 * (1 + directory);
        for (int i = 0; i < fats * 128; i++)
        {
            U32(table + (i * 4), i < directory - 1 ? (uint)(i + 1) : i == directory - 1 ? End : i < directory + fats ? 0xFFFFFFFD : Free);
        }

        return file;
    }

    [Theory]
    [InlineData(68, 30_000)]
    [InlineData(72, 30_000)]
    [InlineData(76, 200)]
    public void LongDirectoryChainsAreRead(int link, int entries) => SmallStack.Run(() =>
        Assert.True(CompoundFileMap.TryRead(Chain(entries, (Link)link), out _)));

    [Fact]
    public void StoragesNestedPastTheLimitAreNotMapped() => SmallStack.Run(() =>
        Assert.False(CompoundFileMap.TryRead(Chain(30_000, Link.Child), out _)));

    // Elements can nest more deeply than a small stack holds, in the document or in one embedded in it. That has to end the
    // redaction with an error, never with a report that says the file is clean.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ADocumentNestedPastTheStackIsNotRedacted(bool embedded) => SmallStack.Run(
        () =>
        {
            byte[] input = Attacks.Docx(
                string.Concat(Enumerable.Repeat("<w:tbl><w:tr><w:tc>", 8_000)) + "<w:p><w:r><w:t>secret</w:t></w:r></w:p>"
                + string.Concat(Enumerable.Repeat("<w:p/></w:tc></w:tr></w:tbl>", 8_000)),
                null);
            if (embedded)
            {
                byte[] inner = input;
                input = Attacks.Docx(
                    "<w:p><w:r><w:t>The secret word</w:t></w:r></w:p>",
                    b => b.AddBytes("/word/embeddings/inner.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", inner)
                        .Rel("/word/document.xml", "rId5", "package", "/word/embeddings/inner.docx"));
            }

            var limits = new OfficeLimits { MaxXmlDepth = 40_000, MaxRecursionDepth = 40_000 };
            var plan = new RedactionPlan();
            plan.Matches.Add(RedactionMatch.Literal("secret"));
            using var output = new MemoryStream();

            var e = Assert.Throws<OfficeLimitException>(() =>
            {
                using Document document = Document.Open(new MemoryStream(input), new OpenContext(limits));
                document.Redact(plan, output);
            });

            Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        },
        256 << 10);

    [Theory]
    [InlineData(68)]
    [InlineData(72)]
    [InlineData(76)]
    public void ADocumentWithSuchAnObjectIsRedacted(int link) => SmallStack.Run(() =>
    {
        byte[] input = Attacks.Docx(
            "<w:p><w:r><w:t>The secret word</w:t></w:r></w:p>",
            b => b.AddBytes("/word/embeddings/oleObject1.bin", "application/vnd.openxmlformats-officedocument.oleObject", Chain(30_000, (Link)link))
                .Rel("/word/document.xml", "rId5", "oleObject", "/word/embeddings/oleObject1.bin"));
        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("secret"));
        using var output = new MemoryStream();
        using Document document = Document.Open(new MemoryStream(input));

        RedactionReport report = document.Redact(plan, output);

        Assert.False(report.Verified);
    });

    // The formula puts the searched word together. A thread too small to work it out must not end with a report that says it is gone.
    // A formula whose reading or calculation stops at a limit may show the text in the application, whatever it has stored.
    [Theory]
    [InlineData("recursion")]
    [InlineData("memory")]
    [InlineData("parentheses")]
    [InlineData("names")]
    [InlineData("recursion in a name")]
    [InlineData("list")]
    public void AFormulaCutShortByALimitIsNeverVerified(string shape)
    {
        const string secret = "\"sec\"&\"ret\"";
        const string recursion = "LET(r,LAMBDA(s,n,IF(n=0,\"sec\"&\"ret\",s(s,n-1))),r(r,2000))";
        string parentheses = new string('(', 100) + secret + new string(')', 100);
        using var input = new MemoryStream();
        using (Workbook made = Workbook.Create())
        {
            Worksheet sheet = made.Sheets[0];
            switch (shape)
            {
                case "recursion":
                    sheet["A1"].Formula = recursion;
                    break;
                case "memory":
                    sheet["A1"].Formula = "IF(SUM(LEN(REPT(\"a\",32000)&SEQUENCE(100000)))>0," + secret + ")";
                    break;
                case "parentheses":
                    sheet["A1"].Formula = parentheses;
                    break;
                case "names":
                    for (int i = 0; i < 100; i++)
                    {
                        made.Names.Add("n_" + i, i < 99 ? "n_" + (i + 1) : secret);
                    }

                    sheet["A1"].Formula = "n_0";
                    break;
                case "recursion in a name":
                    made.Names.Add("deep", recursion);
                    sheet["A1"].Formula = "deep";
                    break;
                default:
                    sheet["A1"].SetString("x");
                    sheet.Validations.Add([CellRange.Parse("B1")], new DataValidationSpec { Type = DataValidationType.List, Formula1 = parentheses });
                    break;
            }

            made.SaveAs(input, OfficeFormat.Xlsx);
        }

        if (shape != "list")
        {
            StoreResult(input, "harmless");
        }

        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("secret"));
        using var output = new MemoryStream();
        input.Position = 0;
        using Workbook workbook = Workbook.Open(input);

        RedactionReport report = workbook.Redact(plan, output);

        Assert.False(report.Verified);
        Assert.Contains(report.Gaps, n => n.Code == "redaction.unchecked" && (n.Location.Contains("A1", StringComparison.Ordinal) || n.Location.Contains("name", StringComparison.Ordinal) || n.Location.Contains("sheet1", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(10, false)]
    [InlineData(2000, false)]
    [InlineData(4000, false)]
    [InlineData(10, true)]
    [InlineData(2000, true)]
    [InlineData(4000, true)]
    public void AVeryLongFormulaIsNeverVerifiedWithItsResultLeft(int terms, bool storedResult) => SmallStack.Run(() =>
    {
        using var input = new MemoryStream();
        using (Workbook made = Workbook.Create())
        {
            made.Sheets[0]["A1"].Formula = "\"sec\"&\"ret\"" + string.Concat(Enumerable.Repeat("&1", terms));
            made.SaveAs(input, OfficeFormat.Xlsx);
        }

        if (storedResult)
        {
            // A result left over from earlier, which the application replaces when it calculates.
            StoreResult(input, "harmless");
        }

        var plan = new RedactionPlan();
        plan.Matches.Add(RedactionMatch.Literal("secret"));
        using var output = new MemoryStream();
        input.Position = 0;
        using Workbook workbook = Workbook.Open(input);

        RedactionReport report = workbook.Redact(plan, output);

        output.Position = 0;
        using Workbook written = Workbook.Open(output);
        Cell cell = written.Sheets[0]["A1"];
        bool left = cell.Formula?.Contains("sec", StringComparison.Ordinal) == true;
        Assert.False(report.Verified && left, $"verified={report.Verified}, formula left={left}");
    });

    private static void StoreResult(MemoryStream workbook, string result)
    {
        using var zip = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true);
        ZipArchiveEntry entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
        string xml;
        using (var reader = new StreamReader(entry.Open()))
        {
            xml = reader.ReadToEnd();
        }

        Assert.Contains("</f></c>", xml, StringComparison.Ordinal);
        xml = xml.Replace("<c r=\"A1\"", "<c r=\"A1\" t=\"str\"", StringComparison.Ordinal).Replace("</f></c>", "</f><v>" + result + "</v></c>", StringComparison.Ordinal);
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
        writer.Write(xml);
    }
}
