using System.IO.Compression;
using System.Text;
using RecursiveAI.OneDocument.Tests.Markup;

namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>A workbook's sheet names, texts and number formats stay text in HTML.</summary>
public sealed class HtmlEscapingTests
{
    // An xlsx whose sheet name holds the value: the name setter refuses some characters, a file need not.
    private static byte[] Book(string value)
    {
        using var ms = new MemoryStream();
        using (Workbook book = Workbook.Create())
        {
            Worksheet sheet = book.Sheets[0];
            sheet.Name = "Marker";
            sheet["A1"].SetString(value);
            sheet["B1"].SetNumber(1);
            sheet["B1"].SetStyle(new CellStyleSpec { NumberFormatCode = "0\"" + value.Replace("\"", string.Empty, StringComparison.Ordinal) + "\"" });
            book.SaveAs(ms, OfficeFormat.Xlsx);
        }

        using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = zip.GetEntry("xl/workbook.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open()))
            {
                xml = reader.ReadToEnd();
            }

            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/workbook.xml").Open(), new UTF8Encoding(false));
            writer.Write(xml.Replace("name=\"Marker\"", "name=\"" + HtmlShape.Attr(value) + "\"", StringComparison.Ordinal));
        }

        return ms.ToArray();
    }

    private static string Html(byte[] file)
    {
        using Workbook book = Workbook.Open(new MemoryStream(file));
        return book.ToHtml();
    }

    [Fact]
    public void Xlsx_sheet_names_texts_and_formats_stay_text()
    {
        string expected = HtmlShape.Of(Html(Book("Name")));
        foreach (string value in HtmlShape.Hostile)
        {
            Assert.Equal(expected, HtmlShape.Of(Html(Book(value))));
        }
    }

    [Theory]
    [InlineData(OfficeFormat.Xls)]
    [InlineData(OfficeFormat.Xlsb)]
    [InlineData(OfficeFormat.Ods)]
    public void Other_workbook_formats_stay_text(OfficeFormat format)
    {
        foreach (string value in HtmlShape.Hostile)
        {
            using var ms = new MemoryStream();
            using (Workbook source = Workbook.Open(new MemoryStream(Book(value))))
            {
                source.Sheets[0].Name = "<img a='\"&";
                source.SaveAs(ms, format);
            }

            using Workbook back = Workbook.Open(new MemoryStream(ms.ToArray()));
            string html = back.ToHtml();
            HtmlShape.Of(html);
            string name = back.Sheets[0].Name;
            TestContext.Current.TestOutputHelper?.WriteLine("reopened sheet name: " + name);
            Assert.Contains("<h2>" + name.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace(">", "&gt;", StringComparison.Ordinal) + "</h2>", html, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Csv_text_stays_text()
    {
        foreach (string value in HtmlShape.Hostile.Concat(HtmlShape.HostileBeyondXml))
        {
            string csv = "a,\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"\n";
            using Workbook book = Csv.CsvDocument.ToWorkbook(new MemoryStream(Encoding.UTF8.GetBytes(csv)));
            string html = book.ToHtml();
            HtmlShape.Of(html);
            Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("<img", html, StringComparison.OrdinalIgnoreCase);
        }
    }
}
