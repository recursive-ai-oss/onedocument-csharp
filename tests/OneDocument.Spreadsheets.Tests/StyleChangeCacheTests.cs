namespace RecursiveAI.OneDocument.Spreadsheets.Tests;

/// <summary>Setting a date or a number format on many cells reuses one cell format instead of rebuilding the style for every cell.</summary>
public sealed class StyleChangeCacheTests
{
    private static readonly DateTime Day = new(2024, 3, 9);

    private static readonly CellFont Arial = new("Arial", 12, Bold: true);

    // The reference: the general edit path, which resolves, rebuilds and looks the style up every time.
    private static void SetDateByEdit(Cell c, DateTime d)
    {
        c.SetNumber((d - new DateTime(1899, 12, 30)).TotalDays);
        if (!c.IsDate)
        {
            string code = d.TimeOfDay == TimeSpan.Zero ? "m/d/yyyy" : "m/d/yyyy h:mm";
            c.UpdateStyle(s => s with { NumberFormatCode = code });
        }
    }

    private static void StyleSome(Worksheet s, int column)
    {
        for (int i = 1; i <= 60; i++)
        {
            Cell c = s[i, column];
            c.SetNumber(i);
            if (i % 2 == 0) c.UpdateStyle(x => x with { Font = Arial });
            if (i % 3 == 0) c.UpdateStyle(x => x with { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) });
            if (i % 5 == 0) c.UpdateStyle(x => x with { Border = CellBorder.Box(BorderLineStyle.Thin) });
            if (i % 7 == 0) c.UpdateStyle(x => x with { NumberFormatCode = "yyyy-mm-dd" });
        }
    }

    [Fact]
    public void SetDateAndNumberFormatGiveTheSameFileAsTheGeneralEditPath()
    {
        using Workbook fast = Workbook.Create();
        using Workbook slow = Workbook.Create();
        StyleSome(fast.Sheets[0], 1);
        StyleSome(slow.Sheets[0], 1);
        for (int i = 1; i <= 60; i++)
        {
            fast.Sheets[0][i, 1].SetDate(Day.AddDays(i));
            SetDateByEdit(slow.Sheets[0][i, 1], Day.AddDays(i));
            fast.Sheets[0][i, 2].SetDate(Day.AddHours(i));
            SetDateByEdit(slow.Sheets[0][i, 2], Day.AddHours(i));
        }

        foreach (string format in new[] { "0.000", "General", "yyyy-mm-dd", "0.000", "@" })
        {
            fast.Sheets[0].Range("A1:C60").NumberFormat = format;
            string f = format;
            slow.Sheets[0].Range("A1:C60").UpdateStyle(s => s with { NumberFormatCode = f });
        }

        fast.Sheets[0].Range("D1:D5").NumberFormat = null;
        slow.Sheets[0].Range("D1:D5").UpdateStyle(s => s with { NumberFormatCode = null });

        Assert.Equal(slow.Styles.CellFormatCount, fast.Styles.CellFormatCount);
        Assert.Equal(TestBook.PartHashes(TestBook.Save(slow)), TestBook.PartHashes(TestBook.Save(fast)));
    }

    [Fact]
    public void SetDateKeepsTheCellsOtherFormatting()
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        wb.Styles.AddNamedStyle("Highlight", new CellStyleSpec { Font = Arial, Fill = CellFill.Solid(StyleColor.FromRgb(0x00FF00)) });
        s["A1"].SetStyle(new CellStyleSpec { Font = Arial });
        s["A2"].SetStyle(new CellStyleSpec { Fill = CellFill.Solid(StyleColor.FromRgb(0xFF0000)) });
        s["A3"].SetStyle(new CellStyleSpec { Border = CellBorder.Box(BorderLineStyle.Medium, StyleColor.Auto) });
        s["A4"].SetStyle(new CellStyleSpec { StyleName = "Highlight" });
        s["A5"].SetStyle(new CellStyleSpec { NumberFormatCode = "yyyy-mm-dd", Font = Arial });

        for (int round = 0; round < 2; round++)
        {
            for (int r = 1; r <= 5; r++)
            {
                Cell c = s[r, 1];
                ResolvedCellStyle before = c.Style;
                int xfBefore = c.StyleIndex;
                c.SetDate(Day);
                ResolvedCellStyle after = c.Style;
                Assert.True(c.IsDate);
                Assert.Equal(before.Font, after.Font);
                Assert.Equal(before.Fill, after.Fill);
                Assert.Equal(before.Border, after.Border);
                Assert.Equal(before.StyleName, after.StyleName);
                if (r == 5)
                {
                    Assert.Equal("yyyy-mm-dd", after.NumberFormatCode);
                    Assert.Equal(xfBefore, c.StyleIndex);
                }
                else if (round == 0)
                {
                    Assert.Equal("m/d/yyyy", after.NumberFormatCode);
                }
            }
        }

        s.Range("A1:A4").NumberFormat = "0.0%";
        for (int r = 1; r <= 4; r++)
        {
            Assert.Equal("0.0%", s[r, 1].Style.NumberFormatCode);
        }

        Assert.Equal(Arial, s["A1"].Style.Font);
        Assert.Equal(CellFill.Solid(StyleColor.FromRgb(0xFF0000)), s["A2"].Style.Fill);
        Assert.Equal(CellBorder.Box(BorderLineStyle.Medium, StyleColor.Auto), s["A3"].Style.Border);
        Assert.Equal("Highlight", s["A4"].Style.StyleName);
        Assert.Equal("yyyy-mm-dd", s["A5"].Style.NumberFormatCode);
    }

    [Fact]
    public void ManyDatesShareOneCellFormat()
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        s["A1"].SetDate(Day);
        int count = wb.Styles.CellFormatCount;
        for (int i = 2; i <= 500; i++)
        {
            s[i, 1].SetDate(Day.AddDays(i));
        }

        Assert.Equal(count, wb.Styles.CellFormatCount);
        Assert.Equal(s["A1"].StyleIndex, s["A500"].StyleIndex);
    }

    [Fact]
    public void ResultsStayRightAfterMoreStylesAreAddedAndAfterReload()
    {
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        s["A1"].SetStyle(new CellStyleSpec { Font = Arial });
        int plain = s["A1"].StyleIndex;
        s["B1"].SetNumber(1);
        s["B1"].StyleIndex = plain;
        s["B1"].SetDate(Day);
        int firstDate = s["B1"].StyleIndex;

        // More cell formats appended after the answer was remembered.
        for (int i = 0; i < 20; i++)
        {
            s[i + 2, 1].SetStyle(new CellStyleSpec { Font = new CellFont("Arial", 20 + i) });
        }

        s["C1"].StyleIndex = plain;
        s["C1"].SetDate(Day);
        Assert.Equal(firstDate, s["C1"].StyleIndex);

        // A cell format index beyond the list reads as format 0; it must not be remembered as that.
        int beyond = wb.Styles.CellFormatCount + 1;
        s["D1"].StyleIndex = beyond;
        s["D1"].SetDate(Day);
        Assert.Equal("m/d/yyyy", s["D1"].Style.NumberFormatCode);
        Assert.Equal(wb.Styles.Resolve(0).Font, s["D1"].Style.Font);
        int added = wb.Styles.GetOrAdd(new CellStyleSpec { Font = new CellFont("Courier New", 10) });
        Assert.Equal(beyond, added);
        s["E1"].StyleIndex = added;
        s["E1"].SetDate(Day);
        Assert.Equal(new CellFont("Courier New", 10), s["E1"].Style.Font);
        Assert.Equal("m/d/yyyy", s["E1"].Style.NumberFormatCode);

        // After a save and reload the cache is gone and the answers are recomputed against the loaded sheet.
        byte[] saved = TestBook.Save(wb);
        using Workbook back = TestBook.Open(saved);
        Worksheet bs = back.Sheets[0];
        int formats = back.Styles.CellFormatCount;
        bs["F1"].StyleIndex = plain;
        bs["F1"].SetDate(Day);
        Assert.Equal(firstDate, bs["F1"].StyleIndex);
        Assert.Equal(Arial, bs["F1"].Style.Font);
        Assert.Equal(formats, back.Styles.CellFormatCount);
    }

    [Fact]
    public void SetDateOnAFreshColumnAllocatesLikeSetNumber()
    {
        const int n = 5000;
        using Workbook wb = Workbook.Create();
        Worksheet s = wb.Sheets[0];
        for (int i = 1; i <= 100; i++)
        {
            s[i, 3].SetNumber(i);
            s[i, 4].SetDate(Day.AddDays(i));
        }

        long number = Allocated(() => { for (int i = 1; i <= n; i++) s[i, 1].SetNumber(i); });
        long date = Allocated(() => { for (int i = 1; i <= n; i++) s[i, 2].SetDate(Day.AddDays(i)); });
        long range = Allocated(() => s.Range("A1:A" + n).NumberFormat = "0.000");
        Assert.True(date < number + 100L * n, $"SetDate allocated {date / n} B per call, SetNumber {number / n} B.");
        Assert.True(range < 100L * n, $"NumberFormat allocated {range / n} B per cell.");
    }

    private static long Allocated(Action body)
    {
        long before = GC.GetAllocatedBytesForCurrentThread();
        body();
        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}
