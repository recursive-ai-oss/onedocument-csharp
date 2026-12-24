namespace RecursiveAI.OneDocument.Tests;

public class RangeIndexTests
{
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void Answers_as_a_search_of_every_range_does(int seed)
    {
        var random = new Random(seed);
        for (int trial = 0; trial < 200; trial++)
        {
            // Small coordinates, so that ranges overlap, nest, share corners and repeat.
            var ranges = Enumerable.Range(0, random.Next(0, 30)).Select(_ =>
            {
                int top = random.Next(1, 20), left = random.Next(1, 12);
                return (Top: top, Left: left, Bottom: top + random.Next(0, 10), Right: left + random.Next(0, 6));
            }).ToList();
            var index = new RangeIndex(ranges);
            for (int row = 0; row <= 31; row++)
            {
                for (int column = 0; column <= 19; column++)
                {
                    var holding = ranges.Select((r, i) => (r, i)).Where(x => row >= x.r.Top && row <= x.r.Bottom && column >= x.r.Left && column <= x.r.Right).ToList();
                    Assert.Equal(holding.Count == 0 ? -1 : holding[^1].i, index.Find(row, column));
                    Assert.Equal(holding.Any(x => row != x.r.Top || column != x.r.Left), index.Covers(row, column));
                }
            }
        }
    }

    // A search that walked the ranges would make this many billions of steps.
    [Fact]
    public void A_range_as_tall_as_the_sheet_does_not_make_lookups_visit_the_ranges_below_it()
    {
        const int Rows = 200_000;
        var index = new RangeIndex(Enumerable.Range(1, Rows).Select(r => (r, 2, r, 3)).Prepend((1, 1, Rows, 1)));

        for (int row = 1; row <= Rows; row++)
        {
            Assert.Equal(0, index.Find(row, 1));
            Assert.Equal(row, index.Find(row, 3));
            Assert.Equal(-1, index.Find(row, 4));
        }
    }
}
