using System.Text;
using RecursiveAI.OneDocument.Charts;

namespace RecursiveAI.OneDocument.Rendering.Tests;

public class DeepInputTests
{
    [Theory]
    [InlineData(3, false)]
    [InlineData(100_000, true)]
    public void AChartWithEndlessCategoryLevelsIsRefused(int levels, bool refused) => SmallStack.Run(() =>
    {
        const string level = "<cx:lvl ptCount=\"1\"><cx:pt idx=\"0\">x</cx:pt></cx:lvl>";
        byte[] part = Encoding.UTF8.GetBytes(
            "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chartData><cx:data id=\"0\"><cx:strDim type=\"cat\">"
            + string.Concat(Enumerable.Repeat(level, levels))
            + "</cx:strDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"treemap\"><cx:dataId val=\"0\"/></cx:series>"
            + "</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>");

        if (refused)
        {
            var e = Assert.Throws<OfficeLimitException>(() => ChartReader.Read(part));
            Assert.Equal(nameof(OfficeLimits.MaxRecursionDepth), e.LimitName);
        }
        else
        {
            Assert.NotNull(ChartReader.Read(part));
        }
    });
}
