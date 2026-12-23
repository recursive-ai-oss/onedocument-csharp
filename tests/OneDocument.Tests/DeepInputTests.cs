using System.Buffers.Binary;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Calc.OpenFormula;
using RecursiveAI.OneDocument.Diagnostics;
using RecursiveAI.OneDocument.Ole;

namespace RecursiveAI.OneDocument.Tests;

public class DeepInputTests
{
    // A property set whose one value is a vector holding a variant that is again such a vector, `depth` times.
    private static byte[] NestedVectors(int depth)
    {
        var b = new List<byte>();
        void U32(uint v) => b.AddRange(BitConverter.GetBytes(v));
        U32(0x0000FFFE); // byte order, version 0
        U32(0x00020006);
        b.AddRange(new byte[16]);
        U32(1);
        b.AddRange(new Guid("f29f85e0-4ff9-1068-ab91-08002b27b3d9").ToByteArray());
        U32(48);
        U32((uint)(16 + (depth * 8) + 8));
        U32(1);
        U32(2);
        U32(16);
        for (int i = 0; i < depth; i++)
        {
            U32(0x100C);
            U32(1);
        }

        U32(3);
        U32(7);
        return [.. b];
    }

    [Theory]
    [InlineData(100, false)]
    [InlineData(100_000, true)]
    public void Property_values_nested_in_each_other_are_bounded(int depth, bool dropped) => SmallStack.Run(() =>
    {
        var context = new OpenContext(defects: new DefectCollection(100));
        OlePropertySets sets = OlePropertySets.Read(NestedVectors(depth), context);
        Assert.NotNull(sets);
        Assert.Equal(dropped, ((DefectCollection)context.Defects).Any(static d => d.Code == "ole.propset-too-deep"));
    });

    [Fact]
    public void A_formula_parser_with_a_raised_depth_limit_still_stops_before_the_stack_does() => SmallStack.Run(() =>
    {
        var limits = new OfficeLimits { MaxFormulaDepth = 1_000_000, MaxFormulaLength = 1_000_000 };
        string deep = new string('(', 100_000) + "1" + new string(')', 100_000);
        Assert.False(FormulaParser.TryParse(deep, out _, out _, new FormulaParserOptions { Limits = limits }));
        Assert.False(OpenFormulaParser.TryParse("of:=" + deep, out _, out _, new OpenFormulaParseOptions { Limits = limits }));
    });
}
