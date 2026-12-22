using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Tests.Calc;

/// <summary>Trim references in the form a file stores them.</summary>
public class TrimFunctionTests
{
    [Theory]
    [InlineData("SUM(A2.:A4)", "SUM(_xlfn._TRO_LEADING(A2:A4))")]
    [InlineData("SUM(A2:.A4)", "SUM(_xlfn._TRO_TRAILING(A2:A4))")]
    [InlineData("SUM(A2.:.A4)", "SUM(_xlfn._TRO_ALL(A2:A4))")]
    [InlineData("SUM( $A:.$B , 1.:.3)", "SUM( _xlfn._TRO_TRAILING($A:$B) , _xlfn._TRO_ALL(1:3))")]
    [InlineData("'My Sheet'!A1:.B9", "_xlfn._TRO_TRAILING('My Sheet'!A1:B9)")]
    [InlineData("A1.:INDEX(B:B,3)", "_xlfn._TRO_LEADING(A1:INDEX(B:B,3))")]
    [InlineData("_xlfn.XLOOKUP(1,A1:.A9,B1:B9)&\"x.:y\"", "_xlfn.XLOOKUP(1,_xlfn._TRO_TRAILING(A1:A9),B1:B9)&\"x.:y\"")]
    [InlineData("\"a.:b\"", "\"a.:b\"")]
    [InlineData("SUM(A2:A4)", "SUM(A2:A4)")]
    [InlineData("SUM(A1.:", "SUM(A1.:")]
    public void TrimReferencesBecomeFunctionCalls(string typed, string stored)
    {
        Assert.Equal(stored, TrimFunctions.ToFileForm(typed, OfficeLimits.Default));
        Assert.Equal(stored, TrimFunctions.ToFileForm(stored, OfficeLimits.Default));
    }
}
