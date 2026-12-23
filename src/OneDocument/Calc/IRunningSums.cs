namespace RecursiveAI.OneDocument.Calc;

// A resolver that can give the SUM of one block without reading the block again for every formula that sums a longer one from the same start.
internal interface IRunningSums
{
    bool TryRunningSum(in CellArea area, out CalcValue sum);
}
