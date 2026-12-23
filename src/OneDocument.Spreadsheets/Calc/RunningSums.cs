using RecursiveAI.OneDocument.Calc;

namespace RecursiveAI.OneDocument.Spreadsheets.Calc;

// The totals down blocks that start at the same place, row by row, kept while the cells cannot change. SUM adds in row order, so the total
// to a row is, bit for bit, the one SUM gives for the block that ends there, and a column of running totals costs one reading of its data.
internal sealed class RunningSums
{
    private sealed class Total
    {
        public int Next = -1;
        public readonly List<int> Rows = [];
        public readonly List<double> Sums = [];
        public int ErrorRow = int.MaxValue;
        public CalcValue Error;
    }

    private readonly System.Collections.Concurrent.ConcurrentDictionary<(int Sheet, int Row, int First, int Last), Total> _totals = new();

    public CalcValue Sum(int sheet, Worksheet ws, in CellArea area)
    {
        Total total = _totals.GetOrAdd((sheet, area.Row1, area.Column1, area.Column2), static _ => new Total());
        lock (total)
        {
            List<RowData> rows = ws.Store.Rows;
            if (total.Next < 0)
            {
                int first = ws.Store.FindRowIndex(area.Row1);
                total.Next = first < 0 ? ~first : first;
            }

            for (; total.Next < rows.Count && rows[total.Next].Row <= area.Row2 && total.ErrorRow == int.MaxValue; total.Next++)
            {
                RowData r = rows[total.Next];
                double sum = total.Sums.Count == 0 ? 0 : total.Sums[^1];
                int start = r.Find(area.Column1 - 1);
                for (int i = start < 0 ? ~start : start; i < r.Count && r.Cols[i] + 1 <= area.Column2; i++)
                {
                    CalcValue value = CalcEngine.ToCalc(ws, RowData.Decode(r.Kinds[i], r.Data[i]));
                    if (value.IsError)
                    {
                        total.ErrorRow = r.Row;
                        total.Error = value;
                        break;
                    }

                    if (value.Kind == ValueKind.Number)
                    {
                        sum = Evaluator.AddSnapped(sum, value.Number);
                    }
                }

                total.Rows.Add(r.Row);
                total.Sums.Add(sum);
            }

            if (total.ErrorRow <= area.Row2)
            {
                return total.Error;
            }

            int at = total.Rows.BinarySearch(area.Row2);
            at = at < 0 ? ~at - 1 : at;
            double result = at < 0 ? 0 : total.Sums[at];
            return double.IsFinite(result) ? CalcValue.FromNumber(result) : CalcValue.FromError(CalcError.Num);
        }
    }
}
