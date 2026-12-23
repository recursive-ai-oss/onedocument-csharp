using System.Globalization;
using RecursiveAI.OneDocument.Calc;
using RecursiveAI.OneDocument.Xlsb;

namespace RecursiveAI.OneDocument.Spreadsheets.Biff;

/// <summary>
/// Encodes a formula tree as BIFF8 tokens ([MS-XLS] §2.5.198), the inverse of <see cref="PtgDecoder"/>. Each operand and call is written
/// in the reference, value or array class its place asks for (<see cref="FormulaClasses"/>), and no jump hints (<c>PtgAttrIf</c>, <c>PtgAttrGoto</c>, <c>PtgAttrSpace</c>) are written; the tree does not carry them.
/// Anything the encoder cannot express (structured references, lambdas, spill) makes <see cref="TryEncode"/> return false.
/// </summary>
internal sealed class PtgEncoder
{
    private readonly FormulaContext _ctx;
    private readonly List<byte> _rgce = [];
    private readonly List<byte> _rgcb = [];
    private string? _why;

    public PtgEncoder(FormulaContext ctx)
    {
        _ctx = ctx;
    }

    /// <summary>
    /// When set, references without a sheet prefix that have a relative part are written as <c>PtgRefN</c> and <c>PtgAreaN</c> ([MS-XLS] §2.5.198.88,
    /// §2.5.198.64): the relative parts become offsets from this cell (zero-based row and column), as formulas of conditional formats and
    /// data validation store them.
    /// </summary>
    public (int Row, int Column)? RelativeTo { get; set; }

    /// <summary>The reason the last <see cref="TryEncode"/> failed.</summary>
    public string? Reason => _why;

    /// <summary>
    /// True where the whole formula has to give a reference (a defined name, the source of a validation list); elsewhere it gives a value
    /// ([MS-XLS] §2.5.198.104 Rgce, the rule for each kind of formula).
    /// </summary>
    public bool ReferenceResult { get; set; }

    /// <summary>True for the body of an array formula, where function parameters that take a value take an array.</summary>
    public bool ArrayFormula { get; set; }

    /// <summary>True for a defined name, whose operators Excel writes on arrays.</summary>
    public bool NameFormula { get; set; }

    private bool _volatile;
    private int _calls;
    private bool _inReference;

    /// <summary>Encodes a formula.</summary>
    /// <param name="node">The tree.</param>
    /// <param name="rgce">The tokens.</param>
    /// <param name="rgcb">The extra data.</param>
    /// <returns>True on success.</returns>
    public bool TryEncode(FormulaNode node, out byte[] rgce, out byte[] rgcb)
    {
        _rgce.Clear();
        _rgcb.Clear();
        _why = null;
        _volatile = false;
        _calls = 0;
        _inReference = false;
        if (node.HasTrimReference())
        {
            _why = "trim references";
            rgce = [];
            rgcb = [];
            return false;
        }

        try
        {
            Emit(node, ReferenceResult ? Wanted.Reference : Wanted.Value, NameFormula);
        }
        catch (NotSupportedException ex)
        {
            _why = ex.Message;
            rgce = [];
            rgcb = [];
            return false;
        }

        // PtgAttrSemi marks a formula that is calculated every time ([MS-XLS] §2.5.198.41).
        rgce = _volatile ? [0x19, 0x01, 0, 0, .. _rgce] : [.. _rgce];
        rgcb = [.. _rgcb];
        return true;
    }

    private void B(int b) => _rgce.Add((byte)b);

    private void W(int v)
    {
        B(v & 0xFF);
        B((v >> 8) & 0xFF);
    }

    private void D(uint v)
    {
        W((int)(v & 0xFFFF));
        W((int)(v >> 16));
    }

    private void Emit(FormulaNode n, Wanted wanted, bool array)
    {
        Nesting.Check();
        switch (n)
        {
            case NumberNode x:
                if (x.Value >= 0 && x.Value <= 65535 && x.Value == Math.Floor(x.Value) && !(x.Value == 0 && double.IsNegative(x.Value)))
                {
                    B(0x1E);
                    W((int)x.Value);
                }
                else
                {
                    B(0x1F);
                    long bits = BitConverter.DoubleToInt64Bits(x.Value);
                    for (int i = 0; i < 8; i++)
                    {
                        B((int)((bits >> (8 * i)) & 0xFF));
                    }
                }

                break;
            case TextNode x:
                if (x.Value.Length > 255)
                {
                    throw new NotSupportedException("A text constant longer than 255 characters cannot be a PtgStr.");
                }

                B(0x17);
                WriteShortString(x.Value);
                break;
            case BooleanNode x:
                B(0x1D);
                B(x.Value ? 1 : 0);
                break;
            case ErrorNode x:
                EmitError(x, FormulaClasses.Operand(wanted, array));
                break;
            case MissingNode:
                B(0x16);
                break;
            case CellReferenceNode x:
                if (x.Row.Index > 0x10000 || x.Column.Index > 0x100)
                {
                    throw new NotSupportedException("A reference lies outside the 65,536 x 256 grid of BIFF8.");
                }

                if (x.Prefix is null && RelativeTo is { } bse && (!x.Row.Absolute || !x.Column.Absolute))
                {
                    B(0x0C | FormulaClasses.Operand(wanted, array));
                    W(x.Row.Absolute ? x.Row.Index - 1 : (x.Row.Index - 1 - bse.Row) & 0xFFFF);
                    W((x.Column.Absolute ? x.Column.Index - 1 : (x.Column.Index - 1 - bse.Column) & 0x3FFF) | (x.Column.Absolute ? 0 : 0x4000) | (x.Row.Absolute ? 0 : 0x8000));
                    break;
                }

                if (x.Prefix is null)
                {
                    B(0x04 | FormulaClasses.Operand(wanted, array));
                }
                else
                {
                    B(0x1A | FormulaClasses.Operand(wanted, array));
                    W(Ixti(x.Prefix));
                }

                W(x.Row.Index - 1);
                W(ColWord(x.Column, x.Row));
                break;
            case AreaReferenceNode x:
                EmitArea(x, FormulaClasses.Operand(wanted, array));
                break;
            case NameNode x:
                EmitName(x, FormulaClasses.Operand(wanted, array));
                break;
            case FunctionCallNode x:
                _calls++;
                EmitCall(x, wanted, array);
                _calls--;
                break;
            case UnaryNode { Operator: '@' } x:
                EmitNewerOperator("_xlfn.SINGLE", x.Operand, wanted, array);
                break;
            case SpillNode x:
                EmitNewerOperator("_xlfn.ANCHORARRAY", x.Operand, wanted, array);
                break;
            case UnaryNode x when x.Operator is '-' or '+':
                Emit(x.Operand, Wanted.Value, array);
                B(x.Operator == '-' ? 0x13 : 0x12);
                break;
            case PercentNode x:
                Emit(x.Operand, Wanted.Value, array);
                B(0x14);
                break;
            case ParenNode x:
                Emit(x.Inner, wanted, array);
                B(0x15);
                break;
            case BinaryNode x when !_inReference && ReferenceCache.IsReferenceOperator(x.Operator):
                EmitReference(x, wanted, array);
                break;
            case BinaryNode x:
                Wanted side = x.Operator is BinaryOperator.Range or BinaryOperator.Intersect or BinaryOperator.Union ? Wanted.Reference : Wanted.Value;
                Emit(x.Left, side, array);
                Emit(x.Right, side, array);
                B(BinaryToken(x.Operator));
                break;
            case ArrayConstantNode x:
                EmitArray(x, wanted == Wanted.Value && !array && _calls == 0 ? FormulaClasses.Value : FormulaClasses.Array);
                break;
            default:
                throw new NotSupportedException("A " + n.Kind + " node has no BIFF8 token.");
        }
    }

    // The spill operator and implicit intersection are calls of functions newer than the format.
    private void EmitNewerOperator(string function, FormulaNode operand, Wanted wanted, bool array)
    {
        _calls++;
        EmitCall(new FunctionCallNode(function, [operand]), wanted, array);
        _calls--;
    }

    // A union, an intersection or a range: the token that says what it covers, then the expression ([MS-XLS] §2.5.198.69 to §2.5.198.71).
    private void EmitReference(BinaryNode x, Wanted wanted, bool array)
    {
        int cls = FormulaClasses.Operand(wanted, array);
        int token = ReferenceCache.Classify(x, RelativeTo is null && !NameFormula, cls == FormulaClasses.Reference, 0xFFFF, 0xFF, out var areas, out int error);
        B(token | cls);
        if (token == ReferenceCache.Area)
        {
            D(0);
            AddExtra(areas.Count);
            foreach ((int r1, int r2, int c1, int c2) in areas)
            {
                AddExtra(r1);
                AddExtra(r2);
                AddExtra(c1);
                AddExtra(c2);
            }
        }
        else if (token == ReferenceCache.Error)
        {
            D((uint)error);
        }

        int length = _rgce.Count;
        W(0);
        _inReference = true;
        Emit(x, wanted, array);
        _inReference = false;
        int cce = _rgce.Count - length - 2;
        _rgce[length] = (byte)cce;
        _rgce[length + 1] = (byte)(cce >> 8);
    }

    private void AddExtra(int v)
    {
        _rgcb.Add((byte)v);
        _rgcb.Add((byte)(v >> 8));
    }

    private static int BinaryToken(BinaryOperator op) => op switch
    {
        BinaryOperator.Add => 0x03,
        BinaryOperator.Subtract => 0x04,
        BinaryOperator.Multiply => 0x05,
        BinaryOperator.Divide => 0x06,
        BinaryOperator.Power => 0x07,
        BinaryOperator.Concat => 0x08,
        BinaryOperator.Less => 0x09,
        BinaryOperator.LessOrEqual => 0x0A,
        BinaryOperator.Equal => 0x0B,
        BinaryOperator.GreaterOrEqual => 0x0C,
        BinaryOperator.Greater => 0x0D,
        BinaryOperator.NotEqual => 0x0E,
        BinaryOperator.Intersect => 0x0F,
        BinaryOperator.Union => 0x10,
        BinaryOperator.Range => 0x11,
        _ => throw new NotSupportedException("Unknown operator."),
    };

    private void WriteShortString(string s)
    {
        bool wide = false;
        foreach (char c in s)
        {
            if (c > 0xFF)
            {
                wide = true;
                break;
            }
        }

        B(s.Length);
        B(wide ? 1 : 0);
        foreach (char c in s)
        {
            B(c & 0xFF);
            if (wide)
            {
                B(c >> 8);
            }
        }
    }

    private static int ColWord(RefCoord col, RefCoord row) =>
        ((col.Index - 1) & 0x3FFF) | (col.Absolute ? 0 : 0x4000) | (row.Absolute ? 0 : 0x8000);

    private void EmitError(ErrorNode x, int cls)
    {
        if (x.Error == CalcError.Ref && x.Prefix is not null)
        {
            B(0x1C | cls);
            W(Ixti(x.Prefix));
            D(0);
            return;
        }

        B(0x1C);
        B(x.Error switch
        {
            CalcError.Null => 0x00,
            CalcError.Div0 => 0x07,
            CalcError.Value => 0x0F,
            CalcError.Ref => 0x17,
            CalcError.Name => 0x1D,
            CalcError.Num => 0x24,
            CalcError.NA => 0x2A,
            CalcError.GettingData => 0x2B,
            _ => throw new NotSupportedException("The error " + x.Error + " has no BIFF8 code."),
        });
    }

    private void EmitArea(AreaReferenceNode x, int cls)
    {
        if (x.Prefix is null)
        {
            B(0x05 | cls);
        }
        else
        {
            B(0x1B | cls);
            W(Ixti(x.Prefix));
        }

        int r1 = x.Row1.Index - 1;
        int r2 = x.Row2.Index - 1;
        int c1 = x.Column1.Index - 1;
        int c2 = x.Column2.Index - 1;
        switch (x.AreaKind)
        {
            case AreaKind.Columns:
                r1 = 0;
                r2 = 0xFFFF;
                break;
            case AreaKind.Rows:
                c1 = 0;
                c2 = 0xFF;
                break;
            default:
                break;
        }

        if (r1 > 0xFFFF || r2 > 0xFFFF || c1 > 0xFF || c2 > 0xFF)
        {
            throw new NotSupportedException("A reference lies outside the 65,536 x 256 grid of BIFF8.");
        }

        if (x.Prefix is null && RelativeTo is { } bse && x.AreaKind == AreaKind.Cells && (!x.Row1.Absolute || !x.Column1.Absolute || !x.Row2.Absolute || !x.Column2.Absolute))
        {
            _rgce[^1] = (byte)(0x0D | cls);
            W(x.Row1.Absolute ? r1 : (r1 - bse.Row) & 0xFFFF);
            W(x.Row2.Absolute ? r2 : (r2 - bse.Row) & 0xFFFF);
            W((x.Column1.Absolute ? c1 : (c1 - bse.Column) & 0x3FFF) | (x.Column1.Absolute ? 0 : 0x4000) | (x.Row1.Absolute ? 0 : 0x8000));
            W((x.Column2.Absolute ? c2 : (c2 - bse.Column) & 0x3FFF) | (x.Column2.Absolute ? 0 : 0x4000) | (x.Row2.Absolute ? 0 : 0x8000));
            return;
        }

        W(r1);
        W(r2);
        W((c1 & 0x3FFF) | (x.Column1.Absolute ? 0 : 0x4000) | (x.Row1.Absolute ? 0 : 0x8000));
        W((c2 & 0x3FFF) | (x.Column2.Absolute ? 0 : 0x4000) | (x.Row2.Absolute ? 0 : 0x8000));
    }

    private void EmitName(NameNode x, int cls)
    {
        // Excel turns a formula of an .xls file that passes a function by its name into #VALUE!, in the files it saves itself too.
        if (x.Prefix is null && x.Name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase))
        {
            throw new NotSupportedException("Excel cannot read a function passed by its name from BIFF8.");
        }

        int index = NameIndex(x.Name, x.Prefix?.Sheet);
        if (index < 0)
        {
            throw new NotSupportedException("The name " + x.Name + " is not defined in the workbook's name table.");
        }

        if (_ctx.Unwritten.Contains(index))
        {
            throw new NotSupportedException("The name " + x.Name + " could not be written.");
        }

        B(0x03 | cls);
        W(index);
        W(0);
    }

    private int NameIndex(string name, string? sheet)
    {
        int scope = sheet is null ? -1 : _ctx.SheetNames.FindIndex(s => string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase));
        for (int i = 0; i < _ctx.Names.Count; i++)
        {
            DefinedNameInfo n = _ctx.Names[i];
            if (string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase) && n.SheetScope == scope)
            {
                return i + 1;
            }
        }

        return -1;
    }

    private int Ixti(SheetPrefix p)
    {
        if (p.Workbook is not null || p.Sheet is null)
        {
            throw new NotSupportedException("External references have no internal EXTERNSHEET entry.");
        }

        int first = _ctx.SheetNames.FindIndex(s => string.Equals(s, p.Sheet, StringComparison.OrdinalIgnoreCase));
        int last = p.LastSheet is null ? first : _ctx.SheetNames.FindIndex(s => string.Equals(s, p.LastSheet, StringComparison.OrdinalIgnoreCase));
        if (first < 0 || last < 0)
        {
            throw new NotSupportedException("The sheet " + p.Sheet + " is not in the workbook.");
        }

        int book = _ctx.Books.FindIndex(b => b.IsInternal);
        if (book < 0)
        {
            _ctx.Books.Add(new SupBook { IsInternal = true });
            book = _ctx.Books.Count - 1;
        }

        int at = _ctx.Xti.FindIndex(t => t.Book == book && t.First == first && t.Last == last);
        if (at < 0)
        {
            _ctx.Xti.Add((book, first, last));
            at = _ctx.Xti.Count - 1;
        }

        return at;
    }

    private void EmitCall(FunctionCallNode x, Wanted wanted, bool array)
    {
        string name = x.Name;
        int id = XlsbFunctionTable.TryGetId(name, out int found) ? found : -1;
        bool bare = x.RawName.Length == name.Length;
        if (FormulaClasses.IsVolatile(name))
        {
            _volatile = true;
        }

        // As Excel stores them: the Thai functions and those of Excel 2007 go by their _xlfn. name, the former add-in functions
        // (numbers 384 to 476) by a name of the add-in book.
        bool thai = id is >= 368 and <= 378;
        bool builtIn = id >= 0 && id < 380 && !thai && bare;
        bool addIn = id is >= 384 and <= 476;
        if (!builtIn)
        {
            // Function 255 takes the name as its first argument.
            if (addIn)
            {
                AddInName(name);
            }
            else
            {
                string prefix = thai || id >= 380 ? "_xlfn." : FormulaClasses.BinaryPrefix(name);
                FunctionName(bare && prefix.Length > 0 ? prefix + name : x.RawName);
            }
        }

        bool outer = _inReference;
        _inReference = false;
        FormulaNode[] arguments = FileFormulas.NamedFunctions(name, [.. x.Arguments], []);
        for (int i = 0; i < arguments.Length; i++)
        {
            (Wanted w, bool arr) = FormulaClasses.Argument(name, i, x.Arguments.Count, array, ArrayFormula);
            Emit(arguments[i], w, arr);
        }

        _inReference = outer;

        int cls = FormulaClasses.Call(name, wanted, array);
        int count = x.Arguments.Count + (builtIn ? 0 : 1);
        if (count > 127)
        {
            throw new NotSupportedException("A call has more than 127 arguments.");
        }

        if (builtIn && id == 4 && count == 1)
        {
            // SUM of one argument is PtgAttrSum ([MS-XLS] §2.5.198.42).
            B(0x19);
            B(0x10);
            W(0);
        }
        else if (builtIn && FunctionTable.FixedArgs(id) == count)
        {
            B(0x01 | cls);
            W(id);
        }
        else
        {
            B(0x02 | cls);
            B(count);
            W(builtIn ? id : 255);
        }
    }

    private void FunctionName(string stored)
    {
        int idx = NameIndex(stored, null);
        if (idx < 0)
        {
            _ctx.Names.Add(new DefinedNameInfo { Name = stored, IsFunction = true, Hidden = true });
            idx = _ctx.Names.Count;
        }

        if (_ctx.Unwritten.Contains(idx))
        {
            throw new NotSupportedException("The name " + stored + " could not be written.");
        }

        B(0x03 | FormulaClasses.Reference);
        W(idx);
        W(0);
    }

    // PtgNameX ([MS-XLS] §2.5.198.77) into the add-in book: its EXTERNSHEET entry names no sheet.
    private void AddInName(string name)
    {
        int book = _ctx.Books.FindIndex(b => b.IsAddIn);
        if (book < 0)
        {
            _ctx.Books.Add(new SupBook { IsAddIn = true });
            book = _ctx.Books.Count - 1;
        }

        List<string> names = _ctx.Books[book].ExternNames;
        int at = names.FindIndex(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));
        if (at < 0)
        {
            names.Add(name.ToUpperInvariant());
            at = names.Count - 1;
        }

        int xti = _ctx.Xti.FindIndex(t => t.Book == book);
        if (xti < 0)
        {
            _ctx.Xti.Add((book, -2, -2));
            xti = _ctx.Xti.Count - 1;
        }

        B(0x19 | FormulaClasses.Reference);
        W(xti);
        D((uint)(at + 1));
    }

    private void EmitArray(ArrayConstantNode x, int cls)
    {
        CalcArray a = x.Value;
        if (a.Columns > 256 || a.Rows > 65536)
        {
            throw new NotSupportedException("An array constant is larger than BIFF8 allows.");
        }

        // An array constant is a value only where one value is asked for.
        B(cls);
        for (int i = 0; i < 7; i++)
        {
            B(0);
        }

        _rgcb.Add((byte)(a.Columns - 1));
        _rgcb.Add((byte)((a.Rows - 1) & 0xFF));
        _rgcb.Add((byte)((a.Rows - 1) >> 8));
        for (int r = 0; r < a.Rows; r++)
        {
            for (int c = 0; c < a.Columns; c++)
            {
                CalcValue v = a[r, c];
                switch (v.Kind)
                {
                    case ValueKind.Number:
                        _rgcb.Add(1);
                        AddBits(BitConverter.DoubleToInt64Bits(v.Number));
                        break;
                    case ValueKind.Text:
                        {
                            string s = v.Text;
                            bool wide = false;
                            foreach (char wc in s)
                            {
                                wide |= wc > 0xFF;
                            }

                            _rgcb.Add(2);
                            _rgcb.Add((byte)(s.Length & 0xFF));
                            _rgcb.Add((byte)(s.Length >> 8));
                            _rgcb.Add((byte)(wide ? 1 : 0));
                            foreach (char ch in s)
                            {
                                _rgcb.Add((byte)(ch & 0xFF));
                                if (wide)
                                {
                                    _rgcb.Add((byte)(ch >> 8));
                                }
                            }

                            break;
                        }

                    case ValueKind.Boolean:
                        _rgcb.Add(4);
                        _rgcb.Add((byte)(v.Boolean ? 1 : 0));
                        _rgcb.AddRange(new byte[7]);
                        break;
                    case ValueKind.Error:
                        _rgcb.Add(0x10);
                        _rgcb.Add(v.Error switch
                        {
                            CalcError.Null => 0x00,
                            CalcError.Div0 => 0x07,
                            CalcError.Value => 0x0F,
                            CalcError.Ref => 0x17,
                            CalcError.Name => 0x1D,
                            CalcError.Num => 0x24,
                            CalcError.NA => 0x2A,
                            _ => 0x0F,
                        });
                        _rgcb.AddRange(new byte[7]);
                        break;
                    default:
                        _rgcb.Add(0);
                        _rgcb.AddRange(new byte[8]);
                        break;
                }
            }
        }
    }

    private void AddBits(long bits)
    {
        for (int i = 0; i < 8; i++)
        {
            _rgcb.Add((byte)((bits >> (8 * i)) & 0xFF));
        }
    }

    /// <summary>Describes a failure for reports.</summary>
    public override string ToString() => _why ?? "ok";
}
