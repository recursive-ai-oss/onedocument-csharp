namespace RecursiveAI.OneDocument.Spreadsheets.Tests.Biff;

/// <summary>One drawn object of a generated sheet: its Obj record, its shape and, when it holds text, its TxO records.</summary>
internal sealed record XlsDrawn(int ObjectType = 0x06, int ShapeType = 202, string? Text = null)
{
    public (int Start, int Font)[] Runs { get; init; } = [(0, 0)];

    /// <summary>colL, dxL, rwT, dyT, colR, dxR, rwB, dyB.</summary>
    public int[] Anchor { get; init; } = [1, 0, 1, 0, 4, 512, 5, 128];

    public int AnchorFlags { get; init; }

    public (int Id, uint Value)[] Properties { get; init; } = [];

    public int Alignment { get; init; } = 0x0212;

    public int Rotation { get; init; }

    public bool Linked { get; init; }

    /// <summary>Of a group: the space its members' rectangles are given in.</summary>
    public int[] Space { get; init; } = [0, 0, 1000, 1000];

    /// <summary>Of a member of a group: its rectangle in the group's space.</summary>
    public int[] Child { get; init; } = [0, 0, 100, 100];

    /// <summary>The number of the defined name of the macro the object runs, from 1.</summary>
    public int Macro { get; init; }

    public string? Name { get; init; }

    /// <summary>Members make this object a group.</summary>
    public XlsDrawn[] Members { get; init; } = [];
}

/// <summary>Builds the drawing records of a BIFF8 sheet the way [MS-XLS] §2.1.7.20.5 orders them: MsoDrawing, Obj and TxO per shape.</summary>
internal static class XlsDrawingBuilder
{
    private static byte[] Escher(int version, int instance, int type, byte[] data, int extra = 0) =>
        [.. new Bytes().U16((instance << 4) | version).U16(type).U32((uint)(data.Length + extra)).ToArray(), .. data];

    public static byte[][] Records(params XlsDrawn[] shapes) => Records(int.MaxValue, shapes);

    /// <summary>
    /// As Excel lays out a large drawing: from the shape numbered <paramref name="continuedFrom"/> on (counting from 0), the pieces of the
    /// drawing are CONTINUE records, the first of them right after the CONTINUE records of the text before it.
    /// </summary>
    public static byte[][] Records(int continuedFrom, XlsDrawn[] shapes, bool shortLengths = false)
    {
        var records = new List<byte[]>();
        int id = 1;
        int total = 0;
        var pieces = new List<(byte[] Drawing, XlsDrawn Shape, int Id)>();

        // Adds a shape or a group with everything in it and returns the bytes it takes in the containers around it.
        int Add(XlsDrawn s, bool child)
        {
            int at = pieces.Count;
            pieces.Add((Container(s, id, child), s, id));
            id++;
            int size = pieces[at].Drawing.Length + (s.Text is null ? 0 : 8);
            if (s.Members.Length == 0)
            {
                return size;
            }

            foreach (XlsDrawn m in s.Members)
            {
                size += Add(m, child: true);
            }

            pieces[at] = ([.. Escher(0xF, 0, 0xF003, [], size), .. pieces[at].Drawing], s, pieces[at].Id);
            return size + 8;
        }

        foreach (XlsDrawn s in shapes)
        {
            int size = Add(s, child: false);

            // As Excel sometimes leaves them: the containers around the shapes count only the first.
            total = shortLengths && total > 0 ? total : total + size;
        }

        byte[] patriarch = Escher(0xF, 0, 0xF004, [.. Escher(1, 0, 0xF009, new byte[16]), .. Escher(2, 0, 0xF00A, new Bytes().U32(1024).U32(5).ToArray())]);
        byte[] fdg = Escher(0, 1, 0xF008, new Bytes().U32((uint)id).U32((uint)(1024 + id)).ToArray());
        byte[] head = [.. Escher(0xF, 0, 0xF002, [], fdg.Length + 8 + patriarch.Length + total), .. fdg, .. Escher(0xF, 0, 0xF003, [], patriarch.Length + total), .. patriarch];
        for (int i = 0; i < pieces.Count; i++)
        {
            (byte[] drawing, XlsDrawn s, int number) = pieces[i];
            int type = i < continuedFrom ? 0x00EC : 0x003C;
            records.Add(XlsBuilder.Rec(type, i == 0 ? [.. head, .. drawing] : drawing));
            records.Add(Obj(s.ObjectType, number, s.Macro, group: s.Members.Length > 0));
            if (s.Text is not null)
            {
                records.Add(XlsBuilder.Rec(type, Escher(0, 0, 0xF00D, [])));
                records.AddRange(Text(s));
            }
        }

        return [.. records];
    }

    public static byte[] Obj(int type, int id, int macro = 0, bool group = false, int flags = 0x6011)
    {
        Bytes b = new Bytes().U16(0x15).U16(18).U16(type).U16(id).U16(flags).Raw(new byte[12]);
        if (group)
        {
            b.U16(0x06).U16(2).U16(0);
        }

        if (macro != 0)
        {
            // FtMacro: an ObjFmla holding one PtgName.
            b.U16(0x04).U16(12).U16(5).U32(0).U8(0x23).U32((uint)macro).U8(0);
        }

        return XlsBuilder.Rec(0x005D, b.U32(0));
    }

    public static byte[][] Text(XlsDrawn s)
    {
        string text = s.Text ?? string.Empty;
        var head = new Bytes().U16(s.Alignment).U16(s.Rotation).Raw(new byte[6]).U16(text.Length).U16(text.Length == 0 ? 0 : (s.Runs.Length + 1) * 8).U16(0);
        head = s.Linked ? head.U16(12).U16(5).U32(0).Raw(0x24, 0, 0, 11, 0, 0) : head.U16(0); // linked to $L$1
        var records = new List<byte[]> { XlsBuilder.Rec(0x01B6, head) };
        if (text.Length == 0)
        {
            return [.. records];
        }

        records.Add(XlsBuilder.Rec(0x003C, new Bytes().Chars8(text)));
        var runs = new Bytes();
        foreach ((int start, int font) in s.Runs)
        {
            runs.U16(start).U16(font).U32(0);
        }

        records.Add(XlsBuilder.Rec(0x003C, runs.U16(text.Length).U16(0).U32(0)));
        return [.. records];
    }

    private static byte[] Container(XlsDrawn s, int id, bool child)
    {
        var properties = new Bytes();
        foreach ((int pid, uint value) in s.Properties)
        {
            properties.U16(pid).U32(value);
        }

        if (s.Name is not null)
        {
            properties.U16(0x8380).U32((uint)(2 * (s.Name.Length + 1)));
            foreach (char c in s.Name + "\0")
            {
                properties.U16(c);
            }
        }

        var anchor = new Bytes();
        if (child)
        {
            foreach (int v in s.Child)
            {
                anchor.U32((uint)v);
            }
        }
        else
        {
            anchor.U16(s.AnchorFlags);
            foreach (int v in s.Anchor)
            {
                anchor.U16(v);
            }
        }

        byte[] body =
        [
            .. s.Members.Length > 0 ? Escher(1, 0, 0xF009, s.Space.Aggregate(new Bytes(), (b, v) => b.U32((uint)v)).ToArray()) : [],
            .. Escher(2, s.Members.Length > 0 ? 0 : s.ShapeType, 0xF00A, new Bytes().U32((uint)(1024 + id)).U32((s.Members.Length > 0 ? 0x201u : 0xA00u) | (child ? 2u : 0u)).ToArray()),
            .. Escher(3, s.Properties.Length + (s.Name is null ? 0 : 1), 0xF00B, properties.ToArray()),
            .. Escher(0, 0, child ? 0xF00F : 0xF010, anchor.ToArray()),
            .. Escher(0, 0, 0xF011, []),
        ];
        return Escher(0xF, 0, 0xF004, body, s.Text is null ? 0 : 8);
    }

    /// <summary>A workbook file with one sheet, named S unless said otherwise, holding a number in A1 and these objects.</summary>
    public static byte[] File(XlsDrawn[] shapes, string sheet = "S", byte[][]? fonts = null) =>
        XlsBuilder.InCompoundFile(XlsBuilder.Workbook([(sheet, [XlsBuilder.Rec(0x0225, new Bytes().U16(0).U16(255)), XlsBuilder.Number(0, 0, 15, 1), .. Records(shapes)])], fonts: fonts));
}
