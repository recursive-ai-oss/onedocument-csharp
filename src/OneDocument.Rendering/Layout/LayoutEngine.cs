using RecursiveAI.OneDocument.Documents;
using RecursiveAI.OneDocument.Documents.Numbering;

namespace RecursiveAI.OneDocument.Layout;

/// <summary>
/// Lays a document out into pages: sections with their page sizes, margins and columns, headers and footers with page numbers, page
/// borders, watermarks and line numbers, and the paragraphs with widow and orphan control, keep-with-next, keep-lines-together and
/// page-break-before. Tables (see docs/layout-tables.md); footnotes and endnotes (see docs/layout.md); floating objects and fields other than page numbers are later stages and are reported in
/// <see cref="LayoutDocument.Notes"/>.
/// </summary>
public static partial class LayoutEngine
{
    /// <summary>Lays out a document.</summary>
    /// <param name="document">The document. It is read, not changed.</param>
    /// <param name="options">Fonts and limits; null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the layout between paragraphs.</param>
    /// <returns>The pages with their paragraphs, lines and runs, the font substitutions and what was skipped.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="document"/> is null.</exception>
    /// <exception cref="OperationCanceledException">Cancelled.</exception>
    public static LayoutDocument Layout(Document document, LayoutOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(document);
        LayoutOptions opt = options ?? new LayoutOptions();
        CompatSettings compat = CompatSettings.Read(document);
        if (compat.UpdateFields && !opt.UpdateFields)
        {
            // ECMA-376 Part 1 §17.15.1.90 (updateFields): the file asks for its fields to be updated when it is opened, as Word then does.
            opt = opt.WithUpdateFields();
        }

        // Fields first: a table of contents, index or table of authorities that has to be built is built in a private copy, and every
        // field that depends on pages reads the facts of the previous pass (docs/layout-fields.md).
        var pending = new List<LayoutNote>();
        FieldModel model = FieldModel.Build(document);
        Document work = document;
        if (FieldUpdater.NeedsBuild(model, opt))
        {
            (work, model) = FieldUpdater.Apply(document, model, opt, pending);
        }

        IFontProvider fonts = opt.Fonts ?? CreateFonts(work, opt);
        IReadOnlyDictionary<string, DocumentFontInfo> fontTable = DocumentFonts.ReadFontTable(work);
        Document? copy = ReferenceEquals(work, document) ? null : work;

        // One loop for everything that needs the pages of the pass before: field facts (page numbers that move text that moves page
        // numbers) and footnote numbers that restart on each page. A pass stands when it reproduces what it was given.
        FieldFacts? facts = null;
        Dictionary<NoteKey, int>? notePages = null;
        int maxPasses = Math.Clamp(opt.MaxFieldPasses, 1, 50);
        // The sections and their blocks are read once: finding them walks the whole body, which page by page would be the square of its length.
        IReadOnlyList<Section> sections = work.Sections;
        List<BlockElement> body = [.. work.Body.Blocks()];
        for (int pass = 1; ; pass++)
        {
            opt.ResultSink?.Reset();
            var env = new FieldEnv { Doc = work, Model = model, Options = opt, Facts = facts };
            var ctx = new LayoutContext(work, fonts, compat, fontTable) { Fields = env, NotePlan = NotePlan.Build(work, sections, body, notePages), Body = body, HeaderFooters = new HeaderFooterStories(work, sections) };
            env.Notes = ctx.NotePlan;
            ctx.Notes.AddRange(pending);
            var flow = new Flow(ctx, opt, facts?.Totals, probe: false);
            for (int s = 0; s < sections.Count; s++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                bool balance = s + 1 < sections.Count && sections[s + 1].BreakType == SectionBreakType.Continuous;
                flow.RunSection(sections[s], balance, cancellationToken);
                if (flow.Stopped)
                {
                    break;
                }
            }

            flow.Finish();
            // Footnote numbers that restart on each page depend on where the references land.
            bool notesSettled = !ctx.NotePlan.UsesPageRestart || ctx.NoteRefPages.Count == (notePages?.Count ?? -1) && ctx.NoteRefPages.All(p => notePages!.TryGetValue(p.Key, out int pg) && pg == p.Value);
            FieldFacts? built = env.UsedFacts ? FieldFacts.Build(flow.Pages, model, PageTotals.Of(flow.Pages, sections.Count), sections) : null;
            bool fieldsSettled = built is null || (facts is not null && facts.Equals(built));
            int limit = Math.Max(env.UsedFacts ? maxPasses : 1, ctx.NotePlan.UsesPageRestart ? 4 : 1);
            if ((fieldsSettled && notesSettled) || pass >= limit)
            {
                if (!fieldsSettled)
                {
                    ctx.Notes.Add(new LayoutNote("layout.fields-unsettled", $"Page-dependent fields still changed the pages after {pass} passes; the last pass stands.", null));
                }

                if (!notesSettled)
                {
                    ctx.NoteOnce("layout.note-numbering-unsettled", "layout.note-numbering-unsettled", "Footnote numbers that restart on each page did not settle after four layout passes; the last pass is used.", null);
                }

                return new LayoutDocument(flow.Pages, ctx.FontNotes, ctx.Notes, ctx.Compat.Mode, pass, copy);
            }

            facts = built;
            notePages = new Dictionary<NoteKey, int>(ctx.NoteRefPages);
        }
    }

    private static FontLibrary CreateFonts(Document document, LayoutOptions opt)
    {
        FontLibrary fonts = FontLibrary.CreateDefault();
        fonts.AddOptionalPackages();
        if (opt.UseEmbeddedFonts)
        {
            DocumentFonts.AddEmbeddedFonts(document, fonts);
        }

        return fonts;
    }

    // The page-by-page placement state. Page set-up (section geometry, headers and footers, columns, decorations) is in Pages/Flow.Pages.cs.
    // Counts the header and footer paragraphs formatted on this thread, for the test that bounds the work.
    [ThreadStatic]
    internal static long StoryParagraphsFormatted;

    private sealed partial class Flow(LayoutContext ctx, LayoutOptions options, PageTotals? totals, bool probe)
    {
        private readonly List<LayoutPage> _pages = [];
        private LayoutPage? _page;
        private double _y;
        private bool _pageHasContent;
        private bool _honourSpaceBefore = true;
        private double _pendingAfter;
        private FormattedParagraph? _previous;
        private int _sectionIndex;
        private double _textWidth;
        private bool _forceBreakBeforeNext;
        private bool _forceIsColumn;

        private LayoutContext Ctx => ctx;

        public bool Stopped { get; private set; }

        public IReadOnlyList<LayoutPage> Pages => _pages;

        public void Finish()
        {
            if (_pages.Count == 0)
            {
                // An empty document still has one page.
                StartPage();
            }

            // Footnote text that did not fit continues on pages of its own; each page takes at least one more line of it.
            while (_carry.Count > 0 && !Stopped && !probe)
            {
                StartPage();
            }

            FinalizePage();
        }

        private void Collect(IEnumerable<BlockElement> elements, List<FormattedParagraph> into, CancellationToken ct)
        {
            Nesting.Check();
            DropCapInfo? pendingCap = null;
            FormattedFrameBlock? openFrame = null;
            foreach (BlockElement b in elements)
            {
                ct.ThrowIfCancellationRequested();
                if (b is not Paragraph)
                {
                    openFrame = null;
                }

                switch (b)
                {
                    case Paragraph p:
                        FrameInfo? frame = FrameInfo.Read(p.ResolvedProperties);
                        if (frame is { DropCap: "drop" or "margin" })
                        {
                            // The capital belongs to the paragraph after it; it is set when that paragraph is placed.
                            FormattedParagraph capFp = ParagraphFormatter.Format(p, ctx, 30000);
                            pendingCap = new DropCapInfo(capFp, frame);
                            break;
                        }

                        if (frame is not null)
                        {
                            if (openFrame is not null && openFrame.Frame.Key == frame.Key)
                            {
                                openFrame.Paragraphs.Add(p);
                            }
                            else
                            {
                                openFrame = new FormattedFrameBlock { Source = p, Frame = frame };
                                openFrame.Paragraphs.Add(p);
                                into.Add(openFrame);
                            }

                            break;
                        }

                        openFrame = null;
                        FormattedParagraph fp = ParagraphFormatter.Format(p, ctx, _textWidth);
                        fp.DropCap = pendingCap;
                        pendingCap = null;
                        SnapToGrid(fp);
                        into.Add(fp);
                        break;
                    case BlockContentControl cc:
                        Collect(cc.Content.Blocks(), into, ct);
                        break;
                    case Table t:
                        into.Add(TableFormatter.FormatBlock(t, ctx, _textWidth));
                        break;
                    default:
                        ctx.NoteOnce("layout.block-skipped", "layout.block-skipped", "A block that is not a paragraph or a table is left out of the pages.", b);
                        break;
                }
            }
        }

        // Overflow: the next column of the region if there is one, else a new page.
        private void NewPage(bool honourSpace)
        {
            AdvanceColumnOrPage();
            _honourSpaceBefore = honourSpace || _pages.Count == 1;
        }

        // A hard page break or page-break-before: always a new page, even in a multi-column section.
        private void ForcePage(bool honourSpace)
        {
            StartPage();
            _honourSpaceBefore = honourSpace || _pages.Count == 1;
        }

        private double Gap(FormattedParagraph fp)
        {
            double before = fp.SpaceBefore;
            double after = _pendingAfter;
            if (_previous is not null && fp.StyleId == _previous.StyleId)
            {
                if (fp.ContextualSpacing)
                {
                    before = 0;
                }

                if (_previous.ContextualSpacing)
                {
                    after = 0;
                }
            }

            if (!_pageHasContent)
            {
                // Word drops space before at the top of a page that came from a natural break; the first page and pages that start at a
                // forced break keep it (to be confirmed against Word's own output; see docs/layout.md).
                return _honourSpaceBefore ? before : 0;
            }

            // Observed in Word 16.0.20527: the gap between two paragraphs is the larger of space after and space before, not their sum.
            return Math.Max(after, before);
        }

        private void Place(List<FormattedParagraph> blocks, int index)
        {
            FormattedParagraph fp = blocks[index];
            if (fp is FormattedTableBlock tableBlock)
            {
                PlaceTable(tableBlock.Table);
                return;
            }

            if (fp is FormattedFrameBlock frameBlock)
            {
                PlaceFrame(frameBlock);
                return;
            }

            if (NeedsPage)
            {
                StartPage();
                if (Stopped)
                {
                    return;
                }
            }

            if (_forceBreakBeforeNext)
            {
                _forceBreakBeforeNext = false;
                if (!_pageHasContent)
                {
                    // Nothing follows a break on an empty page or column: no blank one is made.
                }
                else if (_forceIsColumn)
                {
                    // ECMA-376 Part 1 §17.3.3.1 (br type=column): the text after it starts in the next column; with one column that is the next page.
                    NewPage(honourSpace: true);
                }
                else
                {
                    ForcePage(honourSpace: true);
                }
            }

            if (fp.PageBreakBefore && _pageHasContent)
            {
                ForcePage(honourSpace: true);
            }

            // Keep with next: the paragraph stays on the page with the first lines of the next one.
            if (fp.KeepNext && _pageHasContent && index + 1 < blocks.Count)
            {
                double need = Gap(fp) + Total(fp, 0, fp.Lines.Count);
                int j = index + 1;
                int guard = 0;
                FormattedParagraph cur = fp;
                while (j < blocks.Count && guard++ < 20)
                {
                    FormattedParagraph next = blocks[j];
                    need += Math.Max(cur.SpaceAfter, next.SpaceBefore);
                    if (next.KeepNext)
                    {
                        need += Total(next, 0, next.Lines.Count);
                        cur = next;
                        j++;
                        continue;
                    }

                    need += Total(next, 0, Math.Min(next.Lines.Count, 2));
                    break;
                }

                if (_y + need > _limitBottom + 0.01 && need <= _limitBottom - _regionTop)
                {
                    NewPage(honourSpace: false);
                }
            }

            int placed = 0;
            while (placed < fp.Lines.Count && !Stopped)
            {
                bool wantSpace = NeedsFloatSpace(fp);
                if (Math.Abs(fp.FormattedWidth - _textWidth) > 0.5 || wantSpace || fp.Reflowed)
                {
                    // The column the text moved to has another width, or objects on the page take part of it: cut the lines again, keeping
                    // the ones already placed, and resume where the text had got to. The lines are cut around what is on the page now.
                    double gapNow = Gap(fp);
                    double y0 = _y + (placed == 0 ? gapNow : 0);
                    ILineSpace? space = wantSpace ? BuildSpace(fp, y0, placed == 0 ? fp.BorderTopHeight : 0, includeOwn: placed == 0) : null;
                    DropCapInfo? dropCap = fp.DropCap;
                    fp = ParagraphFormatter.Format(fp.Source, ctx, _textWidth, space, placed > 0 ? fp : null, placed);
                    fp.DropCap = dropCap;
                    SnapToGrid(fp);
                    blocks[index] = fp;
                    if (placed >= fp.Lines.Count)
                    {
                        break;
                    }
                }

                double gap = Gap(fp);
                double avail = _limitBottom - (_y + (placed == 0 ? gap : 0));
                double remainingHeight = Total(fp, placed, fp.Lines.Count - placed, includeTop: placed == 0);
                int count;
                bool withNotes = fp.HasNoteRefs && NotesActive;
                if (!withNotes && remainingHeight <= avail + 0.01)
                {
                    count = fp.Lines.Count - placed;
                }
                else
                {
                    count = withNotes ? FitLinesNotes(fp, placed, placed == 0 ? gap : 0) : FitLines(fp, placed, avail);
                    int remainingLines = fp.Lines.Count - placed;
                    bool keepTogether = fp.KeepLines && placed == 0 && count < remainingLines;
                    if (fp.WidowControl && count < remainingLines)
                    {
                        // Orphan control keeps two lines at the bottom, widow control two at the top of the next page.
                        if (placed == 0 && count < 2 && remainingLines >= 2)
                        {
                            count = 0;
                        }
                        else if (remainingLines - count == 1)
                        {
                            count = placed == 0 && count - 1 < 2 ? 0 : count - 1;
                        }
                    }

                    if (keepTogether)
                    {
                        count = 0;
                    }

                    if (count <= 0)
                    {
                        if (_pageHasContent)
                        {
                            NewPage(honourSpace: false);
                            continue;
                        }

                        count = Math.Max(1, withNotes ? FitLinesNotes(fp, placed, placed == 0 ? gap : 0) : FitLines(fp, placed, avail));
                    }
                }

                // A page or column break in the middle of a paragraph ends the lines on this page after the line that holds it.
                for (int k = placed; k < placed + count; k++)
                {
                    if (fp.Lines[k].EndsWithPageBreak)
                    {
                        count = k - placed + 1;
                        break;
                    }
                }

                Emit(fp, placed, count, gap, placed == 0, placed + count >= fp.Lines.Count);
                placed += count;
                if (placed < fp.Lines.Count)
                {
                    if (_forceBreakBeforeNext)
                    {
                        _forceBreakBeforeNext = false;
                        if (_forceIsColumn)
                        {
                            NewPage(honourSpace: true);
                        }
                        else
                        {
                            ForcePage(honourSpace: true);
                        }
                    }
                    else
                    {
                        NewPage(honourSpace: false);
                    }
                }
            }

            _previous = fp;
            _pendingAfter = fp.SpaceAfter + fp.BorderBottomHeight * 0;
        }

        private static double Total(FormattedParagraph fp, int from, int count, bool includeTop = true)
        {
            double h = 0;
            for (int i = from; i < from + count && i < fp.Lines.Count; i++)
            {
                h += fp.Lines[i].Advance;
            }

            if (includeTop && from == 0)
            {
                h += fp.BorderTopHeight;
            }

            if (from + count >= fp.Lines.Count)
            {
                h += fp.BorderBottomHeight;
            }

            return h;
        }

        private static int FitLines(FormattedParagraph fp, int from, double avail)
        {
            double h = from == 0 ? fp.BorderTopHeight : 0;
            int n = 0;
            for (int i = from; i < fp.Lines.Count; i++)
            {
                h += fp.Lines[i].Advance;
                if (h > avail + 0.01)
                {
                    break;
                }

                n++;
            }

            return n;
        }

        private void Emit(FormattedParagraph fp, int from, int count, double gap, bool first, bool last)
        {
            LayoutPage page = _page!;
            double top = _y + (first || !_pageHasContent ? gap : 0);
            if (!first)
            {
                top = _y;
            }

            LayoutParagraph lp = ParagraphEmitter.Build(fp, from, count, _colX, top, first, last, out double y, out bool breakAfter);
            lp.Story = _story;
            lp.Column = _colIndex;
            if (fp.NoteRole is { } noteRole)
            {
                lp.NoteRole = noteRole;
                lp.NoteId = fp.NoteId;
            }

            bool columnBreak = false;
            if (breakAfter)
            {
                // The break that ended the lines is a column break when its character is U+000E.
                for (int i = from + count - 1; i >= from; i--)
                {
                    FormattedLine fl = fp.Lines[i];
                    if (fl.EndsWithPageBreak)
                    {
                        columnBreak = fl.TextLength > 0 && fp.Text[fl.TextStart + fl.TextLength - 1] == '\u000E';
                        break;
                    }
                }
            }

            if (_story == LayoutStory.Body)
            {
                int n = 0;
                foreach (LayoutLine line in lp.Lines)
                {
                    FormattedLine fl = fp.Lines[from + n++];
                    if (!fl.SameRow)
                    {
                        NumberLine(fp, fl, line, line.Baseline - fl.Ascent, _colX);
                    }
                }
            }

            page.Add(lp);
            if (_story == LayoutStory.Body && !probe)
            {
                if (fp.HasNoteRefs)
                {
                    CommitNoteRefs(fp, from, lp);
                }

                if (fp.NoteRole == LayoutNoteRole.Separator)
                {
                    AddEndnoteRule(page, lp);
                }
            }

            // After the notes: the footnote area the references reserved is known, and objects keep above it.
            if (first)
            {
                CommitFloats(fp, lp, top);
                if (fp.DropCap is { } cap)
                {
                    FloatBox? capBox = DropCapBox(fp, top, out LayoutRect capRect, out double capTop);
                    LayoutParagraph capLp = ParagraphEmitter.Build(cap.Paragraph, 0, cap.Paragraph.Lines.Count, capRect.X, capTop, true, true, out _, out _);
                    capLp.Bounds = capLp.Bounds with { Width = capRect.Width };
                    capLp.Story = _story;
                    capLp.Column = _colIndex;
                    page.Add(capLp);
                    if (capBox is not null && _story == LayoutStory.Body)
                    {
                        page.FloatBoxes.Add(capBox);
                    }
                }
            }

            _y = y;
            _pageHasContent = true;
            _honourSpaceBefore = true;
            _regionMaxY = Math.Max(_regionMaxY, y);
            if (breakAfter && _story == LayoutStory.Body)
            {
                _forceBreakBeforeNext = true;
                _forceIsColumn = columnBreak;
            }
        }
    }
}
