using System.Text;
using RecursiveAI.OneDocument.Markup;

namespace RecursiveAI.OneDocument.Documents.Revisions;

public sealed partial class RevisionAuthor
{
    // The matches of one search in one paragraph, replaced from the last to the first. Editing one match at a time would read the whole
    // paragraph, and copy the run being split, once per match: the square of their number. So every match edge is made a run boundary
    // first, halving as it goes, and the paragraph is read once. The runs come out as one edit at a time would leave them.
    internal sealed class ParagraphMatches
    {
        private readonly MarkupNode _paragraph;
        private readonly WmlWriter _writer;
        private List<Atom> _atoms;

        public ParagraphMatches(MarkupNode paragraph, IEnumerable<(int Index, int Length)> matches)
        {
            _paragraph = paragraph;
            _writer = WmlWriter.For(paragraph);
            var edges = new SortedSet<int>();
            foreach ((int index, int length) in matches)
            {
                if (length > 0)
                {
                    edges.Add(index);
                    edges.Add(index + length);
                }
            }

            SplitAll(paragraph, [.. edges]);
            _atoms = Atoms(paragraph);
        }

        /// <summary><see cref="RevisionAuthor.ReplacePlain"/> for one of the matches.</summary>
        public void ReplacePlain(int offset, int length, string text, string? runPropertiesXml)
        {
            if (length == 0)
            {
                return;
            }

            var inRange = new List<Atom>();
            for (int i = FirstFrom(_atoms, offset); i < _atoms.Count && _atoms[i].Start < offset + length; i++)
            {
                Atom a = _atoms[i];
                if (a.Length > 0 && a.Start + a.Length <= offset + length)
                {
                    inRange.Add(a);
                }
            }

            ReplaceAtoms(inRange, text, runPropertiesXml, _writer);
        }

        /// <summary><see cref="RevisionAuthor.ReplaceText(MarkupNode, int, int, string)"/> for one of the matches, none of which is empty.</summary>
        public void ReplaceTracked(RevisionAuthor author, int offset, int length, string text)
        {
            WordXml.RequireXmlText(text, nameof(text));
            int from = FirstFrom(_atoms, offset);
            int source = from;
            while (source < _atoms.Count && (_atoms[source].Length == 0 || _atoms[source].Start < offset))
            {
                source++;
            }

            // The formatting of the first replaced character: the run holding it.
            string props = source < _atoms.Count ? FormattingOf(_atoms[source].Run) : string.Empty;
            var runs = new List<MarkupNode>();
            for (int i = from; i < _atoms.Count && _atoms[i].Start < offset + length; i++)
            {
                if (runs.Count == 0 || runs[^1] != _atoms[i].Run)
                {
                    runs.Add(_atoms[i].Run);
                }
            }

            author.WrapRuns(_paragraph, _writer, runs, "del", null, out MarkupNode lastWrapper);
            if (text.Length > 0)
            {
                WmlWriter w = _writer;
                string xml = w.Wrap("ins", author.Attributes(w), w.Wrap("r", string.Empty, props + RunContent(w, text)));
                if (!lastWrapper.IsNull)
                {
                    lastWrapper.InsertXmlAfter(WordXml.Bytes(xml));
                }
                else
                {
                    // Only text this author had inserted went: placing the new text may move other runs, so they are read again.
                    PlaceAt(_paragraph, IsolateBoundary(_paragraph, offset), xml);
                    _atoms = Atoms(_paragraph);
                }
            }

            author._set.Invalidate();
        }

        // The first atom that starts at or after the position.
        private static int FirstFrom(List<Atom> atoms, int position)
        {
            int low = 0;
            int high = atoms.Count;
            while (low < high)
            {
                int middle = (low + high) >>> 1;
                if (atoms[middle].Start < position)
                {
                    low = middle + 1;
                }
                else
                {
                    high = middle;
                }
            }

            return low;
        }

        // The run a boundary at the position has to split, if any: one whose text straddles it, or that holds content on both sides.
        private static MarkupNode RunToSplit(List<Atom> atoms, int position)
        {
            int i = FirstFrom(atoms, position);
            if (i == 0)
            {
                return default;
            }

            Atom before = atoms[i - 1];
            return before.Start + before.Length > position || (i < atoms.Count && atoms[i].Run == before.Run) ? before.Run : default;
        }

        private static void SplitAll(MarkupNode paragraph, int[] edges)
        {
            List<Atom> atoms = Atoms(paragraph);
            var splits = new List<(MarkupNode Run, int Start, List<int> Edges)>();
            foreach (int edge in edges)
            {
                MarkupNode run = RunToSplit(atoms, edge);
                if (run.IsNull)
                {
                    continue;
                }

                if (splits.Count == 0 || splits[^1].Run != run)
                {
                    int first = FirstFrom(atoms, edge) - 1;
                    while (first > 0 && atoms[first - 1].Run == run)
                    {
                        first--;
                    }

                    splits.Add((run, atoms[first].Start, []));
                }

                splits[^1].Edges.Add(edge);
            }

            foreach ((MarkupNode run, int start, List<int> within) in splits)
            {
                SplitRun(run, start, within, 0, within.Count);
            }
        }

        // Splits a run at the edges from index low up to high: at the middle one, then each half at its own, so that no content is
        // copied more often than the logarithm of the number of edges.
        private static void SplitRun(MarkupNode run, int start, List<int> edges, int low, int high)
        {
            if (low >= high)
            {
                return;
            }

            Nesting.Check();
            var atoms = new List<Atom>();
            int position = start;
            AddRunAtoms(run, atoms, ref position);
            int middle = (low + high) >>> 1;
            int edge = edges[middle];
            int i = FirstFrom(atoms, edge);
            // The edge needs a split here: the content on both sides of it came with the edge to this piece of the run.
            MarkupNode second = i > 0 && atoms[i - 1].Start + atoms[i - 1].Length > edge
                ? SplitText(atoms[i - 1], edge - atoms[i - 1].Start)
                : SplitBefore(run, atoms[i].Child);
            MarkupNode first = WordXml.PreviousElement(second);
            SplitRun(first, start, edges, low, middle);
            SplitRun(second, edge, edges, middle + 1, high);
        }
    }
}
