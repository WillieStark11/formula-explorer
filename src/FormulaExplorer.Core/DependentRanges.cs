using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace FormulaExplorer.Core
{
    public static class DependentRanges
    {
        // A sweep over row boundaries yields an exact, disjoint cover. The
        // column tree is bounded by the worksheet width even for entire sheets.
        // Preserve the first-seen workbook/sheet order for the navigation list.
        public static List<RangeRef> Union(IReadOnlyList<RangeRef> areas, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (areas.Count <= 1) return areas.ToList();
            var result = new List<RangeRef>();
            foreach (var sheet in areas.Distinct().GroupBy(r => r.Book + "\0" + r.Sheet, StringComparer.OrdinalIgnoreCase))
            {
                token.ThrowIfCancellationRequested();
                var first = sheet.First();
                if (sheet.Count() == 1) { result.Add(first); continue; }
                var boundaries = new List<(int Row, int Left, int Right, int Delta)>();
                foreach (var area in sheet)
                {
                    boundaries.Add((area.R1, area.C1, area.C2, 1));
                    boundaries.Add((area.R2 + 1, area.C1, area.C2, -1));
                }
                boundaries.Sort((a, b) => a.Row.CompareTo(b.Row));
                var columns = new ColumnCoverage(sheet.Min(r => r.C1), sheet.Max(r => r.C2));
                var lastRun = new Dictionary<(int Left, int Right), int>();
                var runs = new List<(int Left, int Right)>();
                for (int i = 0; i < boundaries.Count;)
                {
                    token.ThrowIfCancellationRequested();
                    int row = boundaries[i].Row;
                    while (i < boundaries.Count && boundaries[i].Row == row)
                    {
                        var change = boundaries[i++];
                        columns.Update(change.Left, change.Right, change.Delta);
                    }
                    if (i == boundaries.Count) break;
                    int end = boundaries[i].Row - 1;
                    columns.ReadRuns(runs);
                    foreach (var run in runs)
                    {
                        if (lastRun.TryGetValue(run, out int index) && result[index].R2 == row - 1)
                            result[index] = new RangeRef(first.Book, first.Sheet, result[index].R1, run.Left, end, run.Right);
                        else
                        {
                            lastRun[run] = result.Count;
                            result.Add(new RangeRef(first.Book, first.Sheet, row, run.Left, end, run.Right));
                        }
                    }
                }
            }
            return result;
        }

        private sealed class ColumnCoverage
        {
            private readonly int _left, _right;
            private readonly int[] _cover;
            private readonly int[] _width;

            public ColumnCoverage(int left, int right)
            {
                _left = left;
                _right = right;
                _cover = new int[4 * (right - left + 1)];
                _width = new int[_cover.Length];
            }

            public void Update(int left, int right, int delta) => Update(1, _left, _right, left, right, delta);
            private void Update(int node, int start, int end, int left, int right, int delta)
            {
                if (left <= start && end <= right) _cover[node] += delta;
                else
                {
                    int mid = (start + end) / 2;
                    if (left <= mid) Update(2 * node, start, mid, left, right, delta);
                    if (right > mid) Update(2 * node + 1, mid + 1, end, left, right, delta);
                }
                _width[node] = _cover[node] > 0 ? end - start + 1 : start == end ? 0 : _width[2 * node] + _width[2 * node + 1];
            }

            public void ReadRuns(List<(int Left, int Right)> runs)
            {
                runs.Clear();
                Collect(1, _left, _right, runs);
            }
            private void Collect(int node, int start, int end, List<(int Left, int Right)> runs)
            {
                if (_width[node] == 0) return;
                if (_width[node] == end - start + 1)
                {
                    var last = runs.Count - 1;
                    if (last >= 0 && runs[last].Right + 1 == start) runs[last] = (runs[last].Left, end);
                    else runs.Add((start, end));
                    return;
                }
                int mid = (start + end) / 2;
                Collect(2 * node, start, mid, runs);
                Collect(2 * node + 1, mid + 1, end, runs);
            }
        }

        // Both dependency queries return unique cells ordered by workbook, sheet, row and column.
        // Merge equal horizontal runs on successive rows. Holes and sheet boundaries remain intact.
        public static List<RangeRef> Group(IReadOnlyList<CellRef> cells, CancellationToken token,
            IReadOnlyDictionary<CellRef, string>? templates = null)
        {
            var ranges = new List<RangeRef>();
            var lastRun = new Dictionary<(int Left, int Right, string Template), int>();
            var byFormula = templates != null && templates.Count > 0;
            for (int i = 0; i < cells.Count;)
            {
                token.ThrowIfCancellationRequested();
                var start = cells[i++];
                var template = "";
                if (byFormula && !templates!.TryGetValue(start, out template))
                {
                    // Never merge an unclassified formula into a different family.
                    ranges.Add(start.AsRange());
                    continue;
                }
                int right = start.Col;
                while (i < cells.Count && cells[i].Row == start.Row && cells[i].Col == right + 1
                    && SameSheet(start, cells[i])
                    && (!byFormula || templates!.TryGetValue(cells[i], out var next) && template == next))
                {
                    right++;
                    i++;
                }
                var key = (start.Col, right, template);
                if (lastRun.TryGetValue(key, out int index))
                {
                    var above = ranges[index];
                    if (above.R2 == start.Row - 1 && above.SameSheet(start.Book, start.Sheet))
                    {
                        ranges[index] = new RangeRef(start.Book, start.Sheet, above.R1, start.Col, start.Row, right);
                        continue;
                    }
                }
                lastRun[key] = ranges.Count;
                ranges.Add(new RangeRef(start.Book, start.Sheet, start.Row, start.Col, start.Row, right));
            }
            return ranges;
        }

        private static bool SameSheet(CellRef a, CellRef b) =>
            StringComparer.OrdinalIgnoreCase.Equals(a.Sheet, b.Sheet) && StringComparer.OrdinalIgnoreCase.Equals(a.Book, b.Book);
    }
}
