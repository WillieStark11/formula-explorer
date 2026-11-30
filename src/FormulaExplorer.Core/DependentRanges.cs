using System;
using System.Collections.Generic;
using System.Threading;

namespace FormulaExplorer.Core
{
    public static class DependentRanges
    {
        // Both dependency queries return unique cells ordered by workbook, sheet, row and column.
        // Merge equal horizontal runs on successive rows. Holes and sheet boundaries remain intact.
        public static List<RangeRef> Group(IReadOnlyList<CellRef> cells, CancellationToken token)
        {
            var ranges = new List<RangeRef>();
            var lastRun = new Dictionary<(int Left, int Right), int>();
            for (int i = 0; i < cells.Count;)
            {
                token.ThrowIfCancellationRequested();
                var start = cells[i++];
                int right = start.Col;
                while (i < cells.Count && cells[i].Row == start.Row && cells[i].Col == right + 1
                    && SameSheet(start, cells[i]))
                {
                    right++;
                    i++;
                }
                var key = (start.Col, right);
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
