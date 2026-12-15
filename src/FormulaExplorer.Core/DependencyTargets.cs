using System;
using System.Collections.Generic;
using System.Linq;

namespace FormulaExplorer.Core
{
    // A snapshot of the selection. Never expand whole rows/columns or fill gaps
    // between disjoint areas. It also serves as the key for a trace-session query.
    public sealed class DependencyTargets : IEquatable<DependencyTargets>
    {
        private readonly RangeRef[] _areas;
        private readonly int _hash;
        private readonly int[]? _maxRow;
        private readonly bool _sameSheet;
        public IReadOnlyList<RangeRef> Areas { get; }
        public bool IsSingleCell => _areas.Length == 1 && _areas[0].Count == 1;

        public DependencyTargets(IReadOnlyList<RangeRef> areas)
        {
            if (areas.Count == 0) throw new ArgumentException("Выберите ячейки для поиска зависимых.", nameof(areas));
            _areas = areas.Count == 1 ? new[] { areas[0] } : areas.Distinct()
                .OrderBy(a => a.R1).ThenBy(a => a.C1).ThenBy(a => a.R2).ThenBy(a => a.C2)
                .ThenBy(a => a.Book, StringComparer.OrdinalIgnoreCase).ThenBy(a => a.Sheet, StringComparer.OrdinalIgnoreCase).ToArray();
            Areas = Array.AsReadOnly(_areas);
            _sameSheet = true;
            if (_areas.Length > 1) _maxRow = new int[_areas.Length];
            for (var i = 0; i < _areas.Length; i++)
            {
                var area = _areas[i];
                _hash = unchecked(_hash * 31 + area.GetHashCode());
                if (!_areas[0].SameSheet(area.Book, area.Sheet)) _sameSheet = false;
                if (_maxRow != null) _maxRow[i] = Math.Max(i == 0 ? 0 : _maxRow[i - 1], area.R2);
            }
        }

        public bool MayReference(FormulaCell source) =>
            !_sameSheet || ReferenceCandidateFilter.MayReference(source, _areas[0]);

        public bool Matches(IReadOnlyList<RangeRef> references)
        {
            for (var i = 0; i < references.Count; i++)
                if (Overlaps(references[i])) return true;
            return false;
        }

        public bool Overlaps(RangeRef reference)
        {
            if (_maxRow == null) return Overlaps(_areas[0], reference);
            if (_sameSheet && !_areas[0].SameSheet(reference.Book, reference.Sheet)) return false;
            // Locate the last possible starting row, then skip the entire prefix
            // as soon as its highest end row is before the candidate.
            int low = 0, high = _areas.Length;
            while (low < high)
            {
                var mid = low + (high - low) / 2;
                if (_areas[mid].R1 <= reference.R2) low = mid + 1;
                else high = mid;
            }
            for (var i = low - 1; i >= 0 && _maxRow[i] >= reference.R1; i--)
                if (Overlaps(_areas[i], reference)) return true;
            return false;
        }

        private static bool Overlaps(RangeRef a, RangeRef b) =>
            a.R1 <= b.R2 && b.R1 <= a.R2 && a.C1 <= b.C2 && b.C1 <= a.C2 && a.SameSheet(b.Book, b.Sheet);

        public bool Equals(DependencyTargets? other) => other != null && _hash == other._hash && _areas.SequenceEqual(other._areas);
        public override bool Equals(object? obj) => Equals(obj as DependencyTargets);
        public override int GetHashCode() => _hash;
    }

    public sealed class DependencyMatches
    {
        public readonly List<CellRef> Cells = new List<CellRef>();
        public readonly Dictionary<CellRef, string> Templates = new Dictionary<CellRef, string>();
        public readonly List<string> Warnings = new List<string>();
        public long WarningCount { get; private set; }
        public long Scanned { get; set; }

        public void Warn(string location, string message)
        {
            WarningCount++;
            if (Warnings.Count < 20) Warnings.Add(location + " — " + message);
        }

        public void Report(CellRef cell, string? problem, bool hit, bool mayHideReferences)
        {
            if (problem == null) return;
            // A missing direct reference to a closed workbook or absent sheet
            // cannot add a dependent of another, open sheet. An unresolved
            // computed address, parser failure or UDF may hide a link anywhere.
            if (!hit && !mayHideReferences) return;
            Warn(cell.Location, hit ? problem : "Возможная связь не проверена. " + problem);
        }
    }
}
