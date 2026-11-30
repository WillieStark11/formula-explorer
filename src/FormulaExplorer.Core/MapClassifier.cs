using System;
using System.Linq;

namespace FormulaExplorer.Core
{
    public enum MapCategory { Empty, Unique, CopiedAcross, CopiedDown, CopiedBoth, CrossSheet, External, NoReferences, Number, Text, Logical, Error, Validation, Unsupported }
    public static class MapClassifier
    {
        public static MapCategory Classify(object? value, string? formula, string? r1c1, string? left, string? above, bool validation, FormulaAdapter parser)
        {
            if (ExcelValue.IsError(value)) return MapCategory.Error;
            if (!String.IsNullOrEmpty(formula) && formula![0] == '=')
            {
                var across = !String.IsNullOrEmpty(r1c1) && String.Equals(r1c1, left, StringComparison.Ordinal);
                var down = !String.IsNullOrEmpty(r1c1) && String.Equals(r1c1, above, StringComparison.Ordinal);
                if (across && down) return MapCategory.CopiedBoth; if (across) return MapCategory.CopiedAcross; if (down) return MapCategory.CopiedDown;
                var parsed = parser.Parse(formula); if (!parsed.Complete) return MapCategory.Unsupported;
                var nodes = parsed.Root.Walk().ToList(); if (nodes.Any(n => n.IsExternal)) return MapCategory.External;
                if (nodes.Any(n => n.Sheet != null)) return MapCategory.CrossSheet;
                if (!nodes.Any(MetadataResolver.IsReference) && !parsed.Root.HasDynamicReferences) return MapCategory.NoReferences;
                return MapCategory.Unique;
            }
            if (value == null || value is string s && s.Length == 0) return MapCategory.Empty;
            if (validation) return MapCategory.Validation;
            if (value is bool) return MapCategory.Logical;
            if (value is double || value is int || value is decimal) return MapCategory.Number;
            return MapCategory.Text;
        }
    }
}
