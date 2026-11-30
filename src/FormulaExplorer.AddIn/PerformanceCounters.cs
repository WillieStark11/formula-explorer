using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace FormulaExplorer.AddIn
{
    internal static class PerformanceCounters
    {
        internal static bool Enabled; // Opt-in only for explicit test mode, never ordinary user sessions.
        private static readonly Dictionary<string, Queue<double>> Samples = new Dictionary<string, Queue<double>>();
        internal static void Record(string name, double milliseconds)
        { if (!Enabled) return; lock (Samples) { if (!Samples.TryGetValue(name, out var values)) Samples[name] = values = new Queue<double>(); values.Enqueue(milliseconds); while (values.Count > 256) values.Dequeue(); } }
        internal static string Report()
        { if (!Enabled) return "disabled"; lock (Samples) return string.Join(" | ", Samples.Select(pair => { var values = pair.Value.OrderBy(v => v).ToArray(); return pair.Key + " n=" + values.Length + " last_ms="+pair.Value.Last().ToString("F2",CultureInfo.InvariantCulture)+" p95_ms=" + values[Math.Max(0, (int)Math.Ceiling(values.Length * 0.95) - 1)].ToString("F2", CultureInfo.InvariantCulture); })); }
    }
}
