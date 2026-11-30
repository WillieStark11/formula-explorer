using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace FormulaExplorer.Core
{
    public enum CommandId { Dependents, Precedents, NumberFormat, ExactPaste, FormulaMap, AutoFitColumns }
    [DataContract]
    public sealed class UserSettings
    {
        [DataMember] public int Version { get; set; } = 2;
        [DataMember] public Dictionary<string, string> Shortcuts { get; set; } = Defaults();
        [DataMember] public double WindowLeft { get; set; } = double.NaN;
        [DataMember] public double WindowTop { get; set; } = double.NaN;
        [DataMember] public double WindowWidth { get; set; } = 620;
        [DataMember] public double WindowHeight { get; set; } = 280;
        [DataMember] public int WindowLayoutVersion { get; set; } = 3;
        [DataMember] public double FormulaPanelHeight { get; set; } = 34;
        [DataMember] public bool GroupDependentsBySheet { get; set; }
        public static Dictionary<string, string> Defaults() => new Dictionary<string, string> { { "Precedents", "Ctrl+Tab" }, { "Dependents", "Ctrl+Shift+Tab" }, { "NumberFormat", "Ctrl+Alt+1" }, { "ExactPaste", "Ctrl+Alt+F" }, { "FormulaMap", "Ctrl+Shift+M" }, { "AutoFitColumns", "Ctrl+Shift+W" } };
        public static UserSettings Load(string path)
        {
            try { using (var stream = File.OpenRead(path)) { var s = (UserSettings)new DataContractJsonSerializer(typeof(UserSettings)).ReadObject(stream)!; s.Shortcuts = s.Shortcuts ?? Defaults();
                // Change only the old default pair. Custom, disabled and already migrated bindings survive.
                if (s.Version < 2 && s.Shortcuts.TryGetValue("Precedents", out var precedents) && s.Shortcuts.TryGetValue("Dependents", out var dependents)
                    && Shortcut.Parse(precedents)?.ToString() == "Ctrl+Shift+Tab" && Shortcut.Parse(dependents)?.ToString() == "Ctrl+Tab")
                { s.Shortcuts["Precedents"] = "Ctrl+Tab"; s.Shortcuts["Dependents"] = "Ctrl+Shift+Tab"; }
                s.Version = Math.Max(s.Version, 2);
                foreach (var p in Defaults()) if (!s.Shortcuts.ContainsKey(p.Key)) s.Shortcuts[p.Key] = s.Shortcuts.Values.Any(v=>StringComparer.OrdinalIgnoreCase.Equals(Shortcut.Parse(v)?.ToString(),p.Value)) ? "" : p.Value; if (s.WindowLayoutVersion < 3) { s.WindowWidth = 620; s.WindowHeight = 280; s.FormulaPanelHeight = 34; s.WindowLayoutVersion = 3; } return s; } }
            catch (Exception e) when (e is IOException || e is SerializationException || e is ArgumentException) { return new UserSettings(); }
        }
        public void Save(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!); var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            using (var stream = File.Create(temp)) new DataContractJsonSerializer(typeof(UserSettings)).WriteObject(stream, this);
            if (File.Exists(path)) File.Replace(temp, path, null); else File.Move(temp, path);
        }
    }
    public sealed class Shortcut
    {
        public bool Control { get; private set; }
        public bool Alt { get; private set; }
        public bool Shift { get; private set; }
        public string Key { get; private set; } = "";
        public static Shortcut? Parse(string text)
        {
            if (String.IsNullOrWhiteSpace(text)) return null;
            var p = text.Split('+').Select(x => x.Trim()).ToArray(); var s = new Shortcut();
            foreach (var mod in p.Take(p.Length - 1))
            { switch (mod.ToUpperInvariant()) { case "CTRL": if (s.Control) throw new ArgumentException("Повтор Ctrl"); s.Control = true; break; case "ALT": if (s.Alt) throw new ArgumentException("Повтор Alt"); s.Alt = true; break; case "SHIFT": if (s.Shift) throw new ArgumentException("Повтор Shift"); s.Shift = true; break; default: throw new ArgumentException("Неизвестный модификатор: " + mod); } }
            s.Key = p.Last().ToUpperInvariant();
            if (!(s.Key.Length == 1 && Char.IsLetterOrDigit(s.Key[0]) && s.Key[0] < 128) && !new[] { "TAB", "HOME", "END", "PAGEUP", "PAGEDOWN", "INSERT", "DELETE", "SPACE" }.Contains(s.Key) && !(s.Key.StartsWith("F") && int.TryParse(s.Key.Substring(1), out var n) && n >= 1 && n <= 12)) throw new ArgumentException("Допустимы A–Z, 0–9, F1–F12, Tab, Home, End, PageUp, PageDown, Insert, Delete, Space");
            if (!s.Control && !s.Alt && !(s.Key.StartsWith("F") && s.Key.Length > 1)) throw new ArgumentException("Используйте Ctrl или Alt, чтобы не мешать вводу в Excel");
            if (s.Alt && (s.Key == "TAB" || s.Key == "F4") || s.Control && s.Alt && s.Key == "DELETE") throw new ArgumentException("Системное сочетание Windows недоступно"); return s;
        }
        public override string ToString() => (Control ? "Ctrl+" : "") + (Alt ? "Alt+" : "") + (Shift ? "Shift+" : "") + (Key.Length == 1 ? Key : Key.Substring(0, 1) + Key.Substring(1).ToLowerInvariant());
        public string OnKey(string? letter = null)
        { var key = letter ?? Key.ToLowerInvariant(); switch (Key) { case "PAGEUP": key = "{PGUP}"; break; case "PAGEDOWN": key = "{PGDN}"; break; case "SPACE": key = " "; break; default: if (Key.Length > 1) key = "{" + Key + "}"; break; } return (Control ? "^" : "") + (Alt ? "%" : "") + (Shift ? "+" : "") + key; }
        public static string? Validate(Dictionary<string, string> values)
        { var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase); foreach (var p in values) { try { var s = Parse(p.Value); if (s != null && s.Control && !s.Alt && !s.Shift && (s.Key == "C" || s.Key == "INSERT")) return "Ctrl+C и Ctrl+Insert сохранены для обычного Copy и точной вставки. Выберите другое сочетание."; if (s != null && !used.Add(s.ToString())) return "Сочетание назначено дважды: " + s; } catch (ArgumentException ex) { return p.Key + ": " + ex.Message; } } return null; }
        public static string? KnownConflict(string text)
        {
            Shortcut? s; try { s = Parse(text); } catch (ArgumentException) { return null; }
            if (s == null) return null;
            var known = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {{"Ctrl+Tab","переключение книг"},{"Ctrl+Shift+Tab","переключение книг назад"},{"Ctrl+Pageup","предыдущий лист"},{"Ctrl+Pagedown","следующий лист"},{"Ctrl+S","сохранение"},{"Ctrl+O","открытие"},{"Ctrl+N","новая книга"},{"Ctrl+P","печать"},{"Ctrl+F","поиск"},{"Ctrl+H","замена"},{"Ctrl+V","вставка"},{"Ctrl+X","вырезание"},{"Ctrl+Z","отмена"},{"Ctrl+Y","повтор"},{"Ctrl+A","выделение всех ячеек"},{"Ctrl+B","полужирный"},{"Ctrl+I","курсив"},{"Ctrl+U","подчёркивание"},{"Ctrl+1","формат ячеек"},{"F2","редактирование ячейки"},{"F4","повтор / абсолютная ссылка"},{"F5","переход"},{"F9","пересчёт"},{"F12","сохранить как"},{"Ctrl+Space","выделение столбца"}};
            return known.TryGetValue(s.ToString(), out var command) ? s + ": " + command : null;
        }
    }
}
