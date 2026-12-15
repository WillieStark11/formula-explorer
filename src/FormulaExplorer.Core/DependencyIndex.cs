using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Data.Sqlite;

namespace FormulaExplorer.Core
{
    // One serialized writer; readers get independent connections and immutable DTOs.
    public sealed class DependencyIndex : IDisposable
    {
        private readonly object _gate = new object();
        private readonly SqliteConnection _writer;
        private readonly string _connectionString;
        private readonly Dictionary<string, long> _sheets = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        public string Path { get; }
        public bool IsInMemory { get; }
        public static DependencyIndex CreateInMemory() => new DependencyIndex("FormulaExplorer-" + Guid.NewGuid().ToString("N"), true);
        public DependencyIndex(string path) : this(path, false) { }
        private DependencyIndex(string path, bool memory)
        {
            Path = memory ? "" : path; IsInMemory = memory;
            if (!memory) Directory.CreateDirectory(System.IO.Path.GetDirectoryName(path)!);
            _connectionString = new SqliteConnectionStringBuilder { DataSource = path, Mode = memory ? SqliteOpenMode.Memory : SqliteOpenMode.ReadWriteCreate,
                Cache = memory ? SqliteCacheMode.Shared : SqliteCacheMode.Default, Pooling = false }.ToString();
            _writer = new SqliteConnection(_connectionString); _writer.Open();
            Exec(_writer, "PRAGMA journal_mode=" + (memory ? "MEMORY" : "WAL") + "; PRAGMA synchronous=NORMAL; PRAGMA cache_size=-16384; PRAGMA temp_store=MEMORY; PRAGMA busy_timeout=5000;");
            Exec(_writer, @"CREATE TABLE IF NOT EXISTS sheets(id INTEGER PRIMARY KEY,book TEXT NOT NULL COLLATE NOCASE,name TEXT NOT NULL COLLATE NOCASE,UNIQUE(book,name));
CREATE TABLE IF NOT EXISTS templates(id INTEGER PRIMARY KEY,text TEXT NOT NULL UNIQUE);
CREATE TABLE IF NOT EXISTS cells(id INTEGER PRIMARY KEY,sheet INTEGER NOT NULL,row INTEGER NOT NULL,col INTEGER NOT NULL,template INTEGER,problem TEXT,uncertain INTEGER NOT NULL DEFAULT 1,UNIQUE(sheet,row,col));
CREATE TABLE IF NOT EXISTS edges(id INTEGER PRIMARY KEY,cell INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS edge_cell ON edges(cell);
CREATE VIRTUAL TABLE IF NOT EXISTS boxes USING rtree_i32(id,sheet1,sheet2,row1,row2,col1,col2);
CREATE INDEX IF NOT EXISTS cell_sheet ON cells(sheet,row,col);");
            if (!memory)
            {
                using (var check = _writer.CreateCommand())
                {
                    check.CommandText = "SELECT COUNT(*) FROM pragma_table_info('cells') WHERE name='uncertain'";
                    if ((long)check.ExecuteScalar()! == 0) Exec(_writer, "ALTER TABLE cells ADD COLUMN uncertain INTEGER NOT NULL DEFAULT 1");
                }
            }
        }
        private static void Exec(SqliteConnection connection, string sql) { using (var cmd = connection.CreateCommand()) { cmd.CommandText = sql; cmd.ExecuteNonQuery(); } }
        private long SheetId(string book, string sheet, SqliteTransaction? tx = null)
        {
            var key = book + "\0" + sheet; if (_sheets.TryGetValue(key, out var id)) return id;
            using (var cmd = _writer.CreateCommand())
            { cmd.Transaction = tx; cmd.CommandText = "INSERT OR IGNORE INTO sheets(book,name) VALUES($b,$s); SELECT id FROM sheets WHERE book=$b AND name=$s;"; cmd.Parameters.AddWithValue("$b", book); cmd.Parameters.AddWithValue("$s", sheet); id = (long)cmd.ExecuteScalar()!; }
            _sheets[key] = id; return id;
        }
        public void Reset()
        { lock (_gate) { Exec(_writer, "DELETE FROM boxes; DELETE FROM edges; DELETE FROM cells; DELETE FROM templates; DELETE FROM sheets;"); _sheets.Clear(); } }
        public void RemoveRange(RangeRef range)
        {
            lock (_gate) using (var tx = _writer.BeginTransaction())
                {
                    var sheet = SheetId(range.Book, range.Sheet, tx);
                    using (var cmd = _writer.CreateCommand())
                    {
                        cmd.Transaction = tx; cmd.CommandText = @"DELETE FROM boxes WHERE id IN (SELECT e.id FROM edges e JOIN cells c ON c.id=e.cell WHERE c.sheet=$s AND c.row BETWEEN $r1 AND $r2 AND c.col BETWEEN $c1 AND $c2);
DELETE FROM edges WHERE cell IN (SELECT id FROM cells WHERE sheet=$s AND row BETWEEN $r1 AND $r2 AND col BETWEEN $c1 AND $c2);
DELETE FROM cells WHERE sheet=$s AND row BETWEEN $r1 AND $r2 AND col BETWEEN $c1 AND $c2;";
                        cmd.Parameters.AddWithValue("$s", sheet); cmd.Parameters.AddWithValue("$r1", range.R1); cmd.Parameters.AddWithValue("$r2", range.R2); cmd.Parameters.AddWithValue("$c1", range.C1); cmd.Parameters.AddWithValue("$c2", range.C2); cmd.ExecuteNonQuery();
                    }
                    tx.Commit();
                }
        }
        public void AddBatch(IReadOnlyList<IndexedFormula> rows)
        {
            lock (_gate) using (var tx = _writer.BeginTransaction())
                using (var template = _writer.CreateCommand()) using (var cell = _writer.CreateCommand()) using (var edge = _writer.CreateCommand())
                {
                    template.Transaction = tx; template.CommandText = "INSERT OR IGNORE INTO templates(text) VALUES($t); SELECT id FROM templates WHERE text=$t;"; template.Parameters.Add("$t", SqliteType.Text);
                    cell.Transaction = tx; cell.CommandText = "INSERT INTO cells(sheet,row,col,template,problem,uncertain) VALUES($s,$r,$c,$t,$p,$u); SELECT last_insert_rowid();";
                    cell.Parameters.Add("$u", SqliteType.Integer);
                    foreach (var p in new[] { "$s", "$r", "$c", "$t" }) cell.Parameters.Add(p, SqliteType.Integer); cell.Parameters.Add("$p", SqliteType.Text);
                    edge.Transaction = tx; edge.CommandText = "INSERT INTO edges(cell) VALUES($cell); INSERT INTO boxes VALUES(last_insert_rowid(),$s,$s,$r1,$r2,$c1,$c2);";
                    foreach (var p in new[] { "$cell", "$s", "$r1", "$r2", "$c1", "$c2" }) edge.Parameters.Add(p, SqliteType.Integer);
                    var templates = new Dictionary<string, long>(StringComparer.Ordinal);
                    foreach (var row in rows)
                    {
                        var text = string.IsNullOrEmpty(row.Source.Template) ? row.Source.Formula : row.Source.Template;
                        if (!templates.TryGetValue(text, out var tid)) { template.Parameters["$t"].Value = text; tid = (long)template.ExecuteScalar()!; templates[text] = tid; }
                        var origin = row.Source.Cell; cell.Parameters["$s"].Value = SheetId(origin.Book, origin.Sheet, tx); cell.Parameters["$r"].Value = origin.Row; cell.Parameters["$c"].Value = origin.Col; cell.Parameters["$t"].Value = tid; cell.Parameters["$p"].Value = (object?)row.Problem ?? DBNull.Value;
                        cell.Parameters["$u"].Value = row.MayHideReferences ? 1 : 0;
                        var cid = (long)cell.ExecuteScalar()!;
                        foreach (var r in row.References.Distinct())
                        { edge.Parameters["$cell"].Value = cid; edge.Parameters["$s"].Value = SheetId(r.Book, r.Sheet, tx); edge.Parameters["$r1"].Value = r.R1; edge.Parameters["$r2"].Value = r.R2; edge.Parameters["$c1"].Value = r.C1; edge.Parameters["$c2"].Value = r.C2; edge.ExecuteNonQuery(); }
                    }
                    tx.Commit();
                }
        }
        public List<CellRef> Dependents(RangeRef target, int offset = 0, int count = 200)
            => Query(new DependencyTargets(new[] { target }), offset, count, false).Cells;

        public DependencyMatches Query(DependencyTargets targets, int offset, int count, bool includeProblems)
        {
            lock (_gate) using (var db = new SqliteConnection(_connectionString))
            {
                db.Open(); Exec(db, "PRAGMA temp_store=MEMORY;"); using (var cmd = db.CreateCommand())
                {
                    string targetRows;
                    if (targets.Areas.Count == 1)
                    {
                        targetRows = "(SELECT id AS sheet,$r1 AS r1,$r2 AS r2,$c1 AS c1,$c2 AS c2 FROM sheets WHERE book=$book AND name=$sheet)";
                        SetArea(cmd, targets.Areas[0]);
                    }
                    else
                    {
                        // Keep the entire selection local to the reader connection.
                        // DISTINCT and pagination must apply to the union of hits.
                        Exec(db, "CREATE TEMP TABLE targets(sheet INTEGER,r1 INTEGER,r2 INTEGER,c1 INTEGER,c2 INTEGER)");
                        using (var insert = db.CreateCommand())
                        {
                            insert.CommandText = "INSERT INTO targets SELECT id,$r1,$r2,$c1,$c2 FROM sheets WHERE book=$book AND name=$sheet";
                            foreach (var area in targets.Areas)
                            {
                                SetArea(insert, area);
                                insert.ExecuteNonQuery();
                                insert.Parameters.Clear();
                            }
                        }
                        targetRows = "targets";
                    }
                    var query = $@"SELECT DISTINCT e.cell FROM {targetRows} t CROSS JOIN boxes b JOIN edges e ON e.id=b.id
WHERE b.sheet1<=t.sheet AND b.sheet2>=t.sheet AND b.row1<=t.r2 AND b.row2>=t.r1 AND b.col1<=t.c2 AND b.col2>=t.c1";
                    cmd.CommandText = $@"SELECT s.book,s.name,c.row,c.col{(targets.IsSingleCell ? "" : ",f.text")}
FROM ({query}) h JOIN cells c ON c.id=h.cell JOIN sheets s ON s.id=c.sheet
{(targets.IsSingleCell ? "" : "JOIN templates f ON f.id=c.template")}
ORDER BY s.book,s.name,c.row,c.col LIMIT $limit OFFSET $offset";
                    cmd.Parameters.AddWithValue("$limit", count);
                    cmd.Parameters.AddWithValue("$offset", offset);
                    var result = new DependencyMatches();
                    using (var reader = cmd.ExecuteReader()) while (reader.Read())
                    {
                        var cell = ReadCell(reader);
                        result.Cells.Add(cell);
                        if (!targets.IsSingleCell) result.Templates[cell] = reader.GetString(4);
                    }
                    if (includeProblems)
                    {
                        cmd.CommandText = $@"SELECT s.book,s.name,c.row,c.col,c.problem,h.cell IS NOT NULL,c.uncertain
FROM cells c JOIN sheets s ON s.id=c.sheet LEFT JOIN ({query}) h ON h.cell=c.id
WHERE c.problem IS NOT NULL ORDER BY h.cell IS NOT NULL DESC,s.book,s.name,c.row,c.col";
                        using (var reader = cmd.ExecuteReader()) while (reader.Read())
                            result.Report(ReadCell(reader), reader.GetString(4), reader.GetBoolean(5), reader.GetBoolean(6));
                    }
                    return result;
                }
            }
        }
        private static CellRef ReadCell(SqliteDataReader reader) =>
            new CellRef(reader.GetString(0), reader.GetString(1), reader.GetInt32(2), reader.GetInt32(3));
        private static void SetArea(SqliteCommand cmd, RangeRef target)
        {
            cmd.Parameters.AddWithValue("$book", target.Book);
            cmd.Parameters.AddWithValue("$sheet", target.Sheet);
            cmd.Parameters.AddWithValue("$r1", target.R1);
            cmd.Parameters.AddWithValue("$r2", target.R2);
            cmd.Parameters.AddWithValue("$c1", target.C1);
            cmd.Parameters.AddWithValue("$c2", target.C2);
        }
        public long CountProblems() { lock (_gate) using (var cmd = _writer.CreateCommand()) { cmd.CommandText = "SELECT count(*) FROM cells WHERE problem IS NOT NULL"; return (long)cmd.ExecuteScalar()!; } }
        public long CountCells() { lock (_gate) using (var cmd = _writer.CreateCommand()) { cmd.CommandText = "SELECT count(*) FROM cells"; return (long)cmd.ExecuteScalar()!; } }
        public void Dispose() { lock (_gate) _writer.Dispose(); }
    }
}
