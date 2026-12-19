// Il foglio: celle (testo grezzo come scritto dall'utente), valori calcolati, formati numerici, annulla/ripeti.
// Righe e colonne contano da 0 all'interno; "A1" è la riga 0, colonna 0.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace CorbolCalc
{
    class Cell
    {
        public string Raw;      // come l'ha scritto l'utente: "12,5", "=SUM(A1:A3)", "Mario"
        public string Format;   // formato numerico in stile Excel ("0.00", "#,##0.00 €", "0%", "dd/mm/yyyy"), null = generale
        public int Fill;        // colore di sfondo (Color.ToArgb()), 0 = nessuno
        public int Color;       // colore del testo (Color.ToArgb()), 0 = quello normale
        public bool Bold, Italic;
        public int Borders;     // bordi: 2 bit per lato (0 sopra, 1 destra, 2 sotto, 3 sinistra); 0 nessuno, 1 sottile, 2 spesso
        public int Border(int side) { return (Borders >> (side * 2)) & 3; }
        public double Size;     // punti, 0 = quelli normali
        public const double NormalSize = 11;
        public string Font;     // carattere, null = quello normale
        public bool Wrap;       // va a capo; solo nelle copie del foglio libero (PageExport.cs)
        public string Rich;     // il testo con i segni di Rich.cs, se qualche parola è in grassetto; come sopra
        public int Align;       // allineamento orizzontale: 0 automatico (numeri a destra, testo a sinistra), 1 sinistra, 2 centro, 3 destra
        public const int AlignLeft = 1, AlignCenter = 2, AlignRight = 3;
        public object Cached;   // valore salvato nel file .xlsx: si mostra se la formula usa funzioni che CorbolCalc non conosce
        public Cell Clone() { return (Cell)MemberwiseClone(); }
        public bool IsEmpty { get { return string.IsNullOrEmpty(Raw) && Format == null && !HasStyle; } }
        public bool HasStyle { get { return Fill != 0 || Color != 0 || Bold || Italic || Borders != 0 || Align != 0 || Size != 0 || Font != null || Wrap; } }   // colori, stile del testo, bordi, allineamento
    }

    // Valore di errore di una cella (#DIV/0!, #VALUE!...). "…" = risposta dell'assistente in arrivo.
    class ErrorValue
    {
        public readonly string Code;
        public ErrorValue(string code) { Code = code; }
        public override string ToString() { return Code; }
    }

    class CalcError : Exception
    {
        public readonly string Code;
        public CalcError(string code) : base(code) { Code = code; }
    }

    struct Range
    {
        public int R1, C1, R2, C2;
        public Range(int r1, int c1, int r2, int c2) { R1 = Math.Min(r1, r2); C1 = Math.Min(c1, c2); R2 = Math.Max(r1, r2); C2 = Math.Max(c1, c2); }
        public int Rows { get { return R2 - R1 + 1; } }
        public int Cols { get { return C2 - C1 + 1; } }
        public override string ToString()
        {
            string a = Sheet.Address(R1, C1);
            return R1 == R2 && C1 == C2 ? a : a + ":" + Sheet.Address(R2, C2);
        }
    }

    class Sheet
    {
        public const int MaxRows = 1048576, MaxCols = 16384;
        public const string Pending = "…";

        readonly Dictionary<long, Cell> cells = new Dictionary<long, Cell>();
        public Dictionary<int, int> ColWidths = new Dictionary<int, int>();   // pixel, per le colonne cambiate
        public Dictionary<int, int> RowHeights = new Dictionary<int, int>();  // pixel, per le righe con un'altezza scelta
        List<Range> merges = new List<Range>();                                // celle unite (si cambiano solo con Begin(true))

        // Valori calcolati (si svuota a ogni modifica) e celle in calcolo (per i riferimenti circolari)
        readonly Dictionary<long, object> values = new Dictionary<long, object>();
        readonly HashSet<long> evaluating = new HashSet<long>();
        int depth;
        int usedRows = -1, usedCols = -1;

        // =AI("...") : chiave della richiesta -> valore, o null se la risposta non è ancora pronta (la chiede MainForm)
        public Func<int, int, string, string, object> Ai;   // (riga, colonna, istruzione, dati)

        public SheetLayout Layout;      // solo nelle copie del foglio libero: righe, pagina, immagini (PageExport.cs)

        // Nel foglio libero: le altre tabelle per nome (=Materiali!D8), e l'avviso che i valori di questa sono cambiati
        public Func<string, Sheet> Linked;
        public Action LinkedChanged;

        // Righe e colonne inserite (N > 0) o eliminate: servono a correggere le formule delle altre tabelle quando la modifica è finita
        public struct ShiftInfo { public bool Rows; public int At, N; }
        public List<ShiftInfo> Shifts = new List<ShiftInfo>();

        public void DropValues() { values.Clear(); }
        public void ForgetUndo() { undo.Clear(); redo.Clear(); }

        public static long Key(int r, int c) { return ((long)r << 16) | (uint)c; }
        public static int KeyRow(long k) { return (int)(k >> 16); }
        public static int KeyCol(long k) { return (int)(k & 0xFFFF); }

        public int CellCount { get { return cells.Count; } }
        public IEnumerable<KeyValuePair<long, Cell>> All { get { return cells; } }

        public Cell Get(int r, int c)
        {
            Cell x;
            return cells.TryGetValue(Key(r, c), out x) ? x : null;
        }

        public string Raw(int r, int c)
        {
            var x = Get(r, c);
            return x == null ? "" : x.Raw ?? "";
        }

        // ---------- modifiche (registrate per annulla) ----------

        List<KeyValuePair<long, Cell>> recording;
        HashSet<long> recorded;

        void Remember(long k)
        {
            if (recording == null || recorded.Contains(k)) return;
            recorded.Add(k);
            Cell old;
            cells.TryGetValue(k, out old);
            recording.Add(new KeyValuePair<long, Cell>(k, old == null ? null : old.Clone()));
        }

        public void SetRaw(int r, int c, string raw)
        {
            long k = Key(r, c);
            Remember(k);
            Cell x;
            if (!cells.TryGetValue(k, out x))
            {
                if (string.IsNullOrEmpty(raw)) return;
                x = new Cell();
                cells[k] = x;
            }
            x.Raw = string.IsNullOrEmpty(raw) ? null : raw;
            x.Cached = null;
            if (x.IsEmpty) cells.Remove(k);
            Changed();
        }

        public void SetFormat(int r, int c, string fmt) { SetStyle(r, c, fmt != null, x => x.Format = fmt); }
        public void SetFill(int r, int c, int argb) { SetStyle(r, c, argb != 0, x => x.Fill = argb); }
        public void SetTextColor(int r, int c, int argb) { SetStyle(r, c, argb != 0, x => x.Color = argb); }
        public void SetBold(int r, int c, bool on) { SetStyle(r, c, on, x => x.Bold = on); }
        public void SetItalic(int r, int c, bool on) { SetStyle(r, c, on, x => x.Italic = on); }
        public void SetFont(int r, int c, string family) { SetStyle(r, c, family != null, x => x.Font = family); }
        public void SetSize(int r, int c, double pt) { SetStyle(r, c, pt != 0, x => x.Size = pt); }     // 0 = quella normale (Cell.NormalSize)
        public void SetAlign(int r, int c, int align) { SetStyle(r, c, align != 0, x => x.Align = align); }
        public void SetAllBorders(int r, int c, int borders) { SetStyle(r, c, borders != 0, x => x.Borders = borders); }

        public const int Top = 0, Right = 1, Bottom = 2, Left = 3;

        // Un lato di una cella (weight 0 = nessuno, 1 sottile, 2 spesso). La linea tra due celle è una sola:
        // il lato della cella vicina che le sta di fronte si toglie, così vale l'ultimo bordo messo.
        public void SetBorder(int r, int c, int side, int weight)
        {
            SetStyle(r, c, weight != 0, x => x.Borders = (x.Borders & ~(3 << (side * 2))) | ((weight & 3) << (side * 2)));
            int nr = r + (side == Bottom ? 1 : side == Top ? -1 : 0), nc = c + (side == Right ? 1 : side == Left ? -1 : 0);
            int facing = (side + 2) % 4;
            var n = nr < 0 || nc < 0 ? null : Get(nr, nc);
            if (n != null && n.Border(facing) != 0) SetStyle(nr, nc, false, x => x.Borders &= ~(3 << (facing * 2)));
        }

        // Bordi su un intervallo, come nel menu Bordi di Excel: kind = all, outline, inside, top, bottom, left, right, none
        public void SetBorders(Range g, string kind, int weight)
        {
            for (int r = g.R1; r <= g.R2; r++)
                for (int c = g.C1; c <= g.C2; c++)
                    switch (kind)
                    {
                        case "all":
                        case "none":
                            for (int side = 0; side < 4; side++) SetBorder(r, c, side, kind == "none" ? 0 : weight);
                            break;
                        case "outline":
                            if (r == g.R1) SetBorder(r, c, Top, weight);
                            if (r == g.R2) SetBorder(r, c, Bottom, weight);
                            if (c == g.C1) SetBorder(r, c, Left, weight);
                            if (c == g.C2) SetBorder(r, c, Right, weight);
                            break;
                        case "inside":
                            if (r < g.R2) SetBorder(r, c, Bottom, weight);
                            if (c < g.C2) SetBorder(r, c, Right, weight);
                            break;
                        case "top": if (r == g.R1) SetBorder(r, c, Top, weight); break;
                        case "bottom": if (r == g.R2) SetBorder(r, c, Bottom, weight); break;
                        case "left": if (c == g.C1) SetBorder(r, c, Left, weight); break;
                        case "right": if (c == g.C2) SetBorder(r, c, Right, weight); break;
                        default: throw new ArgumentException(kind);
                    }
        }

        // Formato, colori, grassetto, corsivo, bordi e allineamento di un'altra cella (copia, incolla, riempi); null = nessuno
        public void CopyStyle(int r, int c, Cell from)
        {
            SetFormat(r, c, from == null ? null : from.Format);
            SetFill(r, c, from == null ? 0 : from.Fill);
            SetTextColor(r, c, from == null ? 0 : from.Color);
            SetBold(r, c, from != null && from.Bold);
            SetItalic(r, c, from != null && from.Italic);
            SetFont(r, c, from == null ? null : from.Font);
            SetSize(r, c, from == null ? 0 : from.Size);
            SetAllBorders(r, c, from == null ? 0 : from.Borders);
            SetAlign(r, c, from == null ? 0 : from.Align);
        }

        void SetStyle(int r, int c, bool creates, Action<Cell> set)
        {
            long k = Key(r, c);
            Cell x;
            if (!cells.TryGetValue(k, out x) && !creates) return;
            Remember(k);
            if (x == null)
            {
                x = new Cell();
                cells[k] = x;
            }
            set(x);
            if (x.IsEmpty) cells.Remove(k);
            Changed();
        }

        // ---------- celle unite ----------

        public IList<Range> Merges { get { return merges; } }

        static bool Overlaps(Range a, Range b) { return a.R1 <= b.R2 && b.R1 <= a.R2 && a.C1 <= b.C2 && b.C1 <= a.C2; }

        // L'area unita che contiene la cella, o null
        public Range? MergeAt(int r, int c)
        {
            for (int i = 0; i < merges.Count; i++)
            {
                var m = merges[i];
                if (r >= m.R1 && r <= m.R2 && c >= m.C1 && c <= m.C2) return m;
            }
            return null;
        }

        public bool HasMergeIn(Range g) { return merges.Any(m => Overlaps(m, g)); }

        // Unisce l'area (le unioni che la toccano spariscono): resta solo il contenuto della cella in alto a sinistra.
        // Da chiamare dentro Begin(true): l'annulla rimette anche le unioni.
        public void Merge(Range g)
        {
            if (g.Rows * (long)g.Cols < 2) return;
            merges.RemoveAll(m => Overlaps(m, g));
            foreach (var k in cells.Keys.Where(k => In(g, k) && !(KeyRow(k) == g.R1 && KeyCol(k) == g.C1)).ToList())
                SetRaw(KeyRow(k), KeyCol(k), null);
            merges.Add(g);
            Changed();
        }

        public void Unmerge(Range g)
        {
            if (merges.RemoveAll(m => Overlaps(m, g)) > 0) Changed();
        }

        // Usato da chi legge i file
        public void LoadMerge(Range g)
        {
            if (g.Rows * (long)g.Cols < 2 || g.R2 >= MaxRows || g.C2 >= MaxCols || HasMergeIn(g)) return;
            merges.Add(g);
        }

        // Valori in celle dell'area diverse da quella in alto a sinistra (si perdono unendo)
        public int ValuesLostByMerge(Range g)
        {
            return cells.Count(kv => In(g, kv.Key) && !(KeyRow(kv.Key) == g.R1 && KeyCol(kv.Key) == g.C1) && !string.IsNullOrEmpty(kv.Value.Raw));
        }

        // Usato da chi legge i file: niente annulla
        public void Load(int r, int c, Cell x) { cells[Key(r, c)] = x; Changed(); }

        public void Clear(Range g)
        {
            foreach (var k in cells.Keys.Where(k => In(g, k)).ToList()) SetRaw(KeyRow(k), KeyCol(k), null);
        }

        static bool In(Range g, long k)
        {
            int r = KeyRow(k), c = KeyCol(k);
            return r >= g.R1 && r <= g.R2 && c >= g.C1 && c <= g.C2;
        }

        public void Changed()
        {
            values.Clear();
            usedRows = usedCols = -1;
            if (LinkedChanged != null) LinkedChanged();
        }

        // Ultima riga/colonna usata + 1 (0 = foglio vuoto)
        public int UsedRows { get { Used(); return usedRows; } }
        public int UsedCols { get { Used(); return usedCols; } }
        void Used()
        {
            if (usedRows >= 0) return;
            usedRows = 0; usedCols = 0;
            foreach (var k in cells.Keys)
            {
                usedRows = Math.Max(usedRows, KeyRow(k) + 1);
                usedCols = Math.Max(usedCols, KeyCol(k) + 1);
            }
        }

        // ---------- annulla / ripeti ----------

        class Step
        {
            public List<KeyValuePair<long, Cell>> Cells;      // celle cambiate (com'erano)
            public Dictionary<long, Cell> Full;               // tutto il foglio (operazioni su righe e colonne)
            public Dictionary<int, int> Widths, Heights;
            public List<Range> Merges;
            public List<ShiftInfo> Shifts;
        }

        readonly List<Step> undo = new List<Step>(), redo = new List<Step>();
        Step full;

        // Begin/End intorno a una modifica: diventa un solo passo di annulla. wholeSheet per inserimenti, eliminazioni, ordinamenti.
        public void Begin(bool wholeSheet)
        {
            if (wholeSheet) full = new Step { Full = Snapshot(), Shifts = new List<ShiftInfo>(Shifts), Widths = new Dictionary<int, int>(ColWidths), Heights = new Dictionary<int, int>(RowHeights), Merges = new List<Range>(merges) };
            recording = new List<KeyValuePair<long, Cell>>();
            recorded = new HashSet<long>();
        }

        public void End()
        {
            Step s = full ?? (recording.Count > 0 ? new Step { Cells = recording } : null);
            full = null;
            recording = null;
            recorded = null;
            if (s == null) return;
            undo.Add(s);
            if (undo.Count > 100) undo.RemoveAt(0);
            redo.Clear();
        }

        public bool CanUndo { get { return undo.Count > 0; } }
        public bool CanRedo { get { return redo.Count > 0; } }
        public void Undo() { Swap(undo, redo); }
        public void Redo() { Swap(redo, undo); }

        void Swap(List<Step> from, List<Step> to)
        {
            if (from.Count == 0) return;
            var s = from[from.Count - 1];
            from.RemoveAt(from.Count - 1);
            Step back;
            if (s.Full != null)
            {
                back = new Step { Full = Snapshot(), Shifts = new List<ShiftInfo>(Shifts), Widths = new Dictionary<int, int>(ColWidths), Heights = new Dictionary<int, int>(RowHeights), Merges = new List<Range>(merges) };
                cells.Clear();
                foreach (var kv in s.Full) cells[kv.Key] = kv.Value.Clone();
                ColWidths = new Dictionary<int, int>(s.Widths);
                RowHeights = new Dictionary<int, int>(s.Heights);
                merges = new List<Range>(s.Merges);
                Shifts = new List<ShiftInfo>(s.Shifts);
            }
            else
            {
                back = new Step { Cells = new List<KeyValuePair<long, Cell>>() };
                foreach (var kv in s.Cells)
                {
                    Cell now;
                    cells.TryGetValue(kv.Key, out now);
                    back.Cells.Add(new KeyValuePair<long, Cell>(kv.Key, now == null ? null : now.Clone()));
                    if (kv.Value == null) cells.Remove(kv.Key); else cells[kv.Key] = kv.Value.Clone();
                }
            }
            to.Add(back);
            Changed();
        }

        Dictionary<long, Cell> Snapshot()
        {
            var d = new Dictionary<long, Cell>(cells.Count);
            foreach (var kv in cells) d[kv.Key] = kv.Value.Clone();
            return d;
        }

        // ---------- righe e colonne ----------

        // Inserisce (n > 0) o elimina (n < 0) righe o colonne a partire da "at", spostando le celle e correggendo le formule
        public void Shift(bool rows, int at, int n)
        {
            if (Linked != null) Shifts.Add(new ShiftInfo { Rows = rows, At = at, N = n });
            var old = cells.ToList();
            cells.Clear();
            foreach (var kv in old)
            {
                int r = KeyRow(kv.Key), c = KeyCol(kv.Key), p = rows ? r : c;
                if (n < 0 && p >= at && p < at - n) continue;          // eliminata
                if (p >= at) p += n;
                if (p < 0 || p >= (rows ? MaxRows : MaxCols)) continue;
                var x = kv.Value;
                if (Formula.IsFormula(x.Raw)) x.Raw = Formula.Adjust(x.Raw, rows, at, n);
                cells[rows ? Key(p, c) : Key(r, p)] = x;
            }
            {
                var w = new Dictionary<int, int>();
                foreach (var kv in rows ? RowHeights : ColWidths)
                {
                    int c = kv.Key;
                    if (n < 0 && c >= at && c < at - n) continue;
                    if ((c >= at ? c + n : c) >= (rows ? MaxRows : MaxCols)) continue;
                    w[c >= at ? c + n : c] = kv.Value;
                }
                if (rows) RowHeights = w; else ColWidths = w;
            }
            // celle unite: si spostano, si allargano se si inserisce in mezzo, si accorciano se si elimina una parte
            var moved = new List<Range>();
            foreach (var m in merges)
            {
                int a = rows ? m.R1 : m.C1, b = rows ? m.R2 : m.C2;
                if (n > 0)
                {
                    if (at <= a) { a += n; b += n; }
                    else if (at <= b) b += n;
                }
                else
                {
                    int del = -n, end = at + del;   // eliminate at..end-1
                    a = a < at ? a : a >= end ? a - del : at;
                    b = b < at ? b : b >= end ? b - del : at - 1;
                }
                if (b < a || b >= (rows ? MaxRows : MaxCols)) continue;
                var r = rows ? new Range(a, m.C1, b, m.C2) : new Range(m.R1, a, m.R2, b);
                if (r.Rows * (long)r.Cols >= 2) moved.Add(r);
            }
            merges = moved;
            Changed();
        }

        // Ordina le righe r1..r2 (colonne c1..c2) secondo la colonna key. Numeri prima del testo, celle vuote in fondo.
        // Come in Excel, i riferimenti relativi delle formule spostate seguono la riga.
        public void Sort(Range g, int key, bool desc)
        {
            var rows = new List<int>();
            for (int r = g.R1; r <= g.R2; r++) rows.Add(r);
            Func<int, object> val = r => { try { return Value(r, key); } catch { return null; } };
            var keys = rows.ToDictionary(r => r, val);
            var cmp = Comparer<int>.Create((a, b) => CompareForSort(keys[a], keys[b], desc));
            var sorted = rows.OrderBy(r => r, cmp).ToList();

            var moved = new Dictionary<long, Cell>();
            for (int i = 0; i < sorted.Count; i++)
            {
                int from = sorted[i], to = g.R1 + i;
                for (int c = g.C1; c <= g.C2; c++)
                {
                    var x = Get(from, c);
                    if (x == null) continue;
                    x = x.Clone();
                    if (Formula.IsFormula(x.Raw) && to != from) x.Raw = Formula.Move(x.Raw, to - from, 0);
                    moved[Key(to, c)] = x;
                }
            }
            foreach (var k in cells.Keys.Where(k => In(g, k)).ToList()) cells.Remove(k);
            foreach (var kv in moved) cells[kv.Key] = kv.Value;
            Changed();
        }

        static int CompareForSort(object a, object b, bool desc)
        {
            bool ea = a == null || (a is string && ((string)a).Length == 0), eb = b == null || (b is string && ((string)b).Length == 0);
            if (ea || eb) return ea == eb ? 0 : ea ? 1 : -1;  // vuote sempre in fondo
            int ta = Units.IsNumber(a) ? 0 : a is string ? 1 : 2, tb = Units.IsNumber(b) ? 0 : b is string ? 1 : 2;
            int res;
            if (ta != tb) res = ta.CompareTo(tb);
            else if (ta == 0) res = Units.SortValue(a).CompareTo(Units.SortValue(b));
            else res = string.Compare(Text(a), Text(b), StringComparison.CurrentCultureIgnoreCase);
            return desc ? -res : res;
        }

        // La prima riga usata è un'intestazione se tutte le sue celle sono testo e sotto ci sono altre righe
        public bool HasHeader()
        {
            int rows = UsedRows;
            if (rows < 2) return false;
            bool any = false;
            for (int c = 0; c < UsedCols; c++)
            {
                object v;
                try { v = Value(0, c); } catch { v = null; }
                if (v == null) continue;
                if (!(v is string)) return false;
                any = true;
            }
            return any;
        }

        // ---------- valori ----------

        public object Value(int r, int c)
        {
            long k = Key(r, c);
            object v;
            if (values.TryGetValue(k, out v)) return v;
            var x = Get(r, c);
            if (x == null) return null;
            if (!Formula.IsFormula(x.Raw)) v = Literal(x.Raw);
            else
            {
                if (evaluating.Contains(k)) throw new CalcError("#CIRC!");
                if (depth > 400) throw new CalcError("#DEPTH!");
                evaluating.Add(k);
                depth++;
                try { v = Formula.Evaluate(this, x.Raw, r, c); }
                catch (CalcError e) { v = new ErrorValue(e.Code); }
                finally { evaluating.Remove(k); depth--; }
                // funzione sconosciuta (scritta da Excel): resta il valore salvato nel file
                var ev = v as ErrorValue;
                if (ev != null && ev.Code == "#NAME?" && x.Cached != null) v = x.Cached;
            }
            values[k] = v;
            return v;
        }

        // Testo scritto in una cella senza "=": numero, percentuale, data, vero/falso o testo
        public static object Literal(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            if (raw[0] == '\'') return raw.Substring(1);
            var q = Units.ParseQty(raw);    // "12 kg", "3,50 €/kg"
            if (q != null) return q;
            double d;
            if (Num.TryParse(raw, out d)) return d;
            string t = raw.Trim().ToUpperInvariant();
            if (t == "TRUE" || t == "VERO") return true;
            if (t == "FALSE" || t == "FALSO") return false;
            return raw;
        }

        public string Display(int r, int c)
        {
            object v;
            try { v = Value(r, c); }
            catch (CalcError e) { v = new ErrorValue(e.Code); }
            if (v == null) return "";
            var x = Get(r, c);
            return Num.Format(v, x == null ? null : x.Format);
        }

        public static string Text(object v)
        {
            if (v == null) return "";
            if (v is double) return Num.Format(v, null);
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            return v.ToString();
        }

        // ---------- indirizzi ----------

        public static string ColName(int c)
        {
            var sb = new StringBuilder();
            c++;
            while (c > 0) { int m = (c - 1) % 26; sb.Insert(0, (char)('A' + m)); c = (c - 1) / 26; }
            return sb.ToString();
        }

        public static int ColIndex(string s)
        {
            int c = 0;
            foreach (char ch in s.ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z') return -1;
                c = c * 26 + (ch - 'A' + 1);
                if (c > MaxCols) return -1;
            }
            return c - 1;
        }

        public static string Address(int r, int c) { return ColName(c) + (r + 1).ToString(CultureInfo.InvariantCulture); }

        static readonly Regex AddrRx = new Regex(@"^\s*\$?([A-Za-z]{1,3})\$?(\d{1,7})\s*$");

        public static bool ParseAddress(string s, out int r, out int c)
        {
            r = c = -1;
            var m = AddrRx.Match(s ?? "");
            if (!m.Success) return false;
            c = ColIndex(m.Groups[1].Value);
            r = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) - 1;
            return c >= 0 && r >= 0 && r < MaxRows;
        }

        // "B2:D9", "B2" o una colonna intera "C" / "C:D" (fino all'ultima riga usata)
        public bool ParseRange(string s, out Range g)
        {
            g = new Range();
            s = (s ?? "").Trim();
            var parts = s.Split(':');
            int r1, c1, r2, c2;
            if (parts.Length == 1 && ParseAddress(parts[0], out r1, out c1)) { g = new Range(r1, c1, r1, c1); return true; }
            if (parts.Length == 2 && ParseAddress(parts[0], out r1, out c1) && ParseAddress(parts[1], out r2, out c2)) { g = new Range(r1, c1, r2, c2); return true; }
            if (parts.Length <= 2)
            {
                int a = ColIndex(parts[0].Trim().TrimStart('$')), b = ColIndex(parts[parts.Length - 1].Trim().TrimStart('$'));
                if (a >= 0 && b >= 0) { g = new Range(0, a, Math.Max(0, UsedRows - 1), b); return true; }
            }
            return false;
        }
    }

    // Numeri: lettura come li scrive l'utente (con la virgola o il punto) e visualizzazione con i formati di Excel
    static class Num
    {
        static readonly Regex Grouped = new Regex(@"^\d{1,3}([.,]\d{3})+$");

        public static bool TryParse(string s, out double d)
        {
            d = 0;
            if (s == null) return false;
            s = s.Trim().Replace(" ", "").Replace(" ", "");
            if (s.Length == 0 || s.Length > 40) return false;
            bool pct = false;
            if (s.EndsWith("%")) { pct = true; s = s.Substring(0, s.Length - 1); }
            s = s.Trim('€', '$', '£');
            if (s.Length == 0) return false;
            string sign = "";
            if (s[0] == '-' || s[0] == '+') { sign = s.Substring(0, 1); s = s.Substring(1); }
            if (s.Length == 0 || !(char.IsDigit(s[0]) || s[0] == '.' || s[0] == ',')) return false;

            string dec = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator;
            char D = dec.Length == 1 && (dec[0] == ',' || dec[0] == '.') ? dec[0] : '.';
            int dots = s.Count(ch => ch == '.'), commas = s.Count(ch => ch == ',');
            string norm;
            if (dots > 0 && commas > 0)
            {
                char last = s.LastIndexOf('.') > s.LastIndexOf(',') ? '.' : ',';
                char group = last == '.' ? ',' : '.';
                if (s.Count(ch => ch == last) > 1) return false;
                norm = s.Replace(group.ToString(), "").Replace(last, '.');
            }
            else if (dots + commas == 0) norm = s;
            else
            {
                char x = dots > 0 ? '.' : ',';
                int n = dots + commas;
                if (n > 1) { if (!Grouped.IsMatch(s)) return false; norm = s.Replace(x.ToString(), ""); }
                else if (x != D && Grouped.IsMatch(s)) norm = s.Replace(x.ToString(), "");   // "1.234" in italiano = milleduecentotrentaquattro
                else norm = s.Replace(x, '.');
            }
            if (!Regex.IsMatch(norm, @"^(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$")) return false;
            if (!double.TryParse(sign + norm, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return false;
            if (pct) d /= 100;
            return !double.IsNaN(d) && !double.IsInfinity(d);
        }

        // Numero da scrivere in una cella come se l'avesse digitato l'utente (senza separatori delle migliaia)
        public static string ToRaw(double d) { return d.ToString("R", CultureInfo.CurrentCulture); }

        public static string Format(object v, string fmt)
        {
            if (v == null) return "";
            if (v is bool) return (bool)v ? L.T("VERO", "TRUE") : L.T("FALSO", "FALSE");
            if (v is Qty) return Units.Format((Qty)v, fmt);
            if (!(v is double)) return v.ToString();
            double d = (double)v;
            if (!string.IsNullOrEmpty(fmt) && fmt != "General" && fmt != "@")
            {
                try
                {
                    string date = DateFormat(fmt);
                    if (date != null)
                    {
                        if (d > -657435 && d < 2958466) return DateTime.FromOADate(d).ToString(date, CultureInfo.CurrentCulture);
                    }
                    else return d.ToString(NetFormat(fmt), CultureInfo.CurrentCulture);
                }
                catch { }
            }
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return d.ToString("0", CultureInfo.CurrentCulture);
            double a = Math.Abs(d);
            if (a >= 1e-9 && a < 1e15) return d.ToString("0.##########", CultureInfo.CurrentCulture);
            return d.ToString("0.#####E+0", CultureInfo.CurrentCulture);
        }

        // Formato numerico di Excel -> .NET: via i colori e le valute tra parentesi quadre ([Red], [$€-410])
        static string NetFormat(string fmt)
        {
            fmt = Regex.Replace(fmt, @"\[\$([^\-\]]*)[^\]]*\]", "$1");
            fmt = Regex.Replace(fmt, @"\[[^\]]*\]", "");
            fmt = fmt.Replace("_)", "").Replace("_(", "").Replace("* ", " ");
            return fmt;
        }

        // Se il formato è una data o un'ora, il formato .NET equivalente, altrimenti null
        public static string DateFormat(string fmt)
        {
            string f = Regex.Replace(fmt, "\"[^\"]*\"|\\[[^\\]]*\\]|\\\\.", "");
            if (!Regex.IsMatch(f, "[dDyYhHsS]") && !Regex.IsMatch(f, "[mM]") ) return null;
            if (Regex.IsMatch(f, "[0#]") ) return null;
            var sb = new StringBuilder();
            string src = Regex.Replace(fmt, @"\[[^\]]*\]", "");
            bool ampm = Regex.IsMatch(src, "AM/PM|A/P", RegexOptions.IgnoreCase);
            int i = 0;
            bool lastWasHour = false;
            while (i < src.Length)
            {
                char ch = src[i];
                if (ch == '"')
                {
                    int j = src.IndexOf('"', i + 1);
                    if (j < 0) j = src.Length - 1;
                    sb.Append('\'').Append(src.Substring(i + 1, j - i - 1)).Append('\'');
                    i = j + 1;
                    continue;
                }
                if (src.Substring(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase)) { sb.Append("tt"); i += 5; continue; }
                if (src.Substring(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase)) { sb.Append("t"); i += 3; continue; }
                char lo = char.ToLowerInvariant(ch);
                if ("dymhs".IndexOf(lo) >= 0)
                {
                    int n = 1;
                    while (i + n < src.Length && char.ToLowerInvariant(src[i + n]) == lo) n++;
                    string run;
                    if (lo == 'm')
                    {
                        // dopo le ore o prima dei secondi sono minuti
                        string rest = src.Substring(i + n).TrimStart(':', ' ');
                        bool minutes = n <= 2 && (lastWasHour || rest.StartsWith("s", StringComparison.OrdinalIgnoreCase));
                        run = new string(minutes ? 'm' : 'M', Math.Min(n, 4));
                    }
                    else if (lo == 'h') run = new string(ampm ? 'h' : 'H', Math.Min(n, 2));
                    else if (lo == 'y') run = n <= 2 ? "yy" : "yyyy";
                    else if (lo == 'd') run = new string('d', Math.Min(n, 4));
                    else run = new string('s', Math.Min(n, 2));
                    if (lo == 'h') lastWasHour = true; else if (lo != 'm') lastWasHour = false;
                    sb.Append(run);
                    i += n;
                    continue;
                }
                if (ch == '\\' && i + 1 < src.Length) { sb.Append('\\').Append(src[i + 1]); i += 2; continue; }
                if (ch == '/' || ch == ':') sb.Append('\\').Append(ch);
                else if (char.IsLetter(ch)) sb.Append('\\').Append(ch);
                else sb.Append(ch);
                i++;
            }
            return sb.ToString();
        }
    }
}
