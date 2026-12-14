// Formule: lettura (token -> albero), calcolo e riscrittura dei riferimenti (copia, riempimento, righe/colonne inserite o eliminate).
// Funzioni con i nomi inglesi di Excel e anche quelli italiani (SOMMA, MEDIA, SE...). Separatore degli argomenti "," oppure ";":
// con ";" la virgola nei numeri è quella dei decimali, come nell'Excel italiano (=ARROTONDA(A1*1,22;2)).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace CorbolCalc
{
    static class Formula
    {
        public static bool IsFormula(string raw) { return raw != null && raw.Length > 1 && raw[0] == '='; }

        // ---------- token ----------

        enum T { Num, Str, Ref, ColRange, Ident, Op, LP, RP, Sep, Err, End }

        class Tok
        {
            public T Type;
            public string Text;
            public double Num;
            public Unit Unit;   // numero con l'unità scritta dopo: =A1*25 €/h
            public int Pos, Len;
            public string Table;        // riferimento a un'altra tabella del foglio libero: Materiali!D8, 'Nome strano'!B2:B7
            public int TablePos, TableLen;
        }

        // Unità scritta subito dopo un numero nella formula: la più lunga che si riconosce e che finisce a fine parola
        static int UnitAfter(string f, int j, out Unit unit)
        {
            unit = null;
            int k = j;
            while (k < f.Length && f[k] == ' ') k++;
            if (k >= f.Length || !(char.IsLetter(f[k]) || "€$£°".IndexOf(f[k]) >= 0)) return j;
            int end = k;
            while (end < f.Length && (char.IsLetterOrDigit(f[end]) || "€$£°²³·/^".IndexOf(f[end]) >= 0)) end++;
            for (int e = end; e > k; e--)
            {
                if (e < f.Length && char.IsLetterOrDigit(f[e]) && char.IsLetterOrDigit(f[e - 1])) continue;
                if (e < f.Length && f[e] == '(') continue;
                var u = Units.ParseUnit(f.Substring(k, e - k));
                if (u != null) { unit = u; return e; }
            }
            return j;
        }

        static readonly Regex RefRx = new Regex(@"\G(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.(])");
        static readonly Regex ColRx = new Regex(@"\G\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9_.(])");
        static readonly Regex TableRx = new Regex(@"\G(?:'([^']+)'|([\p{L}_][\p{L}\p{N}_ ]*))!");
        static readonly Regex IdentRx = new Regex(@"\G[A-Za-z_][A-Za-z0-9_.]*");
        static readonly Regex ErrRx = new Regex(@"\G#(REF!|VALUE!|DIV/0!|NAME\?|N/A|NUM!|NULL!)");

        static bool SemicolonMode(string f)
        {
            bool q = false;
            foreach (char ch in f)
            {
                if (ch == '"') q = !q;
                else if (!q && ch == ';') return true;
            }
            return false;
        }

        // f senza il "=" iniziale
        static List<Tok> Lex(string f)
        {
            var list = new List<Tok>();
            bool semi = SemicolonMode(f);
            // Senza ";" la virgola separa gli argomenti, ma fuori dalle parentesi non può farlo: con la virgola decimale
            // dell'utente (italiano) "=B2*0,22" è un numero
            bool commaDec = semi || CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator == ",";
            int depth = 0;
            int i = 0;
            while (i < f.Length)
            {
                char ch = f[i];
                if (char.IsWhiteSpace(ch)) { i++; continue; }
                var t = new Tok { Pos = i };
                if (char.IsLetter(ch) || ch == '_' || ch == '\'')
                {
                    var tm = TableRx.Match(f, i);
                    if (tm.Success)
                    {
                        t.Table = (tm.Groups[1].Success ? tm.Groups[1].Value : tm.Groups[2].Value).Trim();
                        t.TablePos = i;
                        t.TableLen = tm.Length;
                        i += tm.Length;
                        if (i >= f.Length) throw new CalcError("#ERR!");
                        t.Pos = i;
                        ch = f[i];
                        if (!char.IsLetter(ch) && ch != '$' && ch != '#') throw new CalcError("#ERR!");
                    }
                }
                if (char.IsDigit(ch) || (ch == '.' && i + 1 < f.Length && char.IsDigit(f[i + 1])))
                {
                    int j = i;
                    while (j < f.Length && char.IsDigit(f[j])) j++;
                    if (j < f.Length && (f[j] == '.' || (f[j] == ',' && (semi || (commaDec && depth == 0 && j + 1 < f.Length && char.IsDigit(f[j + 1]))))))
                    {
                        j++;
                        while (j < f.Length && char.IsDigit(f[j])) j++;
                    }
                    if (j < f.Length && (f[j] == 'e' || f[j] == 'E'))
                    {
                        int k = j + 1;
                        if (k < f.Length && (f[k] == '+' || f[k] == '-')) k++;
                        if (k < f.Length && char.IsDigit(f[k])) { while (k < f.Length && char.IsDigit(f[k])) k++; j = k; }
                    }
                    t.Type = T.Num;
                    t.Text = f.Substring(i, j - i);
                    if (!double.TryParse(t.Text.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out t.Num)) throw new CalcError("#ERR!");
                    j = UnitAfter(f, j, out t.Unit);
                    i = j;
                }
                else if (ch == '"')
                {
                    var sb = new StringBuilder();
                    int j = i + 1;
                    while (true)
                    {
                        if (j >= f.Length) throw new CalcError("#ERR!");
                        if (f[j] == '"')
                        {
                            if (j + 1 < f.Length && f[j + 1] == '"') { sb.Append('"'); j += 2; continue; }
                            j++;
                            break;
                        }
                        sb.Append(f[j++]);
                    }
                    t.Type = T.Str;
                    t.Text = sb.ToString();
                    i = j;
                }
                else if (char.IsLetter(ch) || ch == '$' || ch == '_')
                {
                    Match m;
                    if ((m = RefRx.Match(f, i)).Success) t.Type = T.Ref;
                    else if ((m = ColRx.Match(f, i)).Success) t.Type = T.ColRange;
                    else if ((m = IdentRx.Match(f, i)).Success) t.Type = T.Ident;
                    else throw new CalcError("#ERR!");
                    t.Text = m.Value;
                    i += m.Length;
                }
                else if (ch == '#')
                {
                    var m = ErrRx.Match(f, i);
                    if (!m.Success) throw new CalcError("#ERR!");
                    t.Type = T.Err;
                    t.Text = m.Value;
                    i += m.Length;
                }
                else if (ch == '(') { t.Type = T.LP; t.Text = "("; i++; depth++; }
                else if (ch == ')') { t.Type = T.RP; t.Text = ")"; i++; depth--; }
                else if (ch == ';' || (ch == ',' && !semi)) { t.Type = T.Sep; t.Text = ","; i++; }
                else if (ch == ',' && semi) { t.Type = T.Sep; t.Text = ","; i++; }   // "1,5" è già un numero: qui una virgola isolata
                else
                {
                    string two = i + 1 < f.Length ? f.Substring(i, 2) : "";
                    if (two == "<=" || two == ">=" || two == "<>") { t.Type = T.Op; t.Text = two; i += 2; }
                    else if ("+-*/^&=<>%:".IndexOf(ch) >= 0) { t.Type = T.Op; t.Text = ch.ToString(); i++; }
                    else throw new CalcError("#ERR!");
                }
                t.Len = i - t.Pos;
                if (t.Table != null && t.Type != T.Ref && t.Type != T.ColRange && t.Type != T.Err) throw new CalcError("#ERR!");
                list.Add(t);
            }
            list.Add(new Tok { Type = T.End, Pos = f.Length, Text = "" });
            return list;
        }

        // ---------- albero ----------

        internal abstract class Node { public abstract object Eval(Ctx c); }

        internal class Ctx
        {
            public Sheet S;
            public int Row, Col;
        }

        class Const : Node
        {
            public object V;
            public override object Eval(Ctx c) { return V; }
        }

        class ErrNode : Node
        {
            public string Code;
            public override object Eval(Ctx c) { throw new CalcError(Code); }
        }

        class RangeNode : Node
        {
            public int R1, C1, R2, C2;      // R2 = -1: colonne intere
            public string Table;            // un'altra tabella, null = questa
            public Sheet On(Sheet s)
            {
                if (Table == null) return s;
                var o = s.Linked == null ? null : s.Linked(Table);
                // senza altre tabelle (file di Excel con più fogli) è come un nome sconosciuto: vale il valore salvato nel file
                if (o == null) throw new CalcError(s.Linked == null ? "#NAME?" : "#REF!");
                return o;
            }
            public Range Get(Sheet s)
            {
                if (R2 < 0) return new Range(0, C1, Math.Max(0, s.UsedRows - 1), C2);
                return new Range(R1, C1, R2, C2);
            }
            public override object Eval(Ctx c)
            {
                var s = On(c.S);
                var g = Get(s);
                if (g.Rows == 1 && g.Cols == 1) return Formula.CellValue(s, g.R1, g.C1);
                throw new CalcError("#VALUE!");
            }
        }

        class Unary : Node
        {
            public string Op;
            public Node A;
            public override object Eval(Ctx c)
            {
                var v = A.Eval(c);
                return Units.Map(v, x => Op == "-" ? -x : Op == "%" ? x / 100 : x);
            }
        }

        class Binary : Node
        {
            public string Op;
            public Node A, B;
            public override object Eval(Ctx c)
            {
                object a = A.Eval(c), b = B.Eval(c);
                switch (Op)
                {
                    case "+": return Units.Add(a, b, 1);
                    case "-": return Units.Add(a, b, -1);
                    case "*": return Units.Mul(a, b, false);
                    case "/": return Units.Mul(a, b, true);
                    case "^": return Units.Pow(a, ToNum(b));
                    case "&": return ToStr(a) + ToStr(b);
                }
                int cmp = Compare(a, b);
                switch (Op)
                {
                    case "=": return cmp == 0;
                    case "<>": return cmp != 0;
                    case "<": return cmp < 0;
                    case ">": return cmp > 0;
                    case "<=": return cmp <= 0;
                    case ">=": return cmp >= 0;
                }
                throw new CalcError("#ERR!");
            }
        }

        class Call : Node
        {
            public string Name;
            public List<Node> Args;
            public override object Eval(Ctx c) { return Functions.Run(Name, Args, c); }
        }

        // ---------- lettura ----------

        class Parser
        {
            readonly List<Tok> t;
            int p;
            public Parser(List<Tok> toks) { t = toks; }
            Tok Peek { get { return t[p]; } }
            Tok Next() { return t[p++]; }
            bool IsOp(params string[] ops) { return Peek.Type == T.Op && ops.Contains(Peek.Text); }

            public Node ParseAll()
            {
                var n = Compare();
                if (Peek.Type != T.End) throw new CalcError("#ERR!");
                return n;
            }

            Node Compare()
            {
                var a = Concat();
                while (IsOp("=", "<>", "<", ">", "<=", ">=")) { string op = Next().Text; a = new Binary { Op = op, A = a, B = Concat() }; }
                return a;
            }
            Node Concat()
            {
                var a = Add();
                while (IsOp("&")) { Next(); a = new Binary { Op = "&", A = a, B = Add() }; }
                return a;
            }
            Node Add()
            {
                var a = Mul();
                while (IsOp("+", "-")) { string op = Next().Text; a = new Binary { Op = op, A = a, B = Mul() }; }
                return a;
            }
            Node Mul()
            {
                var a = Pow();
                while (IsOp("*", "/")) { string op = Next().Text; a = new Binary { Op = op, A = a, B = Pow() }; }
                return a;
            }
            Node Pow()
            {
                var a = Neg();
                while (IsOp("^")) { Next(); a = new Binary { Op = "^", A = a, B = Neg() }; }
                return a;
            }
            Node Neg()
            {
                if (IsOp("-", "+")) { string op = Next().Text; return new Unary { Op = op, A = Neg() }; }
                return Postfix();
            }
            Node Postfix()
            {
                var a = Primary();
                while (IsOp("%")) { Next(); a = new Unary { Op = "%", A = a }; }
                return a;
            }
            Node Primary()
            {
                var k = Next();
                switch (k.Type)
                {
                    case T.Num: return new Const { V = k.Unit == null ? (object)k.Num : new Qty(k.Num, k.Unit) };
                    case T.Str: return new Const { V = k.Text };
                    case T.Err: return new ErrNode { Code = k.Text };
                    case T.LP:
                        {
                            var n = Compare();
                            if (Next().Type != T.RP) throw new CalcError("#ERR!");
                            return n;
                        }
                    case T.Ref:
                        {
                            Ref a = ParseRef(k.Text), b = a;
                            if (IsOp(":") && t[p + 1].Type == T.Ref) { Next(); b = ParseRef(Next().Text); }
                            return new RangeNode { R1 = Math.Min(a.Row, b.Row), C1 = Math.Min(a.Col, b.Col), R2 = Math.Max(a.Row, b.Row), C2 = Math.Max(a.Col, b.Col), Table = k.Table };
                        }
                    case T.ColRange:
                        {
                            var parts = k.Text.Replace("$", "").Split(':');
                            int a = Sheet.ColIndex(parts[0]), b = Sheet.ColIndex(parts[1]);
                            if (a < 0 || b < 0) throw new CalcError("#REF!");
                            return new RangeNode { R1 = 0, C1 = Math.Min(a, b), R2 = -1, C2 = Math.Max(a, b), Table = k.Table };
                        }
                    case T.Ident:
                        {
                            string name = k.Text.ToUpperInvariant();
                            if (Peek.Type == T.LP)
                            {
                                Next();
                                var args = new List<Node>();
                                if (Peek.Type != T.RP)
                                {
                                    while (true)
                                    {
                                        if (Peek.Type == T.Sep || Peek.Type == T.RP) args.Add(new Const { V = null });   // argomento vuoto
                                        else args.Add(Compare());
                                        if (Peek.Type == T.Sep) { Next(); continue; }
                                        break;
                                    }
                                }
                                if (Next().Type != T.RP) throw new CalcError("#ERR!");
                                return new Call { Name = Functions.Canonical(name), Args = args };
                            }
                            if (name == "TRUE" || name == "VERO") return new Const { V = true };
                            if (name == "FALSE" || name == "FALSO") return new Const { V = false };
                            return new ErrNode { Code = "#NAME?" };
                        }
                }
                throw new CalcError("#ERR!");
            }
        }

        struct Ref
        {
            public bool AbsCol, AbsRow;
            public int Col, Row;
            public override string ToString()
            {
                return (AbsCol ? "$" : "") + Sheet.ColName(Col) + (AbsRow ? "$" : "") + (Row + 1).ToString(CultureInfo.InvariantCulture);
            }
        }

        static Ref ParseRef(string s)
        {
            var m = RefRx.Match(s);
            int col = Sheet.ColIndex(m.Groups[2].Value);
            int row = int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture) - 1;
            if (col < 0 || row < 0 || row >= Sheet.MaxRows) throw new CalcError("#REF!");
            return new Ref { AbsCol = m.Groups[1].Value == "$", Col = col, AbsRow = m.Groups[3].Value == "$", Row = row };
        }

        static readonly Dictionary<string, Node> cache = new Dictionary<string, Node>();

        static Node Parse(string raw)
        {
            Node n;
            lock (cache)
                if (cache.TryGetValue(raw, out n)) return n;
            try { n = new Parser(Lex(raw.Substring(1))).ParseAll(); }
            catch (CalcError e) { n = new ErrNode { Code = e.Code }; }
            lock (cache)
            {
                if (cache.Count > 50000) cache.Clear();
                cache[raw] = n;
            }
            return n;
        }

        public static object Evaluate(Sheet s, string raw, int row, int col)
        {
            var v = Parse(raw).Eval(new Ctx { S = s, Row = row, Col = col });
            return v ?? 0.0;    // "=A1" con A1 vuota vale 0, come in Excel
        }

        // ---------- conversioni ----------

        internal static object CellValue(Sheet s, int r, int c)
        {
            var v = s.Value(r, c);
            var e = v as ErrorValue;
            if (e != null) throw new CalcError(e.Code);
            return v;
        }

        internal static double Check(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) throw new CalcError("#NUM!");
            return d;
        }

        internal static double ToNum(object v)
        {
            if (v == null) return 0;
            if (v is double) return (double)v;
            if (v is bool) return (bool)v ? 1 : 0;
            if (v is Qty) return ((Qty)v).V;
            var e = v as ErrorValue;
            if (e != null) throw new CalcError(e.Code);
            double d;
            string s = v.ToString();
            if (s.Length == 0) return 0;
            if (Num.TryParse(s, out d)) return d;
            throw new CalcError("#VALUE!");
        }

        internal static string ToStr(object v)
        {
            var e = v as ErrorValue;
            if (e != null) throw new CalcError(e.Code);
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            return Sheet.Text(v);
        }

        internal static bool ToBool(object v)
        {
            if (v == null) return false;
            if (v is bool) return (bool)v;
            if (v is double) return (double)v != 0;
            if (v is Qty) return ((Qty)v).V != 0;
            string s = ToStr(v).Trim().ToUpperInvariant();
            if (s == "TRUE" || s == "VERO") return true;
            if (s == "FALSE" || s == "FALSO" || s.Length == 0) return false;
            throw new CalcError("#VALUE!");
        }

        // Ordine di Excel: numeri < testo < vero/falso; vuoto = 0 o ""
        internal static int Compare(object a, object b)
        {
            if (a is ErrorValue) throw new CalcError(((ErrorValue)a).Code);
            if (b is ErrorValue) throw new CalcError(((ErrorValue)b).Code);
            if (a == null) a = b is string ? (object)"" : b is bool ? (object)false : 0.0;
            if (b == null) b = a is string ? (object)"" : a is bool ? (object)false : 0.0;
            int ta = Units.IsNumber(a) ? 0 : a is string ? 1 : 2, tb = Units.IsNumber(b) ? 0 : b is string ? 1 : 2;
            if (ta != tb) return ta.CompareTo(tb);
            if (ta == 0) return Units.Compare(a, b);
            if (ta == 2) return ((bool)a).CompareTo((bool)b);
            return string.Compare((string)a, (string)b, StringComparison.CurrentCultureIgnoreCase);
        }

        // ---------- valori degli argomenti (per le funzioni) ----------

        internal static bool IsRange(Node n) { return n is RangeNode; }

        internal static Range RangeOf(Node n, Ctx c)
        {
            var r = n as RangeNode;
            if (r == null) throw new CalcError("#VALUE!");
            return r.Get(r.On(c.S));
        }

        // Il foglio a cui punta un riferimento (un'altra tabella, o quello della formula)
        internal static Sheet SheetOf(Node n, Ctx c)
        {
            var r = n as RangeNode;
            return r == null ? c.S : r.On(c.S);
        }

        // Tutti i valori: le celle dei riferimenti (senza le vuote) e gli altri argomenti
        internal static IEnumerable<object> Values(List<Node> args, Ctx c, bool skipEmpty) { return Values(args, c, skipEmpty, false); }

        // keepErrors: gli errori diventano ErrorValue invece di fermare il calcolo (COUNT, COUNTA li contano o li saltano)
        internal static IEnumerable<object> Values(List<Node> args, Ctx c, bool skipEmpty, bool keepErrors)
        {
            foreach (var a in args)
            {
                var rn = a as RangeNode;
                if (rn == null)
                {
                    object one;
                    try { one = a.Eval(c); }
                    catch (CalcError e) { if (!keepErrors || e.Code == Sheet.Pending) throw; one = new ErrorValue(e.Code); }
                    yield return one;
                    continue;
                }
                var on = rn.On(c.S);
                var g = rn.Get(on);
                long area = (long)g.Rows * g.Cols;
                if (area > on.CellCount)
                {
                    // intervallo grande e foglio quasi vuoto: si guardano solo le celle esistenti
                    var keys = on.All.Select(kv => kv.Key)
                        .Where(k => { int r = Sheet.KeyRow(k), cc = Sheet.KeyCol(k); return r >= g.R1 && r <= g.R2 && cc >= g.C1 && cc <= g.C2; })
                        .OrderBy(k => Sheet.KeyRow(k)).ThenBy(k => Sheet.KeyCol(k)).ToList();
                    foreach (var k in keys)
                    {
                        var v = keepErrors ? on.Value(Sheet.KeyRow(k), Sheet.KeyCol(k)) : CellValue(on, Sheet.KeyRow(k), Sheet.KeyCol(k));
                        if (v is ErrorValue && ((ErrorValue)v).Code == Sheet.Pending) throw new CalcError(Sheet.Pending);
                        if (v != null || !skipEmpty) yield return v;
                    }
                }
                else
                {
                    for (int r = g.R1; r <= g.R2; r++)
                        for (int cc = g.C1; cc <= g.C2; cc++)
                        {
                            var v = keepErrors ? on.Value(r, cc) : CellValue(on, r, cc);
                            if (v is ErrorValue && ((ErrorValue)v).Code == Sheet.Pending) throw new CalcError(Sheet.Pending);
                            if (v != null || !skipEmpty) yield return v;
                        }
                }
            }
        }

        internal static object Eval(Node n, Ctx c) { return n.Eval(c); }
        internal static Sheet SheetOf(Ctx c) { return c.S; }
        internal static int RowOf(Ctx c) { return c.Row; }
        internal static int ColOf(Ctx c) { return c.Col; }

        // ---------- riscrittura dei riferimenti ----------

        delegate string RefMap(Ref r, int role);   // role: 0 riferimento singolo, 1 inizio di un intervallo, 2 fine

        // only: quali riferimenti cambiare, secondo la tabella a cui puntano (null = la stessa della formula)
        static string Rewrite(string raw, RefMap map, Func<string, string> colRange, Func<string, bool> only = null)
        {
            List<Tok> toks;
            try { toks = Lex(raw.Substring(1)); }
            catch (CalcError) { return raw; }
            string f = raw.Substring(1);
            var sb = new StringBuilder("=");
            int last = 0;
            for (int i = 0; i < toks.Count; i++)
            {
                var k = toks[i];
                string rep = null;
                if (k.Type == T.Ref)
                {
                    bool start = i + 2 < toks.Count && toks[i + 1].Type == T.Op && toks[i + 1].Text == ":" && toks[i + 2].Type == T.Ref;
                    bool end = i >= 2 && toks[i - 1].Type == T.Op && toks[i - 1].Text == ":" && toks[i - 2].Type == T.Ref;
                    if (only != null && !only(end ? toks[i - 2].Table : k.Table)) continue;
                    try { rep = map(ParseRef(k.Text), start ? 1 : end ? 2 : 0); }
                    catch (CalcError) { rep = "#REF!"; }
                }
                else if (k.Type == T.ColRange && colRange != null && (only == null || only(k.Table))) rep = colRange(k.Text);
                if (rep == null) continue;
                sb.Append(f, last, k.Pos - last).Append(rep);
                last = k.Pos + k.Len;
            }
            sb.Append(f, last, f.Length - last);
            string res = sb.ToString();
            // "A1:#REF!" o "#REF!:A5": tutto l'intervallo non esiste più
            res = Regex.Replace(res, @"\$?[A-Za-z]{1,3}\$?\d+:#REF!|#REF!:\$?[A-Za-z]{1,3}\$?\d+|#REF!:#REF!", "#REF!");
            return res;
        }

        // Copia o riempimento: i riferimenti relativi si spostano di dRow righe e dCol colonne
        public static string Move(string raw, int dRow, int dCol)
        {
            return Rewrite(raw, delegate (Ref r, int role)
            {
                if (!r.AbsRow) r.Row += dRow;
                if (!r.AbsCol) r.Col += dCol;
                if (r.Row < 0 || r.Col < 0 || r.Row >= Sheet.MaxRows || r.Col >= Sheet.MaxCols) return "#REF!";
                return r.ToString();
            }, s =>
            {
                if (dCol == 0) return null;
                var p = s.Split(':');
                return string.Join(":", p.Select(x =>
                {
                    if (x.StartsWith("$")) return x;
                    int c = Sheet.ColIndex(x) + dCol;
                    return c < 0 ? "#REF!" : Sheet.ColName(c);
                }).ToArray());
            });
        }

        // Righe o colonne inserite (n > 0) o eliminate (n < 0) a partire da "at": anche i riferimenti assoluti si spostano
        // table: cambiano i riferimenti a quella tabella; null = quelli alla tabella della formula
        public static string Adjust(string raw, bool rows, int at, int n, string table = null)
        {
            return Rewrite(raw, delegate (Ref r, int role)
            {
                int p = rows ? r.Row : r.Col;
                if (p >= at)
                {
                    if (n < 0 && p < at - n)
                    {
                        // dentro la parte eliminata: un intervallo si accorcia, un riferimento singolo non esiste più
                        if (role == 1) p = at;
                        else if (role == 2) p = at - 1;
                        else return "#REF!";
                        if (p < 0) return "#REF!";
                    }
                    else p += n;
                }
                if (rows) r.Row = p; else r.Col = p;
                return r.ToString();
            }, rows ? (Func<string, string>)null : s =>
            {
                var p = s.Split(':');
                return string.Join(":", p.Select(x =>
                {
                    bool abs = x.StartsWith("$");
                    int c = Sheet.ColIndex(x.TrimStart('$'));
                    if (c >= at) { if (n < 0 && c < at - n) return "#REF!"; c += n; }
                    return (abs ? "$" : "") + Sheet.ColName(c);
                }).ToArray());
            }, t => string.Equals(t, table, StringComparison.CurrentCultureIgnoreCase));
        }

        // Una tabella cambia nome: cambia anche nelle formule che la usano
        public static string RenameTable(string raw, string old, string name)
        {
            List<Tok> toks;
            try { toks = Lex(raw.Substring(1)); }
            catch (CalcError) { return raw; }
            string f = raw.Substring(1);
            for (int i = toks.Count - 1; i >= 0; i--)
                if (toks[i].Table != null && string.Equals(toks[i].Table, old, StringComparison.CurrentCultureIgnoreCase))
                    f = f.Substring(0, toks[i].TablePos) + (Regex.IsMatch(name, @"^[\p{L}_][\p{L}\p{N}_ ]*$") ? name : "'" + name + "'") + "!" + f.Substring(toks[i].TablePos + toks[i].TableLen);
            return "=" + f;
        }

        // Riscrive ogni riferimento secondo map(tabella o null, area, è un intervallo); null se qualcosa non si può riscrivere
        public static string Remap(string raw, Func<string, Range, bool, string> map)
        {
            List<Tok> toks;
            try { toks = Lex(raw.Substring(1)); }
            catch (CalcError) { return null; }
            string f = raw.Substring(1);
            var sb = new StringBuilder("=");
            int last = 0;
            try
            {
                for (int i = 0; i < toks.Count; i++)
                {
                    var k = toks[i];
                    if (k.Type != T.Ref && k.Type != T.ColRange) continue;
                    int from = k.Table != null ? k.TablePos : k.Pos;
                    Range g;
                    bool range = true;
                    if (k.Type == T.ColRange)
                    {
                        var p = k.Text.Replace("$", "").Split(':');
                        g = new Range(0, Sheet.ColIndex(p[0]), Sheet.MaxRows - 1, Sheet.ColIndex(p[1]));
                    }
                    else
                    {
                        var a = ParseRef(k.Text);
                        var b = a;
                        range = i + 2 < toks.Count && toks[i + 1].Type == T.Op && toks[i + 1].Text == ":" && toks[i + 2].Type == T.Ref;
                        if (range) { b = ParseRef(toks[i + 2].Text); i += 2; }
                        g = new Range(a.Row, a.Col, b.Row, b.Col);
                    }
                    string rep = map(k.Table, g, range);
                    if (rep == null) return null;
                    sb.Append(f, last, from - last).Append(rep);
                    last = toks[i].Pos + toks[i].Len;
                }
            }
            catch (CalcError) { return null; }
            return sb.Append(f, last, f.Length - last).ToString();
        }

        // ---------- Excel ----------

        // Formula per il file .xlsx (senza "="): nomi inglesi, "," tra gli argomenti, "." nei decimali. null se Excel non la capirebbe.
        public static string ToExcel(string raw) { return Emit(raw, false); }

        // Formula per il file .ods (senza "of:="): riferimenti tra parentesi quadre ([.A1:.B3]) e ";" tra gli argomenti
        public static string ToOdf(string raw) { return Emit(raw, true); }

        static string Emit(string raw, bool odf)
        {
            List<Tok> toks;
            try { toks = Lex(raw.Substring(1)); }
            catch (CalcError) { return null; }
            var sb = new StringBuilder();
            for (int i = 0; i < toks.Count; i++)
            {
                var k = toks[i];
                if (k.Table != null) return null;      // un'altra tabella: nei file di Excel resta il valore
                switch (k.Type)
                {
                    case T.Num:
                        // con l'unità diventa un testo ("25 €/h"), che CorbolCalc rilegge come quantità
                        if (k.Unit != null) sb.Append('"').Append(k.Num.ToString("R", CultureInfo.CurrentCulture)).Append(' ').Append(k.Unit.Text).Append('"');
                        else sb.Append(k.Num.ToString("R", CultureInfo.InvariantCulture));
                        break;
                    case T.Str: sb.Append('"').Append(k.Text.Replace("\"", "\"\"")).Append('"'); break;
                    case T.Ref:
                        if (!odf) { sb.Append(k.Text.ToUpperInvariant()); break; }
                        if (i + 2 < toks.Count && toks[i + 1].Type == T.Op && toks[i + 1].Text == ":" && toks[i + 2].Type == T.Ref)
                        {
                            sb.Append("[.").Append(k.Text.ToUpperInvariant()).Append(":.").Append(toks[i + 2].Text.ToUpperInvariant()).Append(']');
                            i += 2;
                        }
                        else sb.Append("[.").Append(k.Text.ToUpperInvariant()).Append(']');
                        break;
                    case T.ColRange:
                        {
                            if (!odf) { sb.Append(k.Text.ToUpperInvariant()); break; }
                            var p = k.Text.ToUpperInvariant().Split(':');
                            sb.Append("[.").Append(p[0]).Append("1:.").Append(p[1]).Append(Sheet.MaxRows.ToString(CultureInfo.InvariantCulture)).Append(']');
                            break;
                        }
                    case T.Sep: sb.Append(odf ? ";" : ","); break;
                    case T.Ident:
                        {
                            string name = k.Text.ToUpperInvariant();
                            if (i + 1 < toks.Count && toks[i + 1].Type == T.LP)
                            {
                                string c = Functions.Canonical(name);
                                if (c == "AI") return null;
                                // funzioni solo di CorbolCalc (UNITÀ, CONVERTI con 2 argomenti): per Excel funzioni utente, così il file si apre
                                if (!odf && (c == "UNIT" || (c == "CONVERT" && ArgCount(toks, i + 1) == 2))) { sb.Append("_xludf." + (c == "UNIT" ? "UNIT" : "CONVERTI")); break; }
                                sb.Append(odf ? Functions.OdfName(c) : Functions.ExcelName(c));
                            }
                            else sb.Append(name == "VERO" ? "TRUE" : name == "FALSO" ? "FALSE" : name);
                            break;
                        }
                    case T.End: break;
                    default: sb.Append(k.Text); break;
                }
            }
            return sb.ToString();
        }

        // Argomenti della funzione che si apre con la parentesi in toks[lp]
        static int ArgCount(List<Tok> toks, int lp)
        {
            int depth = 0, n = 1;
            for (int i = lp; i < toks.Count; i++)
            {
                if (toks[i].Type == T.LP) depth++;
                else if (toks[i].Type == T.RP) { if (--depth == 0) return i == lp + 1 ? 0 : n; }
                else if (toks[i].Type == T.Sep && depth == 1) n++;
            }
            return n;
        }

        public static string FromExcel(string f)
        {
            f = f.Replace("_xlfn._xlws.", "").Replace("_xlfn.", "").Replace("_xlws.", "").Replace("_xludf.", "");
            return "=" + f;
        }

        public static bool UsesAi(string raw)
        {
            if (!IsFormula(raw)) return false;
            try
            {
                var toks = Lex(raw.Substring(1));
                for (int i = 0; i + 1 < toks.Count; i++)
                    if (toks[i].Type == T.Ident && toks[i + 1].Type == T.LP && Functions.Canonical(toks[i].Text.ToUpperInvariant()) == "AI") return true;
            }
            catch (CalcError) { }
            return false;
        }
    }
}
