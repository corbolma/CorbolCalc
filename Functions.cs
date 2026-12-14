// Le funzioni delle formule. Nomi inglesi di Excel; i nomi italiani sono sinonimi.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Node = CorbolCalc.Formula.Node;
using Ctx = CorbolCalc.Formula.Ctx;

namespace CorbolCalc
{
    static class Functions
    {
        static readonly Dictionary<string, string> Alias = new Dictionary<string, string>
        {
            { "SOMMA", "SUM" }, { "MEDIA", "AVERAGE" }, { "AVG", "AVERAGE" }, { "CONTA.NUMERI", "COUNT" }, { "CONTA.VALORI", "COUNTA" },
            { "CONTA.VUOTE", "COUNTBLANK" }, { "PRODOTTO", "PRODUCT" }, { "MEDIANA", "MEDIAN" },
            { "SE", "IF" }, { "SE.ERRORE", "IFERROR" }, { "E", "AND" }, { "O", "OR" }, { "NON", "NOT" },
            { "ARROTONDA", "ROUND" }, { "ARROTONDA.PER.ECC", "ROUNDUP" }, { "ARROTONDA.PER.DIF", "ROUNDDOWN" },
            { "ASS", "ABS" }, { "RADQ", "SQRT" }, { "POTENZA", "POWER" }, { "RESTO", "MOD" },
            { "LUNGHEZZA", "LEN" }, { "MAIUSC", "UPPER" }, { "MINUSC", "LOWER" }, { "ANNULLA.SPAZI", "TRIM" },
            { "CONCATENA", "CONCATENATE" }, { "SINISTRA", "LEFT" }, { "DESTRA", "RIGHT" }, { "STRINGA.ESTRAI", "MID" },
            { "OGGI", "TODAY" }, { "ADESSO", "NOW" }, { "ANNO", "YEAR" }, { "MESE", "MONTH" }, { "GIORNO", "DAY" }, { "DATA", "DATE" },
            { "TESTO", "TEXT" }, { "VALORE", "VALUE" },
            { "SOMMA.SE", "SUMIF" }, { "CONTA.SE", "COUNTIF" }, { "MEDIA.SE", "AVERAGEIF" }, { "CERCA.VERT", "VLOOKUP" },
            { "PI.GRECO", "PI" }, { "IA", "AI" }, { "CONVERTI", "CONVERT" }, { "UNITA", "UNIT" }, { "UNITÀ", "UNIT" },
        };

        public static readonly string[] Known =
        {
            "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "PRODUCT", "MEDIAN",
            "IF", "IFERROR", "AND", "OR", "NOT", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "ABS", "SQRT", "POWER", "MOD", "PI",
            "LEN", "UPPER", "LOWER", "TRIM", "CONCAT", "CONCATENATE", "LEFT", "RIGHT", "MID", "TEXT", "VALUE",
            "TODAY", "NOW", "YEAR", "MONTH", "DAY", "DATE", "SUMIF", "COUNTIF", "AVERAGEIF", "VLOOKUP", "AI", "CONVERT", "UNIT"
        };

        public static string Canonical(string name)
        {
            string c;
            return Alias.TryGetValue(name, out c) ? c : name;
        }

        public static string OdfName(string canonical)
        {
            return canonical == "CONCAT" ? "COM.MICROSOFT.CONCAT" : canonical;
        }

        public static string ExcelName(string canonical)
        {
            return canonical == "CONCAT" ? "_xlfn.CONCAT" : canonical;
        }

        static void Need(List<Node> a, int min, int max)
        {
            if (a.Count < min || a.Count > max) throw new CalcError("#N/A");
        }

        static double N(Node n, Ctx c) { return Formula.ToNum(Formula.Eval(n, c)); }
        static string S(Node n, Ctx c) { return Formula.ToStr(Formula.Eval(n, c)); }

        // Numeri per SUM, AVERAGE...: nei riferimenti il testo si salta, negli argomenti scritti si converte
        static List<double> Numbers(List<Node> args, Ctx c)
        {
            return Quantities(args, c).Select(v => Formula.ToNum(v)).ToList();
        }

        // Come Numbers, ma con le unità di misura: double o Qty
        static List<object> Quantities(List<Node> args, Ctx c)
        {
            var list = new List<object>();
            foreach (var a in args)
            {
                if (Formula.IsRange(a))
                {
                    foreach (var v in Formula.Values(new List<Node> { a }, c, true))
                        if (Units.IsNumber(v)) list.Add(v);
                }
                else list.Add(Units.ToQty(Formula.Eval(a, c)));
            }
            return list;
        }

        static object Sum(List<object> n)
        {
            object total = 0.0;
            foreach (var v in n) total = Units.Add(total, v, 1);
            return total;
        }

        static object Extreme(List<object> n, int sign)
        {
            if (n.Count == 0) return 0.0;
            var best = n[0];
            foreach (var v in n.Skip(1)) if (Units.Compare(v, best) * sign > 0) best = v;
            return best;
        }

        public static object Run(string name, List<Node> a, Ctx c)
        {
            switch (name)
            {
                case "SUM": return Sum(Quantities(a, c));
                case "AVERAGE":
                    {
                        var n = Quantities(a, c);
                        if (n.Count == 0) throw new CalcError("#DIV/0!");
                        return Units.Mul(Sum(n), (double)n.Count, true);
                    }
                case "MIN": return Extreme(Quantities(a, c), -1);
                case "MAX": return Extreme(Quantities(a, c), 1);
                case "PRODUCT": { object p = 1.0; foreach (var v in Quantities(a, c)) p = Units.Mul(p, v, false); return p; }
                case "MEDIAN":
                    {
                        var n = Quantities(a, c);
                        n.Sort(Units.Compare);
                        if (n.Count == 0) throw new CalcError("#NUM!");
                        return n.Count % 2 == 1 ? n[n.Count / 2] : Units.Mul(Units.Add(n[n.Count / 2 - 1], n[n.Count / 2], 1), 2.0, true);
                    }
                case "COUNT": return (double)Formula.Values(a, c, true, true).Count(Units.IsNumber);
                case "COUNTA": return (double)Formula.Values(a, c, true, true).Count(v => v != null && !(v is string && ((string)v).Length == 0));
                case "COUNTBLANK":
                    {
                        Need(a, 1, 1);
                        var g = Formula.RangeOf(a[0], c);
                        long filled = Formula.Values(a, c, true, true).Count(v => !(v is string && ((string)v).Length == 0));
                        return (double)((long)g.Rows * g.Cols - filled);
                    }

                case "IF":
                    {
                        Need(a, 2, 3);
                        bool t = Formula.ToBool(Formula.Eval(a[0], c));
                        if (t) return Formula.Eval(a[1], c);
                        return a.Count > 2 ? Formula.Eval(a[2], c) : (object)false;
                    }
                case "IFERROR":
                    {
                        Need(a, 2, 2);
                        try { return Formula.Eval(a[0], c); }
                        catch (CalcError e)
                        {
                            if (e.Code == Sheet.Pending || e.Code == "#CIRC!") throw;
                            return Formula.Eval(a[1], c);
                        }
                    }
                case "AND": return Formula.Values(a, c, true).All(v => Formula.ToBool(v));
                case "OR": return Formula.Values(a, c, true).Any(v => Formula.ToBool(v));
                case "NOT": Need(a, 1, 1); return !Formula.ToBool(Formula.Eval(a[0], c));

                case "ROUND": case "ROUNDUP": case "ROUNDDOWN":
                    {
                        Need(a, 1, 2);
                        var q = Units.ToQty(Formula.Eval(a[0], c));
                        int d = a.Count > 1 ? (int)N(a[1], c) : 0;
                        double m = Math.Pow(10, d);
                        if (name == "ROUND") return Units.Map(q, v => Math.Round(v * m, MidpointRounding.AwayFromZero) / m);
                        if (name == "ROUNDUP") return Units.Map(q, v => Math.Sign(v) * Math.Ceiling(Math.Abs(v) * m - 1e-9) / m);
                        return Units.Map(q, v => Math.Sign(v) * Math.Floor(Math.Abs(v) * m + 1e-9) / m);
                    }
                case "INT": Need(a, 1, 1); return Units.Map(Formula.Eval(a[0], c), Math.Floor);
                case "ABS": Need(a, 1, 1); return Units.Map(Formula.Eval(a[0], c), Math.Abs);
                case "SQRT":
                    {
                        Need(a, 1, 1);
                        var q = Units.ToQty(Formula.Eval(a[0], c));
                        if (Formula.ToNum(q) < 0) throw new CalcError("#NUM!");
                        return Units.Pow(q, 0.5);
                    }
                case "POWER": Need(a, 2, 2); return Units.Pow(Formula.Eval(a[0], c), N(a[1], c));
                case "MOD":
                    {
                        Need(a, 2, 2);
                        var qx = Units.ToQty(Formula.Eval(a[0], c));
                        var qy = Units.ToQty(Formula.Eval(a[1], c));
                        object ratio = Units.Mul(qx, qy, true);   // stesse unità: un numero
                        if (ratio is Qty) { if (qy is Qty) throw new CalcError(Units.Error); ratio = ((Qty)ratio).V; }
                        double k = Math.Floor((double)ratio);
                        return Units.Add(qx, Units.Mul(qy, k, false), -1);
                    }
                case "CONVERT":
                    {
                        Need(a, 2, 3);
                        var x = Formula.Eval(a[0], c);
                        return a.Count == 3 ? Units.Convert(x, S(a[1], c), S(a[2], c)) : Units.Convert(x, null, S(a[1], c));
                    }
                case "UNIT": Need(a, 1, 1); return Units.UnitText(Formula.Eval(a[0], c));
                case "PI": return Math.PI;

                case "LEN": Need(a, 1, 1); return (double)S(a[0], c).Length;
                case "UPPER": Need(a, 1, 1); return S(a[0], c).ToUpper(CultureInfo.CurrentCulture);
                case "LOWER": Need(a, 1, 1); return S(a[0], c).ToLower(CultureInfo.CurrentCulture);
                case "TRIM": Need(a, 1, 1); return Regex.Replace(S(a[0], c).Trim(), " {2,}", " ");
                case "CONCAT": case "CONCATENATE":
                    {
                        var sb = new StringBuilder();
                        foreach (var v in Formula.Values(a, c, true)) sb.Append(Formula.ToStr(v));
                        return sb.ToString();
                    }
                case "LEFT": case "RIGHT":
                    {
                        Need(a, 1, 2);
                        string s = S(a[0], c);
                        int n = a.Count > 1 ? (int)N(a[1], c) : 1;
                        if (n < 0) throw new CalcError("#VALUE!");
                        n = Math.Min(n, s.Length);
                        return name == "LEFT" ? s.Substring(0, n) : s.Substring(s.Length - n);
                    }
                case "MID":
                    {
                        Need(a, 3, 3);
                        string s = S(a[0], c);
                        int start = (int)N(a[1], c) - 1, n = (int)N(a[2], c);
                        if (start < 0 || n < 0) throw new CalcError("#VALUE!");
                        if (start >= s.Length) return "";
                        return s.Substring(start, Math.Min(n, s.Length - start));
                    }
                case "TEXT": Need(a, 2, 2); { var q = Units.ToQty(Formula.Eval(a[0], c)); return Num.Format(q, S(a[1], c)); }
                case "VALUE":
                    {
                        Need(a, 1, 1);
                        var v = Formula.Eval(a[0], c);
                        if (v is double) return v;
                        if (v is Qty) return ((Qty)v).V;   // =VALORE("12 kg") = 12: toglie l'unità
                        double d;
                        string s = Formula.ToStr(v);
                        var q = Units.ParseQty(s);
                        if (q != null) return q.V;
                        if (Num.TryParse(s, out d)) return d;
                        DateTime dt;
                        if (DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt)) return dt.ToOADate();
                        throw new CalcError("#VALUE!");
                    }

                case "TODAY": return DateTime.Today.ToOADate();
                case "NOW": return DateTime.Now.ToOADate();
                case "YEAR": case "MONTH": case "DAY":
                    {
                        Need(a, 1, 1);
                        DateTime d;
                        try { d = DateTime.FromOADate(N(a[0], c)); }
                        catch (ArgumentException) { throw new CalcError("#NUM!"); }
                        return (double)(name == "YEAR" ? d.Year : name == "MONTH" ? d.Month : d.Day);
                    }
                case "DATE":
                    {
                        Need(a, 3, 3);
                        try { return new DateTime((int)N(a[0], c), 1, 1).AddMonths((int)N(a[1], c) - 1).AddDays((int)N(a[2], c) - 1).ToOADate(); }
                        catch (ArgumentException) { throw new CalcError("#NUM!"); }
                    }

                case "SUMIF": case "AVERAGEIF":
                    {
                        Need(a, 2, 3);
                        var g = Formula.RangeOf(a[0], c);
                        var crit = Formula.Eval(a[1], c);
                        var sum = a.Count > 2 ? Formula.RangeOf(a[2], c) : g;
                        object total = 0.0;
                        int n = 0;
                        var s = Formula.SheetOf(a[0], c);
                        var ss = a.Count > 2 ? Formula.SheetOf(a[2], c) : s;
                        foreach (var p in Cells(g, s))
                        {
                            if (!Matches(Formula.CellValue(s, p.Key, p.Value), crit)) continue;
                            var v = Formula.CellValue(ss, sum.R1 + p.Key - g.R1, sum.C1 + p.Value - g.C1);
                            if (Units.IsNumber(v)) { total = Units.Add(total, v, 1); n++; }
                        }
                        if (name == "SUMIF") return total;
                        if (n == 0) throw new CalcError("#DIV/0!");
                        return Units.Mul(total, (double)n, true);
                    }
                case "COUNTIF":
                    {
                        Need(a, 2, 2);
                        var g = Formula.RangeOf(a[0], c);
                        var crit = Formula.Eval(a[1], c);
                        var s = Formula.SheetOf(a[0], c);
                        return (double)Cells(g, s).Count(p => Matches(Formula.CellValue(s, p.Key, p.Value), crit));
                    }
                case "VLOOKUP":
                    {
                        Need(a, 3, 4);
                        var what = Formula.Eval(a[0], c);
                        var g = Formula.RangeOf(a[1], c);
                        int col = (int)N(a[2], c) - 1;
                        bool approx = a.Count < 4 || Formula.ToBool(Formula.Eval(a[3], c));
                        if (col < 0 || col >= g.Cols) throw new CalcError("#REF!");
                        var s = Formula.SheetOf(a[1], c);
                        int found = -1;
                        for (int r = g.R1; r <= g.R2; r++)
                        {
                            var v = s.Value(r, g.C1);
                            if (v is ErrorValue) continue;
                            int cmp = Formula.Compare(v, what);
                            if (cmp == 0 && (v != null || what == null)) { found = r; if (!approx) break; }
                            else if (approx && cmp < 0 && v != null) found = r;
                            else if (approx && cmp > 0) break;
                        }
                        if (found < 0) throw new CalcError("#N/A");
                        return Formula.CellValue(s, found, g.C1 + col);
                    }

                case "AI": return Ai(a, c);
            }
            throw new CalcError("#NAME?");
        }

        // Celle di un intervallo (riga, colonna): limitate alla parte usata del foglio
        static IEnumerable<KeyValuePair<int, int>> Cells(Range g, Sheet s)
        {
            int r2 = Math.Min(g.R2, Math.Max(0, s.UsedRows - 1)), c2 = Math.Min(g.C2, Math.Max(0, s.UsedCols - 1));
            for (int r = g.R1; r <= r2; r++)
                for (int cc = g.C1; cc <= c2; cc++)
                    yield return new KeyValuePair<int, int>(r, cc);
        }

        // Criteri di COUNTIF/SUMIF: 5, ">10", "<>0", "Rossi", "R*"
        static bool Matches(object v, object crit)
        {
            if (v is ErrorValue) return false;
            if (!(crit is string)) return Formula.Compare(v ?? (Units.IsNumber(crit) ? (object)null : ""), crit) == 0 && v != null;
            string s = (string)crit, op = "=";
            foreach (var o in new[] { "<=", ">=", "<>", "<", ">", "=" })
                if (s.StartsWith(o)) { op = o; s = s.Substring(o.Length); break; }
            double d;
            object target = Num.TryParse(s, out d) ? (object)d : (object)Units.ParseQty(s) ?? s;
            if (target is string && (op == "=" || op == "<>"))
            {
                string text = v == null ? "" : Formula.ToStr(v);
                string rx = "^" + Regex.Escape((string)target).Replace("\\*", ".*").Replace("\\?", ".") + "$";
                bool eq = Regex.IsMatch(text, rx, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                return op == "=" ? eq : !eq;
            }
            if (v == null) return op == "<>";
            if (Units.IsNumber(target) != Units.IsNumber(v)) return op == "<>";
            int cmp;
            try { cmp = Formula.Compare(v, target); }
            catch (CalcError) { return op == "<>"; }   // unità diverse: non corrisponde
            switch (op)
            {
                case "=": return cmp == 0;
                case "<>": return cmp != 0;
                case "<": return cmp < 0;
                case ">": return cmp > 0;
                case "<=": return cmp <= 0;
                default: return cmp >= 0;
            }
        }

        // =AI("istruzione"; A2; ...): la risposta la prepara MainForm in background; finché non c'è la cella mostra "…"
        static object Ai(List<Node> a, Ctx c)
        {
            if (a.Count < 1) throw new CalcError("#N/A");
            var s = Formula.SheetOf(c);
            if (s.Ai == null) throw new CalcError("#NAME?");
            string prompt = S(a[0], c).Trim();
            if (prompt.Length == 0) return "";
            var input = new StringBuilder();
            for (int i = 1; i < a.Count; i++)
            {
                if (Formula.IsRange(a[i]))
                {
                    var g = Formula.RangeOf(a[i], c);
                    var on = Formula.SheetOf(a[i], c);
                    for (int r = g.R1; r <= g.R2 && r <= g.R1 + 200; r++)
                    {
                        var row = new List<string>();
                        for (int cc = g.C1; cc <= g.C2 && cc <= g.C1 + 30; cc++) row.Add(Formula.ToStr(Formula.CellValue(on, r, cc)));
                        input.AppendLine(string.Join(" | ", row.ToArray()));
                    }
                }
                else input.AppendLine(Formula.ToStr(Formula.Eval(a[i], c)));
            }
            var v = s.Ai(Formula.RowOf(c), Formula.ColOf(c), prompt, input.ToString().TrimEnd());
            if (v == null) throw new CalcError(Sheet.Pending);
            var e = v as ErrorValue;
            if (e != null) throw new CalcError(e.Code);
            return v;
        }
    }
}
