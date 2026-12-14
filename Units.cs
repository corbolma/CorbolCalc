// Unità di misura dentro i numeri: "12 kg", "3,50 €/kg", "90 km/h", "€ 12". Le formule calcolano anche le unità:
// 3,50 €/kg × 12 kg = 42 €, 1 kg + 500 g = 1,5 kg, 120 km / 2 h = 60 km/h. Sommare chili ed euro dà #UNIT!.
// Un numero senza unità si adatta: 12 kg + 3 = 15 kg. Le valute non si convertono tra loro (i cambi variano).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace CorbolCalc
{
    class Atom
    {
        public string Sym;
        public double F;        // quanto vale in unità di base (kg, m, s, J...)
        public int[] Dim;       // esponenti delle dimensioni di base
        public bool Currency;
    }

    class Part
    {
        public Atom A;
        public int E;
        public Part(Atom a, int e) { A = a; E = e; }
    }

    sealed class Unit
    {
        public readonly Part[] Parts;
        public readonly int[] Dim;
        public readonly double Factor;
        public readonly string Text;
        public Unit(IEnumerable<Part> parts)
        {
            Parts = parts.Select(p => new Part(p.A, p.E)).ToArray();
            Dim = new int[Units.Dims];
            Factor = 1;
            foreach (var p in Parts)
            {
                for (int i = 0; i < Dim.Length; i++) Dim[i] += p.A.Dim[i] * p.E;
                Factor *= Math.Pow(p.A.F, p.E);
            }
            Text = Units.Describe(Parts);
        }
        public bool IsCurrency { get { return Parts.Length == 1 && Parts[0].E == 1 && Parts[0].A.Currency; } }
    }

    // Numero con la sua unità: valore di una cella o di una formula
    sealed class Qty
    {
        public readonly double V;
        public readonly Unit U;
        public Qty(double v, Unit u) { V = v; U = u; }
        public override string ToString() { return Units.Format(this, null); }
    }

    static class Units
    {
        public const string Error = "#UNIT!";
        public const int Dims = 9;
        static readonly string[] DimNames = { "M", "L", "T", "EUR", "USD", "GBP", "PZ", "B", "C" };

        static readonly Dictionary<string, Atom> exact = new Dictionary<string, Atom>();
        static readonly Dictionary<string, Atom> lower = new Dictionary<string, Atom>();
        static readonly HashSet<string> clash = new HashSet<string>();

        static Units()
        {
            A("mg", 1e-6, "M"); A("g", 1e-3, "M"); A("hg", 0.1, "M"); A("kg", 1, "M", "Kg"); A("q", 100, "M"); A("t", 1000, "M");
            A("mm", 1e-3, "L"); A("cm", 1e-2, "L"); A("dm", 0.1, "L"); A("m", 1, "L"); A("km", 1000, "L", "Km");
            A("mq", 1, "L2"); A("ha", 1e4, "L2"); A("mc", 1, "L3");
            A("ml", 1e-6, "L3", "mL"); A("cl", 1e-5, "L3", "cL"); A("dl", 1e-4, "L3", "dL"); A("l", 1e-3, "L3", "L", "lt"); A("hl", 0.1, "L3", "hL");
            A("ms", 1e-3, "T"); A("s", 1, "T", "sec"); A("min", 60, "T"); A("h", 3600, "T", "ore", "ora");
            A("gg", 86400, "T", "giorni", "giorno", "d"); A("sett", 604800, "T", "settimane", "settimana");
            A("J", 1, "M L2 T-2"); A("kJ", 1e3, "M L2 T-2"); A("cal", 4.184, "M L2 T-2"); A("kcal", 4184, "M L2 T-2");
            A("Wh", 3600, "M L2 T-2"); A("kWh", 3.6e6, "M L2 T-2"); A("MWh", 3.6e9, "M L2 T-2");
            A("W", 1, "M L2 T-3"); A("kW", 1e3, "M L2 T-3"); A("MW", 1e6, "M L2 T-3"); A("CV", 735.49875, "M L2 T-3");
            A("€", 1, "EUR", "EUR", "euro"); A("$", 1, "USD", "USD"); A("£", 1, "GBP", "GBP");
            A("pz", 1, "PZ", "pezzi", "pezzo", "pcs");
            A("B", 1, "B", "byte"); A("kB", 1e3, "B"); A("KB", 1024, "B"); A("MB", 1048576, "B"); A("GB", 1073741824, "B"); A("TB", 1099511627776, "B");
            A("°C", 1, "C");
            foreach (var c in clash) lower.Remove(c);
        }

        static void A(string sym, double f, string dims, params string[] aliases)
        {
            var d = new int[Dims];
            foreach (var p in dims.Split(' '))
            {
                var m = Regex.Match(p, @"^([A-Z]+)(-?\d+)?$");
                d[Array.IndexOf(DimNames, m.Groups[1].Value)] = m.Groups[2].Success ? int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) : 1;
            }
            var a = new Atom { Sym = sym, F = f, Dim = d, Currency = dims == "EUR" || dims == "USD" || dims == "GBP" };
            foreach (var name in new[] { sym }.Concat(aliases))
            {
                exact[name] = a;
                if (name.Length < 2) continue;
                string lo = name.ToLowerInvariant();
                Atom other;
                if (lower.TryGetValue(lo, out other) && other != a) clash.Add(lo);
                else lower[lo] = a;
            }
        }

        static Atom Lookup(string s)
        {
            Atom a;
            if (exact.TryGetValue(s, out a)) return a;
            if (s.Length >= 2 && lower.TryGetValue(s.ToLowerInvariant(), out a)) return a;
            return null;
        }

        // ---------- lettura ----------

        static readonly Dictionary<string, Unit> cache = new Dictionary<string, Unit>();
        static readonly Regex FactorRx = new Regex(@"^(.+?)(?:\^(-?\d)|([²³])|([23]))$");

        // "€/kg", "km/h", "m²", "m^2", "kg·m/s²". null se non è un'unità conosciuta.
        public static Unit ParseUnit(string s)
        {
            if (s == null) return null;
            s = s.Trim();
            if (s.Length == 0 || s.Length > 30) return null;
            Unit u;
            lock (cache)
                if (cache.TryGetValue(s, out u)) return u;
            u = DoParseUnit(s);
            lock (cache)
            {
                if (cache.Count > 5000) cache.Clear();
                cache[s] = u;
            }
            return u;
        }

        static Unit DoParseUnit(string s)
        {
            s = s.Replace('*', '·').Replace('×', '·').Replace('⋅', '·');
            var parts = s.Split('/');
            var list = new List<Part>();
            for (int i = 0; i < parts.Length; i++)
            {
                var factors = parts[i].Split('·');
                foreach (var raw in factors)
                {
                    string f = raw.Trim();
                    if (f.Length == 0) return null;
                    if (i == 0 && f == "1" && factors.Length == 1 && parts.Length > 1) continue;   // "1/s"
                    int e = 1;
                    var a = Lookup(f);
                    if (a == null)
                    {
                        var m = FactorRx.Match(f);
                        if (!m.Success || (a = Lookup(m.Groups[1].Value)) == null) return null;
                        e = m.Groups[2].Success ? int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture)
                          : m.Groups[3].Success ? (m.Groups[3].Value == "²" ? 2 : 3)
                          : int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture);
                        if (e == 0) return null;
                    }
                    if (i > 0) e = -e;
                    var same = list.FirstOrDefault(p => p.A == a);
                    if (same != null) same.E += e; else list.Add(new Part(a, e));
                }
            }
            list.RemoveAll(p => p.E == 0);
            return list.Count == 0 ? null : new Unit(list);
        }

        static readonly Regex SuffixRx = new Regex(@"^\s*([+-]?(?:\d[\d.,]*|[.,]\d+)(?:[eE][+-]?\d+)?)\s*([^\d\s.,+\-].*?)\s*$");
        static readonly Regex PrefixRx = new Regex(@"^\s*([+-]?)\s*([€$£])\s*(\d[\d.,]*|[.,]\d+)\s*$");

        // Testo di una cella con un'unità: "12 kg", "3,50 €/kg", "€ 12". null se non c'è un'unità conosciuta.
        public static Qty ParseQty(string s)
        {
            if (string.IsNullOrEmpty(s) || s.Length > 60) return null;
            double d;
            var m = SuffixRx.Match(s);
            if (m.Success)
            {
                var u = ParseUnit(m.Groups[2].Value);
                if (u != null && Num.TryParse(m.Groups[1].Value, out d)) return new Qty(d, u);
                return null;
            }
            m = PrefixRx.Match(s);
            if (m.Success && Num.TryParse(m.Groups[1].Value + m.Groups[3].Value, out d)) return new Qty(d, ParseUnit(m.Groups[2].Value));
            return null;
        }

        // ---------- scrittura ----------

        internal static string Describe(Part[] parts)
        {
            var num = parts.Where(p => p.E > 0).Select(p => p.A.Sym + Exp(p.E)).ToArray();
            var den = parts.Where(p => p.E < 0).Select(p => p.A.Sym + Exp(-p.E)).ToArray();
            string s = num.Length > 0 ? string.Join("·", num) : "1";
            if (den.Length > 0) s += "/" + string.Join("·", den);
            return s;
        }

        static string Exp(int e) { return e == 1 ? "" : e == 2 ? "²" : e == 3 ? "³" : "^" + e.ToString(CultureInfo.InvariantCulture); }

        public static string Format(Qty q, string fmt)
        {
            string num;
            bool general = string.IsNullOrEmpty(fmt) || fmt == "General" || fmt == "@";
            if (!general) num = Num.Format(q.V, fmt);
            else if (q.U.IsCurrency) num = q.V.ToString("0.00", CultureInfo.CurrentCulture);
            else num = Num.Format(q.V, null);
            if (!general && fmt.Contains(q.U.Text)) return num;   // il formato scrive già l'unità ("#,##0.00 €")
            return num + " " + q.U.Text;
        }

        // ---------- calcoli ----------

        public static bool IsNumber(object v) { return v is double || v is Qty; }

        static double Val(object v) { var q = v as Qty; return q != null ? q.V : (double)v; }
        static IEnumerable<Part> PartsOf(object v) { var q = v as Qty; return q != null ? q.U.Parts : Enumerable.Empty<Part>(); }

        // Valore per i calcoli: un numero (double) o una quantità; il testo si legge con l'eventuale unità
        public static object ToQty(object v)
        {
            if (v is Qty) return v;
            var s = v as string;
            if (s != null)
            {
                var q = ParseQty(s);
                if (q != null) return q;
            }
            return Formula.ToNum(v);
        }

        public static object Add(object x, object y, int sign)
        {
            x = ToQty(x); y = ToQty(y);
            Qty qx = x as Qty, qy = y as Qty;
            if (qx == null && qy == null) return Formula.Check((double)x + sign * (double)y);
            if (qy == null) return new Qty(Formula.Check(qx.V + sign * (double)y), qx.U);
            if (qx == null) return new Qty(Formula.Check((double)x + sign * qy.V), qy.U);
            return new Qty(Formula.Check(qx.V + sign * In(qy, qx.U)), qx.U);
        }

        // Valore di q nell'unità u (che deve avere le stesse dimensioni)
        static double In(Qty q, Unit u)
        {
            if (!q.U.Dim.SequenceEqual(u.Dim)) throw new CalcError(Error);
            return q.U == u || q.U.Text == u.Text ? q.V : q.V * q.U.Factor / u.Factor;
        }

        public static object Mul(object x, object y, bool divide)
        {
            x = ToQty(x); y = ToQty(y);
            double a = Val(x), b = Val(y);
            if (divide && b == 0) throw new CalcError("#DIV/0!");
            double v = divide ? a / b : a * b;
            var list = PartsOf(x).Select(p => new Part(p.A, p.E)).ToList();
            foreach (var p in PartsOf(y)) Merge(list, p.A, divide ? -p.E : p.E, ref v);
            return Make(v, list);
        }

        static void Merge(List<Part> list, Atom a, int e, ref double v)
        {
            var same = list.FirstOrDefault(p => p.A == a);
            if (same == null)
            {
                // stessa grandezza con un'altra unità (g e kg): si converte in quella che c'è già
                same = list.FirstOrDefault(p => p.A.Dim.SequenceEqual(a.Dim));
                if (same != null) v *= Math.Pow(a.F / same.A.F, e);
            }
            if (same != null) same.E += e; else list.Add(new Part(a, e));
        }

        static readonly string[,] Compose = { { "W", "Wh" }, { "kW", "kWh" }, { "MW", "MWh" } };

        static object Make(double v, List<Part> list)
        {
            list.RemoveAll(p => p.E == 0);
            // kW·h = kWh
            var hour = list.FirstOrDefault(p => p.A.Sym == "h" && p.E == 1);
            for (int i = 0; hour != null && i < Compose.GetLength(0); i++)
            {
                var w = list.FirstOrDefault(p => p.A.Sym == Compose[i, 0] && p.E == 1);
                if (w == null) continue;
                list.Remove(hour); w.A = exact[Compose[i, 1]];
                break;
            }
            // unità che insieme si annullano (kWh con kW·h, l con m³): restano numeri
            if (list.Count > 1 && list.Count <= 10)
            {
                int best = 0, bestBits = 0;
                for (int mask = 1; mask < (1 << list.Count); mask++)
                {
                    var d = new int[Dims];
                    int bits = 0;
                    for (int i = 0; i < list.Count; i++)
                        if ((mask & (1 << i)) != 0) { bits++; for (int k = 0; k < Dims; k++) d[k] += list[i].A.Dim[k] * list[i].E; }
                    if (bits > bestBits && d.All(x => x == 0)) { best = mask; bestBits = bits; }
                }
                if (best != 0)
                {
                    var keep = new List<Part>();
                    for (int i = 0; i < list.Count; i++)
                        if ((best & (1 << i)) != 0) v *= Math.Pow(list[i].A.F, list[i].E); else keep.Add(list[i]);
                    list = keep;
                }
            }
            else if (list.Count == 1 && list[0].A.Dim.All(x => x == 0)) { v *= Math.Pow(list[0].A.F, list[0].E); list.Clear(); }
            Formula.Check(v);
            if (list.Count == 0) return v;
            return new Qty(v, new Unit(list));
        }

        public static object Pow(object x, double n)
        {
            x = ToQty(x);
            var q = x as Qty;
            if (q == null) return Formula.Check(Math.Pow((double)x, n));
            double en = 0;
            var list = new List<Part>();
            foreach (var p in q.U.Parts)
            {
                en = p.E * n;
                if (Math.Abs(en - Math.Round(en)) > 1e-9) throw new CalcError(Error);   // √kg non esiste
                list.Add(new Part(p.A, (int)Math.Round(en)));
            }
            return Make(Formula.Check(Math.Pow(q.V, n)), list);
        }

        // Funzione sul numero che lascia l'unità com'è (arrotonda, valore assoluto, cambio di segno...)
        public static object Map(object x, Func<double, double> f)
        {
            x = ToQty(x);
            var q = x as Qty;
            return q == null ? (object)Formula.Check(f((double)x)) : new Qty(Formula.Check(f(q.V)), q.U);
        }

        // Confronto: kg con g si convertono; kg con € dà #UNIT!; un numero senza unità si confronta col valore così com'è
        public static int Compare(object a, object b)
        {
            Qty qa = a as Qty, qb = b as Qty;
            if (qa != null && qb != null) return qa.V.CompareTo(In(qb, qa.U));
            return Val(a).CompareTo(Val(b));
        }

        // Per ordinare: valore in unità di base, senza errori
        public static double SortValue(object v) { var q = v as Qty; return q != null ? q.V * q.U.Factor : (double)v; }

        // =CONVERTI(A1; "g") oppure =CONVERTI(12; "kg"; "g") come in Excel
        public static object Convert(object x, string from, string to)
        {
            var ut = ParseUnit(to);
            if (ut == null) throw new CalcError("#N/A");
            Qty q;
            if (from != null)
            {
                var uf = ParseUnit(from);
                if (uf == null) throw new CalcError("#N/A");
                q = new Qty(Formula.ToNum(x), uf);
                return Formula.Check(In(q, ut));
            }
            x = ToQty(x);
            q = x as Qty;
            if (q == null) return new Qty((double)x, ut);
            return new Qty(Formula.Check(In(q, ut)), ut);
        }

        public static string UnitText(object v) { var q = ToQty(v) as Qty; return q == null ? "" : q.U.Text; }

        // ---------- file ----------

        // Nei file .xlsx e .ods il numero resta un numero e l'unità va nel formato: General" kg" (Excel mostra "12 kg")
        public static string ExportFormat(string fmt, Unit u)
        {
            if (fmt != null && fmt.Contains(u.Text)) return fmt;
            if (fmt == null || fmt == "General") fmt = u.IsCurrency ? "0.00" : "General";
            return fmt + "\" " + u.Text.Replace("\"", "") + "\"";
        }

        static readonly Regex FmtUnitRx = new Regex("^(.*?)\\s*\"\\s*([^\"]+?)\\s*\"\\s*$");

        // Lettura: il formato General" kg" su un numero torna "12 kg"
        public static void FromFile(Cell cell)
        {
            if (cell.Format == null || string.IsNullOrEmpty(cell.Raw) || cell.Raw[0] == '\'') return;
            var m = FmtUnitRx.Match(cell.Format);
            if (!m.Success) return;
            var u = ParseUnit(m.Groups[2].Value);
            if (u == null) return;
            string baseFmt = m.Groups[1].Value.Trim();
            if (baseFmt.Length == 0 || Regex.IsMatch(baseFmt, "[;\\[\"]") || Num.DateFormat(baseFmt) != null) return;
            bool formula = Formula.IsFormula(cell.Raw);
            double d;
            if (!formula && !Num.TryParse(cell.Raw, out d)) return;
            if (baseFmt == "General" || baseFmt == "0.##########" || (u.IsCurrency && baseFmt == "0.00")) baseFmt = null;
            cell.Format = baseFmt;
            if (!formula) cell.Raw = cell.Raw + " " + u.Text;
        }

        // Celle per il salvataggio: dove il valore ha un'unità, il formato la scrive
        public static List<KeyValuePair<long, Cell>> SaveView(Sheet s)
        {
            var list = new List<KeyValuePair<long, Cell>>();
            foreach (var kv in s.All)
            {
                object v;
                try { v = s.Value(Sheet.KeyRow(kv.Key), Sheet.KeyCol(kv.Key)); } catch (CalcError) { v = null; }
                var q = v as Qty;
                if (q == null) { list.Add(kv); continue; }
                var x = kv.Value.Clone();
                x.Format = ExportFormat(x.Format, q.U);
                list.Add(new KeyValuePair<long, Cell>(kv.Key, x));
            }
            return list;
        }
    }
}
