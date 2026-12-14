// Documenti Word (.docx) aperti come foglio libero: paragrafi -> testi, tabelle -> tabelle, immagini -> immagini, messi sulla pagina
// dove li metterebbe Word. Il .docx è uno zip di XML e si legge a mano, come l'.xlsx.
// Word mette in fila il testo al volo: qui si rifà il conto (margini, spazi, a capo, salti pagina), quindi su documenti complessi
// qualcosa può finire un po' più su o più giù. Un testo del foglio ha un carattere solo: di un paragrafo misto resta quello che copre più testo.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace CorbolCalc
{
    class Docx
    {
        // ---------- apertura ----------

        // note: quello che non si è potuto portare (null = tutto)
        public static PageDoc Load(string path, out string note)
        {
            var data = new MemoryStream();
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) fs.CopyTo(data);   // anche se è aperto in Word
            data.Position = 0;
            ZipArchive z;
            try { z = new ZipArchive(data, ZipArchiveMode.Read); }
            catch (InvalidDataException) { throw new Exception(L.T("non è un documento Word .docx, oppure è protetto da password", "not a .docx Word document, or it is password-protected")); }
            using (z)
            {
                var d = new Docx(z);
                d.Run();
                note = d.Note();
                return d.p;
            }
        }

        readonly ZipArchive zip;
        readonly PageDoc p = new PageDoc { Numbers = false };
        readonly SortedSet<string> lost = new SortedSet<string>();

        Docx(ZipArchive z) { zip = z; }

        string Note() { return lost.Count == 0 ? null : string.Join(", ", lost.ToArray()); }

        // ---------- XML: i nomi senza lo spazio dei nomi (ce ne sono due versioni) ----------

        static XElement El(XElement e, params string[] path)
        {
            foreach (var n in path) { if (e == null) return null; e = e.Elements().FirstOrDefault(x => x.Name.LocalName == n); }
            return e;
        }
        static IEnumerable<XElement> Els(XElement e, string n) { return e == null ? Enumerable.Empty<XElement>() : e.Elements().Where(x => x.Name.LocalName == n); }
        static IEnumerable<XElement> Deep(XElement e, string n) { return e == null ? Enumerable.Empty<XElement>() : e.Descendants().Where(x => x.Name.LocalName == n); }
        static string At(XElement e, string n)
        {
            var a = e == null ? null : e.Attributes().FirstOrDefault(x => x.Name.LocalName == n);
            return a == null ? null : a.Value;
        }
        static double? Num_(string s)
        {
            double v;
            if (s == null) return null;
            var m = Regex.Match(s, @"^(-?[\d.]+)(mm|cm|in|pt|pc)?$");
            if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return null;
            // le versioni "strict" scrivono anche "2.5cm": qui tutto in ventesimi di punto
            switch (m.Groups[2].Value) { case "mm": return v * 1440 / 25.4; case "cm": return v * 1440 / 2.54; case "in": return v * 1440; case "pt": return v * 20; case "pc": return v * 240; }
            return v;
        }
        static double? Tw(XElement e, string n) { return Num_(At(e, n)); }                                     // ventesimi di punto
        static double Mm(double tw) { return tw * 25.4 / 1440; }
        static double EmuMm(string s) { double v; return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v / 36000 : 0; }
        static bool? On(XElement parent, string n)
        {
            var e = El(parent, n);
            if (e == null) return null;
            string v = At(e, "val");
            return v != "0" && v != "false" && v != "off" && v != "none";
        }
        static int Rgb(string s)
        {
            int v;
            if (s == null || s.Length != 6 || !int.TryParse(s, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v)) return 0;
            return unchecked((int)0xFF000000) | v;
        }

        // Una parte del documento (corpo, intestazione...) con i suoi collegamenti alle immagini
        class Part { public XElement Root; public Dictionary<string, string> Rels = new Dictionary<string, string>(); }

        XElement Xml(string name)
        {
            var e = zip.GetEntry(name) ?? zip.Entries.FirstOrDefault(x => x.FullName.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (e == null) return null;
            using (var st = e.Open()) return XDocument.Load(st, LoadOptions.PreserveWhitespace).Root;
        }

        Part Open(string name)
        {
            var root = Xml(name);
            if (root == null) return null;
            var part = new Part { Root = root };
            int slash = name.LastIndexOf('/');
            string dir = name.Substring(0, slash + 1);
            foreach (var r in Els(Xml(dir + "_rels/" + name.Substring(slash + 1) + ".rels"), "Relationship"))
            {
                string t = At(r, "Target") ?? "", id = At(r, "Id");
                if (id == null || At(r, "TargetMode") == "External") continue;
                if (t.StartsWith("/")) t = t.Substring(1);
                else
                {
                    t = dir + t;
                    while (t.Contains("../")) { string u = Regex.Replace(t, @"[^/]+/\.\./", ""); if (u == t) break; t = u; }
                }
                part.Rels[id] = t;
            }
            return part;
        }

        byte[] Bytes(Part part, string id)
        {
            string name;
            if (id == null || !part.Rels.TryGetValue(id, out name)) return null;
            var e = zip.GetEntry(name);
            if (e == null) return null;
            using (var st = e.Open())
            using (var ms = new MemoryStream()) { st.CopyTo(ms); return ms.ToArray(); }
        }

        // ---------- stili ----------

        class Look     // carattere
        {
            public string Font;
            public double Size = 10;
            public bool Bold, Italic, Caps, Hidden;
            public int Color;
            public Look Clone() { return (Look)MemberwiseClone(); }
            public string Key { get { return Font + "|" + Size.ToString(CultureInfo.InvariantCulture) + "|" + Bold + Italic + Color; } }
        }

        class Form     // paragrafo
        {
            public string Jc = "left", LineRule = "auto", NumId;
            public double Before, After, Line = 240, Left, Right, First;      // ventesimi di punto
            public int Level, Fill;
            public bool KeepNext, PageBreak, Contextual, Border, Heading;
            public string Style;
        }

        readonly Dictionary<string, XElement> styles = new Dictionary<string, XElement>();
        XElement defaults;
        string defaultPara, minorFont, majorFont;

        void LoadStyles()
        {
            var root = Xml("word/styles.xml");
            defaults = El(root, "docDefaults");
            foreach (var s in Els(root, "style"))
            {
                string id = At(s, "styleId");
                if (id == null) continue;
                styles[id] = s;
                string def = At(s, "default");
                if (At(s, "type") == "paragraph" && (def == "1" || def == "true")) defaultPara = id;
            }
            var theme = zip.Entries.FirstOrDefault(x => Regex.IsMatch(x.FullName, @"^word/theme/theme\d*\.xml$"));
            var fonts = theme == null ? null : Deep(Xml(theme.FullName), "fontScheme").FirstOrDefault();
            minorFont = At(El(fonts, "minorFont", "latin"), "typeface");
            majorFont = At(El(fonts, "majorFont", "latin"), "typeface");
        }

        // Dal più generale al più specifico
        List<XElement> Chain(string id)
        {
            var l = new List<XElement>();
            XElement s;
            while (id != null && styles.TryGetValue(id, out s) && !l.Contains(s)) { l.Insert(0, s); id = At(El(s, "basedOn"), "val"); }
            return l;
        }

        void Apply(Look k, XElement rPr)
        {
            if (rPr == null) return;
            var f = El(rPr, "rFonts");
            if (f != null)
            {
                string th = At(f, "asciiTheme") ?? At(f, "hAnsiTheme");
                string n = th != null ? (th.StartsWith("major") ? majorFont : minorFont) : At(f, "ascii") ?? At(f, "hAnsi");
                if (!string.IsNullOrEmpty(n)) k.Font = n;
            }
            double? sz = Num_(At(El(rPr, "sz"), "val"));
            if (sz != null) k.Size = Math.Max(1, sz.Value / 2);
            k.Bold = On(rPr, "b") ?? k.Bold;
            k.Italic = On(rPr, "i") ?? k.Italic;
            k.Caps = On(rPr, "caps") ?? k.Caps;
            k.Hidden = On(rPr, "vanish") ?? k.Hidden;
            string c = At(El(rPr, "color"), "val");
            if (c != null) { k.Color = Rgb(c); if ((k.Color & 0xFFFFFF) == 0) k.Color = 0; }
        }

        void Apply(Form f, XElement pPr)
        {
            if (pPr == null) return;
            f.Jc = At(El(pPr, "jc"), "val") ?? f.Jc;
            var sp = El(pPr, "spacing");
            if (sp != null)
            {
                f.Before = Tw(sp, "before") ?? f.Before;
                f.After = Tw(sp, "after") ?? f.After;
                string auto1 = At(sp, "beforeAutospacing"), auto2 = At(sp, "afterAutospacing");
                if (auto1 == "1" || auto1 == "true") f.Before = 280;
                if (auto2 == "1" || auto2 == "true") f.After = 280;
                f.Line = Tw(sp, "line") ?? f.Line;
                f.LineRule = At(sp, "lineRule") ?? f.LineRule;
            }
            var ind = El(pPr, "ind");
            if (ind != null)
            {
                f.Left = Tw(ind, "left") ?? Tw(ind, "start") ?? f.Left;
                f.Right = Tw(ind, "right") ?? Tw(ind, "end") ?? f.Right;
                double? h = Tw(ind, "hanging"), fl = Tw(ind, "firstLine");
                if (h != null) f.First = -h.Value; else if (fl != null) f.First = fl.Value;
            }
            var num = El(pPr, "numPr");
            if (num != null)
            {
                f.NumId = At(El(num, "numId"), "val") ?? f.NumId;
                f.Level = (int)(Num_(At(El(num, "ilvl"), "val")) ?? f.Level);
            }
            f.KeepNext = On(pPr, "keepNext") ?? f.KeepNext;
            f.PageBreak = On(pPr, "pageBreakBefore") ?? f.PageBreak;
            f.Contextual = On(pPr, "contextualSpacing") ?? f.Contextual;
            if (El(pPr, "outlineLvl") != null) f.Heading = true;
            var shd = El(pPr, "shd");
            if (shd != null) f.Fill = FillOf(shd);
            var b = El(pPr, "pBdr");
            if (b != null) f.Border = new[] { "top", "left", "bottom", "right" }.All(x => Weight(El(b, x)) > 0);
        }

        static int FillOf(XElement shd)
        {
            int c = Rgb(At(shd, "fill"));
            return (c & 0xFFFFFF) == 0xFFFFFF ? 0 : c;
        }

        static int Weight(XElement b)
        {
            string v = At(b, "val");
            if (b == null || v == null || v == "nil" || v == "none") return 0;
            return (Num_(At(b, "sz")) ?? 4) >= 12 ? 2 : 1;
        }

        // Formato del paragrafo e del suo carattere, prima di quello dei singoli pezzi di testo
        void FormOf(XElement para, string tableStyle, out Form f, out Look k)
        {
            f = new Form(); k = new Look();
            Apply(f, El(defaults, "pPrDefault", "pPr"));
            Apply(k, El(defaults, "rPrDefault", "rPr"));
            foreach (var s in Chain(tableStyle)) { Apply(f, El(s, "pPr")); Apply(k, El(s, "rPr")); }
            var pPr = El(para, "pPr");
            f.Style = At(El(pPr, "pStyle"), "val") ?? defaultPara;
            foreach (var s in Chain(f.Style))
            {
                Apply(f, El(s, "pPr"));
                Apply(k, El(s, "rPr"));
            }
            // elenco: i rientri del livello valgono se il paragrafo non ne ha di suoi
            var lvl = LevelOf(NumIdOf(pPr) ?? f.NumId, (int)(Num_(At(El(pPr, "numPr", "ilvl"), "val")) ?? f.Level));
            if (lvl != null) Apply(f, new XElement("pPr", El(lvl, "pPr", "ind")));
            Apply(f, pPr);
        }

        static string NumIdOf(XElement pPr) { return At(El(pPr, "numPr", "numId"), "val"); }

        // ---------- elenchi puntati e numerati ----------

        readonly Dictionary<string, XElement> nums = new Dictionary<string, XElement>(), abstracts = new Dictionary<string, XElement>();
        readonly Dictionary<string, int[]> counters = new Dictionary<string, int[]>();

        void LoadNumbering()
        {
            var root = Xml("word/numbering.xml");
            foreach (var a in Els(root, "abstractNum")) abstracts[At(a, "abstractNumId") ?? ""] = a;
            foreach (var n in Els(root, "num")) nums[At(n, "numId") ?? ""] = n;
        }

        XElement LevelOf(string numId, int level)
        {
            XElement n, a;
            if (numId == null || numId == "0" || !nums.TryGetValue(numId, out n)) return null;
            string lv = level.ToString(CultureInfo.InvariantCulture);
            var over = El(Els(n, "lvlOverride").FirstOrDefault(x => At(x, "ilvl") == lv), "lvl");
            if (over != null) return over;
            if (!abstracts.TryGetValue(At(El(n, "abstractNumId"), "val") ?? "", out a)) return null;
            // abstractNum che rimanda a uno stile di elenco
            string link = At(El(a, "numStyleLink"), "val");
            if (link != null) a = abstracts.Values.FirstOrDefault(x => At(El(x, "styleLink"), "val") == link) ?? a;
            return Els(a, "lvl").FirstOrDefault(x => At(x, "ilvl") == lv);
        }

        static string NumText(int n, string fmt)
        {
            switch (fmt)
            {
                case "lowerLetter": case "upperLetter":
                    string s = n < 1 ? "" : Sheet.ColName(n - 1);
                    return fmt == "lowerLetter" ? s.ToLowerInvariant() : s;
                case "lowerRoman": case "upperRoman":
                    var sb = new StringBuilder();
                    int[] v = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
                    string[] t = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
                    for (int i = 0; i < v.Length; i++) while (n >= v[i]) { sb.Append(t[i]); n -= v[i]; }
                    return fmt == "lowerRoman" ? sb.ToString().ToLowerInvariant() : sb.ToString();
                case "decimalZero": return n.ToString("00", CultureInfo.InvariantCulture);
                case "none": return "";
                default: return n.ToString(CultureInfo.InvariantCulture);
            }
        }

        // "1.2)", "•"... e avanza il conteggio
        string Marker(Form f)
        {
            var lvl = LevelOf(f.NumId, f.Level);
            if (lvl == null) return "";
            string fmt = At(El(lvl, "numFmt"), "val"), text = At(El(lvl, "lvlText"), "val") ?? "";
            if (fmt == "bullet") return f.Level % 2 == 0 ? "•" : "–";
            string list = At(El(nums[f.NumId], "abstractNumId"), "val") ?? f.NumId;
            if (Els(nums[f.NumId], "lvlOverride").Any()) list += "/" + f.NumId;      // ricomincia da capo
            int[] c;
            if (!counters.TryGetValue(list, out c)) counters[list] = c = Enumerable.Repeat(int.MinValue, 10).ToArray();
            int lv = Math.Max(0, Math.Min(8, f.Level));
            for (int i = 0; i <= lv; i++)
                if (c[i] == int.MinValue) c[i] = (int)(Num_(At(El(LevelOf(f.NumId, i), "start"), "val")) ?? 1) - (i == lv ? 1 : 0);
            c[lv]++;
            for (int i = lv + 1; i < 10; i++) c[i] = int.MinValue;
            return Regex.Replace(text, @"%(\d)", m =>
            {
                int i = m.Groups[1].Value[0] - '1';
                return i < 0 || i > 8 || c[i] == int.MinValue ? "" : NumText(c[i], At(El(LevelOf(f.NumId, i), "numFmt"), "val"));
            });
        }

        // ---------- contenuto di un paragrafo ----------

        class Bit
        {
            public string Text;
            public Look Look;
            public bool Page;           // salto pagina
            public XElement Drawing;    // immagine o casella di testo
        }

        // I campi di Word ({ PAGE }, { DATE }...): di quasi tutti resta il risultato
        class Field { public string Code = ""; public bool Result, Replaced; }

        List<Bit> BitsOf(XElement para, Look look)
        {
            var bits = new List<Bit>();
            Walk(para, look, bits, new Stack<Field>());
            return bits;
        }

        static string PageField(string code)
        {
            code = (code ?? "").Trim().ToUpperInvariant();
            return Regex.IsMatch(code, @"^PAGE\b") ? "{pagina}" : Regex.IsMatch(code, @"^(NUMPAGES|SECTIONPAGES)\b") ? "{pagine}" : null;
        }

        void Walk(XElement parent, Look look, List<Bit> bits, Stack<Field> fields)
        {
            foreach (var e in parent.Elements())
                switch (e.Name.LocalName)
                {
                    case "r": RunBits(e, look, bits, fields); break;
                    case "hyperlink": case "ins": case "moveTo": case "smartTag": case "customXml": case "sdt": case "sdtContent": case "dir": case "bdo":
                        Walk(e, look, bits, fields); break;
                    case "fldSimple":
                        string pf = PageField(At(e, "instr"));
                        if (pf != null) bits.Add(new Bit { Text = pf, Look = look }); else Walk(e, look, bits, fields);
                        break;
                    case "oMath": case "oMathPara":
                        string math = string.Concat(Deep(e, "t").Select(x => x.Value).ToArray());
                        if (math.Length > 0) { bits.Add(new Bit { Text = math, Look = look }); lost.Add(L.T("impaginazione delle formule matematiche", "math layout")); }
                        break;
                }
        }

        void RunBits(XElement run, Look look, List<Bit> bits, Stack<Field> fields)
        {
            var k = look.Clone();
            var rPr = El(run, "rPr");
            foreach (var s in Chain(At(El(rPr, "rStyle"), "val"))) Apply(k, El(s, "rPr"));
            Apply(k, rPr);
            Action<string> add = t =>
            {
                if (k.Hidden || fields.Any(f => !f.Result || f.Replaced)) return;
                bits.Add(new Bit { Text = k.Caps ? t.ToUpper() : t, Look = k });
            };
            foreach (var e in run.Elements())
                switch (e.Name.LocalName)
                {
                    case "t": add(e.Value.Replace("\n", " ").Replace("\r", "")); break;
                    case "tab": case "ptab": add("    "); break;
                    case "noBreakHyphen": add("-"); break;
                    case "cr": add("\n"); break;
                    case "br":
                        if (At(e, "type") == "page") bits.Add(new Bit { Page = true }); else add("\n");
                        break;
                    case "sym":
                        string ch = (At(e, "char") ?? "").ToUpperInvariant();
                        add(ch == "F0FC" ? "✓" : ch == "F0FE" || ch == "F0FD" ? "☒" : ch == "F0A8" || ch == "F06F" ? "☐" : ch == "F0E0" ? "→" : "•");
                        break;
                    case "fldChar":
                        string type = At(e, "fldCharType");
                        if (type == "begin") fields.Push(new Field());
                        else if (fields.Count > 0 && type == "separate") fields.Peek().Result = true;
                        else if (fields.Count > 0 && type == "end") fields.Pop();
                        if (type != "begin" && fields.Count > 0 && type == "separate")
                        {
                            string pf = PageField(fields.Peek().Code);
                            if (pf != null) { add(pf); fields.Peek().Replaced = true; }
                        }
                        break;
                    case "instrText": if (fields.Count > 0 && !fields.Peek().Result) fields.Peek().Code += e.Value; break;
                    case "footnoteReference": case "endnoteReference": lost.Add(L.T("note a piè di pagina", "footnotes")); break;
                    case "drawing": case "pict": bits.Add(new Bit { Drawing = e }); break;
                    case "object": lost.Add(L.T("oggetti incorporati", "embedded objects")); bits.Add(new Bit { Drawing = e }); break;
                    case "AlternateContent":
                        var ch1 = El(e, "Choice");
                        var pick = Deep(ch1, "drawing").FirstOrDefault() ?? Deep(El(e, "Fallback"), "pict").FirstOrDefault();
                        if (pick != null) bits.Add(new Bit { Drawing = pick });
                        break;
                }
        }

        // Il carattere che copre più testo
        static Look MainLook(IEnumerable<Bit> bits, Look def)
        {
            var g = bits.Where(b => b.Text != null && b.Text.Trim().Length > 0).GroupBy(b => b.Look.Key).OrderByDescending(x => x.Sum(b => b.Text.Trim().Length)).FirstOrDefault();
            return g == null ? def : g.First().Look;
        }

        // Per i testi: grassetto e corsivo dell'elemento solo se li ha tutto; se no li portano le singole parole (Rich.cs)
        static Look MixLook(List<Bit> bits, Look def)
        {
            var real = bits.Where(b => b.Text != null && b.Text.Trim().Length > 0).ToList();
            if (real.Count == 0) return def;
            var k = real.GroupBy(b => b.Look.Font + "|" + b.Look.Size.ToString(CultureInfo.InvariantCulture) + "|" + b.Look.Color).OrderByDescending(x => x.Sum(b => b.Text.Trim().Length)).First().First().Look.Clone();
            k.Bold = real.All(b => b.Look.Bold);
            k.Italic = real.All(b => b.Look.Italic);
            return k;
        }

        static string Tagged(List<Bit> bits, Look k)
        {
            return Rich.Build(Rich.TrimEnd(bits.Where(b => !string.IsNullOrEmpty(b.Text)).Select(b => new Span { Text = b.Text, B = b.Look.Bold && !k.Bold, I = b.Look.Italic && !k.Italic }).ToList()));
        }

        static string TextOf(IEnumerable<Bit> bits) { return string.Concat(bits.Where(b => b.Text != null).Select(b => b.Text).ToArray()); }

        // ---------- pagina ----------

        double ml = 20, mr = 20, mt = 20, mb = 20, headAt = 12.5, footAt = 12.5;
        int page;
        double y;               // nella pagina
        double gap;             // spazio dopo l'ultimo paragrafo, mm
        bool fresh = true;      // niente ancora in questa pagina
        bool full;              // raggiunto il massimo di pagine
        PageItem last;          // l'ultimo testo in fila, a cui si può aggiungere il paragrafo che segue
        string lastKey, lastStyle;
        int texts, pictures;

        double Wide { get { return p.Width - ml - mr; } }
        double Bottom { get { return p.Height - mb; } }

        void NewPage()
        {
            if (page >= 198) { full = true; lost.Add(L.T("le pagine oltre la 199", "pages after 199")); return; }
            page++;
            y = mt; gap = 0; fresh = true; last = null;
        }

        void Run()
        {
            var main = Open(Els(Xml("_rels/.rels"), "Relationship").Where(r => (At(r, "Type") ?? "").EndsWith("/officeDocument")).Select(r => (At(r, "Target") ?? "").TrimStart('/')).FirstOrDefault() ?? "word/document.xml");
            var body = main == null ? null : El(main.Root, "body");
            if (body == null) throw new Exception(L.T("non è un documento Word .docx", "not a .docx Word document"));
            LoadStyles();
            LoadNumbering();

            var sections = Deep(body, "sectPr").Where(s => s.Parent.Name.LocalName != "sectPrChange").ToList();
            var first = sections.FirstOrDefault();
            double pw = Tw(El(first, "pgSz"), "w") ?? 11906, ph = Tw(El(first, "pgSz"), "h") ?? 16838;
            p.Landscape = pw > ph;
            double kx = p.Width / Mm(pw), ky = p.Height / Mm(ph);       // un altro formato di carta si adatta all'A4
            var mar = El(first, "pgMar");
            Func<string, double, double> margin = (n, def) => Math.Abs(Mm(Tw(mar, n) ?? def));
            ml = margin("left", 1134) * kx; mr = margin("right", 1134) * kx; mt = margin("top", 1134) * ky; mb = margin("bottom", 1134) * ky;
            headAt = margin("header", 708) * ky; footAt = margin("footer", 708) * ky;
            if (Wide < 30) ml = mr = 15;
            if (p.Height - mt - mb < 40) mt = mb = 15;
            if (sections.Any(s => (Tw(El(s, "pgSz"), "w") ?? pw) > (Tw(El(s, "pgSz"), "h") ?? ph) != p.Landscape)) lost.Add(L.T("pagine con orientamento diverso", "pages with another orientation"));
            if (sections.Any(s => (Num_(At(El(s, "cols"), "num")) ?? 1) > 1)) lost.Add(L.T("testo su più colonne", "multi-column text"));

            var late = Headers(main, first);

            y = mt;
            var ends = new Queue<XElement>(sections);
            Blocks(main, body, null, ends);
            if (late != null) late(Math.Max(page + 1, p.Pages));
            p.Current = 0;
        }

        // Intestazione e piè di pagina: ripetuti su tutte le pagine; se la prima è diversa, il resto si mette a documento finito
        Action<int> Headers(Part main, XElement sect)
        {
            bool title = On(sect, "titlePg") == true;
            Func<string, string, Part> find = (kind, type) =>
            {
                var r = Els(sect, kind).FirstOrDefault(x => (At(x, "type") ?? "default") == type);
                string name;
                return r != null && At(r, "id") != null && main.Rels.TryGetValue(At(r, "id"), out name) ? Open(name) : null;
            };
            var head = find("headerReference", "default"); var foot = find("footerReference", "default");
            if (!title)
            {
                Band(head, true, 0, true);
                Band(foot, false, 0, true);
                return null;
            }
            Band(find("headerReference", "first"), true, 0, false);
            Band(find("footerReference", "first"), false, 0, false);
            return pages =>
            {
                for (int i = 1; i < pages && i < 60; i++) { Band(head, true, i, false); Band(foot, false, i, false); }
            };
        }

        void Band(Part part, bool top, int onPage, bool repeat)
        {
            if (part == null) return;
            int had = p.Items.Count, wasPage = page;
            double wasMt = mt, wasMb = mb, wasY = y;
            // in una fascia non si cambia pagina
            page = onPage; y = headAt; gap = 0; fresh = true; last = null; mb = -100000; band = true;
            Blocks(part, part.Root, null, new Queue<XElement>());
            band = false;
            double end = y;
            mb = wasMb; mt = wasMt; y = wasY; page = wasPage; gap = 0; fresh = true; last = null;
            var added = p.Items.Skip(had).ToList();
            foreach (var it in added) it.Repeat = repeat && !it.IsTable;
            if (top) { if (added.Count > 0 && end > mt && end < p.Height / 2) mt = end; }
            else
            {
                double up = p.Height - footAt - end;
                foreach (var it in added.Where(i => !floating.Contains(i))) it.Y += up;
                double h = end - headAt;
                if (added.Count > 0 && footAt + h > mb && h < p.Height / 2) mb = footAt + h;
            }
        }

        bool band;
        readonly HashSet<PageItem> floating = new HashSet<PageItem>();

        // Paragrafi e tabelle, uno dopo l'altro
        void Blocks(Part part, XElement parent, string tableStyle, Queue<XElement> ends)
        {
            var list = new List<XElement>();
            Flatten(parent, list);
            for (int i = 0; i < list.Count && !full; i++)
            {
                var e = list[i];
                if (e.Name.LocalName == "tbl") { if (band) BandTable(part, e); else Table(part, e); continue; }
                var frame = El(e, "pPr", "framePr");
                if (frame != null && At(frame, "dropCap") == null)
                {
                    // le righe di una stessa cornice
                    string key = FrameKey(frame);
                    var group = new List<XElement> { e };
                    while (i + 1 < list.Count && list[i + 1].Name.LocalName == "p" && El(list[i + 1], "pPr", "framePr") != null && FrameKey(El(list[i + 1], "pPr", "framePr")) == key) group.Add(list[++i]);
                    Frame(part, frame, group);
                }
                else Paragraph(part, e, tableStyle, i + 1 < list.Count ? list[i + 1] : null);

                // fine di una sezione: come comincia la prossima lo dice la prossima
                if (El(e, "pPr", "sectPr") != null && ends.Count > 0)
                {
                    ends.Dequeue();
                    string type = ends.Count > 0 ? At(El(ends.Peek(), "type"), "val") : null;
                    if (type != "continuous" && type != "nextColumn") NewPage();
                }
            }
        }

        static void Flatten(XElement parent, List<XElement> list)
        {
            foreach (var e in parent.Elements())
                switch (e.Name.LocalName)
                {
                    case "p": case "tbl": list.Add(e); break;
                    case "sdt": case "sdtContent": case "customXml": case "ins": case "moveTo": Flatten(e, list); break;
                }
        }

        // ---------- paragrafi ----------

        static int AlignOf(string jc) { return jc == "center" ? Cell.AlignCenter : jc == "right" || jc == "end" ? Cell.AlignRight : 0; }

        PageItem AddText(string text, Look k, double x, double top, double w, int align)
        {
            var it = p.Add(false, L.T("Testo", "Text") + " " + (++texts).ToString(CultureInfo.InvariantCulture));
            it.Text = text; it.Size = Math.Max(1, Math.Min(120, k.Size)); it.Bold = k.Bold; it.Italic = k.Italic; it.Color = k.Color; it.Font = k.Font; it.Align = align;
            it.X = Math.Round(Math.Max(0, x - PageDoc.Pad), 2);
            it.Y = Math.Round(page * p.Height + Math.Max(0, top - PageDoc.Pad * 0.5), 2);
            it.W = w > 0 ? Math.Round(Math.Min(p.Width - it.X, w + 2 * PageDoc.Pad), 2) : 0;
            return it;
        }

        // Un testo di una riga, a sinistra, è largo quanto basta: si sposta e si allinea meglio
        void Tighten(PageItem it)
        {
            if (it.W <= 0 || it.Align != 0) return;
            double w = it.W, h = p.Bounds(it).Height;
            it.W = 0;
            var b = p.Bounds(it);
            if (b.Width > w || b.Height > h + 0.5) it.W = w;
        }

        double HeightOf(PageItem it) { return p.Bounds(it).Height - PageDoc.Pad; }

        void Paragraph(Part part, XElement e, string tableStyle, XElement next)
        {
            Form f; Look k;
            FormOf(e, tableStyle, out f, out k);
            var rPr = El(e, "pPr", "rPr");
            var bits = BitsOf(e, k);
            if (f.PageBreak && !fresh && !band) NewPage();
            bool same = f.Contextual && lastStyle != null && lastStyle == f.Style;
            double before = same ? 0 : Mm(f.Before);
            string marker = f.NumId != null && (bits.Any(b => b.Text != null && b.Text.Trim().Length > 0)) ? Marker(f) : "";
            lastStyle = f.Style;

            // pezzi separati dai salti pagina e dalle immagini in linea
            var now = new List<Bit>();
            bool any = false;
            Action flush = () =>
            {
                string t = TextOf(now).TrimEnd();
                if (t.Trim().Length > 0)
                {
                    var look = MixLook(now, k);
                    t = Tagged(now, look);
                    if (marker.Length > 0) { t = marker + "  " + t.TrimStart(); marker = ""; }
                    Flow(t, f, look, before, next);
                    any = true;
                    before = 0;
                }
                now.Clear();
            };
            foreach (var b in bits)
            {
                if (b.Page) { flush(); if (!band) NewPage(); any = true; }
                else if (b.Drawing != null)
                {
                    if (IsInline(b.Drawing)) { flush(); any |= InlineImage(part, b.Drawing, f, before); }
                    else Floating(part, b.Drawing);
                }
                else now.Add(b);
            }
            flush();
            if (!any)
            {
                // riga vuota: occupa il suo spazio
                var look = k.Clone();
                Apply(look, rPr);
                double h = f.LineRule == "exact" ? Mm(f.Line) : look.Size * PageDoc.PtMm * 1.22 * (f.LineRule == "auto" ? f.Line / 240 : 1);
                y += Math.Max(gap, before) + h;
                last = null;
                gap = 0;
                if (y > Bottom && !band) { if (next != null) NewPage(); }
            }
            gap = f.Contextual && NextStyle(next) == f.Style ? 0 : Mm(f.After);
        }

        string NextStyle(XElement next) { return next == null || next.Name.LocalName != "p" ? null : At(El(next, "pPr", "pStyle"), "val") ?? defaultPara; }

        void Flow(string text, Form f, Look k, double before, XElement next)
        {
            int align = AlignOf(f.Jc);
            double x = ml + Mm(f.Left + Math.Min(0, f.First)), w = Math.Max(20, p.Width - mr - Mm(f.Right) - x);
            if (f.First > 0 && text.Length > 0) text = new string(' ', Math.Max(1, (int)(Mm(f.First) / (k.Size * 0.1)))) + text;
            double space = fresh ? (page == 0 || before == 0 ? before : 0) : Math.Max(gap, before);
            string key = k.Key + "|" + align + "|" + Math.Round(x, 1) + "|" + Math.Round(w, 1) + "|" + f.Fill + f.Border;

            // stesso aspetto e niente spazio in mezzo (indirizzi, elenchi): è lo stesso testo
            double multi = f.LineRule == "auto" ? f.Line / 240 : 1;
            if (last != null && lastKey == key && space < 1.1 && multi < 1.2 && p.PageOf(last) == page && last.Text.Length < 3000)
            {
                string was = last.Text;
                double wasW = last.W;
                last.Text = was + "\n" + text;
                last.W = Math.Min(p.Width - last.X, w + 2 * PageDoc.Pad);
                double end = p.LocalY(last) + PageDoc.Pad * 0.5 + HeightOf(last);
                if (end <= Bottom + 0.5 || band) { Tighten(last); y = end; gap = 0; return; }
                last.Text = was; last.W = wasW;
            }

            y += space;
            gap = 0;
            while (!full)
            {
                var it = AddText(text, k, x, y, w, align);
                it.Fill = f.Fill; it.Border = f.Border;
                double h = HeightOf(it), room = Bottom - y;
                double line = p.LineHeight(it);
                // un titolo non resta da solo in fondo alla pagina
                bool lonely = f.KeepNext && next != null && h + 2 * line > room && !fresh;
                if (!band && (h > room + 0.5 || lonely))
                {
                    int lines = (int)Math.Floor((room + 0.1) / line), total = Math.Max(1, (int)Math.Round(h / line));
                    if (lines < 2 || total - lines < 1 || lonely)
                    {
                        if (!fresh) { p.Items.Remove(it); texts--; NewPage(); continue; }
                    }
                    else
                    {
                        // si divide dove finisce la pagina
                        int cut = p.FitChars(it, room);
                        string plain = Rich.Strip(text);
                        while (cut > 0 && cut < plain.Length && !char.IsWhiteSpace(plain[cut]) && !char.IsWhiteSpace(plain[cut - 1])) cut--;
                        if (cut > 0 && cut < plain.Length)
                        {
                            string rest;
                            Rich.Cut(text, cut, out it.Text, out rest);
                            text = rest;
                            if (text.Trim().Length == 0) { y = Bottom; break; }
                            NewPage();
                            continue;
                        }
                    }
                }
                Tighten(it);
                fresh = false;
                last = it; lastKey = key;
                if (f.LineRule == "exact" && f.Line > 0) h = Math.Max(1, Math.Round(h / line)) * Mm(f.Line);
                else if (f.LineRule == "atLeast") h = Math.Max(h, Math.Max(1, Math.Round(h / line)) * Mm(f.Line));
                else h *= Math.Max(0.5, multi);
                y += h;
                break;
            }
        }

        // ---------- cornici, immagini, caselle di testo ----------

        static string FrameKey(XElement f) { return At(f, "x") + "|" + At(f, "y") + "|" + At(f, "w") + "|" + At(f, "xAlign") + "|" + At(f, "yAlign") + "|" + At(f, "hAnchor") + "|" + At(f, "vAnchor"); }

        void Frame(Part part, XElement frame, List<XElement> paras)
        {
            var bits = new List<Bit>();
            Form f = null; Look k = null;
            foreach (var e in paras)
            {
                Form f1; Look k1;
                FormOf(e, null, out f1, out k1);
                if (f == null) { f = f1; k = k1; } else bits.Add(new Bit { Text = "\n", Look = k1 });
                bits.AddRange(BitsOf(e, k1));
            }
            foreach (var b in bits.Where(x => x.Drawing != null)) Floating(part, b.Drawing);
            string text = TextOf(bits).TrimEnd();
            if (text.Trim().Length == 0) return;
            double w = Mm(Tw(frame, "w") ?? 0);
            string ha = At(frame, "hAnchor") ?? "page", va = At(frame, "vAnchor") ?? "text";
            double x0 = ha == "page" ? 0 : ml, room = ha == "page" ? p.Width : Wide;
            var mix = MixLook(bits, k);
            var it = AddText(Tagged(bits, mix), mix, x0 + Mm(Tw(frame, "x") ?? 0), 0, w, AlignOf(f.Jc));
            it.Fill = f.Fill; it.Border = f.Border;
            if (it.Border) it.X = Math.Round(it.X, 1);
            Tighten(it);
            string xa = At(frame, "xAlign");
            var box = p.Bounds(it);
            if (xa == "center") it.X = x0 + (room - box.Width) / 2; else if (xa == "right") it.X = x0 + room - box.Width;
            double y0 = va == "page" ? 0 : va == "margin" ? mt : y;
            it.Y = page * p.Height + Math.Max(0, y0 + Mm(Tw(frame, "y") ?? 0) - PageDoc.Pad * 0.5);
            Absolute(it);
        }

        void Absolute(PageItem it)
        {
            floating.Add(it);
            p.KeepInside(it);
            last = null;
        }

        static bool IsInline(XElement d)
        {
            if (d.Name.LocalName == "drawing") return El(d, "inline") != null;
            string st = Deep(d, "shape").Select(s => At(s, "style")).FirstOrDefault() ?? "";
            return !st.Contains("position:absolute") && !Deep(d, "txbxContent").Any();
        }

        // I dati di un'immagine pronti per il foglio, o null
        byte[] ImageOf(Part part, XElement d)
        {
            var blip = Deep(d, "blip").FirstOrDefault();
            var v = Deep(d, "imagedata").FirstOrDefault();
            string id = blip != null ? At(blip, "embed") : At(v, "id");
            if (id == null)
            {
                if (!Deep(d, "txbxContent").Any()) lost.Add(L.T("forme e disegni", "shapes and drawings"));
                return null;
            }
            try { return PageDoc.PrepareImage(Bytes(part, id)); }
            catch { lost.Add(L.T("immagini in un formato non leggibile", "images in an unreadable format")); return null; }
        }

        static double StyleMm(XElement d, string name)
        {
            string st = Deep(d, "shape").Select(s => At(s, "style")).FirstOrDefault() ?? "";
            var m = Regex.Match(st, @"(?:^|;)\s*" + name + @":\s*(-?[\d.]+)(pt|in|cm|mm)?");
            double v;
            if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return 0;
            string u = m.Groups[2].Value;
            return u == "in" ? v * 25.4 : u == "cm" ? v * 10 : u == "mm" ? v : v * PageDoc.PtMm;
        }

        static double WidthOf(XElement d)
        {
            var ext = Deep(d, "extent").FirstOrDefault();
            return ext != null ? EmuMm(At(ext, "cx")) : StyleMm(d, "width");
        }

        PageItem AddImage(byte[] data, double w)
        {
            var it = p.AddImage(data, L.T("Immagine", "Image") + " " + (++pictures).ToString(CultureInfo.InvariantCulture), false);
            if (w > 1) it.W = Math.Round(Math.Min(p.Width, w), 2);
            return it;
        }

        bool InlineImage(Part part, XElement d, Form f, double before)
        {
            var data = ImageOf(part, d);
            if (data == null) return false;
            var it = AddImage(data, Math.Min(WidthOf(d), Wide));
            double h = p.Bounds(it).Height, most = p.Height - mt - Math.Max(0, mb);
            if (!band && h > most) { it.W *= most / h; h = most; }
            if (!fresh) y += Math.Max(gap, before);
            gap = 0;
            if (!band && y + h > Bottom + 0.5 && !fresh) NewPage();
            int a = AlignOf(f.Jc);
            it.X = a == Cell.AlignCenter ? ml + (Wide - it.W) / 2 : a == Cell.AlignRight ? p.Width - mr - it.W : ml + Mm(f.Left);
            it.Y = page * p.Height + y;
            y += h;
            fresh = false;
            last = null;
            return true;
        }

        // Dove sta un oggetto ancorato: rispetto alla pagina, ai margini o al paragrafo
        double Place(XElement pos, bool horizontal, double size)
        {
            string from = At(pos, "relativeFrom") ?? "page";
            double start, room;
            if (horizontal)
            {
                bool pageWide = from == "page" || from == "leftMargin" || from == "insideMargin";
                start = from == "rightMargin" || from == "outsideMargin" ? p.Width - mr : pageWide ? 0 : ml;
                room = from == "page" ? p.Width : from == "leftMargin" || from == "insideMargin" ? ml : from == "rightMargin" || from == "outsideMargin" ? mr : Wide;
            }
            else
            {
                start = from == "page" || from == "topMargin" ? 0 : from == "margin" ? mt : from == "bottomMargin" ? Bottom : y;
                room = from == "page" ? p.Height : from == "margin" ? Bottom - mt : from == "topMargin" ? mt : from == "bottomMargin" ? mb : 0;
            }
            string align = El(pos, "align") == null ? null : El(pos, "align").Value.Trim();
            if (align == "center") return start + (room - size) / 2;
            if (align == "right" || align == "bottom" || align == "outside") return start + room - size;
            if (align != null) return start;
            return start + (El(pos, "posOffset") == null ? 0 : EmuMm(El(pos, "posOffset").Value.Trim()));
        }

        void Floating(Part part, XElement d)
        {
            var a = El(d, "anchor");
            double x = 0, top = 0;
            Action<PageItem> put = it =>
            {
                var b = p.Bounds(it);
                if (a != null) { x = Place(El(a, "positionH"), true, b.Width); top = Place(El(a, "positionV"), false, b.Height); }
                else { x = ml + StyleMm(d, "margin-left"); top = y + StyleMm(d, "margin-top"); }
                it.X = x - (it.IsText ? 0 : 0);
                it.Y = page * p.Height + Math.Max(0, Math.Min(p.Height - 2, top));
                Absolute(it);
            };
            var box = Deep(d, "txbxContent").FirstOrDefault();
            if (box != null)
            {
                var paras = new List<XElement>();
                Flatten(box, paras);
                var bits = new List<Bit>();
                Look k = null; Form f = null;
                foreach (var e in paras.Where(x1 => x1.Name.LocalName == "p"))
                {
                    Form f1; Look k1;
                    FormOf(e, null, out f1, out k1);
                    if (f == null) { f = f1; k = k1; } else bits.Add(new Bit { Text = "\n", Look = k1 });
                    bits.AddRange(BitsOf(e, k1));
                }
                string text = TextOf(bits).TrimEnd();
                if (text.Trim().Length > 0)
                {
                    var mix = MixLook(bits, k);
                    var it = AddText(Tagged(bits, mix), mix, ml, 0, Math.Max(10, WidthOf(d) - 2 * PageDoc.Pad), AlignOf(f.Jc));
                    var sp = Deep(d, "spPr").FirstOrDefault();
                    it.Fill = Rgb(At(El(sp, "solidFill", "srgbClr"), "val"));
                    if ((it.Fill & 0xFFFFFF) == 0xFFFFFF) it.Fill = 0;
                    var ln = El(sp, "ln");
                    it.Border = ln != null && El(ln, "solidFill") != null && El(ln, "noFill") == null;
                    put(it);
                }
                return;
            }
            var data = ImageOf(part, d);
            if (data != null) put(AddImage(data, WidthOf(d)));
        }

        // ---------- tabelle ----------

        class Tc
        {
            public int Row, Col, Span = 1, Rows = 1;
            public string Text = "";
            public Look Look;
            public string Jc;
            public int Fill, Borders;       // Borders come in Cell
            public List<XElement> Images = new List<XElement>();
        }

        class Tbl
        {
            public List<Tc> Cells = new List<Tc>();
            public int Rows;
            public double[] Widths;         // mm
            public Dictionary<int, double> MinHeight = new Dictionary<int, double>();
            public Look Look;
        }

        // Il testo di una cella, anche con elenchi e tabelle dentro
        void CellText(XElement parent, string style, List<Bit> bits, ref Form first, ref Look look)
        {
            var list = new List<XElement>();
            Flatten(parent, list);
            bool started = bits.Count > 0;
            foreach (var e in list)
            {
                if (e.Name.LocalName == "tbl")
                {
                    lost.Add(L.T("tabelle dentro altre tabelle (resta il testo)", "tables inside tables (text kept)"));
                    foreach (var tc in Deep(e, "tc").Where(t => Deep(t, "tbl").FirstOrDefault() == null)) CellText(tc, style, bits, ref first, ref look);
                    continue;
                }
                Form f; Look k;
                FormOf(e, style, out f, out k);
                if (first == null) { first = f; look = k; }
                if (started) bits.Add(new Bit { Text = "\n", Look = k });
                started = true;
                var mine = BitsOf(e, k);
                if (f.NumId != null && mine.Any(b => b.Text != null && b.Text.Trim().Length > 0))
                {
                    string m = Marker(f);
                    if (m.Length > 0) bits.Add(new Bit { Text = m + " ", Look = k });
                }
                bits.AddRange(mine);
            }
        }

        Tbl Read(XElement tbl)
        {
            var t = new Tbl();
            var pr = El(tbl, "tblPr");
            string style = At(El(pr, "tblStyle"), "val");
            var chain = Chain(style);
            // bordi della tabella: dallo stile e dalla tabella stessa
            var lines = new Dictionary<string, int>();
            foreach (var b in chain.Select(s => El(s, "tblPr", "tblBorders")).Concat(new[] { El(pr, "tblBorders") }))
                if (b != null) foreach (var e in b.Elements()) lines[e.Name.LocalName == "start" ? "left" : e.Name.LocalName == "end" ? "right" : e.Name.LocalName] = Weight(e);
            var lookEl = El(pr, "tblLook");
            string look = At(lookEl, "firstRow");
            long hex;
            bool head = look != null ? look == "1" || look == "true" : long.TryParse(At(lookEl, "val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out hex) && (hex & 0x20) != 0;
            var headStyles = head ? chain.SelectMany(s => Els(s, "tblStylePr")).Where(x => At(x, "type") == "firstRow").ToList() : new List<XElement>();

            var grid = Els(El(tbl, "tblGrid"), "gridCol").Select(g => Mm(Tw(g, "w") ?? 0)).ToList();
            var rows = new List<XElement>();
            Action<XElement> rowsOf = null;
            rowsOf = e =>
            {
                foreach (var x in e.Elements())
                    if (x.Name.LocalName == "tr") { if (El(x, "trPr", "del") == null) rows.Add(x); }
                    else if (x.Name.LocalName == "sdt" || x.Name.LocalName == "sdtContent" || x.Name.LocalName == "customXml") rowsOf(x);
            };
            rowsOf(tbl);
            var open = new Dictionary<int, Tc>();       // celle unite in verticale ancora aperte, per colonna
            for (int r = 0; r < rows.Count; r++)
            {
                var trPr = El(rows[r], "trPr");
                int c = (int)(Num_(At(El(trPr, "gridBefore"), "val")) ?? 0);
                double? hMin = Tw(El(trPr, "trHeight"), "val");
                if (hMin != null) t.MinHeight[r] = Mm(hMin.Value);
                var cells = rows[r].Elements().SelectMany(x => x.Name.LocalName == "sdt" ? Els(El(x, "sdtContent"), "tc") : x.Name.LocalName == "tc" ? new[] { x } : Enumerable.Empty<XElement>());
                foreach (var tc in cells)
                {
                    var tcPr = El(tc, "tcPr");
                    int span = Math.Max(1, (int)(Num_(At(El(tcPr, "gridSpan"), "val")) ?? 1));
                    while (grid.Count < c + span) grid.Add(0);
                    if (span == 1 && grid[c] <= 0 && (At(El(tcPr, "tcW"), "type") ?? "dxa") == "dxa") grid[c] = Mm(Tw(El(tcPr, "tcW"), "w") ?? 0);
                    var vm = El(tcPr, "vMerge");
                    Tc up;
                    if (vm != null && (At(vm, "val") ?? "continue") == "continue" && open.TryGetValue(c, out up) && up.Span == span) { up.Rows = r - up.Row + 1; c += span; continue; }
                    var cell = new Tc { Row = r, Col = c, Span = span };
                    if (vm != null) open[c] = cell; else open.Remove(c);
                    var bits = new List<Bit>();
                    Form f = null; Look k = null;
                    CellText(tc, style, bits, ref f, ref k);
                    cell.Images.AddRange(bits.Where(b => b.Drawing != null).Select(b => b.Drawing));
                    cell.Text = TextOf(bits).Trim('\n', ' ');
                    cell.Look = MainLook(bits, k ?? new Look()).Clone();
                    cell.Jc = f == null ? "left" : f.Jc;
                    foreach (var s in chain) { var sh = El(s, "tcPr", "shd"); if (sh != null) cell.Fill = FillOf(sh); }
                    if (r == 0)
                        foreach (var h in headStyles)
                        {
                            if (On(h.Elements().FirstOrDefault(x => x.Name.LocalName == "rPr"), "b") == true) cell.Look.Bold = true;
                            var hc = Rgb(At(El(h, "rPr", "color"), "val"));
                            if (hc != 0 && cell.Look.Color == 0) cell.Look.Color = hc;
                            var sh = El(h, "tcPr", "shd");
                            if (sh != null) cell.Fill = FillOf(sh);
                        }
                    if (El(tcPr, "shd") != null) cell.Fill = FillOf(El(tcPr, "shd"));
                    var tb = El(tcPr, "tcBorders");
                    string[] names = { "top", "right", "bottom", "left" };       // nell'ordine di Sheet.Top, Right...
                    int cols = grid.Count;
                    for (int side = 0; side < 4; side++)
                    {
                        var own = El(tb, names[side]) ?? El(tb, side == 1 ? "end" : side == 3 ? "start" : names[side]);
                        bool outer = side == 0 ? r == 0 : side == 2 ? r == rows.Count - 1 : side == 3 ? c == 0 : c + span >= cols;
                        int w;
                        if (own != null) w = Weight(own);
                        else if (!lines.TryGetValue(outer ? names[side] : side % 2 == 0 ? "insideH" : "insideV", out w)) w = 0;
                        cell.Borders |= w << (side * 2);
                    }
                    t.Cells.Add(cell);
                    c += span;
                }
            }
            t.Rows = rows.Count;
            if (grid.Count == 0) grid.Add(Wide);
            double known = grid.Sum();
            for (int i = 0; i < grid.Count; i++) if (grid[i] <= 0) grid[i] = known > 0 ? Math.Max(8, known / grid.Count) : Wide / grid.Count;
            // larghezza in percentuale della pagina
            var tw = El(pr, "tblW");
            string ws = At(tw, "w") ?? "";
            if (At(tw, "type") == "pct")
            {
                double v;
                if (double.TryParse(ws.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out v) && v > 0)
                {
                    double want = Wide * (ws.EndsWith("%") ? v / 100 : v / 5000), sum = grid.Sum();
                    for (int i = 0; i < grid.Count; i++) grid[i] *= want / sum;
                }
            }
            double total = grid.Sum();
            if (total > p.Width - 10) for (int i = 0; i < grid.Count; i++) grid[i] *= (p.Width - 10) / total;
            t.Widths = grid.ToArray();
            var g1 = t.Cells.Where(x => x.Text.Length > 0).GroupBy(x => x.Look.Font + "|" + x.Look.Size.ToString(CultureInfo.InvariantCulture)).OrderByDescending(g => g.Sum(x => x.Text.Length)).FirstOrDefault();
            t.Look = g1 != null ? g1.First().Look : t.Cells.Count > 0 ? t.Cells[0].Look : new Look();
            return t;
        }

        // Da sinistra: rientro o allineamento della tabella
        double TableX(XElement pr, double width)
        {
            string jc = At(El(pr, "jc"), "val");
            if (jc == "center") return ml + (Wide - width) / 2;
            if (jc == "right" || jc == "end") return p.Width - mr - width;
            return ml + Mm(Tw(El(pr, "tblInd"), "w") ?? 0);
        }

        void Table(Part part, XElement tbl)
        {
            var t = Read(tbl);
            if (t.Cells.Count == 0) return;
            var pr = El(tbl, "tblPr");
            var pos = El(pr, "tblpPr");
            double width = t.Widths.Sum(), x = TableX(pr, width);
            bool loose = false;
            double looseY = 0;
            if (pos != null)
            {
                string ha = At(pos, "horzAnchor") ?? "text", va = At(pos, "vertAnchor") ?? "text", xs = At(pos, "tblpXSpec");
                double x0 = ha == "page" ? 0 : ml, room = ha == "page" ? p.Width : Wide;
                x = xs == "center" ? x0 + (room - width) / 2 : xs == "right" || xs == "outside" ? x0 + room - width : x0 + Mm(Tw(pos, "tblpX") ?? 0);
                if (va != "text") { loose = true; looseY = (va == "page" ? 0 : mt) + Mm(Tw(pos, "tblpY") ?? 0); }
            }
            // il foglio tiene al massimo 300 righe e 60 colonne per tabella
            const int Most = 290;
            for (int from = 0; from < t.Rows && !full; from += Most)
            {
                int to = Math.Min(t.Rows, from + Most);
                var it = Build(t, from, to);
                it.X = Math.Round(Math.Max(0, Math.Min(x, p.Width - 10)), 2);
                if (loose) { it.Y = Math.Round(page * p.Height + Math.Max(0, Math.Min(p.Height - 5, looseY)), 2); floating.Add(it); }
                else
                {
                    if (!fresh) y += gap;
                    gap = 0;
                    double need = 0;
                    for (int r = 0; r < Math.Min(2, it.Rows); r++) need += it.RowH(r);
                    if (y + need > p.Height - PageDoc.EndMargin && !fresh) NewPage();
                    it.Y = Math.Round(page * p.Height + y, 2);
                    double end = p.Bottom(it);
                    page = Math.Max(page, (int)Math.Floor((end - 0.1) / p.Height));
                    y = end - page * p.Height;
                    fresh = false;
                    if (page >= 198) full = true;
                }
                last = null;
                foreach (var c in t.Cells.Where(c => c.Row >= from && c.Row < to))
                    foreach (var d in c.Images) CellImage(part, d, it, c, from, t);
            }
            lastStyle = null;
        }

        // L'immagine in una cella diventa un'immagine del foglio, sopra la cella: la riga si alza per farla stare
        readonly Dictionary<XElement, byte[]> cellImages = new Dictionary<XElement, byte[]>();

        void CellImage(Part part, XElement d, PageItem it, Tc c, int from, Tbl t)
        {
            var data = ImageOf(part, d);
            if (data == null) return;
            double cellW = t.Widths.Skip(c.Col).Take(c.Span).Sum(), left = it.X + t.Widths.Take(c.Col).Sum();
            var img = AddImage(data, Math.Min(Math.Max(3, WidthOf(d)), Math.Max(3, cellW - 2)));
            var sl = p.Slices(it).FirstOrDefault(s => c.Row - from >= s.From && c.Row - from < s.To) ?? p.Slices(it)[0];
            double top = sl.R.Y + (sl.Head ? it.RowH(0) : 0);
            for (int r = sl.From; r < c.Row - from; r++) top += it.RowH(r);
            int a = AlignOf(c.Jc);
            img.X = Math.Round(a == Cell.AlignCenter ? left + (cellW - img.W) / 2 : a == Cell.AlignRight ? left + cellW - img.W - 1 : left + 1, 2);
            img.Y = Math.Round(top + 0.5, 2);
            floating.Add(img);
        }

        PageItem Build(Tbl t, int from, int to)
        {
            var it = p.Add(true, null);
            var s = it.Sheet;
            it.Wrap = true;
            it.Font = t.Look.Font; it.Size = Math.Max(4, t.Look.Size); it.Color = t.Look.Color;
            it.MinRows = to - from;
            it.MinCols = Math.Min(60, t.Widths.Length);
            for (int c = 0; c < it.MinCols; c++) it.SetColMm(c, t.Widths[c]);
            foreach (var kv in t.MinHeight.Where(k => k.Key >= from && k.Key < to)) it.RowMin[kv.Key - from] = Math.Min(200, kv.Value);
            var cells = t.Cells.Where(c => c.Row >= from && c.Row < to && c.Col < 60).ToList();
            // tutte le linee sottili: è la tabella a righe del foglio
            it.Border = cells.Count > 0 && cells.All(c => new[] { 0, 1, 2, 3 }.All(side => ((c.Borders >> (side * 2)) & 3) > 0));
            foreach (var c in cells)
            {
                int r = c.Row - from, r2 = Math.Min(to - from, r + c.Rows) - 1, c2 = Math.Min(59, c.Col + c.Span - 1);
                var x = new Cell { Fill = c.Fill, Bold = c.Look.Bold, Italic = c.Look.Italic };
                if (c.Look.Color != t.Look.Color) x.Color = c.Look.Color != 0 ? c.Look.Color : System.Drawing.Color.Black.ToArgb();
                bool number = false;
                if (c.Text.Length > 0) x.Raw = RawOf(c.Text, out x.Format, out number);
                int a = AlignOf(c.Jc);
                x.Align = a != 0 ? a : number ? Cell.AlignLeft : 0;
                if (!it.Border) x.Borders = c.Borders;
                else
                    for (int side = 0; side < 4; side++) if (((c.Borders >> (side * 2)) & 3) == 2) x.Borders |= 2 << (side * 2);
                if (!x.IsEmpty) s.Load(r, c.Col, x);
                if (r2 > r || c2 > c.Col)
                {
                    s.LoadMerge(new Range(r, c.Col, r2, c2));
                    // i bordi di destra e di sotto stanno sulle celle di quel lato
                    if (x.Borders != 0)
                        for (int i = r; i <= r2; i++)
                            for (int j = c.Col; j <= c2; j++)
                            {
                                int b = (i == r ? x.Borders & 3 : 0) | (j == c2 ? x.Borders & 12 : 0) | (i == r2 ? x.Borders & 48 : 0) | (j == c.Col ? x.Borders & 192 : 0);
                                if (i == r && j == c.Col) continue;
                                if (b != 0) s.Load(i, j, new Cell { Borders = b });
                            }
                }
                // posto per le immagini della cella
                foreach (var d in c.Images)
                {
                    var ext = Deep(d, "extent").FirstOrDefault();
                    double iw = WidthOf(d), ih = ext != null ? EmuMm(At(ext, "cy")) : StyleMm(d, "height"), room = t.Widths.Skip(c.Col).Take(c.Span).Sum() - 2;
                    if (iw > room && room > 0) ih *= room / iw;
                    double had;
                    it.RowMin.TryGetValue(r, out had);
                    it.RowMin[r] = Math.Min(200, Math.Max(had, ih + 1));
                }
            }
            return it;
        }

        static readonly string[] Formats = { null, "#,##0", "0.00", "#,##0.00", "#,##0.00 €", "#,##0 €", "0.00 €", "€ #,##0.00", "0%", "0.00%", "0.0", "0.000" };

        // Un numero resta un numero (si può sommare) se si rilegge uguale a com'è scritto; il resto è testo
        static string RawOf(string text, out string format, out bool number)
        {
            format = null;
            number = false;
            string t = text.Trim();
            var m = Regex.Match(t, @"^(€\s*)?(-?\d[\d.,]*)\s*(€|%)?$");
            double d;
            if (m.Success && Num.TryParse(m.Groups[2].Value, out d))
            {
                if (m.Groups[3].Value == "%") d /= 100;
                foreach (var f in Formats)
                    if (Num.Format(d, f) == t) { format = f; number = true; return Num.ToRaw(d); }
            }
            if (t.IndexOf('\n') < 0)
            {
                var q = Sheet.Literal(t) as Qty;
                if (q != null && Num.Format(q, null) == t) { number = true; return t; }
            }
            return Formula.IsFormula(t) || t[0] == '\'' || !(Sheet.Literal(t) is string) ? "'" + t : t;
        }

        // Nelle fasce in alto e in basso una tabella serve a impaginare: ogni cella un testo, così si ripete su tutte le pagine
        void BandTable(Part part, XElement tbl)
        {
            var t = Read(tbl);
            double x = TableX(El(tbl, "tblPr"), t.Widths.Sum());
            foreach (var row in t.Cells.GroupBy(c => c.Row).OrderBy(g => g.Key))
            {
                double h = 0;
                t.MinHeight.TryGetValue(row.Key, out h);
                foreach (var c in row)
                {
                    double left = x + t.Widths.Take(c.Col).Sum(), w = t.Widths.Skip(c.Col).Take(c.Span).Sum();
                    int a = AlignOf(c.Jc);
                    double at = y;
                    foreach (var d in c.Images)
                    {
                        var data = ImageOf(part, d);
                        if (data == null) continue;
                        var img = AddImage(data, Math.Min(Math.Max(3, WidthOf(d)), Math.Max(3, w)));
                        img.X = Math.Round(a == Cell.AlignCenter ? left + (w - img.W) / 2 : a == Cell.AlignRight ? left + w - img.W : left, 2);
                        img.Y = page * p.Height + at;
                        at += p.Bounds(img).Height;
                    }
                    if (c.Text.Length > 0)
                    {
                        var it = AddText(c.Text, c.Look, left + 1, at + 0.5, Math.Max(5, w - 2), a);
                        Tighten(it);
                        at += HeightOf(it) + 1;
                    }
                    h = Math.Max(h, at - y);
                }
                y += h;
            }
            last = null;
        }
    }
}
