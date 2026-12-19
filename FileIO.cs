// File: CSV/TSV (separatore e codifica riconosciuti), tabelle incollate come testo (anche Markdown) e .xlsx.
// L'.xlsx si legge e si scrive a mano (è uno zip di file XML): niente librerie esterne da installare.
// Si legge il primo foglio: valori, formule (anche quelle "condivise"), formati numerici, colori, grassetto e corsivo, bordi, allineamento, celle unite, larghezza delle colonne.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace CorbolCalc
{
    class LoadInfo
    {
        public char Separator = ';';
        public Encoding Encoding = new UTF8Encoding(true);
        public int SheetCount = 1;
        public string SheetName;
    }

    static class FileIO
    {
        // ---------- testo ----------

        public static string ReadText(string path, out Encoding enc)
        {
            var bytes = File.ReadAllBytes(path);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) { enc = new UTF8Encoding(true); return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3); }
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) { enc = Encoding.Unicode; return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2); }
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) { enc = Encoding.BigEndianUnicode; return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2); }
            try
            {
                var strict = new UTF8Encoding(false, true);
                string s = strict.GetString(bytes);
                enc = new UTF8Encoding(false);
                return s;
            }
            catch (DecoderFallbackException)
            {
                enc = Encoding.Default;    // ANSI (Windows-1252 in Italia)
                return Encoding.Default.GetString(bytes);
            }
        }

        // Il separatore più frequente fuori dalle virgolette nelle prime righe
        public static char GuessSeparator(string text)
        {
            var counts = new Dictionary<char, int> { { '\t', 0 }, { ';', 0 }, { ',', 0 }, { '|', 0 } };
            bool q = false;
            int lines = 0;
            for (int i = 0; i < text.Length && lines < 20; i++)
            {
                char ch = text[i];
                if (ch == '"') q = !q;
                else if (!q && ch == '\n') lines++;
                else if (!q && counts.ContainsKey(ch)) counts[ch]++;
            }
            var best = counts.OrderByDescending(kv => kv.Value).First();
            return best.Value > 0 ? best.Key : ';';
        }

        public static List<List<string>> ParseCsv(string text, char sep)
        {
            var rows = new List<List<string>>();
            var row = new List<string>();
            var cell = new StringBuilder();
            bool q = false, quotedCell = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (q)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"') { cell.Append('"'); i++; }
                        else q = false;
                    }
                    else cell.Append(ch);
                    continue;
                }
                if (ch == '"' && cell.Length == 0 && !quotedCell) { q = true; quotedCell = true; }
                else if (ch == sep) { row.Add(cell.ToString()); cell.Clear(); quotedCell = false; }
                else if (ch == '\r') { }
                else if (ch == '\n')
                {
                    row.Add(cell.ToString()); cell.Clear(); quotedCell = false;
                    rows.Add(row);
                    row = new List<string>();
                }
                else cell.Append(ch);
            }
            if (cell.Length > 0 || row.Count > 0 || quotedCell) { row.Add(cell.ToString()); rows.Add(row); }
            return rows;
        }

        // Tabella scritta come testo: Markdown (| a | b |), TSV o CSV
        public static List<List<string>> ParseTable(string text)
        {
            text = (text ?? "").Replace("\r\n", "\n").Trim('\n');
            var lines = text.Split('\n');
            var md = lines.Where(l => l.Trim().Length > 0).ToList();
            if (md.Count > 0 && md.All(l => l.TrimStart().StartsWith("|")))
            {
                var rows = new List<List<string>>();
                foreach (var l in md)
                {
                    string t = l.Trim();
                    if (Regex.IsMatch(t, @"^\|?[\s:\-|]+\|?$")) continue;   // riga |---|---|
                    if (t.StartsWith("|")) t = t.Substring(1);
                    if (t.EndsWith("|")) t = t.Substring(0, t.Length - 1);
                    rows.Add(t.Split('|').Select(x => x.Trim().Replace("\\|", "|")).ToList());
                }
                return rows;
            }
            char sep = GuessSeparator(text);
            var res = ParseCsv(text + "\n", sep);
            // CSV con la virgola come separatore (dalle altre app): i decimali hanno il punto, "42.524" non è 42524
            if (sep == ',')
                foreach (var row in res)
                    for (int c = 0; c < row.Count; c++)
                    {
                        double d;
                        string v = row[c].Trim();
                        if (Regex.IsMatch(v, @"^-?\d+\.\d+([eE][-+]?\d+)?$|^-?\d+[eE][-+]?\d+$") && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                            row[c] = Num.ToRaw(d);
                    }
            return res;
        }

        public static void Fill(Sheet s, List<List<string>> rows, int r0, int c0)
        {
            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < rows[r].Count; c++)
                {
                    string v = rows[r][c];
                    if (v.Length > 0) s.Load(r0 + r, c0 + c, new Cell { Raw = v });
                }
        }

        public static Sheet LoadCsv(string path, LoadInfo info)
        {
            Encoding enc;
            string text = ReadText(path, out enc);
            info.Encoding = enc;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            info.Separator = ext == ".tsv" ? '\t' : GuessSeparator(text);
            var s = new Sheet();
            var rows = ParseCsv(text, info.Separator);
            // I numeri di un CSV con la virgola come separatore hanno il punto come decimale: si riscrivono come li scriverebbe l'utente
            bool dotDecimals = info.Separator == ',';
            for (int r = 0; r < rows.Count; r++)
                for (int c = 0; c < rows[r].Count; c++)
                {
                    string v = rows[r][c];
                    if (v.Length == 0) continue;
                    double d;
                    if (dotDecimals && Regex.IsMatch(v.Trim(), @"^-?\d+\.\d+$") && double.TryParse(v.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                        v = Num.ToRaw(d);
                    else if (Formula.IsFormula(v)) v = "'" + v;    // un CSV non contiene formule: "=..." è testo
                    s.Load(r, c, new Cell { Raw = v });
                }
            s.Changed();
            return s;
        }

        // Valori calcolati: un CSV non conserva le formule. Con ";" i decimali hanno la virgola (come l'Excel italiano).
        public static string ToCsv(Sheet s, char sep, bool values)
        {
            if (s.UsedRows == 0 || s.UsedCols == 0) return "";
            return ToCsv(s, new Range(0, 0, s.UsedRows - 1, s.UsedCols - 1), sep, values);
        }

        // Solo le celle di g (oltre l'area usata non c'è niente)
        public static string ToCsv(Sheet s, Range g, char sep, bool values)
        {
            var sb = new StringBuilder();
            var ci = sep == ',' || sep == '\t' ? CultureInfo.InvariantCulture : CultureInfo.CurrentCulture;
            int r2 = Math.Min(g.R2, s.UsedRows - 1), c2 = Math.Min(g.C2, s.UsedCols - 1);
            for (int r = g.R1; r <= r2; r++)
            {
                for (int c = g.C1; c <= c2; c++)
                {
                    if (c > g.C1) sb.Append(sep);
                    string t;
                    if (!values) t = s.Raw(r, c);
                    else
                    {
                        object v;
                        try { v = s.Value(r, c); } catch (CalcError e) { v = new ErrorValue(e.Code); }
                        var x = s.Get(r, c);
                        if (v is double && (x == null || x.Format == null || Num.DateFormat(x.Format) == null)) t = ((double)v).ToString("G15", ci);
                        else t = s.Display(r, c);
                    }
                    if (t.IndexOfAny(new[] { sep, '"', '\n', '\r' }) >= 0) t = "\"" + t.Replace("\"", "\"\"") + "\"";
                    sb.Append(t);
                }
                sb.Append("\r\n");
            }
            return sb.ToString();
        }

        public static void SaveCsv(Sheet s, string path, char sep, Encoding enc)
        {
            WriteSafe(path, f => File.WriteAllText(f, ToCsv(s, sep, true), enc));
        }

        // Scrive su un file temporaneo e poi sostituisce: se qualcosa va storto il file originale resta intatto
        internal static void WriteSafe(string path, Action<string> write)
        {
            string tmp = path + ".new";
            write(tmp);
            if (File.Exists(path)) File.Replace(tmp, path, null);
            else File.Move(tmp, path);
        }

        // ---------- xlsx: lettura ----------

        static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        static readonly XNamespace PR = "http://schemas.openxmlformats.org/package/2006/relationships";

        static readonly Dictionary<int, string> BuiltinFormats = new Dictionary<int, string>
        {
            { 1, "0" }, { 2, "0.00" }, { 3, "#,##0" }, { 4, "#,##0.00" }, { 9, "0%" }, { 10, "0.00%" }, { 11, "0.00E+00" },
            { 14, "dd/mm/yyyy" }, { 15, "d-mmm-yy" }, { 16, "d-mmm" }, { 17, "mmm-yy" }, { 18, "h:mm AM/PM" }, { 19, "h:mm:ss AM/PM" },
            { 20, "h:mm" }, { 21, "h:mm:ss" }, { 22, "dd/mm/yyyy hh:mm" }, { 37, "#,##0 ;(#,##0)" }, { 38, "#,##0 ;[Red](#,##0)" },
            { 39, "#,##0.00;(#,##0.00)" }, { 40, "#,##0.00;[Red](#,##0.00)" }, { 44, "#,##0.00" }, { 45, "mm:ss" }, { 46, "[h]:mm:ss" },
            { 47, "mm:ss.0" }, { 48, "##0.0E+0" },
        };

        static XDocument Xml(ZipArchive z, string name)
        {
            var e = z.GetEntry(name);
            if (e == null) return null;
            using (var st = e.Open()) return XDocument.Load(st);
        }

        static string Text(XElement si)
        {
            if (si == null) return "";
            return string.Concat(si.Descendants(X + "t").Where(t => t.Parent.Name != X + "rPh").Select(t => t.Value));
        }

        public static Sheet LoadXlsx(string path, LoadInfo info)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                var wb = Xml(z, "xl/workbook.xml");
                if (wb == null) throw new InvalidDataException(L.T("Non è un file .xlsx valido.", "This is not a valid .xlsx file."));
                var sheets = wb.Descendants(X + "sheet").ToList();
                info.SheetCount = sheets.Count;
                if (sheets.Count == 0) return new Sheet();
                var rels = Xml(z, "xl/_rels/workbook.xml.rels");
                Func<int, string> targetOf = i =>
                {
                    string rid = (string)sheets[i].Attribute(R + "id");
                    string t = "worksheets/sheet" + (i + 1) + ".xml";
                    if (rels != null)
                    {
                        var rel = rels.Descendants(PR + "Relationship").FirstOrDefault(x => (string)x.Attribute("Id") == rid);
                        if (rel != null) t = (string)rel.Attribute("Target");
                    }
                    return t.StartsWith("/") ? t.Substring(1) : "xl/" + t;
                };
                // il foglio attivo quando il file è stato salvato; se è vuoto, il primo con dei dati
                var order = new List<int>();
                var view = wb.Descendants(X + "workbookView").FirstOrDefault();
                int activeTab = view == null ? 0 : (int?)view.Attribute("activeTab") ?? 0;
                if (activeTab >= 0 && activeTab < sheets.Count) order.Add(activeTab);
                for (int i = 0; i < sheets.Count; i++) if (!order.Contains(i)) order.Add(i);
                int chosen = order[0];
                foreach (int i in order)
                {
                    var e = z.GetEntry(targetOf(i));
                    if (e == null) continue;
                    using (var st = e.Open())
                    using (var xr = XmlReader.Create(st))
                        if (xr.ReadToFollowing("c", X.NamespaceName)) { chosen = i; break; }
                }
                info.SheetName = (string)sheets[chosen].Attribute("name");
                string target = targetOf(chosen);

                var strings = new List<string>();
                var sst = Xml(z, "xl/sharedStrings.xml");
                if (sst != null) strings = sst.Root.Elements(X + "si").Select(Text).ToList();

                var styleFormats = new List<string>();
                var styleFills = new List<int>();
                var styleFonts = new List<int>();
                var styleBold = new List<bool>();
                var styleItalic = new List<bool>();
                var styleNames = new List<string>();
                var styleSizes = new List<double>();
                var styleBorders = new List<int>();
                var styleAligns = new List<int>();
                var styles = Xml(z, "xl/styles.xml");
                if (styles != null)
                {
                    // colori del tema (i colori "del tema" di Excel sono indici in questa tabella, con una sfumatura)
                    var theme = ThemeColors(Xml(z, "xl/theme/theme1.xml"));
                    var fills = new List<int>();
                    var fe0 = styles.Root.Element(X + "fills");
                    if (fe0 != null)
                        foreach (var fl in fe0.Elements(X + "fill"))
                        {
                            var pf = fl.Element(X + "patternFill");
                            bool solid = pf != null && (string)pf.Attribute("patternType") == "solid";
                            fills.Add(solid ? XlsxColor(pf.Element(X + "fgColor"), theme) : 0);
                        }
                    // bordi: ogni <border> diventa i 2 bit per lato di Cell.Borders
                    var borders = new List<int>();
                    var bo0 = styles.Root.Element(X + "borders");
                    if (bo0 != null)
                        foreach (var bo in bo0.Elements(X + "border"))
                        {
                            int v = 0;
                            string[] names = { "top", "right", "bottom", "left" };
                            for (int side = 0; side < 4; side++)
                            {
                                var se = bo.Element(X + names[side]) ?? (side == 1 ? bo.Element(X + "end") : side == 3 ? bo.Element(X + "start") : null);
                                v |= BorderWeight(se == null ? null : (string)se.Attribute("style")) << (side * 2);
                            }
                            borders.Add(v);
                        }
                    var fonts = new List<int>();
                    var bolds = new List<bool>();
                    var italics = new List<bool>();
                    var names0 = new List<string>();
                    var sizes = new List<double>();
                    var fo0 = styles.Root.Element(X + "fonts");
                    if (fo0 != null)
                        foreach (var fo in fo0.Elements(X + "font"))
                        {
                            int col = XlsxColor(fo.Element(X + "color"), theme);
                            fonts.Add(col == unchecked((int)0xFF000000) ? 0 : col);   // nero = il colore normale
                            bolds.Add(On(fo.Element(X + "b")));
                            italics.Add(On(fo.Element(X + "i")));
                            var ne = fo.Element(X + "name");
                            var ze = fo.Element(X + "sz");
                            double pt;
                            names0.Add(ne == null ? null : (string)ne.Attribute("val"));
                            sizes.Add(ze != null && double.TryParse((string)ze.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out pt) ? pt : 0);
                        }
                    var custom = new Dictionary<int, string>();
                    var nf = styles.Root.Element(X + "numFmts");
                    if (nf != null)
                        foreach (var f in nf.Elements(X + "numFmt"))
                            custom[(int)f.Attribute("numFmtId")] = (string)f.Attribute("formatCode");
                    var xfs = styles.Root.Element(X + "cellXfs");
                    if (xfs != null)
                        foreach (var xf in xfs.Elements(X + "xf"))
                        {
                            int id = (int?)xf.Attribute("numFmtId") ?? 0;
                            string code;
                            if (!custom.TryGetValue(id, out code) && !BuiltinFormats.TryGetValue(id, out code)) code = null;
                            styleFormats.Add(code);
                            int fi = (int?)xf.Attribute("fillId") ?? 0, fo = (int?)xf.Attribute("fontId") ?? 0;
                            styleFills.Add(fi >= 0 && fi < fills.Count ? fills[fi] : 0);
                            bool okFont = fo >= 0 && fo < fonts.Count;
                            styleFonts.Add(okFont ? fonts[fo] : 0);
                            styleBold.Add(okFont && bolds[fo]);
                            styleItalic.Add(okFont && italics[fo]);
                            // il primo carattere del file è quello normale
                            styleNames.Add(okFont && names0[fo] != names0[0] ? names0[fo] : null);
                            styleSizes.Add(okFont && sizes[fo] != sizes[0] ? sizes[fo] : 0);
                            int bi = (int?)xf.Attribute("borderId") ?? 0;
                            styleBorders.Add(bi >= 0 && bi < borders.Count ? borders[bi] : 0);
                            var al = xf.Element(X + "alignment");
                            styleAligns.Add(al == null ? 0 : XlsxAlign((string)al.Attribute("horizontal")));
                        }
                }

                var ws = Xml(z, target);
                var s = new Sheet();
                if (ws == null) return s;

                var cols = ws.Root.Element(X + "cols");
                if (cols != null)
                    foreach (var col in cols.Elements(X + "col"))
                    {
                        double w;
                        if (!double.TryParse((string)col.Attribute("width") ?? "", NumberStyles.Float, CultureInfo.InvariantCulture, out w)) continue;
                        int min = (int?)col.Attribute("min") ?? 1, max = Math.Min((int?)col.Attribute("max") ?? min, min + 200);
                        for (int c = min; c <= max; c++) s.ColWidths[c - 1] = (int)Math.Round(w * 7 + 5);
                    }

                // altezze delle righe scelte a mano (quelle senza customHeight Excel le calcola da sé)
                foreach (var row in ws.Descendants(X + "row"))
                {
                    double ht;
                    int rn;
                    string ch = (string)row.Attribute("customHeight") ?? "";
                    if ((ch != "1" && ch != "true") || !int.TryParse((string)row.Attribute("r") ?? "", out rn) || rn < 1 ||
                        !double.TryParse((string)row.Attribute("ht") ?? "", NumberStyles.Float, CultureInfo.InvariantCulture, out ht)) continue;
                    s.RowHeights[rn - 1] = Math.Max(4, (int)Math.Round(ht / 0.75));
                }

                var shared = new Dictionary<string, KeyValuePair<long, string>>();   // si -> (cella, formula) della formula condivisa
                foreach (var c in ws.Descendants(X + "c"))
                {
                    int r, col;
                    if (!Sheet.ParseAddress((string)c.Attribute("r") ?? "", out r, out col)) continue;
                    string t = (string)c.Attribute("t") ?? "n";
                    var ve = c.Element(X + "v");
                    string v = ve == null ? null : ve.Value;
                    var cell = new Cell();
                    int si;
                    if (int.TryParse((string)c.Attribute("s") ?? "", out si) && si >= 0 && si < styleFormats.Count)
                    {
                        string fmt = styleFormats[si];
                        if (fmt != null && fmt != "General" && fmt != "@") cell.Format = fmt;
                        cell.Fill = styleFills[si];
                        cell.Color = styleFonts[si];
                        cell.Bold = styleBold[si];
                        cell.Italic = styleItalic[si];
                        cell.Font = styleNames[si];
                        cell.Size = styleSizes[si];
                        cell.Borders = styleBorders[si];
                        cell.Align = styleAligns[si];
                    }

                    object value = null;
                    if (t == "s") { int i; if (v != null && int.TryParse(v, out i) && i >= 0 && i < strings.Count) value = strings[i]; }
                    else if (t == "inlineStr") value = Text(c.Element(X + "is"));
                    else if (t == "b") value = v == "1";
                    else if (t == "e") value = new ErrorValue(v ?? "#N/A");
                    else if (t == "str") value = v ?? "";
                    else if (v != null) { double d; if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) value = d; }

                    var fe = c.Element(X + "f");
                    string formula = null;
                    if (fe != null)
                    {
                        string ft = (string)fe.Attribute("t");
                        string fsi = (string)fe.Attribute("si");
                        if (fe.Value.Length > 0)
                        {
                            formula = Formula.FromExcel(fe.Value);
                            if (ft == "shared" && fsi != null) shared[fsi] = new KeyValuePair<long, string>(Sheet.Key(r, col), formula);
                        }
                        else if (ft == "shared" && fsi != null && shared.ContainsKey(fsi))
                        {
                            var m = shared[fsi];
                            formula = Formula.Move(m.Value, r - Sheet.KeyRow(m.Key), col - Sheet.KeyCol(m.Key));
                        }
                    }

                    if (formula != null) { cell.Raw = formula; cell.Cached = value; }
                    else if (value is double) cell.Raw = Num.ToRaw((double)value);
                    else if (value is bool) cell.Raw = (bool)value ? "TRUE" : "FALSE";
                    else if (value is ErrorValue) cell.Raw = ((ErrorValue)value).Code;
                    else if (value != null)
                    {
                        string text = (string)value;
                        // un testo che sembrerebbe un numero o una formula resta testo
                        object lit = Sheet.Literal(text);
                        cell.Raw = (lit is string && !Formula.IsFormula(text)) ? text : "'" + text;
                    }
                    Units.FromFile(cell);
                    if (!cell.IsEmpty) s.Load(r, col, cell);
                }
                var mc = ws.Root.Element(X + "mergeCells");
                if (mc != null)
                    foreach (var m in mc.Elements(X + "mergeCell"))
                    {
                        var parts = ((string)m.Attribute("ref") ?? "").Split(':');
                        int r1, c1, r2, c2;
                        if (parts.Length == 2 && Sheet.ParseAddress(parts[0], out r1, out c1) && Sheet.ParseAddress(parts[1], out r2, out c2))
                            s.LoadMerge(new Range(r1, c1, r2, c2));
                    }
                s.Changed();
                return s;
            }
        }

        // Colori del tema nell'ordine degli indici di Excel: 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4-9 accent1-6, 10 hlink, 11 folHlink
        static List<int> ThemeColors(XDocument theme)
        {
            var list = new List<int>();
            if (theme == null) return list;
            XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var scheme = theme.Descendants(A + "clrScheme").FirstOrDefault();
            if (scheme == null) return list;
            foreach (var e in scheme.Elements())
            {
                var srgb = e.Element(A + "srgbClr");
                var sys = e.Element(A + "sysClr");
                string hex = srgb != null ? (string)srgb.Attribute("val") : sys != null ? (string)sys.Attribute("lastClr") : null;
                int v;
                list.Add(hex != null && int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v) ? unchecked((int)0xFF000000) | v : 0);
            }
            // nel file l'ordine è dk1, lt1, dk2, lt2: Excel li numera lt1, dk1, lt2, dk2
            if (list.Count >= 4)
            {
                int t = list[0]; list[0] = list[1]; list[1] = t;
                t = list[2]; list[2] = list[3]; list[3] = t;
            }
            return list;
        }

        // Un colore di Excel (<color rgb=.../>, theme con tint, o uno dei colori indicizzati più comuni); 0 = nessuno o sconosciuto
        static int XlsxColor(XElement e, List<int> theme)
        {
            if (e == null) return 0;
            int v;
            string rgb = (string)e.Attribute("rgb");
            if (rgb != null && rgb.Length >= 6 && int.TryParse(rgb.Substring(rgb.Length - 6), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v))
                return unchecked((int)0xFF000000) | v;
            int col = 0;
            int th;
            if (int.TryParse((string)e.Attribute("theme"), out th) && th >= 0 && th < theme.Count) col = theme[th];
            else
            {
                int ix;
                if (!int.TryParse((string)e.Attribute("indexed"), out ix)) return 0;
                int[] basic = { 0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF };
                if (ix >= 8 && ix < 16) col = unchecked((int)0xFF000000) | basic[ix - 8];
                else if (ix < 8) col = unchecked((int)0xFF000000) | basic[ix];
                else return 0;   // 64 = colore di sistema, gli altri sono rari
            }
            double tint;
            if (col != 0 && double.TryParse((string)e.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out tint) && tint != 0)
                col = Tint(col, tint);
            return col;
        }

        // Sfumatura di Excel: schiarisce (tint > 0) o scurisce (tint < 0) la luminosità
        static int Tint(int argb, double tint)
        {
            var c = System.Drawing.Color.FromArgb(argb);
            double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
            double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
            double h = 0, s = 0, l = (max + min) / 2;
            if (max != min)
            {
                double d = max - min;
                s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
                h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
                h /= 6;
            }
            l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
            Func<double, double, double, double> hue = (p, q, t) =>
            {
                if (t < 0) t += 1;
                if (t > 1) t -= 1;
                if (t < 1 / 6.0) return p + (q - p) * 6 * t;
                if (t < 1 / 2.0) return q;
                if (t < 2 / 3.0) return p + (q - p) * (2 / 3.0 - t) * 6;
                return p;
            };
            if (s == 0) r = g = b = l;
            else
            {
                double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
                r = hue(p, q, h + 1 / 3.0); g = hue(p, q, h); b = hue(p, q, h - 1 / 3.0);
            }
            return System.Drawing.Color.FromArgb((int)Math.Round(r * 255), (int)Math.Round(g * 255), (int)Math.Round(b * 255)).ToArgb();
        }

        // Allineamento orizzontale di Excel -> Cell.Align
        static int XlsxAlign(string h)
        {
            switch (h)
            {
                case "left": case "justify": case "fill": case "distributed": return Cell.AlignLeft;
                case "center": case "centerContinuous": return Cell.AlignCenter;
                case "right": return Cell.AlignRight;
                default: return 0;   // general
            }
        }

        // Stile di un lato del bordo di Excel -> 0 nessuno, 1 sottile, 2 spesso
        static int BorderWeight(string style)
        {
            switch (style)
            {
                case null: case "": case "none": return 0;
                case "thin": case "hair": case "dotted": case "dashed": case "dashDot": case "dashDotDot": return 1;
                default: return 2;   // medium, thick, double, mediumDashed, ...
            }
        }

        // <b/>, <i/>: presenti = sì, tranne val="0" o "false"
        static bool On(XElement e)
        {
            if (e == null) return false;
            string v = (string)e.Attribute("val");
            return v != "0" && v != "false";
        }

        static string RichRuns(Cell c)
        {
            return string.Concat(Rich.Parse(c.Rich).Select(s => "<r><rPr>" + (c.Bold || s.B ? "<b/>" : "") + (c.Italic || s.I ? "<i/>" : "") + "<sz val=\"" + (c.Size == 0 ? 11 : c.Size).ToString("0.##", CultureInfo.InvariantCulture) + "\"/>" +
                (c.Color != 0 ? "<color rgb=\"" + Hex(c.Color) + "\"/>" : "") + "<rFont val=\"" + Esc(c.Font ?? "Calibri") + "\"/>" + (c.Font == null ? "<family val=\"2\"/>" : "") + "</rPr><t xml:space=\"preserve\">" + Esc(s.Text) + "</t></r>").ToArray());
        }

        static string Hex(int argb) { return "FF" + (argb & 0xFFFFFF).ToString("X6"); }
        static string FontKey(Cell x) { return x.Color + (x.Bold ? "b" : "") + (x.Italic ? "i" : "") + x.Size.ToString(CultureInfo.InvariantCulture) + x.Font; }
        static string StyleKey(Cell x) { return (x.Format ?? "") + "\u0001" + x.Fill + "\u0001" + FontKey(x) + "\u0001" + x.Borders + "\u0001" + x.Align + (x.Wrap ? "w" : ""); }
        static bool Styled(Cell x) { return x.Format != null || x.HasStyle; }
        static bool PlainFont(Cell x) { return x.Color == 0 && !x.Bold && !x.Italic && x.Size == 0 && x.Font == null; }

        // ---------- xlsx: scrittura ----------

        internal static string Esc(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if (ch == '<') sb.Append("&lt;");
                else if (ch == '>') sb.Append("&gt;");
                else if (ch == '&') sb.Append("&amp;");
                else if (ch == '"') sb.Append("&quot;");
                else if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') { }   // non ammessi in XML
                else sb.Append(ch);
            }
            return sb.ToString();
        }

        internal static void Entry(ZipArchive z, string name, string content)
        {
            var e = z.CreateEntry(name, CompressionLevel.Optimal);
            using (var st = e.Open())
            using (var w = new StreamWriter(st, new UTF8Encoding(false))) w.Write(content);
        }

        public static void SaveXlsx(Sheet s, string path, string sheetName)
        {
            // formati numerici: 0 = generale; gli altri diventano stili 1, 2, ...
            var all = Units.SaveView(s);   // le unità di misura vanno nel formato numerico
            var formats = all.Select(kv => kv.Value.Format).Where(f => f != null).Distinct().ToList();
            var builtinIds = BuiltinFormats.Where(kv => kv.Key != 14 && kv.Key != 22 && kv.Key != 44).GroupBy(kv => kv.Value).ToDictionary(gr => gr.Key, gr => gr.Min(kv => kv.Key));
            var fmtIds = new List<int>();
            var customXml = new StringBuilder();
            int next = 164;
            foreach (var f in formats)
            {
                int id;
                if (!builtinIds.TryGetValue(f, out id))
                {
                    id = next++;
                    customXml.Append("<numFmt numFmtId=\"" + id + "\" formatCode=\"" + Esc(f) + "\"/>");
                }
                fmtIds.Add(id);
            }
            // stili delle celle: ogni combinazione di formato, sfondo e colore del testo diventa uno stile 1, 2, ...
            var styleList = all.Select(kv => kv.Value).Where(Styled).GroupBy(StyleKey).Select(gr => gr.First()).ToList();
            var styleIndex = new Dictionary<string, int>();
            for (int i = 0; i < styleList.Count; i++) styleIndex[StyleKey(styleList[i])] = i + 1;
            var fillList = styleList.Select(x => x.Fill).Where(f => f != 0).Distinct().ToList();
            // caratteri: colore, grassetto e corsivo insieme (0 = quello normale)
            var fontList = styleList.Where(x => !PlainFont(x)).GroupBy(FontKey).Select(gr => gr.First()).ToList();
            var fontKeys = fontList.Select(FontKey).ToList();
            var borderList = styleList.Select(x => x.Borders).Where(b => b != 0).Distinct().ToList();

            var sheet = new StringBuilder();
            var lay = s.Layout;
            sheet.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            sheet.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            if (s.UsedRows > 0) sheet.Append("<dimension ref=\"A1:" + Sheet.Address(s.UsedRows - 1, Math.Max(0, s.UsedCols - 1)) + "\"/>");
            // sempre: senza sheetViews Excel legge le altezze delle righe più basse (30 punti diventano 24)
            sheet.Append("<sheetViews><sheetView" + (lay != null ? " showGridLines=\"0\"" : "") + " workbookViewId=\"0\"/></sheetViews>");
            if (s.ColWidths.Count > 0)
            {
                sheet.Append("<cols>");
                foreach (var kv in s.ColWidths.OrderBy(kv => kv.Key))
                {
                    double w = Math.Max(1, (kv.Value - 5) / 7.0);
                    sheet.Append("<col min=\"" + (kv.Key + 1) + "\" max=\"" + (kv.Key + 1) + "\" width=\"" + w.ToString("0.##", CultureInfo.InvariantCulture) + "\" customWidth=\"1\"/>");
                }
                sheet.Append("</cols>");
            }
            sheet.Append("<sheetData>");
            var rows = all.GroupBy(kv => Sheet.KeyRow(kv.Key)).ToDictionary(g => g.Key, g => g.ToList());
            if (lay != null) foreach (int r in lay.RowMm.Keys) if (!rows.ContainsKey(r)) rows[r] = new List<KeyValuePair<long, Cell>>();
            foreach (int r in s.RowHeights.Keys) if (!rows.ContainsKey(r)) rows[r] = new List<KeyValuePair<long, Cell>>();
            foreach (var row in rows.OrderBy(g => g.Key))
            {
                double mm;
                int px;
                double? pt = lay != null && lay.RowMm.TryGetValue(row.Key, out mm) ? mm / PageDoc.PtMm : s.RowHeights.TryGetValue(row.Key, out px) ? px * 0.75 : (double?)null;
                sheet.Append("<row r=\"" + (row.Key + 1) + "\"" + (pt != null
                    ? " ht=\"" + pt.Value.ToString("0.##", CultureInfo.InvariantCulture) + "\" customHeight=\"1\"" : "") + ">");
                foreach (var kv in row.Value.OrderBy(kv => Sheet.KeyCol(kv.Key)))
                {
                    int r = row.Key, c = Sheet.KeyCol(kv.Key);
                    var cell = kv.Value;
                    string attrs = " r=\"" + Sheet.Address(r, c) + "\"";
                    if (Styled(cell)) attrs += " s=\"" + styleIndex[StyleKey(cell)] + "\"";
                    object v;
                    try { v = s.Value(r, c); } catch (CalcError e) { v = new ErrorValue(e.Code); }
                    string f = Formula.IsFormula(cell.Raw) ? Formula.ToExcel(cell.Raw) : null;
                    string fx = f == null ? "" : "<f>" + Esc(f) + "</f>";
                    if (v is ErrorValue && ((ErrorValue)v).Code == Sheet.Pending) v = f == null ? null : v;
                    if (v is Qty) v = ((Qty)v).V;
                    if (v == null)
                    {
                        sheet.Append("<c" + attrs + ">" + fx + "</c>");
                    }
                    else if (v is double)
                        sheet.Append("<c" + attrs + ">" + fx + "<v>" + ((double)v).ToString("R", CultureInfo.InvariantCulture) + "</v></c>");
                    else if (v is bool)
                        sheet.Append("<c" + attrs + " t=\"b\">" + fx + "<v>" + ((bool)v ? "1" : "0") + "</v></c>");
                    else if (v is ErrorValue)
                    {
                        string code = ((ErrorValue)v).Code;
                        bool excelErr = Regex.IsMatch(code, @"^#(REF!|VALUE!|DIV/0!|NAME\?|N/A|NUM!|NULL!)$");
                        if (excelErr) sheet.Append("<c" + attrs + " t=\"e\">" + fx + "<v>" + Esc(code) + "</v></c>");
                        else sheet.Append("<c" + attrs + ">" + fx + "</c>");
                    }
                    else if (fx.Length > 0)
                        sheet.Append("<c" + attrs + " t=\"str\">" + fx + "<v>" + Esc(v.ToString()) + "</v></c>");
                    else
                        sheet.Append("<c" + attrs + " t=\"inlineStr\"><is>" + (cell.Rich == null ? "<t xml:space=\"preserve\">" + Esc(v.ToString()) + "</t>" : RichRuns(cell)) + "</is></c>");
                }
                sheet.Append("</row>");
            }
            sheet.Append("</sheetData>");
            if (s.Merges.Count > 0)
            {
                sheet.Append("<mergeCells count=\"" + s.Merges.Count + "\">");
                foreach (var m in s.Merges) sheet.Append("<mergeCell ref=\"" + Sheet.Address(m.R1, m.C1) + ":" + Sheet.Address(m.R2, m.C2) + "\"/>");
                sheet.Append("</mergeCells>");
            }
            if (lay != null) sheet.Append(lay.XlsxTail());
            sheet.Append("</worksheet>");

            var stylesXml = new StringBuilder();
            stylesXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            if (customXml.Length > 0) stylesXml.Append("<numFmts count=\"" + (next - 164) + "\">" + customXml + "</numFmts>");
            stylesXml.Append("<fonts count=\"" + (fontList.Count + 1) + "\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font>");
            foreach (var x in fontList)
                stylesXml.Append("<font>" + (x.Bold ? "<b/>" : "") + (x.Italic ? "<i/>" : "") + "<sz val=\"" + (x.Size == 0 ? 11 : x.Size).ToString("0.##", CultureInfo.InvariantCulture) + "\"/>" +
                    (x.Color != 0 ? "<color rgb=\"" + Hex(x.Color) + "\"/>" : "") + "<name val=\"" + Esc(x.Font ?? "Calibri") + "\"/>" + (x.Font == null ? "<family val=\"2\"/>" : "") + "</font>");
            stylesXml.Append("</fonts>");
            stylesXml.Append("<fills count=\"" + (fillList.Count + 2) + "\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>");
            foreach (int col in fillList) stylesXml.Append("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + Hex(col) + "\"/><bgColor indexed=\"64\"/></patternFill></fill>");
            stylesXml.Append("</fills>");
            stylesXml.Append("<borders count=\"" + (borderList.Count + 1) + "\"><border><left/><right/><top/><bottom/><diagonal/></border>");
            foreach (int b in borderList)
            {
                // nell'ordine dello schema: left, right, top, bottom
                stylesXml.Append("<border>");
                foreach (var side in new[] { Sheet.Left, Sheet.Right, Sheet.Top, Sheet.Bottom })
                {
                    string tag = side == Sheet.Left ? "left" : side == Sheet.Right ? "right" : side == Sheet.Top ? "top" : "bottom";
                    int w = (b >> (side * 2)) & 3;
                    stylesXml.Append(w == 0 ? "<" + tag + "/>" : "<" + tag + " style=\"" + (w == 1 ? "thin" : "medium") + "\"><color indexed=\"64\"/></" + tag + ">");
                }
                stylesXml.Append("<diagonal/></border>");
            }
            stylesXml.Append("</borders>");
            stylesXml.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
            stylesXml.Append("<cellXfs count=\"" + (styleList.Count + 1) + "\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
            foreach (var x in styleList)
            {
                int numId = x.Format == null ? 0 : fmtIds[formats.IndexOf(x.Format)];
                int fontId = PlainFont(x) ? 0 : fontKeys.IndexOf(FontKey(x)) + 1, fillId = x.Fill == 0 ? 0 : fillList.IndexOf(x.Fill) + 2;
                stylesXml.Append("<xf numFmtId=\"" + numId + "\" fontId=\"" + fontId + "\" fillId=\"" + fillId + "\" borderId=\"" + (x.Borders == 0 ? 0 : borderList.IndexOf(x.Borders) + 1) + "\" xfId=\"0\"" +
                    (x.Format != null ? " applyNumberFormat=\"1\"" : "") + (!PlainFont(x) ? " applyFont=\"1\"" : "") + (x.Fill != 0 ? " applyFill=\"1\"" : "") + (x.Borders != 0 ? " applyBorder=\"1\"" : "") +
                    (x.Align != 0 || x.Size != 0 || x.Wrap ? " applyAlignment=\"1\"><alignment" + (x.Align == 0 ? "" : " horizontal=\"" + (x.Align == Cell.AlignLeft ? "left" : x.Align == Cell.AlignCenter ? "center" : "right") + "\"") +
                        (x.Wrap ? " vertical=\"top\" wrapText=\"1\"" : x.Size != 0 ? " vertical=\"center\"" : "") + "/></xf>" : "/>"));
            }
            stylesXml.Append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");

            string name = Regex.Replace(string.IsNullOrEmpty(sheetName) ? "Foglio1" : sheetName, @"[\[\]\*\?/\\:]", "_");
            if (name.Length > 31) name = name.Substring(0, 31);

            WriteSafe(path, file =>
            {
                using (var fs = new FileStream(file, FileMode.Create, FileAccess.Write))
                using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    Entry(z, "[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" + (lay == null ? "" : lay.XlsxTypes()) +
                        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                        "</Types>");
                    Entry(z, "_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");
                    Entry(z, "xl/workbook.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"" + Esc(name) + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets><calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/></workbook>");
                    Entry(z, "xl/_rels/workbook.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                        "</Relationships>");
                    Entry(z, "xl/worksheets/sheet1.xml", sheet.ToString());
                    Entry(z, "xl/styles.xml", stylesXml.ToString());
                    if (lay != null) lay.XlsxParts(z);
                }
            });
        }
    }
}
