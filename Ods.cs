// File OpenDocument (.ods, LibreOffice Calc): uno zip con content.xml. Si legge e si scrive a mano, come l'.xlsx.
// Lettura: il foglio attivo (o il primo con dati), valori, formule (convertite dalla sintassi OpenFormula "of:=SUM([.A1:.A3])"),
// formati numerici e larghezza delle colonne. Scrittura: un foglio con valori, formule, formati e larghezze.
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
    static class Ods
    {
        static readonly XNamespace Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        static readonly XNamespace TextNs = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        static readonly XNamespace Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
        static readonly XNamespace NumberNs = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
        static readonly XNamespace Config = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";

        const int MaxRepeat = 5000;     // celle ripetute con un contenuto: oltre non è un dato vero

        // ---------- lettura ----------

        static XDocument Xml(ZipArchive z, string name)
        {
            var e = z.GetEntry(name);
            if (e == null) return null;
            using (var st = e.Open()) return XDocument.Load(st);
        }

        public static Sheet Load(string path, LoadInfo info)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                var content = Xml(z, "content.xml");
                if (content == null) throw new InvalidDataException(L.T("Non è un file .ods valido.", "This is not a valid .ods file."));
                var sheet = content.Descendants(Office + "spreadsheet").FirstOrDefault();
                var tables = sheet == null ? new List<XElement>() : sheet.Elements(Table + "table").ToList();
                info.SheetCount = tables.Count;
                if (tables.Count == 0) return new Sheet();

                // il foglio attivo quando il file è stato salvato; se è vuoto, il primo con dei dati
                string activeName = null;
                var settings = Xml(z, "settings.xml");
                if (settings != null)
                {
                    var it = settings.Descendants(Config + "config-item").FirstOrDefault(x => (string)x.Attribute(Config + "name") == "ActiveTable");
                    if (it != null) activeName = it.Value;
                }
                var order = new List<XElement>();
                var act = tables.FirstOrDefault(t => (string)t.Attribute(Table + "name") == activeName);
                if (act != null) order.Add(act);
                order.AddRange(tables.Where(t => t != act));
                var chosen = order.FirstOrDefault(HasData) ?? order[0];
                info.SheetName = (string)chosen.Attribute(Table + "name");

                var styles = new StyleMap(content, Xml(z, "styles.xml"));
                return ReadTable(chosen, styles);
            }
        }

        static bool HasData(XElement table)
        {
            return table.Descendants(Table + "table-cell").Any(c => c.Attribute(Office + "value-type") != null || c.Attribute(Table + "formula") != null || c.Element(TextNs + "p") != null);
        }

        static Sheet ReadTable(XElement table, StyleMap styles)
        {
            var s = new Sheet();

            // colonne: larghezza e stile predefinito delle celle
            var colStyle = new Dictionary<int, string>();
            int col = 0;
            foreach (var c in table.Descendants(Table + "table-column"))
            {
                int rep = Math.Min(Rep(c, "number-columns-repeated"), 1024);
                int w = styles.ColumnWidth((string)c.Attribute(Table + "style-name"));
                string def = (string)c.Attribute(Table + "default-cell-style-name");
                for (int i = 0; i < rep && col < Sheet.MaxCols; i++, col++)
                {
                    if (w > 0) s.ColWidths[col] = w;
                    if (def != null) colStyle[col] = def;
                }
            }

            int row = 0;
            foreach (var r in table.Descendants(Table + "table-row"))
            {
                int rowRep = Rep(r, "number-rows-repeated");
                int ht = styles.RowHeight((string)r.Attribute(Table + "style-name"));
                if (ht > 0) for (int k = 0; k < Math.Min(rowRep, 1000) && row + k < Sheet.MaxRows; k++) s.RowHeights[row + k] = ht;
                var cells = r.Elements().Where(e => e.Name == Table + "table-cell" || e.Name == Table + "covered-table-cell").ToList();
                // una cella vuota conta se ha colori, grassetto/corsivo, bordi o allineamento (solo il suo stile, non quello della colonna: sarebbero migliaia di celle)
                Func<XElement, bool> used = e => HasContent(e) || Spanned(e) || styles.Styled((string)e.Attribute(Table + "style-name"));
                bool any = cells.Any(used);
                if (!any) { row += rowRep; if (row >= Sheet.MaxRows) break; continue; }
                // righe solo colorate (es. un'intera colonna colorata): al massimo 1000
                int rowMax = cells.Any(HasContent) ? MaxRepeat : 1000, rowStart = row;
                for (int k = 0; k < Math.Min(rowRep, rowMax) && row < Sheet.MaxRows; k++, row++)
                {
                    int c = 0;
                    foreach (var e in cells)
                    {
                        int rep = Rep(e, "number-columns-repeated");
                        if (!used(e)) { c += rep; continue; }
                        int colMax = HasContent(e) ? MaxRepeat : 256, colStart = c;   // celle solo colorate: al massimo 256 per riga
                        if (Spanned(e))
                            s.LoadMerge(new Range(row, c, row + Rep(e, "number-rows-spanned") - 1, c + Rep(e, "number-columns-spanned") - 1));
                        for (int i = 0; i < Math.Min(rep, colMax) && c < Sheet.MaxCols; i++, c++)
                        {
                            string st = (string)e.Attribute(Table + "style-name");
                            if (st == null) colStyle.TryGetValue(c, out st);
                            var cell = ReadCell(e, styles.Format(st));
                            if (cell != null)
                            {
                                cell.Fill = styles.Fill(st);
                                cell.Color = styles.TextColor(st);
                                cell.Bold = styles.Bold(st);
                                cell.Italic = styles.Italic(st);
                                cell.Font = styles.Font(st);
                                cell.Size = styles.Size(st);
                                cell.Borders = styles.Borders(st);
                                cell.Align = styles.Align(st);
                                if (!cell.IsEmpty) s.Load(row, c, cell);
                            }
                        }
                        c = colStart + rep;   // le ripetizioni non lette non spostano le celle che seguono
                    }
                }
                row = rowStart + rowRep;
                if (row >= Sheet.MaxRows) break;
            }
            s.Changed();
            return s;
        }

        static bool Spanned(XElement e) { return Rep(e, "number-columns-spanned") > 1 || Rep(e, "number-rows-spanned") > 1; }

        static int Rep(XElement e, string attr)
        {
            int n;
            return int.TryParse((string)e.Attribute(Table + attr), out n) && n > 0 ? n : 1;
        }

        static bool HasContent(XElement e)
        {
            return e.Attribute(Office + "value-type") != null || e.Attribute(Table + "formula") != null || e.Elements(TextNs + "p").Any();
        }

        static Cell ReadCell(XElement e, string fmt)
        {
            var cell = new Cell();
            string type = (string)e.Attribute(Office + "value-type") ?? (e.Elements(TextNs + "p").Any() ? "string" : null);
            object value = null;
            string defFmt = null;
            switch (type)
            {
                case "float": case "percentage": case "currency":
                    {
                        double d;
                        if (double.TryParse((string)e.Attribute(Office + "value") ?? "", NumberStyles.Float, CultureInfo.InvariantCulture, out d)) value = d;
                        if (type == "percentage") defFmt = "0%";
                        else if (type == "currency") defFmt = "#,##0.00 €";
                        break;
                    }
                case "date":
                    {
                        DateTime dt;
                        string v = (string)e.Attribute(Office + "date-value") ?? "";
                        if (DateTime.TryParse(v, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) value = dt.ToOADate();
                        defFmt = v.Contains("T") ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
                        break;
                    }
                case "time":
                    {
                        try { value = XmlConvert.ToTimeSpan((string)e.Attribute(Office + "time-value") ?? "").TotalDays; } catch { }
                        defFmt = "hh:mm:ss";
                        break;
                    }
                case "boolean":
                    value = ((string)e.Attribute(Office + "boolean-value") ?? "") == "true";
                    break;
                case "string":
                    value = (string)e.Attribute(Office + "string-value") ?? Text(e);
                    break;
            }

            string f = (string)e.Attribute(Table + "formula");
            if (f != null)
            {
                string conv = FromOdf(f);
                if (conv != null) { cell.Raw = conv; cell.Cached = value; }
                else f = null;
            }
            if (f == null)
            {
                if (value is double) cell.Raw = Num.ToRaw((double)value);
                else if (value is bool) cell.Raw = (bool)value ? "TRUE" : "FALSE";
                else if (value != null)
                {
                    string text = (string)value;
                    object lit = Sheet.Literal(text);
                    cell.Raw = (lit is string && !Formula.IsFormula(text)) ? text : "'" + text;
                }
            }
            if (type == "float" || type == "percentage" || type == "currency" || type == "date" || type == "time")
                cell.Format = fmt ?? defFmt;
            Units.FromFile(cell);
            return cell;
        }

        // Testo dei paragrafi <text:p>, con spazi (<text:s c="3"/>), tabulazioni, a capo e testo formattato
        static string Text(XElement cell)
        {
            var sb = new StringBuilder();
            bool first = true;
            foreach (var p in cell.Elements(TextNs + "p"))
            {
                if (!first) sb.Append('\n');
                first = false;
                AppendText(p, sb);
            }
            return sb.ToString();
        }

        static void AppendText(XElement e, StringBuilder sb)
        {
            foreach (var n in e.Nodes())
            {
                var t = n as XText;
                if (t != null) { sb.Append(t.Value); continue; }
                var x = n as XElement;
                if (x == null) continue;
                if (x.Name == TextNs + "s") { int c; sb.Append(' ', int.TryParse((string)x.Attribute(TextNs + "c"), out c) && c > 0 ? Math.Min(c, 1000) : 1); }
                else if (x.Name == TextNs + "tab") sb.Append('\t');
                else if (x.Name == TextNs + "line-break") sb.Append('\n');
                else if (x.Name.Namespace == Office && x.Name.LocalName == "annotation") { }
                else AppendText(x, sb);
            }
        }

        // ---------- formule OpenFormula <-> CorbolCalc ----------

        // "of:=SUM([.A1:.B3];[.C1])" -> "=SUM(A1:B3,C1)". null se usa altri fogli o file (si tiene il valore).
        public static string FromOdf(string f)
        {
            int colon = f.IndexOf(':');
            if (colon > 0 && colon < 8 && Regex.IsMatch(f.Substring(0, colon), "^[a-z]+$")) f = f.Substring(colon + 1);
            if (!f.StartsWith("=")) return null;
            var sb = new StringBuilder();
            bool q = false;
            for (int i = 0; i < f.Length; i++)
            {
                char ch = f[i];
                if (ch == '"') { q = !q; sb.Append(ch); continue; }
                if (q) { sb.Append(ch); continue; }
                if (ch == '[')
                {
                    int j = f.IndexOf(']', i);
                    if (j < 0) return null;
                    string inner = f.Substring(i + 1, j - i - 1);
                    // [.A1], [.A1:.B3], [.$A$1]; con il nome di un foglio ([$Foglio2.A1]) o di un file non si può
                    var parts = inner.Split(':');
                    var outp = new List<string>();
                    foreach (var p in parts)
                    {
                        if (!p.StartsWith(".")) return null;
                        outp.Add(p.Substring(1));
                    }
                    sb.Append(string.Join(":", outp.ToArray()));
                    i = j;
                    continue;
                }
                if (ch == ';') { sb.Append(','); continue; }
                sb.Append(ch);
            }
            string res = sb.ToString();
            res = Regex.Replace(res, @"\b(COM\.MICROSOFT|ORG\.OPENOFFICE|ORG\.LIBREOFFICE)\.", "");
            return res;
        }

        // ---------- scrittura ----------

        internal static string Esc(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if (ch == '<') sb.Append("&lt;");
                else if (ch == '>') sb.Append("&gt;");
                else if (ch == '&') sb.Append("&amp;");
                else if (ch == '"') sb.Append("&quot;");
                else if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') { }
                else sb.Append(ch);
            }
            return sb.ToString();
        }

        // Testo di una cella come paragrafi: le righe diventano <text:p>, gli spazi doppi <text:s/>
        // Paragrafi con parole in grassetto o corsivo (Rich.cs); style dà il nome dello stile
        internal static string RichParagraphs(string s, Func<bool, bool, string> style)
        {
            return string.Concat(Rich.Lines(s.Replace("\r\n", "\n")).Select(line => "<text:p>" + string.Concat(Rich.Parse(line).Select(x =>
            {
                string t = Paragraphs(x.Text);
                t = t.Substring(8, t.Length - 17);      // senza <text:p>
                return x.B || x.I ? "<text:span text:style-name=\"" + style(x.B, x.I) + "\">" + t + "</text:span>" : t;
            }).ToArray()) + "</text:p>").ToArray());
        }

        internal static string RichProps(bool b, bool i) { return "<style:text-properties" + (b ? " fo:font-weight=\"bold\"" : "") + (i ? " fo:font-style=\"italic\"" : "") + "/>"; }

        internal static string Paragraphs(string s)
        {
            var sb = new StringBuilder();
            foreach (var line in s.Replace("\r\n", "\n").Split('\n'))
            {
                string t = Esc(line).Replace("\t", "<text:tab/>");
                t = Regex.Replace(t, "  +", m => " <text:s text:c=\"" + (m.Length - 1) + "\"/>");
                if (t.StartsWith(" ")) t = "<text:s/>" + t.Substring(1);
                sb.Append("<text:p>").Append(t).Append("</text:p>");
            }
            return sb.ToString();
        }

        public static void Save(Sheet s, string path, string sheetName)
        {
            var ci = CultureInfo.InvariantCulture;
            var lay = s.Layout;

            // stili: colonne (larghezza) e celle (formato numerico e colori)
            var all = Units.SaveView(s);   // le unità di misura vanno nel formato numerico
            var formats = all.Select(kv => kv.Value.Format).Where(f => f != null).Distinct().ToList();
            var cellStyles = all.Select(kv => kv.Value).Where(Styled).GroupBy(StyleKey).Select(gr => gr.First()).ToList();
            var styleIndex = new Dictionary<string, int>();
            for (int i = 0; i < cellStyles.Count; i++) styleIndex[StyleKey(cellStyles[i])] = i + 1;
            var auto = new StringBuilder();
            var widths = s.ColWidths.Values.Distinct().ToList();
            foreach (int k in new[] { 1, 2, 3 })
                auto.Append("<style:style style:name=\"t" + ((k & 1) != 0 ? "B" : "") + ((k & 2) != 0 ? "I" : "") + "\" style:family=\"text\">" + RichProps((k & 1) != 0, (k & 2) != 0) + "</style:style>");
            auto.Append("<style:style style:name=\"co0\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"" + Cm(90) + "\"/></style:style>");
            for (int i = 0; i < widths.Count; i++)
                auto.Append("<style:style style:name=\"co" + (i + 1) + "\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"" + Cm(widths[i]) + "\"/></style:style>");
            foreach (int h in s.RowHeights.Values.Distinct())
                auto.Append("<style:style style:name=\"ro" + h + "\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"" + Cm(h) + "\" style:use-optimal-row-height=\"false\"/></style:style>");
            for (int i = 0; i < formats.Count; i++) auto.Append(DataStyle("N" + (i + 1), formats[i]));
            for (int i = 0; i < cellStyles.Count; i++)
            {
                var x = cellStyles[i];
                auto.Append("<style:style style:name=\"ce" + (i + 1) + "\" style:family=\"table-cell\" style:parent-style-name=\"Default\"" +
                    (x.Format != null ? " style:data-style-name=\"N" + (formats.IndexOf(x.Format) + 1) + "\"" : "") + ">");
                if (x.Fill != 0 || x.Borders != 0 || x.Align != 0 || x.Size != 0 || x.Wrap)
                {
                    auto.Append("<style:table-cell-properties" + (x.Fill != 0 ? " fo:background-color=\"" + Hex(x.Fill) + "\"" : "") +
                                (x.Align != 0 ? " style:text-align-source=\"fix\"" : "") +
                                (x.Wrap ? " fo:wrap-option=\"wrap\" style:vertical-align=\"top\"" : x.Size != 0 ? " style:vertical-align=\"middle\"" : ""));
                    string[] names = { "top", "right", "bottom", "left" };
                    for (int side = 0; side < 4; side++)
                    {
                        int w = x.Border(side);
                        if (w != 0) auto.Append(" fo:border-" + names[side] + "=\"" + (w == 1 ? "0.74pt" : "2.5pt") + " solid #000000\"");
                    }
                    auto.Append("/>");
                }
                if (x.Align != 0)
                    auto.Append("<style:paragraph-properties fo:text-align=\"" + (x.Align == Cell.AlignLeft ? "start" : x.Align == Cell.AlignCenter ? "center" : "end") + "\"/>");
                if (x.Color != 0 || x.Bold || x.Italic || x.Size != 0 || x.Font != null)
                    auto.Append("<style:text-properties" + (x.Font != null ? " fo:font-family=\"" + Esc(x.Font) + "\"" : "") + (x.Size != 0 ? " fo:font-size=\"" + x.Size.ToString("0.##", ci) + "pt\"" : "") + (x.Color != 0 ? " fo:color=\"" + Hex(x.Color) + "\"" : "") +
                        (x.Bold ? " fo:font-weight=\"bold\" style:font-weight-asian=\"bold\" style:font-weight-complex=\"bold\"" : "") +
                        (x.Italic ? " fo:font-style=\"italic\" style:font-style-asian=\"italic\" style:font-style-complex=\"italic\"" : "") + "/>");
                auto.Append("</style:style>");
            }

            var body = new StringBuilder();
            string name = string.IsNullOrEmpty(sheetName) ? "Foglio1" : sheetName;
            body.Append("<table:table table:name=\"" + Esc(name) + "\"" + (lay != null ? " table:style-name=\"ta1\"" : "") + ">");
            if (lay != null) { auto.Append(lay.OdsStyles()); body.Append(lay.OdsShapes()); }
            int cols = Math.Max(1, Math.Max(s.UsedCols, s.ColWidths.Count == 0 ? 0 : s.ColWidths.Keys.Max() + 1));
            if (s.Merges.Count > 0) cols = Math.Max(cols, s.Merges.Max(m => m.C2) + 1);
            for (int c = 0; c < cols; )
            {
                int w;
                string st = s.ColWidths.TryGetValue(c, out w) ? "co" + (widths.IndexOf(w) + 1) : "co0";
                int n = 1;
                while (c + n < cols)
                {
                    int w2;
                    string st2 = s.ColWidths.TryGetValue(c + n, out w2) ? "co" + (widths.IndexOf(w2) + 1) : "co0";
                    if (st2 != st) break;
                    n++;
                }
                body.Append("<table:table-column table:style-name=\"" + st + "\"" + (n > 1 ? " table:number-columns-repeated=\"" + n + "\"" : "") + "/>");
                c += n;
            }

            var byRow = all.GroupBy(kv => Sheet.KeyRow(kv.Key)).ToDictionary(g => g.Key, g => g.ToDictionary(kv => Sheet.KeyCol(kv.Key), kv => kv.Value));
            // celle unite: la prima ha number-columns/rows-spanned, le altre sono covered-table-cell
            var spans = new Dictionary<long, Range>();
            var covered = new HashSet<long>();
            foreach (var m in s.Merges)
            {
                spans[Sheet.Key(m.R1, m.C1)] = m;
                for (int r = m.R1; r <= m.R2; r++)
                    for (int c = m.C1; c <= m.C2; c++)
                        if (r != m.R1 || c != m.C1) covered.Add(Sheet.Key(r, c));
            }
            var rowsUsed = new SortedSet<int>(byRow.Keys);
            foreach (var m in s.Merges) for (int r = m.R1; r <= m.R2; r++) rowsUsed.Add(r);
            if (lay != null) foreach (int r in lay.RowMm.Keys) rowsUsed.Add(r);
            foreach (int r in s.RowHeights.Keys) rowsUsed.Add(r);
            int lastRow = -1;
            foreach (int r in rowsUsed)
            {
                if (r > lastRow + 1) body.Append("<table:table-row table:number-rows-repeated=\"" + (r - lastRow - 1) + "\"><table:table-cell table:number-columns-repeated=\"" + cols + "\"/></table:table-row>");
                int rh;
                body.Append(lay != null && lay.RowMm.ContainsKey(r) ? "<table:table-row table:style-name=\"rr" + r + "\">" :
                            s.RowHeights.TryGetValue(r, out rh) ? "<table:table-row table:style-name=\"ro" + rh + "\">" : "<table:table-row>");
                Dictionary<int, Cell> row;
                if (!byRow.TryGetValue(r, out row)) row = new Dictionary<int, Cell>();
                var colsUsed = new SortedSet<int>(row.Keys);
                foreach (var m in s.Merges)
                    if (r >= m.R1 && r <= m.R2) for (int c = m.C1; c <= m.C2; c++) colsUsed.Add(c);
                int lastCol = -1;
                foreach (int c in colsUsed)
                {
                    if (c > lastCol + 1) body.Append("<table:table-cell" + (c - lastCol - 1 > 1 ? " table:number-columns-repeated=\"" + (c - lastCol - 1) + "\"" : "") + "/>");
                    long k = Sheet.Key(r, c);
                    if (covered.Contains(k)) body.Append("<table:covered-table-cell/>");
                    else
                    {
                        Cell cell;
                        if (!row.TryGetValue(c, out cell)) cell = new Cell();
                        string xml = CellXml(s, r, c, cell, styleIndex);
                        Range m;
                        if (spans.TryGetValue(k, out m))
                            xml = "<table:table-cell table:number-columns-spanned=\"" + m.Cols + "\" table:number-rows-spanned=\"" + m.Rows + "\"" + xml.Substring("<table:table-cell".Length);
                        body.Append(xml);
                    }
                    lastCol = c;
                }
                if (colsUsed.Count == 0) body.Append("<table:table-cell/>");
                body.Append("</table:table-row>");
                lastRow = r;
            }
            if (lastRow < 0) body.Append("<table:table-row><table:table-cell/></table:table-row>");
            body.Append("</table:table>");

            const string ns = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
                "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
                "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" " +
                "xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" " +
                "xmlns:of=\"urn:oasis:names:tc:opendocument:xmlns:of:1.2\" office:version=\"1.3\"";
            string content = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content " + ns + ">" +
                "<office:automatic-styles>" + auto + "</office:automatic-styles>" +
                "<office:body><office:spreadsheet>" + body + "</office:spreadsheet></office:body></office:document-content>";
            string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles " + ns + ">" +
                "<office:styles><style:style style:name=\"Default\" style:family=\"table-cell\"/></office:styles>" + (lay == null ? "" : lay.OdsMaster()) + "</office:document-styles>";
            string manifest = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" +
                "<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\">" +
                "<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.3\" manifest:media-type=\"application/vnd.oasis.opendocument.spreadsheet\"/>" +
                "<manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/>" +
                "<manifest:file-entry manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\"/>" +
                "<manifest:file-entry manifest:full-path=\"meta.xml\" manifest:media-type=\"text/xml\"/>" + (lay == null ? "" : lay.OdsManifest()) +
                "</manifest:manifest>";
            string meta = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-meta xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" " +
                "xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" office:version=\"1.3\"><office:meta><meta:generator>CorbolCalc/" + AppVersion.Text +
                "</meta:generator></office:meta></office:document-meta>";

            string tmp = path + ".new";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            {
                var zip = new ZipWriter(fs);
                // "mimetype" deve essere il primo file, non compresso: così i programmi riconoscono il formato
                zip.Add("mimetype", Encoding.ASCII.GetBytes("application/vnd.oasis.opendocument.spreadsheet"), false);
                zip.Add("content.xml", Encoding.UTF8.GetBytes(content), true);
                zip.Add("styles.xml", Encoding.UTF8.GetBytes(styles), true);
                zip.Add("meta.xml", Encoding.UTF8.GetBytes(meta), true);
                if (lay != null) lay.OdsParts(zip);
                zip.Add("META-INF/manifest.xml", Encoding.UTF8.GetBytes(manifest), true);
                zip.Finish();
            }
            if (File.Exists(path)) File.Replace(tmp, path, null);
            else File.Move(tmp, path);
        }

        static string Cm(int px) { return (px * 2.54 / 96).ToString("0.###", CultureInfo.InvariantCulture) + "cm"; }

        static string Hex(int argb) { return "#" + (argb & 0xFFFFFF).ToString("x6"); }
        static string StyleKey(Cell x) { return (x.Format ?? "") + "\u0001" + x.Fill + "\u0001" + x.Color + (x.Bold ? "b" : "") + (x.Italic ? "i" : "") + "\u0001" + x.Borders + "\u0001" + x.Align + "\u0001" + x.Size.ToString(CultureInfo.InvariantCulture) + x.Font + (x.Wrap ? "w" : ""); }
        static bool Styled(Cell x) { return x.Format != null || x.HasStyle; }

        static string CellXml(Sheet s, int r, int c, Cell cell, Dictionary<string, int> styleIndex)
        {
            var ci = CultureInfo.InvariantCulture;
            string attrs = Styled(cell) ? " table:style-name=\"ce" + styleIndex[StyleKey(cell)] + "\"" : "";
            object v;
            try { v = s.Value(r, c); } catch (CalcError e) { v = new ErrorValue(e.Code); }
            string f = Formula.IsFormula(cell.Raw) ? Formula.ToOdf(cell.Raw) : null;
            if (f != null) attrs += " table:formula=\"of:=" + Esc(f) + "\"";
            if (v is ErrorValue && f == null) v = ((ErrorValue)v).Code == Sheet.Pending ? null : (object)((ErrorValue)v).Code;
            if (v is Qty) v = ((Qty)v).V;
            if (v == null) return "<table:table-cell" + attrs + "/>";
            string shown = s.Display(r, c);
            if (v is double)
            {
                double d = (double)v;
                string date = cell.Format == null ? null : Num.DateFormat(cell.Format);
                if (date != null && d > -657435 && d < 2958466)
                {
                    var dt = DateTime.FromOADate(d);
                    return "<table:table-cell" + attrs + " office:value-type=\"date\" office:date-value=\"" + dt.ToString(dt.TimeOfDay.Ticks == 0 ? "yyyy-MM-dd" : "yyyy-MM-ddTHH:mm:ss", ci) + "\">" + Paragraphs(shown) + "</table:table-cell>";
                }
                string type = cell.Format != null && cell.Format.Contains("%") ? "percentage" : "float";
                return "<table:table-cell" + attrs + " office:value-type=\"" + type + "\" office:value=\"" + d.ToString("R", ci) + "\">" + Paragraphs(shown) + "</table:table-cell>";
            }
            if (v is bool)
                return "<table:table-cell" + attrs + " office:value-type=\"boolean\" office:boolean-value=\"" + ((bool)v ? "true" : "false") + "\">" + Paragraphs(shown) + "</table:table-cell>";
            if (v is ErrorValue)
                return "<table:table-cell" + attrs + "/>";
            return "<table:table-cell" + attrs + " office:value-type=\"string\">" + (cell.Rich != null ? RichParagraphs(cell.Rich, (b, i) => "t" + (b ? "B" : "") + (i ? "I" : "")) : Paragraphs(v.ToString())) + "</table:table-cell>";
        }

        // Formato in stile Excel -> stile dei numeri OpenDocument
        static string DataStyle(string name, string fmt)
        {
            string date = Num.DateFormat(fmt);
            var sb = new StringBuilder();
            if (date != null)
            {
                sb.Append("<number:date-style style:name=\"" + name + "\">");
                string src = Regex.Replace(fmt, @"\[[^\]]*\]", "");
                int i = 0;
                bool lastHour = false;
                while (i < src.Length)
                {
                    char lo = char.ToLowerInvariant(src[i]);
                    int n = 1;
                    while (i + n < src.Length && char.ToLowerInvariant(src[i + n]) == lo) n++;
                    if ("dymhs".IndexOf(lo) >= 0)
                    {
                        string longAttr = " number:style=\"long\"";
                        if (lo == 'd') sb.Append(n >= 3 ? "<number:day-of-week" + (n >= 4 ? longAttr : "") + "/>" : "<number:day" + (n == 2 ? longAttr : "") + "/>");
                        else if (lo == 'y') sb.Append("<number:year" + (n >= 3 ? longAttr : "") + "/>");
                        else if (lo == 'h') sb.Append("<number:hours" + (n == 2 ? longAttr : "") + "/>");
                        else if (lo == 's') sb.Append("<number:seconds" + (n == 2 ? longAttr : "") + "/>");
                        else
                        {
                            string rest = src.Substring(i + n).TrimStart(':', ' ');
                            bool minutes = n <= 2 && (lastHour || rest.StartsWith("s", StringComparison.OrdinalIgnoreCase));
                            if (minutes) sb.Append("<number:minutes" + (n == 2 ? longAttr : "") + "/>");
                            else sb.Append("<number:month" + (n == 2 || n == 4 ? longAttr : "") + (n >= 3 ? " number:textual=\"true\"" : "") + "/>");
                        }
                        if (lo == 'h') lastHour = true; else if (lo != 'm') lastHour = false;
                        i += n;
                        continue;
                    }
                    int j = i;
                    while (j < src.Length && "dymhsDYMHS".IndexOf(src[j]) < 0) j++;
                    string lit = src.Substring(i, j - i).Replace("\"", "").Replace("\\", "");
                    if (lit.Length > 0) sb.Append("<number:text>" + Esc(lit) + "</number:text>");
                    i = j;
                }
                sb.Append("</number:date-style>");
                return sb.ToString();
            }
            // numeri: solo la prima sezione (positivi); testo prima e dopo, decimali, migliaia, percentuale
            string sec = Regex.Replace(fmt.Split(';')[0], @"\[\$([^\-\]]*)[^\]]*\]", "$1");
            sec = Regex.Replace(sec, @"\[[^\]]*\]", "");
            if (sec.StartsWith("General"))
            {
                // numero senza decimali fissati (con un'unità di misura dopo: General" kg")
                string rest = sec.Substring(7).Replace("\"", "").Replace("\\", "");
                sb.Append("<number:number-style style:name=\"" + name + "\"><number:number number:min-integer-digits=\"1\"/>");
                if (rest.Length > 0) sb.Append("<number:text>" + Esc(rest) + "</number:text>");
                return sb.Append("</number:number-style>").ToString();
            }
            var m = Regex.Match(sec, @"[#0,]*0[#0,]*(\.[0#]+)?|#[#,]*(\.[0#]+)?");
            bool pct = sec.Contains("%");
            string tag = pct ? "number:percentage-style" : "number:number-style";
            sb.Append("<" + tag + " style:name=\"" + name + "\">");
            string before = m.Success ? sec.Substring(0, m.Index) : "", after = m.Success ? sec.Substring(m.Index + m.Length) : sec;
            before = before.Replace("\"", "").Replace("\\", "");
            after = after.Replace("\"", "").Replace("\\", "");
            if (before.Length > 0) sb.Append("<number:text>" + Esc(before) + "</number:text>");
            if (m.Success)
            {
                string num = m.Value;
                int dot = num.IndexOf('.');
                int decs = dot < 0 ? 0 : num.Length - dot - 1;
                bool grouping = (dot < 0 ? num : num.Substring(0, dot)).Contains(",");
                sb.Append("<number:number number:decimal-places=\"" + decs + "\" number:min-decimal-places=\"" + decs + "\" number:min-integer-digits=\"1\"" + (grouping ? " number:grouping=\"true\"" : "") + "/>");
            }
            if (after.Length > 0) sb.Append("<number:text>" + Esc(after) + "</number:text>");
            sb.Append("</" + tag + ">");
            return sb.ToString();
        }

        // Stili di un file .ods letto: larghezza delle colonne e formato numerico delle celle (convertito in stile Excel)
        class StyleMap
        {
            readonly Dictionary<string, XElement> styles = new Dictionary<string, XElement>();
            readonly Dictionary<string, XElement> dataStyles = new Dictionary<string, XElement>();
            readonly Dictionary<string, string> cache = new Dictionary<string, string>();

            public StyleMap(params XDocument[] docs)
            {
                foreach (var d in docs)
                {
                    if (d == null) continue;
                    foreach (var e in d.Descendants(Style + "style"))
                    {
                        string n = (string)e.Attribute(Style + "name");
                        if (n != null && !styles.ContainsKey(n + "|" + (string)e.Attribute(Style + "family"))) styles[n + "|" + (string)e.Attribute(Style + "family")] = e;
                    }
                    foreach (var e in d.Descendants().Where(x => x.Name.Namespace == NumberNs && x.Name.LocalName.EndsWith("-style")))
                    {
                        string n = (string)e.Attribute(Style + "name");
                        if (n != null && !dataStyles.ContainsKey(n)) dataStyles[n] = e;
                    }
                }
            }

            // Altezza di riga scelta a mano (in pixel); 0 = calcolata dal programma
            public int RowHeight(string name)
            {
                XElement st;
                if (name == null || !styles.TryGetValue(name + "|table-row", out st)) return 0;
                var p = st.Element(Style + "table-row-properties");
                if (p == null || (string)p.Attribute(Style + "use-optimal-row-height") == "true") return 0;
                return Length((string)p.Attribute(Style + "row-height"));
            }

            public int ColumnWidth(string name)
            {
                XElement st;
                if (name == null || !styles.TryGetValue(name + "|table-column", out st)) return 0;
                var p = st.Element(Style + "table-column-properties");
                if (p == null) return 0;
                return Length((string)p.Attribute(Style + "column-width"));
            }

            static int Length(string s)
            {
                var m = Regex.Match(s ?? "", @"^([\d.]+)(cm|mm|in|pt|pc|px)$");
                if (!m.Success) return 0;
                double v = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                switch (m.Groups[2].Value)
                {
                    case "cm": v = v / 2.54 * 96; break;
                    case "mm": v = v / 25.4 * 96; break;
                    case "in": v = v * 96; break;
                    case "pt": v = v / 72 * 96; break;
                    case "pc": v = v / 6 * 96; break;
                }
                return (int)Math.Round(v);
            }

            // Colore di sfondo o del testo di uno stile di cella (anche ereditato); 0 = nessuno
            public int Fill(string cellStyle) { return StyleColor(cellStyle, "table-cell-properties", "background-color"); }
            public int TextColor(string cellStyle)
            {
                int c = StyleColor(cellStyle, "text-properties", "color");
                return c == unchecked((int)0xFF000000) ? 0 : c;   // nero = il colore normale
            }
            public bool Bold(string cellStyle)
            {
                string w = StyleText(cellStyle, "text-properties", "font-weight");
                int n;
                return w == "bold" || (int.TryParse(w, out n) && n >= 600);
            }
            public bool Italic(string cellStyle)
            {
                string st = StyleText(cellStyle, "text-properties", "font-style");
                return st == "italic" || st == "oblique";
            }
            public bool Styled(string cellStyle) { return Fill(cellStyle) != 0 || TextColor(cellStyle) != 0 || Bold(cellStyle) || Italic(cellStyle) || Font(cellStyle) != null || Size(cellStyle) != 0 || Borders(cellStyle) != 0 || Align(cellStyle) != 0; }

            // Carattere e dimensione, se non sono quelli normali del file
            public string Font(string cellStyle)
            {
                string f = Family(cellStyle);
                return f == null || f == Family("Default") ? null : f;
            }
            string Family(string cellStyle)
            {
                string f = StyleText(cellStyle, "text-properties", "font-family") ?? StyleText(cellStyle, "text-properties", "font-name");
                return f == null ? null : f.Split(',')[0].Trim().Trim('\'', '"');
            }
            public double Size(string cellStyle)
            {
                string z = StyleText(cellStyle, "text-properties", "font-size");
                return z == null || z == StyleText("Default", "text-properties", "font-size") ? 0 : Points(z);
            }
            static double Points(string z)
            {
                double v;
                return z.EndsWith("pt") && double.TryParse(z.Substring(0, z.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : 0;
            }

            // fo:text-align del paragrafo, se l'allineamento è fisso (non "secondo il tipo di valore")
            public int Align(string cellStyle)
            {
                if (StyleText(cellStyle, "table-cell-properties", "text-align-source") == "value-type") return 0;
                switch (StyleText(cellStyle, "paragraph-properties", "text-align"))
                {
                    case "start": case "left": case "justify": return Cell.AlignLeft;
                    case "center": return Cell.AlignCenter;
                    case "end": case "right": return Cell.AlignRight;
                    default: return 0;
                }
            }

            // fo:border-top ecc. (o fo:border per tutti i lati): "0.74pt solid #000000" -> 1 sottile, 2 spesso (da 1,1 pt)
            public int Borders(string cellStyle)
            {
                string all = StyleText(cellStyle, "table-cell-properties", "border");
                string[] names = { "top", "right", "bottom", "left" };
                int v = 0;
                for (int side = 0; side < 4; side++)
                    v |= BorderWeight(StyleText(cellStyle, "table-cell-properties", "border-" + names[side]) ?? all) << (side * 2);
                return v;
            }

            static int BorderWeight(string b)
            {
                if (b == null) return 0;
                b = b.Trim().ToLowerInvariant();
                if (b.Length == 0 || b == "none" || b.Contains("hidden") || b.Contains(" none")) return 0;
                var m = Regex.Match(b, @"([\d.]+)\s*(pt|cm|mm|in|px)");
                if (!m.Success) return 1;
                double w = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                switch (m.Groups[2].Value)
                {
                    case "cm": w = w / 2.54 * 72; break;
                    case "mm": w = w / 25.4 * 72; break;
                    case "in": w *= 72; break;
                    case "px": w = w * 72 / 96; break;
                }
                if (w <= 0) return 0;
                return w >= 1.1 || b.Contains("double") ? 2 : 1;
            }

            readonly Dictionary<string, string> textCache = new Dictionary<string, string>();

            // Valore di una proprietà fo: (o style:) dello stile di cella più vicino che la dice (anche ereditata), o null
            string StyleText(string cellStyle, string props, string attr)
            {
                if (cellStyle == null) return null;
                string key = cellStyle + "|" + attr, v;
                if (textCache.TryGetValue(key, out v)) return v;
                v = null;
                XElement st;
                string name = cellStyle;
                for (int depth = 0; depth < 5 && name != null && styles.TryGetValue(name + "|table-cell", out st); depth++)
                {
                    var p = st.Element(Style + props);
                    v = p == null ? null : (string)p.Attribute(Fo + attr) ?? (string)p.Attribute(Style + attr);
                    if (v != null) break;
                    name = (string)st.Attribute(Style + "parent-style-name");
                }
                textCache[key] = v;
                return v;
            }

            int StyleColor(string cellStyle, string props, string attr)
            {
                string v = StyleText(cellStyle, props, attr);   // "transparent" o un colore: lo stile più vicino decide
                int rgb;
                if (v != null && v.StartsWith("#") && v.Length == 7 && int.TryParse(v.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb))
                    return unchecked((int)0xFF000000) | rgb;
                return 0;
            }

            public string Format(string cellStyle)
            {
                if (cellStyle == null) return null;
                string f, key = cellStyle;
                if (cache.TryGetValue(key, out f)) return f;
                f = null;
                XElement st;
                // lo stile della cella o quello da cui eredita indicano lo stile dei numeri
                for (int depth = 0; depth < 5 && cellStyle != null && styles.TryGetValue(cellStyle + "|table-cell", out st); depth++)
                {
                    string ds = (string)st.Attribute(Style + "data-style-name");
                    XElement d;
                    if (ds != null && dataStyles.TryGetValue(ds, out d)) { f = Convert(d); break; }
                    cellStyle = (string)st.Attribute(Style + "parent-style-name");
                }
                cache[key] = f;
                return f;
            }

            static string Convert(XElement d)
            {
                string kind = d.Name.LocalName;
                if (kind == "text-style" || kind == "boolean-style") return null;
                // "Generale": un numero senza decimali fissati e nient'altro
                var only = d.Elements().ToList();
                if (only.Count == 1 && only[0].Name.LocalName == "number" && only[0].Attribute(NumberNs + "decimal-places") == null &&
                    (string)only[0].Attribute(NumberNs + "grouping") != "true") return null;
                var sb = new StringBuilder();
                foreach (var e in d.Elements())
                {
                    string n = e.Name.LocalName;
                    bool lng = (string)e.Attribute(NumberNs + "style") == "long";
                    switch (n)
                    {
                        case "number":
                            {
                                int decs;
                                bool fixedDecs = int.TryParse((string)e.Attribute(NumberNs + "decimal-places"), out decs);
                                bool grouping = (string)e.Attribute(NumberNs + "grouping") == "true";
                                sb.Append(grouping ? "#,##0" : "0");
                                if (!fixedDecs) sb.Append(".##########");
                                else if (decs > 0) sb.Append('.').Append('0', Math.Min(decs, 15));
                                break;
                            }
                        case "scientific-number": sb.Append("0.00E+00"); break;
                        case "text": sb.Append(e.Value == "%" ? "%" : Quote(e.Value)); break;
                        case "currency-symbol": sb.Append(Quote(e.Value)); break;
                        case "day": sb.Append(lng ? "dd" : "d"); break;
                        case "day-of-week": sb.Append(lng ? "dddd" : "ddd"); break;
                        case "month":
                            {
                                bool textual = (string)e.Attribute(NumberNs + "textual") == "true";
                                sb.Append(textual ? (lng ? "mmmm" : "mmm") : (lng ? "mm" : "m"));
                                break;
                            }
                        case "year": sb.Append(lng ? "yyyy" : "yy"); break;
                        case "hours": sb.Append(lng ? "hh" : "h"); break;
                        case "minutes": sb.Append(lng ? "mm" : "m"); break;
                        case "seconds": sb.Append(lng ? "ss" : "s"); break;
                        case "am-pm": sb.Append("AM/PM"); break;
                    }
                }
                string f = sb.ToString();
                if (f.Length == 0) return null;
                if (kind == "percentage-style" && !f.Contains("%")) f += "%";
                return f;
            }

            // Testo fisso nel formato: le lettere e i simboli speciali tra virgolette, gli spazi e i separatori così come sono
            static string Quote(string s)
            {
                if (string.IsNullOrEmpty(s)) return "";
                if (Regex.IsMatch(s, @"^[\s/\-.:,()]+$")) return s;
                return "\"" + s.Replace("\"", "") + "\"";
            }
        }
    }

    // Zip minimo per l'.ods: il primo file ("mimetype") deve essere memorizzato senza compressione,
    // cosa che ZipArchive di .NET Framework non garantisce.
    class ZipWriter
    {
        readonly Stream st;
        readonly MemoryStream central = new MemoryStream();
        int count;
        static uint[] table;

        public ZipWriter(Stream s) { st = s; }

        static uint Crc(byte[] data)
        {
            if (table == null)
            {
                var t = new uint[256];
                for (uint i = 0; i < 256; i++)
                {
                    uint c = i;
                    for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
                    t[i] = c;
                }
                table = t;
            }
            uint crc = 0xFFFFFFFF;
            foreach (byte b in data) crc = table[(crc ^ b) & 0xFF] ^ (crc >> 8);
            return crc ^ 0xFFFFFFFF;
        }

        public void Add(string name, byte[] data, bool deflate)
        {
            byte[] body = data;
            if (deflate)
            {
                using (var ms = new MemoryStream())
                {
                    using (var ds = new DeflateStream(ms, CompressionMode.Compress, true)) ds.Write(data, 0, data.Length);
                    body = ms.ToArray();
                }
            }
            uint crc = Crc(data);
            byte[] fn = Encoding.UTF8.GetBytes(name);
            long offset = st.Position;
            ushort method = (ushort)(deflate ? 8 : 0);
            ushort time = 0, date = (ushort)(((DateTime.Now.Year - 1980) << 9) | (DateTime.Now.Month << 5) | DateTime.Now.Day);
            var w = new BinaryWriter(st);
            w.Write(0x04034b50u); w.Write((ushort)20); w.Write((ushort)0x0800); w.Write(method); w.Write(time); w.Write(date);
            w.Write(crc); w.Write((uint)body.Length); w.Write((uint)data.Length); w.Write((ushort)fn.Length); w.Write((ushort)0);
            w.Write(fn); w.Write(body);
            w.Flush();
            var c = new BinaryWriter(central);
            c.Write(0x02014b50u); c.Write((ushort)20); c.Write((ushort)20); c.Write((ushort)0x0800); c.Write(method); c.Write(time); c.Write(date);
            c.Write(crc); c.Write((uint)body.Length); c.Write((uint)data.Length); c.Write((ushort)fn.Length); c.Write((ushort)0); c.Write((ushort)0);
            c.Write((ushort)0); c.Write((ushort)0); c.Write(0u); c.Write((uint)offset); c.Write(fn);
            c.Flush();
            count++;
        }

        public void Finish()
        {
            long start = st.Position;
            central.Position = 0;
            central.CopyTo(st);
            var w = new BinaryWriter(st);
            w.Write(0x06054b50u); w.Write((ushort)0); w.Write((ushort)0); w.Write((ushort)count); w.Write((ushort)count);
            w.Write((uint)central.Length); w.Write((uint)start); w.Write((ushort)0);
            w.Flush();
        }
    }
}
