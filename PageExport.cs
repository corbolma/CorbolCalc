// Copie del foglio libero in altri formati: .xlsx e .ods (celle e formule), .docx e .odt (testi e tabelle dove sono sul foglio).
// Excel e Calc hanno una griglia sola: le colonne e le righe nascono dai bordi delle tabelle e dei testi, e quello che ne occupa più
// di una diventa un'area unita. Le formule si riscrivono sulle celle nuove; se il risultato non è lo stesso resta il valore.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace CorbolCalc
{
    // Quello che un foglio di celle normale non ha: altezza delle righe, pagina, immagini
    class SheetLayout
    {
        public class Pic { public byte[] Data; public int R, C, R2, C2; public double DX, DY, DX2, DY2, X, Y, W, H; }

        public readonly SortedDictionary<int, double> RowMm = new SortedDictionary<int, double>();
        public readonly List<int> Breaks = new List<int>();     // righe con cui comincia una pagina nuova
        public readonly List<Pic> Pics = new List<Pic>();
        public bool Landscape, Numbers;
        public double Left = 10, Top = 10, Width;                // margini e larghezza di tutto, mm
        const double Edge = 6;

        static string N(double d) { return d.ToString("0.###", CultureInfo.InvariantCulture); }
        static string Emu(double mm) { return ((long)Math.Round(mm * 36000)).ToString(CultureInfo.InvariantCulture); }
        int Scale { get { double room = (Landscape ? 297 : 210) - Left - Edge; return Width * 1.06 <= room ? 100 : Math.Max(10, (int)(100 * room / (Width * 1.06))); } }

        public string XlsxTail()
        {
            var sb = new StringBuilder();
            sb.Append("<pageMargins left=\"" + N(Left / 25.4) + "\" right=\"" + N(Edge / 25.4) + "\" top=\"" + N(Top / 25.4) + "\" bottom=\"" + N(10 / 25.4) + "\" header=\"0.2\" footer=\"0.2\"/>");
            sb.Append("<pageSetup paperSize=\"9\" scale=\"" + Scale + "\" orientation=\"" + (Landscape ? "landscape" : "portrait") + "\"/>");
            if (Numbers) sb.Append("<headerFooter><oddFooter>&amp;C" + L.F("pagina {0} di {1}", "page {0} of {1}", "&amp;P", "&amp;N") + "</oddFooter></headerFooter>");
            if (Breaks.Count > 0)
            {
                sb.Append("<rowBreaks count=\"" + Breaks.Count + "\" manualBreakCount=\"" + Breaks.Count + "\">");
                foreach (int b in Breaks) sb.Append("<brk id=\"" + b + "\" max=\"16383\" man=\"1\"/>");
                sb.Append("</rowBreaks>");
            }
            if (Pics.Count > 0) sb.Append("<drawing r:id=\"rId1\"/>");
            return sb.ToString();
        }

        public string XlsxTypes()
        {
            return Pics.Count == 0 ? "" : PageExport.ImageTypes + "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>";
        }

        public void XlsxParts(ZipArchive z)
        {
            if (Pics.Count == 0) return;
            const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var d = new StringBuilder(PageExport.XmlHead + "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"" + rel + "\">");
            var rels = new StringBuilder(PageExport.XmlHead + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < Pics.Count; i++)
            {
                var p = Pics[i];
                string file = "image" + (i + 1) + PageExport.ImageExt(p.Data), ext = "cx=\"" + Emu(p.W) + "\" cy=\"" + Emu(p.H) + "\"";
                d.Append("<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>" + p.C + "</xdr:col><xdr:colOff>" + Emu(p.DX) + "</xdr:colOff><xdr:row>" + p.R + "</xdr:row><xdr:rowOff>" + Emu(p.DY) + "</xdr:rowOff></xdr:from><xdr:to><xdr:col>" + p.C2 + "</xdr:col><xdr:colOff>" + Emu(p.DX2) + "</xdr:colOff><xdr:row>" + p.R2 + "</xdr:row><xdr:rowOff>" + Emu(p.DY2) + "</xdr:rowOff></xdr:to>" +
                    "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"" + (i + 2) + "\" name=\"Immagine " + (i + 1) + "\"/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>" +
                    "<xdr:blipFill><a:blip r:embed=\"rId" + (i + 1) + "\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>" +
                    "<xdr:spPr><a:xfrm><a:off x=\"" + Emu(p.X) + "\" y=\"" + Emu(p.Y) + "\"/><a:ext " + ext + "/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>");
                rels.Append("<Relationship Id=\"rId" + (i + 1) + "\" Type=\"" + rel + "/image\" Target=\"../media/" + file + "\"/>");
                PageExport.Bytes(z, "xl/media/" + file, p.Data);
            }
            FileIO.Entry(z, "xl/drawings/drawing1.xml", d + "</xdr:wsDr>");
            FileIO.Entry(z, "xl/drawings/_rels/drawing1.xml.rels", rels + "</Relationships>");
            FileIO.Entry(z, "xl/worksheets/_rels/sheet1.xml.rels", PageExport.XmlHead + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"" + rel + "/drawing\" Target=\"../drawings/drawing1.xml\"/></Relationships>");
        }

        public string OdsStyles()
        {
            var sb = new StringBuilder("<style:style style:name=\"ta1\" style:family=\"table\" style:master-page-name=\"Default\"><style:table-properties table:display=\"true\"/></style:style>" +
                "<style:style style:name=\"gr1\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/></style:style>");
            foreach (var kv in RowMm)
                sb.Append("<style:style style:name=\"rr" + kv.Key + "\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"" + N(kv.Value) + "mm\" style:use-optimal-row-height=\"false\"" +
                          (Breaks.Contains(kv.Key) ? " fo:break-before=\"page\"" : "") + "/></style:style>");
            return sb.ToString();
        }

        public string OdsShapes()
        {
            if (Pics.Count == 0) return "";
            var sb = new StringBuilder("<table:shapes>");
            for (int i = 0; i < Pics.Count; i++)
                sb.Append("<draw:frame draw:style-name=\"gr1\" draw:z-index=\"" + i + "\" draw:name=\"Immagine " + (i + 1) + "\" svg:x=\"" + N(Pics[i].X) + "mm\" svg:y=\"" + N(Pics[i].Y) + "mm\" svg:width=\"" + N(Pics[i].W) + "mm\" svg:height=\"" + N(Pics[i].H) + "mm\">" +
                          "<draw:image xlink:href=\"Pictures/image" + (i + 1) + PageExport.ImageExt(Pics[i].Data) + "\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/></draw:frame>");
            return sb + "</table:shapes>";
        }

        public string OdsMaster()
        {
            string foot = !Numbers ? "" : "<style:footer><text:p>" + L.F("pagina {0} di {1}", "page {0} of {1}", "<text:page-number>1</text:page-number>", "<text:page-count>1</text:page-count>") + "</text:p></style:footer>";
            return "<office:automatic-styles><style:page-layout style:name=\"pm1\"><style:page-layout-properties " + PageExport.OdfPage(Landscape) +
                " fo:margin-left=\"" + N(Left) + "mm\" fo:margin-right=\"" + N(Edge) + "mm\" fo:margin-top=\"" + N(Top) + "mm\" fo:margin-bottom=\"8mm\" style:scale-to=\"" + Scale + "%\"/></style:page-layout></office:automatic-styles>" +
                "<office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\">" + foot + "</style:master-page></office:master-styles>";
        }

        public string OdsManifest()
        {
            var sb = new StringBuilder();
            for (int i = 0; i < Pics.Count; i++) sb.Append(PageExport.ManifestImage("Pictures/image" + (i + 1), Pics[i].Data));
            return sb.ToString();
        }

        public void OdsParts(ZipWriter z)
        {
            for (int i = 0; i < Pics.Count; i++) z.Add("Pictures/image" + (i + 1) + PageExport.ImageExt(Pics[i].Data), Pics[i].Data, false);
        }
    }

    static class PageExport
    {
        public const string XmlHead = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        public const string ImageTypes = "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"jpg\" ContentType=\"image/jpeg\"/>";

        // Dice quante formule sono diventate valori fissi (in Word e nei documenti di testo lo sono tutte: non si contano)
        public static int Save(PageDoc p, string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            int fixedCells = 0;
            if (ext == ".docx") SaveDocx(p, path);
            else if (ext == ".odt") SaveOdt(p, path);
            else
            {
                var s = ToSheet(p, out fixedCells);
                string name = Path.GetFileNameWithoutExtension(path);
                if (ext == ".ods") Ods.Save(s, path, name); else FileIO.SaveXlsx(s, path, name);
            }
            return fixedCells;
        }

        public static string ImageExt(byte[] d) { return d.Length > 1 && d[0] == 0xFF && d[1] == 0xD8 ? ".jpg" : ".png"; }
        public static string ManifestImage(string name, byte[] d)
        {
            return "<manifest:file-entry manifest:full-path=\"" + name + ImageExt(d) + "\" manifest:media-type=\"" + (ImageExt(d) == ".jpg" ? "image/jpeg" : "image/png") + "\"/>";
        }
        public static string OdfPage(bool landscape)
        {
            return "fo:page-width=\"" + (landscape ? 297 : 210) + "mm\" fo:page-height=\"" + (landscape ? 210 : 297) + "mm\" style:print-orientation=\"" + (landscape ? "landscape" : "portrait") + "\"";
        }
        public static void Bytes(ZipArchive z, string name, byte[] data)
        {
            using (var st = z.CreateEntry(name, CompressionLevel.NoCompression).Open()) st.Write(data, 0, data.Length);
        }

        static string N(double d) { return d.ToString("0.###", CultureInfo.InvariantCulture); }
        static string Rgb(int argb) { return (argb & 0xFFFFFF).ToString("X6"); }

        // ---------- griglia unica per Excel e Calc ----------

        // I bordi (mm) che diventano righe o colonne; due vicini sono lo stesso
        class Edges
        {
            public readonly List<double> V = new List<double>();
            public void Add(double v, double tol)
            {
                if (V.Any(x => Math.Abs(x - v) <= tol)) return;
                V.Add(v);
                V.Sort();
            }
            public int Near(double v)
            {
                int best = 0;
                for (int i = 1; i < V.Count; i++) if (Math.Abs(V[i] - v) < Math.Abs(V[best] - v)) best = i;
                return best;
            }
            public int Below(double v)
            {
                int best = 0;
                for (int i = 1; i < V.Count; i++) if (V[i] <= v + 0.01) best = i;
                return best;
            }
        }

        // Un elemento con la Y continua, senza gli spazi vuoti in cima e in fondo alle pagine
        class Box
        {
            public PageItem It;
            public int Page;
            public double X, Y, W, H;
            public double[] RowY;       // tabelle: dove comincia ogni riga
            public bool Aside;          // accanto a una tabella: non aggiunge righe
        }

        // Il valore di una cella scritto in modo che resti quello (niente formule)
        static string Fixed(object v)
        {
            if (v == null) return null;
            if (v is double) return Num.ToRaw((double)v);
            var q = v as Qty;
            if (q != null) return Num.ToRaw(q.V) + " " + q.U.Text;
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            return "'" + v;
        }

        static object ValueOf(Sheet s, int r, int c)
        {
            try { return s.Value(r, c); } catch (CalcError e) { return new ErrorValue(e.Code); }
        }

        static int BorderOf(PageItem it, Range g, int side)
        {
            int w = it.Border ? 1 : 0;
            for (int r = g.R1; r <= g.R2; r++)
                for (int c = g.C1; c <= g.C2; c++)
                {
                    if ((side == Sheet.Top && r > g.R1) || (side == Sheet.Bottom && r < g.R2) || (side == Sheet.Left && c > g.C1) || (side == Sheet.Right && c < g.C2)) continue;
                    var x = it.Sheet.Get(r, c);
                    if (x != null) w = Math.Max(w, x.Border(side));
                }
            return w;
        }

        public static Sheet ToSheet(PageDoc p, out int fixedCells)
        {
            fixedCells = 0;
            var s = new Sheet();
            var lay = s.Layout = new SheetLayout { Landscape = p.Landscape };
            int pages = p.Pages;

            // dove sta ogni cosa: pagina e Y nella pagina
            var boxes = new List<Box>();
            foreach (var it in p.Items)
            {
                var b = p.Bounds(it);
                var box = new Box { It = it, X = b.X, W = b.Width, H = b.Height, Page = p.PageOf(it), Y = p.LocalY(it) };
                if (it.IsTable) box.RowY = new double[it.Rows];
                // carta intestata: una volta sola, in cima; un piè di pagina in fondo a tutto
                else if (it.Repeat) box.Page = box.Y < p.Height / 2 ? 0 : pages - 1;
                boxes.Add(box);
            }
            var top = new double[pages]; var end = new double[pages]; var off = new double[pages];
            for (int i = 0; i < pages; i++) top[i] = double.MaxValue;
            Action<int, double, double> covers = (pg, y, h) => { top[pg] = Math.Min(top[pg], y); end[pg] = Math.Max(end[pg], y + h); };
            foreach (var b in boxes)
                if (!b.It.IsTable) covers(b.Page, b.Y, b.H);
                else
                    foreach (var sl in p.Slices(b.It))
                        if (sl.Page < pages) covers(sl.Page, sl.R.Y - sl.Page * p.Height + (sl.Head ? b.It.RowH(0) : 0), b.It.RowsH(sl.From, sl.To));
            double sum = 0;
            for (int i = 0; i < pages; i++)
            {
                if (top[i] == double.MaxValue) { top[i] = end[i] = 0; off[i] = sum; continue; }
                off[i] = sum;
                sum += end[i] - top[i];
            }
            var xs = new Edges(); var ys = new Edges();
            foreach (var b in boxes)
            {
                if (!b.It.IsTable) { b.Y = off[b.Page] + b.Y - top[b.Page]; continue; }
                foreach (var sl in p.Slices(b.It))
                {
                    int pg = Math.Min(pages - 1, sl.Page);
                    double y = off[pg] + sl.R.Y - sl.Page * p.Height + (sl.Head ? b.It.RowH(0) : 0) - top[pg];
                    for (int r = sl.From; r < sl.To && r < b.RowY.Length; r++) { b.RowY[r] = y; y += b.It.RowH(r); }
                }
                b.Y = b.RowY[0];
                b.H = b.RowY[b.RowY.Length - 1] + b.It.RowH(b.RowY.Length - 1) - b.Y;
            }
            var tables = boxes.Where(b => b.It.IsTable).ToList();
            var others = boxes.Where(b => !b.It.IsTable).OrderBy(b => b.Y).ThenBy(b => b.X).ToList();
            foreach (var b in others) b.Aside = tables.Any(t => b.Y + b.H / 2 > t.Y && b.Y + b.H / 2 < t.Y + t.H);

            var forced = new HashSet<Box>();
            for (bool strict = true; ; )
            {
                xs.V.Clear(); ys.V.Clear();
                foreach (var t in tables)
                {
                    double x = t.X, tol = Math.Min(1.2, t.It.RowMm * 0.4);
                    xs.Add(x, 1.5);
                    for (int c = 0; c < t.It.Cols; c++) { x += t.It.ColMm(c); xs.Add(x, 1.5); }
                    for (int r = 0; r < t.RowY.Length; r++) { ys.Add(t.RowY[r], tol); ys.Add(t.RowY[r] + t.It.RowH(r), tol); }
                }
                double tx1 = xs.V.Count > 0 ? xs.V[0] : double.MaxValue, tx2 = xs.V.Count > 0 ? xs.V.Last() : double.MinValue;
                foreach (var b in others)
                {
                    if (b.X < tx1 - 1.5 || b.X > tx2 + 1.5) xs.Add(b.X, 3); else if (forced.Contains(b)) xs.Add(b.X, 1.5);
                    if (!b.Aside) { ys.Add(b.Y, 1.5); ys.Add(b.Y + b.H, 1.5); }
                }
                foreach (var b in others) if (xs.V.Count > 0 && b.X + b.W > xs.V.Last() + 2) xs.Add(b.X + b.W, 0.5);
                if (xs.V.Count == 0 || ys.V.Count == 0) return s;
                for (int i = 0; i + 1 < ys.V.Count; i++)
                    while (ys.V[i + 1] - ys.V[i] > 140) { ys.V.Insert(i + 1, ys.V[i] + 100); i++; }   // oltre 144 mm una riga di Excel non va
                if (ys.V.Count == 1) ys.V.Add(ys.V[0] + 5);
                if (xs.V.Count == 1) xs.V.Add(xs.V[0] + 50);

                Box clash;
                s = Fill(p, lay, tables, others, xs, ys, strict, out fixedCells, out clash);
                if (clash == null) break;
                if (!forced.Add(clash)) strict = false;     // la colonna in più non è bastata
            }

            for (int c = 0; c + 1 < xs.V.Count; c++) s.ColWidths[c] = Math.Max(8, (int)Math.Round((xs.V[c + 1] - xs.V[c]) * 96 / 25.4));
            for (int r = 0; r + 1 < ys.V.Count; r++) lay.RowMm[r] = Math.Max(0.5, ys.V[r + 1] - ys.V[r]);
            for (int i = 1; i < pages; i++)
                if (end[i] > 0 && off[i] > 0) { int r = ys.Near(off[i]); if (r > 0 && !lay.Breaks.Contains(r)) lay.Breaks.Add(r); }
            lay.Left = Math.Max(6, Math.Min(40, xs.V[0]));
            lay.Top = Math.Max(6, Math.Min(40, top[0]));
            lay.Width = xs.V.Last() - xs.V[0];
            lay.Numbers = p.Numbers && pages > 1;
            foreach (var b in others.Where(x => x.It.IsImage))
            {
                byte[] data;
                if (!p.Images.TryGetValue(b.It.Image, out data)) continue;
                // in Excel il bordo destro e il fondo sono legati alle celle: una colonna un po' più stretta non fa uscire l'immagine dalla pagina
                int c = xs.Below(b.X), r = ys.Below(b.Y), c2 = Math.Max(c, Math.Min(xs.V.Count - 2, xs.Below(b.X + b.W - 0.1))), r2 = Math.Max(r, Math.Min(ys.V.Count - 2, ys.Below(b.Y + b.H - 0.1)));
                lay.Pics.Add(new SheetLayout.Pic
                {
                    Data = data, C = c, R = r, C2 = c2, R2 = r2, DX2 = Math.Max(0, Math.Min(xs.V[c2 + 1], b.X + b.W) - xs.V[c2] - 0.5), DY2 = Math.Min(ys.V[r2 + 1], b.Y + b.H) - ys.V[r2], DX = Math.Max(0, b.X - xs.V[c]), DY = Math.Max(0, b.Y - ys.V[r]), X = Math.Max(0, b.X - xs.V[0]), Y = Math.Max(0, b.Y - ys.V[0]), W = b.W, H = b.H
                });
            }
            return s;
        }

        // Mette tabelle e testi nella griglia. clash: un testo che non ha trovato posto (strict), da riprovare con una colonna in più
        static Sheet Fill(PageDoc p, SheetLayout lay, List<Box> tables, List<Box> others, Edges xs, Edges ys, bool strict, out int fixedCells, out Box clash)
        {
            var s = new Sheet { Layout = lay };
            clash = null;
            fixedCells = 0;
            var taken = new HashSet<long>();
            var colAt = tables.ToDictionary(t => t.It, t =>
            {
                var l = new int[t.It.Cols + 1];
                double x = t.X;
                for (int c = 0; c <= t.It.Cols; c++) { l[c] = xs.Near(x); if (c < t.It.Cols) x += t.It.ColMm(c); }
                return l;
            });
            var rowAt = tables.ToDictionary(t => t.It, t => t.RowY.Select(y => ys.Near(y)).ToArray());

            Func<PageItem, string, Range, bool, string> map = (own, name, g, range) =>
            {
                var it = name == null ? own : tables.Select(t => t.It).FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.CurrentCultureIgnoreCase));
                if (it == null) return null;
                int[] cs = colAt[it], rs = rowAt[it];
                if (g.R1 >= rs.Length || g.C1 >= it.Cols) return null;
                string a = Sheet.Address(rs[g.R1], cs[g.C1]);
                return !range ? a : a + ":" + Sheet.Address(rs[Math.Min(g.R2, rs.Length - 1)], cs[Math.Min(g.C2, it.Cols - 1)]);
            };

            // formule da controllare: cella nuova -> tabella e cella di prima
            var check = new List<Tuple<int, int, PageItem, int, int>>();
            foreach (var t in tables)
            {
                var it = t.It;
                int[] cs = colAt[it], rs = rowAt[it];
                for (int r = 0; r < rs.Length; r++)
                    for (int c = 0; c < it.Cols; c++)
                    {
                        var m = it.Sheet.MergeAt(r, c);
                        var g = m ?? new Range(r, c, r, c);
                        if (g.R1 != r || g.C1 != c) continue;
                        g = new Range(r, c, Math.Min(g.R2, rs.Length - 1), Math.Min(g.C2, it.Cols - 1));
                        int r1 = rs[r], c1 = cs[c], r2 = Math.Max(r1, ys.Near(t.RowY[g.R2] + it.RowH(g.R2)) - 1), c2 = Math.Max(c1, cs[g.C2 + 1] - 1);
                        var src = it.Sheet.Get(r, c);
                        var x = src == null ? new Cell() : src.Clone();
                        x.Cached = null;
                        x.Size = it.Size;
                        x.Font = it.Font;
                        x.Wrap = it.Wrap;
                        x.Bold |= it.Bold; x.Italic |= it.Italic;
                        if (x.Fill == 0) x.Fill = it.Fill;
                        if (x.Color == 0) x.Color = it.Color;
                        if (Formula.IsFormula(x.Raw))
                        {
                            string f = Formula.UsesAi(x.Raw) ? null : Formula.Remap(x.Raw, (name, rg, range) => map(it, name, rg, range));
                            if (f == null) { x.Raw = Fixed(ValueOf(it.Sheet, r, c)); fixedCells++; }
                            else { x.Raw = f; check.Add(Tuple.Create(r1, c1, it, r, c)); }
                        }
                        for (int i = r1; i <= r2; i++)
                            for (int j = c1; j <= c2; j++)
                            {
                                taken.Add(Sheet.Key(i, j));
                                var y = i == r1 && j == c1 ? x : new Cell { Fill = x.Fill, Size = x.Size };
                                y.Borders = 0;
                                for (int side = 0; side < 4; side++)
                                    if (y == x || (side == Sheet.Top && i == r1) || (side == Sheet.Bottom && i == r2) || (side == Sheet.Left && j == c1) || (side == Sheet.Right && j == c2))
                                        y.Borders |= BorderOf(it, g, side) << (side * 2);
                                s.Load(i, j, y);
                            }
                        if (r2 > r1 || c2 > c1) s.LoadMerge(new Range(r1, c1, r2, c2));
                    }
            }

            int n = xs.V.Count - 1;
            foreach (var b in others.Where(o => o.It.IsText))
            {
                var it = b.It;
                int r1, r2;
                if (b.Aside) { r1 = Math.Min(ys.V.Count - 2, ys.Below(b.Y + 1)); r2 = Math.Max(r1, Math.Min(ys.V.Count - 2, ys.Near(b.Y + b.H) - 1)); }
                else { r1 = Math.Min(ys.V.Count - 2, ys.Near(b.Y)); r2 = Math.Max(r1, ys.Near(b.Y + b.H) - 1); }
                int left = Math.Min(n - 1, xs.Near(b.X)), right = xs.Near(b.X + b.W), upTo = left + 1;
                while (upTo < n && xs.V[upTo] < b.X + b.W - 1) upTo++;
                var tries = new List<int[]>();      // da colonna, a colonna (esclusa), allineamento
                if (Math.Abs(b.X + b.W / 2 - (xs.V[0] + xs.V[n]) / 2) < 6) tries.Add(new[] { 0, n, Cell.AlignCenter });
                if (right > 0 && it.W == 0 && it.Text.IndexOf('\n') < 0 && Math.Abs(xs.V[right] - b.X - b.W) + 0.5 < Math.Abs(xs.V[left] - b.X)) tries.Add(new[] { Math.Min(right - 1, xs.Below(b.X)), right, Cell.AlignRight });
                tries.Add(new[] { left, upTo, it.Align });
                tries.Add(new[] { left, left + 1, it.Align });
                int[] at = null;
                foreach (var t in tries)
                {
                    bool free = true;
                    for (int i = r1; i <= r2; i++) for (int j = t[0]; j < t[1]; j++) if (taken.Contains(Sheet.Key(i, j))) free = false;
                    if (free) { at = t; break; }
                }
                if (at == null)
                {
                    if (strict) { clash = b; return s; }
                    // nessun posto: in fondo, piuttosto che perderlo
                    ys.V.Add(ys.V.Last() + b.H);
                    r1 = r2 = ys.V.Count - 2;
                    at = new[] { 0, n, it.Align };
                }
                string rich = p.ResolveOn(it.Text, b.Page), text = Rich.Strip(rich);
                var x = new Cell { Raw = text.Length == 0 ? null : "'" + text, Size = it.Size, Font = it.Font, Bold = it.Bold, Italic = it.Italic, Color = it.Color, Fill = it.Fill, Align = at[2], Wrap = it.W > 0 || text.IndexOf('\n') >= 0 };
                // solo il valore di una cella: resta collegato
                if (Rich.Is(rich)) x.Rich = rich;
                var only = Regex.Match(it.Text.Trim(), @"^\{([^{}!]+)!\$?([A-Za-z]{1,3})\$?(\d{1,4})\}$");
                int sr, sc;
                if (only.Success && text.Length > 0 && Sheet.ParseAddress(only.Groups[2].Value + only.Groups[3].Value, out sr, out sc))
                {
                    var src = tables.Select(t => t.It).FirstOrDefault(t => string.Equals(t.Name, only.Groups[1].Value.Trim(), StringComparison.CurrentCultureIgnoreCase));
                    string a = src == null ? null : map(src, null, new Range(sr, sc, sr, sc), false);
                    if (a != null)
                    {
                        var from = src.Sheet.Get(sr, sc);
                        x.Raw = "=" + a;
                        x.Format = from == null ? null : from.Format;
                        if (x.Align == 0) x.Align = Cell.AlignLeft;
                        check.Add(Tuple.Create(r1, at[0], src, sr, sc));
                    }
                }
                for (int i = r1; i <= r2; i++)
                    for (int j = at[0]; j < at[1]; j++)
                    {
                        taken.Add(Sheet.Key(i, j));
                        var y = i == r1 && j == at[0] ? x : new Cell { Fill = x.Fill, Size = x.Size };
                        if (it.Border) y.Borders = y == x ? 85 : (i == r1 ? 1 : 0) | (j == at[1] - 1 ? 4 : 0) | (i == r2 ? 16 : 0) | (j == at[0] ? 64 : 0);
                        if (y == x || it.Border || it.Fill != 0) s.Load(i, j, y);
                    }
                if (r2 > r1 || at[1] > at[0] + 1) s.LoadMerge(new Range(r1, at[0], r2, at[1] - 1));
            }

            // le formule che nella griglia nuova darebbero un altro risultato (RIF.RIGA, CERCA.VERT con colonne in più...) diventano valori
            for (bool again = true; again; )
            {
                again = false;
                foreach (var k in check.ToList())
                {
                    string was = k.Item3.Sheet.Display(k.Item4, k.Item5);
                    if (was != "#NAME?" && s.Display(k.Item1, k.Item2) == was) continue;      // #NAME?: una funzione che Excel forse conosce, con un altro risultato
                    s.SetRaw(k.Item1, k.Item2, Fixed(ValueOf(k.Item3.Sheet, k.Item4, k.Item5)));
                    check.Remove(k);
                    fixedCells++;
                    again = true;
                }
            }
            return s;
        }

        // ---------- pezzi comuni a Word e ODT ----------

        // Una cella di un pezzo di tabella; Covered = sotto un'unione (Cont: la prima colonna di una riga successiva dell'unione)
        class Tc
        {
            public int C, Cols = 1, Rows = 1;
            public bool Covered, Cont;
            public string Text = "";
            public int Fill, Color, Align;
            public bool Bold, Italic;
            public int[] Border = new int[4];
            public double RowH;
        }

        static List<List<Tc>> Grid(PageItem it, PageDoc.Slice sl)
        {
            var map = new List<int>();
            if (sl.Head) map.Add(0);
            for (int r = sl.From; r < sl.To; r++) map.Add(r);
            var res = new List<List<Tc>>();
            for (int i = 0; i < map.Count; i++)
            {
                int r = map[i];
                bool head = sl.Head && i == 0;
                int lo = head ? 0 : sl.From, hi = head ? 0 : sl.To - 1;
                var row = new List<Tc>();
                for (int c = 0; c < it.Cols; c++)
                {
                    var m = it.Sheet.MergeAt(r, c);
                    var g = m ?? new Range(r, c, r, c);
                    var part = new Range(Math.Max(lo, g.R1), g.C1, Math.Min(hi, g.R2), Math.Min(it.Cols - 1, g.C2));
                    var t = new Tc { C = c, RowH = it.RowH(r), Cols = part.Cols, Rows = part.Rows, Covered = r != part.R1 || c != part.C1, Cont = r != part.R1 && c == part.C1 };
                    var x = it.Sheet.Get(g.R1, g.C1);
                    t.Fill = x != null && x.Fill != 0 ? x.Fill : it.Fill;
                    for (int side = 0; side < 4; side++) t.Border[side] = BorderOf(it, g, side);
                    row.Add(t);
                    if (t.Covered || r != g.R1) continue;
                    var v = ValueOf(it.Sheet, r, c);
                    t.Text = it.Wrap ? it.Sheet.Display(r, c) : it.Sheet.Display(r, c).Replace("\n", " ");
                    t.Bold = it.Bold || (x != null && x.Bold);
                    t.Italic = it.Italic || (x != null && x.Italic);
                    t.Color = x != null && x.Color != 0 ? x.Color : it.Color;
                    t.Align = x != null && x.Align != 0 ? x.Align : Units.IsNumber(v) ? Cell.AlignRight : v is bool || v is ErrorValue ? Cell.AlignCenter : Cell.AlignLeft;
                }
                res.Add(row);
            }
            return res;
        }

        static IEnumerable<PageItem> On(PageDoc p, int page) { return p.Items.Where(x => !x.IsTable && (x.Repeat || p.PageOf(x) == page)); }

        // ---------- Word ----------

        static string Tw(double mm) { return ((int)Math.Round(mm * 1440 / 25.4)).ToString(CultureInfo.InvariantCulture); }
        static string Emu(double mm) { return ((long)Math.Round(mm * 36000)).ToString(CultureInfo.InvariantCulture); }
        static string Jc(int align) { return align == Cell.AlignCenter ? "<w:jc w:val=\"center\"/>" : align == Cell.AlignRight ? "<w:jc w:val=\"right\"/>" : ""; }
        static string Run(string text, double size, bool bold, bool italic, int color, string font = null)
        {
            if (Rich.Is(text)) return string.Concat(Rich.Parse(text).Select(x => Run(x.Text, size, bold || x.B, italic || x.I, color, font)).ToArray());
            string sz = ((int)Math.Round(size * 2)).ToString(CultureInfo.InvariantCulture);
            return "<w:r><w:rPr>" + (font == null ? "" : "<w:rFonts w:ascii=\"" + FileIO.Esc(font) + "\" w:hAnsi=\"" + FileIO.Esc(font) + "\" w:cs=\"" + FileIO.Esc(font) + "\"/>") + (bold ? "<w:b/>" : "") + (italic ? "<w:i/>" : "") + (color != 0 ? "<w:color w:val=\"" + Rgb(color) + "\"/>" : "") + "<w:sz w:val=\"" + sz + "\"/><w:szCs w:val=\"" + sz + "\"/></w:rPr>" +
                   (text.Length > 0 ? "<w:t xml:space=\"preserve\">" + FileIO.Esc(text).Replace("\n", "</w:t><w:br/><w:t xml:space=\"preserve\">") + "</w:t>" : "") + "</w:r>";
        }

        static void SaveDocx(PageDoc p, string path)
        {
            const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            // riga invisibile in cima alla pagina: Word ci aggancia tabelle e immagini
            const string tiny = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/>", tinyRun = "<w:rPr><w:sz w:val=\"2\"/></w:rPr>";
            var body = new StringBuilder();
            var images = new List<string>();
            int pages = p.Pages, id = 1;
            string sect = "<w:sectPr><w:pgSz w:w=\"" + Tw(p.Width) + "\" w:h=\"" + Tw(p.Height) + "\"" + (p.Landscape ? " w:orient=\"landscape\"" : "") + "/>" +
                "<w:pgMar w:top=\"340\" w:right=\"340\" w:bottom=\"340\" w:left=\"340\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr>";
            for (int page = 0; page < pages; page++)
            {
                var host = new StringBuilder();
                foreach (var it in On(p, page))
                {
                    var b = p.Bounds(it);
                    double y = p.LocalY(it);
                    if (it.IsImage)
                    {
                        if (!p.Images.ContainsKey(it.Image)) continue;
                        if (!images.Contains(it.Image)) images.Add(it.Image);
                        string ext = "cx=\"" + Emu(b.Width) + "\" cy=\"" + Emu(b.Height) + "\"", nm = FileIO.Esc(it.Name ?? "");
                        id++;
                        host.Append("<w:r><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"" + id + "\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>" + Emu(b.X) + "</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>" + Emu(y) + "</wp:posOffset></wp:positionV>" +
                            "<wp:extent " + ext + "/><wp:wrapNone/><wp:docPr id=\"" + id + "\" name=\"" + nm + "\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
                            "<pic:pic><pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"" + nm + "\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rIdImg" + images.IndexOf(it.Image) + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                            "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext " + ext + "/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" + (it.Border ? "<a:ln w=\"7200\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln>" : "") +
                            "</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>");
                        continue;
                    }
                    string text = p.ResolveOn(it.Text, page);
                    if (text.Trim().Length == 0) continue;
                    Frame(body, b.X + PageDoc.Pad, y + 0.5, b.Width - 2 * PageDoc.Pad + (it.W > 0 ? 0 : 1 + b.Width * 0.03), text, it.Size, it.Bold, it.Italic, it.Color, it.Fill, it.Border, it.Align, it.Font, it.H > 0 ? b.Height - 1 : 0);
                }
                if (p.Numbers && pages > 1)
                    Frame(body, 10, p.Height - 10, p.Width - 20, L.F("pagina {0} di {1}", "page {0} of {1}", page + 1, pages), 8.5, false, false, 0x5A5A5A, 0, false, Cell.AlignCenter);
                body.Append("<w:p><w:pPr>" + tiny + tinyRun + "</w:pPr>" + host + "</w:p>");
                foreach (var it in p.Items.Where(x => x.IsTable))
                    foreach (var sl in p.Slices(it).Where(x => x.Page == page))
                    {
                        Table(body, p, it, sl);
                        body.Append("<w:p><w:pPr>" + tiny + tinyRun + "</w:pPr></w:p>");
                    }
                if (page < pages - 1) body.Append("<w:p><w:pPr>" + tiny + tinyRun + sect + "</w:pPr></w:p>");
            }
            body.Append(sect);

            string doc = XmlHead + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"" + rel + "\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><w:body>" + body + "</w:body></w:document>";
            FileIO.WriteSafe(path, file =>
            {
                using (var fs = new FileStream(file, FileMode.Create, FileAccess.Write))
                using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    string main = "application/vnd.openxmlformats-officedocument.wordprocessingml.", pr = "http://schemas.openxmlformats.org/package/2006/relationships";
                    FileIO.Entry(z, "[Content_Types].xml", XmlHead + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" + ImageTypes + "<Override PartName=\"/word/document.xml\" ContentType=\"" + main + "document.main+xml\"/>" +
                        "<Override PartName=\"/word/styles.xml\" ContentType=\"" + main + "styles+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"" + main + "settings+xml\"/></Types>");
                    FileIO.Entry(z, "_rels/.rels", XmlHead + "<Relationships xmlns=\"" + pr + "\"><Relationship Id=\"rId1\" Type=\"" + rel + "/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
                    var rels = new StringBuilder(XmlHead + "<Relationships xmlns=\"" + pr + "\"><Relationship Id=\"rId1\" Type=\"" + rel + "/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId2\" Type=\"" + rel + "/settings\" Target=\"settings.xml\"/>");
                    for (int i = 0; i < images.Count; i++)
                    {
                        var data = p.Images[images[i]];
                        string name = "media/image" + (i + 1) + ImageExt(data);
                        rels.Append("<Relationship Id=\"rIdImg" + i + "\" Type=\"" + rel + "/image\" Target=\"" + name + "\"/>");
                        Bytes(z, "word/" + name, data);
                    }
                    FileIO.Entry(z, "word/_rels/document.xml.rels", rels + "</Relationships>");
                    FileIO.Entry(z, "word/document.xml", doc);
                    const string w = " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
                    FileIO.Entry(z, "word/styles.xml", XmlHead + "<w:styles" + w + "><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Segoe UI\" w:hAnsi=\"Segoe UI\" w:eastAsia=\"Segoe UI\" w:cs=\"Segoe UI\"/><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>" +
                        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
                    FileIO.Entry(z, "word/settings.xml", XmlHead + "<w:settings" + w + "><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat></w:settings>");
                }
            });
        }

        // Un testo in una cornice di Word, in un punto preciso della pagina
        static void Frame(StringBuilder sb, double x, double y, double w, string text, double size, bool bold, bool italic, int color, int fill, bool border, int align, string font = null, double h = 0)
        {
            string line = "=\"single\" w:sz=\"4\" w:space=\"2\" w:color=\"000000\"/>";
            foreach (var ln in Rich.Lines(text))
                sb.Append("<w:p><w:pPr><w:framePr w:w=\"" + Tw(Math.Max(3, w)) + "\"" + (h > 0 ? " w:h=\"" + Tw(h) + "\" w:hRule=\"atLeast\"" : "") + " w:wrap=\"around\" w:vAnchor=\"page\" w:hAnchor=\"page\" w:x=\"" + Math.Max(1, (int)(x * 1440 / 25.4)) + "\" w:y=\"" + Math.Max(1, (int)(y * 1440 / 25.4)) + "\"/>" +
                    (border ? "<w:pBdr><w:top w:val" + line + "<w:left w:val" + line + "<w:bottom w:val" + line + "<w:right w:val" + line + "</w:pBdr>" : "") +
                    (fill != 0 ? "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + Rgb(fill) + "\"/>" : "") +
                    "<w:spacing w:before=\"0\" w:after=\"0\"/>" + Jc(align) + "</w:pPr>" + Run(ln.TrimEnd('\r'), size, bold, italic, color, font) + "</w:p>");
        }

        static void Table(StringBuilder sb, PageDoc p, PageItem it, PageDoc.Slice sl)
        {
            double total = 0;
            for (int c = 0; c < it.Cols; c++) total += it.ColMm(c);
            sb.Append("<w:tbl><w:tblPr><w:tblpPr w:leftFromText=\"0\" w:rightFromText=\"0\" w:vertAnchor=\"page\" w:horzAnchor=\"page\" w:tblpX=\"" + Math.Max(1, (int)(it.X * 1440 / 25.4)) + "\" w:tblpY=\"" + Math.Max(1, (int)((sl.R.Y - sl.Page * p.Height) * 1440 / 25.4)) + "\"/>" +
                "<w:tblW w:w=\"" + Tw(total) + "\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"57\" w:type=\"dxa\"/><w:right w:w=\"57\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
            for (int c = 0; c < it.Cols; c++) sb.Append("<w:gridCol w:w=\"" + Tw(it.ColMm(c)) + "\"/>");
            sb.Append("</w:tblGrid>");
            string[] tags = { "top", "left", "bottom", "right" };
            int[] sides = { Sheet.Top, Sheet.Left, Sheet.Bottom, Sheet.Right };
            foreach (var row in Grid(it, sl))
            {
                sb.Append("<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"" + Tw(row[0].RowH) + "\" w:hRule=\"atLeast\"/></w:trPr>");
                foreach (var t in row)
                {
                    if (t.Covered && !t.Cont) continue;
                    double w = 0;
                    for (int c = t.C; c < t.C + t.Cols; c++) w += it.ColMm(c);
                    sb.Append("<w:tc><w:tcPr><w:tcW w:w=\"" + Tw(w) + "\" w:type=\"dxa\"/>" + (t.Cols > 1 ? "<w:gridSpan w:val=\"" + t.Cols + "\"/>" : "") +
                        (t.Cont ? "<w:vMerge/>" : t.Rows > 1 ? "<w:vMerge w:val=\"restart\"/>" : "") + "<w:tcBorders>");
                    for (int i = 0; i < 4; i++)
                        if (t.Border[sides[i]] > 0) sb.Append("<w:" + tags[i] + " w:val=\"single\" w:sz=\"" + (t.Border[sides[i]] == 2 ? 12 : 4) + "\" w:space=\"0\" w:color=\"" + (t.Border[sides[i]] == 2 ? "000000" : "808080") + "\"/>");
                    sb.Append("</w:tcBorders>" + (t.Fill != 0 ? "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + Rgb(t.Fill) + "\"/>" : "") + "<w:vAlign w:val=\"center\"/></w:tcPr>" +
                        "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/>" + Jc(t.Align) + "</w:pPr>" + Run(Rich.Strip(t.Text), it.Size, t.Bold, t.Italic, t.Color, it.Font) + "</w:p></w:tc>");
                }
                sb.Append("</w:tr>");
            }
            sb.Append("</w:tbl>");
        }

        // ---------- OpenDocument testo ----------

        // Stili automatici: lo stesso contenuto = lo stesso nome
        class OdtStyles
        {
            public readonly StringBuilder Xml = new StringBuilder();
            readonly Dictionary<string, string> names = new Dictionary<string, string>();
            public string Get(string family, string props)
            {
                string key = family + props, n;
                if (names.TryGetValue(key, out n)) return n;
                names[key] = n = "S" + (names.Count + 1);
                Xml.Append("<style:style style:name=\"" + n + "\" style:family=\"" + family + "\">" + props + "</style:style>");
                return n;
            }
        }

        static string OdtPar(OdtStyles st, string text, double size, bool bold, bool italic, int color, int align, string font = null)
        {
            string n = st.Get("paragraph", "<style:paragraph-properties fo:margin-top=\"0mm\" fo:margin-bottom=\"0mm\" fo:text-align=\"" + (align == Cell.AlignCenter ? "center" : align == Cell.AlignRight ? "end" : "start") + "\"/>" +
                "<style:text-properties fo:font-family=\"" + FileIO.Esc(font ?? "Segoe UI") + "\" fo:font-size=\"" + N(size) + "pt\"" + (bold ? " fo:font-weight=\"bold\"" : "") + (italic ? " fo:font-style=\"italic\"" : "") + (color != 0 ? " fo:color=\"#" + Rgb(color).ToLowerInvariant() + "\"" : "") + "/>");
            return (Rich.Is(text) ? Ods.RichParagraphs(text, (b, i) => st.Get("text", Ods.RichProps(b, i))) : Ods.Paragraphs(text)).Replace("<text:p>", "<text:p text:style-name=\"" + n + "\">");
        }

        static string OdtFrame(OdtStyles st, int z, double x, double y, double w, double h, bool image, int fill, bool border, string inner)
        {
            string g = st.Get("graphic", "<style:graphic-properties style:wrap=\"run-through\" style:run-through=\"foreground\" style:number-wrapped-paragraphs=\"no-limit\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" fo:margin=\"0mm\" fo:padding=\"0mm\" fo:border=\"" +
                (border ? "0.6pt solid #000000" : "none") + "\"" + (fill != 0 ? " draw:fill=\"solid\" draw:fill-color=\"#" + Rgb(fill).ToLowerInvariant() + "\" fo:background-color=\"#" + Rgb(fill).ToLowerInvariant() + "\"" : "") + "/>");
            return "<draw:frame draw:style-name=\"" + g + "\" draw:name=\"F" + z + "\" text:anchor-type=\"paragraph\" draw:z-index=\"" + z + "\" svg:x=\"" + N(x) + "mm\" svg:y=\"" + N(y) + "mm\" svg:width=\"" + N(w) + "mm\"" + (image ? " svg:height=\"" + N(h) + "mm\"" : "") + ">" +
                (image ? inner : "<draw:text-box fo:min-height=\"" + N(h) + "mm\">" + inner + "</draw:text-box>") + "</draw:frame>";
        }

        static string OdtTable(OdtStyles st, PageItem it, PageDoc.Slice sl, double margin, string name)
        {
            var sb = new StringBuilder("<table:table table:name=\"" + FileIO.Esc(name) + "\" table:style-name=\"" +
                st.Get("table", "<style:table-properties style:width=\"" + N(sl.R.Width) + "mm\" table:align=\"left\" fo:margin-left=\"" + N(Math.Max(0, margin)) + "mm\" table:border-model=\"collapsing\"/>") + "\">");
            for (int c = 0; c < it.Cols; c++)
                sb.Append("<table:table-column table:style-name=\"" + st.Get("table-column", "<style:table-column-properties style:column-width=\"" + N(it.ColMm(c)) + "mm\"/>") + "\"/>");
            foreach (var row in Grid(it, sl))
            {
                string rs = st.Get("table-row", "<style:table-row-properties style:min-row-height=\"" + N(row[0].RowH) + "mm\" fo:keep-together=\"always\"/>");
                sb.Append("<table:table-row table:style-name=\"" + rs + "\">");
                foreach (var t in row)
                {
                    if (t.Covered) { sb.Append("<table:covered-table-cell/>"); continue; }
                    string[] tags = { "top", "right", "bottom", "left" };
                    var props = new StringBuilder("<style:table-cell-properties style:vertical-align=\"middle\" fo:padding-top=\"0mm\" fo:padding-bottom=\"0mm\" fo:padding-left=\"1mm\" fo:padding-right=\"1mm\"");
                    for (int side = 0; side < 4; side++)
                        props.Append(" fo:border-" + tags[side] + "=\"" + (t.Border[side] == 0 ? "none" : t.Border[side] == 2 ? "1.5pt solid #000000" : "0.5pt solid #808080") + "\"");
                    if (t.Fill != 0) props.Append(" fo:background-color=\"#" + Rgb(t.Fill).ToLowerInvariant() + "\"");
                    sb.Append("<table:table-cell table:style-name=\"" + st.Get("table-cell", props + "/>") + "\"" + (t.Cols > 1 ? " table:number-columns-spanned=\"" + t.Cols + "\"" : "") + (t.Rows > 1 ? " table:number-rows-spanned=\"" + t.Rows + "\"" : "") +
                        " office:value-type=\"string\">" + OdtPar(st, Rich.Strip(t.Text), it.Size, t.Bold, t.Italic, t.Color, t.Align, it.Font) + "</table:table-cell>");
                }
                sb.Append("</table:table-row>");
            }
            return sb + "</table:table>";
        }

        static void SaveOdt(PageDoc p, string path)
        {
            const double edge = 6, line = 0.5;
            var st = new OdtStyles();
            var body = new StringBuilder();
            var images = new List<string>();
            int pages = p.Pages, z = 0, tn = 0;
            Func<double, bool, string> spacer = (before, brk) => st.Get("paragraph", "<style:paragraph-properties fo:margin-top=\"" + N(Math.Max(0, before)) + "mm\" fo:margin-bottom=\"0mm\" fo:line-height=\"" + N(line) + "mm\"" + (brk ? " fo:break-before=\"page\"" : "") + "/><style:text-properties fo:font-size=\"1pt\"/>");
            for (int page = 0; page < pages; page++)
            {
                body.Append("<text:p text:style-name=\"" + spacer(0, page > 0) + "\">");
                foreach (var it in On(p, page))
                {
                    var b = p.Bounds(it);
                    double y = p.LocalY(it);
                    if (it.IsImage)
                    {
                        byte[] data;
                        if (!p.Images.TryGetValue(it.Image, out data)) continue;
                        if (!images.Contains(it.Image)) images.Add(it.Image);
                        body.Append(OdtFrame(st, z++, b.X, y, b.Width, b.Height, true, 0, it.Border,
                            "<draw:image xlink:href=\"Pictures/image" + (images.IndexOf(it.Image) + 1) + ImageExt(data) + "\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>"));
                        continue;
                    }
                    string text = p.ResolveOn(it.Text, page);
                    if (text.Trim().Length > 0)
                        body.Append(OdtFrame(st, z++, b.X + PageDoc.Pad, y + 0.5, Math.Max(3, b.Width - 2 * PageDoc.Pad + (it.W > 0 ? 0 : 1 + b.Width * 0.03)), Math.Max(1, b.Height - 1), false, it.Fill, it.Border, OdtPar(st, text, it.Size, it.Bold, it.Italic, it.Color, it.Align, it.Font)));
                }
                if (p.Numbers && pages > 1)
                    body.Append(OdtFrame(st, z++, 10, p.Height - 10, p.Width - 20, 5, false, 0, false, OdtPar(st, L.F("pagina {0} di {1}", "page {0} of {1}", page + 1, pages), 8.5, false, false, 0x5A5A5A, Cell.AlignCenter)));
                // le tabelle una sotto l'altra stanno nel testo, così si allungano scrivendoci dentro; quelle affiancate in una cornice
                double at = edge + line;
                var flow = new StringBuilder();
                int pg = page;
                foreach (var t in p.Items.Where(x => x.IsTable).SelectMany(x => p.Slices(x).Where(k => k.Page == pg).Select(k => new { It = x, Sl = k })).OrderBy(x => x.Sl.R.Y))
                {
                    double y = t.Sl.R.Y - page * p.Height;
                    tn++;
                    if (y < at)
                    {
                        body.Append(OdtFrame(st, z++, t.It.X, y, t.Sl.R.Width, t.Sl.R.Height, false, 0, false, OdtTable(st, t.It, t.Sl, 0, "T" + tn) + "<text:p text:style-name=\"" + spacer(0, false) + "\"/>"));
                        continue;
                    }
                    flow.Append("<text:p text:style-name=\"" + spacer(y - at - line, false) + "\"/>" + OdtTable(st, t.It, t.Sl, t.It.X - edge, "T" + tn));
                    at = y + t.Sl.R.Height;
                }
                body.Append("</text:p>").Append(flow);
            }
            body.Append("<text:p text:style-name=\"" + spacer(0, false) + "\"/>");

            const string ns = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" " +
                "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" " +
                "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" office:version=\"1.3\"";
            const string fonts = "<office:font-face-decls><style:font-face style:name=\"Segoe UI\" svg:font-family=\"'Segoe UI'\"/></office:font-face-decls>";
            string content = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content " + ns + ">" + fonts + "<office:automatic-styles>" + st.Xml + "</office:automatic-styles><office:body><office:text>" + body + "</office:text></office:body></office:document-content>";
            string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles " + ns + ">" + fonts + "<office:styles><style:style style:name=\"Standard\" style:family=\"paragraph\"/></office:styles>" +
                "<office:automatic-styles><style:page-layout style:name=\"pm1\"><style:page-layout-properties " + OdfPage(p.Landscape) + " fo:margin-top=\"6mm\" fo:margin-bottom=\"6mm\" fo:margin-left=\"6mm\" fo:margin-right=\"6mm\"/></style:page-layout></office:automatic-styles>" +
                "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\"/></office:master-styles></office:document-styles>";
            const string mime = "application/vnd.oasis.opendocument.text";
            var man = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\">" +
                "<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.3\" manifest:media-type=\"" + mime + "\"/><manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/><manifest:file-entry manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\"/>");
            for (int i = 0; i < images.Count; i++) man.Append(ManifestImage("Pictures/image" + (i + 1), p.Images[images[i]]));
            man.Append("</manifest:manifest>");
            FileIO.WriteSafe(path, file =>
            {
                using (var fs = new FileStream(file, FileMode.Create, FileAccess.Write))
                {
                    var zip = new ZipWriter(fs);
                    zip.Add("mimetype", Encoding.ASCII.GetBytes(mime), false);
                    zip.Add("content.xml", Encoding.UTF8.GetBytes(content), true);
                    zip.Add("styles.xml", Encoding.UTF8.GetBytes(styles), true);
                    for (int i = 0; i < images.Count; i++) zip.Add("Pictures/image" + (i + 1) + ImageExt(p.Images[images[i]]), p.Images[images[i]], false);
                    zip.Add("META-INF/manifest.xml", Encoding.UTF8.GetBytes(man.ToString()), true);
                    zip.Finish();
                }
            });
        }
    }
}
