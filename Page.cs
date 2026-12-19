// Foglio libero: una pagina A4 con testi e tabelle messi dove si vuole, invece della griglia di celle.
// Le misure sono in millimetri dall'angolo in alto a sinistra. Le posizioni si dicono anche come nella Griglia IA di CorbolImg:
// caselle di 1 cm, colonne A, B, C... e righe 1, 2, 3... ("B3"); ogni casella si divide in 10 x 10 millimetri ("B3-E5").
// Ogni tabella ha il suo Sheet (formule, formati, colori). Un testo può mostrare il valore di una cella: {Preventivo!C5}.
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace CorbolCalc
{
    class PageItem
    {
        public int Id;
        public string Name;
        public double X, Y;             // mm
        public double W;                // mm; solo testi: 0 = largo quanto basta (le tabelle sono larghe quanto le colonne)
        public double H;                // mm; solo testi: altezza della casella, 0 = alta quanto il testo (se il testo è più lungo, cresce)
        public string Text = "";        // a capo = \n
        public double Size = 11;        // punti
        public string Font;             // null = Segoe UI
        public bool Bold, Italic;
        // Grassetto o corsivo a tutto l'elemento: quello delle singole parole (Rich.cs) non serve più
        public void SetStyle(bool bold, bool on)
        {
            if (bold) Bold = on; else Italic = on;
            if (IsText) Text = Rich.Without(Text, bold);
        }
        public int Color, Fill;         // ToArgb(), 0 = nessuno
        public int Align;               // Cell.AlignLeft...
        public bool Border;             // testi: riquadro; tabelle: linee tra le celle
        public Sheet Sheet;             // solo tabelle
        public int MinRows = 1, MinCols = 1;

        public bool Repeat;             // testi e immagini: su tutte le pagine (carta intestata, piè di pagina)
        public string Image;            // solo immagini: impronta dei dati in PageDoc.Images; W è la larghezza

        public bool IsTable { get { return Sheet != null; } }
        public bool IsImage { get { return Image != null; } }
        public bool IsText { get { return Sheet == null && Image == null; } }
        public int Rows { get { return Math.Min(300, Math.Max(MinRows, Sheet.UsedRows)); } }
        public int Cols { get { return Math.Min(60, Math.Max(MinCols, Sheet.UsedCols)); } }
        public double RowMm { get { return Size * PageDoc.PtMm * 1.75; } }
        public bool Wrap;               // tabelle: il testo lungo va a capo e la riga si alza
        public Dictionary<int, double> RowMin = new Dictionary<int, double>();      // tabelle: altezza minima di una riga, mm (dai documenti Word)

        // Altezza di una riga
        public double RowH(int r)
        {
            double h, min;
            h = Wrap ? Math.Max(RowMm, PageDoc.WrappedHeight(this, r)) : RowMm;
            return RowMin.TryGetValue(r, out min) ? Math.Max(h, min) : h;
        }
        public double RowsH(int from, int to)
        {
            if (!Wrap && RowMin.Count == 0) return Math.Max(0, to - from) * RowMm;
            double h = 0;
            for (int r = from; r < to; r++) h += RowH(r);
            return h;
        }

        public const int DefaultColPx = 90;   // come MainForm.DefaultWidth
        public double ColMm(int c)
        {
            int w;
            return (Sheet.ColWidths.TryGetValue(c, out w) ? w : DefaultColPx) * 25.4 / 96;
        }
        public void SetColMm(int c, double mm) { Sheet.ColWidths[c] = Math.Max(10, (int)Math.Round(mm * 96 / 25.4)); }
    }

    class PageDoc
    {
        public const double PtMm = 25.4 / 72;   // millimetri in un punto
        public const double Pad = 1;            // margine interno dei testi, mm
        public const string Ext = ".corbolcalc";

        public bool Landscape;
        public readonly List<PageItem> Items = new List<PageItem>();    // in ordine di disegno: l'ultimo sta davanti
        public PageItem Editing;                                        // tabella aperta per scriverci dentro
        public Func<int, int, string, string, object> Ai;               // =AI nelle tabelle
        int nextId = 1;

        public double Width { get { return Landscape ? 297 : 210; } }
        public double Height { get { return Landscape ? 210 : 297; } }

        // ---------- elementi ----------

        public Sheet NewSheet() { return Wire(new Sheet()); }

        // Le tabelle del foglio si vedono tra loro per nome
        public Sheet Wire(Sheet s)
        {
            s.Ai = Ai;
            s.Linked = name => { var t = Items.FirstOrDefault(x => x.IsTable && string.Equals(x.Name, name, StringComparison.CurrentCultureIgnoreCase)); return t == null ? null : t.Sheet; };
            s.LinkedChanged = DropValues;
            return s;
        }

        public void DropValues() { foreach (var x in Items) if (x.IsTable) x.Sheet.DropValues(); }

        // Righe e colonne inserite o eliminate in t: si correggono le formule delle altre tabelle e i valori nei testi ({t!C5})
        public void ApplyShifts(PageItem t)
        {
            foreach (var sh in t.Sheet.Shifts)
            {
                foreach (var o in Items.Where(x => x.IsTable))
                    foreach (var kv in o.Sheet.All.Where(k => Formula.IsFormula(k.Value.Raw) && k.Value.Raw.IndexOf('!') >= 0).ToList())
                    {
                        string raw = Formula.Adjust(kv.Value.Raw, sh.Rows, sh.At, sh.N, t.Name);
                        if (raw != kv.Value.Raw) o.Sheet.SetRaw(Sheet.KeyRow(kv.Key), Sheet.KeyCol(kv.Key), raw);
                    }
                foreach (var x in Items.Where(i => i.IsText))
                    x.Text = RefRx.Replace(x.Text, m => !string.Equals(m.Groups[1].Value.Trim(), t.Name, StringComparison.CurrentCultureIgnoreCase) ? m.Value
                        : "{" + m.Groups[1].Value + "!" + Formula.Adjust("=" + m.Groups[2].Value + m.Groups[3].Value, sh.Rows, sh.At, sh.N).Substring(1) + "}");
                if (sh.Rows && t.RowMin.Count > 0)
                {
                    var moved = new Dictionary<int, double>();
                    foreach (var kv in t.RowMin)
                        if (kv.Key < sh.At) moved[kv.Key] = kv.Value;
                        else if (sh.N > 0 || kv.Key >= sh.At - sh.N) moved[kv.Key + sh.N] = kv.Value;
                    t.RowMin = moved;
                }
                if (sh.Rows && sh.At < t.MinRows) t.MinRows = Math.Max(1, t.MinRows + sh.N);
                if (!sh.Rows && sh.At < t.MinCols) t.MinCols = Math.Max(1, t.MinCols + sh.N);
            }
            t.Sheet.Shifts.Clear();
        }

        // ---------- pagine: una sotto l'altra, la Y degli elementi continua (pagina 2 comincia a Y = Height) ----------

        public const double EndMargin = 15;     // dove una tabella lunga si interrompe, in fondo e in cima alle pagine
        public int MinPages = 1;                // le pagine aggiunte a mano; quelle usate ci sono comunque
        public bool Numbers = true;             // "pagina 1 di 2" se le pagine sono più d'una
        public int Current;                     // quella che si sta guardando: lì finiscono gli elementi nuovi
        int drawPage, drawCount = 1;

        public int PageOf(PageItem it) { return Math.Max(0, (int)Math.Floor((it.Y + 0.01) / Height)); }
        public double LocalY(PageItem it) { return it.Y - PageOf(it) * Height; }

        public int Pages
        {
            get
            {
                int n = MinPages;
                foreach (var it in Items)
                    if (it.IsTable) n = Math.Max(n, Slices(it).Last().Page + 1);
                    else if (!it.Repeat) n = Math.Max(n, PageOf(it) + 1);
                return Math.Min(200, n);
            }
        }

        // Y con la parte dentro la pagina a scatti
        public double SnapY(double y, double step)
        {
            int p = Math.Max(0, (int)Math.Floor(y / Height));
            return p * Height + Math.Min(Height - 1, Math.Round((y - p * Height) / step) * step);
        }

        // Dove comincia e finisce lo spazio per le tabelle che continuano: senza coprire ciò che si ripete su ogni pagina
        double FlowTop { get { double t = EndMargin; foreach (var x in Items.Where(i => i.Repeat)) { double b = LocalY(x) + Bounds(x).Height; if (b < Height / 2) t = Math.Max(t, b + 5); } return t; } }
        double FlowEnd { get { double e = Height - EndMargin; foreach (var x in Items.Where(i => i.Repeat)) { double y = LocalY(x); if (y > Height / 2) e = Math.Min(e, y - 3); } return e; } }

        // Un pezzo di tabella su una pagina: le righe From..To-1, con sopra l'intestazione ripetuta se Head
        public class Slice { public int Page, From, To; public bool Head; public RectangleF R; }

        public List<Slice> Slices(PageItem it)
        {
            var list = new List<Slice>();
            double w = 0, y = LocalY(it);
            for (int c = 0; c < it.Cols; c++) w += it.ColMm(c);
            int rows = it.Rows, page = PageOf(it);
            var hs = Enumerable.Range(0, rows).Select(r => it.RowH(r)).ToArray();
            Func<int, int, double> sum = (from, to) => { double t = 0; for (int r = from; r < to; r++) t += hs[r]; return t; };
            // quante righe da "from" stanno nello spazio
            Func<int, double, int> fit = (from, room) => { int r = from; double t = 0; while (r < rows && t + hs[r] <= room + 0.001) t += hs[r++]; return r - from; };
            Action<int, int, bool> add = (from, to, head) => list.Add(new Slice
            {
                Page = page, From = from, To = to, Head = head,
                R = new RectangleF((float)it.X, (float)(page * Height + y), (float)w, (float)(sum(from, to) + (head ? hs[0] : 0)))
            });
            if (y + sum(0, rows) <= Height + 0.5) { add(0, rows, false); return list; }
            bool hd = rows > 2 && it.Sheet.HasHeader();
            double top = FlowTop, end = FlowEnd;
            int at = Math.Min(rows, Math.Max(hs[0] + hs[Math.Min(1, rows - 1)] > end - y && rows > 1 && hs[0] <= end - y ? 1 : 2, fit(0, end - y)));
            add(0, at, false);
            while (at < rows && list.Count < 100)
            {
                page++;
                y = top;
                int n = Math.Max(1, fit(at, end - top - (hd ? hs[0] : 0)));
                int to = Math.Min(rows, at + n);
                add(at, to, hd);
                at = to;
            }
            return list;
        }

        public double FullHeight(PageItem it) { return it.IsTable ? it.RowsH(0, it.Rows) : Bounds(it).Height; }
        // Dove finisce, anche se continua in altre pagine
        public double Bottom(PageItem it) { return it.IsTable ? Slices(it).Last().R.Bottom : Bounds(it).Bottom; }

        // Un testo che finirebbe oltre il fondo della pagina va in cima alla successiva
        public void FitDown(PageItem it)
        {
            double need = it.IsTable ? it.RowsH(0, Math.Min(3, it.Rows)) : FullHeight(it);
            if (LocalY(it) + need > Height - EndMargin + 0.5 && need < Height / 2) it.Y = (PageOf(it) + 1) * Height + FlowTop;
        }

        // Una tabella è cresciuta: quello che stava sotto e ora sarebbe coperto scende
        public void PushDown(PageItem t, double oldBottom)
        {
            double now = Bottom(t);
            if (now <= oldBottom + 0.01) return;
            var tb = Bounds(t);
            var moved = new List<double[]> { new[] { tb.Left, tb.Right, oldBottom, now } };    // sinistra, destra, fondo prima, fondo adesso
            foreach (var x in Items.Where(i => i != t && !i.Repeat && i.Y >= oldBottom - 1).OrderBy(i => i.Y).ToList())
            {
                var b = Bounds(x);
                double oldTop = x.Y, oldEnd = Bottom(x), need = x.Y;
                foreach (var m in moved)
                    if (b.Left < m[1] && b.Right > m[0] && oldTop >= m[2] - 1) need = Math.Max(need, m[3] + Math.Max(0, Math.Min(10, oldTop - m[2])));
                if (need <= oldTop + 0.01) continue;
                x.Y = need;
                FitDown(x);
                moved.Add(new[] { b.Left, b.Right, oldEnd, Bottom(x) });
            }
        }

        public void SetLandscape(bool on)
        {
            if (on == Landscape) return;
            var was = Items.Select(x => new { Item = x, Page = PageOf(x), Y = LocalY(x) }).ToList();
            Landscape = on;
            foreach (var w in was)
            {
                w.Item.Y = w.Page * Height + Math.Min(w.Y, Height - 1);
                KeepInside(w.Item);
            }
        }

        // La tabella che continua su questa pagina da una precedente, o null: una pagina così non si può togliere
        public PageItem ContinuedOn(int page)
        {
            return Items.FirstOrDefault(x => x.IsTable && PageOf(x) < page && Slices(x).Last().Page >= page);
        }

        // Toglie una pagina con quello che c'è sopra; le successive salgono
        public void DeletePage(int page)
        {
            if (ContinuedOn(page) != null) return;
            int n = Pages;
            Items.RemoveAll(x => !x.Repeat && PageOf(x) == page);
            foreach (var x in Items.Where(x => !x.Repeat && PageOf(x) > page)) x.Y -= Height;
            MinPages = Math.Max(1, n - 1);
        }

        public double TextSize = 11;    // dimensione dei testi nuovi
        public string TextFont;         // carattere degli elementi nuovi; null = Segoe UI

        // null o Segoe UI = quello normale
        public void SetFont(PageItem it, string family)
        {
            if (it.IsImage) return;
            double bottom = Bottom(it);
            it.Font = family == "Segoe UI" ? null : family;
            if (it.IsTable) PushDown(it, bottom);      // con il testo a capo le righe cambiano altezza
            KeepInside(it);
        }

        // Tutto il foglio, e quello che si aggiunge dopo
        public void SetFontAll(string family)
        {
            TextFont = family == "Segoe UI" ? null : family;
            foreach (var it in Items) SetFont(it, family);
        }

        public PageItem Add(bool table, string name)
        {
            var it = new PageItem { Id = nextId++, Y = Math.Max(0, Math.Min(Current, Pages - 1)) * Height, Font = TextFont, Size = TextSize };
            if (table) { it.Sheet = NewSheet(); it.Border = true; it.Size = 10; }
            it.Name = FreeName(name, table);
            Items.Add(it);
            return it;
        }

        public string FreeName(string wanted, bool table)
        {
            wanted = (wanted ?? "").Trim().Replace("!", "").Replace("'", "").Replace("{", "").Replace("}", "");
            if (wanted.Length == 0)
            {
                string b = table ? L.T("Tabella", "Table") : L.T("Testo", "Text");
                for (int i = 1; ; i++) if (ByName(b + " " + i) == null) return b + " " + i;
            }
            if (ByName(wanted) == null) return wanted;
            for (int i = 2; ; i++) if (ByName(wanted + " " + i) == null) return wanted + " " + i;
        }

        public PageItem ByName(string name)
        {
            name = (name ?? "").Trim();
            return Items.FirstOrDefault(x => string.Equals(x.Name, name, StringComparison.CurrentCultureIgnoreCase));
        }

        static readonly Dictionary<string, string> Numerals = new Dictionary<string, string>
        {
            { "uno", "1" }, { "due", "2" }, { "tre", "3" }, { "quattro", "4" }, { "cinque", "5" }, { "sei", "6" }, { "sette", "7" }, { "otto", "8" }, { "nove", "9" }, { "dieci", "10" },
            { "one", "1" }, { "two", "2" }, { "three", "3" }, { "four", "4" }, { "five", "5" }
        };

        // Per confrontare i nomi detti a voce: minuscole, senza accenti, articoli e punteggiatura, numeri in cifre
        public static string Plain(string s)
        {
            s = (s ?? "").ToLowerInvariant().Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder();
            foreach (char ch in s)
                if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark) sb.Append(char.IsLetterOrDigit(ch) ? ch : ' ');
            var words = sb.ToString().Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            var articles = new HashSet<string> { "il", "lo", "la", "i", "gli", "le", "l", "un", "una", "uno", "the", "a", "an" };
            while (words.Count > 1 && articles.Contains(words[0])) words.RemoveAt(0);
            string v;
            return string.Join(" ", words.Select(w => Numerals.TryGetValue(w, out v) ? v : w));
        }

        // Quello di cui si parla: il nome, poi parte del nome, poi il testo scritto, poi "la tabella" se ce n'è una sola.
        // null se non si trova o se non è chiaro quale
        public PageItem Find(string said, PageItem selected)
        {
            string p = Plain(said);
            if (p.Length == 0) return null;
            if (Regex.IsMatch(p, @"^(questo|questa|quello|quella|selezionato|selezionata|selezione|this|it|selected)( (testo|tabella|text|table))?$")) return selected;
            Func<Func<PageItem, bool>, PageItem> only = f => { var l = Items.Where(f).ToList(); return l.Count == 1 ? l[0] : null; };
            var r = only(x => Plain(x.Name) == p) ?? only(x => (" " + Plain(x.Name) + " ").Contains(" " + p + " "));
            if (r != null) return r;
            r = only(x => x.IsText && (" " + Plain(Rich.Strip(x.Text)) + " ").Contains(" " + p + " "));
            if (r != null) return r;
            if (p == "tabella" || p == "table") return selected != null && selected.IsTable ? selected : only(x => x.IsTable);
            if (p == "testo" || p == "scritta" || p == "text") return selected != null && selected.IsText ? selected : only(x => x.IsText);
            if (p == "immagine" || p == "foto" || p == "image" || p == "picture" || p == "photo") return selected != null && selected.IsImage ? selected : only(x => x.IsImage);
            return only(x => p.StartsWith("tabella ") && x.IsTable && Plain(x.Name) == p.Substring(8)) ??
                   only(x => p.StartsWith("testo ") && x.IsText && Plain(x.Name) == p.Substring(6));
        }

        // ---------- immagini ----------

        // I dati stanno qui una volta sola: i passi di annulla e gli elementi hanno solo l'impronta
        public Dictionary<string, byte[]> Images = new Dictionary<string, byte[]>();
        static readonly Dictionary<string, Bitmap> bitmaps = new Dictionary<string, Bitmap>();

        static string ImageKey(byte[] data)
        {
            using (var sha = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "").Substring(0, 24).ToLowerInvariant();
        }

        // Il file scelto dall'utente: dritto (le foto dei telefoni), non più grande del necessario, in PNG o JPEG
        public static byte[] PrepareImage(byte[] file)
        {
            const int Max = 1600;
            using (var ms = new MemoryStream(file))
            using (var img = System.Drawing.Image.FromStream(ms))
            {
                bool png = img.RawFormat.Equals(System.Drawing.Imaging.ImageFormat.Png), jpg = img.RawFormat.Equals(System.Drawing.Imaging.ImageFormat.Jpeg);
                bool turned = false;
                if (img.PropertyIdList.Contains(0x112))
                {
                    int o = img.GetPropertyItem(0x112).Value[0];
                    var f = o == 3 ? RotateFlipType.Rotate180FlipNone : o == 6 ? RotateFlipType.Rotate90FlipNone : o == 8 ? RotateFlipType.Rotate270FlipNone : RotateFlipType.RotateNoneFlipNone;
                    if (f != RotateFlipType.RotateNoneFlipNone) { img.RotateFlip(f); turned = true; }
                }
                if (!turned && (png || jpg) && Math.Max(img.Width, img.Height) <= Max) return file;
                double k = Math.Min(1, (double)Max / Math.Max(img.Width, img.Height));
                using (var small = new Bitmap(Math.Max(1, (int)(img.Width * k)), Math.Max(1, (int)(img.Height * k))))
                using (var res = new MemoryStream())
                {
                    using (var g = Graphics.FromImage(small))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(img, new Rectangle(0, 0, small.Width, small.Height));
                    }
                    if (jpg)
                        using (var ep = new System.Drawing.Imaging.EncoderParameters(1))
                        {
                            ep.Param[0] = new System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 92L);
                            small.Save(res, System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders().First(c => c.FormatID == System.Drawing.Imaging.ImageFormat.Jpeg.Guid), ep);
                        }
                    else small.Save(res, System.Drawing.Imaging.ImageFormat.Png);
                    return res.ToArray();
                }
            }
        }

        Bitmap BitmapOf(PageItem it)
        {
            Bitmap b;
            if (bitmaps.TryGetValue(it.Image, out b)) return b;
            byte[] data;
            if (Images.TryGetValue(it.Image, out data))
                try
                {
                    using (var ms = new MemoryStream(data))
                    using (var img = System.Drawing.Image.FromStream(ms)) b = new Bitmap(img);
                }
                catch { b = null; }
            bitmaps[it.Image] = b;
            return b;
        }

        public void SetImage(PageItem it, byte[] data)
        {
            it.Image = ImageKey(data);
            Images[it.Image] = data;
        }

        // Un logo entra in 45 x 25 mm, un'immagine in 80 x 100
        public PageItem AddImage(byte[] data, string name, bool logo)
        {
            var it = Add(false, name);
            SetImage(it, data);
            var b = BitmapOf(it);
            double ratio = b == null ? 1 : (double)b.Width / b.Height;
            it.W = Math.Max(5, Math.Round(logo ? Math.Min(45, 25 * ratio) : Math.Min(80, 100 * ratio)));
            return it;
        }

        // ---------- posizioni ----------

        static readonly Regex AddrRx = new Regex(@"^\s*([A-Za-z]{1,2})\s*(\d{1,2})(?:\s*[-.]\s*([A-Ja-j])\s*(\d{1,2}))?\s*$");

        // "B3" = angolo della casella di 1 cm; "B3-E5" = il millimetro E5 dentro quella casella
        public bool ParseAddress(string s, out double x, out double y)
        {
            x = y = 0;
            var m = AddrRx.Match(s ?? "");
            if (!m.Success) return false;
            int c = Sheet.ColIndex(m.Groups[1].Value), r = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) - 1;
            x = c * 10; y = r * 10;
            if (m.Groups[3].Success)
            {
                int rr = int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture);
                if (rr < 1 || rr > 10) return false;
                x += char.ToUpperInvariant(m.Groups[3].Value[0]) - 'A';
                y += rr - 1;
            }
            return r >= 0 && x < Width && y < Height;
        }

        public static string Address(double x, double y)
        {
            int xi = Math.Max(0, (int)Math.Round(x)), yi = Math.Max(0, (int)Math.Round(y));
            string a = Sheet.ColName(xi / 10) + (yi / 10 + 1).ToString(CultureInfo.InvariantCulture);
            return xi % 10 == 0 && yi % 10 == 0 ? a : a + "-" + (char)('A' + xi % 10) + (yi % 10 + 1).ToString(CultureInfo.InvariantCulture);
        }

        public string Address(PageItem it)
        {
            return Address(it.X, LocalY(it)) + (Pages > 1 ? L.F(" a pagina {0}", " on page {0}", PageOf(it) + 1) : "");
        }

        // Dentro la pagina: per intero se ci sta, altrimenti almeno l'angolo
        public void KeepInside(PageItem it)
        {
            var r = Bounds(it);
            it.X = Math.Round(Math.Max(0, Math.Min(it.X, Math.Max(0, Width - r.Width))), 2);
            // dentro la sua pagina; una tabella può continuare nella successiva, qui ne restano almeno due righe
            int page = Math.Min(199, PageOf(it));
            double max = it.IsTable && it.Rows > 3 ? Height - EndMargin - it.RowsH(0, 2) : Height - FullHeight(it);
            it.Y = Math.Round(page * Height + Math.Max(0, Math.Min(it.Y - page * Height, Math.Max(0, max))), 2);
        }

        // ---------- misure e disegno (1 unità = 1 mm: chi chiama imposta la scala) ----------

        static readonly Dictionary<string, Font> fonts = new Dictionary<string, Font>();
        static readonly HashSet<string> families = new HashSet<string>(FontFamily.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);

        public static string Family(string f) { return f != null && families.Contains(f) ? f : "Segoe UI"; }
        public static string FamilyOf(PageItem it) { return it.Font != null && families.Contains(it.Font) ? it.Font : "Segoe UI"; }

        // I caratteri da scegliere: quelli con normale, grassetto e corsivo (gli altri darebbero errore scrivendo)
        static string[] choices;
        public static string[] Choices
        {
            get
            {
                return choices ?? (choices = FontFamily.Families.Where(f => f.Name.Length > 0 && f.Name[0] != '@' &&
                    new[] { FontStyle.Regular, FontStyle.Bold, FontStyle.Italic, FontStyle.Bold | FontStyle.Italic }.All(s => f.IsStyleAvailable(s)))
                    .Select(f => f.Name).Distinct().OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToArray());
            }
        }

        // Il nome come lo si dice o scrive ("times new roman", "segoe ui"); loose = basta l'inizio ("times"). null = non c'è
        public static string FindFont(string said, bool loose)
        {
            Func<string, string> key = n => new string((n ?? "").ToLowerInvariant().Where(char.IsLetterOrDigit).ToArray());
            string k = key(said);
            if (k.Length == 0) return null;
            int num = FontNumber(said);
            if (num > 0 && num <= Choices.Length) return Choices[num - 1];
            return Choices.FirstOrDefault(n => key(n) == k) ?? (loose && k.Length > 2 ? Choices.Where(n => key(n).StartsWith(k)).OrderBy(n => n.Length).FirstOrDefault() : null);
        }

        // "73", "numero 73", "numero settantatré": il numero nell'elenco dei caratteri, 0 = non è un numero
        public static int FontNumber(string said)
        {
            string k = Regex.Replace(Plain(said), @"^(?:numero|number|n)\s+", "").Replace(" ", "");
            int n;
            if (int.TryParse(k, NumberStyles.None, CultureInfo.InvariantCulture, out n)) return n;
            for (n = 1; n < 1000; n++) if (NumberWord(n).Replace("é", "e") == k) return n;
            return 0;
        }

        // Da 1 a 999 in lettere, come lo scrive la dettatura
        public static string NumberWord(int n)
        {
            if (n >= 100) return (n >= 200 ? NumberWord(n / 100) : "") + "cento" + (n % 100 == 0 ? "" : NumberWord(n % 100));
            if (n <= 20) return PageVoice.Numbers[n];
            string ten = new[] { "venti", "trenta", "quaranta", "cinquanta", "sessanta", "settanta", "ottanta", "novanta" }[n / 10 - 2];
            int u = n % 10;
            return (u == 1 || u == 8 ? ten.Substring(0, ten.Length - 1) : ten) + (u == 0 ? "" : u == 3 ? "tré" : PageVoice.Numbers[u]);
        }

        static Font FontOf(double pt, bool bold, bool italic, string family = "Segoe UI")
        {
            string k = family + pt.ToString("0.##", CultureInfo.InvariantCulture) + (bold ? "b" : "") + (italic ? "i" : "");
            Font f;
            if (!fonts.TryGetValue(k, out f))
                {
                var style = (bold ? FontStyle.Bold : 0) | (italic ? FontStyle.Italic : 0);
                // qualche carattere non ha il normale o il corsivo
                try { f = new Font(family, (float)(pt * PtMm), style, GraphicsUnit.World); }
                catch (ArgumentException) { f = new Font("Segoe UI", (float)(pt * PtMm), style, GraphicsUnit.World); }
                fonts[k] = f;
            }
            return f;
        }

        static Graphics measure;
        static Graphics Measure
        {
            get
            {
                if (measure == null)
                {
                    measure = Graphics.FromImage(new Bitmap(4, 4));
                    measure.ScaleTransform(12, 12);
                    measure.TextRenderingHint = TextRenderingHint.AntiAlias;
                }
                return measure;
            }
        }

        static StringFormat Fmt(int align, bool wrap)
        {
            var sf = new StringFormat(StringFormat.GenericTypographic);
            sf.FormatFlags = StringFormatFlags.NoClip | (wrap ? 0 : StringFormatFlags.NoWrap);
            sf.Trimming = StringTrimming.None;
            sf.Alignment = align == Cell.AlignCenter ? StringAlignment.Center : align == Cell.AlignRight ? StringAlignment.Far : StringAlignment.Near;
            return sf;
        }

        // Quanto serve in altezza a una riga per il testo delle sue celle. Di un'unione su più righe tiene conto l'ultima.
        public static double WrappedHeight(PageItem it, int r)
        {
            double need = 0;
            int cols = it.Cols;
            for (int c = 0; c < cols; c++)
            {
                int r1 = r, c2 = c;
                double above = 0;
                var m = it.Sheet.Merges.Count == 0 ? null : it.Sheet.MergeAt(r, c);
                if (m != null)
                {
                    if (m.Value.C1 != c || Math.Min(m.Value.R2, it.Rows - 1) != r) continue;
                    r1 = m.Value.R1; c2 = Math.Min(cols - 1, m.Value.C2);
                    above = it.RowsH(r1, r);
                }
                string t = it.Sheet.Display(r1, c);
                if (t.Length == 0) continue;
                var x = it.Sheet.Get(r1, c);
                double w = -2;
                for (int i = c; i <= c2; i++) w += it.ColMm(i);
                need = Math.Max(need, TextHeight(t, FontOf(it.Size, it.Bold || (x != null && x.Bold), it.Italic || (x != null && x.Italic), FamilyOf(it)), w) + 1.2 - above);
            }
            return need;
        }

        static readonly Dictionary<string, float> heights = new Dictionary<string, float>();

        static double TextHeight(string t, Font f, double w)
        {
            string k = f.Name + f.Size + f.Style + "|" + w.ToString("0.0", CultureInfo.InvariantCulture) + "|" + t;
            float h;
            if (heights.TryGetValue(k, out h)) return h;
            if (heights.Count > 20000) heights.Clear();
            using (var sf = Fmt(0, true)) h = Measure.MeasureString(t, f, new SizeF((float)Math.Max(1, w), 10000f), sf).Height;
            return heights[k] = h;
        }

        // Altezza di una riga di testo, e quanti caratteri di un testo stanno in un'altezza (per dividerlo tra due pagine)
        public double LineHeight(PageItem it)
        {
            return TextHeight("Ag", FontOf(it.Size, it.Bold, it.Italic, FamilyOf(it)), 1000);
        }

        public int FitChars(PageItem it, double height)
        {
            int chars, lines;
            if (Rich.Is(it.Text))
            {
                var l = LayRich(it.Text, it);
                int n = (int)Math.Floor((height + 0.1) / LineHeight(it));
                return n <= 0 ? 0 : l[Math.Min(n, l.Count) - 1].End;
            }
            using (var sf = Fmt(0, true))
            {
                sf.FormatFlags = StringFormatFlags.LineLimit;
                Measure.MeasureString(it.Text, FontOf(it.Size, it.Bold, it.Italic, FamilyOf(it)), new SizeF((float)Math.Max(1, it.W - 2 * Pad), (float)height), sf, out chars, out lines);
            }
            return chars;
        }

        static readonly Regex RefRx = new Regex(@"\{([^{}!]+)!\$?([A-Za-z]{1,3})\$?(\d{1,4})\}");

        // ---------- testi con qualche parola in grassetto o corsivo (Rich.cs) ----------

        class RichPiece { public string Text; public Font F; public float X; }
        class RichLine { public List<RichPiece> Pieces = new List<RichPiece>(); public float W; public int End; }      // End: caratteri fino a qui

        static readonly Dictionary<string, List<RichLine>> laid = new Dictionary<string, List<RichLine>>();

        static List<RichLine> LayRich(string text, PageItem it)
        {
            double width = it.W > 0 ? Math.Max(1, it.W - 2 * Pad) : 0;
            string family = FamilyOf(it), key = family + "|" + it.Size.ToString(CultureInfo.InvariantCulture) + it.Bold + it.Italic + width.ToString("0.00", CultureInfo.InvariantCulture) + "|" + text;
            List<RichLine> res;
            if (laid.TryGetValue(key, out res)) return res;
            if (laid.Count > 2000) laid.Clear();
            res = new List<RichLine>();
            var spans = Rich.Parse(text);
            string t = string.Concat(spans.Select(x => x.Text).ToArray());
            var fonts = new Font[t.Length];
            int at = 0;
            foreach (var s in spans)
            {
                var f = FontOf(it.Size, it.Bold || s.B, it.Italic || s.I, family);
                for (int i = 0; i < s.Text.Length; i++) fonts[at++] = f;
            }
            using (var sf = Fmt(0, false))
            {
                sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                Func<int, int, RichLine> line = (from, to) =>
                {
                    var l = new RichLine();
                    for (int i = from; i < to; )
                    {
                        int j = i;
                        while (j < to && fonts[j] == fonts[i]) j++;
                        string p = t.Substring(i, j - i);
                        l.Pieces.Add(new RichPiece { Text = p, F = fonts[i], X = l.W });
                        l.W += Measure.MeasureString(p, fonts[i], new SizeF(10000f, 10000f), sf).Width;
                        i = j;
                    }
                    return l;
                };
                for (int s = 0; s <= t.Length; )
                {
                    int e = t.IndexOf('\n', s);
                    if (e < 0) e = t.Length;
                    int pos = s;
                    do
                    {
                        int fit = pos;
                        if (width <= 0) fit = e;
                        else
                        {
                            int k = pos;
                            while (k < e)
                            {
                                while (k < e && char.IsWhiteSpace(t[k])) k++;
                                while (k < e && !char.IsWhiteSpace(t[k])) k++;
                                if (line(pos, k).W > width) break;
                                fit = k;
                            }
                            // una parola più lunga della riga
                            if (fit == pos && pos < e) for (fit = pos + 1; fit < e && line(pos, fit + 1).W <= width; ) fit++;
                        }
                        var l = line(pos, fit);
                        pos = fit;
                        while (pos < e && char.IsWhiteSpace(t[pos])) pos++;
                        l.End = pos;
                        res.Add(l);
                    } while (pos < e);
                    s = e + 1;
                }
            }
            return laid[key] = res;
        }

        static readonly Regex PageRx = new Regex(@"\{\s*(?:(pagina|page)|pagine|pages)\s*\}", RegexOptions.IgnoreCase);

        // {Tabella!C5} -> il valore della cella, com'è mostrato nella tabella
        public string ResolveOn(string text, int page) { drawPage = page; drawCount = Pages; return Resolve(text); }

        public string Resolve(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf('{') < 0) return text ?? "";
            text = PageRx.Replace(text, m => (m.Groups[1].Success ? drawPage + 1 : drawCount).ToString(CultureInfo.InvariantCulture));
            return RefRx.Replace(text, m =>
            {
                var t = ByName(m.Groups[1].Value);
                int r, c;
                if (t == null || !t.IsTable || !Sheet.ParseAddress(m.Groups[2].Value + m.Groups[3].Value, out r, out c)) return "#REF!";
                return t.Sheet.Display(r, c);
            });
        }

        public RectangleF Bounds(PageItem it)
        {
            if (it.IsTable)
            {
                return Slices(it)[0].R;
            }
            if (it.IsImage)
            {
                var bmp = BitmapOf(it);
                double iw = it.W > 0 ? it.W : 40;
                return new RectangleF((float)it.X, (float)it.Y, (float)iw, (float)(bmp == null ? iw : iw * bmp.Height / bmp.Width));
            }
            string t = Resolve(it.Text);
            if (t.Length == 0 || t.EndsWith("\n")) t += " .";
            if (Rich.Is(t))
            {
                var l = LayRich(t, it);
                return new RectangleF((float)it.X, (float)it.Y, (float)(it.W > 0 ? it.W : l.Max(x => x.W) + 0.6 + 2 * Pad), (float)Math.Max(it.H, l.Count * LineHeight(it) + Pad));
            }
            using (var sf = Fmt(0, it.W > 0))
            {
                var s = Measure.MeasureString(t, FontOf(it.Size, it.Bold, it.Italic, FamilyOf(it)), new SizeF(it.W > 0 ? (float)Math.Max(1, it.W - 2 * Pad) : 10000f, 10000f), sf);
                double w = it.W > 0 ? it.W : s.Width + 0.6 + 2 * Pad;
                return new RectangleF((float)it.X, (float)it.Y, (float)w, (float)Math.Max(it.H, s.Height + 2 * Pad * 0.5));
            }
        }

        // Una pagina (da 0); l'origine è il suo angolo in alto a sinistra
        public void Draw(Graphics g, int page, PageItem skip)
        {
            g.TextRenderingHint = TextRenderingHint.AntiAlias;
            drawPage = page;
            drawCount = Pages;
            foreach (var it in Items)
            {
                if (it == skip) continue;
                if (!it.IsTable && !it.Repeat && PageOf(it) != page) continue;
                var st = g.Save();
                g.TranslateTransform(0, (float)(-(it.Repeat && !it.IsTable ? PageOf(it) : page) * Height));
                if (it.IsTable) { foreach (var s in Slices(it)) if (s.Page == page) DrawTable(g, it, s); }
                else if (it.IsImage) DrawImage(g, it);
                else DrawText(g, it);
                g.Restore(st);
            }
            if (Numbers && drawCount > 1)
                using (var sf = Fmt(Cell.AlignCenter, false))
                using (var br = new SolidBrush(System.Drawing.Color.FromArgb(90, 90, 90)))
                    g.DrawString(L.F("pagina {0} di {1}", "page {0} of {1}", page + 1, drawCount), FontOf(8.5, false, false), br, new RectangleF(0, (float)Height - 10, (float)Width, 6), sf);
        }

        void DrawImage(Graphics g, PageItem it)
        {
            var b = Bounds(it);
            var bmp = BitmapOf(it);
            if (bmp != null)
                using (var at = new System.Drawing.Imaging.ImageAttributes())
                {
                    at.SetWrapMode(WrapMode.TileFlipXY);     // senza, i bordi sbiadiscono
                    var im = g.InterpolationMode;
                    g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                    g.DrawImage(bmp, new[] { new PointF(b.Left, b.Top), new PointF(b.Right, b.Top), new PointF(b.Left, b.Bottom) }, new RectangleF(0, 0, bmp.Width, bmp.Height), GraphicsUnit.Pixel, at);
                    g.InterpolationMode = im;
                }
            if (it.Border || bmp == null) using (var p = new Pen(System.Drawing.Color.Black, 0.2f)) g.DrawRectangle(p, b.X, b.Y, b.Width, b.Height);
        }

        void DrawText(Graphics g, PageItem it)
        {
            var b = Bounds(it);
            if (it.Fill != 0) using (var br = new SolidBrush(System.Drawing.Color.FromArgb(it.Fill))) g.FillRectangle(br, b);
            if (it.Border) using (var p = new Pen(System.Drawing.Color.Black, 0.2f)) g.DrawRectangle(p, b.X, b.Y, b.Width, b.Height);
            // qualche decimo in più: un carattere misurato giusto giusto non deve andare a capo
            var r = new RectangleF(b.X + (float)Pad, b.Y + (float)Pad * 0.5f, b.Width - 2 * (float)Pad + (it.W > 0 ? 0f : 0.6f), b.Height + 1);
            using (var sf = Fmt(it.Align, it.W > 0))
            using (var br = new SolidBrush(it.Color != 0 ? System.Drawing.Color.FromArgb(it.Color) : System.Drawing.Color.Black))
            {
                string t = Resolve(it.Text);
                if (!Rich.Is(t)) { g.DrawString(t, FontOf(it.Size, it.Bold, it.Italic, FamilyOf(it)), br, r, sf); return; }
                float y = r.Y, h = (float)LineHeight(it);
                using (var near = Fmt(0, false))
                    foreach (var l in LayRich(t, it))
                    {
                        float x = r.X + (it.Align == Cell.AlignCenter ? (r.Width - l.W) / 2 : it.Align == Cell.AlignRight ? r.Width - l.W : 0);
                        foreach (var p in l.Pieces) g.DrawString(p.Text, p.F, br, new PointF(x + p.X, y), near);
                        y += h;
                    }
            }
        }

        void DrawTable(Graphics g, PageItem it, Slice part)
        {
            var s = it.Sheet;
            int cols = it.Cols;
            var xs = new float[cols + 1];
            xs[0] = (float)it.X;
            for (int c = 0; c < cols; c++) xs[c + 1] = xs[c] + (float)it.ColMm(c);
            float y0 = part.R.Y;
            // le righe di questo pezzo, con l'intestazione in cima se continua da un'altra pagina
            var map = new List<int>();
            if (part.Head) map.Add(0);
            for (int r = part.From; r < part.To; r++) map.Add(r);
            var ys = new float[map.Count + 1];
            ys[0] = y0;
            for (int i = 0; i < map.Count; i++) ys[i + 1] = ys[i] + (float)it.RowH(map[i]);

            using (var line = new Pen(System.Drawing.Color.FromArgb(160, 166, 175), 0.15f))
                for (int i = 0; i < map.Count; i++)
                    for (int c = 0; c < cols; c++)
                    {
                        int r = map[i], r2 = r, c2 = c;
                        var m = s.Merges.Count == 0 ? null : s.MergeAt(r, c);
                        if (m != null)
                        {
                            if (m.Value.R1 != r || m.Value.C1 != c) continue;
                            r2 = part.Head && i == 0 ? r : Math.Min(part.To - 1, m.Value.R2); c2 = Math.Min(cols - 1, m.Value.C2);
                        }
                        var rc = new RectangleF(xs[c], ys[i], xs[c2 + 1] - xs[c], ys[Math.Min(map.Count, i + r2 - r + 1)] - ys[i]);
                        var x = s.Get(r, c);
                        int fill = x != null && x.Fill != 0 ? x.Fill : it.Fill;
                        if (fill != 0) using (var br = new SolidBrush(System.Drawing.Color.FromArgb(fill))) g.FillRectangle(br, rc);
                        if (it.Border) g.DrawRectangle(line, rc.X, rc.Y, rc.Width, rc.Height);
                        string t = s.Display(r, c);
                        if (t.Length == 0) continue;
                        object v;
                        try { v = s.Value(r, c); } catch (CalcError e) { v = new ErrorValue(e.Code); }
                        int align = x != null && x.Align != 0 ? x.Align : Units.IsNumber(v) ? Cell.AlignRight : v is bool || v is ErrorValue ? Cell.AlignCenter : Cell.AlignLeft;
                        int color = x != null && x.Color != 0 ? x.Color : v is ErrorValue ? System.Drawing.Color.FromArgb(185, 28, 28).ToArgb() : it.Color != 0 ? it.Color : System.Drawing.Color.Black.ToArgb();
                        using (var sf = Fmt(align, false))
                        using (var br = new SolidBrush(System.Drawing.Color.FromArgb(color)))
                        {
                            sf.FormatFlags = it.Wrap ? StringFormatFlags.NoClip : StringFormatFlags.NoWrap;
                            sf.Trimming = StringTrimming.EllipsisCharacter;
                            sf.LineAlignment = StringAlignment.Center;
                            g.DrawString(it.Wrap ? t : t.Replace("\n", " "), FontOf(it.Size, it.Bold || (x != null && x.Bold), it.Italic || (x != null && x.Italic), FamilyOf(it)), br,
                                         new RectangleF(rc.X + 1, rc.Y, Math.Max(0.1f, rc.Width - 2), rc.Height), sf);
                        }
                    }

            // Bordi scelti con Formato > Bordi, sopra tutto il resto
            for (int i = 0; i < map.Count; i++)
            for (int c = 0; c < cols; c++)
            {
                int r = map[i];
                var bc = s.Get(r, c);
                if (bc == null || bc.Borders == 0) continue;
                float x1 = xs[c], x2 = xs[c + 1], y1 = ys[i], y2 = ys[i + 1];
                for (int side = 0; side < 4; side++)
                {
                    int w = bc.Border(side);
                    if (w == 0) continue;
                    var m = s.MergeAt(r, c);
                    if (m != null && ((side == Sheet.Top && r > m.Value.R1) || (side == Sheet.Bottom && r < m.Value.R2) || (side == Sheet.Left && c > m.Value.C1) || (side == Sheet.Right && c < m.Value.C2))) continue;
                    using (var p = new Pen(System.Drawing.Color.Black, w == 2 ? 0.5f : 0.25f))
                    {
                        if (side == Sheet.Top) g.DrawLine(p, x1, y1, x2, y1);
                        else if (side == Sheet.Bottom) g.DrawLine(p, x1, y2, x2, y2);
                        else if (side == Sheet.Left) g.DrawLine(p, x1, y1, x1, y2);
                        else g.DrawLine(p, x2, y1, x2, y2);
                    }
                }
            }
        }

        // Colonne larghe quanto il contenuto (tra 12 e 80 mm)
        public void FitColumns(PageItem it)
        {
            for (int c = 0; c < it.Cols; c++)
            {
                double w = 12;
                for (int r = 0; r < it.Rows; r++)
                {
                    string t = it.Sheet.Display(r, c);
                    if (t.Length == 0) continue;
                    var m = it.Sheet.MergeAt(r, c);
                    if (m != null && m.Value.Cols > 1) continue;
                    var x = it.Sheet.Get(r, c);
                    using (var sf = Fmt(0, false))
                        w = Math.Max(w, Measure.MeasureString(t, FontOf(it.Size, it.Bold || (x != null && x.Bold), it.Italic || (x != null && x.Italic), FamilyOf(it)), new SizeF(10000f, 10000f), sf).Width + 4);
                }
                it.SetColMm(c, Math.Min(80, w));
            }
        }

        // Porta la tabella a una larghezza totale, le colonne in proporzione
        public void SetTableWidth(PageItem it, double mm)
        {
            double now = Bounds(it).Width;
            mm = Math.Max(it.Cols * 4, mm);
            var w = Enumerable.Range(0, it.Cols).Select(c => it.ColMm(c) * mm / now).ToList();
            for (int c = 0; c < w.Count; c++) it.SetColMm(c, w[c]);
        }

        // Elementi che escono dal foglio (non verrebbero stampati per intero)
        public IEnumerable<PageItem> Outside()
        {
            return Items.Where(x => { var b = Bounds(x); return b.Right > Width + 0.5 || (!x.IsTable && b.Bottom > (PageOf(x) + 1) * Height + 0.5); });
        }

        // ---------- salvataggio (JSON), usato anche per annulla ----------

        // withImages: il file. Senza: i passi di annulla, che sono tanti e non devono ripetere i dati delle immagini
        public string ToJson(bool withImages = false)
        {
            var items = new List<object>();
            foreach (var it in Items)
            {
                var o = new Dictionary<string, object> { { "id", it.Id }, { "name", it.Name }, { "x", it.X }, { "y", it.Y }, { "size", it.Size } };
                if (it.W > 0) o["w"] = it.W;
                if (it.H > 0) o["h"] = it.H;
                if (it.Font != null) o["font"] = it.Font;
                if (it.Wrap) o["wrap"] = true;
                if (it.RowMin.Count > 0) o["rowmin"] = it.RowMin.OrderBy(k => k.Key).Select(k => new object[] { k.Key, k.Value }).ToList();
                if (it.Bold) o["bold"] = true;
                if (it.Italic) o["italic"] = true;
                if (it.Color != 0) o["color"] = it.Color;
                if (it.Fill != 0) o["fill"] = it.Fill;
                if (it.Align != 0) o["align"] = it.Align;
                if (it.Border) o["border"] = true;
                if (it.Repeat) o["repeat"] = true;
                if (it.IsImage) o["image"] = it.Image;
                else if (!it.IsTable) o["text"] = it.Text;
                else
                {
                    o["rows"] = it.MinRows;
                    o["cols"] = it.MinCols;
                    o["widths"] = it.Sheet.ColWidths.OrderBy(k => k.Key).Select(k => new[] { k.Key, k.Value }).ToList();
                    o["merges"] = it.Sheet.Merges.Select(m => m.ToString()).ToList();
                    var cells = new List<object>();
                    foreach (var kv in it.Sheet.All.OrderBy(k => k.Key))
                    {
                        var x = kv.Value;
                        var co = new Dictionary<string, object> { { "a", Sheet.Address(Sheet.KeyRow(kv.Key), Sheet.KeyCol(kv.Key)) } };
                        if (!string.IsNullOrEmpty(x.Raw)) co["v"] = x.Raw;
                        if (x.Format != null) co["f"] = x.Format;
                        if (x.Fill != 0) co["fill"] = x.Fill;
                        if (x.Color != 0) co["color"] = x.Color;
                        if (x.Bold) co["bold"] = true;
                        if (x.Italic) co["italic"] = true;
                        if (x.Borders != 0) co["borders"] = x.Borders;
                        if (x.Align != 0) co["align"] = x.Align;
                        cells.Add(co);
                    }
                    o["cells"] = cells;
                }
                items.Add(o);
            }
            var root = new Dictionary<string, object> { { "corbolcalc", "page" }, { "version", 1 }, { "landscape", Landscape }, { "pages", MinPages }, { "numbers", Numbers }, { "items", items } };
            if (TextSize != 11) root["size"] = TextSize;
            if (TextFont != null) root["font"] = TextFont;
            if (withImages)
            {
                var used = new Dictionary<string, object>();
                byte[] data;
                foreach (var it in Items.Where(x => x.IsImage))
                    if (Images.TryGetValue(it.Image, out data)) used[it.Image] = Convert.ToBase64String(data);
                if (used.Count > 0) root["images"] = used;
            }
            return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(root);
        }

        static double Dbl(Dictionary<string, object> o, string k, double def) { object v; return o.TryGetValue(k, out v) && v != null ? Convert.ToDouble(v, CultureInfo.InvariantCulture) : def; }
        static int Int(Dictionary<string, object> o, string k, int def) { object v; return o.TryGetValue(k, out v) && v != null ? Convert.ToInt32(v, CultureInfo.InvariantCulture) : def; }
        static bool Bool(Dictionary<string, object> o, string k) { object v; return o.TryGetValue(k, out v) && v is bool && (bool)v; }
        static string Str(Dictionary<string, object> o, string k) { object v; return o.TryGetValue(k, out v) ? v as string : null; }
        static IEnumerable List(Dictionary<string, object> o, string k) { object v; return o.TryGetValue(k, out v) && v is IEnumerable && !(v is string) ? (IEnumerable)v : new object[0]; }

        public void FromJson(string json)
        {
            var root = new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.DeserializeObject(json) as Dictionary<string, object>;
            if (root == null || Str(root, "corbolcalc") != "page") throw new Exception(L.T("non è un foglio libero di CorbolCalc", "not a CorbolCalc free page"));
            Landscape = Bool(root, "landscape");
            MinPages = Math.Max(1, Math.Min(200, Int(root, "pages", 1)));
            Numbers = !root.ContainsKey("numbers") || Bool(root, "numbers");
            TextFont = Str(root, "font");
            TextSize = Math.Max(5, Math.Min(120, Dbl(root, "size", 11)));
            Items.Clear();
            nextId = 1;
            object images;
            if (root.TryGetValue("images", out images) && images is Dictionary<string, object>)
                foreach (var kv in (Dictionary<string, object>)images)
                {
                    var data = Convert.FromBase64String((string)kv.Value);
                    Images[ImageKey(data)] = data;
                }
            foreach (var o in List(root, "items").OfType<Dictionary<string, object>>())
            {
                var it = new PageItem
                {
                    Id = Int(o, "id", nextId), Name = Str(o, "name") ?? "?", X = Dbl(o, "x", 0), Y = Dbl(o, "y", 0), W = Dbl(o, "w", 0), H = Dbl(o, "h", 0), Size = Math.Max(1, Dbl(o, "size", 11)),
                    Bold = Bool(o, "bold"), Italic = Bool(o, "italic"), Color = Int(o, "color", 0), Fill = Int(o, "fill", 0), Align = Int(o, "align", 0), Border = Bool(o, "border"), Repeat = Bool(o, "repeat"),
                    Text = Str(o, "text") ?? "", Image = Str(o, "image"), Font = Str(o, "font"), Wrap = Bool(o, "wrap")
                };
                foreach (var w in List(o, "rowmin").OfType<object[]>()) it.RowMin[Convert.ToInt32(w[0])] = Convert.ToDouble(w[1], CultureInfo.InvariantCulture);
                if (o.ContainsKey("cells"))
                {
                    var s = it.Sheet = NewSheet();
                    it.MinRows = Math.Max(1, Int(o, "rows", 1));
                    it.MinCols = Math.Max(1, Int(o, "cols", 1));
                    foreach (var w in List(o, "widths").OfType<object[]>()) s.ColWidths[Convert.ToInt32(w[0])] = Convert.ToInt32(w[1]);
                    foreach (var co in List(o, "cells").OfType<Dictionary<string, object>>())
                    {
                        int r, c;
                        if (!Sheet.ParseAddress(Str(co, "a"), out r, out c)) continue;
                        s.Load(r, c, new Cell
                        {
                            Raw = Str(co, "v"), Format = Str(co, "f"), Fill = Int(co, "fill", 0), Color = Int(co, "color", 0), Bold = Bool(co, "bold"), Italic = Bool(co, "italic"),
                            Borders = Int(co, "borders", 0), Align = Int(co, "align", 0)
                        });
                    }
                    foreach (var m in List(o, "merges").OfType<string>())
                    {
                        Range g;
                        if (s.ParseRange(m, out g)) s.LoadMerge(g);
                    }
                }
                nextId = Math.Max(nextId, it.Id) + 1;
                Items.Add(it);
            }
        }

        public void Save(string path)
        {
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, ToJson(true), new UTF8Encoding(false));
            if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
        }
    }
}
