// Il foglio libero sullo schermo: la pagina A4 su carta millimetrata, i righelli con lettere e numeri (1 casella = 1 cm, come la
// scacchiera di CorbolImg), selezione, trascinamento, scrittura dei testi e annulla. Le tabelle aperte per scriverci dentro sono
// una DataGridView messa sopra da MainForm.Page.cs.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace CorbolCalc
{
    class PageView : ScrollableControl
    {
        public readonly PageDoc Page;
        public PageItem Selected;
        public bool ShowGrid = true;

        public event Action Changed, SelectionChanged, LeaveTable;
        public event Action<PageItem> OpenTable, OpenImage;
        public Func<bool, bool, byte[]> PickImage;         // (logo, chiedi sempre) -> dati dell'immagine, o null
        public event Action<Point, double, double> Menu;   // punto sullo schermo del controllo, posizione in mm
        public event Action<string> Info;

        readonly float dpi;
        double zoom = 1;
        readonly List<string> undo = new List<string>(), redo = new List<string>();

        enum Drag { None, Pending, Move, Width, Height, Both }
        Drag drag;
        Point dragFrom;
        double startX, startY, startW, startH;
        string dragBefore;
        RichBox editor;
        PageItem editorItem;
        bool editorNew;

        public PageView(PageDoc page)
        {
            Page = page;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            using (var g = CreateGraphics()) dpi = g.DpiX;
            BackColor = Color.FromArgb(229, 231, 235);
            AutoScroll = true;
            UpdateSize();
        }

        // ---------- misure ----------

        double K { get { return dpi / 25.4 * zoom; } }      // pixel per mm
        int S(int px) { return (int)Math.Round(px * dpi / 96f); }
        int Ruler { get { return S(22); } }
        int Gap { get { return S(18); } }
        int PagePxW { get { return (int)Math.Round(Page.Width * K); } }
        int PagePxH { get { return (int)Math.Round(Page.Height * K); } }

        Point Origin
        {
            get
            {
                int free = ClientSize.Width - Ruler - PagePxW;
                return new Point(Ruler + Math.Max(Gap, free / 2) + AutoScrollPosition.X, Ruler + Gap + AutoScrollPosition.Y);
            }
        }

        int Pitch { get { return PagePxH + Gap; } }     // da una pagina alla successiva

        Rectangle PageRect(int page) { var o = Origin; return new Rectangle(o.X, o.Y + page * Pitch, PagePxW, PagePxH); }

        // Porta in vista una pagina (da 0)
        public void GoTo(int page)
        {
            AutoScrollPosition = new Point(-AutoScrollPosition.X, page * Pitch);
            Page.Current = page;
            Invalidate();
        }

        public Rectangle ToScreen(RectangleF mm)
        {
            var o = Origin;
            int pg = Math.Max(0, (int)Math.Floor((mm.Top + 0.01) / Page.Height));
            int x1 = o.X + (int)Math.Round(mm.Left * K), y1 = o.Y + pg * Pitch + (int)Math.Round((mm.Top - pg * Page.Height) * K);
            return new Rectangle(x1, y1, (int)Math.Round(mm.Width * K), (int)Math.Round(mm.Height * K));
        }

        public double MmX(int px) { return (px - Origin.X) / K; }
        // In una fessura tra due pagine vale la più vicina
        public double MmY(int py)
        {
            int rel = py - Origin.Y;
            int pg = Math.Max(0, Math.Min(Page.Pages - 1, (int)Math.Floor((rel + Gap / 2.0) / Pitch)));
            return pg * Page.Height + Math.Max(0, Math.Min(Page.Height - 0.1, (rel - pg * Pitch) / K));
        }

        public double Zoom
        {
            get { return zoom; }
            set
            {
                double z = Math.Max(0.25, Math.Min(4, value));
                if (Math.Abs(z - zoom) < 0.001) return;
                EndAll();
                zoom = z;
                UpdateSize();
                if (Info != null) Info("Zoom " + (int)Math.Round(zoom * 100) + "%");
            }
        }

        public void FitWidth() { Zoom = (ClientSize.Width - Ruler - 2 * Gap - SystemInformation.VerticalScrollBarWidth) / (Page.Width * dpi / 25.4); }

        void UpdateSize()
        {
            AutoScrollMinSize = new Size(Ruler + PagePxW + 2 * Gap, Ruler + Page.Pages * Pitch + Gap);
            Invalidate();
        }

        // Il focus a un controllo figlio (la casella di testo, la tabella) non deve far saltare la pagina
        protected override Point ScrollToControl(Control c) { return DisplayRectangle.Location; }
        protected override void OnScroll(ScrollEventArgs se) { base.OnScroll(se); Invalidate(); }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if ((ModifierKeys & Keys.Control) != 0) { Zoom = zoom * (e.Delta > 0 ? 1.1 : 1 / 1.1); return; }
            base.OnMouseWheel(e);
            Invalidate();
        }

        // ---------- modifiche e annulla ----------

        // Una modifica = un passo di annulla (niente passo se non è cambiato nulla)
        public bool Change(Action a)
        {
            EndAll();
            return Commit(Page.ToJson(), a);
        }

        bool Commit(string before, Action a)
        {
            if (a != null) a();
            Page.DropValues();
            if (Page.ToJson() == before) { Invalidate(); return false; }
            PushUndo(before);
            return true;
        }

        public void PushUndo(string before)
        {
            undo.Add(before);
            if (undo.Count > 100) undo.RemoveAt(0);
            redo.Clear();
            Touched();
        }

        void Touched()
        {
            Page.DropValues();
            UpdateSize();
            if (Changed != null) Changed();
        }

        public bool Undo() { return Swap(undo, redo); }
        public bool Redo() { return Swap(redo, undo); }

        bool Swap(List<string> from, List<string> to)
        {
            EndAll();
            if (from.Count == 0) return false;
            string s = from[from.Count - 1];
            from.RemoveAt(from.Count - 1);
            to.Add(Page.ToJson());
            int id = Selected == null ? -1 : Selected.Id;
            Page.FromJson(s);
            Selected = Page.Items.FirstOrDefault(x => x.Id == id);
            Touched();
            if (SelectionChanged != null) SelectionChanged();
            return true;
        }

        public void Select(PageItem it)
        {
            if (Selected == it) { Invalidate(); return; }
            Selected = it;
            Invalidate();
            if (SelectionChanged != null) SelectionChanged();
        }

        // Porta l'elemento in vista
        public void Reveal(PageItem it)
        {
            var r = ToScreen(Page.Bounds(it));
            var p = new Point(-AutoScrollPosition.X, -AutoScrollPosition.Y);
            if (r.Top < Ruler + S(20)) p.Y += r.Top - Ruler - S(40);
            else if (r.Bottom > ClientSize.Height) p.Y += Math.Min(r.Bottom - ClientSize.Height + S(20), r.Top - Ruler - S(40));
            if (r.Left < Ruler) p.X += r.Left - Ruler - S(20);
            AutoScrollPosition = p;
            Invalidate();
        }

        public void EndAll()
        {
            EndText(true);
            if (Page.Editing != null && LeaveTable != null) LeaveTable();
        }

        // ---------- scrivere un testo ----------

        public void EditText(PageItem it, bool isNew)
        {
            EndAll();
            Select(it);
            var r = ToScreen(Page.Bounds(it));
            editorItem = it;
            editorNew = isNew;
            var box = new RichBox
            {
                Multiline = true, WordWrap = it.W > 0, BorderStyle = BorderStyle.FixedSingle, ScrollBars = RichTextBoxScrollBars.None, DetectUrls = false,
                Font = new Font(PageDoc.Choices.Contains(PageDoc.FamilyOf(it)) ? PageDoc.FamilyOf(it) : "Segoe UI", (float)Math.Max(6, it.Size * PageDoc.PtMm * K), (it.Bold ? FontStyle.Bold : 0) | (it.Italic ? FontStyle.Italic : 0), GraphicsUnit.Pixel)
            };
            editor = box;
            int tall = 0;        // altezza del testo con gli a capo
            Action size = () =>
            {
                var s = Size.Empty;
                using (var bold = new Font(box.Font, box.Font.Style | FontStyle.Bold)) s = TextRenderer.MeasureText(box.Text + "MM", bold);
                box.Size = new Size(it.W > 0 ? Math.Max(r.Width, S(60)) : Math.Max(S(160), s.Width + S(10)), Math.Max(Math.Max(r.Height, s.Height + S(8)), tall + S(6)));
            };
            box.Location = r.Location;
            size();
            box.TextChanged += delegate { size(); };
            box.ContentsResized += (s, e) => { if (e.NewRectangle.Height != tall) { tall = e.NewRectangle.Height; size(); } };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter && !e.Shift) { e.SuppressKeyPress = true; EndText(true); Focus(); }
                else if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; box.SelectedText = "\n"; }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; EndText(false); Focus(); }
                else if (e.KeyCode == Keys.A && e.Control) { e.SuppressKeyPress = true; box.SelectAll(); }
            };
            box.LostFocus += delegate { if (editor == box && !IsDisposed) BeginInvoke((MethodInvoker)delegate { if (editor == box && !box.Focused) EndText(true); }); };
            Controls.Add(box);
            box.Load(it.Text);
            box.SelectAll();
            box.SelectionAlignment = it.Align == Cell.AlignCenter ? HorizontalAlignment.Center : it.Align == Cell.AlignRight ? HorizontalAlignment.Right : HorizontalAlignment.Left;
            box.ClearUndo();
            box.Focus();
            if (Info != null) Info(L.T("Invio conferma, Maiusc+Invio va a capo, Esc annulla. Ctrl+B e Ctrl+I: grassetto e corsivo alle parole scelte", "Enter confirms, Shift+Enter starts a new line, Esc cancels. Ctrl+B and Ctrl+I: bold and italic for the chosen words"));
        }

        void EndText(bool ok)
        {
            var box = editor;
            if (box == null) return;
            editor = null;                 // prima di toglierla: perdendo il focus richiamerebbe qui
            var it = editorItem;
            // tutto in grassetto: vale per l'elemento; solo qualche parola: segni nel testo
            var spans = Rich.TrimEnd(box.Spans());
            bool bold = spans.Count > 0 && spans.All(x => x.B || x.Text.Trim().Length == 0), italic = spans.Count > 0 && spans.All(x => x.I || x.Text.Trim().Length == 0);
            string t = Rich.Build(spans.Select(x => new Span { Text = x.Text, B = x.B && !bold, I = x.I && !italic }));
            Action write = () => { it.Text = t; it.Bold = bold; it.Italic = italic; };
            bool had = box.Focused;
            Controls.Remove(box);
            box.Dispose();
            if (had) Focus();
            if (editorNew)
            {
                // testo appena creato: è già nella pagina, ma il passo di annulla comincia da prima
                Page.Items.Remove(it);
                string before = Page.ToJson();
                if (ok && t.Length > 0) Commit(before, () => { write(); Page.Items.Add(it); Page.KeepInside(it); });
                else Select(null);
            }
            else if (ok) Commit(Page.ToJson(), () => { if (t.Length > 0) write(); });
            Invalidate();
        }

        // Grassetto o corsivo alle parole scelte nella casella; false se non si sta scrivendo
        public bool ToggleText(bool bold)
        {
            if (editor == null) return false;
            editor.Toggle(bold);
            return true;
        }

        public void NewText(double x, double y)
        {
            EndAll();
            var it = Page.Add(false, null);
            it.X = Snap(x, 5); it.Y = Page.SnapY(y, 5);
            EditText(it, true);
        }

        // ---------- mouse e tastiera ----------

        static double Snap(double v, double step) { return Math.Round(v / step) * step; }

        // Il rettangolo dell'elemento, o uno per pagina se è una tabella che continua
        IEnumerable<RectangleF> Parts(PageItem it)
        {
            return it.IsTable ? Page.Slices(it).Select(s => s.R) : new[] { Page.Bounds(it) };
        }

        PageItem Hit(Point p)
        {
            for (int i = Page.Items.Count - 1; i >= 0; i--)
            {
                foreach (var b in Parts(Page.Items[i]))
                {
                    var r = ToScreen(b);
                    r.Inflate(S(3), S(3));
                    if (r.Contains(p)) return Page.Items[i];
                }
            }
            return null;
        }

        Rectangle WidthHandle(PageItem it)
        {
            var r = ToScreen(Page.Bounds(it));
            int h = S(9);
            return new Rectangle(r.Right - h / 2 + S(2), r.Top + r.Height / 2 - h / 2, h, h);
        }

        // Solo le caselle di testo: in basso l'altezza, nell'angolo larghezza e altezza insieme
        Rectangle HeightHandle(PageItem it)
        {
            var r = ToScreen(Page.Bounds(it));
            int h = S(9);
            return new Rectangle(r.Left + r.Width / 2 - h / 2, r.Bottom - h / 2 + S(2), h, h);
        }

        Rectangle CornerHandle(PageItem it)
        {
            var r = ToScreen(Page.Bounds(it));
            int h = S(9);
            return new Rectangle(r.Right - h / 2 + S(2), r.Bottom - h / 2 + S(2), h, h);
        }

        // Quale maniglia dell'elemento scelto è sotto il mouse
        Drag HandleAt(Point p)
        {
            var it = Selected;
            if (it == null || it == Page.Editing) return Drag.None;
            if (it.IsText && CornerHandle(it).Contains(p)) return Drag.Both;
            if (it.IsText && HeightHandle(it).Contains(p)) return Drag.Height;
            if (WidthHandle(it).Contains(p)) return Drag.Width;
            return Drag.None;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            EndAll();
            base.OnMouseDown(e);
            drag = Drag.None;
            guides.Clear();
            var handle = HandleAt(e.Location);
            var it = handle != Drag.None ? Selected : Hit(e.Location);
            Select(it);
            if (e.Button == MouseButtons.Right) { if (Menu != null) Menu(e.Location, MmX(e.X), MmY(e.Y)); return; }
            if (e.Button != MouseButtons.Left || it == null) return;
            drag = handle != Drag.None ? handle : Drag.Pending;
            dragFrom = e.Location;
            var b0 = Page.Bounds(it);
            startX = it.X; startY = it.Y; startW = b0.Width; startH = b0.Height;
            dragBefore = Page.ToJson();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (drag == Drag.None || Selected == null)
            {
                var hd = HandleAt(e.Location);
                Cursor = hd == Drag.Width ? Cursors.SizeWE : hd == Drag.Height ? Cursors.SizeNS : hd == Drag.Both ? Cursors.SizeNWSE : Hit(e.Location) != null ? Cursors.SizeAll : Cursors.Default;
                return;
            }
            int dx = e.X - dragFrom.X, dy = e.Y - dragFrom.Y;
            if (drag == Drag.Pending)
            {
                if (Math.Abs(dx) < S(4) && Math.Abs(dy) < S(4)) return;
                drag = Drag.Move;
            }
            bool fine = (ModifierKeys & Keys.Alt) != 0;
            double step = fine ? 1 : 5;    // a scatti di mezzo centimetro; con Alt al millimetro e senza guide
            var it = Selected;
            if (drag == Drag.Move)
            {
                double x = startX + dx / K;
                int top = ToScreen(new RectangleF(0, (float)startY, 1, 1)).Y + dy;
                double y = MmY(top);
                guides.Clear();
                double? gx = null, gy = null;
                if (!fine)
                {
                    it.X = x; it.Y = y;
                    Page.KeepInside(it);
                    gx = Attract(it, true, x - it.X); gy = Attract(it, false, y - it.Y);
                }
                it.X = gx ?? Snap(x, step);
                it.Y = gy ?? Page.SnapY(y, step);
                Page.KeepInside(it);
                if (!fine) ShowGuides(it, gx != null, gy != null);
                if (Info != null) Info(Where(Page, it));
            }
            else
            {
                guides.Clear();
                bool toX = false, toY = false;
                double w = 0, h = 0;
                if (drag != Drag.Height)
                {
                    w = startW + dx / K;
                    double edge = it.X + w, near = fine ? 0 : GuideMm;
                    double? to = null;
                    foreach (var t in Targets(it, true).Where(k => !k.Center))
                        if (Math.Abs(t.At - edge) <= near) { near = Math.Abs(t.At - edge); to = t.At; }
                    w = Math.Max(10, to != null ? to.Value - it.X : Snap(w, step));
                    if (it.IsTable) Page.SetTableWidth(it, w); else it.W = w;
                    toX = to != null;
                }
                if (drag != Drag.Width)
                {
                    // il bordo di sotto si attacca a quelli degli altri elementi della pagina
                    h = startH + dy / K;
                    double top = Page.LocalY(it), edge = top + h, near = fine ? 0 : GuideMm;
                    double? to = null;
                    foreach (var t in Targets(it, false).Where(k => !k.Center))
                        if (Math.Abs(t.At - edge) <= near) { near = Math.Abs(t.At - edge); to = t.At; }
                    h = Math.Max(3, Math.Min(Page.Height - top, to != null ? to.Value - top : Snap(h, step)));
                    it.H = h;
                    toY = to != null;
                }
                if (toX || toY) ShowGuides(it, toX, toY);
                if (Info != null)
                {
                    var b = Page.Bounds(it);
                    Info(drag == Drag.Width ? L.F("{0}: largo {1} mm", "{0}: {1} mm wide", it.Name, w)
                        : L.F("{0}: {1:0.#} × {2:0.#} mm (Alt: al millimetro)", "{0}: {1:0.#} × {2:0.#} mm (Alt: by the millimetre)", it.Name, b.Width, b.Height));
                }
            }
            Invalidate();
        }

        // ---------- guide di allineamento ----------

        // Trascinando, i bordi e il centro di un elemento si attaccano a quelli degli altri nella stessa pagina e al centro del foglio

        class Target { public double At; public bool Center; public RectangleF R; }     // dove allinearsi, e il rettangolo da cui viene (Y della pagina)
        class Guide { public bool Vertical; public double At, From, To; public int Page; }
        readonly List<Guide> guides = new List<Guide>();

        double GuideMm { get { return Math.Min(2.5, S(6) / K); } }      // quanto vicino bisogna arrivare

        // Il pezzo dell'elemento che sta nella pagina, con la Y della pagina
        IEnumerable<RectangleF> OnPage(PageItem it, int page)
        {
            float top = (float)(page * Page.Height);
            if (it.IsTable) return Page.Slices(it).Where(s => s.Page == page).Select(s => new RectangleF(s.R.X, s.R.Y - top, s.R.Width, s.R.Height));
            if (!it.Repeat && Page.PageOf(it) != page) return new RectangleF[0];
            var b = Page.Bounds(it);
            return new[] { new RectangleF(b.X, (float)Page.LocalY(it), b.Width, b.Height) };
        }

        static double[] Lines(RectangleF r, bool vertical)
        {
            return vertical ? new double[] { r.Left, r.Left + r.Width / 2, r.Right } : new double[] { r.Top, r.Top + r.Height / 2, r.Bottom };
        }

        // I bordi si allineano ai bordi, il centro al centro
        static IEnumerable<double> Matching(RectangleF r, bool vertical, Target t) { return Lines(r, vertical).Where((v, i) => (i == 1) == t.Center); }

        IEnumerable<Target> Targets(PageItem it, bool vertical)
        {
            int page = Page.PageOf(it);
            var all = new RectangleF(0, 0, (float)Page.Width, (float)Page.Height);
            yield return new Target { At = vertical ? Page.Width / 2 : Page.Height / 2, Center = true, R = all };
            foreach (var o in Page.Items)
            {
                if (o == it) continue;
                foreach (var r in OnPage(o, page))
                    for (int i = 0; i < 3; i++) yield return new Target { At = Lines(r, vertical)[i], Center = i == 1, R = r };
            }
        }

        // La X (o la Y) che allinea l'elemento a quello più vicino, o null. off: quanto il mouse è oltre il bordo del foglio
        double? Attract(PageItem it, bool vertical, double off)
        {
            if (Math.Abs(off) > 0.1) return null;
            var parts = OnPage(it, Page.PageOf(it)).ToList();
            if (parts.Count == 0) return null;
            double best = GuideMm, move = 0;
            bool found = false;
            foreach (var t in Targets(it, vertical))
                foreach (double v in Matching(parts[0], vertical, t))
                    if (Math.Abs(t.At - v) < best) { best = Math.Abs(t.At - v); move = t.At - v; found = true; }
            return found ? (vertical ? it.X : it.Y) + move : (double?)null;
        }

        // Le linee da mostrare: tutte quelle su cui l'elemento adesso è allineato
        void ShowGuides(PageItem it, bool x, bool y)
        {
            int page = Page.PageOf(it);
            var parts = OnPage(it, page).ToList();
            if (parts.Count == 0) return;
            var me = parts[0];
            foreach (bool vertical in new[] { true, false })
            {
                if (!(vertical ? x : y)) continue;
                foreach (var t in Targets(it, vertical))
                {
                    if (!Matching(me, vertical, t).Any(v => Math.Abs(v - t.At) < 0.06)) continue;
                    double from = vertical ? Math.Min(me.Top, t.R.Top) : Math.Min(me.Left, t.R.Left), to = vertical ? Math.Max(me.Bottom, t.R.Bottom) : Math.Max(me.Right, t.R.Right);
                    var same = guides.FirstOrDefault(k => k.Vertical == vertical && Math.Abs(k.At - t.At) < 0.06);
                    if (same != null) { same.From = Math.Min(same.From, from); same.To = Math.Max(same.To, to); }
                    else guides.Add(new Guide { Vertical = vertical, At = t.At, From = from, To = to, Page = page });
                }
            }
        }

        void PaintGuides(Graphics g)
        {
            if (guides.Count == 0) return;
            using (var p = new Pen(Color.FromArgb(219, 39, 119), Math.Max(1, S(1))) { DashStyle = DashStyle.Dash })
                foreach (var k in guides)
                {
                    var pr = PageRect(k.Page);
                    float at = (float)(k.At * K), a = (float)((k.From - 3) * K), b = (float)((k.To + 3) * K);
                    if (k.Vertical) g.DrawLine(p, pr.X + at, pr.Y + a, pr.X + at, pr.Y + b);
                    else g.DrawLine(p, pr.X + a, pr.Y + at, pr.X + b, pr.Y + at);
                }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            bool moved = drag == Drag.Move || drag == Drag.Width || drag == Drag.Height || drag == Drag.Both;
            drag = Drag.None;
            if (guides.Count > 0) { guides.Clear(); Invalidate(); }
            if (moved) { Commit(dragBefore, null); if (SelectionChanged != null) SelectionChanged(); }
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            drag = Drag.None;
            if (e.Button != MouseButtons.Left) return;
            var it = Hit(e.Location);
            if (it != null) Open(it);
            else
            {
                double x = MmX(e.X), y = MmY(e.Y);
                if (Enumerable.Range(0, Page.Pages).Any(i => PageRect(i).Contains(e.Location))) NewText(x, y);
            }
        }

        // Scrivere dentro: il testo, o le celle della tabella
        public void Open(PageItem it)
        {
            if (it.IsText) EditText(it, false);
            else if (it.IsImage) { if (OpenImage != null) OpenImage(it); }
            else if (OpenTable != null) OpenTable(it);
        }

        public static string Where(PageDoc p, PageItem it)
        {
            return string.Format(CultureInfo.CurrentCulture, "{0}: {1}  ({2:0.#} × {3:0.#} mm)", it.Name, p.Address(it), it.X, p.LocalY(it));
        }

        protected override bool IsInputKey(Keys k)
        {
            switch (k & Keys.KeyCode) { case Keys.Left: case Keys.Right: case Keys.Up: case Keys.Down: return true; }
            return base.IsInputKey(k);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Handled || Selected == null) return;
            var it = Selected;
            if (e.KeyCode == Keys.Escape) { Select(null); e.Handled = true; return; }
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.F2) { e.Handled = true; e.SuppressKeyPress = true; Open(it); return; }
            if (e.Control || e.Alt) return;
            double step = e.Shift ? 10 : 1;      // frecce: 1 mm; con Maiusc 1 cm
            int dx = e.KeyCode == Keys.Right ? 1 : e.KeyCode == Keys.Left ? -1 : 0, dy = e.KeyCode == Keys.Down ? 1 : e.KeyCode == Keys.Up ? -1 : 0;
            if (dx == 0 && dy == 0) return;
            e.Handled = true;
            Change(() => { it.X += dx * step; it.Y += dy * step; Page.KeepInside(it); });
            if (Info != null) Info(Where(Page, it));
            if (SelectionChanged != null) SelectionChanged();
        }

        // ---------- disegno ----------

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            int pages = Page.Pages;
            g.Clear(BackColor);
            // quella a metà dello schermo è la pagina "corrente"
            Page.Current = Math.Max(0, Math.Min(pages - 1, (ClientSize.Height / 2 - Origin.Y) / Math.Max(1, Pitch)));
            for (int pg = 0; pg < pages; pg++)
            {
                var pr = PageRect(pg);
                if (pr.Bottom < 0 || pr.Top > ClientSize.Height) continue;
                using (var br = new SolidBrush(Color.FromArgb(40, 0, 0, 0))) g.FillRectangle(br, pr.X + S(3), pr.Y + S(3), pr.Width, pr.Height);
                g.FillRectangle(Brushes.White, pr);
                if (ShowGrid) PaintGrid(g, pr);
                using (var p = new Pen(Color.FromArgb(156, 163, 175))) g.DrawRectangle(p, pr);

                var st = g.Save();
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.SetClip(pr);
                g.TranslateTransform(pr.X, pr.Y);
                g.ScaleTransform((float)K, (float)K);
                Page.Draw(g, pg, editor != null ? editorItem : null);
                g.Restore(st);
            }

            var accent = Color.FromArgb(5, 150, 105);
            using (var f = new Font("Segoe UI", 7.5f))
            {
                // i nomi, per sapere come chiamare gli elementi a voce
                if (ShowGrid)
                    foreach (var it in Page.Items)
                    {
                        if (it == Page.Editing) continue;
                        var r = ToScreen(Page.Bounds(it));
                        bool sel = it == Selected;
                        var sz = TextRenderer.MeasureText(it.Name, f);
                        var tag = new Rectangle(r.X - S(2), r.Y - sz.Height - S(1), sz.Width, sz.Height);
                        if (sel) using (var br = new SolidBrush(accent)) g.FillRectangle(br, tag);
                        TextRenderer.DrawText(g, it.Name, f, tag.Location, sel ? Color.White : Color.FromArgb(150, 5, 150, 105));
                    }
                if (Selected != null && Selected != Page.Editing && editor == null)
                {
                    using (var p = new Pen(accent, S(1)))
                        foreach (var b in Parts(Selected))
                        {
                            var r = ToScreen(b);
                            r.Inflate(S(2), S(2));
                            g.DrawRectangle(p, r);
                        }
                    var handles = Selected.IsText ? new[] { WidthHandle(Selected), HeightHandle(Selected), CornerHandle(Selected) } : new[] { WidthHandle(Selected) };
                    using (var p = new Pen(accent, S(1)))
                        foreach (var h in handles)
                        {
                            g.FillRectangle(Brushes.White, h);
                            g.DrawRectangle(p, h);
                        }
                }
                PaintGuides(g);
                PaintRulers(g, pages, f);
            }
            base.OnPaint(e);
        }

        // Carta millimetrata: linee ogni millimetro (se c'è posto), mezzo centimetro e centimetro
        void PaintGrid(Graphics g, Rectangle pr)
        {
            using (var p1 = new Pen(Color.FromArgb(238, 247, 243)))
            using (var p5 = new Pen(Color.FromArgb(220, 239, 231)))
            using (var p10 = new Pen(Color.FromArgb(183, 222, 206)))
            {
                int first = K >= 3 ? 1 : K >= 1.2 ? 5 : 10;
                foreach (int pass in new[] { 1, 5, 10 })
                {
                    if (pass < first) continue;
                    var p = pass == 1 ? p1 : pass == 5 ? p5 : p10;
                    for (int mm = pass; mm < Page.Width; mm += pass)
                    {
                        int x = pr.X + (int)Math.Round(mm * K);
                        g.DrawLine(p, x, pr.Top, x, pr.Bottom);
                    }
                    for (int mm = pass; mm < Page.Height; mm += pass)
                    {
                        int y = pr.Y + (int)Math.Round(mm * K);
                        if (y >= 0 && y <= ClientSize.Height) g.DrawLine(p, pr.Left, y, pr.Right, y);
                    }
                }
            }
        }

        // Lettere sopra e numeri a sinistra, fermi mentre la pagina scorre; in verde le caselle occupate dalla selezione
        void PaintRulers(Graphics g, int pages, Font f)
        {
            var pr = PageRect(0);
            int w = ClientSize.Width, h = ClientSize.Height, z = Ruler;
            var sel = Selected != null ? Page.Bounds(Selected) : RectangleF.Empty;
            using (var back = new SolidBrush(Color.FromArgb(243, 244, 246)))
            using (var hot = new SolidBrush(Color.FromArgb(187, 237, 216)))
            using (var p = new Pen(Color.FromArgb(209, 213, 219)))
            {
                var fl = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding;
                g.FillRectangle(back, 0, 0, w, z);
                for (int c = 0; c * 10 < Page.Width; c++)
                {
                    int x1 = pr.X + (int)Math.Round(c * 10 * K), x2 = pr.X + (int)Math.Round(Math.Min(Page.Width, c * 10 + 10) * K);
                    var r = new Rectangle(x1, 0, x2 - x1, z);
                    if (Selected != null && sel.Left < c * 10 + 10 && sel.Right > c * 10) g.FillRectangle(hot, r);
                    g.DrawLine(p, x1, 0, x1, z);
                    TextRenderer.DrawText(g, Sheet.ColName(c), f, r, Color.FromArgb(75, 85, 99), fl);
                }
                g.FillRectangle(back, 0, z, z, h);
                for (int pg = 0; pg < pages; pg++)
                for (int i = 0; i * 10 < Page.Height; i++)
                {
                    pr = PageRect(pg);
                    double gy = pg * Page.Height + i * 10;
                    int y1 = pr.Y + (int)Math.Round(i * 10 * K), y2 = pr.Y + (int)Math.Round(Math.Min(Page.Height, i * 10 + 10) * K);
                    if (y2 < z || y1 > h) continue;
                    var r = new Rectangle(0, y1, z, y2 - y1);
                    if (Selected != null && sel.Top < gy + 10 && sel.Bottom > gy && sel.Top >= pg * Page.Height - 0.01) g.FillRectangle(hot, r);
                    g.DrawLine(p, 0, y1, z, y1);
                    TextRenderer.DrawText(g, (i + 1).ToString(CultureInfo.InvariantCulture), f, r, Color.FromArgb(75, 85, 99), fl);
                }
                g.FillRectangle(back, 0, 0, z, z);
                g.DrawLine(p, z, z, w, z);
                g.DrawLine(p, z, z, z, h);
            }
        }
    }
}
