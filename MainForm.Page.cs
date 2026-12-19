// Foglio libero nella finestra principale: scheda nuova standard o A4, barra degli strumenti della pagina, tabelle aperte per scriverci
// dentro, formattazione degli elementi, copia e incolla, stampa e PDF, comandi a voce e operazioni dell'assistente.
// Page.cs è il modello, PageView.cs il disegno e il mouse, PageVoice.cs i comandi semplici.
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace CorbolCalc
{
    partial class MainForm
    {
        // La scheda attiva è un foglio libero e non si sta scrivendo in una sua tabella: i comandi valgono per l'elemento scelto.
        // Mentre si scrive in una tabella, d.Sheet e d.Grid sono i suoi e tutto funziona come in una scheda standard.
        static bool PageMode(Doc d) { return d != null && d.Page != null && d.Page.Editing == null; }

        // ---------- scheda nuova ----------

        Doc NewPage()
        {
            var d = new Doc { Page = new PageDoc(), Sheet = new Sheet(), Name = L.F("Foglio {0}", "Page {0}", ++untitled) };
            AddDoc(d);
            return d;
        }

        // Il + delle schede: standard o foglio libero
        void ShowNewMenu()
        {
            var m = new ContextMenuStrip { ShowImageMargin = false };
            m.Items.Add(Mi(L.T("Scheda standard (griglia di celle)", "Standard tab (grid of cells)"), Keys.None, () => NewDoc(null), "Ctrl+N"));
            m.Items.Add(Mi(L.T("Foglio libero A4 (testi e tabelle dove vuoi)", "Free A4 page (texts and tables anywhere)"), Keys.None, () => NewPage(), L.T("Ctrl+Maiusc+N", "Ctrl+Shift+N")));
            var names = Templates.Names();
            if (names.Count > 0) m.Items.Add(new ToolStripSeparator());
            foreach (var n in names)
            {
                string name = n;
                m.Items.Add(Mi(L.F("Nuovo: {0}", "New: {0}", name.Replace("&", "&&")), Keys.None, () => NewFromTemplate(name)));
            }
            m.Closed += delegate { BeginInvoke((Action)m.Dispose); };
            m.Show(Cursor.Position);
        }

        void SetupPage(Doc d)
        {
            d.Page.Ai = (r, c, prompt, input) => AiCell(d, r, c, prompt, input);
            foreach (var it in d.Page.Items.Where(x => x.IsTable)) it.Sheet.Ai = d.Page.Ai;
            var v = d.View = new PageView(d.Page) { Dock = DockStyle.Fill, ShowGrid = Settings.Get("page.grid", true) };
            v.Changed += () =>
            {
                d.Dirty = true;
                UpdateTitle(d);
                if (d.LandButton != null) d.LandButton.Checked = d.Page.Landscape;
                ShowFont(d);
                if (d == active) UpdateCellBar();
            };
            v.SelectionChanged += () => { ShowFont(d); if (d == active) UpdateCellBar(); };
            v.OpenTable += it => BeginTable(d, it);
            v.LeaveTable += () => EndTable(d);
            v.OpenImage += it => ReplaceImage(d, it);
            v.PickImage = PickImage;
            v.Info += Msg;
            v.Menu += (pt, x, y) => ShowItemMenu(d, pt, x, y);
            v.KeyDown += (s, e) => { if (!e.Handled) GridKeyDown(d, e); };
            // a voce: scelto un elemento col mouse, il cursore torna dove scrive la dettatura
            v.MouseUp += (s, e) => { if (voiceOn && e.Button == MouseButtons.Left) BeginInvoke((MethodInvoker)delegate { if (voiceOn && v.Focused) aiInput.Focus(); }); };
            d.PageBar = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden, LayoutStyle = ToolStripLayoutStyle.Flow, Dock = DockStyle.Top, BackColor = Color.FromArgb(248, 249, 250), Padding = new Padding(S(4), 0, 0, 0) };
            d.Surface = new Panel { Dock = DockStyle.Fill };
            d.Surface.Controls.Add(v);
            d.Surface.Controls.Add(d.PageBar);
            BuildPageBar(d);
        }

        // ---------- barra degli strumenti ----------

        void BuildPageBar(Doc d)
        {
            var bar = d.PageBar;
            var v = d.View;
            bar.Items.Clear();
            Func<string, string, Action, ToolStripButton> add = (text, tip, click) =>
            {
                var b = new ToolStripButton(text) { DisplayStyle = ToolStripItemDisplayStyle.Text, ToolTipText = tip };
                b.Click += delegate { click(); };
                bar.Items.Add(b);
                return b;
            };
            add("+ " + L.T("Testo", "Text"), L.T("Aggiunge un testo (anche con doppio clic in un punto vuoto)", "Adds a text (or double-click an empty spot)"), () => AddText(d));
            add("+ " + L.T("Tabella", "Table"), L.T("Aggiunge una tabella con le formule", "Adds a table with formulas"), () => AddTable(d));
            add("+ Logo", L.T("Aggiunge il tuo logo (la prima volta lo scegli, poi resta)", "Adds your logo (choose it once, then it is remembered)"), () => AddImage(d, true));
            add("+ " + L.T("Immagine", "Image"), L.T("Aggiunge un'immagine (anche trascinandola sul foglio o con Ctrl+V)", "Adds an image (or drag it onto the page, or Ctrl+V)"), () => AddImage(d, false));
            add("+ " + L.T("Pagina", "Page"), L.T("Aggiunge una pagina in fondo", "Adds a page at the end"), () => { v.Change(() => d.Page.MinPages = d.Page.Pages + 1); v.GoTo(d.Page.Pages - 1); });
            bar.Items.Add(new ToolStripSeparator());
            d.VoiceButton = add("🎤 " + L.T("Comandi a voce", "Voice commands"),
                L.T("Parla: «scrivi Preventivo in B3», «tabella 5 righe e 3 colonne in C8», «sposta la tabella 2 centimetri a destra».\nDopo una pausa il comando parte da solo.",
                    "Speak: “write Quote in B3”, “table 5 rows and 3 columns in C8”, “move the table 2 centimeters right”.\nAfter a pause the command runs by itself."), ToggleVoice);
            d.VoiceButton.Checked = voiceOn;
            d.HandsButton = add(L.T("Senza mani", "Hands-free"),
                L.T("Di' «Corbol» e il comando, senza premere niente: «Corbol, centra il titolo», «Corbol, annulla».\nPer una frase libera di' «Corbol», aspetta il suono e parla. Per spegnere: «Corbol, basta».",
                    "Say “Corbol” and the command, hands-free: “Corbol, center the title”, “Corbol, undo”.\nFor a free phrase say “Corbol”, wait for the sound and speak. To turn it off: “Corbol, stop listening”."), ToggleHands);
            d.HandsButton.Checked = hands != null;
            bar.Items.Add(new ToolStripSeparator());
            AddFontBoxes(d);
            add(L.T("G", "B"), L.T("Grassetto (Ctrl+B): alle parole scelte se stai scrivendo, altrimenti a tutto l'elemento", "Bold (Ctrl+B): the chosen words while typing, otherwise the whole item"), () => ToggleFontStyle(true)).Font = new Font(bar.Font, FontStyle.Bold);
            add(L.T("C", "I"), L.T("Corsivo (Ctrl+I): alle parole scelte se stai scrivendo, altrimenti a tutto l'elemento", "Italic (Ctrl+I): the chosen words while typing, otherwise the whole item"), () => ToggleFontStyle(false)).Font = new Font(bar.Font, FontStyle.Italic);
            add("A−", L.T("Più piccolo", "Smaller"), () => ScaleItem(d, 1 / 1.15));
            add("A+", L.T("Più grande", "Bigger"), () => ScaleItem(d, 1.15));
            bar.Items.Add(new ToolStripSeparator());
            ToolStripButton grid = null;
            grid = add(L.T("Millimetri", "Grid"), L.T("Mostra o nasconde la carta millimetrata e i nomi (non si stampano)", "Shows or hides the millimeter paper and the names (never printed)"), () =>
            {
                v.ShowGrid = grid.Checked = !v.ShowGrid;
                Settings.Set("page.grid", v.ShowGrid);
                v.Invalidate();
            });
            grid.Checked = v.ShowGrid;
            d.LandButton = add(L.T("Orizzontale", "Landscape"), L.T("Foglio A4 orizzontale o verticale", "A4 page landscape or portrait"), () =>
                v.Change(() => d.Page.SetLandscape(!d.Page.Landscape)));
            d.LandButton.Checked = d.Page.Landscape;
            bar.Items.Add(new ToolStripSeparator());
            add("−", L.T("Rimpicciolisci la vista (Ctrl+rotella)", "Zoom out (Ctrl+wheel)"), () => v.Zoom /= 1.15);
            add("+", L.T("Ingrandisci la vista (Ctrl+rotella)", "Zoom in (Ctrl+wheel)"), () => v.Zoom *= 1.15);
            add("100%", L.T("Vista al 100%", "View at 100%"), () => v.Zoom = 1);
            add(L.T("Adatta", "Fit"), L.T("Pagina larga quanto la finestra", "Page as wide as the window"), v.FitWidth);
            bar.Items.Add(new ToolStripSeparator());
            add(L.T("Stampa", "Print"), L.T("Stampa il foglio (Ctrl+P)", "Print the page (Ctrl+P)"), () => PrintPage(d));
            add("PDF", L.T("Salva il foglio in PDF", "Save the page as PDF"), () => SavePdf(d));
            LevelBar(bar);
        }

        // Carattere e dimensione: dell'elemento scelto, o (il carattere) di tutto il foglio se non ce n'è uno
        void AddFontBoxes(Doc d)
        {
            var f = d.FontBox = new ToolStripComboBox { AutoSize = false, ToolTipText = L.T("Carattere dell'elemento scelto; se non ne scegli uno, di tutto il foglio", "Font of the chosen item; with none chosen, of the whole page") };
            var z = d.SizeBox = new ToolStripComboBox { AutoSize = false, ToolTipText = L.T("Dimensione in punti dell'elemento scelto; se non ne scegli uno, dei prossimi testi", "Size in points of the chosen item; with none chosen, of the next texts") };
            FontCombo(f.ComboBox);
            SizeCombo(z.ComboBox);
            Wire(f.ComboBox, t => SetFont(d, t), () => ShowFont(d));
            Wire(z.ComboBox, t => SetSize(d, t), () => ShowFont(d));
            d.PageBar.Items.Add(f);
            d.PageBar.Items.Add(z);
            f.Width = S(130);
            z.Width = S(52);
            ShowFont(d);
        }

        // Pulsanti e caselle della barra tutti alti uguali
        void LevelBar(ToolStrip bar)
        {
            int h = S(23);
            foreach (ToolStripItem x in bar.Items)
            {
                int w = x is ToolStripComboBox ? x.Width : x.GetPreferredSize(Size.Empty).Width;
                x.AutoSize = false;
                x.Margin = new Padding(S(1), S(2), S(1), S(2));
                x.Size = new Size(w, h);
            }
        }

        void FontCombo(ComboBox cb)
        {
            cb.DropDownWidth = S(230);
            cb.AutoCompleteMode = AutoCompleteMode.Append;
            cb.AutoCompleteSource = AutoCompleteSource.ListItems;
            cb.Items.AddRange(PageDoc.Choices);
            DrawCombo(cb, true);
        }

        void SizeCombo(ComboBox cb)
        {
            foreach (var n in new[] { 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 60, 72 }) cb.Items.Add(n.ToString());
            DrawCombo(cb, false);
        }

        // L'elenco; names = ogni nome scritto con il suo carattere
        void DrawCombo(ComboBox cb, bool names)
        {
            cb.DropDownStyle = ComboBoxStyle.DropDown;
            cb.MaxDropDownItems = 20;
            cb.IntegralHeight = false;
            cb.DropDownHeight = S(400);
            cb.DrawMode = DrawMode.OwnerDrawFixed;
            cb.FlatStyle = FlatStyle.System;
            cb.ItemHeight = S(23) - 6;       // 6 = i bordi: la casella è alta come i pulsanti (LevelBar)
            cb.DrawItem += (s, e) =>
            {
                e.DrawBackground();
                if (e.Index < 0) return;
                string n = (string)cb.Items[e.Index];
                if (names) { DrawFontName(e, n); return; }
                using (var font = new Font("Segoe UI", 9f))
                    TextRenderer.DrawText(e.Graphics, n, font, e.Bounds, e.ForeColor, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            };
        }

        // "73 Georgia": il numero serve per sceglierlo a voce
        void DrawFontName(DrawItemEventArgs e, string n)
        {
            var flags = TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis;
            var r = e.Bounds;
            int w = S(32);
            bool chosen = (e.State & DrawItemState.Selected) != 0;
            using (var small = new Font("Segoe UI", 8f))
                TextRenderer.DrawText(e.Graphics, (e.Index + 1).ToString(), small, new Rectangle(r.X, r.Y, w, r.Height), chosen ? e.ForeColor : Color.FromArgb(4, 120, 87), flags | TextFormatFlags.Right);
            using (var font = new Font(n, 9f))
                TextRenderer.DrawText(e.Graphics, n, font, new Rectangle(r.X + w + S(4), r.Y, r.Width - w - S(4), r.Height), e.ForeColor, flags | TextFormatFlags.Left);
        }

        // Tutti i font con il loro numero, in una finestra che non toglie il cursore a chi sta dettando
        class FontList : Form { protected override bool ShowWithoutActivation { get { return true; } } }
        FontList fontList;

        void ShowFontList()
        {
            if (fontList != null) return;
            var f = fontList = new FontList { Text = L.T("Font: di' «font numero…» o fai doppio clic", "Fonts: say “font number…” or double-click"), Font = Font, FormBorderStyle = FormBorderStyle.SizableToolWindow,
                StartPosition = FormStartPosition.Manual, ShowInTaskbar = false, KeyPreview = true };
            var wa = Screen.FromControl(this).WorkingArea;
            int w = wa.Width * 9 / 10, h = wa.Height * 8 / 10;
            f.Bounds = new Rectangle(wa.X + (wa.Width - w) / 2, wa.Y + S(20), w, h);
            var list = new ListBox { Dock = DockStyle.Fill, MultiColumn = true, DrawMode = DrawMode.OwnerDrawFixed, ItemHeight = S(20), BorderStyle = BorderStyle.None, IntegralHeight = false };
            list.ColumnWidth = S(210);
            list.Items.AddRange(PageDoc.Choices);
            list.DrawItem += (s, e) => { e.DrawBackground(); if (e.Index >= 0) DrawFontName(e, (string)list.Items[e.Index]); };
            list.DoubleClick += delegate
            {
                var n = list.SelectedItem as string;
                var d = active;
                if (n == null || d == null) return;
                f.Close();
                if (d.Page != null) SetFont(d, n); else SetCellFont(n);
            };
            f.KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) f.Close(); };
            f.FormClosed += delegate { fontList = null; };
            f.Controls.Add(list);
            f.Show(this);
        }

        // "mostra i font", "chiudi i font"; nelle schede a griglia anche "cambia con il font numero 73". null = non è questo
        string FontCommand(Doc d, string request)
        {
            const RegexOptions ic = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
            string s = Regex.Replace(request, @"\s+", " ").Trim().TrimEnd('.', '!', '?');
            if (Regex.IsMatch(s, @"^(?:mostra(?:mi)?|apri|fammi vedere|elenca|show)\s+(?:(?:i|gli|l'|l’|il|la|the)\s*)?(?:elenco\s+(?:dei\s+)?|lista\s+(?:dei\s+)?)?(?:font|fonts|caratteri)$", ic))
            {
                ShowFontList();
                return L.T("Di' «font numero…». «Chiudi i font» toglie l'elenco.", "Say “font number…”. “Close fonts” hides the list.");
            }
            if (Regex.IsMatch(s, @"^(?:chiudi|nascondi|close|hide)\s+(?:(?:i|l'|l’|the)\s*)?(?:elenco\s+(?:dei\s+)?)?(?:font|fonts|caratteri)$", ic))
            {
                if (fontList != null) fontList.Close();
                return L.T("Elenco chiuso.", "List closed.");
            }
            var m = Regex.Match(s, @"^(?:(?:metti|cambia|usa|imposta|set|use|change)\s+)?(?:(?:le celle|la cella|la selezione|the cells|the selection)\s+)?(?:(?:in|con|with)\s+)?(?:il\s+|the\s+)?(?:font|carattere)\s+(?:in\s+|con\s+(?:il\s+)?)?(.+)$", ic);
            if (!m.Success) return null;
            string family = PageDoc.FindFont(m.Groups[1].Value, true);
            if (family != null && fontList != null) fontList.Close();
            if (d.Page != null) return null;      // nel foglio libero ci pensa PageVoice
            if (family == null) return PageDoc.FontNumber(m.Groups[1].Value) > 0 ? L.F("I font sono numerati da 1 a {0}.", "Fonts are numbered from 1 to {0}.", PageDoc.Choices.Length) : null;
            SetCellFont(family);
            return L.F("Carattere {0} nelle celle scelte.", "Font {0} in the chosen cells.", family);
        }

        // Vale la voce scelta dall'elenco o quella scritta e confermata con Invio; show rimette il valore vero nella casella
        void Wire(ComboBox box, Action<string> set, Action show)
        {
            Action<string> go = t => BeginInvoke((MethodInvoker)delegate { set(t); show(); FocusGrid(); });
            box.SelectionChangeCommitted += delegate { if (box.SelectedItem != null) go(box.SelectedItem.ToString()); };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode != Keys.Enter && e.KeyCode != Keys.Escape) return;
                e.SuppressKeyPress = true;
                if (e.KeyCode == Keys.Enter) go(box.Text.Trim());
                else { show(); FocusGrid(); }
            };
            box.LostFocus += delegate { if (!IsDisposed && IsHandleCreated) BeginInvoke((MethodInvoker)delegate { if (!box.IsDisposed && !box.Focused) show(); }); };
        }

        // Scrivendo nella casella dal programma Windows ne evidenzia il testo
        static void NoSelection(ComboBox cb) { if (cb.IsHandleCreated && !cb.Focused) cb.SelectionLength = 0; }

        static void ShowFont(Doc d)
        {
            if (d.FontBox == null || d.SizeBox == null) return;
            var it = d.View.Selected;
            d.FontBox.Text = it == null ? d.Page.TextFont ?? "Segoe UI" : it.IsImage ? "" : PageDoc.FamilyOf(it);
            d.SizeBox.Text = (it == null || it.IsImage ? d.Page.TextSize : it.Size).ToString("0.##");
            NoSelection(d.FontBox.ComboBox);
            NoSelection(d.SizeBox.ComboBox);
        }

        void SetFont(Doc d, string typed)
        {
            string family = PageDoc.FindFont(typed, true);
            if (family == null) { Msg(L.F("Carattere non trovato: {0}", "Font not found: {0}", typed)); return; }
            d.View.EndAll();
            var it = d.View.Selected;
            if (it != null) d.View.Change(() => d.Page.SetFont(it, family));
            else if (d.View.Change(() => d.Page.SetFontAll(family))) Msg(L.F("Carattere {0} su tutto il foglio.", "Font {0} on the whole page.", family));
        }

        void SetSize(Doc d, string typed)
        {
            double pt;
            if (!double.TryParse(typed.Replace(',', '.'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out pt) || pt <= 0) return;
            d.View.EndAll();
            var it = d.View.Selected;
            if (it == null)
            {
                pt = Math.Max(5, Math.Min(120, pt));
                d.View.Change(() => d.Page.TextSize = pt);
                Msg(L.F("Dimensione {0} per i prossimi testi. Per cambiarne uno già scritto, sceglilo prima.", "Size {0} for the next texts. To change an existing one, choose it first.", pt));
                return;
            }
            d.View.Change(() => PageVoice.SetSize(d.Page, it, pt));
        }

        void AddText(Doc d)
        {
            d.View.EndAll();
            var probe = new PageItem { Text = "x" };
            PageVoice.PlaceFree(d.Page, probe);
            d.View.NewText(probe.X, probe.Y);
        }

        void AddTable(Doc d)
        {
            BeginTable(d, PageVoice.NewTable(d.View, 5, 3, t => PageVoice.PlaceFree(d.Page, t)));
        }

        void ScaleItem(Doc d, double f)
        {
            var it = d.View.Selected;
            if (it == null) { Msg(L.T("Scegli prima un testo o una tabella", "Choose a text or a table first")); return; }
            d.View.Change(() => PageVoice.Scale(d.Page, it, f));
        }

        void ShowItemMenu(Doc d, Point pt, double x, double y)
        {
            var v = d.View;
            var it = v.Selected;
            var m = new ContextMenuStrip { ShowImageMargin = false };
            if (it != null)
            {
                m.Items.Add(Mi(it.IsImage ? L.T("Cambia immagine…", "Change image…") : it.IsTable ? L.T("Scrivi nella tabella", "Edit the table") : L.T("Modifica il testo", "Edit the text"), Keys.None, () => v.Open(it), L.T("Invio", "Enter")));
                if (it.IsTable) m.Items.Add(Corbol.Link.OpenInMenu(L.T("Apri la tabella in (CorbolZ fa il grafico)", "Open the table in (CorbolZ plots it)"), null, () => TableContent(d, it)));
                m.Items.Add(Mi(L.T("Cambia nome…", "Rename item…"), Keys.None, () => RenameItem(d, it, pt)));
                if (it.IsTable) m.Items.Add(Mi(L.T("Adatta le colonne al contenuto", "Fit columns to content"), Keys.None, () => v.Change(() => d.Page.FitColumns(it))));
                if (it.IsTable) m.Items.Add(Mi(it.Wrap ? L.T("Testo delle celle su una riga", "Cell text on one line") : L.T("Testo a capo nelle celle", "Wrap text in cells"), Keys.None, () => v.Change(() =>
                {
                    double bottom = d.Page.Bottom(it);
                    it.Wrap = !it.Wrap;
                    d.Page.PushDown(it, bottom);
                })));
                else if (it.IsImage) m.Items.Add(Mi(L.T("Usa come logo", "Use as logo"), Keys.None, () => { SaveLogo(d.Page.Images[it.Image]); v.Change(() => Rename(d.Page, it, "Logo")); }));
                else if (it.W > 0) m.Items.Add(Mi(L.T("Largo quanto il testo", "As wide as the text"), Keys.None, () => v.Change(() => it.W = 0)));
                if (it.IsText && it.H > 0) m.Items.Add(Mi(L.T("Alto quanto il testo", "As tall as the text"), Keys.None, () => v.Change(() => it.H = 0)));
                m.Items.Add(Mi(L.T("Dimensioni…", "Size…"), Keys.None, () => ItemSizeDialog(d)));
                m.Items.Add(Mi(it.Border ? L.T("Togli le linee", "Remove lines") : L.T("Metti le linee", "Add lines"), Keys.None, () => v.Change(() => it.Border = !it.Border)));
                if (!it.IsTable) m.Items.Add(Mi(it.Repeat ? L.T("Solo su questa pagina", "Only on this page") : L.T("Ripeti su tutte le pagine", "Repeat on all pages"), Keys.None, () => v.Change(() => it.Repeat = !it.Repeat)));
                m.Items.Add(Mi(L.T("Duplica", "Duplicate"), Keys.None, () => v.Change(() => Duplicate(d, it, 5, 5))));
                m.Items.Add(Mi(L.T("Porta davanti", "Bring to front"), Keys.None, () => v.Change(() => { d.Page.Items.Remove(it); d.Page.Items.Add(it); })));
                m.Items.Add(Mi(L.T("Elimina", "Delete"), Keys.None, () => DeleteItem(d), L.T("Canc", "Del")));
            }
            else
            {
                m.Items.Add(Mi(L.T("Nuovo testo qui", "New text here"), Keys.None, () => v.NewText(x, y)));
                m.Items.Add(Mi(L.T("Nuova tabella qui", "New table here"), Keys.None, () =>
                    BeginTable(d, PageVoice.NewTable(v, 5, 3, n => { n.X = Math.Round(x / 5) * 5; n.Y = d.Page.SnapY(y, 5); d.Page.KeepInside(n); }))));
                m.Items.Add(Mi(L.T("Incolla", "Paste"), Keys.None, Paste, "Ctrl+V"));
                m.Items.Add(new ToolStripSeparator());
                m.Items.Add(Mi(d.Page.Numbers ? L.T("Togli i numeri di pagina", "Remove page numbers") : L.T("Metti i numeri di pagina", "Add page numbers"), Keys.None, () => v.Change(() => d.Page.Numbers = !d.Page.Numbers)));
                if (d.Page.Pages > 1)
                {
                    int page = Math.Max(0, (int)Math.Floor(y / d.Page.Height));
                    if (d.Page.ContinuedOn(page) == null) m.Items.Add(Mi(L.F("Elimina la pagina {0}", "Delete page {0}", page + 1), Keys.None, () => v.Change(() => d.Page.DeletePage(page))));
                }
            }
            m.Closed += delegate { BeginInvoke((Action)m.Dispose); };
            m.Show(v, pt);
        }

        // Larghezza e altezza dell'elemento scelto, scritte in millimetri
        void ItemSizeDialog(Doc d)
        {
            var v = d.View;
            var it = v.Selected;
            if (it == null) { Msg(L.T("Scegli prima un testo, una tabella o un'immagine", "Choose a text, a table or an image first")); return; }
            var b = d.Page.Bounds(it);
            string info = it.IsText ? L.F("Casella di testo «{0}». Se il testo non ci sta, la casella si allunga.", "Text box “{0}”. If the text does not fit, the box grows.", it.Name)
                        : it.IsTable ? L.F("Tabella «{0}»: le colonne si allargano in proporzione. L'altezza delle righe segue il carattere.", "Table “{0}”: columns are widened in proportion. Row height follows the font.", it.Name)
                        : L.F("Immagine «{0}»: l'altezza segue la larghezza.", "Image “{0}”: the height follows the width.", it.Name);
            using (var f = new SizeDialog(L.T("Dimensioni", "Size"), info,
                b.Width, it.IsText && it.W <= 0, it.IsText ? L.T("Largo quanto il testo", "As wide as the text") : null,
                it.IsText ? b.Height : (double?)null, it.H <= 0, L.T("Alto quanto il testo", "As tall as the text"), uiScale))
            {
                if (f.ShowDialog(this) != DialogResult.OK || (f.NewWidth == null && f.NewHeight == null)) return;
                v.Change(() =>
                {
                    if (f.NewWidth != null)
                    {
                        double w = f.NewWidth.Value;
                        if (double.IsNaN(w)) it.W = 0;
                        else if (it.IsTable) d.Page.SetTableWidth(it, Math.Min(d.Page.Width, w));
                        else it.W = Math.Max(5, Math.Min(d.Page.Width, w));
                    }
                    if (f.NewHeight != null && it.IsText) it.H = double.IsNaN(f.NewHeight.Value) ? 0 : Math.Max(3, Math.Min(d.Page.Height, f.NewHeight.Value));
                    d.Page.KeepInside(it);
                });
            }
        }

        // Il nome serve per chiamarlo a voce e per i valori nei testi ({Nome!C5})
        void RenameItem(Doc d, PageItem it, Point pt)
        {
            var box = new TextBox { Text = it.Name, Width = S(180), Location = pt };
            bool done = false;
            Action<bool> end = ok =>
            {
                if (done) return;
                done = true;
                string t = box.Text.Trim(), old = it.Name;
                BeginInvoke((MethodInvoker)delegate { d.View.Controls.Remove(box); box.Dispose(); });
                if (!ok || t.Length == 0 || t == old) return;
                d.View.Change(() => Rename(d.Page, it, t));
            };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; end(e.KeyCode == Keys.Enter); d.View.Focus(); }
            };
            box.LostFocus += delegate { end(true); };
            d.View.Controls.Add(box);
            box.Focus();
            box.SelectAll();
        }

        static void Rename(PageDoc p, PageItem it, string name)
        {
            string old = it.Name;
            it.Name = "";                        // il suo nome di prima è libero
            it.Name = p.FreeName(name, it.IsTable);
            if (it.IsTable)
            {
                foreach (var x in p.Items.Where(i => !i.IsTable))
                    x.Text = Regex.Replace(x.Text, @"\{" + Regex.Escape(old) + "!", delegate { return "{" + it.Name + "!"; }, RegexOptions.IgnoreCase);
                foreach (var x in p.Items.Where(i => i.IsTable))
                    foreach (var kv in x.Sheet.All.Where(k => Formula.IsFormula(k.Value.Raw) && k.Value.Raw.IndexOf('!') >= 0).ToList())
                        x.Sheet.SetRaw(Sheet.KeyRow(kv.Key), Sheet.KeyCol(kv.Key), Formula.RenameTable(kv.Value.Raw, old, it.Name));
            }
        }

        void DeleteItem(Doc d)
        {
            var it = d.View.Selected;
            if (it == null) return;
            d.View.Change(() => d.Page.Items.Remove(it));
            d.View.Select(null);
        }

        // Una copia attraverso il formato del file, così porta con sé anche le celle
        static PageItem Duplicate(Doc d, PageItem it, double dx, double dy)
        {
            var tmp = new PageDoc { Images = d.Page.Images };
            tmp.FromJson(d.Page.ToJson());
            return Adopt(d, tmp, tmp.Items.First(x => x.Id == it.Id), dx, dy);
        }

        static PageItem Adopt(Doc d, PageDoc from, PageItem src, double dx, double dy)
        {
            var n = d.Page.Add(src.IsTable, src.Name);
            n.Text = src.Text; n.Size = src.Size; n.Bold = src.Bold; n.Italic = src.Italic; n.Color = src.Color; n.Fill = src.Fill; n.Align = src.Align; n.Border = src.Border; n.W = src.W; n.H = src.H; n.Repeat = src.Repeat; n.Font = src.Font; n.Wrap = src.Wrap; n.RowMin = src.RowMin;
            n.MinRows = src.MinRows; n.MinCols = src.MinCols;
            if (src.IsTable) n.Sheet = d.Page.Wire(src.Sheet);
            byte[] data;
            if (src.IsImage && from.Images.TryGetValue(src.Image, out data)) d.Page.SetImage(n, data);
            n.X = src.X + dx; n.Y = src.Y + dy;
            d.Page.KeepInside(n);
            d.View.Select(n);
            return n;
        }

        // ---------- scrivere in una tabella ----------

        void BeginTable(Doc d, PageItem it)
        {
            EndTable(d);
            var v = d.View;
            v.Select(it);
            v.Reveal(it);
            d.TableBefore = d.Page.ToJson();
            d.TableBottom = d.Page.Bottom(it);
            it.Sheet.ForgetUndo();       // quello di prima si annulla dalla pagina
            it.Sheet.Shifts.Clear();
            d.Page.Editing = it;
            d.Grid.Dispose();          // quella vuota di riserva
            d.Sheet = it.Sheet;
            var g = d.Grid = NewGrid(d);
            g.Dock = DockStyle.None;
            g.BorderStyle = BorderStyle.FixedSingle;
            var r = v.ToScreen(d.Page.Bounds(it));
            int w = g.RowHeadersWidth + SystemInformation.VerticalScrollBarWidth + 4, h = g.ColumnHeadersHeight + SystemInformation.HorizontalScrollBarHeight + 4 + (it.Rows + 3) * g.RowTemplate.Height;
            for (int c = 0; c <= it.Cols && c < g.ColumnCount; c++) w += g.Columns[c].Width;
            var cl = v.ClientSize;
            int top = S(24);
            w = Math.Max(100, Math.Min(w, cl.Width - top - 4)); h = Math.Max(80, Math.Min(h, cl.Height - top - 4));
            g.Bounds = new Rectangle(Math.Max(top, Math.Min(r.X - g.RowHeadersWidth, cl.Width - w - 4)), Math.Max(top, Math.Min(r.Y - g.ColumnHeadersHeight, cl.Height - h - 4)), w, h);
            g.KeyDown += (s, e) =>
            {
                if (e.Handled || e.KeyCode != Keys.Escape) return;
                e.Handled = true;
                BeginInvoke((MethodInvoker)delegate { if (d.Grid == g) { EndTable(d); v.Focus(); } });
            };
            v.Controls.Add(g);
            g.BringToFront();
            g.Focus();
            UpdateCellBar();
            Msg(L.T("Scrivi nelle celle, anche formule (=A1*B1). Clic fuori o Esc per tornare al foglio.", "Type in the cells, formulas too (=A1*B1). Click outside or Esc to go back to the page."));
        }

        void EndTable(Doc d)
        {
            if (d == null || d.Page == null || d.Page.Editing == null) return;
            CommitEdit(d);
            var g = d.Grid;
            bool focused = g.ContainsFocus;
            var it = d.Page.Editing;
            d.Page.Editing = null;
            d.Page.ApplyShifts(it);
            d.Page.PushDown(it, d.TableBottom);     // quello che stava sotto scende
            d.Sheet = new Sheet();
            d.Grid = NewGrid(d);
            d.View.Controls.Remove(g);
            BeginInvoke((MethodInvoker)g.Dispose);     // può essere un suo evento a chiamare qui
            if (focused) d.View.Focus();
            if (d.Page.ToJson() != d.TableBefore) d.View.PushUndo(d.TableBefore);
            d.View.Invalidate();
            if (d == active) { UpdateCellBar(); UpdateStats(); }
        }

        // ---------- menu Formato e Modifica sull'elemento scelto ----------

        // Esegue f sull'elemento scelto se la scheda è un foglio libero; true = fatto qui (il comando delle celle non serve)
        bool OnItem(Action<PageItem> f)
        {
            var d = active;
            if (!PageMode(d)) return false;
            var it = d.View.Selected;
            if (f == null) Msg(L.T("Apri la tabella con un doppio clic, poi scegli le celle", "Double-click the table to open it, then choose the cells"));
            else if (it == null) Msg(L.T("Scegli prima un testo o una tabella", "Choose a text or a table first"));
            else d.View.Change(() => f(it));
            return true;
        }

        // Le celle di una tabella con uno stile loro seguono quello dato a tutta la tabella
        static void EachCell(PageItem it, Action<Sheet, int, int> f)
        {
            if (!it.IsTable) return;
            foreach (var k in it.Sheet.All.Select(x => x.Key).ToList()) f(it.Sheet, Sheet.KeyRow(k), Sheet.KeyCol(k));
        }

        class ItemClip { public Dictionary<string, byte[]> Images; public string Json; public int Id; public string Text; }
        ItemClip itemClip;

        void CopyItem(Doc d, bool cut)
        {
            var it = d.View.Selected;
            if (it == null) return;
            string text = it.IsImage ? it.Name : it.IsTable ? FileIO.ToCsv(it.Sheet, '\t', true) : Rich.Strip(d.Page.Resolve(it.Text));
            if (text.Trim().Length == 0) text = it.Name;      // una tabella ancora vuota: gli appunti non possono restare vuoti
            itemClip = new ItemClip { Images = d.Page.Images, Json = d.Page.ToJson(), Id = it.Id, Text = text };
            try { Clipboard.SetText(text.Replace("\r\n", "\n").Replace("\n", "\r\n")); } catch { }
            if (cut) DeleteItem(d);
            Msg(cut ? L.F("Tagliato {0}", "Cut {0}", it.Name) : L.F("Copiato {0}", "Copied {0}", it.Name));
        }

        void PasteItem(Doc d)
        {
            string text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(); } catch { }
            if (string.IsNullOrEmpty(text)) { PasteImage(d); return; }
            Func<string, string> norm = s => s.Replace("\r\n", "\n").Trim();
            if (itemClip != null && norm(itemClip.Text) == norm(text))
            {
                var tmp = new PageDoc { Images = itemClip.Images };
                tmp.FromJson(itemClip.Json);
                var src = tmp.Items.FirstOrDefault(x => x.Id == itemClip.Id);
                if (src != null)
                {
                    // sulla pagina che si sta guardando
                    int now = d.Page.Current;
                    d.View.Change(() =>
                    {
                        var n = Adopt(d, tmp, src, 5, 5);
                        n.Y = Math.Min(now, d.Page.Pages - 1) * d.Page.Height + Math.Min(tmp.LocalY(src) + 5, d.Page.Height - 1);
                        d.Page.KeepInside(n);
                    });
                    return;
                }
            }
            PageItem it = null;
            d.View.Change(() =>
            {
                if (text.IndexOf('\t') >= 0)      // celle copiate da una scheda o da Excel
                {
                    it = d.Page.Add(true, null);
                    FileIO.Fill(it.Sheet, FileIO.ParseCsv(text.EndsWith("\n") ? text : text + "\n", '\t'), 0, 0);
                    it.Sheet.Changed();
                    d.Page.FitColumns(it);
                }
                else
                {
                    it = d.Page.Add(false, null);
                    it.Text = text.Replace("\r\n", "\n").TrimEnd();
                    if (d.Page.Bounds(it).Width > d.Page.Width - 40) it.W = d.Page.Width - 40;
                }
                PageVoice.PlaceFree(d.Page, it);
            });
            d.View.Select(it);
        }

        // Una tabella del foglio da mandare a un'altra app (CorbolZ ne fa il grafico)
        static Corbol.LinkContent TableContent(Doc d, PageItem t)
        {
            return new Corbol.LinkContent(d.Title + " - " + t.Name, FileIO.ToCsv(t.Sheet, ',', true), "table");
        }

        // Il contenuto del foglio come testo (per le altre app Corbol): la tabella scelta, o tutto dall'alto in basso
        static string PageText(Doc d, bool onlySelected)
        {
            var sel = d.View.Selected;
            if (onlySelected && sel != null && sel.IsTable) return FileIO.ToCsv(sel.Sheet, ',', true);
            return string.Join("\n\n", d.Page.Items.Where(x => !x.IsImage).OrderBy(x => x.Y).ThenBy(x => x.X)
                .Select(x => x.IsTable ? FileIO.ToCsv(x.Sheet, ',', true).TrimEnd() : Rich.Strip(d.Page.Resolve(x.Text))).ToArray());
        }

        // ---------- file, stampa, PDF ----------

        bool SavePage(Doc d, bool saveAs)
        {
            d.View.EndAll();
            string path = d.Path;
            if (path == null || saveAs)
                using (var dlg = new SaveFileDialog
                {
                    Filter = L.T("Foglio libero di CorbolCalc", "CorbolCalc free page") + " (*" + PageDoc.Ext + ")|*" + PageDoc.Ext + "|" +
                             L.T("Cartella di lavoro Excel", "Excel workbook") + " (*.xlsx)|*.xlsx|" + L.T("Documento Word", "Word document") + " (*.docx)|*.docx|" +
                             L.T("Foglio OpenDocument (LibreOffice)", "OpenDocument spreadsheet (LibreOffice)") + " (*.ods)|*.ods|" +
                             L.T("Testo OpenDocument (LibreOffice)", "OpenDocument text (LibreOffice)") + " (*.odt)|*.odt",
                    FileName = path != null ? Path.GetFileNameWithoutExtension(path) : d.Title, AddExtension = true
                })
                {
                    if (path != null) dlg.InitialDirectory = Path.GetDirectoryName(path);
                    if (dlg.ShowDialog(this) != DialogResult.OK) return false;
                    path = dlg.FileName;
                    string[] exts = { PageDoc.Ext, ".xlsx", ".docx", ".ods", ".odt" };
                    if (!exts.Contains(Path.GetExtension(path).ToLowerInvariant()))
                    {
                        path += exts[Math.Max(0, Math.Min(exts.Length, dlg.FilterIndex) - 1)];      // "Rev. 2": il punto non è un'estensione
                        if (File.Exists(path) && MessageBox.Show(this, L.F("{0} c'è già. Sostituirlo?", "{0} already exists. Replace it?", Path.GetFileName(path)), "CorbolCalc",
                            MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return false;
                    }
                }
            if (!path.EndsWith(PageDoc.Ext, StringComparison.OrdinalIgnoreCase)) { ExportPage(d, path); return false; }
            try { d.Page.Save(path); }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("Impossibile salvare:", "Could not save:") + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            if (d.Path != path) d.Caption = null;
            d.Path = path;
            d.Dirty = false;
            KeepNumber(d);
            UpdateTitle(d);
            Msg(L.F("Salvato: {0}", "Saved: {0}", path));
            return true;
        }

        string exported;    // l'ultima copia in un altro formato

        // Una copia in Excel, Word o LibreOffice: il foglio aperto resta quello di CorbolCalc, ancora da salvare
        void ExportPage(Doc d, string path)
        {
            try
            {
                int fixedCells = PageExport.Save(d.Page, path);
                KeepNumber(d);
                exported = path;
                Msg(L.F("Salvata una copia: {0}", "Copy saved: {0}", path) + (fixedCells == 0 ? "" : " · " +
                    L.F("formule diventate valori fissi: {0}", "formulas turned into fixed values: {0}", fixedCells)));
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("Impossibile salvare:", "Could not save:") + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        PrintDocument Printing(Doc d)
        {
            d.View.EndAll();
            var pd = new PrintDocument { DocumentName = d.Title, PrintController = new StandardPrintController() };
            int page = 0, last = 0;
            pd.BeginPrint += delegate
            {
                bool some = pd.PrinterSettings.PrintRange == PrintRange.SomePages;
                last = d.Page.Pages - 1;
                if (some) last = Math.Min(last, pd.PrinterSettings.ToPage - 1);
                page = some ? Math.Max(0, Math.Min(last, pd.PrinterSettings.FromPage - 1)) : 0;
            };
            pd.PrintPage += (s, e) =>
            {
                var g = e.Graphics;
                g.PageUnit = GraphicsUnit.Display;      // centesimi di pollice
                g.TranslateTransform(-e.PageSettings.HardMarginX, -e.PageSettings.HardMarginY);
                g.ScaleTransform(100 / 25.4f, 100 / 25.4f);
                d.Page.Draw(g, page, null);
                e.HasMorePages = page++ < last;
            };
            return pd;
        }

        static void SetA4(PrintDocument pd, bool landscape)
        {
            foreach (PaperSize ps in pd.PrinterSettings.PaperSizes)
                if (ps.Kind == PaperKind.A4) { pd.DefaultPageSettings.PaperSize = ps; break; }
            pd.DefaultPageSettings.Landscape = landscape;
        }

        void PrintActive()
        {
            if (active != null && active.Page != null) PrintPage(active);
            else Msg(L.T("La stampa c'è solo nel foglio libero A4", "Printing is only available in the free A4 page"));
        }

        void PrintPage(Doc d)
        {
            using (var pd = Printing(d))
            using (var dlg = new PrintDialog { Document = pd, UseEXDialog = true, AllowSomePages = true })
            {
                pd.PrinterSettings.MinimumPage = pd.PrinterSettings.FromPage = 1;
                pd.PrinterSettings.MaximumPage = pd.PrinterSettings.ToPage = d.Page.Pages;
                SetA4(pd, d.Page.Landscape);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                SetA4(pd, d.Page.Landscape);
                try { pd.Print(); KeepNumber(d); Msg(L.F("Mandato in stampa su {0}", "Sent to {0}", pd.PrinterSettings.PrinterName)); }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        const string PdfPrinter = "Microsoft Print to PDF";

        void SavePdf(Doc d)
        {
            if (!PrinterSettings.InstalledPrinters.Cast<string>().Contains(PdfPrinter))
            {
                MessageBox.Show(this, L.T("Manca la stampante \"Microsoft Print to PDF\" di Windows (si attiva in Funzionalità facoltative di Windows).",
                                          "The Windows printer \"Microsoft Print to PDF\" is missing (turn it on in Windows optional features)."), "CorbolCalc");
                return;
            }
            using (var dlg = new SaveFileDialog { Filter = "PDF (*.pdf)|*.pdf", FileName = Path.GetFileNameWithoutExtension(d.Title) + ".pdf", DefaultExt = "pdf" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    WritePdf(d, dlg.FileName);
                    KeepNumber(d);
                    Msg(L.F("Salvato: {0}", "Saved: {0}", dlg.FileName));
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        void WritePdf(Doc d, string path)
        {
            using (var pd = Printing(d))
            {
                pd.PrinterSettings.PrinterName = PdfPrinter;
                pd.PrinterSettings.PrintToFile = true;
                pd.PrinterSettings.PrintFileName = path;
                SetA4(pd, d.Page.Landscape);
                pd.Print();
            }
        }

        // ---------- voce ----------

        bool voiceOn, voiceReady;
        readonly System.Windows.Forms.Timer voiceTimer = new System.Windows.Forms.Timer { Interval = 1800 };

        // La dettatura di Windows (Win+H) scrive nella domanda; dopo una pausa il comando parte da solo
        void ToggleVoice()
        {
            if (!voiceReady)
            {
                voiceReady = true;
                voiceTimer.Tick += delegate
                {
                    voiceTimer.Stop();
                    if (!voiceOn || aiInput.Text.Trim().Length == 0) return;
                    if (askCts != null) { voiceTimer.Start(); return; }   // l'assistente sta ancora lavorando
                    Ask(aiInput.Text);
                };
                aiInput.TextChanged += delegate { voiceTimer.Stop(); if (voiceOn && aiInput.TextLength > 0) voiceTimer.Start(); };
            }
            if (hands != null) StopHands();     // il microfono è uno solo
            SetVoice(!voiceOn);
            if (!voiceOn) { FocusGrid(); return; }
            aiInput.Text = "";
            Dictate();
            Msg(L.T("Comandi a voce attivi: parla, dopo una pausa il comando parte. Se la dettatura si ferma, premi 🎤 Detta.",
                    "Voice commands on: speak, after a pause the command runs. If dictation stops, press 🎤 Dictate."));
        }

        void SetVoice(bool on)
        {
            voiceOn = on;
            voiceTimer.Stop();
            foreach (var d in docs) if (d.VoiceButton != null) d.VoiceButton.Checked = on;
            if (!on) Msg("");
        }

        // ---------- assistente ----------

        static string[] VoiceExamples
        {
            get
            {
                return new[]
                {
                    L.T("scrivi Preventivo in B3", "write Quote in B3"),
                    L.T("tabella 5 righe e 3 colonne in B8", "table 5 rows and 3 columns in B8"),
                    L.T("sposta la tabella 2 centimetri a destra", "move the table 2 centimeters right"),
                    L.T("aggiungi il titolo Fattura in alto al centro", "add title Invoice at top center"),
                    L.T("centra la tabella", "center the table"),
                    L.T("metti il logo in alto a destra", "put the logo at top right")
                };
            }
        }

        // Un comando semplice si esegue subito; true = la richiesta è finita qui
        bool AskPage(Doc d, string request)
        {
            string said = PageVoice.Run(d.View, request);
            string why = null;
            if (said == null && AiProvider(out why) != null) return false;
            ShowCommand(request, said, why);
            return true;
        }

        // Comando e risposta nella conversazione, senza assistente
        void ShowCommand(string request, string said, string why)
        {
            QuestionHistory.Add(request);
            if (aiIntroOnly) { aiLog.Clear(); aiIntroOnly = false; }
            else AppendChat("\n", Color.Black, false);
            AppendChat(request + "\n", Color.FromArgb(17, 24, 39), true);
            if (said != null) ShowAnswer("✓ " + said, Color.FromArgb(4, 120, 87));
            else ShowAnswer(L.T("Non ho capito. Senza assistente capisco frasi come: ", "I did not understand. Without the assistant I understand phrases like: ") +
                            string.Join("; ", VoiceExamples.Select(x => "«" + x + "»").ToArray()) + ".\n" + why, Color.DimGray);
            aiInput.Text = "";
        }

        const string PagePromptHead =
@"You are the assistant inside CorbolCalc. The user has a FREE PAGE open: A4 millimeter paper, one or more pages, where texts and tables are placed anywhere. The user often dictates by voice, so requests can contain transcription mistakes: understand the intent.
Reply with ONLY one JSON object and nothing else (no Markdown fences):
{""message"": ""short reply for the user, in the user's language"", ""ops"": [ ...operations... ]}

Positions: millimeters from the top-left corner of the element's page. The page is also a chessboard of 10 mm squares: columns A, B, C... left to right, rows 1, 2, 3... top to bottom; ""B3"" is the top-left corner of that square, x=10 mm y=20 mm. ""B3-E5"" adds millimeters inside the square (E = +4 mm right, 5 = +4 mm down).

Every operation that places an element accepts ONE of: ""at"":""B3"" | ""x"":10,""y"":20 | ""at"":""top center"" (also top left, top right, center, bottom right...) | ""below"":""Name"" / ""above"" / ""right_of"" / ""left_of"" (another element, optional ""gap"" in mm, default 5) | ""dx"":5,""dy"":-10 (relative move in mm). Add ""page"":2 to choose the page (from 1; one past the last creates it); without it an element stays on its page and a new one goes on the page in view.

Operations:
{""op"":""text"", ""name"":""Title"", ""text"":""Quote no. 12"", ""at"":""B2"", ""size"":22, ""bold"":true}   new text; \n for a new line; in a text, [b]words[/b] and [i]words[/i] make only those words bold or italic (not in table cells)
{""op"":""table"", ""name"":""Quote"", ""at"":""B8"", ""rows"":[[""Item"",""Qty"",""Price"",""Total""],[""Window"",2,350,""=B2*C2""]], ""header"":true, ""width"":170}   new table; its cells are A1, B1... INSIDE the table, and formulas refer to them
{""op"":""logo"", ""at"":""top left"", ""width"":40}   adds the user's saved logo (only if the page has none; no other images can be added by you)
{""op"":""move"", ""item"":""Title"", ""at"":""C4""}
{""op"":""edit"", ""item"":""Title"", ...any property}   text, size (points), font (an installed font name such as Georgia), bold, italic, width (mm; for a text it wraps there, null = as wide as the text), height (mm, texts only: the box is at least this tall, null = as tall as the text), align (left, center, right), color and fill (#RRGGBB or null), border (true/false), repeat (true = text or image shown on every page, for letterheads and footers), name (renames)
{""op"":""cells"", ""item"":""Quote"", ""ops"":[ ...cell operations, see below... ], ""fit"":true}   changes inside a table; fit = resize the columns to their content
{""op"":""delete"", ""item"":""Title""}   {""op"":""duplicate"", ""item"":""Quote"", ""at"":""B20""}   {""op"":""page"", ""landscape"":true, ""add"":true, ""delete"":2, ""numbers"":true, ""font"":""Georgia""}   any of: font of the whole page and of new elements, orientation, add a page at the end, delete page 2 with its content, page numbers

Rules:
- Use existing element names exactly. ""this"" / ""it"" means the selected element. Give new elements short, easy to say names in the user's language.
- A text can show a live value from a table: ""Total: {Quote!D9}"" (table name, !, cell). {pagina} and {pagine} in a text show the page number and the page count.
- Formulas can use the cells of another table by its name: =Materials!D8+Labor!D5, =SUM(Materials!B2:B9), 'Odd-name 1'!A1 in quotes. Link totals instead of copying numbers.
- A long table continues by itself on the next pages, repeating its header row: never split it. Elements below a table that grows move down by themselves.
- Keep everything inside its page with at least 15 mm margins, and do not let elements overlap: use the sizes given. A table row is about 6.2 mm high at the default 10 points, a text line about 0.47 mm per point.
- Design documents (quotes, invoices, letters, forms) as a good graphic designer would: aligned left edges, clear hierarchy, air between blocks. Do only what is asked.
- If the user only asks a question, answer in ""message"" with ""ops"": [].

Cell operations, allowed only inside ""cells"":
";

        static string PagePrompt
        {
            get { return PagePromptHead + SystemPrompt.Substring(SystemPrompt.IndexOf("Operations (cells")); }
        }

        string PageContext(Doc d)
        {
            var p = d.Page;
            var sb = new StringBuilder();
            var ci = CultureInfo.InvariantCulture;
            sb.AppendFormat(ci, "Page \"{0}\": A4 {1}, {2} x {3} mm, {7} page(s), page {8} in view. Selected element: {4}. Decimal separator shown to the user: \"{5}\". Saved logo available: {6}.\n", d.Title, p.Landscape ? "landscape" : "portrait", p.Width, p.Height,
                d.View.Selected == null ? "none" : "\"" + d.View.Selected.Name + "\"", CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator, File.Exists(LogoPath) ? "yes" : "no", p.Pages, p.Current + 1);
            if (p.Items.Count == 0) return sb.Append("The page is empty.\n").ToString();
            foreach (var it in p.Items)
            {
                var b = p.Bounds(it);
                sb.AppendFormat(ci, "\n{0} \"{1}\" on page {8} at {2} (x={3:0.#} y={4:0.#} width={5:0.#} height={6:0.#} mm), {7:0.#} pt", it.IsTable ? "TABLE" : it.IsImage ? "IMAGE" : "TEXT", it.Name, PageDoc.Address(it.X, p.LocalY(it)), it.X, p.LocalY(it), b.Width, b.Height, it.Size, p.PageOf(it) + 1);
                if (p.Bottom(it) > (p.PageOf(it) + 1) * p.Height) sb.AppendFormat(ci, ", continues to page {0} where it ends at y={1:0.#}", (int)(p.Bottom(it) / p.Height) + 1, p.Bottom(it) % p.Height);
                if (it.Repeat) sb.Append(", repeated on all pages");
                if (it.Font != null && !it.IsImage) sb.Append(", font ").Append(it.Font);
                if (it.Bold) sb.Append(", bold");
                if (it.Italic) sb.Append(", italic");
                if (it.Align != 0) sb.Append(it.Align == Cell.AlignLeft ? ", align left" : it.Align == Cell.AlignCenter ? ", align center" : ", align right");
                if (it.Color != 0) sb.Append(", color ").Append(ColorText(it.Color));
                if (it.Fill != 0) sb.Append(", fill ").Append(ColorText(it.Fill));
                if (it.Border) sb.Append(", border");
                if (it.IsImage) { }
                else if (!it.IsTable) sb.Append(": ").Append(Short(it.Text, 1500));
                else
                {
                    sb.AppendFormat(ci, ", {0} rows x {1} columns. Cells:\n", it.Rows, it.Cols);
                    CellLines(it.Sheet, sb, 20000);
                }
                sb.Append('\n');
            }
            return sb.ToString();
        }

        int ApplyPageOps(Doc d, List<object> ops, List<string> errors)
        {
            int done = 0;
            PageItem last = null;
            d.View.Change(() =>
            {
                foreach (var o in ops)
                {
                    var op = o as Dictionary<string, object>;
                    if (op == null) continue;
                    int had = d.Page.Items.Count;
                    try { last = ApplyPageOp(d, op, errors) ?? last; done++; }
                    catch (Exception ex)
                    {
                        errors.Add(ex.Message);
                        // un elemento creato a metà non resta in mezzo al foglio
                        if (d.Page.Items.Count > had) d.Page.Items.RemoveRange(had, d.Page.Items.Count - had);
                    }
                }
            });
            if (last != null && d.Page.Items.Contains(last)) { d.View.Select(last); d.View.Reveal(last); }
            else if (d.View.Selected != null && !d.Page.Items.Contains(d.View.Selected)) d.View.Select(null);
            d.View.Invalidate();
            return done;
        }

        PageItem ItemArg(Doc d, Dictionary<string, object> op, string key)
        {
            string n = Str(op, key);
            var it = n == null ? d.View.Selected : d.Page.ByName(n) ?? d.Page.Find(n, d.View.Selected);
            if (it == null || !d.Page.Items.Contains(it)) throw new Exception(L.F("elemento non trovato: {0}", "element not found: {0}", n ?? "?"));
            return it;
        }

        static double Mm(Dictionary<string, object> op, string key)
        {
            try { return Convert.ToDouble(op[key], CultureInfo.InvariantCulture); }
            catch { throw new Exception(L.F("numero non valido: {0}", "invalid number: {0}", key)); }
        }

        PageItem ApplyPageOp(Doc d, Dictionary<string, object> op, List<string> errors)
        {
            var p = d.Page;
            string kind = (Str(op, "op") ?? "").ToLowerInvariant();
            PageItem it;
            switch (kind)
            {
                case "text":
                    it = p.Add(false, Str(op, "name"));
                    it.Text = L.T("Testo", "Text");
                    SetProps(p, it, op);
                    if (!Put(d, it, op)) PageVoice.PlaceFree(p, it);
                    return it;
                case "table":
                    {
                        it = p.Add(true, Str(op, "name"));
                        Range used;
                        if (op.ContainsKey("rows")) ApplyOp(new Doc { Sheet = it.Sheet }, new Dictionary<string, object> { { "op", "table" }, { "cell", "A1" }, { "rows", op["rows"] } }, out used);
                        it.MinRows = Math.Max(1, it.Sheet.UsedRows);
                        it.MinCols = Math.Max(1, it.Sheet.UsedCols);
                        if (Bool(op, "header") != false)
                            for (int c = 0; c < it.Cols; c++) { it.Sheet.SetBold(0, c, true); it.Sheet.SetFill(0, c, Color.FromArgb(226, 243, 235).ToArgb()); }
                        // prima il resto (la dimensione del carattere), poi le colonne, poi la larghezza totale
                        SetProps(p, it, op.Where(k => k.Key != "width").ToDictionary(k => k.Key, k => k.Value));
                        p.FitColumns(it);
                        if (op.ContainsKey("width") && op["width"] != null) p.SetTableWidth(it, Math.Min(p.Width, Mm(op, "width")));
                        else if (p.Bounds(it).Width > p.Width - 30) p.SetTableWidth(it, p.Width - 30);
                        if (!Put(d, it, op)) PageVoice.PlaceFree(p, it);
                        return it;
                    }
                case "logo":
                    {
                        var logo = SavedLogo();
                        if (logo == null) throw new Exception(L.T("nessun logo salvato: aggiungilo con il pulsante + Logo", "no saved logo: add it with the + Logo button"));
                        it = p.AddImage(logo, "Logo", true);
                        SetProps(p, it, op);
                        if (!Put(d, it, op)) it.X = it.Y = 15;
                        return it;
                    }
                case "move":
                    it = ItemArg(d, op, "item");
                    if (!Put(d, it, op)) throw new Exception(L.F("posizione non valida per {0}", "invalid position for {0}", it.Name));
                    return it;
                case "edit":
                    it = ItemArg(d, op, "item");
                    SetProps(p, it, op);
                    if (Str(op, "name") != null) Rename(p, it, Str(op, "name"));
                    Put(d, it, op);
                    return it;
                case "delete":
                    p.Items.Remove(ItemArg(d, op, "item"));
                    return null;
                case "duplicate":
                    it = Duplicate(d, ItemArg(d, op, "item"), 5, 5);
                    if (Str(op, "name") != null) Rename(p, it, Str(op, "name"));
                    Put(d, it, op);
                    return it;
                case "page":
                    if (Bool(op, "landscape") != null) p.SetLandscape(Bool(op, "landscape").Value);
                    if (Str(op, "font") != null) p.SetFontAll(FontArg(op));
                    if (Bool(op, "numbers") != null) p.Numbers = Bool(op, "numbers").Value;
                    if (op.ContainsKey("delete") && op["delete"] != null)
                    {
                        int n = Int(op, "delete", 0);
                        if (n < 1 || n > p.Pages || p.Pages == 1) throw new Exception(L.F("pagina non valida: {0}", "invalid page: {0}", n));
                        if (p.ContinuedOn(n - 1) != null) throw new Exception(L.F("in questa pagina continua «{0}»", "“{0}” continues on this page", p.ContinuedOn(n - 1).Name));
                        p.DeletePage(n - 1);
                    }
                    if (Bool(op, "add") == true) p.MinPages = p.Pages + 1;
                    return null;
                case "cells":
                    {
                        it = ItemArg(d, op, "item");
                        if (!it.IsTable) throw new Exception(L.F("{0} non è una tabella", "{0} is not a table", it.Name));
                        var cells = new Doc { Sheet = it.Sheet };
                        double bottom = p.Bottom(it);
                        it.Sheet.Shifts.Clear();
                        object list;
                        if (op.TryGetValue("ops", out list) && list is IEnumerable && !(list is string))
                            foreach (var o in (IEnumerable)list)
                            {
                                var sub = o as Dictionary<string, object>;
                                Range touched;
                                if (sub == null) continue;
                                try { ApplyOp(cells, sub, out touched); }
                                catch (Exception ex) { errors.Add(ex.Message); }
                            }
                        p.ApplyShifts(it);
                        p.PushDown(it, bottom);
                        if (Bool(op, "fit") == true) p.FitColumns(it);
                        p.KeepInside(it);
                        return it;
                    }
            }
            throw new Exception(L.F("operazione sconosciuta \"{0}\"", "unknown operation \"{0}\"", kind));
        }

        static string FontArg(Dictionary<string, object> op)
        {
            string f = PageDoc.FindFont(Str(op, "font"), true);
            if (f == null) throw new Exception(L.F("carattere non trovato: {0}", "font not found: {0}", Str(op, "font")));
            return f;
        }

        static void SetProps(PageDoc p, PageItem it, Dictionary<string, object> op)
        {
            if (it.IsText && Str(op, "text") != null) it.Text = Str(op, "text").Replace("\r", "");
            if (op.ContainsKey("size") && op["size"] != null) it.Size = Math.Max(5, Math.Min(120, Mm(op, "size")));
            if (Bool(op, "bold") != null) { if (Str(op, "text") != null) it.Bold = Bool(op, "bold").Value; else it.SetStyle(true, Bool(op, "bold").Value); }
            if (Bool(op, "italic") != null) { if (Str(op, "text") != null) it.Italic = Bool(op, "italic").Value; else it.SetStyle(false, Bool(op, "italic").Value); }
            if (Str(op, "font") != null) p.SetFont(it, FontArg(op));
            if (Bool(op, "border") != null) it.Border = Bool(op, "border").Value;
            if (Bool(op, "repeat") != null && !it.IsTable) it.Repeat = Bool(op, "repeat").Value;
            if (op.ContainsKey("color")) it.Color = ColorArg(Str(op, "color"));
            if (op.ContainsKey("fill")) it.Fill = ColorArg(Str(op, "fill"));
            string a = Str(op, "align");
            if (a != null) it.Align = a == "center" ? Cell.AlignCenter : a == "right" ? Cell.AlignRight : a == "left" ? Cell.AlignLeft : 0;
            if (op.ContainsKey("height") && it.IsText) it.H = op["height"] == null ? 0 : Math.Max(3, Math.Min(p.Height, Mm(op, "height")));
            if (op.ContainsKey("width"))
            {
                if (op["width"] == null) { if (it.IsText) it.W = 0; }
                else if (it.IsTable) p.SetTableWidth(it, Math.Min(p.Width, Mm(op, "width")));
                else it.W = Math.Max(5, Math.Min(p.Width, Mm(op, "width")));
            }
        }

        // La posizione indicata nell'operazione; false se non ce n'è una
        bool Put(Doc d, PageItem it, Dictionary<string, object> op)
        {
            var p = d.Page;
            bool any = false, fresh = false;
            if (op.ContainsKey("page") && op["page"] != null)
            {
                int n = Int(op, "page", 0);
                if (n < 1 || n > p.Pages + 1) throw new Exception(L.F("pagina non valida: {0}", "invalid page: {0}", n));
                fresh = it.X == 0 && p.LocalY(it) == 0;
                it.Y = (n - 1) * p.Height + p.LocalY(it);
                any = true;
            }
            if (Str(op, "at") != null)
            {
                if (!PageVoice.MoveTo(p, it, Str(op, "at"))) throw new Exception(L.F("posizione non valida: {0}", "invalid position: {0}", Str(op, "at")));
                return true;
            }
            foreach (var k in new[] { "below", "above", "right_of", "left_of" })
                if (Str(op, k) != null)
                {
                    PageVoice.MoveNear(p, it, ItemArg(d, op, k), k.Replace("_of", ""), op.ContainsKey("gap") ? Mm(op, "gap") : 5);
                    return true;
                }
            double top = p.PageOf(it) * p.Height;
            if (op.ContainsKey("x")) { it.X = Mm(op, "x"); any = true; }
            if (op.ContainsKey("y")) { it.Y = top + Math.Max(0, Math.Min(p.Height - 1, Mm(op, "y"))); any = true; }
            if (op.ContainsKey("dx")) { it.X += Mm(op, "dx"); any = true; }
            if (op.ContainsKey("dy")) { it.Y += Mm(op, "dy"); any = true; }
            // appena creato, con la sola pagina: un posto libero lì
            if (any && fresh && !op.ContainsKey("x") && !op.ContainsKey("y")) { p.Current = p.PageOf(it); PageVoice.PlaceFree(p, it); }
            else if (any) p.KeepInside(it);
            return any;
        }
    }
}
