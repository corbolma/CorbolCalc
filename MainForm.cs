// Finestra principale: schede con un foglio di calcolo ciascuna, barra della formula, barra dell'assistente, menu e barra di stato.
// La griglia è una DataGridView in "virtual mode": le celle non esistono come oggetti, i valori si chiedono al foglio quando servono.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

namespace CorbolCalc
{
    class Doc
    {
        public Sheet Sheet;
        public string Path;             // null = nuovo, mai salvato
        public string Name;             // titolo della scheda per i documenti senza file
        public string Caption;          // nome dato alla scheda di un file (null = il nome del file)
        public bool Dirty;
        public LoadInfo Info = new LoadInfo();
        public DataGridView Grid;
        public int EditRow = -1, EditCol = -1;     // cella in modifica: mostra il testo grezzo invece del valore
        public int PrevRow = -1, PrevCol = -1;     // cella attiva precedente (per uscire dalle aree unite con le frecce)
        public bool CsvWarned;                     // avviso "il CSV non tiene le formule" già dato
        public PageDoc Page;                       // foglio libero (Page.cs); null = scheda standard
        public PageView View;
        public Panel Surface;                      // barra degli strumenti e pagina
        public ToolStrip PageBar;
        public ToolStripButton VoiceButton, HandsButton, LandButton;
        public ToolStripComboBox FontBox, SizeBox;
        public HashSet<int> TallRows = new HashSet<int>();     // righe della griglia alzate per un carattere grande
        public string Template;                    // modello da cui viene, se ha un numero progressivo
        public int Number;
        public double TableBottom;                 // dove finiva la tabella aperta
        public string TableBefore;                 // la pagina prima di aprire una tabella (per annulla)
        public Control Main { get { return Surface != null ? (Control)Surface : Grid; } }
        public readonly Dictionary<long, string> AiKeys = new Dictionary<long, string>();   // cella -> richiesta =AI

        public string Title { get { return Caption ?? (Path != null ? System.IO.Path.GetFileName(Path) : Name); } }
        public bool IsXlsx { get { return Path != null && Path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase); } }
    }

    partial class MainForm : Form
    {
        readonly TabStrip tabs = new TabStrip();                      // TabStrip.cs, come in CorbolPad
        readonly Panel gridHost = new Panel { Dock = DockStyle.Fill };   // le griglie delle schede, visibile quella attiva
        readonly ContextMenuStrip tabMenu = new ContextMenuStrip(), listMenu = new ContextMenuStrip();
        readonly TextBox nameBox = new TextBox(), formulaBox = new TextBox();
        readonly ComboBox cellFont = new ComboBox(), cellSize = new ComboBox();     // carattere e dimensione delle celle (schede a griglia)
        readonly StatusStrip status = new StatusStrip();
        readonly ToolStripStatusLabel stMsg = new ToolStripStatusLabel(), stStats = new ToolStripStatusLabel();
        readonly MenuStrip menu = new MenuStrip();
        int untitled;

        List<Doc> docs { get { return tabs.Docs; } }
        Doc active { get { return tabs.Active; } }

        public MainForm(List<string> files)
        {
            Text = "CorbolCalc";
            var ic = Util.AppIcon();
            if (ic != null) Icon = ic;
            Font = new Font("Segoe UI", 9f);
            AutoScaleMode = AutoScaleMode.Dpi;
            StartPosition = FormStartPosition.Manual;
            var wa = Screen.PrimaryScreen.WorkingArea;
            Bounds = new Rectangle(wa.X + wa.Width / 10, wa.Y + wa.Height / 10, wa.Width * 4 / 5, wa.Height * 4 / 5);
            KeyPreview = true;
            AllowDrop = true;

            try { using (var gr = CreateGraphics()) uiScale = gr.DpiX / 96f; } catch { }     // serve a S()
            BuildMenu();

            // Barra della formula: indirizzo | fx | contenuto della cella
            var fbar = new TableLayoutPanel { Dock = DockStyle.Top, Height = 30, ColumnCount = 5, RowCount = 1, Padding = new Padding(4, 3, 4, 3) };
            fbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
            fbar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 28));
            fbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            fbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            fbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            nameBox.Dock = DockStyle.Fill;
            nameBox.TextAlign = HorizontalAlignment.Center;
            formulaBox.Dock = DockStyle.Fill;
            var fx = new Label { Text = "fx", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Color.DimGray, Font = new Font("Segoe UI", 9f, FontStyle.Italic) };
            fbar.Controls.Add(nameBox, 0, 0);
            fbar.Controls.Add(fx, 1, 0);
            fbar.Controls.Add(formulaBox, 2, 0);
            FontCombo(cellFont);
            SizeCombo(cellSize);
            cellFont.Width = 140; cellSize.Width = 54;
            cellFont.Margin = cellSize.Margin = new Padding(3, 0, 0, 0);
            formulaBox.Margin = nameBox.Margin = new Padding(0);
            Wire(cellFont, SetCellFont, ShowCellFont);
            Wire(cellSize, SetCellSize, ShowCellFont);
            fbar.Controls.Add(cellFont, 3, 0);
            fbar.Controls.Add(cellSize, 4, 0);
            nameBox.KeyDown += NameBoxKeyDown;
            formulaBox.KeyDown += FormulaBoxKeyDown;
            formulaBox.Leave += delegate { CommitFormulaBox(false); };

            // Schede: × o tasto centrale per chiudere, + o doppio clic sullo spazio vuoto per una nuova, trascinando si riordinano
            tabs.Dock = DockStyle.Top;
            tabs.TabSelected += Activate;
            tabs.TabCloseRequested += d => CloseDoc(d);
            tabs.NewRequested += ShowNewMenu;   // MainForm.Page.cs
            tabs.TabContextMenu += ShowTabMenu;
            tabs.TabRenameRequested += RenameDoc;
            tabs.ListRequested += ShowTabList;

            stMsg.Spring = true;
            stMsg.TextAlign = ContentAlignment.MiddleLeft;
            status.Items.Add(stMsg);
            status.Items.Add(stStats);

            // Ordine di aggancio: barra di stato e menu ai bordi, poi il pannello dell'assistente a destra per tutta
            // l'altezza, e nello spazio che resta la barra della formula sopra le schede
            Controls.Add(gridHost);
            Controls.Add(tabs);
            Controls.Add(fbar);
            BuildAiPanel();        // MainForm.Ai.cs
            Controls.Add(menu);
            Controls.Add(status);
            MainMenuStrip = menu;

            DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            DragDrop += (s, e) =>
            {
                var paths = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (paths != null && !DropImages(paths, new Point(e.X, e.Y))) OpenFiles(paths);
            };

            LoadAiCache();         // MainForm.Ai.cs
            RegisterLink();

            // Aggiornamenti: una nuova versione aggiunge il pulsante a destra della barra dei menu
            Updater.Changed += RebuildMenu;
            Shown += delegate { if (Program.Primary) Updater.CheckIfDue(this); };

            if (files.Count > 0) OpenFiles(files);
            if (docs.Count == 0) NewPage();   // si parte con un foglio libero A4
        }

        // ---------- comandi dalle altre app Corbol ----------

        void RegisterLink()
        {
            Corbol.Link.Handle("open", a =>
            {
                OpenFiles(a);
                Corbol.Link.ShowMain();
                return "ok";
            });
            Corbol.Link.Handle("text", a =>
            {
                if (a.Count == 0) throw new Exception(L.T("Manca il testo della tabella", "The table text is missing"));
                string title = a.Count > 1 ? a[0] : null, text = a.Count > 1 ? a[1] : a[0];
                var rows = FileIO.ParseTable(text);
                if (rows.Count == 0) throw new Exception(L.T("Nessuna tabella nel testo", "No table in the text"));
                var sheet = new Sheet();
                FileIO.Fill(sheet, rows, 0, 0);
                sheet.Changed();
                var d = new Doc { Sheet = sheet, Name = string.IsNullOrWhiteSpace(title) ? L.F("Scheda {0}", "Tab {0}", ++untitled) : title.Trim(), Dirty = true };
                AddDoc(d);
                Corbol.Link.ShowMain();
                return L.F("Aperta la tabella ({0} righe)", "Table opened ({0} rows)", rows.Count);
            });
            Corbol.Link.Handle("get", a =>
            {
                var d = active;
                if (d == null) return "";
                if (d.Page != null) return PageText(d, false);
                return FileIO.ToCsv(d.Sheet, ',', true);
            });
            Corbol.Link.Ready();
        }

        // ---------- menu ----------

        ToolStripMenuItem Mi(string text, Keys keys, Action click, string keysText = null)
        {
            var m = new ToolStripMenuItem(text);
            if (keys != Keys.None) m.ShortcutKeys = keys;
            if (keysText != null) m.ShortcutKeyDisplayString = keysText;
            m.Click += delegate { click(); };
            return m;
        }

        void BuildMenu()
        {
            var file = new ToolStripMenuItem(L.T("&File", "&File"));
            file.DropDownItems.Add(Mi(L.T("&Nuova scheda", "&New tab"), Keys.Control | Keys.N, () => NewDoc(null)));
            file.DropDownItems.Add(Mi(L.T("Nuovo foglio &libero A4", "New &free A4 page"), Keys.Control | Keys.Shift | Keys.N, () => NewPage()));
            file.DropDownItems.Add(TemplateMenu());   // MainForm.Templates.cs
            file.DropDownItems.Add(Mi(L.T("&Apri…", "&Open…"), Keys.Control | Keys.O, OpenDialog));
            file.DropDownItems.Add(Mi(L.T("&Salva", "&Save"), Keys.Control | Keys.S, () => Save(active, false)));
            file.DropDownItems.Add(Mi(L.T("Salva &con nome…", "Save &as…"), Keys.Control | Keys.Shift | Keys.S, () => Save(active, true)));
            file.DropDownItems.Add(Mi(L.T("S&tampa…", "&Print…"), Keys.Control | Keys.P, PrintActive));
            file.DropDownItems.Add(new ToolStripSeparator());
            // Il file salvato a chi lo sa aprire; agli altri (e se non è salvato) la selezione o tutto il foglio come tabella CSV
            file.DropDownItems.Add(Corbol.Link.OpenInMenu(null, () =>
            {
                var d = active;
                if (d == null || d.Path == null || d.Dirty || d.Page != null) return null;
                var g = Sel(d);
                return (long)g.Rows * g.Cols <= 1 ? new List<string> { d.Path } : null;   // con più celle scelte si manda la selezione
            }, () =>
            {
                var d = active;
                if (d == null) return null;
                if (d.Page != null)
                {
                    // la tabella aperta o scelta, o l'unica che c'è; se no il testo di tutto il foglio
                    var t = d.Page.Editing ?? d.View.Selected;
                    if (t == null)
                    {
                        var all = d.Page.Items.Where(x => x.IsTable).ToList();
                        if (all.Count == 1) t = all[0];
                    }
                    return t != null && t.IsTable ? TableContent(d, t) : new Corbol.LinkContent(d.Title, PageText(d, true), "text");
                }
                var g = Sel(d);
                bool part = (long)g.Rows * g.Cols > 1;
                if (!part) g = new Range(0, 0, Math.Max(0, d.Sheet.UsedRows - 1), Math.Max(0, d.Sheet.UsedCols - 1));
                return new Corbol.LinkContent(part ? d.Name + " " + g : d.Name, FileIO.ToCsv(d.Sheet, g, ',', true), "table");
            }));
            file.DropDownItems.Add(new ToolStripSeparator());
            file.DropDownItems.Add(Mi(L.T("&Rinomina scheda…", "&Rename tab…"), Keys.None, () => RenameDoc(active)));
            file.DropDownItems.Add(Mi(L.T("C&hiudi scheda", "&Close tab"), Keys.Control | Keys.W, () => CloseDoc(active)));
            file.DropDownItems.Add(Mi(L.T("&Esci", "E&xit"), Keys.None, Close));

            var edit = new ToolStripMenuItem(L.T("&Modifica", "&Edit"));
            edit.DropDownItems.Add(Mi(L.T("&Annulla", "&Undo"), Keys.None, Undo, "Ctrl+Z"));
            edit.DropDownItems.Add(Mi(L.T("&Ripeti", "&Redo"), Keys.None, Redo, "Ctrl+Y"));
            edit.DropDownItems.Add(new ToolStripSeparator());
            edit.DropDownItems.Add(Mi(L.T("&Taglia", "Cu&t"), Keys.None, () => CopySel(true), "Ctrl+X"));
            edit.DropDownItems.Add(Mi(L.T("&Copia", "&Copy"), Keys.None, () => CopySel(false), "Ctrl+C"));
            edit.DropDownItems.Add(Mi(L.T("&Incolla", "&Paste"), Keys.None, Paste, "Ctrl+V"));
            edit.DropDownItems.Add(Mi(L.T("&Elimina contenuto", "&Delete contents"), Keys.None, ClearSel, "Canc"));
            edit.DropDownItems.Add(new ToolStripSeparator());
            edit.DropDownItems.Add(Mi(L.T("Riempi in &basso", "Fill &down"), Keys.None, () => FillSel(true), "Ctrl+D"));
            edit.DropDownItems.Add(Mi(L.T("Riempi a &destra", "Fill &right"), Keys.None, () => FillSel(false), "Ctrl+R"));
            edit.DropDownItems.Add(new ToolStripSeparator());
            edit.DropDownItems.Add(Mi(L.T("&Vai alla cella…", "&Go to cell…"), Keys.Control | Keys.G, () => { nameBox.Focus(); nameBox.SelectAll(); }));

            var data = new ToolStripMenuItem(L.T("&Dati", "&Data"));
            data.DropDownItems.Add(Mi(L.T("Inserisci &righe sopra", "Insert &rows above"), Keys.Control | Keys.Shift | Keys.Oemplus, () => InsertDelete(true, true)));
            data.DropDownItems.Add(Mi(L.T("Inserisci &colonne a sinistra", "Insert &columns left"), Keys.None, () => InsertDelete(false, true)));
            data.DropDownItems.Add(Mi(L.T("&Elimina righe", "&Delete rows"), Keys.Control | Keys.OemMinus, () => InsertDelete(true, false)));
            data.DropDownItems.Add(Mi(L.T("Elimina c&olonne", "Delete c&olumns"), Keys.None, () => InsertDelete(false, false)));
            data.DropDownItems.Add(new ToolStripSeparator());
            data.DropDownItems.Add(Mi(L.T("Ordina dalla A alla &Z (colonna attiva)", "Sort &A to Z (active column)"), Keys.None, () => SortActive(false)));
            data.DropDownItems.Add(Mi(L.T("Ordina dalla Z alla A (colonna attiva)", "Sort &Z to A (active column)"), Keys.None, () => SortActive(true)));

            var fmt = new ToolStripMenuItem(L.T("F&ormato", "F&ormat"));
            fmt.DropDownItems.Add(Mi(L.T("&Generale", "&General"), Keys.None, () => SetFormat(null)));
            fmt.DropDownItems.Add(Mi(L.T("&Numero (1.234,50)", "&Number (1,234.50)"), Keys.None, () => SetFormat("#,##0.00")));
            fmt.DropDownItems.Add(Mi(L.T("&Intero (1.235)", "&Integer (1,235)"), Keys.None, () => SetFormat("#,##0")));
            fmt.DropDownItems.Add(Mi(L.T("&Valuta (1.234,50 €)", "&Currency (1,234.50 €)"), Keys.None, () => SetFormat("#,##0.00 €")));
            fmt.DropDownItems.Add(Mi(L.T("&Percentuale (22%)", "&Percent (22%)"), Keys.None, () => SetFormat("0%")));
            fmt.DropDownItems.Add(Mi(L.T("&Data (06/12/2026)", "&Date (06/12/2026)"), Keys.None, () => SetFormat("dd/mm/yyyy")));
            fmt.DropDownItems.Add(new ToolStripSeparator());
            fmt.DropDownItems.Add(Mi(L.T("&Più decimali", "&More decimals"), Keys.None, () => Decimals(1)));
            fmt.DropDownItems.Add(Mi(L.T("&Meno decimali", "&Fewer decimals"), Keys.None, () => Decimals(-1)));
            fmt.DropDownItems.Add(new ToolStripSeparator());
            var miBold = Mi(L.T("G&rassetto", "&Bold"), Keys.None, () => ToggleFontStyle(true), "Ctrl+B");
            var miItalic = Mi(L.T("C&orsivo", "&Italic"), Keys.None, () => ToggleFontStyle(false), "Ctrl+I");
            miBold.Font = new Font(miBold.Font, FontStyle.Bold);
            miItalic.Font = new Font(miItalic.Font, FontStyle.Italic);
            fmt.DropDownItems.Add(miBold);
            fmt.DropDownItems.Add(miItalic);
            fmt.DropDownItems.Add(Mi(L.T("Elenco dei &font numerati…", "Numbered &font list…"), Keys.None, ShowFontList));
            fmt.DropDownOpening += delegate
            {
                var x = CurrentCellData();
                miBold.Checked = x != null && x.Bold;
                miItalic.Checked = x != null && x.Italic;
            };
            fmt.DropDownItems.Add(Mi(L.T("Dimensioni di &righe e colonne…", "&Row and column size…"), Keys.None, CellSizeDialog));
            fmt.DropDownItems.Add(AlignMenu());
            fmt.DropDownItems.Add(Mi(L.T("&Unisci e centra", "&Merge and center"), Keys.None, () => MergeSel(true)));
            fmt.DropDownItems.Add(Mi(L.T("U&nisci celle", "Merge ce&lls"), Keys.None, () => MergeSel(false)));
            fmt.DropDownItems.Add(Mi(L.T("&Dividi celle", "&Unmerge cells"), Keys.None, UnmergeSel));
            fmt.DropDownItems.Add(BorderMenu());
            fmt.DropDownItems.Add(ColorMenu(true));
            fmt.DropDownItems.Add(ColorMenu(false));
            fmt.DropDownItems.Add(Mi(L.T("&Togli colori, stile del testo, bordi e allineamento", "&Remove colors, text style, borders and alignment"), Keys.None, ClearStyle));

            var ai = BuildAiMenu();    // MainForm.Ai.cs

            var help = new ToolStripMenuItem("&?");
            help.DropDownItems.Add(Mi(L.T("&Funzioni disponibili", "Available &functions"), Keys.None, ShowFunctions));
            help.DropDownItems.Add(new ToolStripSeparator());
            // Il nome resta in entrambe le lingue: si ritrova anche quando l'interfaccia è in una lingua che non si conosce
            var lang = new ToolStripMenuItem("Lingua / Language");
            lang.DropDownItems.Add("-");
            lang.DropDownOpening += delegate
            {
                lang.DropDownItems.Clear();
                var auto = Mi(L.T("Automatica (lingua di Windows)", "Automatic (Windows language)"), Keys.None, () => SetLanguage("auto"));
                auto.Checked = L.Setting == "auto";
                lang.DropDownItems.Add(auto);
                lang.DropDownItems.Add(new ToolStripSeparator());
                foreach (var l in L.All())
                {
                    string code = l.Code;
                    var mi = Mi(l.Name, Keys.None, () => SetLanguage(code));
                    mi.Checked = L.Setting == code;
                    lang.DropDownItems.Add(mi);
                }
            };
            help.DropDownItems.Add(lang);
            help.DropDownItems.Add(new ToolStripSeparator());
            help.DropDownItems.Add(Mi(L.T("&Controlla aggiornamenti", "&Check for updates"), Keys.None, () => Updater.Check(this, true)));
            ToolStripMenuItem autoUpd = null;
            autoUpd = Mi(L.T("&Aggiorna automaticamente", "&Update automatically"), Keys.None, () =>
            {
                Updater.Auto = !Updater.Auto;
                autoUpd.Checked = Updater.Auto;
                if (Updater.Auto) Updater.CheckIfDue(this);
            });
            autoUpd.Checked = Updater.Auto;
            autoUpd.ToolTipText = L.T("Una volta al giorno controlla se c'è una versione nuova su GitHub, la scarica e la installa quando chiudi CorbolCalc",
                                      "Once a day checks GitHub for a new version, downloads it and installs it when you close CorbolCalc");
            help.DropDownItems.Add(autoUpd);
            help.DropDownItems.Add(new ToolStripSeparator());
            help.DropDownItems.Add(Mi(L.T("&Informazioni su CorbolCalc", "&About CorbolCalc"), Keys.None, () =>
                MessageBox.Show(this, "CorbolCalc " + AppVersion.Text + "\n" + AppVersion.Copyright + "\n\n" +
                    L.T("Foglio di calcolo minimale con l'assistente.", "A minimal spreadsheet with an assistant."), "CorbolCalc")));

            menu.Items.AddRange(new ToolStripItem[] { file, edit, data, fmt, ai, help });
            menu.Items.Add(BuildAskButton());   // MainForm.Ai.cs

            // Versione nuova disponibile (o già scaricata e verificata): un clic per installarla
            if (Updater.Version != null)
            {
                var upd = new ToolStripMenuItem(Updater.ReadyFile != null
                        ? L.F("Aggiornamento pronto: CorbolCalc {0}", "Update ready: CorbolCalc {0}", Updater.Version)
                        : L.F("CorbolCalc {0} disponibile", "CorbolCalc {0} available", Updater.Version))
                {
                    Alignment = ToolStripItemAlignment.Right,
                    ForeColor = Color.FromArgb(5, 150, 105),
                    ToolTipText = L.T("Installa adesso la versione nuova; altrimenti si installa da sola quando chiudi CorbolCalc",
                                      "Install the new version now; otherwise it installs by itself when you close CorbolCalc")
                };
                upd.Click += delegate { Updater.Offer(this); };
                menu.Items.Add(upd);
            }
        }

        void RebuildMenu()
        {
            menu.Items.Clear();
            BuildMenu();
        }

        // Cambia la lingua dell'interfaccia subito, senza riavviare
        void SetLanguage(string code)
        {
            L.Set(code);
            Settings.Set("lang", L.Setting);
            Settings.Save();
            RebuildMenu();
            RefreshAiBarTexts();   // MainForm.Ai.cs
            foreach (var d in docs) if (d.Page != null) BuildPageBar(d);
            tabs.Invalidate();
            UpdateStats();
        }

        void ShowFunctions()
        {
            MessageBox.Show(this,
                L.T("Funzioni (nomi inglesi o italiani):", "Functions (English or Italian names):") + "\n\n" + string.Join(", ", Functions.Known) + "\n\n" +
                L.T("Riferimenti: A1, $A$1, A1:B9, C:C. Operatori: + - * / ^ & = <> < > <= >= %.\n" +
                    "Argomenti separati da \",\" oppure \";\" (con \";\" i decimali possono avere la virgola).\n" +
                    "=AI(\"istruzione\"; A2) chiede all'assistente il valore della cella.",
                    "References: A1, $A$1, A1:B9, C:C. Operators: + - * / ^ & = <> < > <= >= %.\n" +
                    "Arguments separated by \",\" or \";\".\n" +
                    "=AI(\"instruction\", A2) asks the assistant for the value of the cell."),
                L.T("Funzioni", "Functions"));
        }

        // ---------- documenti ----------

        Doc NewDoc(string name)
        {
            var d = new Doc { Sheet = new Sheet(), Name = name ?? L.F("Scheda {0}", "Tab {0}", ++untitled) };
            AddDoc(d);
            return d;
        }

        void AddDoc(Doc d)
        {
            // un foglio nuovo, vuoto e non modificato viene sostituito dal file aperto
            var blank = docs.Count == 1 && docs[0].Path == null && !docs[0].Dirty && docs[0].Sheet.CellCount == 0 && (docs[0].Page == null || docs[0].Page.Items.Count == 0) && (d.Path != null || (d.Page != null && (d.Page.Items.Count > 0 || docs[0].Page == null)) || d.Sheet.CellCount > 0) ? docs[0] : null;
            d.Sheet.Ai = (r, c, prompt, input) => AiCell(d, r, c, prompt, input);
            d.Grid = NewGrid(d);
            if (d.Page != null) SetupPage(d);   // MainForm.Page.cs: qui la griglia serve solo quando si apre una tabella
            d.Main.Visible = false;
            gridHost.Controls.Add(d.Main);
            docs.Add(d);
            Activate(d);
            if (blank != null) CloseDoc(blank);
        }

        void OpenDialog()
        {
            using (var dlg = new OpenFileDialog
            {
                Filter = L.T("Fogli di calcolo", "Spreadsheets") + " (*.xlsx;*.ods;*.csv;*.tsv;*.txt;*.corbolcalc)|*.xlsx;*.ods;*.csv;*.tsv;*.txt;*.corbolcalc;*.docx|" + L.T("Documenti Word", "Word documents") + " (*.docx)|*.docx|" + L.T("Tutti i file", "All files") + " (*.*)|*.*",
                Multiselect = true
            })
                if (dlg.ShowDialog(this) == DialogResult.OK) OpenFiles(dlg.FileNames);
        }

        public void OpenFiles(IEnumerable<string> paths)
        {
            foreach (var p0 in paths)
            {
                string p;
                try { p = Path.GetFullPath(p0); } catch { continue; }
                var open = docs.FirstOrDefault(x => x.Path != null && x.Path.Equals(p, StringComparison.OrdinalIgnoreCase));
                if (open != null) { Activate(open); continue; }
                try
                {
                    if (p.EndsWith(PageDoc.Ext, StringComparison.OrdinalIgnoreCase))
                    {
                        var page = new PageDoc();
                        page.FromJson(File.ReadAllText(p, Encoding.UTF8));
                        AddDoc(new Doc { Page = page, Sheet = new Sheet(), Path = p });
                        continue;
                    }
                    if (p.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) || p.EndsWith(".docm", StringComparison.OrdinalIgnoreCase) || p.EndsWith(".dotx", StringComparison.OrdinalIgnoreCase))
                    {
                        // Word: diventa un foglio libero nuovo. Senza Path: salvando si sceglie dove, e l'originale non si tocca
                        string note;
                        var word = Docx.Load(p, out note);
                        AddDoc(new Doc { Page = word, Sheet = new Sheet(), Name = Path.GetFileNameWithoutExtension(p) });
                        Msg(L.T("Documento Word aperto come foglio libero: l'originale non cambia.", "Word document opened as a free page: the original is not changed.") +
                            (note == null ? "" : " " + L.F("Non portati: {0}.", "Not carried over: {0}.", note)));
                        continue;
                    }
                    if (p.EndsWith(".doc", StringComparison.OrdinalIgnoreCase))
                        throw new Exception(L.T("è un vecchio .doc: aprilo in Word e salvalo come .docx", "it is an old .doc: open it in Word and save it as .docx"));
                    var info = new LoadInfo();
                    Sheet s;
                    if (p.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || p.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase))
                        s = FileIO.LoadXlsx(p, info);
                    else if (p.EndsWith(".ods", StringComparison.OrdinalIgnoreCase))
                        s = Ods.Load(p, info);
                    else
                        s = FileIO.LoadCsv(p, info);
                    var d = new Doc { Sheet = s, Path = p, Info = info };
                    AddDoc(d);
                    if (info.SheetCount > 1)
                    {
                        // salvando si perderebbero gli altri fogli: si salva solo con un altro nome
                        d.Path = null;
                        d.Name = Path.GetFileNameWithoutExtension(p) + " - " + info.SheetName;
                        tabs.Invalidate();
                        Msg(L.F("Il file ha {0} fogli: è aperto il primo ({1}). Per non perdere gli altri, si salva con un altro nome.",
                                "The file has {0} sheets: the first one ({1}) is open. To keep the others, it is saved under another name.", info.SheetCount, info.SheetName));
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, L.F("Impossibile aprire {0}:", "Could not open {0}:", Path.GetFileName(p)) + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        bool Save(Doc d, bool saveAs)
        {
            if (d == null) return false;
            if (d.Page != null) return SavePage(d, saveAs);   // MainForm.Page.cs
            CommitEdit(d);
            string path = d.Path;
            if (path == null || saveAs)
            {
                using (var dlg = new SaveFileDialog
                {
                    Filter = L.T("Cartella di lavoro Excel", "Excel workbook") + " (*.xlsx)|*.xlsx|" + L.T("Foglio OpenDocument (LibreOffice)", "OpenDocument spreadsheet (LibreOffice)") + " (*.ods)|*.ods|CSV (*.csv)|*.csv|" + L.T("Testo separato da tabulazioni", "Tab-separated text") + " (*.tsv)|*.tsv",
                    FileName = path != null ? Path.GetFileName(path) : d.Title,
                    DefaultExt = "xlsx",
                    AddExtension = true
                })
                {
                    if (path != null && path.EndsWith(".ods", StringComparison.OrdinalIgnoreCase)) dlg.FilterIndex = 2;
                    else if (path != null && path.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)) dlg.FilterIndex = 3;
                    else if (path != null && path.EndsWith(".tsv", StringComparison.OrdinalIgnoreCase)) dlg.FilterIndex = 4;
                    if (dlg.ShowDialog(this) != DialogResult.OK) return false;
                    path = dlg.FileName;
                }
            }
            bool xlsx = path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase);
            bool ods = path.EndsWith(".ods", StringComparison.OrdinalIgnoreCase);
            if (!xlsx && !ods)
            {
                int formulas = d.Sheet.All.Count(kv => Formula.IsFormula(kv.Value.Raw));
                if (formulas > 0 && !d.CsvWarned)
                {
                    var r = MessageBox.Show(this,
                        L.F("Il formato {0} salva solo i valori: le formule ({1} celle) diventano numeri e testo fissi.\n\nSì = salva comunque\nNo = salva come .xlsx, con le formule",
                            "The {0} format only keeps values: formulas ({1} cells) become fixed numbers and text.\n\nYes = save anyway\nNo = save as .xlsx, keeping the formulas",
                            Path.GetExtension(path).TrimStart('.').ToUpperInvariant(), formulas),
                        "CorbolCalc", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);
                    if (r == DialogResult.Cancel) return false;
                    if (r == DialogResult.No) { path = Path.ChangeExtension(path, ".xlsx"); xlsx = true; }
                    else d.CsvWarned = true;
                }
            }
            try
            {
                if (xlsx) FileIO.SaveXlsx(d.Sheet, path, d.Info.SheetName ?? Path.GetFileNameWithoutExtension(path));
                else if (ods) Ods.Save(d.Sheet, path, d.Info.SheetName ?? Path.GetFileNameWithoutExtension(path));
                else
                {
                    char sep = path.EndsWith(".tsv", StringComparison.OrdinalIgnoreCase) ? '\t'
                             : d.Path != null && d.Path.Equals(path, StringComparison.OrdinalIgnoreCase) && d.Info.Separator != '\t' ? d.Info.Separator
                             : CultureInfo.CurrentCulture.TextInfo.ListSeparator == ";" ? ';' : ',';
                    var enc = d.Path != null && d.Path.Equals(path, StringComparison.OrdinalIgnoreCase) ? d.Info.Encoding : new UTF8Encoding(true);
                    FileIO.SaveCsv(d.Sheet, path, sep, enc);
                    d.Info.Separator = sep;
                    d.Info.Encoding = enc;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("Impossibile salvare:", "Could not save:") + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            if (d.Path != path) d.Caption = null;   // salvata con un altro nome: la scheda prende il nome del file
            d.Path = path;
            d.Dirty = false;
            UpdateTitle(d);
            Msg(L.F("Salvato: {0}", "Saved: {0}", path));
            return true;
        }

        bool AskSave(Doc d)
        {
            if (d != null && d.Page != null) d.View.EndAll();   // testo o tabella ancora aperti
            if (d == null || !d.Dirty) return true;
            Activate(d);
            var r = MessageBox.Show(this, L.F("Salvare le modifiche a {0}?", "Save changes to {0}?", d.Title), "CorbolCalc",
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.No) return true;
            exported = null;
            if (Save(d, false)) return true;
            // salvato solo in Word, Excel...: il foglio di CorbolCalc, quello che si riapre, non c'è ancora
            return exported != null && MessageBox.Show(this, L.F("Ho salvato la copia {0}, ma CorbolCalc non può riaprirla come foglio libero.\n\nChiudere senza salvare anche il foglio .corbolcalc?",
                "The copy {0} is saved, but CorbolCalc cannot reopen it as a free page.\n\nClose without saving the .corbolcalc page too?", Path.GetFileName(exported)),
                "CorbolCalc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes;
        }

        // Mostra la scheda: la sua griglia e i suoi dati nella barra della formula e in quella di stato
        void Activate(Doc d)
        {
            if (d == null) return;
            var old = tabs.Active;
            tabs.Active = d;
            tabs.EnsureVisible(d);
            if (old != d || !d.Main.Visible)
            {
                d.Main.Visible = true;
                foreach (var x in docs) if (x != d) x.Main.Visible = false;
            }
            ActiveChanged();
            if (aiIntroOnly && askCts == null && (old != null && old.Page != null) != (d.Page != null)) NewChat();   // gli esempi per questo tipo di scheda
            FocusGrid();
        }

        void CloseDoc(Doc d)
        {
            if (d == null || !AskSave(d)) return;
            // Prima si sceglie la scheda che resta attiva; l'ultima chiusa viene sostituita da un foglio libero vuoto
            if (docs.Count == 1)
            {
                NewPage();
                if (!docs.Contains(d)) return;   // una griglia vuota l'ha già chiusa AddDoc
            }
            else if (d == active)
            {
                int i = docs.IndexOf(d);
                Activate(docs[i + 1 < docs.Count ? i + 1 : i - 1]);
            }
            docs.Remove(d);
            gridHost.Controls.Remove(d.Main);
            d.Grid.Dispose();
            if (d.Surface != null) d.Surface.Dispose();
            tabs.Invalidate();
            ActiveChanged();
        }

        void CloseMany(List<Doc> list)
        {
            foreach (var d in list)
            {
                if (!docs.Contains(d)) continue;
                CloseDoc(d);
                if (docs.Contains(d)) return;   // Annulla alla domanda "Salvare?": si ferma lì
            }
        }

        void ShowTabMenu(Doc d, Point pt)
        {
            tabMenu.Items.Clear();
            int i = docs.IndexOf(d);
            var others = Mi(L.T("Chiudi le altre schede", "Close other tabs"), Keys.None, () => CloseMany(docs.Where(x => x != d).ToList()));
            others.Enabled = docs.Count > 1;
            var right = Mi(L.T("Chiudi le schede a destra", "Close tabs to the right"), Keys.None, () => CloseMany(docs.Skip(docs.IndexOf(d) + 1).ToList()));
            right.Enabled = i < docs.Count - 1;
            var close = Mi(L.T("Chiudi", "Close"), Keys.None, () => CloseDoc(d), "Ctrl+W");
            var rename = Mi(L.T("Rinomina…", "Rename…"), Keys.None, () => RenameDoc(d));
            rename.ShortcutKeyDisplayString = L.T("doppio clic", "double-click");
            tabMenu.Items.AddRange(new ToolStripItem[] { Mi(L.T("Nuova scheda", "New tab"), Keys.None, () => NewDoc(null)), rename, new ToolStripSeparator(), close, others, right });
            tabMenu.Show(tabs, pt);
        }

        // Rinomina: una casella sopra il titolo della scheda; Invio o clic altrove conferma, Esc annulla.
        // Per una scheda mai salvata è il nome proposto quando la si salva; per un file cambia solo il nome
        // della scheda (il file resta com'è) e, lasciato vuoto, torna il nome del file.
        TextBox renameBox;

        void RenameDoc(Doc d)
        {
            if (d == null) return;
            if (renameBox != null) renameBox.Parent.Focus();   // ne chiude un'altra già aperta
            Activate(d);
            var r = tabs.TitleBounds(d);
            var box = new TextBox { Text = d.Title, Font = tabs.Font, BorderStyle = BorderStyle.FixedSingle };
            box.Bounds = new Rectangle(r.X, r.Y + (r.Height - box.PreferredHeight) / 2, Math.Max(r.Width, 120), box.PreferredHeight);
            renameBox = box;
            bool done = false;
            Action<bool> finish = ok =>
            {
                if (done) return;
                done = true;
                string t = box.Text.Trim();
                if (ok && docs.Contains(d))
                {
                    if (d.Path == null) { if (t.Length > 0) d.Name = t; }
                    else d.Caption = t.Length == 0 || t == Path.GetFileName(d.Path) ? null : t;
                    UpdateTitle(d);
                }
                renameBox = null;
                BeginInvoke((MethodInvoker)delegate { tabs.Controls.Remove(box); box.Dispose(); FocusGrid(); });
            };
            box.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; finish(true); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; finish(false); }
            };
            box.LostFocus += delegate { finish(true); };
            tabs.Controls.Add(box);
            box.Focus();
            // per un file si seleziona il nome senza l'estensione
            int dot = d.Caption == null && d.Path != null ? box.Text.LastIndexOf('.') : -1;
            box.Select(0, dot > 0 ? dot : box.TextLength);
        }

        // Elenco delle schede, quando non ci stanno tutte nella barra
        void ShowTabList()
        {
            listMenu.Items.Clear();
            foreach (var d in docs)
            {
                var doc = d;
                var mi = Mi((d.Dirty ? "● " : "") + d.Title.Replace("&", "&&"), Keys.None, () => Activate(doc));
                mi.Checked = d == active;
                listMenu.Items.Add(mi);
            }
            var p = tabs.ListMenuLocation;
            listMenu.Show(tabs, p, ToolStripDropDownDirection.BelowLeft);
        }

        // Esc ferma l'assistente; Ctrl+Tab / Ctrl+Maiusc+Tab e Ctrl+PagGiù / Ctrl+PagSu: scheda successiva / precedente
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape && askCts != null) { StopAi(); return true; }   // ferma l'assistente
            int dir = keyData == (Keys.Control | Keys.Tab) || keyData == (Keys.Control | Keys.PageDown) ? 1
                    : keyData == (Keys.Control | Keys.Shift | Keys.Tab) || keyData == (Keys.Control | Keys.PageUp) ? -1 : 0;
            if (dir != 0 && docs.Count > 1)
            {
                int i = docs.IndexOf(active);
                Activate(docs[(i + dir + docs.Count) % docs.Count]);
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            foreach (var d in docs.ToList())
                if (!AskSave(d)) { e.Cancel = true; return; }
            StopHands();     // MainForm.Hands.cs
            StopAi();
            LocalAi.Instance.Stop();
            Settings.Save();
            base.OnFormClosing(e);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            // Aggiornamento scaricato e verificato: si installa adesso, in silenzio (i fogli sono già stati salvati o scartati)
            if (Program.Primary) Updater.InstallOnExit();
            base.OnFormClosed(e);
        }

        void UpdateTitle(Doc d)
        {
            if (d == null) return;
            tabs.Invalidate();
            if (d == active) Text = d.Title + (d.Dirty ? " •" : "") + " - CorbolCalc";
        }

        void ActiveChanged()
        {
            var d = active;
            if (d == null) return;
            UpdateTitle(d);
            UpdateCellBar();
            UpdateStats();
        }

        void Msg(string s) { stMsg.Text = s; }

        // ---------- griglia ----------

        const int DefaultWidth = 90;

        DataGridView NewGrid(Doc d)
        {
            var g = new DataGridView
            {
                Dock = DockStyle.Fill,
                VirtualMode = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = d.Page == null,     // nelle tabelle del foglio libero l'altezza viene dal carattere
                AllowUserToOrderColumns = false,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2,
                BorderStyle = BorderStyle.None,
                BackgroundColor = SystemColors.Window,
                GridColor = Color.FromArgb(218, 220, 224),
                RowHeadersWidth = 56,
                RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 24,
                ClipboardCopyMode = DataGridViewClipboardCopyMode.Disable,
                ShowCellToolTips = true,
                StandardTab = false,
                EnableHeadersVisualStyles = false,
            };
            typeof(DataGridView).GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(g, true, null);
            g.RowTemplate.Height = 22;
            g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(204, 228, 247);
            g.DefaultCellStyle.SelectionForeColor = Color.Black;
            g.DefaultCellStyle.Padding = new Padding(2, 0, 2, 0);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 244, 246);
            g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(243, 244, 246);
            g.RowHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 244, 246);
            g.RowHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(243, 244, 246);

            EnsureSize(d, g, Math.Max(d.Sheet.UsedRows + 50, 200), Math.Max(d.Sheet.UsedCols + 4, 26));
            d.TallRows.Clear();
            FitRows(d, g);

            g.Tag = (Func<int, int, Range?>)((r, c) => d.Sheet.Merges.Count == 0 ? null : d.Sheet.MergeAt(r, c));   // per GridCell
            g.CellValueNeeded += (s, e) =>
            {
                if (e.RowIndex == d.EditRow && e.ColumnIndex == d.EditCol) e.Value = d.Sheet.Raw(e.RowIndex, e.ColumnIndex);
                else e.Value = d.Sheet.Display(e.RowIndex, e.ColumnIndex);
            };
            g.CellBeginEdit += (s, e) => { d.EditRow = e.RowIndex; d.EditCol = e.ColumnIndex; };
            g.CellValuePushed += (s, e) =>
            {
                string raw = e.Value == null ? "" : e.Value.ToString();
                if (raw == d.Sheet.Raw(e.RowIndex, e.ColumnIndex)) return;
                Change(d, false, () => SetTyped(d, e.RowIndex, e.ColumnIndex, raw));
            };
            g.CellEndEdit += (s, e) =>
            {
                d.EditRow = d.EditCol = -1;
                g.InvalidateCell(e.ColumnIndex, e.RowIndex);
                UpdateCellBar();
            };
            g.CellFormatting += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
                CellLook(d, g, e.RowIndex, e.ColumnIndex, e.CellStyle);
            };
            g.CellToolTipTextNeeded += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
                object v;
                try { v = d.Sheet.Value(e.RowIndex, e.ColumnIndex); } catch (CalcError) { v = null; }
                var ev = v as ErrorValue;
                if (ev != null) e.ToolTipText = ErrorHelp(ev.Code);
            };
            g.CellPainting += (s, e) =>
            {
                if (e.ColumnIndex >= 0 && e.RowIndex >= 0) { PaintBorders(d, g, e); return; }
                if (e.ColumnIndex != -1 || e.RowIndex < 0) return;
                e.PaintBackground(e.CellBounds, false);
                TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(CultureInfo.InvariantCulture), g.Font, e.CellBounds, Color.FromArgb(75, 85, 99),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                e.Handled = true;
            };
            g.CurrentCellChanged += (s, e) => { MergeCurrentCellChanged(d, g); if (d == active) UpdateCellBar(); };
            g.MouseUp += (s, e) => ExtendSelectionToMerges(d, g);
            g.SelectionChanged += (s, e) =>
            {
                if (d.Sheet.Merges.Count > 0) g.Invalidate();   // un'area unita si disegna intera: anche le celle non toccate
                if (d == active) UpdateStats();
            };
            g.Scroll += (s, e) =>
            {
                if (e.ScrollOrientation == ScrollOrientation.VerticalScroll && g.FirstDisplayedScrollingRowIndex + g.DisplayedRowCount(true) + 20 >= g.RowCount)
                    EnsureSize(d, g, g.RowCount + 200, 0);
                if (e.ScrollOrientation == ScrollOrientation.HorizontalScroll && g.FirstDisplayedScrollingColumnIndex + g.DisplayedColumnCount(true) + 3 >= g.ColumnCount)
                    EnsureSize(d, g, 0, g.ColumnCount + 10);
            };
            g.ColumnWidthChanged += (s, e) =>
            {
                int c = e.Column.Index;
                int old;
                if (d.Sheet.ColWidths.TryGetValue(c, out old) ? old == e.Column.Width : e.Column.Width == DefaultWidth) return;
                d.Sheet.ColWidths[c] = e.Column.Width;
                d.Dirty = true;
                UpdateTitle(d);
            };
            g.RowHeightChanged += (s, e) =>
            {
                if (fittingRows || d.Page != null) return;
                int r = e.Row.Index, h = e.Row.Height, old;
                if (d.Sheet.RowHeights.TryGetValue(r, out old) && old == h) return;
                d.Sheet.RowHeights[r] = h;
                d.TallRows.Add(r);
                d.Dirty = true;
                UpdateTitle(d);
            };
            g.RowDividerDoubleClick += (s, e) =>
            {
                // doppio clic sul bordo del numero di riga: torna all'altezza automatica
                if (d.Page != null || e.RowIndex < 0) return;
                e.Handled = true;
                if (!d.Sheet.RowHeights.Remove(e.RowIndex)) return;
                d.Dirty = true;
                FitRows(d, g);
                UpdateTitle(d);
            };
            g.KeyDown += (s, e) => { if (!ShiftArrow(d, g, e)) GridKeyDown(d, e); };
            g.KeyUp += (s, e) => { if (e.Shift && !g.IsCurrentCellInEditMode && (e.KeyCode == Keys.Home || e.KeyCode == Keys.End || e.KeyCode == Keys.PageUp || e.KeyCode == Keys.PageDown || (e.KeyCode >= Keys.Left && e.KeyCode <= Keys.Down))) ExtendSelectionToMerges(d, g); };
            g.ColumnHeaderMouseClick += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                CommitEdit(d);
                Select(d, new Range(0, e.ColumnIndex, Math.Max(0, d.Sheet.UsedRows - 1), e.ColumnIndex));
            };
            g.RowHeaderMouseClick += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                CommitEdit(d);
                Select(d, new Range(e.RowIndex, 0, e.RowIndex, Math.Max(0, d.Sheet.UsedCols - 1)));
            };
            g.DataError += (s, e) => { e.ThrowException = false; };
            return g;
        }

        static string ErrorHelp(string code)
        {
            switch (code)
            {
                case "#DIV/0!": return L.T("Divisione per zero", "Division by zero");
                case "#VALUE!": return L.T("Un valore non è del tipo giusto (per esempio testo dove serve un numero)", "A value has the wrong type (e.g. text where a number is needed)");
                case "#REF!": return L.T("Riferimento a una cella che non esiste più", "Reference to a cell that no longer exists");
                case "#NAME?": return L.T("Funzione sconosciuta", "Unknown function");
                case "#N/A": return L.T("Valore non trovato o argomenti sbagliati", "Value not found or wrong arguments");
                case "#NUM!": return L.T("Risultato non valido (troppo grande o impossibile)", "Invalid result (too large or impossible)");
                case "#CIRC!": return L.T("Riferimento circolare: la formula dipende da se stessa", "Circular reference: the formula depends on itself");
                case "#ERR!": return L.T("Formula scritta in modo non valido", "The formula is not written correctly");
                case Units.Error: return L.T("Unità di misura che non si possono combinare (per esempio chili più euro)", "Units that cannot be combined (e.g. kilograms plus euros)");
                case "#AI!": return L.T("L'assistente non ha risposto: vedi la barra di stato", "The assistant did not answer: see the status bar");
                case Sheet.Pending: return L.T("L'assistente sta preparando la risposta", "The assistant is preparing the answer");
            }
            return code;
        }

        void EnsureSize(Doc d, DataGridView g, int rows, int cols)
        {
            if (cols > g.ColumnCount)
            {
                cols = Math.Min(cols, Sheet.MaxCols);
                var list = new List<DataGridViewColumn>();
                for (int c = g.ColumnCount; c < cols; c++)
                {
                    int w;
                    if (!d.Sheet.ColWidths.TryGetValue(c, out w)) w = DefaultWidth;
                    list.Add(new DataGridViewTextBoxColumn { CellTemplate = new GridCell(), HeaderText = Sheet.ColName(c), SortMode = DataGridViewColumnSortMode.NotSortable, Width = w, FillWeight = 1, MinimumWidth = 8 });
                }
                g.Columns.AddRange(list.ToArray());
            }
            if (rows > g.RowCount)
            {
                g.RowCount = Math.Min(rows, Sheet.MaxRows);
                if (d.Sheet.RowHeights.Count > 0) FitRows(d, g);     // le righe nuove con un'altezza scelta
            }
        }

        // Dopo una modifica: righe/colonne sufficienti, larghezze, griglia ridisegnata, titolo
        void RefreshDoc(Doc d, bool widths)
        {
            var g = d.Grid;
            EnsureSize(d, g, d.Sheet.UsedRows + 50, d.Sheet.UsedCols + 4);
            if (widths)
                foreach (DataGridViewColumn col in g.Columns)
                {
                    int w;
                    if (!d.Sheet.ColWidths.TryGetValue(col.Index, out w)) w = DefaultWidth;
                    if (col.Width != w) col.Width = w;
                }
            FitRows(d, g);
            g.Invalidate();
            if (d.Page != null) d.View.Invalidate();
            UpdateTitle(d);
            if (d == active) { UpdateCellBar(); UpdateStats(); }
        }

        // Una modifica = un passo di annulla
        void Change(Doc d, bool wholeSheet, Action a)
        {
            d.Sheet.Begin(wholeSheet);
            try { a(); }
            finally { d.Sheet.End(); }
            d.Dirty = true;
            RefreshDoc(d, wholeSheet);
        }

        // Testo scritto dall'utente: una data diventa un numero con il formato data, come in Excel
        void SetTyped(Doc d, int r, int c, string raw)
        {
            double n;
            DateTime dt;
            var x = d.Sheet.Get(r, c);
            if (raw.Length > 0 && !Formula.IsFormula(raw) && raw[0] != '\'' && !Num.TryParse(raw, out n) &&
                System.Text.RegularExpressions.Regex.IsMatch(raw.Trim(), @"^\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}$") &&
                DateTime.TryParse(raw.Trim(), CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
            {
                d.Sheet.SetRaw(r, c, Num.ToRaw(dt.ToOADate()));
                if (x == null || x.Format == null || Num.DateFormat(x.Format) == null) d.Sheet.SetFormat(r, c, "dd/mm/yyyy");
                return;
            }
            d.Sheet.SetRaw(r, c, raw);
        }

        void CommitEdit(Doc d)
        {
            if (d != null && d.Grid.IsCurrentCellInEditMode) d.Grid.EndEdit();
        }

        Range Sel(Doc d)
        {
            var g = d.Grid;
            var cur = g.CurrentCell;
            if (g.SelectedCells.Count == 0)
                return cur == null ? new Range(0, 0, 0, 0) : new Range(cur.RowIndex, cur.ColumnIndex, cur.RowIndex, cur.ColumnIndex);
            int r1 = int.MaxValue, c1 = int.MaxValue, r2 = -1, c2 = -1;
            foreach (DataGridViewCell x in g.SelectedCells)
            {
                r1 = Math.Min(r1, x.RowIndex); r2 = Math.Max(r2, x.RowIndex);
                c1 = Math.Min(c1, x.ColumnIndex); c2 = Math.Max(c2, x.ColumnIndex);
            }
            return new Range(r1, c1, r2, c2);
        }

        void Select(Doc d, Range g)
        {
            EnsureSize(d, d.Grid, g.R2 + 50, g.C2 + 4);
            var grid = d.Grid;
            grid.CurrentCell = grid[g.C1, g.R1];
            grid.ClearSelection();
            if ((long)g.Rows * g.Cols <= 20000)
                for (int r = g.R1; r <= g.R2; r++)
                    for (int c = g.C1; c <= g.C2; c++) grid[c, r].Selected = true;
        }

        void UpdateCellBar()
        {
            var d = active;
            cellFont.Visible = cellSize.Visible = d != null && d.Page == null;    // il foglio libero ha le sue, nella barra
            if (PageMode(d))
            {
                // foglio libero: la posizione e il testo dell'elemento scelto
                var it = d.View.Selected;
                if (!nameBox.Focused) nameBox.Text = it == null ? "" : PageDoc.Address(it.X, d.Page.LocalY(it));
                if (!formulaBox.Focused) formulaBox.Text = it == null ? "" : !it.IsText ? it.Name : Rich.Strip(it.Text).Replace("\n", " ⏎ ");
                formulaBox.ReadOnly = it == null || !it.IsText || it.Text.IndexOf('\n') >= 0;
                return;
            }
            formulaBox.ReadOnly = false;
            if (d == null || d.Grid.CurrentCell == null) { nameBox.Text = ""; formulaBox.Text = ""; return; }
            var cc = d.Grid.CurrentCell;
            nameBox.Text = Sheet.Address(cc.RowIndex, cc.ColumnIndex);
            if (!formulaBox.Focused) formulaBox.Text = d.Sheet.Raw(cc.RowIndex, cc.ColumnIndex);
            ShowCellFont();
        }

        // ---------- carattere delle celle ----------

        void ShowCellFont()
        {
            var d = active;
            if (d == null || d.Page != null || cellFont.DroppedDown || cellSize.DroppedDown) return;
            var x = CurrentCellData();
            cellFont.Text = x != null && x.Font != null ? x.Font : "Segoe UI";
            cellSize.Text = (x != null && x.Size != 0 ? x.Size : Cell.NormalSize).ToString("0.##");
            NoSelection(cellFont);
            NoSelection(cellSize);
        }

        void SetCellFont(string typed)
        {
            string f = PageDoc.FindFont(typed, true);
            if (f == null) { Msg(L.F("Carattere non trovato: {0}", "Font not found: {0}", typed)); return; }
            EachSelected(L.T("Selezione troppo grande da formattare (al massimo 100.000 celle)", "Selection too large to format (100,000 cells at most)"), (s, r, c) => s.SetFont(r, c, f));
        }

        void SetCellSize(string typed)
        {
            double pt;
            if (!double.TryParse(typed.Replace(',', '.'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out pt) || pt <= 0) return;
            pt = Math.Max(5, Math.Min(120, pt));
            if (pt == Cell.NormalSize) pt = 0;
            EachSelected(L.T("Selezione troppo grande da formattare (al massimo 100.000 celle)", "Selection too large to format (100,000 cells at most)"), (s, r, c) => s.SetSize(r, c, pt));
        }

        // Il carattere di una cella. La griglia scrive più piccolo del foglio stampato: i punti si riducono in proporzione
        Font CellFont(DataGridView g, Cell x)
        {
            return CellFont(g.Font, x.Bold, x.Italic, x.Font, x.Size);
        }

        // Alza le righe con caratteri grandi e riabbassa quelle che non ne hanno più
        void FitRows(Doc d, DataGridView g)
        {
            if (d.Page != null) return;
            var need = new Dictionary<int, int>();
            foreach (var kv in d.Sheet.All)
            {
                var x = kv.Value;
                if (x.Size == 0 && x.Font == null) continue;
                int r = Sheet.KeyRow(kv.Key), old;
                if (r >= g.RowCount) continue;
                var m = d.Sheet.MergeAt(r, Sheet.KeyCol(kv.Key));
                if (m != null && m.Value.Rows > 1) continue;
                int h = CellFont(g, x).Height + 6;
                if (h > g.RowTemplate.Height && (!need.TryGetValue(r, out old) || h > old)) need[r] = h;
            }
            foreach (var kv in d.Sheet.RowHeights) if (kv.Key < g.RowCount) need[kv.Key] = Math.Max(4, kv.Value);   // l'altezza scelta vale più del carattere
            fittingRows = true;
            try
            {
                foreach (int r in d.TallRows.Where(r => !need.ContainsKey(r) && r < g.RowCount).ToList()) g.Rows[r].Height = g.RowTemplate.Height;
                foreach (var kv in need) if (RowHeight(g, kv.Key) != kv.Value) g.Rows[kv.Key].Height = kv.Value;
            }
            finally { fittingRows = false; }
            d.TallRows = new HashSet<int>(need.Keys);
        }

        bool fittingRows;       // le righe cambiate dal programma non sono altezze scelte dall'utente

        static int RowHeight(DataGridView g, int r) { return g.Rows.SharedRow(r).Height; }     // senza staccarla dalle righe condivise

        void UpdateStats()
        {
            var d = active;
            if (d == null) return;
            if (PageMode(d)) { stStats.Text = ""; return; }
            var g = d.Grid;
            int n = g.GetCellCount(DataGridViewElementStates.Selected);
            if (n < 2 || n > 200000) { stStats.Text = ""; return; }
            object sum = 0.0;
            bool mixed = false;
            int nums = 0, filled = 0;
            foreach (DataGridViewCell x in g.SelectedCells)
            {
                object v;
                try { v = d.Sheet.Value(x.RowIndex, x.ColumnIndex); } catch (CalcError) { v = null; }
                if (v == null) continue;
                filled++;
                if (!Units.IsNumber(v)) continue;
                nums++;
                if (mixed) continue;
                try { sum = Units.Add(sum, v, 1); } catch (CalcError) { mixed = true; }
            }
            if (nums == 0) { stStats.Text = filled > 0 ? L.F("Celle piene: {0}", "Count: {0}", filled) : ""; return; }
            if (mixed) { stStats.Text = L.F("Unità diverse   Celle piene: {0}", "Mixed units   Count: {0}", filled); return; }
            stStats.Text = L.F("Somma: {0}   Media: {1}   Celle piene: {2}", "Sum: {0}   Average: {1}   Count: {2}",
                Num.Format(sum, null), Num.Format(Units.Mul(sum, (double)nums, true), null), filled);
        }

        void NameBoxKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { UpdateCellBar(); FocusGrid(); e.SuppressKeyPress = true; return; }
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            var d = active;
            if (d == null) return;
            if (PageMode(d))
            {
                // scrivere una posizione sposta l'elemento
                var it = d.View.Selected;
                string to = nameBox.Text;
                bool ok = false;
                FocusGrid();
                if (it != null) d.View.Change(() => ok = PageVoice.MoveTo(d.Page, it, to));
                UpdateCellBar();
                if (ok) { d.View.Reveal(it); Msg(PageView.Where(d.Page, it)); }
                else Msg(L.F("\"{0}\" non è una posizione (esempi: B7, B7-E3)", "\"{0}\" is not a position (examples: B7, B7-E3)", to));
                return;
            }
            Range g;
            if (d.Sheet.ParseRange(nameBox.Text, out g)) { Select(d, g); FocusGrid(); }
            else Msg(L.F("\"{0}\" non è una cella (esempi: B7, A1:C9)", "\"{0}\" is not a cell (examples: B7, A1:C9)", nameBox.Text));
        }

        void FormulaBoxKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; UpdateCellBar(); FocusGrid(); }
            else if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; CommitFormulaBox(true); }
        }

        void CommitFormulaBox(bool moveDown)
        {
            var d = active;
            if (PageMode(d))
            {
                var it = d.View.Selected;
                string t = formulaBox.Text;
                if (!formulaBox.ReadOnly && it != null && it.IsText && t.Length > 0 && t != Rich.Strip(it.Text) && d.Page.Items.Contains(it)) d.View.Change(() => it.Text = Rich.Retype(it.Text, t));
                if (moveDown) FocusGrid();
                return;
            }
            if (d == null || d.Grid.CurrentCell == null) return;
            var cc = d.Grid.CurrentCell;
            int r = cc.RowIndex, c = cc.ColumnIndex;
            string raw = formulaBox.Text;
            if (raw != d.Sheet.Raw(r, c)) Change(d, false, () => SetTyped(d, r, c, raw));
            if (moveDown)
            {
                if (r + 1 < d.Grid.RowCount) d.Grid.CurrentCell = d.Grid[c, r + 1];
                FocusGrid();
            }
        }

        void FocusGrid()
        {
            var d = active;
            if (PageMode(d)) d.View.Focus();
            else if (d != null) d.Grid.Focus();
        }

        void GridKeyDown(Doc d, KeyEventArgs e)
        {
            Keys k = e.KeyData;
            bool handled = true;
            if (k == Keys.Delete) ClearSel();
            else if (k == (Keys.Control | Keys.C)) CopySel(false);
            else if (k == (Keys.Control | Keys.X)) CopySel(true);
            else if (k == (Keys.Control | Keys.V) || k == (Keys.Shift | Keys.Insert)) Paste();
            else if (k == (Keys.Control | Keys.Z)) Undo();
            else if (k == (Keys.Control | Keys.Y) || k == (Keys.Control | Keys.Shift | Keys.Z)) Redo();
            else if (k == (Keys.Control | Keys.D)) FillSel(true);
            else if (k == (Keys.Control | Keys.R)) FillSel(false);
            else if (k == (Keys.Control | Keys.B)) ToggleFontStyle(true);
            else if (k == (Keys.Control | Keys.I)) ToggleFontStyle(false);
            else handled = false;
            if (handled) { e.Handled = true; e.SuppressKeyPress = true; }
        }

        // Le voci del menu Modifica valgono anche nelle caselle di testo (barra della formula, assistente, cella in modifica)
        TextBoxBase FocusedText()
        {
            Control c = ActiveControl;
            while (c is ContainerControl && ((ContainerControl)c).ActiveControl != null) c = ((ContainerControl)c).ActiveControl;
            var d = active;
            if (d != null && d.Grid.IsCurrentCellInEditMode) return d.Grid.EditingControl as TextBoxBase;
            return c as TextBoxBase;
        }

        // ---------- modifica ----------

        void Undo()
        {
            var t = FocusedText();
            if (t != null) { t.Undo(); return; }
            var d = active;
            if (PageMode(d)) { d.View.Undo(); return; }
            if (d == null || !d.Sheet.CanUndo) return;
            d.Sheet.Undo();
            d.Dirty = true;
            RefreshDoc(d, true);
        }

        void Redo()
        {
            if (FocusedText() != null) return;
            var d = active;
            if (PageMode(d)) { d.View.Redo(); return; }
            if (d == null || !d.Sheet.CanRedo) return;
            d.Sheet.Redo();
            d.Dirty = true;
            RefreshDoc(d, true);
        }

        void ClearSel()
        {
            var t = FocusedText();
            if (t != null) { if (t.SelectionLength == 0 && t.SelectionStart < t.TextLength) t.Select(t.SelectionStart, 1); t.SelectedText = ""; return; }
            var d = active;
            if (d == null) return;
            if (PageMode(d)) { DeleteItem(d); return; }
            var g = Sel(d);
            Change(d, false, () => d.Sheet.Clear(g));
        }

        // Appunti interni: le celle copiate con le formule; fuori va il testo (TSV, come Excel)
        class Clip
        {
            public Range From; public Dictionary<long, Cell> Cells; public string Text; public bool Cut; public Doc Doc;
            public List<Range> Merges;      // aree unite tutte dentro la copia, relative alla sua cella in alto a sinistra
        }
        Clip clip;

        void CopySel(bool cut)
        {
            var t = FocusedText();
            if (t != null) { if (cut) t.Cut(); else t.Copy(); return; }
            var d = active;
            if (d == null) return;
            if (PageMode(d)) { CopyItem(d, cut); return; }
            var g = Sel(d);
            if ((long)g.Rows * g.Cols > 2000000) { Msg(L.T("Selezione troppo grande da copiare", "Selection too large to copy")); return; }
            var sb = new StringBuilder();
            var cells = new Dictionary<long, Cell>();
            for (int r = g.R1; r <= g.R2; r++)
            {
                for (int c = g.C1; c <= g.C2; c++)
                {
                    if (c > g.C1) sb.Append('\t');
                    string v = d.Sheet.Display(r, c);
                    if (v.IndexOfAny(new[] { '\t', '\n', '"' }) >= 0) v = "\"" + v.Replace("\"", "\"\"") + "\"";
                    sb.Append(v);
                    var x = d.Sheet.Get(r, c);
                    if (x != null) cells[Sheet.Key(r - g.R1, c - g.C1)] = x.Clone();
                }
                sb.Append("\r\n");
            }
            var merges = d.Sheet.Merges.Where(m => m.R1 >= g.R1 && m.R2 <= g.R2 && m.C1 >= g.C1 && m.C2 <= g.C2)
                                       .Select(m => new Range(m.R1 - g.R1, m.C1 - g.C1, m.R2 - g.R1, m.C2 - g.C1)).ToList();
            clip = new Clip { From = g, Cells = cells, Text = sb.ToString(), Cut = cut, Doc = d, Merges = merges };
            try { Clipboard.SetText(clip.Text.Length > 0 ? clip.Text : " "); } catch { }
            Msg(cut ? L.F("Tagliato {0}", "Cut {0}", g) : L.F("Copiato {0}", "Copied {0}", g));
        }

        void Paste()
        {
            var t = FocusedText();
            if (t != null) { t.Paste(); return; }
            var d = active;
            if (d == null) return;
            if (PageMode(d)) { PasteItem(d); return; }
            string text = null;
            try { if (Clipboard.ContainsText()) text = Clipboard.GetText(); } catch { }
            var g = Sel(d);
            if (clip != null && text != null && text.Replace("\r\n", "\n").TrimEnd() == clip.Text.Replace("\r\n", "\n").TrimEnd())
            {
                var c0 = clip;
                // una sola cella copiata su una selezione più grande: riempie tutta la selezione
                int rows = c0.From.Rows, cols = c0.From.Cols;
                int tr = rows == 1 && cols == 1 ? g.Rows : rows, tc = rows == 1 && cols == 1 ? g.Cols : cols;
                // una cella sola su un'area unita: va nell'area (nella cella in alto a sinistra), l'unione resta
                var gm = d.Sheet.MergeAt(g.R1, g.C1);
                if (rows == 1 && cols == 1 && gm != null && gm.Value.Equals(g)) tr = tc = 1;
                var target = new Range(g.R1, g.C1, g.R1 + tr - 1, g.C1 + tc - 1);
                bool cutHere = c0.Cut && c0.Doc == d;
                // le unioni cambiano solo in un passo di annulla che salva tutto il foglio
                bool merging = c0.Merges.Count > 0 || (tr * tc > 1 && d.Sheet.HasMergeIn(target));
                Change(d, merging, () =>
                {
                    if (cutHere)
                    {
                        // tagliare sposta anche formato, colori e celle unite
                        d.Sheet.Clear(c0.From);
                        foreach (var k in c0.Cells.Keys) d.Sheet.CopyStyle(c0.From.R1 + Sheet.KeyRow(k), c0.From.C1 + Sheet.KeyCol(k), null);
                        foreach (var m in c0.Merges) d.Sheet.Unmerge(new Range(c0.From.R1 + m.R1, c0.From.C1 + m.C1, c0.From.R1 + m.R2, c0.From.C1 + m.C2));
                    }
                    // incollando un blocco sopra celle unite, quelle unioni si dividono (niente valori nascosti sotto un'unione)
                    if (merging) d.Sheet.Unmerge(target);
                    for (int r = 0; r < tr; r++)
                        for (int c = 0; c < tc; c++)
                        {
                            Cell x;
                            c0.Cells.TryGetValue(Sheet.Key(r % rows, c % cols), out x);
                            int rr = g.R1 + r, cc = g.C1 + c;
                            string raw = x == null ? null : x.Raw;
                            if (!c0.Cut && Formula.IsFormula(raw)) raw = Formula.Move(raw, rr - (c0.From.R1 + r % rows), cc - (c0.From.C1 + c % cols));
                            d.Sheet.SetRaw(rr, cc, raw);
                            d.Sheet.CopyStyle(rr, cc, x);
                        }
                    foreach (var m in c0.Merges)
                        d.Sheet.Merge(new Range(g.R1 + m.R1, g.C1 + m.C1, g.R1 + m.R2, g.C1 + m.C2));
                });
                if (c0.Cut) clip = null;
                Select(d, target);
                d.Grid.Invalidate();
                return;
            }
            if (string.IsNullOrEmpty(text)) return;
            var table = text.IndexOf('\t') >= 0 || text.TrimEnd('\r', '\n').IndexOf('\n') >= 0
                ? FileIO.ParseCsv(text.EndsWith("\n") ? text : text + "\n", '\t')
                : new List<List<string>> { new List<string> { text.TrimEnd('\r', '\n') } };
            if (table.Count == 0) return;
            int h = table.Count, w = table.Max(x => x.Count);
            Change(d, false, () =>
            {
                for (int r = 0; r < h; r++)
                    for (int c = 0; c < w; c++)
                        SetTyped(d, g.R1 + r, g.C1 + c, c < table[r].Count ? table[r][c] : "");
            });
            Select(d, new Range(g.R1, g.C1, g.R1 + h - 1, g.C1 + w - 1));
        }

        // Ctrl+D / Ctrl+R: copia la prima riga (colonna) della selezione nelle altre, spostando i riferimenti delle formule
        void FillSel(bool down)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null) return;
            var g = Sel(d);
            if (down && g.Rows == 1 && g.R1 > 0) g = new Range(g.R1 - 1, g.C1, g.R2, g.C2);
            if (!down && g.Cols == 1 && g.C1 > 0) g = new Range(g.R1, g.C1 - 1, g.R2, g.C2);
            Change(d, false, () =>
            {
                if (down)
                    for (int c = g.C1; c <= g.C2; c++) FillFrom(d.Sheet, g.R1, c, g.R1 + 1, g.R2, c, c);
                else
                    for (int r = g.R1; r <= g.R2; r++) FillFrom(d.Sheet, r, g.C1, r, r, g.C1 + 1, g.C2);
            });
        }

        static void FillFrom(Sheet s, int sr, int sc, int r1, int r2, int c1, int c2)
        {
            var x = s.Get(sr, sc);
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                {
                    string raw = x == null ? null : x.Raw;
                    if (Formula.IsFormula(raw)) raw = Formula.Move(raw, r - sr, c - sc);
                    s.SetRaw(r, c, raw);
                    s.CopyStyle(r, c, x);
                }
        }

        void InsertDelete(bool rows, bool insert)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null) return;
            CommitEdit(d);
            var g = Sel(d);
            int at = rows ? g.R1 : g.C1, n = rows ? g.Rows : g.Cols;
            if (!rows && insert && d.Sheet.UsedCols + n > Sheet.MaxCols) return;
            Change(d, true, () => d.Sheet.Shift(rows, at, insert ? n : -n));
        }

        void SortActive(bool desc)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null || d.Grid.CurrentCell == null) return;
            CommitEdit(d);
            if (d.Sheet.UsedRows == 0) return;
            int col = d.Grid.CurrentCell.ColumnIndex;
            if (Sort(d, col, desc)) Msg(L.F("Ordinato per la colonna {0}", "Sorted by column {0}", Sheet.ColName(col)));
        }

        bool Sort(Doc d, int col, bool desc)
        {
            int first = d.Sheet.HasHeader() ? 1 : 0;
            var g = new Range(first, 0, Math.Max(first, d.Sheet.UsedRows - 1), Math.Max(0, Math.Max(d.Sheet.UsedCols, col + 1) - 1));
            if (d.Sheet.HasMergeIn(g))
            {
                MessageBox.Show(this, L.T("Non si può ordinare: tra le righe da ordinare ci sono celle unite. Dividile prima (Formato > Dividi celle).",
                                          "Cannot sort: there are merged cells among the rows to sort. Unmerge them first (Format > Unmerge cells)."),
                                L.T("Ordina", "Sort"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            Change(d, true, () => d.Sheet.Sort(g, col, desc));
            return true;
        }

        // ---------- colori delle celle ----------

        static readonly int[] FillColors =
        {
            0xFFF59D, 0xFFCC80, 0xEF9A9A, 0xF8BBD0, 0xCE93D8, 0x90CAF9, 0x80DEEA, 0xA5D6A7, 0xE6EE9C, 0xE0E0E0,
            0xFFEB3B, 0xFF9800, 0xF44336, 0xE91E63, 0x9C27B0, 0x2196F3, 0x00BCD4, 0x4CAF50, 0x8BC34A, 0x9E9E9E
        };
        static readonly int[] TextColors =
        {
            0xC62828, 0xEF6C00, 0xF9A825, 0x2E7D32, 0x00838F, 0x1565C0, 0x6A1B9A, 0xAD1457, 0x6D4C41, 0x757575, 0xFFFFFF
        };

        static string ColorName(int rgb)
        {
            switch (rgb)
            {
                case 0xFFF59D: return L.T("Giallo chiaro", "Light yellow");
                case 0xFFCC80: return L.T("Arancio chiaro", "Light orange");
                case 0xEF9A9A: return L.T("Rosso chiaro", "Light red");
                case 0xF8BBD0: return L.T("Rosa chiaro", "Light pink");
                case 0xCE93D8: return L.T("Viola chiaro", "Light purple");
                case 0x90CAF9: return L.T("Blu chiaro", "Light blue");
                case 0x80DEEA: return L.T("Azzurro chiaro", "Light cyan");
                case 0xA5D6A7: return L.T("Verde chiaro", "Light green");
                case 0xE6EE9C: return L.T("Lime chiaro", "Light lime");
                case 0xE0E0E0: return L.T("Grigio chiaro", "Light gray");
                case 0xFFEB3B: case 0xF9A825: return L.T("Giallo", "Yellow");
                case 0xFF9800: case 0xEF6C00: return L.T("Arancio", "Orange");
                case 0xF44336: case 0xC62828: return L.T("Rosso", "Red");
                case 0xE91E63: case 0xAD1457: return L.T("Rosa", "Pink");
                case 0x9C27B0: case 0x6A1B9A: return L.T("Viola", "Purple");
                case 0x2196F3: case 0x1565C0: return L.T("Blu", "Blue");
                case 0x00BCD4: case 0x00838F: return L.T("Azzurro", "Cyan");
                case 0x4CAF50: case 0x2E7D32: return L.T("Verde", "Green");
                case 0x8BC34A: return L.T("Lime", "Lime");
                case 0x9E9E9E: case 0x757575: return L.T("Grigio", "Gray");
                case 0x6D4C41: return L.T("Marrone", "Brown");
                case 0xFFFFFF: return L.T("Bianco", "White");
            }
            return "#" + rgb.ToString("X6");
        }

        static Color Blend(Color a, Color b)
        {
            return Color.FromArgb((a.R + b.R) / 2, (a.G + b.G) / 2, (a.B + b.B) / 2);
        }

        Bitmap Swatch(int rgb, bool text)
        {
            int sz = 16;
            var bmp = new Bitmap(sz, sz);
            using (var gr = Graphics.FromImage(bmp))
            using (var pen = new Pen(Color.FromArgb(160, 160, 160)))
            {
                var col = Color.FromArgb(255, Color.FromArgb(rgb));
                if (text)
                {
                    // una "A" del colore scelto (su fondo grigio se è chiara)
                    if (col.GetBrightness() > 0.85f) gr.Clear(Color.FromArgb(120, 120, 120));
                    using (var f = new Font("Segoe UI", 9f, FontStyle.Bold))
                        TextRenderer.DrawText(gr, "A", f, new Rectangle(0, 0, sz, sz), col, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                }
                else
                {
                    using (var br = new SolidBrush(col)) gr.FillRectangle(br, 1, 1, sz - 2, sz - 2);
                    gr.DrawRectangle(pen, 1, 1, sz - 3, sz - 3);
                }
            }
            return bmp;
        }

        // Sottomenu "Colore di sfondo" (fill) o "Colore del testo"
        ToolStripMenuItem ColorMenu(bool fill)
        {
            var m = new ToolStripMenuItem(fill ? L.T("Colore di &sfondo", "&Fill color") : L.T("Colore del &testo", "Te&xt color"));
            m.DropDownItems.Add("-");
            m.DropDownOpening += delegate
            {
                m.DropDownItems.Clear();
                m.DropDownItems.Add(Mi(fill ? L.T("&Nessun colore", "&No color") : L.T("&Automatico (nero)", "&Automatic (black)"), Keys.None, () => SetColor(fill, 0)));
                m.DropDownItems.Add(new ToolStripSeparator());
                foreach (int rgb in fill ? FillColors : TextColors)
                {
                    int argb = unchecked((int)0xFF000000) | rgb;
                    var it = Mi(ColorName(rgb), Keys.None, () => SetColor(fill, argb));
                    it.Image = Swatch(rgb, !fill);
                    m.DropDownItems.Add(it);
                }
                m.DropDownItems.Add(new ToolStripSeparator());
                m.DropDownItems.Add(Mi(L.T("&Altro colore…", "&More colors…"), Keys.None, () =>
                {
                    using (var dlg = new ColorDialog { FullOpen = true, AnyColor = true })
                    {
                        var x = CurrentCellData();
                        int cur = x == null ? 0 : fill ? x.Fill : x.Color;
                        if (cur != 0) dlg.Color = Color.FromArgb(cur);
                        if (dlg.ShowDialog(this) == DialogResult.OK) SetColor(fill, Color.FromArgb(255, dlg.Color).ToArgb());
                    }
                }));
            };
            return m;
        }

        Cell CurrentCellData()
        {
            var d = active;
            return d == null || d.Grid.CurrentCell == null ? null : d.Sheet.Get(d.Grid.CurrentCell.RowIndex, d.Grid.CurrentCell.ColumnIndex);
        }

        // ---------- allineamento ----------

        // Icona: quattro righe di testo allineate (0 automatico: righe corte a sinistra e a destra)
        static Bitmap AlignIcon(int align)
        {
            var bmp = new Bitmap(16, 16);
            using (var gr = Graphics.FromImage(bmp))
            using (var pen = new Pen(Color.FromArgb(55, 65, 81)))
            {
                int[] len = { 12, 8, 12, 6 };
                for (int i = 0; i < 4; i++)
                {
                    int y = 3 + i * 3, w = len[i];
                    int x = align == Cell.AlignCenter ? 2 + (12 - w) / 2 : align == Cell.AlignRight ? 14 - w : 2;
                    if (align == 0 && i % 2 == 1) x = 14 - w;
                    gr.DrawLine(pen, x, y, x + w - 1, y);
                }
            }
            return bmp;
        }

        ToolStripMenuItem AlignMenu()
        {
            var m = new ToolStripMenuItem(L.T("&Allineamento", "&Alignment"));
            var items = new List<ToolStripMenuItem>();
            Action<string, string, int> add = (it, en, a) =>
            {
                var mi = Mi(L.T(it, en), Keys.None, () => SetAlign(a));
                mi.Image = AlignIcon(a);
                mi.Tag = a;
                items.Add(mi);
                m.DropDownItems.Add(mi);
            };
            add("&Automatico (numeri a destra, testo a sinistra)", "&Automatic (numbers right, text left)", 0);
            m.DropDownItems.Add(new ToolStripSeparator());
            add("A &sinistra", "&Left", Cell.AlignLeft);
            add("Al &centro", "&Center", Cell.AlignCenter);
            add("A &destra", "&Right", Cell.AlignRight);
            m.DropDownOpening += delegate
            {
                var x = CurrentCellData();
                int cur = x == null ? 0 : x.Align;
                foreach (var mi in items) mi.Checked = (int)mi.Tag == cur;
            };
            return m;
        }

        void SetAlign(int align)
        {
            if (OnItem(it => { it.Align = align; EachCell(it, (s, r, c) => s.SetAlign(r, c, align)); })) return;
            EachSelected(L.T("Selezione troppo grande da formattare (al massimo 100.000 celle)", "Selection too large to format (100,000 cells at most)"),
                         (s, r, c) => s.SetAlign(r, c, align));
        }

        // Colori, carattere e allineamento di una cella (per la griglia e per le celle unite, disegnate a mano)
        void CellLook(Doc d, DataGridView g, int r, int c, DataGridViewCellStyle st)
        {
            var cx = d.Sheet.Get(r, c);
            if (cx != null && cx.Fill != 0)
            {
                var fill = Color.FromArgb(cx.Fill);
                st.BackColor = fill;
                st.SelectionBackColor = Blend(fill, g.DefaultCellStyle.SelectionBackColor);
            }
            if (cx != null && cx.Color != 0) st.ForeColor = st.SelectionForeColor = Color.FromArgb(cx.Color);
            if (cx != null && d.Page != null) { if (cx.Bold || cx.Italic) st.Font = CellFont(g.Font, cx.Bold, cx.Italic, null, 0); }    // nelle tabelle del foglio libero il carattere è di tutta la tabella
            else if (cx != null && (cx.Bold || cx.Italic || cx.Font != null || cx.Size != 0)) st.Font = CellFont(g, cx);
            if (r == d.EditRow && c == d.EditCol) return;
            object v;
            try { v = d.Sheet.Value(r, c); } catch (CalcError) { v = null; }
            if (Units.IsNumber(v)) st.Alignment = DataGridViewContentAlignment.MiddleRight;
            else if (v is bool) st.Alignment = DataGridViewContentAlignment.MiddleCenter;
            else if (v is ErrorValue)
            {
                st.Alignment = DataGridViewContentAlignment.MiddleCenter;
                bool pending = ((ErrorValue)v).Code == Sheet.Pending;
                st.ForeColor = pending ? Color.Gray : Color.FromArgb(185, 28, 28);
                st.SelectionForeColor = st.ForeColor;
            }
            if (cx != null && cx.Align != 0)   // allineamento scelto dall'utente: vale su quello automatico
                st.Alignment = cx.Align == Cell.AlignLeft ? DataGridViewContentAlignment.MiddleLeft
                             : cx.Align == Cell.AlignCenter ? DataGridViewContentAlignment.MiddleCenter : DataGridViewContentAlignment.MiddleRight;
        }

        // ---------- celle unite ----------

        // Una cella di un'area unita: ognuna disegna la sua parte dell'area intera (sfondo, testo della cella in alto
        // a sinistra, linee della griglia solo sul contorno), così l'area si vede come una cella sola anche scorrendo.
        void PaintMerged(Doc d, DataGridView g, DataGridViewCellPaintingEventArgs e, Range m)
        {
            int r = e.RowIndex, c = e.ColumnIndex;
            int x = e.CellBounds.X, w = 0;
            for (int i = m.C1; i < c; i++) x -= g.Columns[i].Width;
            for (int i = m.C1; i <= m.C2 && i < g.ColumnCount; i++) w += g.Columns[i].Width;
            int y = e.CellBounds.Y, height = 0;
            for (int i = m.R1; i < r; i++) y -= RowHeight(g, i);
            for (int i = m.R1; i <= m.R2 && i < g.RowCount; i++) height += RowHeight(g, i);
            var area = new Rectangle(x, y, w, height);

            var st = new DataGridViewCellStyle(g.DefaultCellStyle);
            CellLook(d, g, m.R1, m.C1, st);
            bool editing = d.EditRow == m.R1 && d.EditCol == m.C1;
            bool selected = IsSelected(g, m.R1, m.C1);
            var gr = e.Graphics;
            var saved = gr.Save();
            gr.SetClip(Rectangle.Intersect(e.CellBounds, e.ClipBounds));
            using (var back = new SolidBrush(selected ? st.SelectionBackColor : st.BackColor)) gr.FillRectangle(back, area);
            if (!editing)
            {
                var a = st.Alignment;
                var flags = TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis |
                            (a == DataGridViewContentAlignment.MiddleRight ? TextFormatFlags.Right : a == DataGridViewContentAlignment.MiddleCenter ? TextFormatFlags.HorizontalCenter : TextFormatFlags.Left);
                var text = new Rectangle(area.X + 2, area.Y, area.Width - 6, area.Height - 1);
                TextRenderer.DrawText(gr, d.Sheet.Display(m.R1, m.C1), st.Font ?? g.Font, text, selected ? st.SelectionForeColor : st.ForeColor, flags);
            }
            using (var pen = new Pen(g.GridColor))
            {
                gr.DrawLine(pen, area.Right - 1, area.Top, area.Right - 1, area.Bottom - 1);
                gr.DrawLine(pen, area.Left, area.Bottom - 1, area.Right - 1, area.Bottom - 1);
            }
            // la cella attiva: un contorno intorno a tutta l'area
            if (g.CurrentCell != null && g.CurrentCell.RowIndex == m.R1 && g.CurrentCell.ColumnIndex == m.C1 && g.Focused)
                ControlPaint.DrawFocusRectangle(gr, new Rectangle(area.X, area.Y, area.Width - 1, area.Height - 1));
            gr.Restore(saved);
            PaintBorderLines(d, g, e, m);
            e.Handled = true;
        }

        // Selezione di una cella senza "staccarla" dalle righe condivise della griglia
        static bool IsSelected(DataGridView g, int r, int c)
        {
            if (r >= g.RowCount || c >= g.ColumnCount) return false;
            return (g.Rows.SharedRow(r).Cells[c].GetInheritedState(r) & DataGridViewElementStates.Selected) != 0;
        }

        // Le frecce e i clic dentro un'area unita: si va sempre alla cella in alto a sinistra, e si seleziona tutta l'area;
        // da lì una freccia esce dall'area (come in Excel)
        void MergeCurrentCellChanged(Doc d, DataGridView g)
        {
            var cur = g.CurrentCell;
            if (cur == null) { d.PrevRow = d.PrevCol = -1; return; }
            int r = cur.RowIndex, c = cur.ColumnIndex;
            var m = d.Sheet.Merges.Count == 0 ? null : d.Sheet.MergeAt(r, c);
            int pr = d.PrevRow, pc = d.PrevCol;
            d.PrevRow = r; d.PrevCol = c;
            if (m == null) return;
            var mm = m.Value;
            if (r == mm.R1 && c == mm.C1)
            {
                // con la tastiera: tutta l'area selezionata (col mouse lo fa MouseUp, a clic finito)
                if (MouseButtons == MouseButtons.None && (ModifierKeys & Keys.Shift) == 0)
                    BeginInvoke((MethodInvoker)delegate { ExtendSelectionToMerges(d, g); });
                return;
            }
            if ((ModifierKeys & Keys.Shift) != 0) return;
            int tr = mm.R1, tc = mm.C1;
            bool fromInside = pr >= mm.R1 && pr <= mm.R2 && pc >= mm.C1 && pc <= mm.C2;
            if (fromInside && MouseButtons == MouseButtons.None)
            {
                // freccia (o Invio, Tab) dalla cella in alto a sinistra: si esce dall'altra parte
                if (r > pr) { tr = mm.R2 + 1; tc = pc; }
                else if (c > pc) { tr = pr; tc = mm.C2 + 1; }
            }
            if (tr >= g.RowCount) tr = g.RowCount - 1;
            if (tc >= g.ColumnCount) tc = g.ColumnCount - 1;
            BeginInvoke((MethodInvoker)delegate
            {
                try { if (g.CurrentCell != null && g.CurrentCell.RowIndex == r && g.CurrentCell.ColumnIndex == c) g.CurrentCell = g[tc, tr]; } catch { }
            });
        }

        // L'area allargata alle aree unite che tocca
        static Range WithMerges(Doc d, Range grown)
        {
            for (bool changed = true; changed; )
            {
                changed = false;
                foreach (var m in d.Sheet.Merges)
                {
                    if (m.R1 > grown.R2 || m.R2 < grown.R1 || m.C1 > grown.C2 || m.C2 < grown.C1) continue;
                    var u = new Range(Math.Min(grown.R1, m.R1), Math.Min(grown.C1, m.C1), Math.Max(grown.R2, m.R2), Math.Max(grown.C2, m.C2));
                    if (!u.Equals(grown)) { grown = u; changed = true; }
                }
            }
            return grown;
        }

        // Maiusc+freccia in un foglio con celle unite: la selezione cresce (o si restringe) a partire dalla cella dove è
        // cominciata, sempre con le aree unite intere. Senza celle unite ci pensa la griglia.
        bool ShiftArrow(Doc d, DataGridView g, KeyEventArgs e)
        {
            if (e.Modifiers != Keys.Shift || e.KeyCode < Keys.Left || e.KeyCode > Keys.Down) return false;
            if (d.Sheet.Merges.Count == 0 || g.CurrentCell == null || g.SelectedCells.Count > 20000) return false;
            var cur = WithMerges(d, Sel(d));
            int ar = g.CurrentCell.RowIndex, ac = g.CurrentCell.ColumnIndex;
            // dopo un trascinamento la cella attiva è l'ultima: quella di partenza la sa solo la griglia
            var fld = typeof(DataGridView).GetField("ptAnchorCell", BindingFlags.Instance | BindingFlags.NonPublic);
            if (fld != null)
            {
                var p = (Point)fld.GetValue(g);
                if (p.Y >= cur.R1 && p.Y <= cur.R2 && p.X >= cur.C1 && p.X <= cur.C2) { ar = p.Y; ac = p.X; }
            }
            var anchor = WithMerges(d, new Range(ar, ac, ar, ac));
            var next = cur;
            bool vert = e.KeyCode == Keys.Up || e.KeyCode == Keys.Down, forward = e.KeyCode == Keys.Down || e.KeyCode == Keys.Right;
            // prima si prova a restringere il lato opposto, se la selezione va oltre la partenza
            int extra = vert ? (forward ? anchor.R1 - cur.R1 : cur.R2 - anchor.R2) : (forward ? anchor.C1 - cur.C1 : cur.C2 - anchor.C2);
            for (int k = 1; k <= extra && next.Equals(cur); k++)
                next = WithMerges(d, vert ? (forward ? new Range(cur.R1 + k, cur.C1, cur.R2, cur.C2) : new Range(cur.R1, cur.C1, cur.R2 - k, cur.C2))
                                          : (forward ? new Range(cur.R1, cur.C1 + k, cur.R2, cur.C2) : new Range(cur.R1, cur.C1, cur.R2, cur.C2 - k)));
            if (next.Equals(cur))
                next = WithMerges(d, new Range(Math.Max(0, cur.R1 - (vert && !forward ? 1 : 0)), Math.Max(0, cur.C1 - (!vert && !forward ? 1 : 0)),
                    Math.Min(Sheet.MaxRows - 1, cur.R2 + (vert && forward ? 1 : 0)), Math.Min(Sheet.MaxCols - 1, cur.C2 + (!vert && forward ? 1 : 0))));
            e.Handled = e.SuppressKeyPress = true;
            if ((long)next.Rows * next.Cols > 20000) return true;
            EnsureSize(d, g, next.R2 + 50, next.C2 + 4);
            if (g.CurrentCell.RowIndex != anchor.R1 || g.CurrentCell.ColumnIndex != anchor.C1) g.CurrentCell = g[anchor.C1, anchor.R1];
            for (int r = Math.Min(cur.R1, next.R1); r <= Math.Max(cur.R2, next.R2); r++)
                for (int c = Math.Min(cur.C1, next.C1); c <= Math.Max(cur.C2, next.C2); c++)
                {
                    bool on = r >= next.R1 && r <= next.R2 && c >= next.C1 && c <= next.C2;
                    if (g[c, r].Selected != on) g[c, r].Selected = on;
                }
            // si vede il lato che si è mosso
            try
            {
                int top = g.FirstDisplayedScrollingRowIndex, left = g.FirstDisplayedScrollingColumnIndex;
                int rows = Math.Max(1, g.DisplayedRowCount(false)), cols = Math.Max(1, g.DisplayedColumnCount(false));
                int er = next.R2 != cur.R2 ? next.R2 : next.R1, ec = next.C2 != cur.C2 ? next.C2 : next.C1;
                if (vert && er < top) g.FirstDisplayedScrollingRowIndex = er;
                else if (vert && er >= top + rows) g.FirstDisplayedScrollingRowIndex = er - rows + 1;
                if (!vert && ec < left) g.FirstDisplayedScrollingColumnIndex = ec;
                else if (!vert && ec >= left + cols) g.FirstDisplayedScrollingColumnIndex = ec - cols + 1;
            }
            catch { }
            return true;
        }

        // Cella della griglia: in un'area unita la casella dove si scrive è grande quanto tutta l'area
        class GridCell : DataGridViewTextBoxCell
        {
            public override Rectangle PositionEditingPanel(Rectangle cellBounds, Rectangle cellClip, DataGridViewCellStyle cellStyle,
                bool singleVerticalBorderAdded, bool singleHorizontalBorderAdded, bool isFirstDisplayedColumn, bool isFirstDisplayedRow)
            {
                var at = DataGridView == null ? null : DataGridView.Tag as Func<int, int, Range?>;
                var m = at == null ? null : at(RowIndex, ColumnIndex);
                if (m != null)
                {
                    int w = cellBounds.Width, h = cellBounds.Height;
                    for (int c = ColumnIndex + 1; c <= m.Value.C2 && c < DataGridView.ColumnCount; c++) w += DataGridView.Columns[c].Width;
                    for (int r = RowIndex + 1; r <= m.Value.R2 && r < DataGridView.RowCount; r++) h += RowHeight(DataGridView, r);
                    var inside = DataGridView.DisplayRectangle;
                    cellClip = new Rectangle(cellClip.X, cellClip.Y, Math.Max(cellClip.Width, Math.Min(cellBounds.X + w, inside.Right) - cellClip.X),
                                             Math.Max(cellClip.Height, Math.Min(cellBounds.Y + h, inside.Bottom) - cellClip.Y));
                    cellBounds = new Rectangle(cellBounds.X, cellBounds.Y, w, h);
                }
                return base.PositionEditingPanel(cellBounds, cellClip, cellStyle, singleVerticalBorderAdded, singleHorizontalBorderAdded, isFirstDisplayedColumn, isFirstDisplayedRow);
            }
        }

        // La selezione si allarga fino a comprendere per intero le aree unite che tocca (come in Excel)
        void ExtendSelectionToMerges(Doc d, DataGridView g)
        {
            if (d.Sheet.Merges.Count == 0 || g.CurrentCell == null || g.SelectedCells.Count > 20000) return;
            var grown = WithMerges(d, Sel(d));
            if ((long)grown.Rows * grown.Cols > 20000) return;
            for (int i = grown.R1; i <= grown.R2 && i < g.RowCount; i++)
                for (int j = grown.C1; j <= grown.C2 && j < g.ColumnCount; j++)
                    if (!g[j, i].Selected) g[j, i].Selected = true;
        }

        // Formato > Unisci: center = "Unisci e centra"
        // Larghezza delle colonne e altezza delle righe scelte, in millimetri (nel foglio libero: l'elemento scelto)
        void CellSizeDialog()
        {
            var d = active;
            if (d == null) return;
            if (PageMode(d)) { ItemSizeDialog(d); return; }
            CommitEdit(d);
            var g = d.Grid;
            var sel = Sel(d);
            if (sel.R2 >= g.RowCount || sel.C2 >= g.ColumnCount) return;
            bool rows = d.Page == null;      // nelle tabelle del foglio libero l'altezza viene dal carattere
            Func<int, double> mm = px => px * 25.4 / 96;
            string cols = sel.C1 == sel.C2 ? Sheet.ColName(sel.C1) : Sheet.ColName(sel.C1) + "–" + Sheet.ColName(sel.C2);
            string rws = sel.R1 == sel.R2 ? (sel.R1 + 1).ToString(CultureInfo.CurrentCulture) : (sel.R1 + 1) + "–" + (sel.R2 + 1);
            string info = rows ? L.F("Colonne {0}, righe {1}.", "Columns {0}, rows {1}.", cols, rws) : L.F("Colonne {0}.", "Columns {0}.", cols);
            info += "\n" + L.T("Anche trascinando il bordo delle lettere delle colonne o dei numeri delle righe; doppio clic sul bordo per adattare.", "You can also drag the edge of the column letters or row numbers; double-click the edge to fit.");
            using (var f = new SizeDialog(L.T("Dimensioni di righe e colonne", "Row and column size"), info,
                mm(g.Columns[sel.C1].Width), false, L.T("Adatta al contenuto", "Fit to content"),
                rows ? mm(RowHeight(g, sel.R1)) : (double?)null, !d.Sheet.RowHeights.ContainsKey(sel.R1), L.T("Automatica (secondo il carattere)", "Automatic (from the font)"), uiScale))
            {
                if (f.ShowDialog(this) != DialogResult.OK || (f.NewWidth == null && f.NewHeight == null)) return;
                Change(d, true, () =>
                {
                    if (f.NewWidth != null)
                        for (int c = sel.C1; c <= sel.C2; c++)
                        {
                            int px;
                            if (double.IsNaN(f.NewWidth.Value))
                            {
                                g.AutoResizeColumn(c, DataGridViewAutoSizeColumnMode.AllCells);
                                px = Math.Max(30, g.Columns[c].Width + 4);
                            }
                            else px = Math.Max(8, (int)Math.Round(f.NewWidth.Value * 96 / 25.4));
                            if (px == DefaultWidth) d.Sheet.ColWidths.Remove(c); else d.Sheet.ColWidths[c] = px;
                        }
                    if (f.NewHeight != null && rows)
                        for (int r = sel.R1; r <= sel.R2 && r - sel.R1 < 100000; r++)
                        {
                            if (double.IsNaN(f.NewHeight.Value)) d.Sheet.RowHeights.Remove(r);
                            else d.Sheet.RowHeights[r] = Math.Max(4, (int)Math.Round(f.NewHeight.Value * 96 / 25.4));
                        }
                });
            }
        }

        void MergeSel(bool center)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null) return;
            CommitEdit(d);
            var g = Sel(d);
            if (g.Rows == 1 && g.Cols == 1) { Msg(L.T("Seleziona almeno due celle da unire", "Select at least two cells to merge")); return; }
            if ((long)g.Rows * g.Cols > 100000) { Msg(L.T("Area troppo grande da unire", "Area too large to merge")); return; }
            int lost = d.Sheet.ValuesLostByMerge(g);
            if (lost > 0 && MessageBox.Show(this,
                    L.F("Unendo le celle resta solo il contenuto della cella in alto a sinistra ({0}): gli altri {1} valori vengono cancellati.\n\nUnire lo stesso? (Ctrl+Z annulla)",
                        "Merging keeps only the content of the top-left cell ({0}): the other {1} values are deleted.\n\nMerge anyway? (Ctrl+Z undoes it)",
                        Sheet.Address(g.R1, g.C1), lost),
                    L.T("Unisci celle", "Merge cells"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            Change(d, true, () =>
            {
                d.Sheet.Merge(g);
                if (center) d.Sheet.SetAlign(g.R1, g.C1, Cell.AlignCenter);
            });
            Select(d, g);
            d.Grid.Invalidate();
        }

        void UnmergeSel()
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null) return;
            CommitEdit(d);
            var g = Sel(d);
            if (!d.Sheet.HasMergeIn(g)) { Msg(L.T("Nella selezione non ci sono celle unite", "There are no merged cells in the selection")); return; }
            Change(d, true, () => d.Sheet.Unmerge(g));
            d.Grid.Invalidate();
        }

        // ---------- bordi ----------

        // La linea tra due celle si disegna sulla linea della griglia in basso e a destra della cella di sopra / di sinistra,
        // prendendo il bordo di una delle due; sopra e a sinistra solo per la prima riga o colonna visibile.
        void PaintBorders(Doc d, DataGridView g, DataGridViewCellPaintingEventArgs e)
        {
            if (d.Sheet.Merges.Count > 0)
            {
                var m = d.Sheet.MergeAt(e.RowIndex, e.ColumnIndex);
                if (m != null) { PaintMerged(d, g, e, m.Value); return; }
            }
            if (PaintBorderLines(d, g, e, null)) e.Handled = true;
        }

        // Le linee dei bordi della cella; in un'area unita solo quelle sul contorno. false = nessun bordo (non disegna niente)
        bool PaintBorderLines(Doc d, DataGridView g, DataGridViewCellPaintingEventArgs e, Range? merge)
        {
            int r = e.RowIndex, c = e.ColumnIndex;
            var s = d.Sheet;
            var me = s.Get(r, c);
            var below = s.Get(r + 1, c);
            var right = s.Get(r, c + 1);
            Func<Cell, int, int> b = (x, side) => x == null ? 0 : x.Border(side);
            var m = merge ?? new Range(r, c, r, c);
            int bottom = r == m.R2 ? Math.Max(b(me, Sheet.Bottom), b(below, Sheet.Top)) : 0;
            int rgt = c == m.C2 ? Math.Max(b(me, Sheet.Right), b(right, Sheet.Left)) : 0;
            int top = 0, left = 0;
            if (r == m.R1 && (r == 0 || r == g.FirstDisplayedScrollingRowIndex)) top = Math.Max(b(me, Sheet.Top), r == 0 ? 0 : b(s.Get(r - 1, c), Sheet.Bottom));
            if (c == m.C1 && (c == 0 || c == g.FirstDisplayedScrollingColumnIndex)) left = Math.Max(b(me, Sheet.Left), c == 0 ? 0 : b(s.Get(r, c - 1), Sheet.Right));
            if (bottom == 0 && rgt == 0 && top == 0 && left == 0) return false;
            if (merge == null) e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
            var rc = e.CellBounds;
            var gr = e.Graphics;
            using (var br = new SolidBrush(Color.Black))
            {
                if (bottom > 0) gr.FillRectangle(br, rc.Left - 1, rc.Bottom - bottom, rc.Width + 1, bottom);
                if (rgt > 0) gr.FillRectangle(br, rc.Right - rgt, rc.Top - 1, rgt, rc.Height + 1);
                if (top > 0) gr.FillRectangle(br, rc.Left, rc.Top, rc.Width, top);
                if (left > 0) gr.FillRectangle(br, rc.Left, rc.Top, left, rc.Height);
            }
            return true;
        }

        // Icona di una voce del menu Bordi: la cella in grigio chiaro, i lati del bordo in nero
        static Bitmap BorderIcon(string kind, int weight)
        {
            const int sz = 16, a = 2, z = 13;   // il quadrato va da a a z
            var bmp = new Bitmap(sz, sz);
            using (var gr = Graphics.FromImage(bmp))
            using (var light = new Pen(Color.FromArgb(190, 190, 190)) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dot })
            using (var pen = new Pen(Color.Black, weight == 2 ? 2 : 1))
            {
                gr.DrawRectangle(light, a, a, z - a, z - a);
                gr.DrawLine(light, (a + z) / 2, a, (a + z) / 2, z);
                gr.DrawLine(light, a, (a + z) / 2, z, (a + z) / 2);
                bool all = kind == "all", outline = all || kind == "outline";
                if (outline || kind == "top") gr.DrawLine(pen, a, a, z, a);
                if (outline || kind == "bottom") gr.DrawLine(pen, a, z, z, z);
                if (outline || kind == "left") gr.DrawLine(pen, a, a, a, z);
                if (outline || kind == "right") gr.DrawLine(pen, z, a, z, z);
                if (all)
                {
                    gr.DrawLine(pen, (a + z) / 2, a, (a + z) / 2, z);
                    gr.DrawLine(pen, a, (a + z) / 2, z, (a + z) / 2);
                }
            }
            return bmp;
        }

        ToolStripMenuItem BorderMenu()
        {
            var m = new ToolStripMenuItem(L.T("&Bordi", "B&orders"));
            Action<string, string, string, int> add = (it, en, kind, w) =>
            {
                var mi = Mi(L.T(it, en), Keys.None, () => SetBorders(kind, w));
                mi.Image = BorderIcon(kind, w);
                m.DropDownItems.Add(mi);
            };
            add("&Tutti i bordi", "&All borders", "all", 1);
            add("Bordo &esterno", "&Outside borders", "outline", 1);
            add("Bordo esterno &spesso", "&Thick outside borders", "outline", 2);
            m.DropDownItems.Add(new ToolStripSeparator());
            add("Bordo &inferiore", "&Bottom border", "bottom", 1);
            add("Bordo inferiore s&pesso", "Thic&k bottom border", "bottom", 2);
            add("Bordo s&uperiore", "To&p border", "top", 1);
            add("Bordo s&inistro", "&Left border", "left", 1);
            add("Bordo &destro", "&Right border", "right", 1);
            m.DropDownItems.Add(new ToolStripSeparator());
            add("&Nessun bordo", "&No border", "none", 0);
            return m;
        }

        void SetBorders(string kind, int weight)
        {
            if (OnItem(it => it.Border = kind != "none")) return;
            var d = active;
            if (d == null) return;
            CommitEdit(d);
            var g = Sel(d);
            if ((long)g.Rows * g.Cols > 100000) g = new Range(g.R1, g.C1, Math.Min(g.R2, g.R1 + Math.Max(0, d.Sheet.UsedRows - 1)), g.C2);
            if ((long)g.Rows * g.Cols > 100000) { Msg(L.T("Selezione troppo grande per i bordi (al massimo 100.000 celle)", "Selection too large for borders (100,000 cells at most)")); return; }
            Change(d, false, () => d.Sheet.SetBorders(g, kind, weight));
            d.Grid.Invalidate();
        }

        // Caratteri in grassetto/corsivo per le celle, creati una volta sola
        readonly Dictionary<string, Font> cellFonts = new Dictionary<string, Font>();
        Font CellFont(Font baseFont, bool bold, bool italic, string family, double size)
        {
            var st = (bold ? FontStyle.Bold : 0) | (italic ? FontStyle.Italic : 0);
            Font f;
            string key = (int)st + "|" + baseFont.SizeInPoints + "|" + size + "|" + family;
            if (cellFonts.TryGetValue(key, out f)) return f;
            string name = family == null ? baseFont.Name : PageDoc.Family(family);
            float pt = size == 0 ? baseFont.SizeInPoints : (float)(baseFont.SizeInPoints * size / Cell.NormalSize);
            try { f = new Font(name, pt, st); }
            catch (ArgumentException) { f = new Font(baseFont.Name, pt, st); }     // qualche carattere non ha il normale o il corsivo
            cellFonts[key] = f;
            return f;
        }

        // Ctrl+B / Ctrl+I: come in Excel, se la cella attiva è già in grassetto (corsivo) lo toglie a tutta la selezione, altrimenti lo mette
        void ToggleFontStyle(bool bold)
        {
            if (PageMode(active) && active.View.ToggleText(bold)) return;
            if (OnItem(it => it.SetStyle(bold, !(bold ? it.Bold : it.Italic)))) return;
            var x = CurrentCellData();
            bool on = !(x != null && (bold ? x.Bold : x.Italic));
            EachSelected(L.T("Selezione troppo grande da formattare (al massimo 100.000 celle)", "Selection too large to format (100,000 cells at most)"), (s, r, c) =>
            {
                if (bold) s.SetBold(r, c, on); else s.SetItalic(r, c, on);
            });
        }

        void ClearStyle()
        {
            if (OnItem(it =>
            {
                it.SetStyle(true, false); it.SetStyle(false, false); it.Font = null; it.Color = it.Fill = it.Align = 0; it.Border = it.IsTable;
                EachCell(it, (s, r, c) => { s.SetFill(r, c, 0); s.SetTextColor(r, c, 0); s.SetBold(r, c, false); s.SetItalic(r, c, false); s.SetAllBorders(r, c, 0); s.SetAlign(r, c, 0); });
            })) return;
            EachSelected(L.T("Selezione troppo grande da formattare (al massimo 100.000 celle)", "Selection too large to format (100,000 cells at most)"), (s, r, c) =>
            {
                s.SetFill(r, c, 0); s.SetTextColor(r, c, 0); s.SetBold(r, c, false); s.SetItalic(r, c, false);
                for (int side = 0; side < 4; side++) s.SetBorder(r, c, side, 0);
                s.SetAlign(r, c, 0); s.SetFont(r, c, null); s.SetSize(r, c, 0);
            });
        }

        // Applica set a ogni cella selezionata, in un solo passo di annulla (colonne intere: fino all'ultima riga usata)
        void EachSelected(string tooBig, Action<Sheet, int, int> set)
        {
            var d = active;
            if (d == null) return;
            CommitEdit(d);
            var g = Sel(d);
            if ((long)g.Rows * g.Cols > 100000) g = new Range(g.R1, g.C1, Math.Min(g.R2, g.R1 + Math.Max(0, d.Sheet.UsedRows - 1)), g.C2);
            if ((long)g.Rows * g.Cols > 100000) { Msg(tooBig); return; }
            Change(d, false, () =>
            {
                for (int r = g.R1; r <= g.R2; r++)
                    for (int c = g.C1; c <= g.C2; c++) set(d.Sheet, r, c);
            });
            d.Grid.Invalidate();
        }

        // Colore di sfondo o del testo per le celle selezionate (0 = toglie)
        void SetColor(bool fill, int argb)
        {
            if (OnItem(it =>
            {
                if (fill) it.Fill = argb; else it.Color = argb;
                EachCell(it, (s, r, c) => { if (fill) s.SetFill(r, c, argb); else s.SetTextColor(r, c, argb); });
            })) return;
            EachSelected(L.T("Selezione troppo grande da colorare (al massimo 100.000 celle)", "Selection too large to color (100,000 cells at most)"), (s, r, c) =>
            {
                if (fill) s.SetFill(r, c, argb); else s.SetTextColor(r, c, argb);
            });
        }

        void SetFormat(string fmt)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null) return;
            var g = Sel(d);
            if ((long)g.Rows * g.Cols > 100000) g = new Range(g.R1, g.C1, Math.Min(g.R2, g.R1 + Math.Max(0, d.Sheet.UsedRows - 1)), g.C2);
            Change(d, false, () =>
            {
                for (int r = g.R1; r <= g.R2; r++)
                    for (int c = g.C1; c <= g.C2; c++) d.Sheet.SetFormat(r, c, fmt);
            });
        }

        void Decimals(int delta)
        {
            if (OnItem(null)) return;
            var d = active;
            if (d == null || d.Grid.CurrentCell == null) return;
            var x = d.Sheet.Get(d.Grid.CurrentCell.RowIndex, d.Grid.CurrentCell.ColumnIndex);
            string f = x == null || x.Format == null ? "0" : x.Format;
            if (Num.DateFormat(f) != null) return;
            int dot = f.IndexOf('.');
            int decs = 0;
            if (dot >= 0) { int i = dot + 1; while (i < f.Length && (f[i] == '0' || f[i] == '#')) { decs++; i++; } }
            if (x == null || x.Format == null)
            {
                // formato generale: si parte dai decimali che si vedono
                string shown = x == null ? "" : d.Sheet.Display(d.Grid.CurrentCell.RowIndex, d.Grid.CurrentCell.ColumnIndex);
                string sep = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator;
                int p = shown.IndexOf(sep);
                decs = p < 0 ? 0 : shown.Length - p - sep.Length;
                f = "0";
                dot = -1;
            }
            int nd = Math.Max(0, Math.Min(10, decs + delta));
            string intPart = dot >= 0 ? f.Substring(0, dot) : System.Text.RegularExpressions.Regex.Match(f, @"^[^%€ ]*").Value;
            string suffix = dot >= 0 ? f.Substring(dot + 1 + decs) : f.Substring(intPart.Length);
            if (intPart.Length == 0) intPart = "0";
            SetFormat(intPart + (nd > 0 ? "." + new string('0', nd) : "") + suffix);
        }
    }
}
