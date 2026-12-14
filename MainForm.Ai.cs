// Assistente: barra delle richieste ("aggiungi colonna IVA 22%", "ordina per importo", "spiegami questa formula") e celle =AI("...").
// Il modello riceve il foglio come testo e risponde con un oggetto JSON: un messaggio per l'utente e le operazioni da fare sul foglio.
// Tutte le operazioni di una risposta sono un solo passo di annulla (Ctrl+Z).
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Corbol;

namespace CorbolCalc
{
    partial class MainForm
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, string l);
        [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, int flags, IntPtr extra);

        // ---------- pannello "Assistente", a destra del foglio (come nelle altre app Corbol) ----------

        readonly Panel aiPanel = new Panel();
        readonly Splitter aiSplit = new Splitter();
        readonly Label aiTitle = new Label(), aiService = new Label(), aiStatus = new Label();
        readonly RichTextBox aiLog = new RichTextBox();
        readonly TextBox aiInput = new TextBox();
        readonly Button aiSend = new Button(), aiNew = new Button(), aiHistoryBtn = new Button(), aiMic = new Button(), aiClose = new Button();
        readonly ToolTip aiTips = new ToolTip();
        readonly List<AiMessage> aiHistory = new List<AiMessage>();   // la conversazione, per le domande che seguono
        ToolStripMenuItem miAsk;
        CancellationTokenSource askCts;
        Doc askDoc;
        float uiScale = 1f;
        bool aiIntroOnly;             // nella conversazione ci sono solo gli esempi iniziali

        int S(int px) { return (int)Math.Round(px * uiScale); }

        void BuildAiPanel()
        {
            try { using (var g = CreateGraphics()) uiScale = g.DpiX / 96f; } catch { }
            var accent = Color.FromArgb(5, 150, 105);
            aiPanel.Dock = aiSplit.Dock = DockStyle.Right;
            aiPanel.Width = S(Math.Max(240, Settings.Get("ai.panel.width", 360)));
            aiPanel.Padding = new Padding(S(6), S(4), S(6), S(6));
            aiPanel.BackColor = Color.FromArgb(248, 249, 250);
            aiSplit.MinSize = S(200);
            aiSplit.BackColor = Color.FromArgb(218, 220, 224);
            aiSplit.SplitterMoved += delegate { Settings.Set("ai.panel.width", (int)(aiPanel.Width / uiScale)); };

            // Intestazione: "Assistente · servizio" e la x per chiudere
            var head = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 3, RowCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
            head.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            head.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            head.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            aiTitle.AutoSize = true; aiTitle.Anchor = AnchorStyles.Left;
            aiTitle.Font = new Font(Font, FontStyle.Bold);
            aiService.AutoSize = false; aiService.AutoEllipsis = true; aiService.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            aiService.Height = aiTitle.PreferredHeight; aiService.TextAlign = ContentAlignment.MiddleLeft; aiService.ForeColor = Color.DimGray;
            Flat(aiClose, "×");
            aiClose.MinimumSize = new Size(S(28), S(26));
            head.Controls.Add(aiTitle, 0, 0);
            head.Controls.Add(aiService, 1, 0);
            head.Controls.Add(aiClose, 2, 0);

            // Conversazione
            aiLog.Dock = DockStyle.Fill;
            aiLog.ReadOnly = true;
            aiLog.BorderStyle = BorderStyle.None;
            aiLog.BackColor = Color.White;
            aiLog.DetectUrls = false;
            aiLog.Font = new Font("Segoe UI", 10f);
            aiLog.ScrollBars = RichTextBoxScrollBars.Vertical;
            var logBox = new Panel { Dock = DockStyle.Fill, Padding = new Padding(S(6), S(4), S(2), S(4)), BackColor = Color.White };
            logBox.Controls.Add(aiLog);

            // Sotto: stato, domanda, pulsanti
            var bottom = new TableLayoutPanel { Dock = DockStyle.Bottom, ColumnCount = 1, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(0, S(4), 0, 0) };
            aiStatus.AutoSize = true; aiStatus.ForeColor = Color.DimGray; aiStatus.Margin = new Padding(0, 0, 0, S(2));
            aiInput.Multiline = true;
            aiInput.AcceptsReturn = false;
            aiInput.ScrollBars = ScrollBars.Vertical;
            aiInput.Height = S(76);
            aiInput.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            aiInput.Margin = new Padding(0, S(4), 0, 0);
            aiInput.Font = new Font("Segoe UI", 10f);
            // Pulsanti sotto la domanda, in 4 colonne uguali (come in CorbolPrompt): detta, domande recenti,
            // nuova conversazione, Chiedi (che diventa Ferma mentre l'assistente lavora)
            var btnBar = new TableLayoutPanel { ColumnCount = 4, RowCount = 1, Height = S(36), Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(0, S(6), 0, 0) };
            for (int i = 0; i < 4; i++) btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));
            btnBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            foreach (var b in new[] { aiMic, aiHistoryBtn, aiNew, aiSend })
            {
                Flat(b, "");
                b.AutoSize = false; b.MinimumSize = Size.Empty; b.Dock = DockStyle.Fill;
                b.UseMnemonic = false;
                b.Margin = new Padding(0, 0, S(6), 0);
            }
            aiSend.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            aiSend.ForeColor = Color.White;
            aiSend.BackColor = accent;
            aiSend.FlatAppearance.BorderColor = accent;
            aiSend.Margin = new Padding(0);
            btnBar.Controls.Add(aiMic, 0, 0);
            btnBar.Controls.Add(aiHistoryBtn, 1, 0);
            btnBar.Controls.Add(aiNew, 2, 0);
            btnBar.Controls.Add(aiSend, 3, 0);
            bottom.Controls.Add(aiStatus, 0, 0);
            bottom.Controls.Add(aiInput, 0, 1);
            bottom.Controls.Add(btnBar, 0, 2);

            aiPanel.Controls.Add(logBox);
            aiPanel.Controls.Add(bottom);
            aiPanel.Controls.Add(head);

            aiInput.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter && !e.Shift && !e.Control && !e.Alt) { e.SuppressKeyPress = true; if (askCts == null) Ask(aiInput.Text); }
                else if (e.KeyCode == Keys.Enter && e.Shift) { e.SuppressKeyPress = true; aiInput.SelectedText = "\r\n"; }
                else if (e.KeyCode == Keys.A && e.Control) { e.SuppressKeyPress = true; aiInput.SelectAll(); }
                else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; if (voiceOn) SetVoice(false); if (askCts != null) StopAi(); else FocusGrid(); }
            };
            aiSend.Click += delegate { if (askCts != null) StopAi(); else Ask(aiInput.Text); };
            aiNew.Click += delegate { NewChat(); aiInput.Focus(); };
            aiHistoryBtn.Click += delegate { ShowQuestionMenu(); };
            aiMic.Click += delegate { Dictate(); };
            aiClose.Click += delegate { HideAiPanel(); };

            // Prima il separatore, poi il pannello: il pannello sta sul bordo destro, il separatore alla sua sinistra
            Controls.Add(aiSplit);
            Controls.Add(aiPanel);
            aiPanel.Visible = aiSplit.Visible = Settings.Get("ai.panel.visible", true);
            RefreshAiBarTexts();
            NewChat();
        }

        // Dettatura: cursore in fondo alla domanda e dettatura vocale di Windows (Win+H), che scrive nel campo col focus
        void Dictate()
        {
            if (!aiPanel.Visible) ShowAiPanel();
            aiInput.Focus();
            aiInput.SelectionStart = aiInput.TextLength;
            const byte LWin = 0x5B, H = 0x48;
            const int KeyUp = 2;
            keybd_event(LWin, 0, 0, IntPtr.Zero);
            keybd_event(H, 0, 0, IntPtr.Zero);
            keybd_event(H, 0, KeyUp, IntPtr.Zero);
            keybd_event(LWin, 0, KeyUp, IntPtr.Zero);
        }

        // Le ultime domande fatte: scegliendone una torna nel campo, da rileggere o cambiare prima di chiedere
        void ShowQuestionMenu()
        {
            var menu = new ContextMenuStrip();
            var items = QuestionHistory.Items;
            if (items.Count == 0) menu.Items.Add(new ToolStripMenuItem(L.T("Nessuna domanda fatta finora", "No questions asked yet")) { Enabled = false });
            for (int i = items.Count - 1; i >= Math.Max(0, items.Count - 25); i--)
            {
                string q = items[i];
                string label = q.Replace("\r", "").Replace("\n", " ⏎ ");
                if (label.Length > 80) label = label.Substring(0, 79) + "…";
                var mi = new ToolStripMenuItem(label.Replace("&", "&&"));
                if (q.Length > 80 || q.Contains("\n")) mi.ToolTipText = q.Length > 600 ? q.Substring(0, 600) + "…" : q;
                mi.Click += delegate
                {
                    aiInput.Text = q;
                    aiInput.Focus();
                    aiInput.SelectionStart = aiInput.TextLength;
                };
                menu.Items.Add(mi);
            }
            if (items.Count > 0)
            {
                menu.Items.Add(new ToolStripSeparator());
                var clear = new ToolStripMenuItem(L.T("Cancella la cronologia delle domande", "Clear the question history"));
                clear.Click += delegate { QuestionHistory.Clear(); };
                menu.Items.Add(clear);
            }
            menu.Closed += delegate { BeginInvoke((Action)menu.Dispose); };
            menu.Show(aiHistoryBtn, Point.Empty, ToolStripDropDownDirection.AboveRight);
        }

        void Flat(Button b, string text)
        {
            b.Text = text;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = Color.FromArgb(209, 213, 219);
            b.BackColor = Color.White;
            b.AutoSize = true;
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.MinimumSize = new Size(0, S(26));
            b.Margin = new Padding(0, S(2), S(4), S(2));
        }

        // Testi del pannello (anche dopo un cambio di lingua)
        void RefreshAiBarTexts()
        {
            aiTitle.Text = L.T("Assistente", "Assistant");
            aiNew.Text = L.T("Nuova chat", "New chat");
            aiHistoryBtn.Text = "🕘 " + L.T("Recenti", "Recent");
            aiMic.Text = "🎤 " + L.T("Detta", "Dictate");
            aiTips.SetToolTip(aiHistoryBtn, L.T("Domande recenti", "Recent questions"));
            aiTips.SetToolTip(aiMic, L.T("Detta la domanda (dettatura vocale di Windows, Win+H)", "Dictate the question (Windows voice typing, Win+H)"));
            aiSend.Text = askCts != null ? L.T("Ferma", "Stop") : L.T("Chiedi", "Ask");
            aiTips.SetToolTip(aiClose, L.T("Chiudi il pannello (F1 per riaprirlo)", "Close the panel (F1 to reopen it)"));
            aiTips.SetToolTip(aiNew, L.T("Dimentica la conversazione e ricomincia", "Forget the conversation and start again"));
            aiTips.SetToolTip(aiSend, L.T("Chiedi all'assistente (Invio; Maiusc+Invio per andare a capo)", "Ask the assistant (Enter; Shift+Enter for a new line)"));
            string why;
            var p = AiProvider(out why);
            string name = p != null ? AiCore.DisplayName(p) : null;
            aiService.Text = string.IsNullOrEmpty(name) ? "" : "· " + name;
            aiTips.SetToolTip(aiService, name);
            UpdateWebDot();
            if (aiIntroOnly && askCts == null) NewChat();   // gli esempi nella lingua nuova e la nota sulla ricerca
        }

        void ShowAiPanel()
        {
            aiPanel.Visible = aiSplit.Visible = true;
            Settings.Set("ai.panel.visible", true);
            RefreshAiBarTexts();
            aiInput.Focus();
            aiInput.SelectAll();
        }

        void HideAiPanel()
        {
            aiPanel.Visible = aiSplit.Visible = false;
            Settings.Set("ai.panel.visible", false);
            FocusGrid();
        }

        // F1 e il pulsante sulla barra dei menu: apre il pannello e ci porta il cursore, oppure lo chiude
        void ToggleAiPanel()
        {
            if (!aiPanel.Visible || !aiInput.Focused) ShowAiPanel();
            else HideAiPanel();
        }

        void NewChat()
        {
            if (askCts != null) StopAi();
            aiHistory.Clear();
            aiLog.Clear();
            aiStatus.Text = "";
            AppendChat(L.T("Chiedimi di cambiare la scheda o di spiegarti qualcosa. Per esempio:", "Ask me to change the sheet or to explain something. For example:") + "\n", Color.DimGray, false);
            bool page = active != null && active.Page != null;
            foreach (var ex in page ? VoiceExamples.Concat(new[] { L.T("fammi un preventivo per 3 finestre con il totale", "make a quote for 3 windows with the total") }).ToArray() : new[]
            {
                L.T("aggiungi una colonna IVA 22%", "add a VAT 22% column"),
                L.T("metti il totale in fondo alla colonna C", "put the total at the bottom of column C"),
                L.T("ordina per importo, dal più grande", "sort by amount, largest first"),
                L.T("spiegami la formula in D2", "explain the formula in D2"),
                L.T("riempi la scheda con dati di esempio", "fill the sheet with sample data")
            })
                AppendChat("  • " + ex + "\n", Color.DimGray, false);
            AppendChat("\n" + L.T("Tutte le modifiche di una risposta si annullano con un solo Ctrl+Z.", "All the changes of one answer are undone with a single Ctrl+Z.") + "\n", Color.DimGray, false);
            if (AiSettings.WebActive)
                AppendChat("\n" + L.T("Ricerca su internet attiva: per rispondere l'assistente può cercare e leggere siti (si cambia in Assistente > Impostazioni dell'assistente).",
                                       "Internet search is on: to answer, the assistant can search and read websites (change it in Assistant > Assistant settings).") + "\n", Color.DimGray, false);
            aiIntroOnly = true;
        }

        void AppendChat(string text, Color color, bool bold)
        {
            aiLog.SelectionStart = aiLog.TextLength;
            aiLog.SelectionLength = 0;
            aiLog.SelectionColor = color;
            aiLog.SelectionFont = new Font(aiLog.Font, bold ? FontStyle.Bold : FontStyle.Regular);
            aiLog.AppendText(text);
            aiLog.SelectionStart = aiLog.TextLength;
            aiLog.ScrollToCaret();
        }

        ToolStripMenuItem BuildAiMenu()
        {
            var m = new ToolStripMenuItem(L.T("&Assistente", "&Assistant"));
            m.DropDownItems.Add(Mi(L.T("&Chiedi all'assistente", "&Ask the assistant"), Keys.Control | Keys.K, ShowAiPanel));
            m.DropDownItems.Add(Mi(L.T("Mostra/nascondi il &pannello", "Show/hide the &panel"), Keys.F1, ToggleAiPanel));
            m.DropDownItems.Add(Mi(L.T("&Spiega la formula della cella", "E&xplain the cell's formula"), Keys.None, () =>
            {
                var d = active;
                if (d == null || d.Grid.CurrentCell == null) return;
                Ask(L.F("Spiegami la formula in {0}", "Explain the formula in {0}", Sheet.Address(d.Grid.CurrentCell.RowIndex, d.Grid.CurrentCell.ColumnIndex)));
            }));
            m.DropDownItems.Add(Mi(L.T("&Riempi con dati di esempio", "&Fill with sample data"), Keys.None, () =>
                Ask(L.T("Riempi la scheda con dati di esempio realistici (una tabella con intestazione, circa 15 righe) e una riga di totale con le formule",
                        "Fill the sheet with realistic sample data (a table with a header, about 15 rows) and a total row with formulas"))));
            m.DropDownItems.Add(new ToolStripSeparator());
            m.DropDownItems.Add(Mi(L.T("Ricalcola le celle =AI selezionate", "Recalculate the selected =AI cells"), Keys.None, RetryAiCells));
            m.DropDownItems.Add(new ToolStripSeparator());
            m.DropDownItems.Add(Mi(L.T("&Impostazioni dell'assistente…", "Assistant settin&gs…"), Keys.None, () => { AiSettingsForm.ShowFor(this); RefreshAiBarTexts(); }));
            m.DropDownItems.Add(Mi(L.T("Fer&ma", "S&top"), Keys.None, StopAi, "Esc"));
            return m;
        }

        // Sempre a portata di clic, a destra della barra dei menu: apre e chiude il pannello dell'assistente
        ToolStripMenuItem BuildAskButton()
        {
            miAsk = new ToolStripMenuItem("✦ " + L.T("Chiedi all'assistente", "Ask the assistant"))
            {
                Alignment = ToolStripItemAlignment.Right,
                ToolTipText = L.T("Apre o chiude il pannello dell'assistente (F1)", "Opens or closes the assistant panel (F1)")
            };
            miAsk.Click += delegate { ToggleAiPanel(); };
            UpdateWebDot();
            return miAsk;
        }

        Bitmap webDot;

        // Ricerca su internet attiva: pallino verde accanto a "Chiedi all'assistente" (e nel suggerimento)
        void UpdateWebDot()
        {
            if (miAsk == null) return;
            bool web = AiSettings.WebActive;
            if (web && webDot == null)
            {
                int d = S(10);
                webDot = new Bitmap(d, d);
                using (var g = Graphics.FromImage(webDot))
                using (var br = new SolidBrush(Color.FromArgb(34, 197, 94)))
                using (var pen = new Pen(Color.FromArgb(21, 128, 61)))
                {
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    g.FillEllipse(br, 0.5f, 0.5f, d - 1.5f, d - 1.5f);
                    g.DrawEllipse(pen, 0.5f, 0.5f, d - 1.5f, d - 1.5f);
                }
            }
            miAsk.Image = web ? webDot : null;
            miAsk.ImageScaling = ToolStripItemImageScaling.None;
            miAsk.ToolTipText = L.T("Apre o chiude il pannello dell'assistente (F1)", "Opens or closes the assistant panel (F1)")
                              + (web ? "\n" + L.T("Ricerca su internet attiva: l'assistente può cercare e leggere siti", "Internet search on: the assistant can search and read websites") : "");
        }

        // Il provider scelto, o null con il motivo
        IAiEngine AiProvider(out string why)
        {
            why = null;
            if (!AiSettings.Enabled)
            {
                why = L.T("L'assistente è spento. Attivalo in Assistente > Impostazioni dell'assistente.",
                          "The assistant is turned off. Turn it on in Assistant > Assistant settings.");
                return null;
            }
            if (AiSettings.Provider == AiSettings.Local)
            {
                why = LocalAi.NotReadyReason();
                return why == null ? LocalAi.Instance : null;
            }
            var p = AiSettings.CloudProvider();
            if (p == null)
                why = L.T("Il servizio dell'assistente non è configurato (manca la chiave API o il modello). Completa le impostazioni dell'assistente.",
                          "The assistant service is not set up (API key or model missing). Complete the assistant settings.");
            return p;
        }

        // Prima volta con un servizio in rete: si chiede il permesso di mandare il contenuto del foglio
        bool Consent(IAiEngine p)
        {
            if (!p.SendsTextOutside) return true;
            string key = "ai.consent." + AiSettings.Provider;
            if (Settings.Get(key, false)) return true;
            var r = MessageBox.Show(this,
                L.F("Per rispondere, il contenuto della scheda (o delle celle usate da =AI) viene inviato a {0}.\n\nContinuare? Non verrà più chiesto per questo servizio.",
                    "To answer, the content of the sheet (or of the cells used by =AI) is sent to {0}.\n\nContinue? You will not be asked again for this service.", p.Name),
                L.T("Assistente", "Assistant"), MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (r != DialogResult.Yes) return false;
            Settings.Set(key, true);
            Settings.Save();
            return true;
        }

        IAiEngine ReadyProvider()
        {
            string why;
            var p = AiProvider(out why);
            if (p == null)
            {
                if (MessageBox.Show(this, why + "\n\n" + L.T("Aprire le impostazioni dell'assistente?", "Open the assistant settings?"),
                        L.T("Assistente", "Assistant"), MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                {
                    AiSettingsForm.ShowFor(this);
                    p = AiProvider(out why);
                }
                if (p == null) return null;
            }
            return Consent(p) ? p : null;
        }

        // ---------- richieste dalla barra ----------

        const string SystemPrompt =
@"You are the assistant inside CorbolCalc, a simple spreadsheet app. The user sees the sheet and asks you to change it or to explain something.
Reply with ONLY one JSON object and nothing else (no Markdown fences):
{""message"": ""short reply for the user, in the user's language"", ""ops"": [ ...operations... ]}

Operations (cells like ""B2"", ranges like ""B2:D9"", columns as letters):
{""op"":""set"", ""cell"":""D1"", ""value"":""VAT""}                      one cell: text, number or formula starting with =
{""op"":""table"", ""cell"":""A1"", ""rows"":[[""Name"",""Amount""],[""Rossi"",120.5]]}   a block of cells starting at cell
{""op"":""fill"", ""range"":""D2:D20"", ""value"":""=C2*22%""}             the first cell gets value; formula references shift row by row (like Excel fill down)
{""op"":""sort"", ""column"":""C"", ""order"":""desc""}                     sorts the data rows by that column; a header row stays on top
{""op"":""insert_columns"", ""at"":""D"", ""count"":1}   {""op"":""delete_columns"", ""at"":""D"", ""count"":1}
{""op"":""insert_rows"", ""at"":5, ""count"":1}          {""op"":""delete_rows"", ""at"":5, ""count"":1}      (row numbers as shown, from 1)
{""op"":""clear"", ""range"":""A1:C3""}
{""op"":""format"", ""range"":""D2:D20"", ""format"":""#,##0.00""}         Excel number format: ""0.00"", ""#,##0.00 €"", ""0%"", ""dd/mm/yyyy""; null = general
{""op"":""color"", ""range"":""A1:D1"", ""fill"":""#FFF59D"", ""text"":""#C62828""}   background (fill) and/or text color as #RRGGBB; null removes it; a key left out is not changed
{""op"":""font"", ""range"":""A1:D1"", ""bold"":true, ""italic"":false, ""font"":""Georgia"", ""size"":14}   bold and/or italic on (true) or off (false), font name, size in points (normal is 11); a key left out is not changed. font and size do not work inside tables of a free page: there use edit on the whole table
{""op"":""align"", ""range"":""A1:D1"", ""align"":""center""}   horizontal alignment: left, center, right, or auto (numbers right, text left)
{""op"":""merge"", ""range"":""A1:D1"", ""center"":true}    merges the cells into one (only the top-left content stays); center = also center it
{""op"":""unmerge"", ""range"":""A1:D1""}                       splits the merged cells in the range
{""op"":""border"", ""range"":""A1:D10"", ""type"":""all"", ""thick"":false}   black borders; type: all, outline, inside, top, bottom, left, right, none (removes them)

Rules:
- Formulas use English function names (SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, IFERROR, ROUND, SUMIF, COUNTIF, AVERAGEIF, VLOOKUP, CONCAT, LEFT, RIGHT, MID, LEN, UPPER, LOWER, TRIM, TEXT, TODAY, YEAR, MONTH, DAY, DATE, ABS, SQRT, MOD, INT), a comma between arguments and a dot for decimals.
- Prefer formulas to fixed numbers when the value is computed from other cells, so the sheet stays correct when data changes.
- For a computed column use one ""fill"" over all the data rows, and a ""set"" for its header.
- =AI(""instruction"", A2) asks an AI for each cell: use it only for text tasks no formula can do (translate, classify, extract). It is slow.
- New columns go right after the last used column unless the user says otherwise. Do not overwrite data unless asked.
- If the user only asks a question (explain a formula, how to do something), answer in ""message"" with ""ops"": [].
- Numbers in JSON are plain numbers (120.5), not strings.
- Numbers can carry a unit of measure, written in the cell as text: ""12 kg"", ""3.50 €/kg"", ""90 km/h"", ""2 h"", ""25 €/h"", ""1.5 l"", ""3 kWh"", ""10 pz"". Formulas compute the units (3.50 €/kg * 12 kg = 42 €, 1 kg + 500 g = 1.5 kg); adding incompatible units gives #UNIT!. CONVERT(A1, ""g"") changes unit, UNIT(A1) gives the unit as text, VALUE(A1) drops it. When the user's data has units, keep them in the cells (as ""value unit"" strings) instead of plain numbers.
- Merged cells: write the content in the top-left cell of the merged range. Sorting is not possible while rows to sort contain merged cells.
- For background colors prefer light tones (e.g. #FFF59D yellow, #A5D6A7 green, #EF9A9A red, #90CAF9 blue, #E0E0E0 gray) so the text stays readable. Colors are fixed: to color rows by a condition, color the cells that meet it now.";

        void Ask(string request)
        {
            request = (request ?? "").Trim();
            var d = active;
            if (request.Length == 0 || d == null || askCts != null) return;
            CommitEdit(d);
            if (!aiPanel.Visible) ShowAiPanel();
            string opened = TemplateCommand(request);   // "nuovo preventivo"
            if (opened != null) { ShowCommand(request, opened, null); return; }
            string fonts = FontCommand(d, request);     // MainForm.Page.cs: elenco dei font; il font delle celle
            if (fonts != null) { ShowCommand(request, fonts, null); return; }
            if (d.Page != null)
            {
                if (AskPage(d, request)) return;   // MainForm.Page.cs: comando semplice, già fatto
                d.View.EndAll();
            }
            var p = ReadyProvider();
            if (p == null) return;
            RefreshAiBarTexts();
            QuestionHistory.Add(request);

            // La conversazione finora (solo le domande e le risposte), poi il foglio com'è adesso e la domanda nuova
            // Ricerca su internet (solo Claude Code, se permessa nelle impostazioni)
            var webCc = AiSettings.ClaudeCodeWeb ? AiCore.Unwrap(p) as ClaudeCodeEngine : null;   // il motore vero, dentro l'anonimizzazione
            var req = new AiRequest { System = (d.Page != null ? PagePrompt : SystemPrompt) + (webCc != null ? WebPrompt : ""), MaxTokens = 8000 };
            foreach (var m in aiHistory.Skip(Math.Max(0, aiHistory.Count - 12))) req.Messages.Add(m);
            req.Messages.Add(new AiMessage("user", (d.Page != null ? PageContext(d) : SheetContext(d)) + "\n\nRequest: " + request));

            if (aiIntroOnly) { aiLog.Clear(); aiIntroOnly = false; }
            else AppendChat("\n", Color.Black, false);
            AppendChat(request + "\n", Color.FromArgb(17, 24, 39), true);
            aiInput.Text = "";
            askDoc = d;
            askCts = new CancellationTokenSource();
            var cts = askCts;
            aiSend.Text = L.T("Ferma", "Stop");
            aiStatus.Text = L.F("{0} sta leggendo la scheda…", "{0} is reading the sheet…", p.Name);
            int received = 0;
            if (webCc != null)
            {
                webCc.Web = true;
                // ogni ricerca o pagina aperta compare come nota nella conversazione
                webCc.ToolUse = what =>
                {
                    received = 0;
                    bool fetch = what.StartsWith("fetch:");
                    string x = what.Substring(what.IndexOf(':') + 1).Trim();
                    string line = fetch ? L.F("🌐 apre {0}", "🌐 opens {0}", x) : L.F("🔎 cerca «{0}»", "🔎 searches “{0}”", x);
                    try
                    {
                        BeginInvoke((MethodInvoker)delegate
                        {
                            if (askCts != cts) return;
                            AppendChat(line + "\n", Color.DimGray, false);
                            aiStatus.Text = fetch ? L.F("{0} legge una pagina…", "{0} is reading a page…", p.Name)
                                                  : L.F("{0} cerca su internet…", "{0} is searching the internet…", p.Name);
                        });
                    }
                    catch { }
                };
            }
            var t = new Thread(delegate ()
            {
                AiResult res;
                try
                {
                    res = p.Run(req, delegate (string chunk)
                    {
                        received += chunk.Length;
                        int n = received;
                        try { BeginInvoke((MethodInvoker)delegate { if (askCts == cts) aiStatus.Text = L.F("{0} sta scrivendo… ({1} caratteri)", "{0} is writing… ({1} characters)", p.Name, n); }); } catch { }
                    }, cts.Token);
                }
                catch (Exception ex) { res = new AiResult { Error = ex.Message }; }
                try { BeginInvoke((MethodInvoker)delegate { AskDone(cts, d, request, res); }); } catch { }
            }) { IsBackground = true, Name = "CorbolCalc ask" };
            t.Start();
        }

        const string WebPrompt = @"

If you use information found online, end ""message"" with the addresses of the main sources, one per line. The reply is still only the JSON object.";

        void StopAi()
        {
            if (askCts != null) askCts.Cancel();
        }

        void AskDone(CancellationTokenSource cts, Doc d, string request, AiResult res)
        {
            if (askCts != cts) return;
            askCts = null;
            askDoc = null;
            aiSend.Text = L.T("Chiedi", "Ask");
            aiStatus.Text = "";
            if (res.Cancelled) { ShowAnswer(L.T("Fermato.", "Stopped."), Color.DimGray); return; }
            if (res.Error != null) { ShowAnswer(L.T("Errore: ", "Error: ") + res.Error, Color.FromArgb(185, 28, 28)); return; }
            if (!docs.Contains(d)) return;

            // Entra nella conversazione: le domande che seguono ("e adesso in percentuale") sanno di cosa si parla
            aiHistory.Add(new AiMessage("user", "Request: " + request));
            aiHistory.Add(new AiMessage("assistant", res.Text ?? ""));

            string message;
            List<object> ops;
            if (!ParseReply(res.Text, out message, out ops))
            {
                // niente JSON: la risposta è solo testo
                ShowAnswer(res.Text.Trim() + (res.Truncated ? "\n" + L.T("(risposta troncata)", "(answer truncated)") : ""), Color.Black);
                return;
            }
            int done = 0;
            var errors = new List<string>();
            if (ops.Count > 0 && d.Page != null) done = ApplyPageOps(d, ops, errors);
            else if (ops.Count > 0)
            {
                Range first = new Range(-1, -1, -1, -1);
                Change(d, true, () =>
                {
                    foreach (var o in ops)
                    {
                        var op = o as Dictionary<string, object>;
                        if (op == null) continue;
                        try
                        {
                            Range touched;
                            if (ApplyOp(d, op, out touched)) { done++; if (first.R1 < 0 && touched.R1 >= 0) first = touched; }
                        }
                        catch (Exception ex) { errors.Add(ex.Message); }
                    }
                });
                if (done == 0) d.Sheet.Undo();   // niente di fatto: non lascia un passo di annulla vuoto
                RefreshDoc(d, true);
                if (first.R1 >= 0 && d == active)
                {
                    try { d.Grid.CurrentCell = d.Grid[first.C1, first.R1]; } catch { }
                }
            }
            if (message.Trim().Length > 0) ShowAnswer(message.Trim(), Color.Black);
            if (done > 0) ShowAnswer(L.F("✓ {0} modifiche alla scheda (Ctrl+Z per annullare).", "✓ {0} changes to the sheet (Ctrl+Z to undo).", done), Color.FromArgb(4, 120, 87));
            if (errors.Count > 0) ShowAnswer(L.T("Non eseguite: ", "Not done: ") + string.Join("; ", errors.Distinct().Take(5).ToArray()), Color.FromArgb(185, 28, 28));
            if (res.Truncated) ShowAnswer(L.T("(risposta troncata)", "(answer truncated)"), Color.DimGray);
            if (d.Page != null && done > 0)
            {
                var outside = d.Page.Outside().Select(x => x.Name).ToArray();
                if (outside.Length > 0) ShowAnswer(L.T("Esce dal foglio: ", "Goes off the page: ") + string.Join(", ", outside), Color.FromArgb(180, 83, 9));
            }
            aiInput.Focus();
        }

        void ShowAnswer(string text, Color color)
        {
            AppendChat((text ?? "").Replace("\r\n", "\n") + "\n", color, false);
        }

        static bool ParseReply(string text, out string message, out List<object> ops)
        {
            message = "";
            ops = new List<object>();
            if (string.IsNullOrWhiteSpace(text)) return false;
            string t = Regex.Replace(text, @"<think>[\s\S]*?</think>", "").Trim();
            int a = t.IndexOf('{'), b = t.LastIndexOf('}');
            if (a < 0 || b <= a) return false;
            object parsed;
            try { parsed = new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.DeserializeObject(t.Substring(a, b - a + 1)); }
            catch { return false; }
            var obj = parsed as Dictionary<string, object>;
            if (obj == null) return false;
            object m, o;
            if (obj.TryGetValue("message", out m) && m != null) message = m.ToString();
            if (obj.TryGetValue("ops", out o) && o is IEnumerable && !(o is string))
                foreach (var x in (IEnumerable)o) ops.Add(x);
            return obj.ContainsKey("message") || obj.ContainsKey("ops");
        }

        // ---------- operazioni ----------

        static string Str(Dictionary<string, object> op, string key)
        {
            object v;
            return op.TryGetValue(key, out v) && v != null ? Convert.ToString(v, CultureInfo.InvariantCulture) : null;
        }

        // "#RRGGBB" (o "RRGGBB", o un nome di colore inglese) -> colore; null o "" o "none" = nessuno
        static int ColorArg(string v)
        {
            v = (v ?? "").Trim();
            if (v.Length == 0 || v.Equals("none", StringComparison.OrdinalIgnoreCase)) return 0;
            string hex = v.TrimStart('#');
            int rgb;
            if (hex.Length == 6 && int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb)) return unchecked((int)0xFF000000) | rgb;
            var named = Color.FromName(v);
            if (named.IsKnownColor) return Color.FromArgb(255, named).ToArgb();
            throw new Exception(L.F("colore non valido \"{0}\"", "invalid color \"{0}\"", v));
        }

        // true/false (anche "true"/"false" come testo); null se manca
        static bool? Bool(Dictionary<string, object> op, string key)
        {
            object v;
            if (!op.TryGetValue(key, out v) || v == null) return null;
            if (v is bool) return (bool)v;
            string t = v.ToString().Trim().ToLowerInvariant();
            if (t == "true" || t == "1" || t == "yes") return true;
            if (t == "false" || t == "0" || t == "no") return false;
            return null;
        }

        static string ColorText(int argb) { return "#" + (argb & 0xFFFFFF).ToString("X6"); }

        static int Int(Dictionary<string, object> op, string key, int def)
        {
            object v;
            if (!op.TryGetValue(key, out v) || v == null) return def;
            try { return Convert.ToInt32(v, CultureInfo.InvariantCulture); } catch { return def; }
        }

        // Valore JSON -> testo della cella come lo scriverebbe l'utente
        static string RawOf(object v)
        {
            if (v == null) return null;
            if (v is bool) return (bool)v ? "TRUE" : "FALSE";
            if (v is int || v is long || v is decimal || v is double || v is float)
                return Num.ToRaw(Convert.ToDouble(v, CultureInfo.InvariantCulture));
            string s = v.ToString();
            double d;
            // "120.50" scritto come testo dal modello: numero con il punto decimale
            if (Regex.IsMatch(s.Trim(), @"^-?\d+\.\d+$") && double.TryParse(s.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return Num.ToRaw(d);
            return s;
        }

        int ColArg(Dictionary<string, object> op, string key)
        {
            string s = Str(op, key);
            if (s == null) throw new Exception(L.F("manca \"{0}\"", "missing \"{0}\"", key));
            s = s.Trim().TrimStart('$');
            int r, c;
            if (Sheet.ParseAddress(s, out r, out c)) return c;
            c = Sheet.ColIndex(s);
            if (c < 0) throw new Exception(L.F("colonna non valida: {0}", "invalid column: {0}", s));
            return c;
        }

        Range RangeArg(Doc d, Dictionary<string, object> op, string key)
        {
            Range g;
            string s = Str(op, key);
            if (s == null || !d.Sheet.ParseRange(s, out g)) throw new Exception(L.F("intervallo non valido: {0}", "invalid range: {0}", s ?? key));
            if ((long)g.Rows * g.Cols > 2000000) throw new Exception(L.F("intervallo troppo grande: {0}", "range too large: {0}", s));
            return g;
        }

        bool ApplyOp(Doc d, Dictionary<string, object> op, out Range touched)
        {
            var s = d.Sheet;
            touched = new Range(-1, -1, -1, -1);
            string kind = (Str(op, "op") ?? "").ToLowerInvariant();
            switch (kind)
            {
                case "set":
                    {
                        Range g = RangeArg(d, op, "cell");
                        object v;
                        op.TryGetValue("value", out v);
                        s.SetRaw(g.R1, g.C1, RawOf(v));
                        touched = g;
                        return true;
                    }
                case "table":
                    {
                        Range g = RangeArg(d, op, "cell");
                        object rows;
                        if (!op.TryGetValue("rows", out rows) || !(rows is IEnumerable)) throw new Exception(L.T("tabella senza righe", "table without rows"));
                        int r = g.R1, maxC = g.C1;
                        foreach (var row in (IEnumerable)rows)
                        {
                            int c = g.C1;
                            var list = row as IEnumerable;
                            if (list == null || row is string) list = new[] { row };
                            foreach (var v in list) { s.SetRaw(r, c, RawOf(v)); c++; }
                            maxC = Math.Max(maxC, c - 1);
                            r++;
                        }
                        touched = new Range(g.R1, g.C1, Math.Max(g.R1, r - 1), maxC);
                        return true;
                    }
                case "fill":
                    {
                        Range g = RangeArg(d, op, "range");
                        object v;
                        op.TryGetValue("value", out v);
                        string raw = RawOf(v);
                        for (int r = g.R1; r <= g.R2; r++)
                            for (int c = g.C1; c <= g.C2; c++)
                                s.SetRaw(r, c, Formula.IsFormula(raw) ? Formula.Move(raw, r - g.R1, c - g.C1) : raw);
                        touched = g;
                        return true;
                    }
                case "sort":
                    {
                        int col = ColArg(op, "column");
                        string order = (Str(op, "order") ?? "asc").ToLowerInvariant();
                        int first = s.HasHeader() ? 1 : 0;
                        if (s.UsedRows <= first) return false;
                        var g = new Range(first, 0, s.UsedRows - 1, Math.Max(s.UsedCols, col + 1) - 1);
                        if (s.HasMergeIn(g)) throw new Exception(L.T("non si può ordinare con celle unite tra le righe", "cannot sort with merged cells among the rows"));
                        s.Sort(g, col, order.StartsWith("d"));
                        touched = new Range(first, col, first, col);
                        return true;
                    }
                case "insert_columns": case "delete_columns":
                    {
                        int at = ColArg(op, "at"), n = Math.Max(1, Int(op, "count", 1));
                        s.Shift(false, at, kind.StartsWith("insert") ? n : -n);
                        touched = new Range(0, at, 0, at);
                        return true;
                    }
                case "insert_rows": case "delete_rows":
                    {
                        int at = Int(op, "at", -1) - 1, n = Math.Max(1, Int(op, "count", 1));
                        if (at < 0) throw new Exception(L.T("riga non valida", "invalid row"));
                        s.Shift(true, at, kind.StartsWith("insert") ? n : -n);
                        touched = new Range(at, 0, at, 0);
                        return true;
                    }
                case "clear":
                    {
                        Range g = RangeArg(d, op, "range");
                        s.Clear(g);
                        touched = g;
                        return true;
                    }
                case "format":
                    {
                        Range g = RangeArg(d, op, "range");
                        string f = Str(op, "format");
                        if (f != null && (f.Length == 0 || f.Equals("general", StringComparison.OrdinalIgnoreCase))) f = null;
                        for (int r = g.R1; r <= g.R2; r++)
                            for (int c = g.C1; c <= g.C2; c++) s.SetFormat(r, c, f);
                        touched = g;
                        return true;
                    }
                case "font":
                    {
                        Range g = RangeArg(d, op, "range");
                        if ((long)g.Rows * g.Cols > 100000) throw new Exception(L.T("troppe celle da formattare", "too many cells to format"));
                        bool? bold = Bool(op, "bold"), italic = Bool(op, "italic");
                        double pt = 0;
                        bool sized = op.ContainsKey("size") && op["size"] != null;
                        if (sized) { pt = Math.Max(5, Math.Min(120, Mm(op, "size"))); if (pt == Cell.NormalSize) pt = 0; }
                        string family = Str(op, "font") == null ? null : FontArg(op);
                        if (bold == null && italic == null && family == null && !sized) throw new Exception(L.T("manca grassetto, corsivo, carattere o dimensione", "bold, italic, font or size missing"));
                        for (int r = g.R1; r <= g.R2; r++)
                            for (int c = g.C1; c <= g.C2; c++)
                            {
                                if (bold != null) s.SetBold(r, c, bold.Value);
                                if (italic != null) s.SetItalic(r, c, italic.Value);
                                if (family != null) s.SetFont(r, c, family);
                                if (sized) s.SetSize(r, c, pt);
                            }
                        touched = g;
                        return true;
                    }
                case "align":
                    {
                        Range g = RangeArg(d, op, "range");
                        if ((long)g.Rows * g.Cols > 100000) throw new Exception(L.T("troppe celle da formattare", "too many cells to format"));
                        string a = (Str(op, "align") ?? "").Trim().ToLowerInvariant();
                        int al = a == "left" ? Cell.AlignLeft : a == "center" || a == "centre" ? Cell.AlignCenter : a == "right" ? Cell.AlignRight
                               : a == "auto" || a == "general" || a.Length == 0 ? 0 : -1;
                        if (al < 0) throw new Exception(L.F("allineamento sconosciuto \"{0}\"", "unknown alignment \"{0}\"", a));
                        for (int r = g.R1; r <= g.R2; r++)
                            for (int c = g.C1; c <= g.C2; c++) s.SetAlign(r, c, al);
                        touched = g;
                        return true;
                    }
                case "merge":
                    {
                        Range g = RangeArg(d, op, "range");
                        if (g.Rows == 1 && g.Cols == 1) throw new Exception(L.T("servono almeno due celle da unire", "at least two cells are needed to merge"));
                        if ((long)g.Rows * g.Cols > 100000) throw new Exception(L.T("area troppo grande da unire", "area too large to merge"));
                        s.Merge(g);
                        if (Bool(op, "center") == true) s.SetAlign(g.R1, g.C1, Cell.AlignCenter);
                        touched = g;
                        return true;
                    }
                case "unmerge":
                    {
                        Range g = RangeArg(d, op, "range");
                        s.Unmerge(g);
                        touched = g;
                        return true;
                    }
                case "border":
                    {
                        Range g = RangeArg(d, op, "range");
                        if ((long)g.Rows * g.Cols > 100000) throw new Exception(L.T("troppe celle per i bordi", "too many cells for borders"));
                        string type = (Str(op, "type") ?? "all").Trim().ToLowerInvariant();
                        if (Array.IndexOf(new[] { "all", "outline", "inside", "top", "bottom", "left", "right", "none" }, type) < 0)
                            throw new Exception(L.F("tipo di bordo sconosciuto \"{0}\"", "unknown border type \"{0}\"", type));
                        s.SetBorders(g, type, Bool(op, "thick") == true ? 2 : 1);
                        touched = g;
                        return true;
                    }
                case "color":
                    {
                        Range g = RangeArg(d, op, "range");
                        if ((long)g.Rows * g.Cols > 100000) throw new Exception(L.T("troppe celle da colorare", "too many cells to color"));
                        bool hasFill = op.ContainsKey("fill"), hasText = op.ContainsKey("text");
                        int fill = hasFill ? ColorArg(Str(op, "fill")) : 0, text = hasText ? ColorArg(Str(op, "text")) : 0;
                        if (!hasFill && !hasText) throw new Exception(L.T("colore mancante", "color missing"));
                        for (int r = g.R1; r <= g.R2; r++)
                            for (int c = g.C1; c <= g.C2; c++)
                            {
                                if (hasFill) s.SetFill(r, c, fill);
                                if (hasText) s.SetTextColor(r, c, text);
                            }
                        touched = g;
                        return true;
                    }
            }
            throw new Exception(L.F("operazione sconosciuta \"{0}\"", "unknown operation \"{0}\"", kind));
        }

        // Il foglio come testo per il modello: una riga per riga del foglio, le formule con il loro risultato
        string SheetContext(Doc d)
        {
            var s = d.Sheet;
            var sb = new StringBuilder();
            int rows = s.UsedRows, cols = s.UsedCols;
            var sel = Sel(d);
            var cur = d.Grid.CurrentCell;
            sb.Append("Sheet \"").Append(d.Title).Append("\"");
            if (rows == 0) sb.Append(" is empty.");
            else sb.Append(": used range A1:").Append(Sheet.Address(rows - 1, cols - 1)).Append(" (").Append(rows).Append(" rows, ").Append(cols).Append(" columns).");
            if (cur != null) sb.Append(" Active cell: ").Append(Sheet.Address(cur.RowIndex, cur.ColumnIndex)).Append(".");
            if (sel.Rows * sel.Cols > 1) sb.Append(" Selection: ").Append(sel).Append(".");
            sb.Append(" Decimal separator shown to the user: \"").Append(CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator).Append("\".\n");
            if (rows == 0) return sb.ToString();
            if (s.Merges.Count > 0)
                sb.Append("Merged ranges: ").Append(string.Join(", ", s.Merges.Take(60).Select(m => m.ToString()))).Append(s.Merges.Count > 60 ? ", …" : "").Append(".\n");
            sb.Append("Cells (row number, then column=content; formulas as =FORMULA → result):\n");
            CellLines(s, sb, 40000);
            return sb.ToString();
        }

        static void CellLines(Sheet s, StringBuilder sb, int maxChars)
        {
            int rows = s.UsedRows, cols = s.UsedCols, start = sb.Length;
            for (int r = 0; r < rows; r++)
            {
                var line = new StringBuilder();
                for (int c = 0; c < cols && c < 60; c++)
                {
                    var x = s.Get(r, c);
                    if (x == null || (string.IsNullOrEmpty(x.Raw) && !x.HasStyle)) continue;
                    line.Append(" | ").Append(Sheet.ColName(c)).Append('=');
                    object v;
                    try { v = s.Value(r, c); } catch (CalcError e) { v = new ErrorValue(e.Code); }
                    string shown = v is double ? ((double)v).ToString("G15", CultureInfo.InvariantCulture) : Sheet.Text(v);
                    if (Formula.IsFormula(x.Raw)) line.Append(x.Raw).Append(" → ").Append(Short(shown, 80));
                    else line.Append(Short(shown, 200));
                    if (x.Format != null) line.Append(" [format ").Append(x.Format).Append(']');
                    if (x.Fill != 0) line.Append(" [fill ").Append(ColorText(x.Fill)).Append(']');
                    if (x.Color != 0) line.Append(" [text ").Append(ColorText(x.Color)).Append(']');
                    if (x.Bold) line.Append(" [bold]");
                    if (x.Italic) line.Append(" [italic]");
                    if (x.Font != null) line.Append(" [font ").Append(x.Font).Append(']');
                    if (x.Size != 0) line.Append(" [size ").Append(x.Size.ToString(CultureInfo.InvariantCulture)).Append(']');
                    if (x.Align != 0) line.Append(x.Align == Cell.AlignLeft ? " [align left]" : x.Align == Cell.AlignCenter ? " [align center]" : " [align right]");
                    if (x.Borders != 0)
                    {
                        // [border top bottom-thick]
                        var sides = new List<string>();
                        string[] names = { "top", "right", "bottom", "left" };
                        for (int side = 0; side < 4; side++)
                            if (x.Border(side) != 0) sides.Add(names[side] + (x.Border(side) == 2 ? "-thick" : ""));
                        line.Append(" [border ").Append(string.Join(" ", sides)).Append(']');
                    }
                }
                if (line.Length == 0) continue;
                if (sb.Length - start + line.Length > maxChars)
                {
                    sb.Append("… (").Append(rows - r).Append(" more rows not shown; the last used row is ").Append(rows).Append(")\n");
                    break;
                }
                sb.Append(r + 1).Append(line).Append('\n');
            }
        }

        static string Short(string s, int max)
        {
            s = (s ?? "").Replace("\r", "").Replace("\n", " ⏎ ");
            return s.Length <= max ? s : s.Substring(0, max - 1) + "…";
        }

        // ---------- celle =AI("...") ----------

        // Risposte già ricevute (anche tra un avvio e l'altro): impronta della richiesta -> valore
        readonly Dictionary<string, object> aiCache = new Dictionary<string, object>();
        readonly Queue<KeyValuePair<string, string[]>> aiQueue = new Queue<KeyValuePair<string, string[]>>();
        readonly HashSet<string> aiQueued = new HashSet<string>();
        bool aiWorking, aiPumpScheduled;
        static string AiCachePath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CorbolCalc", "ai-cells.txt"); } }

        static string Hash(string s)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(s))).Replace("-", "").Substring(0, 32);
        }

        void LoadAiCache()
        {
            try
            {
                if (!File.Exists(AiCachePath)) return;
                foreach (var ln in File.ReadAllLines(AiCachePath, Encoding.UTF8))
                {
                    var p = ln.Split(new[] { '\t' }, 2);
                    if (p.Length < 2 || p[1].Length < 2) continue;
                    string v = p[1].Substring(2).Replace("\\n", "\n").Replace("\\t", "\t").Replace("\\\\", "\\");
                    double d;
                    if (p[1].StartsWith("n:") && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) aiCache[p[0]] = d;
                    else aiCache[p[0]] = v;
                }
            }
            catch { }
        }

        static void SaveAiResult(string key, object v)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(AiCachePath));
                string s = v is double ? "n:" + ((double)v).ToString("R", CultureInfo.InvariantCulture)
                                       : "s:" + v.ToString().Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "").Replace("\n", "\\n");
                File.AppendAllText(AiCachePath, key + "\t" + s + "\r\n", new UTF8Encoding(false));
            }
            catch { }
        }

        // Chiamata durante il calcolo: il valore se c'è già, altrimenti null (la cella mostra "…") e la richiesta va in coda
        object AiCell(Doc d, int r, int c, string prompt, string input)
        {
            string key = Hash(prompt + "\u0001" + input);
            d.AiKeys[Sheet.Key(r, c)] = key;
            object v;
            if (aiCache.TryGetValue(key, out v)) return v;
            if (!aiQueued.Contains(key))
            {
                aiQueued.Add(key);
                aiQueue.Enqueue(new KeyValuePair<string, string[]>(key, new[] { prompt, input }));
                if (!aiPumpScheduled && !aiWorking)
                {
                    aiPumpScheduled = true;
                    BeginInvoke((MethodInvoker)PumpAiCells);   // non durante il disegno della griglia
                }
            }
            return null;
        }

        void PumpAiCells()
        {
            aiPumpScheduled = false;
            if (aiWorking || aiQueue.Count == 0) return;
            string why;
            var p = AiProvider(out why);
            if (p == null || !Consent(p))
            {
                // senza assistente le celle mostrano #AI!; "Ricalcola" le riprova
                while (aiQueue.Count > 0)
                {
                    var k = aiQueue.Dequeue();
                    aiCache[k.Key] = new ErrorValue("#AI!");
                    aiQueued.Remove(k.Key);
                }
                Msg(why ?? L.T("Celle =AI: invio non autorizzato.", "=AI cells: sending not allowed."));
                RefreshAll();
                return;
            }
            aiWorking = true;
            var job = aiQueue.Dequeue();
            Msg(L.F("=AI: {0} sta rispondendo… ({1} in coda)", "=AI: {0} is answering… ({1} queued)", p.Name, aiQueue.Count));
            var t = new Thread(delegate ()
            {
                object value;
                try
                {
                    var req = AiRequest.Simple(
                        "You compute the value of one spreadsheet cell. Reply with ONLY the value: no explanation, no quotes, no Markdown, one line. " +
                        "Numbers in plain form with a dot as decimal separator. Answer in the language of the instruction unless it asks otherwise.",
                        "Instruction: " + job.Value[0] + (job.Value[1].Length > 0 ? "\n\nInput:\n" + job.Value[1] : ""));
                    req.MaxTokens = 400;
                    var res = p.Run(req, delegate (string x) { }, CancellationToken.None);
                    if (!res.Ok) value = new ErrorValue("#AI!");
                    else value = CleanCell(res.Text);
                    if (!res.Ok)
                    {
                        string err = res.Error ?? "";
                        BeginInvoke((MethodInvoker)delegate { Msg("=AI: " + err); });
                    }
                }
                catch (Exception ex)
                {
                    value = new ErrorValue("#AI!");
                    string err = ex.Message;
                    try { BeginInvoke((MethodInvoker)delegate { Msg("=AI: " + err); }); } catch { }
                }
                try
                {
                    BeginInvoke((MethodInvoker)delegate
                    {
                        aiCache[job.Key] = value;
                        aiQueued.Remove(job.Key);
                        if (!(value is ErrorValue)) SaveAiResult(job.Key, value);
                        aiWorking = false;
                        RefreshAll();
                        if (aiQueue.Count > 0) PumpAiCells();
                        else if (!(value is ErrorValue)) Msg(L.T("=AI: fatto.", "=AI: done."));
                    });
                }
                catch { }
            }) { IsBackground = true, Name = "CorbolCalc =AI" };
            t.Start();
        }

        static object CleanCell(string text)
        {
            string t = Regex.Replace(text ?? "", @"<think>[\s\S]*?</think>", "").Trim();
            t = t.Trim('`').Trim();
            if (t.Length > 1 && ((t[0] == '"' && t[t.Length - 1] == '"') || (t[0] == '\'' && t[t.Length - 1] == '\''))) t = t.Substring(1, t.Length - 2);
            if (t.Length > 2000) t = t.Substring(0, 2000);
            double d;
            if (Regex.IsMatch(t, @"^-?\d+(\.\d+)?$") && double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return d;
            return t;
        }

        void RefreshAll()
        {
            foreach (var d in docs)
            {
                d.Sheet.Changed();
                d.Grid.Invalidate();
                if (d.Page == null) continue;
                foreach (var it in d.Page.Items) if (it.IsTable) it.Sheet.Changed();
                d.View.Invalidate();
            }
            UpdateCellBar();
            UpdateStats();
        }

        // Le celle =AI selezionate (o quelle con errore) si chiedono di nuovo
        void RetryAiCells()
        {
            var d = active;
            if (d == null) return;
            var g = Sel(d);
            int n = 0;
            foreach (var kv in d.AiKeys.ToList())
            {
                int r = Sheet.KeyRow(kv.Key), c = Sheet.KeyCol(kv.Key);
                if (r < g.R1 || r > g.R2 || c < g.C1 || c > g.C2) continue;
                if (aiCache.Remove(kv.Value)) n++;
            }
            foreach (var k in aiCache.Where(kv => kv.Value is ErrorValue).Select(kv => kv.Key).ToList()) { aiCache.Remove(k); n++; }
            Msg(n > 0 ? L.F("=AI: {0} celle da ricalcolare", "=AI: {0} cells to recalculate", n) : L.T("Nessuna cella =AI nella selezione", "No =AI cell in the selection"));
            RefreshAll();
        }
    }
}
