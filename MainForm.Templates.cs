// Foglio libero: logo e immagini, e modelli ("nuovo preventivo" apre un foglio già pronto).
// I modelli sono file .corbolcalc in %APPDATA%\CorbolCalc\modelli. Nei testi e nelle celle di un modello {data}, {data+30}, {anno} e {numero}
// diventano valori veri quando si apre un foglio nuovo. Il numero riparte da 1 ogni anno e si consuma solo salvando, stampando o facendo il PDF.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace CorbolCalc
{
    static class Templates
    {
        public static string Dir = Path.Combine(Settings.Dir, "modelli");

        public static string Clean(string name) { return Regex.Replace((name ?? "").Trim().TrimEnd('.'), "[\\\\/:*?\"<>|=]", "").Trim(); }
        public static string PathOf(string name) { return Path.Combine(Dir, name + PageDoc.Ext); }

        public static List<string> Names()
        {
            try { return Directory.Exists(Dir) ? Directory.GetFiles(Dir, "*" + PageDoc.Ext).Select(Path.GetFileNameWithoutExtension).OrderBy(x => x).ToList() : new List<string>(); }
            catch { return new List<string>(); }
        }

        public static string Find(string said)
        {
            string p = PageDoc.Plain(said);
            return p.Length == 0 ? null : Names().FirstOrDefault(n => PageDoc.Plain(n) == p);
        }

        // Ultimo numero usato quest'anno (0 = nessuno)
        static string Key(string name) { return "template.number." + name.ToLowerInvariant(); }

        public static int Last(string name)
        {
            var parts = Settings.Get(Key(name), "").Split(':');
            int year, n;
            return parts.Length == 2 && int.TryParse(parts[0], out year) && int.TryParse(parts[1], out n) && year == DateTime.Today.Year ? n : 0;
        }

        public static void SetLast(string name, int n)
        {
            Settings.Set(Key(name), DateTime.Today.Year + ":" + n);
            Settings.Save();
        }

        static readonly Regex Field = new Regex(@"\{\s*(?:(data|date)(?:\s*\+\s*(\d{1,4}))?|(anno|year)|(numero|number))\s*\}", RegexOptions.IgnoreCase);

        public static bool UsesNumber(PageDoc p) { return Texts(p).Any(t => Field.Matches(t).Cast<Match>().Any(m => m.Groups[4].Success)); }

        static IEnumerable<string> Texts(PageDoc p)
        {
            return p.Items.Select(x => x.Text).Concat(p.Items.Where(x => x.IsTable).SelectMany(x => x.Sheet.All.Select(k => k.Value.Raw))).Where(t => t != null);
        }

        static string Fill(string t, int number)
        {
            return Field.Replace(t, m =>
            {
                if (m.Groups[1].Success)
                    return DateTime.Today.AddDays(m.Groups[2].Success ? int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) : 0).ToString("d", CultureInfo.CurrentCulture);
                return (m.Groups[3].Success ? DateTime.Today.Year : number).ToString(CultureInfo.InvariantCulture);
            });
        }

        public static void Fill(PageDoc p, int number)
        {
            foreach (var it in p.Items)
            {
                it.Text = Fill(it.Text, number);
                if (!it.IsTable) continue;
                foreach (var kv in it.Sheet.All.ToList())
                    if (kv.Value.Raw != null && kv.Value.Raw.IndexOf('{') >= 0) it.Sheet.SetRaw(Sheet.KeyRow(kv.Key), Sheet.KeyCol(kv.Key), Fill(kv.Value.Raw, number));
            }
        }

        // Un preventivo da cui partire: l'utente cambia i dati dell'azienda e lo salva
        public static PageDoc Sample(byte[] logo)
        {
            var p = new PageDoc();
            Func<string, string, double, double, double, bool, PageItem> text = (name, t, x, y, size, bold) =>
            {
                var i = p.Add(false, name);
                i.Text = t; i.X = x; i.Y = y; i.Size = size; i.Bold = bold;
                return i;
            };
            double top = 18;
            if (logo != null)
            {
                var l = p.AddImage(logo, "Logo", true);
                l.X = 20; l.Y = 15;
                top = 15 + p.Bounds(l).Height + 3;
            }
            text(L.T("Azienda", "Company"), L.T("La tua azienda", "Your company"), 20, top, 14, true);
            text(L.T("Recapiti", "Contacts"), L.T("Via e numero, città\nP. IVA 00000000000\nTelefono ed email", "Street, city\nVAT no. 00000000000\nPhone and email"), 20, top + 10, 9, false);
            text(L.T("Cliente", "Customer"), L.T("Spett.le\nNome del cliente\nIndirizzo", "To\nCustomer name\nAddress"), 125, 45, 11, false);
            var title = text(L.T("Titolo", "Title"), L.T("Preventivo n. {numero}/{anno}", "Quote no. {number}/{year}"), 20, 75, 22, true);
            title.Color = Color.FromArgb(4, 120, 87).ToArgb();
            text(L.T("Data", "Date"), L.T("Data: {data}", "Date: {date}"), 20, 88, 10, false);

            var tab = p.Add(true, L.T("Conto", "Items"));
            var s = tab.Sheet;
            tab.MinRows = 10; tab.MinCols = 4;
            string[] head = { L.T("Descrizione", "Description"), L.T("Quantità", "Quantity"), L.T("Prezzo", "Price"), L.T("Totale", "Total") };
            for (int c = 0; c < 4; c++)
            {
                s.SetRaw(0, c, head[c]);
                s.SetBold(0, c, true);
                s.SetFill(0, c, Color.FromArgb(226, 243, 235).ToArgb());
                if (c > 0) s.SetAlign(0, c, Cell.AlignRight);
                s.SetBold(9, c, true);
                s.SetBorder(7, c, Sheet.Top, 1);
                s.SetBorder(9, c, Sheet.Top, 2);
            }
            for (int r = 1; r <= 6; r++) s.SetRaw(r, 3, "=IF(B" + (r + 1) + "=\"\",\"\",B" + (r + 1) + "*C" + (r + 1) + ")");
            s.SetRaw(7, 0, L.T("Imponibile", "Subtotal")); s.SetRaw(7, 3, "=SUM(D2:D7)");
            s.SetRaw(8, 0, L.T("IVA 22%", "VAT 22%")); s.SetRaw(8, 3, "=D8*22%");
            s.SetRaw(9, 0, L.T("Totale", "Total")); s.SetRaw(9, 3, "=D8+D9");
            for (int r = 1; r <= 9; r++) { s.SetFormat(r, 2, "#,##0.00 €"); s.SetFormat(r, 3, "#,##0.00 €"); }
            double[] w = { 90, 20, 28, 32 };
            for (int c = 0; c < 4; c++) tab.SetColMm(c, w[c]);
            tab.X = 20; tab.Y = 100;
            text(L.T("Validità", "Validity"), L.T("Offerta valida fino al {data+30}.", "Offer valid until {date+30}."), 20, 175, 10, false);
            return p;
        }
    }

    partial class MainForm
    {
        // ---------- immagini ----------

        static string LogoPath { get { return Path.Combine(Settings.Dir, "logo.img"); } }

        static byte[] SavedLogo()
        {
            try { return File.Exists(LogoPath) ? File.ReadAllBytes(LogoPath) : null; } catch { return null; }
        }

        static void SaveLogo(byte[] data)
        {
            try { Directory.CreateDirectory(Settings.Dir); File.WriteAllBytes(LogoPath, data); } catch { }
        }

        // Il logo già usato altre volte, oppure un file scelto adesso (null = annullato). Il logo scelto resta per i prossimi fogli
        byte[] PickImage(bool logo, bool ask)
        {
            byte[] data = logo && !ask ? SavedLogo() : null;
            if (data != null) return data;
            using (var dlg = new OpenFileDialog { Filter = L.T("Immagini", "Images") + "|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff", Title = logo ? L.T("Scegli il logo", "Choose the logo") : L.T("Scegli l'immagine", "Choose the image") })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return null;
                data = LoadImage(dlg.FileName);
            }
            if (data != null && logo) SaveLogo(data);
            return data;
        }

        byte[] LoadImage(string path)
        {
            try { return PageDoc.PrepareImage(File.ReadAllBytes(path)); }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.F("Impossibile aprire {0}:", "Could not open {0}:", Path.GetFileName(path)) + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
        }

        static bool IsImageFile(string path)
        {
            return Array.IndexOf(new[] { ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff" }, Path.GetExtension(path).ToLowerInvariant()) >= 0;
        }

        void AddImage(Doc d, bool logo)
        {
            d.View.EndAll();
            var data = PickImage(logo, false);
            if (data != null) PlaceImage(d, data, logo, null);
        }

        PageItem PlaceImage(Doc d, byte[] data, bool logo, Action<PageItem> put)
        {
            PageItem it = null;
            d.View.Change(() =>
            {
                it = d.Page.AddImage(data, logo ? "Logo" : L.T("Immagine", "Image"), logo);
                if (put != null) { put(it); d.Page.KeepInside(it); }
                else if (logo) { it.X = it.Y = 15; }
                else PageVoice.PlaceFree(d.Page, it);
            });
            d.View.Select(it);
            return it;
        }

        void ReplaceImage(Doc d, PageItem it)
        {
            bool logo = PageDoc.Plain(it.Name).StartsWith("logo");
            var data = PickImage(logo, true);
            if (data != null) d.View.Change(() => { d.Page.SetImage(it, data); d.Page.KeepInside(it); });
        }

        // Immagini trascinate da Esplora file sul foglio; false = non sono immagini o la scheda è standard
        bool DropImages(string[] paths, Point screen)
        {
            var d = active;
            if (d == null || d.Page == null || !paths.All(IsImageFile)) return false;
            d.View.EndAll();
            var pt = d.View.PointToClient(screen);
            double x = Math.Round(d.View.MmX(pt.X) / 5) * 5, y = d.Page.SnapY(d.View.MmY(pt.Y), 5);
            foreach (var path in paths)
            {
                var data = LoadImage(path);
                if (data == null) continue;
                bool logo = Path.GetFileNameWithoutExtension(path).IndexOf("logo", StringComparison.OrdinalIgnoreCase) >= 0;
                if (logo && SavedLogo() == null) SaveLogo(data);
                double px = x, py = y;
                PlaceImage(d, data, logo, it => { it.X = px; it.Y = py; });
                x += 5; y += 5;
            }
            return true;
        }

        // Immagine negli appunti (uno screenshot, una foto copiata, file copiati da Esplora file)
        bool PasteImage(Doc d)
        {
            var list = new List<byte[]>();
            try
            {
                if (Clipboard.ContainsFileDropList())
                {
                    var files = Clipboard.GetFileDropList().Cast<string>().Where(IsImageFile).ToList();
                    list.AddRange(files.Select(LoadImage).Where(b => b != null));
                }
                else if (Clipboard.ContainsImage())
                    using (var img = Clipboard.GetImage())
                    using (var ms = new MemoryStream())
                    {
                        img.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                        list.Add(PageDoc.PrepareImage(ms.ToArray()));
                    }
            }
            catch (Exception ex) { Msg(ex.Message); }
            foreach (var b in list) PlaceImage(d, b, false, null);
            return list.Count > 0;
        }

        // ---------- modelli ----------

        // Un foglio nuovo dal modello, con data e numero al loro posto
        Doc NewFromTemplate(string name)
        {
            var page = new PageDoc();
            try { page.FromJson(File.ReadAllText(Templates.PathOf(name), Encoding.UTF8)); }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.F("Impossibile aprire {0}:", "Could not open {0}:", name) + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
            var d = new Doc { Page = page, Sheet = new Sheet(), Name = name, Dirty = true };
            if (Templates.UsesNumber(page))
            {
                // i fogli aperti e non ancora salvati hanno già preso il loro numero
                d.Template = name;
                d.Number = Math.Max(Templates.Last(name), docs.Where(x => x.Template == name).Select(x => x.Number).DefaultIfEmpty(0).Max()) + 1;
                d.Name = name + " " + d.Number + "-" + DateTime.Today.Year;
            }
            Templates.Fill(page, d.Number);
            AddDoc(d);
            return d;
        }

        // Salvato, stampato o in PDF: il numero è usato
        static void KeepNumber(Doc d)
        {
            if (d.Template != null && d.Number > Templates.Last(d.Template)) Templates.SetLast(d.Template, d.Number);
        }

        // Salva il foglio aperto come modello; false = annullato o non riuscito
        bool SaveTemplate(Doc d, string name)
        {
            name = Templates.Clean(name);
            if (name.Length == 0) return false;
            if (File.Exists(Templates.PathOf(name)) &&
                MessageBox.Show(this, L.F("Il modello \"{0}\" c'è già. Sostituirlo con questo foglio?", "The template \"{0}\" already exists. Replace it with this page?", name), "CorbolCalc",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return false;
            try
            {
                d.View.EndAll();
                Directory.CreateDirectory(Templates.Dir);
                d.Page.Save(Templates.PathOf(name));
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, L.T("Impossibile salvare:", "Could not save:") + "\n" + ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            Msg(L.F("Modello salvato: {0}. Per usarlo: + > {0}, oppure a voce «nuovo {0}».", "Template saved: {0}. To use it: + > {0}, or say “new {0}”.", name));
            return true;
        }

        void AskSaveTemplate()
        {
            var d = active;
            if (d == null || d.Page == null) { Msg(L.T("I modelli si fanno da un foglio libero A4", "Templates are made from a free A4 page")); return; }
            string name = InputText(L.T("Salva come modello", "Save as template"),
                L.T("Nome del modello. Nei testi puoi scrivere {data}, {data+30}, {anno} e {numero}: ogni foglio nuovo avrà i valori veri.",
                    "Template name. In the texts you can write {date}, {date+30}, {year} and {number}: each new page gets the real values."), d.Template ?? "");
            if (name != null) SaveTemplate(d, name);
        }

        void EditTemplate(string name)
        {
            OpenFiles(new[] { Templates.PathOf(name) });
            Msg(L.T("Stai cambiando il modello: salvando (Ctrl+S) vale per i prossimi fogli.", "You are editing the template: saving (Ctrl+S) applies to the next pages."));
        }

        void CreateSample()
        {
            string name = L.T("Preventivo", "Quote");
            if (!File.Exists(Templates.PathOf(name)))
                try
                {
                    Directory.CreateDirectory(Templates.Dir);
                    Templates.Sample(SavedLogo()).Save(Templates.PathOf(name));
                }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            EditTemplate(name);
        }

        ToolStripMenuItem TemplateMenu()
        {
            var m = new ToolStripMenuItem(L.T("Mo&delli", "&Templates"));
            m.DropDownItems.Add("-");
            m.DropDownOpening += delegate
            {
                m.DropDownItems.Clear();
                m.DropDownItems.Add(Mi(L.T("&Salva questo foglio come modello…", "&Save this page as a template…"), Keys.None, AskSaveTemplate));
                var names = Templates.Names();
                if (!names.Contains(L.T("Preventivo", "Quote"), StringComparer.OrdinalIgnoreCase))
                    m.DropDownItems.Add(Mi(L.T("Crea un &preventivo di esempio", "Create a sample &quote"), Keys.None, CreateSample));
                if (names.Count > 0) m.DropDownItems.Add(new ToolStripSeparator());
                foreach (var n in names)
                {
                    string name = n;
                    var t = new ToolStripMenuItem(name.Replace("&", "&&"));
                    t.DropDownItems.Add(Mi(L.T("&Nuovo foglio", "&New page"), Keys.None, () => NewFromTemplate(name)));
                    t.DropDownItems.Add(Mi(L.T("&Modifica il modello", "&Edit the template"), Keys.None, () => EditTemplate(name)));
                    t.DropDownItems.Add(Mi(L.F("Prossimo n&umero: {0}…", "Next n&umber: {0}…", Templates.Last(name) + 1), Keys.None, () =>
                    {
                        string s = InputText(name, L.T("Numero del prossimo foglio:", "Number of the next page:"), (Templates.Last(name) + 1).ToString());
                        int k;
                        if (s != null && int.TryParse(s.Trim(), out k) && k > 0) Templates.SetLast(name, k - 1);
                    }));
                    t.DropDownItems.Add(Mi(L.T("&Elimina il modello", "&Delete the template"), Keys.None, () =>
                    {
                        if (MessageBox.Show(this, L.F("Eliminare il modello \"{0}\"? I fogli già fatti restano.", "Delete the template \"{0}\"? Pages already made are kept.", name), "CorbolCalc",
                                MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                        try { File.Delete(Templates.PathOf(name)); } catch (Exception ex) { Msg(ex.Message); }
                    }));
                    m.DropDownItems.Add(t);
                }
            };
            return m;
        }

        // "nuovo preventivo", "salva come modello Fattura": valgono in ogni scheda. null = non è un comando sui modelli
        string TemplateCommand(string said)
        {
            string s = said.Trim().TrimEnd('.', '!', ' ');
            var m = Regex.Match(s, @"^(?:(?:apri|crea|fai|fammi|open|create|make)\s+)?(?:un |una |a )?(?:nuov[oa]|new)\s+(.+)$", RegexOptions.IgnoreCase);
            if (m.Success)
            {
                string name = Templates.Find(m.Groups[1].Value);
                if (name == null) return null;
                var d = NewFromTemplate(name);
                return d == null ? null : L.F("Aperto: {0}", "Opened: {0}", d.Title);
            }
            m = Regex.Match(s, @"^(?:salva(?:lo)?|save)\s+(?:(?:questo )?(?:foglio )|this page )?(?:come|as)\s+(?:a )?(?:modello|template)\s+(.+)$", RegexOptions.IgnoreCase);
            if (!m.Success || active == null || active.Page == null) return null;
            string n = m.Groups[1].Value;
            return SaveTemplate(active, char.ToUpper(n[0]) + n.Substring(1)) ? L.F("Modello salvato: {0}", "Template saved: {0}", n) : L.T("Modello non salvato.", "Template not saved.");
        }

        // Una domanda con una riga da scrivere; null = annullato
        string InputText(string title, string label, string value)
        {
            using (var f = new Form { Text = title, Font = Font, FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false, ClientSize = new Size(S(420), S(150)) })
            {
                var lb = new Label { Text = label, Location = new Point(S(14), S(12)), Size = new Size(S(392), S(54)) };
                var box = new TextBox { Text = value, Location = new Point(S(14), S(70)), Width = S(392) };
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Size = new Size(S(90), S(28)), Location = new Point(S(218), S(108)) };
                var no = new Button { Text = L.T("Annulla", "Cancel"), DialogResult = DialogResult.Cancel, Size = new Size(S(90), S(28)), Location = new Point(S(316), S(108)) };
                f.Controls.AddRange(new Control[] { lb, box, ok, no });
                f.AcceptButton = ok;
                f.CancelButton = no;
                f.ActiveControl = box;
                return f.ShowDialog(this) == DialogResult.OK && box.Text.Trim().Length > 0 ? box.Text.Trim() : null;
            }
        }
    }
}
