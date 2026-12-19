// Comandi del foglio libero detti (o scritti) in modo semplice: si eseguono subito, senza chiamare l'assistente.
//   "scrivi Preventivo in B3", "tabella 5 righe e 3 colonne in C8", "sposta la tabella in B12", "sposta il titolo 2 centimetri a destra",
//   "metti il totale sotto la tabella", "centra il titolo", "titolo in grassetto", "più grande", "elimina testo 2", "annulla"
// Quello che non si riconosce per intero (Run restituisce null) va all'assistente.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace CorbolCalc
{
    static class PageVoice
    {
        const RegexOptions IC = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

        // ---------- numeri e posizioni ----------

        internal static readonly string[] Numbers =
        {
            "zero", "uno", "due", "tre", "quattro", "cinque", "sei", "sette", "otto", "nove", "dieci", "undici", "dodici", "tredici", "quattordici", "quindici",
            "sedici", "diciassette", "diciotto", "diciannove", "venti", "ventuno", "ventidue", "ventitre", "ventiquattro", "venticinque", "ventisei", "ventisette",
            "ventotto", "ventinove", "trenta"
        };
        static readonly Dictionary<string, char> Letters = new Dictionary<string, char>
        {
            { "bi", 'B' }, { "ci", 'C' }, { "di", 'D' }, { "effe", 'F' }, { "gi", 'G' }, { "acca", 'H' }, { "elle", 'L' }, { "emme", 'M' }, { "enne", 'N' },
            { "pi", 'P' }, { "cu", 'Q' }, { "qu", 'Q' }, { "erre", 'R' }, { "esse", 'S' }, { "ti", 'T' }, { "vu", 'V' }, { "vi", 'V' }, { "zeta", 'Z' }, { "kappa", 'K' }
        };

        const string NumRx = @"\d+(?:[.,]\d+)?|[a-zèé]+";
        const string UnitRx = @"mm|millimetr[io]|cm|centimetr[io]|millimeters?|centimeters?";

        static bool Number(string s, out double v)
        {
            s = (s ?? "").Trim().ToLowerInvariant().Replace('é', 'e').Replace('è', 'e');
            if (s == "un" || s == "una" || s == "one") { v = 1; return true; }
            v = Array.IndexOf(Numbers, s);
            if (v >= 0) return true;
            return double.TryParse(s.Replace(',', '.'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v);
        }

        static bool Mm(string num, string unit, out double v)
        {
            if (!Number(num, out v)) return false;
            if (unit.StartsWith("c", StringComparison.OrdinalIgnoreCase)) v *= 10;
            return true;
        }

        // "B3", "b 3", "bi tre", "colonna B riga 3", "B3-E5", "3 cm da sinistra e 5 cm dall'alto"
        public static bool Coord(PageDoc p, string s, out double x, out double y)
        {
            x = y = 0;
            s = (s ?? "").Trim().TrimEnd('.', ',', '!');
            s = Regex.Replace(s, @"^(?:la |il )?(?:casella|cella|quadretto|quadrato|posizione|punto|cell|square)\s+", "", IC);
            if (p.ParseAddress(s, out x, out y)) return true;
            var m = Regex.Match(s, @"^(?:colonna|column)\s+([a-z]+)\s*,?\s*(?:e\s+)?(?:riga|row)\s+(" + NumRx + ")$", IC);
            if (!m.Success) m = Regex.Match(s, @"^([a-z]+)\s*[ ,]\s*(" + NumRx + ")$", IC);
            if (m.Success)
            {
                string l = m.Groups[1].Value.ToLowerInvariant();
                char named;
                string letter = Letters.TryGetValue(l, out named) ? named.ToString() : l.Length == 1 ? l : null;
                double n;
                return letter != null && Number(m.Groups[2].Value, out n) && p.ParseAddress(letter + n.ToString(CultureInfo.InvariantCulture), out x, out y);
            }
            m = Regex.Match(s, @"^(?:a\s+)?(" + NumRx + @")\s*(" + UnitRx + @")\s+(?:da|from)\s*(?:lla |the )?(?:sinistra|left)\s*,?\s*(?:e\s+|and\s+)?(?:a\s+)?(" + NumRx + @")\s*(" + UnitRx + @")\s+(?:dall'|dall’|dal |from )\s*(?:the )?(?:alto|top)$", IC);
            return m.Success && Mm(m.Groups[1].Value, m.Groups[2].Value, out x) && Mm(m.Groups[3].Value, m.Groups[4].Value, out y) && x < p.Width && y < p.Height;
        }

        const double Margin = 15;
        static readonly HashSet<string> Filler = new HashSet<string> { "in", "a", "al", "alla", "nel", "nella", "del", "della", "di", "foglio", "pagina", "the", "of", "page", "at", "to" };

        // Mette l'elemento nella posizione detta: una casella oppure "in alto a destra", "al centro", "in fondo"...
        public static bool MoveTo(PageDoc p, PageItem it, string place)
        {
            double was = it.Y;
            int page = p.PageOf(it);
            string rest;
            if (PageIn(p, place, page, out page, out rest))
            {
                it.Y = page * p.Height + p.LocalY(it);
                if (rest.Length == 0)
                {
                    // un elemento appena creato cerca un posto libero in quella pagina
                    if (it.X == 0 && p.LocalY(it) == 0) { p.Current = page; PlaceFree(p, it); }
                    else p.KeepInside(it);
                    return true;
                }
                place = rest;
            }
            if (MoveInPage(p, it, place, page * p.Height)) return true;
            it.Y = was;
            return false;
        }

        // "B3 a pagina 2", "in alto nella seconda pagina": la pagina (da 0) e il resto della posizione
        static readonly string[] Ordinals = { "prima", "seconda", "terza", "quarta", "quinta", "sesta", "settima", "ottava", "nona", "decima" };

        public static bool PageIn(PageDoc p, string place, int now, out int page, out string rest)
        {
            page = now;
            rest = (place ?? "").Trim();
            var m = Regex.Match(rest, @"(?:^|[\s,]+)(?:(?:a|in|di|della|nella|alla|sulla|on|to|at)\s+)?(?:(?:pagina|page)\s+(" + NumRx + @")|(prima|seconda|terza|quarta|quinta|sesta|settima|ottava|nona|decima|prossima|ultima)\s+pagina)(?=$|[\s,])", IC);
            if (!m.Success)
                return false;
            string w = (m.Groups[1].Value + m.Groups[2].Value).ToLowerInvariant();
            int pages = p.Pages, to;
            double n;
            if (w == "successiva" || w == "seguente" || w == "prossima" || w == "next") to = now + 1;
            else if (w == "precedente" || w == "previous") to = now - 1;
            else if (w == "ultima" || w == "last") to = pages - 1;
            else if (Array.IndexOf(Ordinals, w) >= 0) to = Array.IndexOf(Ordinals, w);
            else if (Number(w, out n)) to = (int)n - 1;
            else return false;
            if (to < 0 || to > pages || to > 199) return false;     // al massimo una pagina nuova in fondo
            page = to;
            rest = (rest.Substring(0, m.Index) + " " + rest.Substring(m.Index + m.Length)).Trim(' ', ',');
            return true;
        }

        static bool MoveInPage(PageDoc p, PageItem it, string place, double pageY)
        {
            double x, y;
            if (Coord(p, place, out x, out y)) { it.X = x; it.Y = pageY + y; p.KeepInside(it); return true; }
            bool top = false, bottom = false, left = false, right = false, center = false;
            foreach (var w in Regex.Split((place ?? "").ToLowerInvariant(), @"[^a-zàèéìòù]+").Where(s => s.Length > 0))
            {
                if (w == "alto" || w == "top" || w == "cima") top = true;
                else if (w == "basso" || w == "bottom" || w == "fondo") bottom = true;
                else if (w == "sinistra" || w == "left") left = true;
                else if (w == "destra" || w == "right") right = true;
                else if (w == "centro" || w == "center" || w == "middle" || w == "mezzo") center = true;
                else if (!Filler.Contains(w)) return false;
            }
            if (!(top || bottom || left || right || center) || (top && bottom) || (left && right)) return false;
            var b = p.Bounds(it);
            bool vert = top || bottom, horiz = left || right;
            double full = Math.Min(p.Height - 2 * Margin, p.FullHeight(it));
            if (top) it.Y = pageY + Margin; else if (bottom) it.Y = pageY + p.Height - Margin - full; else if (center && (horiz || !vert)) it.Y = pageY + (p.Height - full) / 2;
            if (left) it.X = Margin; else if (right) it.X = p.Width - Margin - b.Width; else if (center) it.X = (p.Width - b.Width) / 2;
            p.KeepInside(it);
            return true;
        }

        // Accanto a un altro elemento, a "gap" mm: where = below, above, right, left
        public static void MoveNear(PageDoc p, PageItem it, PageItem other, string where, double gap)
        {
            var b = p.Bounds(it);
            var o = p.Bounds(other);
            if (where == "above") { it.X = o.X; it.Y = o.Y - gap - p.FullHeight(it); }
            else if (where == "right") { it.X = o.Right + gap; it.Y = o.Y; }
            else if (where == "left") { it.X = o.X - gap - b.Width; it.Y = o.Y; }
            else { it.X = o.X; it.Y = p.Bottom(other) + gap; p.FitDown(it); }
            p.KeepInside(it);
        }

        // Dove mettere un elemento nuovo se non si dice: sotto tutti gli altri
        public static void PlaceFree(PageDoc p, PageItem it)
        {
            it.X = 20;
            double need = it.IsTable ? it.RowsH(0, Math.Min(3, it.Rows)) : p.FullHeight(it);
            for (int page = Math.Max(0, Math.Min(p.Current, p.Pages - 1)); page < 200; page++)
            {
                // il punto più basso già occupato in questa pagina, anche da una tabella che continua
                double low = 0;
                foreach (var x in p.Items.Where(i => i != it))
                    if (x.IsTable) { foreach (var s in p.Slices(x)) if (s.Page == page) low = Math.Max(low, s.R.Bottom - page * p.Height); }
                    else if (x.Repeat ? p.LocalY(x) < p.Height / 2 : p.PageOf(x) == page) low = Math.Max(low, p.LocalY(x) + p.FullHeight(x));
                double at = low == 0 ? 20 : Math.Ceiling((low + 5) / 5) * 5;
                it.Y = page * p.Height + at;
                if (at + need <= p.Height - PageDoc.EndMargin || low == 0) break;
            }
            p.KeepInside(it);
        }

        // ---------- comandi ----------

        // La risposta da mostrare, o null se il comando non è tra quelli semplici
        public static string Run(PageView v, string said)
        {
            var p = v.Page;
            string s = Regex.Replace((said ?? "").Trim(), @"\s+", " ").TrimEnd('.', '!', '?', ' ');
            if (s.Length == 0) return null;
            Match m;

            if (Regex.IsMatch(s, @"^(annulla|torna indietro|undo)$", IC)) return v.Undo() ? L.T("Annullato.", "Undone.") : L.T("Non c'è niente da annullare.", "Nothing to undo.");
            if (Regex.IsMatch(s, @"^(ripeti|rifai|redo)$", IC)) return v.Redo() ? L.T("Ripetuto.", "Redone.") : L.T("Non c'è niente da ripetere.", "Nothing to redo.");

            string pg = Pages(v, s);
            if (pg != null) return pg;

            // ogni altro comando lavora sugli elementi come sono adesso (chiude il testo o la tabella in scrittura)
            v.EndAll();

            string words = Words(v, s);        // prima di "togli", che elimina
            if (words != null) return words;

            if ((m = Regex.Match(s, @"^(?:seleziona|prendi|select)\s+(.+)$", IC)).Success)
            {
                var it = p.Find(m.Groups[1].Value, v.Selected);
                if (it == null) return null;
                v.Select(it); v.Reveal(it);
                return PageView.Where(p, it);
            }
            if ((m = Regex.Match(s, @"^(?:elimina|cancella|rimuovi|togli|delete|remove)(?:\s+(.+))?$", IC)).Success)
            {
                var it = m.Groups[1].Success ? p.Find(m.Groups[1].Value, v.Selected) : v.Selected;
                if (it == null) return null;
                v.Change(() => p.Items.Remove(it));
                v.Select(null);
                return L.F("Eliminato: {0} («annulla» lo rimette).", "Deleted: {0} (“undo” brings it back).", it.Name);
            }
            return Picture(v, s) ?? Table(v, s) ?? Typeface(v, s) ?? Style(v, s) ?? Move(v, s) ?? Text(v, s) ?? Bare(v, s);
        }

        // "metti il logo in alto a sinistra" quando il logo ancora non c'è, "aggiungi un'immagine", "cambia il logo"
        static string Picture(PageView v, string s)
        {
            var p = v.Page;
            if (v.PickImage == null) return null;
            var m = Regex.Match(s, @"^(?:cambia|sostituisci|change|replace)\s+(.+)$", IC);
            if (m.Success)
            {
                var old = p.Find(Regex.Replace(m.Groups[1].Value, "^(?:l'|l’|un'|un’)", "", IC), v.Selected);
                if (old == null || !old.IsImage) return null;
                var fresh = v.PickImage(PageDoc.Plain(old.Name).StartsWith("logo"), true);
                if (fresh == null) return L.T("Immagine non cambiata.", "Image not changed.");
                v.Change(() => { p.SetImage(old, fresh); p.KeepInside(old); });
                return Done(v, old);
            }
            m = Regex.Match(s, @"^(?:(aggiungi|inserisci|metti|add|insert|put)\s+)?(?:il |un |una |la |l'|l’|un'|un’|the |an |a )?(?:mio )?(logo|immagine|foto|image|picture|photo)(?:\s+(.+))?$", IC);
            if (!m.Success) return null;
            bool verb = m.Groups[1].Success, logo = m.Groups[2].Value.StartsWith("l", StringComparison.OrdinalIgnoreCase), rest = m.Groups[3].Success;
            bool adds = Regex.IsMatch(m.Groups[1].Value, "^(aggiungi|inserisci|add|insert)$", IC);
            if (!verb && !rest) return null;
            // c'è già: "metti il logo in..." lo sposta
            if (p.Find(m.Groups[2].Value, v.Selected) != null && (logo || !adds)) return null;
            string before, place = null;
            if (rest && (!SplitPlace(p, m.Groups[3].Value, out before, out place) || before.Length > 0)) return null;
            var data = v.PickImage(logo, false);
            if (data == null) return L.T("Nessuna immagine scelta.", "No image chosen.");
            PageItem it = null;
            v.Change(() =>
            {
                it = p.AddImage(data, logo ? "Logo" : L.T("Immagine", "Image"), logo);
                if (place != null && MoveTo(p, it, place)) return;
                if (logo) it.X = it.Y = Margin; else PlaceFree(p, it);
            });
            return Done(v, it);
        }

        // Senza verbo: "logo in alto a sinistra", "totale in B12"
        static string Bare(PageView v, string s)
        {
            string before, place;
            if (!SplitPlace(v.Page, s, out before, out place) || before.Length == 0) return null;
            var it = v.Page.Find(before, v.Selected);
            if (it == null) return null;
            v.Change(() => MoveTo(v.Page, it, place));
            return Done(v, it);
        }

        // Comandi sulle pagine
        static string Pages(PageView v, string s)
        {
            var p = v.Page;
            int page;
            string rest;
            if (Regex.IsMatch(s, @"^(?:(?:aggiungi|inserisci|crea|fai|add|insert)\s+)?(?:una |un'|a )?(?:nuova |altra |new )?(?:pagina|page)(?: nuova)?$", IC))
            {
                v.Change(() => p.MinPages = p.Pages + 1);
                v.GoTo(p.Pages - 1);
                return L.F("Aggiunta la pagina {0}.", "Added page {0}.", p.Pages);
            }
            var m = Regex.Match(s, @"^(?:elimina|cancella|togli|rimuovi|delete|remove)\s+(?:la |the )?(questa pagina|this page|.*\bpagina\b.*|page\s.+)$", IC);
            if (m.Success && !Regex.IsMatch(s, "numer", IC))
            {
                string w = m.Groups[1].Value;
                if (Regex.IsMatch(w, "^(questa pagina|this page)$", IC)) { page = p.Current; rest = ""; }
                else if (!PageIn(p, w, p.Current, out page, out rest)) return null;
                if (rest.Length > 0 || page >= p.Pages) return null;
                if (p.Pages == 1) return L.T("C'è una pagina sola.", "There is only one page.");
                var on = p.ContinuedOn(page);
                if (on != null) return L.F("In questa pagina continua «{0}»: accorcia la tabella o eliminala.", "“{0}” continues on this page: shorten or delete the table.", on.Name);
                v.Change(() => p.DeletePage(page));
                if (v.Selected != null && !p.Items.Contains(v.Selected)) v.Select(null);
                return L.F("Eliminata la pagina {0} («annulla» la rimette).", "Deleted page {0} (“undo” brings it back).", page + 1);
            }
            m = Regex.Match(s, @"^(?:vai|mostra|go to|show)?\s*(?:a |alla |la )?((?:pagina|page) .+|\w+ pagina)$", IC);
            int num;
            if (m.Success && int.TryParse(Regex.Match(m.Groups[1].Value, @"^(?:pagina|page) (\d+)$", IC).Groups[1].Value, out num) && (num < 1 || num > p.Pages))
                return L.F("Le pagine sono {0}.", "There are {0} pages.", p.Pages);
            if (m.Success && PageIn(p, m.Groups[1].Value, p.Current, out page, out rest) && rest.Length == 0)
            {
                if (page >= p.Pages) return L.F("Le pagine sono {0}.", "There are {0} pages.", p.Pages);
                v.GoTo(page);
                return L.F("Pagina {0} di {1}.", "Page {0} of {1}.", page + 1, p.Pages);
            }
            m = Regex.Match(s, @"^(?:(?:ripeti|metti|copia|repeat|put)\s+)?(.+?)\s+(?:in|su|on)\s+(?:tutte le pagine|ogni pagina|all pages|every page)$", IC);
            if (m.Success)
            {
                var it = p.Find(m.Groups[1].Value, v.Selected);
                if (it == null || it.IsTable) return null;
                v.Change(() => it.Repeat = true);
                v.Select(it);
                return L.F("{0}: su tutte le pagine.", "{0}: on all pages.", it.Name);
            }
            if (Regex.IsMatch(s, @"^(?:numera le pagine|(?:metti|aggiungi) (?:i )?numer[io] (?:di |delle )?pagin[ae]|number the pages)$", IC)) { v.Change(() => p.Numbers = true); return L.T("I numeri compaiono quando le pagine sono più d'una.", "Numbers appear when there is more than one page."); }
            if (Regex.IsMatch(s, @"^(?:togli|elimina|nascondi) (?:i |il )?numer[io] (?:di |delle )?pagin[ae]$", IC)) { v.Change(() => p.Numbers = false); return L.T("Numeri di pagina tolti.", "Page numbers removed."); }
            return null;
        }

        static string Done(PageView v, PageItem it)
        {
            v.Select(it);
            v.Reveal(it);
            return PageView.Where(v.Page, it);
        }

        // Le parole dopo l'ultima preposizione sono una posizione? Restituisce quello che c'è prima
        static bool SplitPlace(PageDoc p, string s, out string before, out string place)
        {
            var ms = Regex.Matches(s, @"(?:^|[\s,]+)(?:in|a|al|alla|nella|nel|alle|sulla|to|at)\s+", IC);
            // prima il pezzo più lungo ("in alto a destra"), poi quelli più corti
            for (int i = 0; i < ms.Count; i++)
            {
                before = s.Substring(0, ms[i].Index).Trim(' ', ',');
                place = s.Substring(ms[i].Index + ms[i].Length).Trim();
                var probe = new PageItem { Text = "x" };
                if (MoveTo(p, probe, place)) return true;
            }
            before = s; place = null;
            return false;
        }

        static string Table(PageView v, string s)
        {
            var p = v.Page;
            string body, place;
            SplitPlace(p, s, out body, out place);
            var m = Regex.Match(body, @"^(?:(?:crea|aggiungi|metti|inserisci|fai|fammi|disegna|create|add|insert|make)\s+)?(?:una |a )?(?:nuova |new )?(?:tabella|table)\s+(?:di |con |da |of |with )?(" + NumRx + @")\s*(righe|riga|rows?|colonne|colonna|columns?)?\s*(?:e |per |x |and |by |, )?\s*(" + NumRx + @")\s*(righe|riga|rows?|colonne|colonna|columns?)?$", IC);
            if (!m.Success) return null;
            double a, b;
            if (!Number(m.Groups[1].Value, out a) || !Number(m.Groups[3].Value, out b)) return null;
            bool colsFirst = m.Groups[2].Value.StartsWith("c", StringComparison.OrdinalIgnoreCase) || m.Groups[4].Value.StartsWith("r", StringComparison.OrdinalIgnoreCase);
            int rows = (int)(colsFirst ? b : a), cols = (int)(colsFirst ? a : b);
            if (rows < 1 || cols < 1 || rows > 100 || cols > 26) return null;
            var it = NewTable(v, rows, cols, t => { if (place == null || !MoveTo(p, t, place)) PlaceFree(p, t); });
            return Done(v, it);
        }

        public static PageItem NewTable(PageView v, int rows, int cols, Action<PageItem> put)
        {
            PageItem it = null;
            v.Change(() =>
            {
                it = v.Page.Add(true, null);
                it.MinRows = rows;
                it.MinCols = cols;
                if (v.Page.Bounds(it).Width > v.Page.Width - 20) v.Page.SetTableWidth(it, v.Page.Width - 30);
                put(it);
            });
            return it;
        }

        // "metti in grassetto la parola totale", "la parola totale in corsivo", "togli il grassetto alla parola totale"
        static string Words(PageView v, string s)
        {
            const string W = @"(?:la parola|le parole|la frase|the words?)\s+(.+?)(?:\s+(?:nel|nello|nella|nell'|del|dello|della|in the)\s*(.+?))?", St = "(grassetto|corsivo|bold|italic)";
            string how, word, name;
            bool on = true;
            var m = Regex.Match(s, @"^(?:(?:metti|rendi|fai|make)\s+)?(?:in\s+)?" + St + @"\s+" + W + "$", IC);
            if (!m.Success)
            {
                m = Regex.Match(s, @"^(?:togli|rimuovi|leva)\s+(?:il\s+)?" + St + @"\s+(?:a|al|dal|da)?" + W + "$", IC);
                on = !m.Success;
            }
            if (m.Success) { how = m.Groups[1].Value; word = m.Groups[2].Value; name = m.Groups[3].Value; }
            else
            {
                m = Regex.Match(s, @"^(?:(?:metti|rendi|fai|make)\s+)?" + W + @"\s+(?:in\s+)?" + St + "$", IC);
                if (!m.Success) return null;
                word = m.Groups[1].Value; name = m.Groups[2].Value; how = m.Groups[3].Value;
            }
            bool bold = "gb".IndexOf(char.ToLowerInvariant(how[0])) >= 0;
            var p = v.Page;
            var only = name.Length == 0 ? null : p.Find(name, v.Selected);
            if (only == null && name.Length > 0) word = Regex.Match(s, Regex.Escape(word) + @".*?" + Regex.Escape(name), IC).Value;     // faceva parte della frase
            var items = only != null ? new List<PageItem> { only } : p.Items.OrderBy(x => x == v.Selected ? 0 : 1).ThenBy(x => x.Y).ToList();
            foreach (var it in items.Where(x => x.IsText))
            {
                string t = Rich.Mark(it.Text, word, bold, on);
                if (t == null) continue;
                v.Change(() => it.Text = t);
                return Done(v, it);
            }
            return L.F("Non trovo «{0}» nei testi.", "“{0}” is not in the texts.", word);
        }

        // "titolo in Georgia", "carattere Arial", "cambia il carattere del titolo in Verdana", "tutto in Calibri", "titolo a 24 punti"
        static string Typeface(PageView v, string s)
        {
            var p = v.Page;
            const string Verb = @"^(?:(?:metti|rendi|fai|cambia|usa|imposta|make|set|use|change)\s+)?", Word = @"(?:il\s+|the\s+)?(?:carattere|font)";
            var m = Regex.Match(s, Verb + @"(.*?)\s*\b(?:a|da|di|to|at)\s+(" + NumRx + @")\s+(?:punti|points?)$", IC);
            if (!m.Success) m = Regex.Match(s, Verb + @"()(?:(?:il\s+)?(?:carattere|font)\s+)?(" + NumRx + @")\s+(?:punti|points?)$", IC);
            if (m.Success)
            {
                double pt;
                string n = Regex.Replace(m.Groups[1].Value.Trim(), "^" + Word + @"(?:\s+(?:del|dello|della|dell'|di|of)\s*)?", "", IC);
                var it = n.Length == 0 ? v.Selected : p.Find(n, v.Selected);
                if (it == null || it.IsImage || !Number(m.Groups[2].Value, out pt)) return null;
                v.Change(() => { SetSize(p, it, pt); p.KeepInside(it); });
                return Done(v, it);
            }
            // con la parola "carattere" basta l'inizio del nome; senza, il nome dev'essere quello giusto
            bool said = true;
            m = Regex.Match(s, Verb + Word + @"\s+(?:del|dello|della|dell'|di|of)\s*(.+?)\s+(?:in|a|al|to|con)\s+(?:il\s+)?(.+)$", IC);
            if (!m.Success) m = Regex.Match(s, Verb + @"(.*?)\s*(?:\b(?:in|con|with)\s+)?" + Word + @"\s+(?:in\s+|a\s+|to\s+)?(.+)$", IC);
            if (!m.Success) { said = false; m = Regex.Match(s, Verb + @"(.+?)\s+in\s+(.+)$", IC); }
            if (!m.Success) return null;
            string family = PageDoc.FindFont(m.Groups[2].Value, said), name = m.Groups[1].Value.Trim();
            if (family == null && said && PageDoc.FontNumber(m.Groups[2].Value) > 0) return L.F("I font sono numerati da 1 a {0}.", "Fonts are numbered from 1 to {0}.", PageDoc.Choices.Length);
            if (family == null) return null;
            bool all = Regex.IsMatch(name, @"^(?:tutto|tutti|tutto il foglio|il foglio|foglio|tutti i testi|everything|all|the page|page)$", IC);
            if (all || (name.Length == 0 && v.Selected == null))
            {
                v.Change(() => p.SetFontAll(family));
                return L.F("Carattere {0} su tutto il foglio.", "Font {0} on the whole page.", family);
            }
            var item = name.Length == 0 ? v.Selected : p.Find(name, v.Selected);
            if (item == null || item.IsImage) return null;
            v.Change(() => p.SetFont(item, family));
            Done(v, item);
            return L.F("{0}: carattere {1}", "{0}: font {1}", item.Name, family);
        }

        static string Style(PageView v, string s)
        {
            var p = v.Page;
            var m = Regex.Match(s, @"^(?:(?:metti|rendi|fai|make)\s+)?(.*?)\s*(?:in\s+)?\b(grassetto|corsivo|bold|italic)$", IC);
            if (m.Success)
            {
                bool bold = m.Groups[2].Value.StartsWith("g", StringComparison.OrdinalIgnoreCase) || m.Groups[2].Value.StartsWith("b", StringComparison.OrdinalIgnoreCase);
                var it = m.Groups[1].Value.Length == 0 ? v.Selected : p.Find(m.Groups[1].Value, v.Selected);
                if (it == null) return null;
                v.Change(() => { it.SetStyle(bold, true); });
                return Done(v, it);
            }
            m = Regex.Match(s, @"^(?:(ingrandisci|rimpicciolisci)\s*(.*)|(?:(?:metti|rendi|fai|make)\s+)?(.*?)\s*\b(?:più|piu)\s+(grande|piccol[oa])|(?:make\s+)?(.*?)\s*\b(bigger|smaller))$", IC);
            if (m.Success)
            {
                string name = m.Groups[2].Value + m.Groups[3].Value + m.Groups[5].Value;
                string how = (m.Groups[1].Value + m.Groups[4].Value + m.Groups[6].Value).ToLowerInvariant();
                bool up = how.StartsWith("i") || how.StartsWith("g") || how.StartsWith("b");
                var it = name.Length == 0 ? v.Selected : p.Find(name, v.Selected);
                if (it == null) return null;
                v.Change(() => Scale(p, it, up ? 1.25 : 0.8));
                return Done(v, it);
            }
            m = Regex.Match(s, @"^(?:(?:rendi|fai|metti|make)\s+)?(.*?)\s*\b(?:larg[oa]|wide)\s+(" + NumRx + @")\s*(" + UnitRx + ")$", IC);
            if (m.Success)
            {
                var it = m.Groups[1].Value.Length == 0 ? v.Selected : p.Find(m.Groups[1].Value, v.Selected);
                double w;
                if (it == null || !Mm(m.Groups[2].Value, m.Groups[3].Value, out w) || w < 5) return null;
                v.Change(() => { if (it.IsTable) p.SetTableWidth(it, w); else it.W = w; p.KeepInside(it); });
                return Done(v, it);
            }
            // "titolo alto 3 centimetri": l'altezza della casella di testo (non "sposta ... in alto 3 cm")
            m = Regex.Match(s, @"^(?!(?:sposta|muovi|porta|move|put)\b)(?:(?:rendi|fai|metti|make)\s+)?(.*?)\s*(?<!\b(?:in|verso|più|piu|a)\s)\b(?:alt[oa]|tall|high)\s+(" + NumRx + @")\s*(" + UnitRx + ")$", IC);
            if (m.Success)
            {
                var it = m.Groups[1].Value.Length == 0 ? v.Selected : p.Find(m.Groups[1].Value, v.Selected);
                double h;
                if (it == null || it.IsTable || !Mm(m.Groups[2].Value, m.Groups[3].Value, out h) || h < 3) return null;
                v.Change(() =>
                {
                    if (it.IsText) it.H = Math.Min(p.Height, h);
                    else { var b = p.Bounds(it); it.W = Math.Max(5, Math.Min(p.Width, Math.Round(b.Width * h / Math.Max(1, b.Height), 1))); }
                    p.KeepInside(it);
                });
                return Done(v, it);
            }
            m = Regex.Match(s, @"^(?:centra|center)(?:\s+(.+))?$", IC);
            if (m.Success)
            {
                var it = m.Groups[1].Success ? p.Find(m.Groups[1].Value, v.Selected) : v.Selected;
                if (it == null) return null;
                v.Change(() => it.X = Math.Max(0, (p.Width - p.Bounds(it).Width) / 2));
                return Done(v, it);
            }
            return null;
        }

        // Carattere più grande o più piccolo; una tabella si ingrandisce tutta, colonne comprese
        public static void Scale(PageDoc p, PageItem it, double f)
        {
            if (it.IsImage) { it.W = Math.Max(5, Math.Min(p.Width, Math.Round(p.Bounds(it).Width * f))); p.KeepInside(it); return; }
            SetSize(p, it, Math.Round(it.Size * f * 2) / 2);
        }

        // Dimensione in punti
        public static void SetSize(PageDoc p, PageItem it, double pt)
        {
            if (it.IsImage) return;
            double old = it.Size;
            it.Size = Math.Max(5, Math.Min(120, pt));
            if (it.IsTable) p.SetTableWidth(it, p.Bounds(it).Width * it.Size / old);
            p.KeepInside(it);
        }

        const string DirRx = @"destra|sinistra|su|giù|giu|alto|basso|right|left|up|down";

        static void Shift(PageDoc p, PageItem it, string dir, double mm)
        {
            switch (dir.ToLowerInvariant())
            {
                case "destra": case "right": it.X += mm; break;
                case "sinistra": case "left": it.X -= mm; break;
                case "su": case "alto": case "up": it.Y -= mm; break;
                default: it.Y += mm; break;
            }
            p.KeepInside(it);
        }

        static string Move(PageView v, string s)
        {
            var p = v.Page;
            string rest;
            bool pronoun = false;
            var m = Regex.Match(s, @"^(?:sposta|muovi|porta|metti)l[oa]\s+(.+)$", IC);
            if (m.Success) { rest = m.Groups[1].Value; pronoun = true; }
            else if ((m = Regex.Match(s, @"^(?:sposta|muovi|porta|metti|move|put)\s+(.+)$", IC)).Success) rest = m.Groups[1].Value;
            else if ((m = Regex.Match(s, @"^((?:un po'? )?(?:più|piu)\s+(?:a|in)\s+.+)$", IC)).Success) { rest = m.Groups[1].Value; pronoun = true; }
            else return null;
            Func<string, PageItem> find = n => n.Trim().Length == 0 || pronoun ? v.Selected : p.Find(n, v.Selected);

            // di quanto: "2 centimetri a destra", "a destra di 2 cm"
            var rel = Regex.Match(rest, @"^(.*?)\s*\b(?:di\s+|by\s+)?(" + NumRx + @")\s*(" + UnitRx + @")\s+(?:(?:più|piu)\s+)?(?:a |in |verso |to the )?(?:la |il |l'|l’)?(" + DirRx + ")$", IC);
            string dir = null, num = null, unit = null, name = null;
            if (rel.Success) { name = rel.Groups[1].Value; num = rel.Groups[2].Value; unit = rel.Groups[3].Value; dir = rel.Groups[4].Value; }
            else if ((rel = Regex.Match(rest, @"^(.*?)\s*\b(?:(?:più|piu)\s+)?(?:a |in |verso |to the )?(?:la |il |l'|l’)?(" + DirRx + @")\s+(?:di\s+|by\s+)?(" + NumRx + @")\s*(" + UnitRx + ")$", IC)).Success)
            { name = rel.Groups[1].Value; dir = rel.Groups[2].Value; num = rel.Groups[3].Value; unit = rel.Groups[4].Value; }
            else if ((rel = Regex.Match(rest, @"^(.*?)\s*(?:un po'?\s*)?\b(?:più|piu)\s+(?:a |in |verso )?(" + DirRx + ")$", IC)).Success)
            { name = rel.Groups[1].Value; dir = rel.Groups[2].Value; num = "1"; unit = "cm"; }
            if (dir != null)
            {
                var it = find(name);
                double mm;
                if (it == null || !Mm(num, unit, out mm)) return null;
                v.Change(() => Shift(p, it, dir, mm));
                return Done(v, it);
            }

            // vicino a un altro elemento
            var near = Regex.Match(rest, @"^(.*?)\s*\b(sotto|sopra|a destra d(?:i|el|ella|ello|ell')|a sinistra d(?:i|el|ella|ello|ell')|accanto al?(?:la|lo|l')?|below|under|above|next to)\s*(.+)$", IC);
            if (near.Success)
            {
                var it = find(near.Groups[1].Value);
                var other = p.Find(Regex.Replace(near.Groups[3].Value, @"^(?:a|al|alla|di|del)\s+", "", IC), null);
                string w = near.Groups[2].Value.ToLowerInvariant();
                if (it != null && other != null && it != other)
                {
                    v.Change(() => MoveNear(p, it, other, w.StartsWith("sopra") || w == "above" ? "above" : w.StartsWith("a sin") ? "left" : w.StartsWith("a des") || w.StartsWith("acc") || w.StartsWith("next") ? "right" : "below", 5));
                    return Done(v, it);
                }
            }

            string before, place;
            if (!SplitPlace(p, rest, out before, out place)) return null;
            var target = find(before);
            if (target == null) return null;
            v.Change(() => MoveTo(p, target, place));
            return Done(v, target);
        }

        static string Text(PageView v, string s)
        {
            var p = v.Page;
            var m = Regex.Match(s, @"^(scrivi|write|aggiungi|metti|crea|inserisci|add|insert|create)\s+(?:(?:il |un |una |la |a |the )?(testo|scritta|titolo|intestazione|text|title|heading)\s*:?\s+)?(.+)$", IC);
            if (!m.Success) return null;
            bool write = Regex.IsMatch(m.Groups[1].Value, "^(scrivi|write)$", IC), kind = m.Groups[2].Success;
            if (!write && !kind) return null;
            string body = m.Groups[3].Value;
            // "scrivi una lettera al cliente", "scrivi un preventivo": non è il testo da scrivere, ci pensa l'assistente
            if (!kind && Regex.IsMatch(body, @"^(un|una|uno|dei|delle|degli|qualche|mi|a|an|some|me)\b", IC)) return null;
            string text, place;
            if (!SplitPlace(p, body, out text, out place)) text = body;
            text = Regex.Replace(text, @"^(?:che dice|con scritto|con|that says)\s+", "", IC).Trim(' ', '"', '«', '»', '“', '”', ':', ',');
            if (text.Length == 0) return null;
            bool title = Regex.IsMatch(m.Groups[2].Value, "^(titolo|intestazione|title|heading)$", IC);
            PageItem it = null;
            v.Change(() =>
            {
                it = p.Add(false, title ? L.T("Titolo", "Title") : null);
                it.Text = char.ToUpper(text[0]) + text.Substring(1);
                if (title) { it.Size = 22; it.Bold = true; }
                if (place == null || !MoveTo(p, it, place)) PlaceFree(p, it);
            });
            return Done(v, it);
        }
    }
}
