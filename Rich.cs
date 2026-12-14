// Grassetto e corsivo su una parte di un testo del foglio libero. Nel testo si scrive [b]così[/b] e [i]così[/i]; chi usa il programma
// non vede mai i segni: nella casella di scrittura (RichBox) le parole sono già in grassetto. Se tutto il testo è in grassetto
// non ci sono segni: basta PageItem.Bold.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace CorbolCalc
{
    class Span { public string Text; public bool B, I; }

    static class Rich
    {
        static readonly Regex Tag = new Regex(@"\[(/?)([bi])\]");

        public static List<Span> Parse(string s)
        {
            var l = new List<Span>();
            if (string.IsNullOrEmpty(s)) return l;
            bool b = false, i = false;
            int at = 0;
            Action<int> push = to => { if (to > at) l.Add(new Span { Text = s.Substring(at, to - at), B = b, I = i }); };
            foreach (Match m in Tag.Matches(s))
            {
                bool bold = m.Groups[2].Value == "b", open = m.Groups[1].Length == 0, now = bold ? b : i;
                // un segno senza il suo compagno è testo qualsiasi, per esempio a[i]
                if (open ? now || s.IndexOf("[/" + m.Groups[2].Value + "]", m.Index, StringComparison.Ordinal) < 0 : !now) continue;
                push(m.Index);
                at = m.Index + m.Length;
                if (bold) b = open; else i = open;
            }
            push(s.Length);
            return l;
        }

        // Senza segni inutili: gli spazi prendono lo stile di quello che c'è prima
        public static string Build(IEnumerable<Span> spans)
        {
            var sb = new StringBuilder();
            bool b = false, i = false;
            Action<bool, bool> style = (nb, ni) =>
            {
                if (i && (!ni || b != nb)) { sb.Append("[/i]"); i = false; }
                if (b != nb) { sb.Append(nb ? "[b]" : "[/b]"); b = nb; }
                if (ni && !i) { sb.Append("[i]"); i = true; }
            };
            foreach (var s in spans)
            {
                if (s.Text.Trim().Length > 0) style(s.B, s.I);
                sb.Append(s.Text);
            }
            style(false, false);
            return sb.ToString();
        }

        public static bool Is(string s) { return s != null && s.IndexOf("[/", StringComparison.Ordinal) >= 0 && Parse(s).Any(x => x.B || x.I); }

        public static string Strip(string s)
        {
            return s == null || s.IndexOf("[/", StringComparison.Ordinal) < 0 ? s ?? "" : string.Concat(Parse(s).Select(x => x.Text).ToArray());
        }

        // Toglie il grassetto, o il corsivo, dalle singole parole
        public static string Without(string s, bool bold)
        {
            if (!Is(s)) return s;
            return Build(Parse(s).Select(x => new Span { Text = x.Text, B = x.B && !bold, I = x.I && bold }));
        }

        // Le righe, ognuna con i suoi segni
        public static string[] Lines(string s)
        {
            if (!Is(s)) return s.Split('\n');
            var lines = new List<List<Span>> { new List<Span>() };
            foreach (var x in Parse(s))
            {
                var p = x.Text.Split('\n');
                for (int k = 0; k < p.Length; k++)
                {
                    if (k > 0) lines.Add(new List<Span>());
                    if (p[k].Length > 0) lines[lines.Count - 1].Add(new Span { Text = p[k], B = x.B, I = x.I });
                }
            }
            return lines.Select(l => Build(l)).ToArray();
        }

        public static List<Span> TrimEnd(List<Span> l)
        {
            while (l.Count > 0)
            {
                var z = l[l.Count - 1];
                string t = z.Text.TrimEnd();
                if (t.Length > 0) { l[l.Count - 1] = new Span { Text = t, B = z.B, I = z.I }; break; }
                l.RemoveAt(l.Count - 1);
            }
            return l;
        }

        // Divide in due dopo "n" caratteri veri
        public static void Cut(string s, int n, out string a, out string b)
        {
            if (!Is(s)) { a = s.Substring(0, n).TrimEnd(); b = s.Substring(n).TrimStart(' '); return; }
            List<Span> x = new List<Span>(), y = new List<Span>();
            foreach (var p in Parse(s))
            {
                int k = Math.Max(0, Math.Min(p.Text.Length, n));
                n -= k;
                if (k > 0) x.Add(new Span { Text = p.Text.Substring(0, k), B = p.B, I = p.I });
                string rest = p.Text.Substring(k);
                if (y.Count == 0) rest = rest.TrimStart(' ');
                if (rest.Length > 0) y.Add(new Span { Text = rest, B = p.B, I = p.I });
            }
            a = Build(TrimEnd(x)); b = Build(y);
        }

        // Il testo riscritto senza segni (barra della formula): quello che non è cambiato tiene il suo stile
        public static string Retype(string s, string now)
        {
            if (!Is(s)) return now;
            var old = new List<Span>();
            foreach (var x in Parse(s)) foreach (char c in x.Text) old.Add(new Span { Text = c.ToString(), B = x.B, I = x.I });
            int a = 0, z = 0, least = Math.Min(old.Count, now.Length);
            while (a < least && old[a].Text[0] == now[a]) a++;
            while (z < least - a && old[old.Count - 1 - z].Text[0] == now[now.Length - 1 - z]) z++;
            var mid = a > 0 ? old[a - 1] : new Span();
            return Build(old.Take(a).Concat(new[] { new Span { Text = now.Substring(a, now.Length - a - z), B = mid.B, I = mid.I } }).Concat(old.Skip(old.Count - z)));
        }

        // Mette (o toglie) lo stile dove c'è questa parola; null se non c'è
        public static string Mark(string s, string word, bool bold, bool on)
        {
            string plain = Strip(s);
            var ms = Regex.Matches(plain, @"(?<![\p{L}\p{N}])" + Regex.Replace(Regex.Escape(word.Trim()), @"(\\ )+", @"\s+") + @"(?![\p{L}\p{N}])", RegexOptions.IgnoreCase);
            if (ms.Count == 0) return null;
            var spans = new List<Span>();
            foreach (var x in Parse(s)) foreach (char c in x.Text) spans.Add(new Span { Text = c.ToString(), B = x.B, I = x.I });
            foreach (Match m in ms)
                for (int k = m.Index; k < m.Index + m.Length; k++) if (bold) spans[k].B = on; else spans[k].I = on;
            return Build(spans);
        }
    }

    // La casella dove si scrive un testo: Ctrl+B e Ctrl+I valgono per le parole scelte, o per quella dove sta il cursore
    class RichBox : RichTextBox
    {
        const int WM_PASTE = 0x302, EM_GETCHARFORMAT = 0x43A, EM_SETCHARFORMAT = 0x444;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, int[] format);

        // CHARFORMAT2: dimensione, quali stili, stili accesi (1 grassetto, 2 corsivo), e il resto che non serve
        int[] Format(out int known)
        {
            var f = new int[29];
            f[0] = 116;
            SendMessage(Handle, EM_GETCHARFORMAT, (IntPtr)1, f);
            known = f[1];
            return f;
        }

        void Set(int style, bool on, bool word)
        {
            var f = new int[29];
            f[0] = 116; f[1] = style; f[2] = on ? style : 0;
            SendMessage(Handle, EM_SETCHARFORMAT, (IntPtr)(word ? 3 : 1), f);
        }

        public void Toggle(bool bold)
        {
            int style = bold ? 1 : 2, known;
            var f = Format(out known);
            Set(style, !((known & style) != 0 && (f[2] & style) != 0), SelectionLength == 0);
        }

        // Da chiamare quando la casella è già nella finestra
        public void Load(string tagged)
        {
            Text = Rich.Strip(tagged);
            int at = 0;
            foreach (var s in Rich.Parse(tagged))
            {
                if (s.B || s.I)
                {
                    Select(at, s.Text.Length);
                    if (s.B) Set(1, true, false);
                    if (s.I) Set(2, true, false);
                }
                at += s.Text.Length;
            }
            ClearUndo();
        }

        public List<Span> Spans()
        {
            var l = new List<Span>();
            string t = Text;
            if (t.Length > 0) Read(t, 0, t.Length, l);
            return l;
        }

        void Read(string t, int from, int n, List<Span> l)
        {
            int known;
            Select(from, n);
            var f = Format(out known);
            if (n > 1 && (known & 3) != 3) { Read(t, from, n / 2, l); Read(t, from + n / 2, n - n / 2, l); return; }
            l.Add(new Span { Text = t.Substring(from, n), B = (f[2] & 1) != 0, I = (f[2] & 2) != 0 });
        }

        void PastePlain()
        {
            try { if (Clipboard.ContainsText()) SelectedText = Clipboard.GetText().Replace("\r\n", "\n").Replace('\r', '\n'); } catch (ExternalException) { }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_PASTE) { PastePlain(); return; }      // niente colori e immagini da altri programmi
            base.WndProc(ref m);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys k)
        {
            switch (k)
            {
                case Keys.Control | Keys.B: Toggle(true); return true;
                case Keys.Control | Keys.I: Toggle(false); return true;
                case Keys.Control | Keys.V: case Keys.Shift | Keys.Insert: PastePlain(); return true;
                // scorciatoie di RichEdit che qui non si salverebbero
                case Keys.Control | Keys.E: case Keys.Control | Keys.L: case Keys.Control | Keys.R: case Keys.Control | Keys.J: case Keys.Control | Keys.U:
                case Keys.Control | Keys.D1: case Keys.Control | Keys.D2: case Keys.Control | Keys.D5: case Keys.Control | Keys.Shift | Keys.L:
                    return true;
            }
            return base.ProcessCmdKey(ref msg, k);
        }
    }
}
