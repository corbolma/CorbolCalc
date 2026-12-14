// CorbolCalc - foglio di calcolo minimale con l'assistente: formule semplici, CSV e .xlsx, richieste in linguaggio naturale.
// Compatibile con il compilatore csc di .NET Framework 4.x (C# 5): niente interpolazione di stringhe né operatori ?. .
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("CorbolCalc")]

namespace CorbolCalc
{
    static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)] static extern int SetCurrentProcessExplicitAppUserModelID(string id);

        // CorbolCalc.exe [file...] -> apre i file; se CorbolCalc è già aperto li passa alla finestra esistente (CorbolLink, verbo "open")
        // Prima finestra di CorbolCalc per questo utente: solo lei controlla e installa gli aggiornamenti
        public static bool Primary;

        [STAThread]
        static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }
            try { SetCurrentProcessExplicitAppUserModelID("Corbol.Calc"); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) =>
                MessageBox.Show(L.T("Si è verificato un errore:", "An error occurred:") + "\n" + e.Exception.Message, "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Error);

            Settings.Load();
            L.Set(Settings.Get("lang", "auto"));

            var files = new List<string>();
            foreach (var a in args)
            {
                string p = a.Trim().Trim('"');
                if (p.Length == 0 || p.StartsWith("/")) continue;
                try { files.Add(Path.GetFullPath(p)); } catch { }
            }

            bool primary;
            var mutex = new Mutex(true, "CorbolCalc.Instance." + Environment.UserName, out primary);
            if (!primary)
            {
                try
                {
                    if (files.Count > 0) Corbol.Link.Call("CorbolCalc", "open", files, 15000, false);
                    else Corbol.Link.Call("CorbolCalc", "show", null, 15000, false);
                    return;
                }
                catch { }   // l'altra finestra non risponde: se ne apre un'altra
            }
            Primary = primary;
            if (primary) Corbol.Link.Start("CorbolCalc", L.T);
            Application.Run(new MainForm(files));
            GC.KeepAlive(mutex);
        }
    }

    static class Util
    {
        public static void OpenUrl(string url)
        {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }

        public static string FormatBytes(long b)
        {
            if (b < 1024) return b + " B";
            if (b < 1024 * 1024) return (b / 1024.0).ToString(b < 10 * 1024 ? "0.0" : "0") + " KB";
            if (b < 1024L * 1024 * 1024) return (b / 1048576.0).ToString("0.0") + " MB";
            return (b / 1073741824.0).ToString("0.00") + " GB";
        }

        public static Icon AppIcon()
        {
            try
            {
                using (var st = typeof(Util).Assembly.GetManifestResourceStream("CorbolCalc.corbolcalc.ico"))
                    if (st != null) return new Icon(st);
            }
            catch { }
            return null;
        }
    }

    // Impostazioni in %APPDATA%\CorbolCalc\settings.txt, righe "chiave=valore".
    static class Settings
    {
        public static readonly string Dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "CorbolCalc");
        static readonly string Path_ = Path.Combine(Dir, "settings.txt");
        static readonly Dictionary<string, string> values = new Dictionary<string, string>();

        public static void Load()
        {
            try
            {
                if (!File.Exists(Path_)) return;
                foreach (var ln in File.ReadAllLines(Path_, Encoding.UTF8))
                {
                    int i = ln.IndexOf('=');
                    if (i > 0) values[ln.Substring(0, i).Trim()] = ln.Substring(i + 1).Trim();
                }
            }
            catch { }
        }

        public static void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path_));
                File.WriteAllLines(Path_, values.OrderBy(kv => kv.Key).Select(kv => kv.Key + "=" + kv.Value), new UTF8Encoding(false));
            }
            catch { }
        }

        public static string Get(string key, string def) { string v; return values.TryGetValue(key, out v) ? v : def; }
        public static int Get(string key, int def) { int v; return int.TryParse(Get(key, ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : def; }
        public static bool Get(string key, bool def) { string v = Get(key, ""); return v == "1" ? true : v == "0" ? false : def; }
        public static void Set(string key, string v) { values[key] = v ?? ""; }
        public static void Set(string key, int v) { values[key] = v.ToString(CultureInfo.InvariantCulture); }
        public static void Set(string key, bool v) { values[key] = v ? "1" : "0"; }
        public static void Remove(string key) { values.Remove(key); }
    }

    // Domande fatte all'assistente, ricordate tra un avvio e l'altro (come in CorbolPrompt):
    // %APPDATA%\CorbolCalc\questions.txt, una per riga (a capo scritto \n, barra rovesciata \\)
    static class QuestionHistory
    {
        const int Max = 200;
        static readonly string Path_ = Path.Combine(Settings.Dir, "questions.txt");
        static List<string> items;

        public static List<string> Items
        {
            get
            {
                if (items != null) return items;
                items = new List<string>();
                try
                {
                    if (File.Exists(Path_))
                        foreach (var ln in File.ReadAllLines(Path_, Encoding.UTF8))
                            if (ln.Length > 0) items.Add(Unescape(ln));
                }
                catch { }
                return items;
            }
        }

        public static void Add(string q)
        {
            var l = Items;
            l.Remove(q);   // la stessa domanda rifatta torna in fondo, senza doppioni
            l.Add(q);
            if (l.Count > Max) l.RemoveRange(0, l.Count - Max);
            Save();
        }

        public static void Clear() { Items.Clear(); Save(); }

        static void Save()
        {
            try
            {
                Directory.CreateDirectory(Settings.Dir);
                File.WriteAllLines(Path_, Items.Select(Escape), new UTF8Encoding(false));
            }
            catch { }
        }

        static string Escape(string s) { return s.Replace("\\", "\\\\").Replace("\r", "").Replace("\n", "\\n"); }

        static string Unescape(string s)
        {
            var sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == '\\' && i + 1 < s.Length) { i++; sb.Append(s[i] == 'n' ? "\r\n" : s[i].ToString()); }
                else sb.Append(s[i]);
            }
            return sb.ToString();
        }
    }
}
