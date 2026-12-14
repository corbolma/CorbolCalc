// Voce senza mani: si dice "Corbol" e poi il comando, senza toccare niente.
//   "Corbol, centra il titolo"  -> comando breve: lo riconosce il PC, con le frasi e i nomi scritti in Grammar()
//   "Corbol" ... (suono) "fammi un preventivo per tre finestre"  -> frase libera: la dettatura di Windows, che può usare internet
// Usa il riconoscimento vocale di Windows 10/11 (Windows.Media.SpeechRecognition). csc conosce i tipi di Windows dai .winmd, ma non
// sa aspettarli con await: lo fa Wait. Se Windows è più vecchio questa classe non si carica, e se ne accorge chi la crea.
// Tutto si chiama dal thread della finestra, e lì arrivano gli eventi.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Windows.Foundation;
using Windows.Globalization;
using Windows.Media.SpeechRecognition;
using Windows.Storage;

namespace CorbolCalc
{
    enum HandsState { Off, Listening, Dictating }
    enum HandsProblem { OnlineSpeech, Language, Other }

    class HandsFree
    {
        public event Action<string> Said;                       // il comando, senza "Corbol"
        public event Action<HandsState> StateChanged;
        public event Action<HandsProblem, string> Problem;      // Language e Other: l'ascolto si è spento

        readonly SynchronizationContext ui = SynchronizationContext.Current;
        SpeechRecognizer rec;
        int gen;                    // cambia a ogni inizio o fine di ascolto: quello che arriva da prima non conta più
        int failures;
        List<string> names = new List<string>();

        static Task<T> Wait<T>(IAsyncOperation<T> op)
        {
            var t = new TaskCompletionSource<T>();
            op.Completed = (o, s) => { try { t.TrySetResult(o.GetResults()); } catch (Exception ex) { t.TrySetException(ex); } };
            return t.Task;
        }

        static Task Wait(IAsyncAction op)
        {
            var t = new TaskCompletionSource<bool>();
            op.Completed = (o, s) => { try { o.GetResults(); t.TrySetResult(true); } catch (Exception ex) { t.TrySetException(ex); } };
            return t.Task;
        }

        // Comincia ad ascoltare, o ricomincia con i nomi cambiati
        public void Start(IEnumerable<string> elementNames)
        {
            names = elementNames.ToList();
            failures = 0;
            Listen(++gen);
        }

        public void Stop()
        {
            gen++;
            Drop();
            State(HandsState.Off);
        }

        void State(HandsState s) { if (StateChanged != null) StateChanged(s); }

        void Fail(HandsProblem p, string text)
        {
            Stop();
            if (Problem != null) Problem(p, text);
        }

        void Drop()
        {
            var r = rec;
            rec = null;
            if (r == null) return;
            try { r.Dispose(); } catch { }      // chiude anche il microfono
        }

        static Language SpeechLanguage()
        {
            var all = SpeechRecognizer.SupportedGrammarLanguages;
            string want = L.Code == "it" ? "it" : "en";
            return all.FirstOrDefault(x => x.LanguageTag.StartsWith(want, StringComparison.OrdinalIgnoreCase)) ??
                   all.FirstOrDefault(x => x.LanguageTag.StartsWith("it", StringComparison.OrdinalIgnoreCase)) ??
                   all.FirstOrDefault(x => x.LanguageTag.StartsWith("en", StringComparison.OrdinalIgnoreCase));
        }

        async void Listen(int g)
        {
            Drop();
            SpeechRecognizer r = null;
            string error = null;
            try
            {
                var lang = SpeechLanguage();
                if (lang == null) { Fail(HandsProblem.Language, null); return; }
                Directory.CreateDirectory(Settings.Dir);
                string path = Path.Combine(Settings.Dir, "voce" + g % 2 + ".grxml");
                File.WriteAllText(path, Grammar(lang.LanguageTag, names), new UTF8Encoding(false));
                var file = await Wait(StorageFile.GetFileFromPathAsync(path));
                if (g != gen) return;
                r = new SpeechRecognizer(lang);
                r.Constraints.Add(new SpeechRecognitionGrammarFileConstraint(file, "corbol"));
                var ok = await Wait(r.CompileConstraintsAsync());
                if (g == gen && ok.Status != SpeechRecognitionResultStatus.Success) error = ok.Status.ToString();
                else if (g == gen)
                {
                    var mine = r;
                    r.ContinuousRecognitionSession.ResultGenerated += (s, e) =>
                    {
                        string text = e.Result.Text;
                        var how = e.Result.Confidence;
                        ui.Post(delegate { if (g == gen && rec == mine) Heard(text, how); }, null);
                    };
                    var started = DateTime.UtcNow;
                    r.ContinuousRecognitionSession.Completed += (s, e) =>
                    {
                        string why = e.Status.ToString();
                        ui.Post(delegate { if (g == gen && rec == mine) Ended(g, why, started); }, null);
                    };
                    rec = r;
                    try { r.ContinuousRecognitionSession.AutoStopSilenceTimeout = TimeSpan.FromHours(12); } catch { }
                    await Wait(r.ContinuousRecognitionSession.StartAsync());
                    if (g == gen) { State(HandsState.Listening); return; }
                }
            }
            catch (Exception ex) { error = ex.Message.Trim() + " (0x" + ex.HResult.ToString("X8") + ")"; }
            if (r != null && rec != r) try { r.Dispose(); } catch { }
            if (g == gen && error != null) Fail(HandsProblem.Other, error);
        }

        // La sessione si è chiusa da sola (silenzio lungo, microfono staccato...): si ricomincia, ma non all'infinito
        async void Ended(int g, string why, DateTime started)
        {
            failures = (DateTime.UtcNow - started).TotalSeconds < 10 ? failures + 1 : 0;
            if (failures >= 4) { Fail(HandsProblem.Other, why); return; }
            await Task.Delay(700);
            if (g == gen) Listen(++gen);
        }

        // Quello che resta dopo "Corbol"; null se non comincia così
        public static string AfterName(string text)
        {
            var m = Regex.Match((text ?? "").Trim(), @"^(?:(?:ehi|hey)\s+)?corbol\b[\s,.!]*(.*)$", RegexOptions.IgnoreCase);
            return m.Success ? m.Groups[1].Value.Trim() : null;
        }

        void Heard(string text, SpeechRecognitionConfidence how)
        {
            string cmd = AfterName(text);
            if (cmd == null || how == SpeechRecognitionConfidence.Low || how == SpeechRecognitionConfidence.Rejected) return;
            if (cmd.Length == 0) { Dictate(++gen); return; }
            // cancellare e spegnere solo se si è capito bene
            if (how != SpeechRecognitionConfidence.High && Regex.IsMatch(cmd, "^(elimina|delete)", RegexOptions.IgnoreCase)) return;
            if (Said != null) Said(cmd);
        }

        // Solo "Corbol": la frase che segue è libera
        async void Dictate(int g)
        {
            Drop();
            State(HandsState.Dictating);
            string said = null;
            bool privacy = false;
            SpeechRecognizer r = null;
            try
            {
                r = new SpeechRecognizer(SpeechLanguage());
                r.Constraints.Add(new SpeechRecognitionTopicConstraint(SpeechRecognitionScenario.Dictation, "frase"));
                r.Timeouts.InitialSilenceTimeout = TimeSpan.FromSeconds(6);
                r.Timeouts.EndSilenceTimeout = TimeSpan.FromSeconds(1.2);
                await Wait(r.CompileConstraintsAsync());
                if (g == gen)
                {
                    rec = r;
                    var listening = Wait(r.RecognizeAsync());
                    System.Media.SystemSounds.Asterisk.Play();      // "ti ascolto"
                    var res = await listening;
                    if (res.Status == SpeechRecognitionResultStatus.Success && res.Confidence != SpeechRecognitionConfidence.Rejected) said = res.Text;
                }
            }
            catch (Exception ex) { privacy = (uint)ex.HResult == 0x80045509; }
            if (g != gen) { if (r != null && rec != r) try { r.Dispose(); } catch { } return; }
            Drop();
            if (privacy && Problem != null) Problem(HandsProblem.OnlineSpeech, null);
            else if (!string.IsNullOrWhiteSpace(said) && Said != null)
            {
                string again = AfterName(said);     // "Corbol, Corbol, centra..."
                said = again ?? said.Trim();
                if (said.Length > 0) Said(said);
            }
            if (g == gen) Listen(++gen);        // Said può avere spento l'ascolto
        }

        // ---------- le frasi che il PC riconosce da solo (formato SRGS) ----------

        static string One(IEnumerable<string> items) { return "<one-of>" + string.Concat(items.Select(x => "<item>" + x + "</item>").ToArray()) + "</one-of>"; }
        static string One(string list) { return One(list.Split('|')); }
        static string Opt(string x) { return "<item repeat=\"0-1\">" + x + "</item>"; }
        static string Rule(string id, string x) { return "<rule id=\"" + id + "\">" + x + "</rule>"; }
        static string R(string id) { return "<ruleref uri=\"#" + id + "\"/>"; }

        public static string Grammar(string lang, IEnumerable<string> elementNames)
        {
            bool it = lang.StartsWith("it", StringComparison.OrdinalIgnoreCase);
            var els = elementNames.Select(n => Regex.Replace(n ?? "", @"[^\p{L}\p{N}' ]+", " ").Trim()).Where(n => n.Length > 0 && n.Length <= 40 && n.Any(char.IsLetter))
                .Distinct(StringComparer.CurrentCultureIgnoreCase).Take(60).Select(n => SecurityElement.Escape(n)).ToList();
            els.AddRange(it ? new[] { "questo", "questa" } : new[] { "this" });
            var rules = new StringBuilder();
            string cmd;
            if (it)
            {
                rules.Append(Rule("n", One(PageVoice.Numbers.Skip(2).Concat(new[] { "un", "uno", "una" }))));
                rules.Append(Rule("el", Opt(One("il|lo|la|l'|i|gli|le")) + One(els)));
                rules.Append(Rule("font", "<item>font</item>" + Opt("numero") + One(Enumerable.Range(1, PageDoc.Choices.Length).Select(PageDoc.NumberWord))));
                string cell = One("a|bi|ci|di|e|effe|gi|acca|i|elle|emme|enne|o|pi|qu|erre|esse|ti|u") + R("n");
                rules.Append(Rule("posto", One("in alto|in basso|in alto a destra|in alto a sinistra|in alto al centro|in basso a destra|in basso a sinistra|in basso al centro|al centro|a destra|a sinistra").Replace("</one-of>", "<item>in " + cell + "</item></one-of>")));
                cmd = One(new[]
                {
                    "annulla", "ripeti", "basta", "smetti di ascoltare", "ferma", "nuova pagina", "vai a pagina " + R("n"),
                    One("centra|seleziona|elimina|ingrandisci|rimpicciolisci") + R("el"),
                    R("el") + One("in grassetto|in corsivo|più grande|più piccolo"),
                    R("el") + One("in Arial|in Calibri|in Cambria|in Georgia|in Verdana|in Times New Roman|in Courier New|in Segoe UI"),
                    Opt(One("cambia con il|metti il|usa il")) + R("font"),
                    One("cambia|metti") + R("el") + One("con il|in") + R("font"),
                    One("mostra i font|chiudi i font"),
                    One("sposta|metti") + R("el") + R("posto"),
                    "sposta " + R("el") + Opt("di") + R("n") + One("centimetri|centimetro|millimetri") + One("a destra|a sinistra|in su|in giù|in alto|in basso"),
                    One("sposta|metti") + R("el") + One("sotto|sopra") + R("el"),
                    "tabella " + R("n") + "righe e " + R("n") + "colonne" + Opt("in " + cell)
                });
            }
            else
            {
                rules.Append(Rule("el", Opt("the") + One(els)));
                rules.Append(Rule("posto", One("at top left|at top right|at top center|at bottom left|at bottom right|at bottom center|at center")));
                cmd = One(new[]
                {
                    "undo", "redo", "stop listening", "stop", "new page",
                    One("center|select|delete") + R("el"),
                    R("el") + One("bold|italic|bigger|smaller"),
                    One("put|move") + R("el") + R("posto"),
                    One("put|move") + R("el") + One("below|above") + R("el")
                });
            }
            return "<?xml version=\"1.0\" encoding=\"utf-8\"?>\n<grammar version=\"1.0\" xml:lang=\"" + lang + "\" root=\"tutto\" xmlns=\"http://www.w3.org/2001/06/grammar\">" +
                "<rule id=\"tutto\" scope=\"public\">" + Opt(it ? "ehi" : "hey") + "<item>Corbol</item>" + Opt(R("comando")) + "</rule>" + Rule("comando", cmd) + rules + "</grammar>";
        }
    }
}
