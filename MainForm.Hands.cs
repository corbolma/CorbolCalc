// Voce senza mani nella finestra: il pulsante che la accende, il segnale nella barra di stato, i comandi sentiti. Il riconoscimento
// è in HandsFree.cs. Il microfono non si accende mai da solo: a ogni avvio va riattivata.
using System;
using System.Drawing;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace CorbolCalc
{
    partial class MainForm
    {
        HandsFree hands;                // null = spenta
        string handsNames;              // i nomi che la grammatica conosce adesso
        bool handsPrivacyAsked;
        ToolStripStatusLabel stHands;
        Timer handsTimer;

        void ToggleHands()
        {
            if (hands != null) { StopHands(); Msg(L.T("Voce senza mani spenta", "Hands-free voice off")); return; }
            if (!Settings.Get("hands.told", false))
            {
                if (MessageBox.Show(this,
                    L.T("Con la voce senza mani il microfono resta acceso finché non la spegni.\n\n" +
                        "• «Corbol» e i comandi brevi («Corbol, centra il titolo») li riconosce il PC.\n" +
                        "• Se dici solo «Corbol», dopo il suono la frase che segue passa dalla dettatura di Windows, che può mandarla a Microsoft su internet. Le richieste più complicate vanno all'assistente.\n\n" +
                        "Per spegnerla: «Corbol, basta», oppure di nuovo il pulsante.\n\nAccendere il microfono?",
                        "With hands-free voice the microphone stays on until you turn it off.\n\n" +
                        "• “Corbol” and short commands (“Corbol, center the title”) are recognized on this PC.\n" +
                        "• If you only say “Corbol”, after the sound the next phrase goes through Windows dictation, which may send it to Microsoft over the internet. More complex requests go to the assistant.\n\n" +
                        "To turn it off: “Corbol, stop listening”, or the button again.\n\nTurn the microphone on?"),
                    L.T("Voce senza mani", "Hands-free voice"), MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes) { ShowHands(HandsState.Off); return; }
                Settings.Set("hands.told", true);
                Settings.Save();
            }
            SetVoice(false);     // la dettatura continua (Win+H) userebbe lo stesso microfono
            try { StartHands(); }
            catch (Exception ex)        // Windows troppo vecchio
            {
                StopHands();
                MessageBox.Show(this, L.T("La voce senza mani ha bisogno del riconoscimento vocale di Windows 10 o 11.", "Hands-free voice needs the speech recognition of Windows 10 or 11.") + "\n\n" + ex.Message,
                    "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Fuori da ToggleHands: se i tipi di Windows non ci sono, l'errore arriva al suo catch
        [MethodImpl(MethodImplOptions.NoInlining)]
        void StartHands()
        {
            if (stHands == null)
            {
                stHands = new ToolStripStatusLabel { IsLink = true, LinkBehavior = LinkBehavior.HoverUnderline };
                stHands.Click += delegate { if (hands != null) ToggleHands(); };
                status.Items.Insert(1, stHands);
                handsTimer = new Timer { Interval = 2000 };
                handsTimer.Tick += delegate
                {
                    // elementi nuovi o con un altro nome, o un'altra scheda: cambiano le frasi da riconoscere
                    if (hands == null || handsDictating) return;
                    string now = HandsNames();
                    if (now != handsNames) HandsListen(now);
                };
            }
            hands = new HandsFree();
            var mine = hands;
            hands.StateChanged += s => { if (hands == mine) ShowHands(s); };
            hands.Said += t => { if (hands == mine) HandsSaid(t); };
            hands.Problem += (p, text) => { if (hands == mine) HandsTrouble(p, text); };
            handsTimer.Start();
            HandsListen(HandsNames());
        }

        bool handsDictating;

        string HandsNames()
        {
            return active == null || active.Page == null ? "" : string.Join("\n", active.Page.Items.Select(x => x.Name).Distinct().ToArray());
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void HandsListen(string names)
        {
            handsNames = names;
            hands.Start(names.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries));
        }

        void StopHands()
        {
            var h = hands;
            hands = null;
            if (handsTimer != null) handsTimer.Stop();
            if (h != null) StopHands(h);
            ShowHands(HandsState.Off);
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        static void StopHands(HandsFree h) { h.Stop(); }

        void ShowHands(HandsState s)
        {
            handsDictating = s == HandsState.Dictating;
            foreach (var d in docs) if (d.HandsButton != null) d.HandsButton.Checked = hands != null;
            if (stHands == null) return;
            stHands.Visible = hands != null;
            stHands.Text = handsDictating ? "🔴 " + L.T("Ti ascolto…", "Listening…") : "🎤 " + L.T("Di' «Corbol…»", "Say “Corbol…”");
            stHands.LinkColor = handsDictating ? Color.FromArgb(185, 28, 28) : Color.FromArgb(4, 120, 87);
            stHands.ToolTipText = L.T("Microfono acceso: clic per spegnerlo", "Microphone on: click to turn it off");
        }

        void HandsSaid(string said)
        {
            if (IsDisposed || active == null) return;
            string s = said.Trim().TrimEnd('.', '!', '?').ToLowerInvariant();
            if (Regex.IsMatch(s, "^(basta|smetti di ascoltare|stop listening)$")) { ToggleHands(); return; }
            if (Regex.IsMatch(s, "^(ferma|fermati|stop)$")) { StopAi(); return; }
            if (!CanFocus) { Msg(L.F("Ho sentito «{0}», ma prima chiudi la finestra aperta.", "I heard “{0}”, but close the open window first.", said)); return; }
            if (askCts != null) { Msg(L.F("Ho sentito «{0}», ma l'assistente sta ancora lavorando.", "I heard “{0}”, but the assistant is still working.", said)); return; }
            Msg("🎤 " + said);
            if (active.Page == null)
            {
                if (Regex.IsMatch(s, "^(annulla|undo)$")) { CommitEdit(active); Undo(); return; }
                if (Regex.IsMatch(s, "^(ripeti|redo)$")) { CommitEdit(active); Redo(); return; }
            }
            string typed = aiInput.Text;      // una domanda scritta a metà non si perde
            Ask(said);
            aiInput.Text = typed;
        }

        void HandsTrouble(HandsProblem p, string text)
        {
            if (p == HandsProblem.OnlineSpeech)
            {
                if (handsPrivacyAsked) { Msg(L.T("Dopo «Corbol» di' un comando breve: la dettatura di Windows è spenta.", "After “Corbol” say a short command: Windows dictation is off.")); return; }
                handsPrivacyAsked = true;
                if (MessageBox.Show(this, L.T("Per le frasi libere dopo «Corbol» Windows chiede di attivare \"Riconoscimento vocale online\". I comandi brevi («Corbol, centra il titolo») funzionano anche senza.\n\nAprire le impostazioni di Windows?",
                        "For free phrases after “Corbol”, Windows needs \"Online speech recognition\" turned on. Short commands (“Corbol, center the title”) work without it.\n\nOpen Windows settings?"),
                    L.T("Voce senza mani", "Hands-free voice"), MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes) Util.OpenUrl("ms-settings:privacy-speech");
                return;
            }
            StopHands();
            if (p == HandsProblem.Language)
                MessageBox.Show(this, L.T("In Windows non c'è il riconoscimento vocale per l'italiano o l'inglese: si aggiunge in Impostazioni > Data/ora e lingua > Voce.",
                    "Windows has no speech recognition for English or Italian: add it in Settings > Time & language > Speech."), "CorbolCalc", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (MessageBox.Show(this, L.F("L'ascolto si è fermato: {0}\n\nControlla che il microfono sia collegato e che le app desktop possano usarlo. Aprire le impostazioni del microfono?",
                    "Listening stopped: {0}\n\nCheck that the microphone is connected and that desktop apps may use it. Open the microphone settings?", text),
                L.T("Voce senza mani", "Hands-free voice"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes) Util.OpenUrl("ms-settings:privacy-microphone");
        }
    }
}
