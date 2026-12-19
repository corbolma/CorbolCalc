// CorbolCalc - finestra per scrivere larghezza e altezza in millimetri
// (colonne e righe delle schede a griglia, caselle di testo del foglio libero)

using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace CorbolCalc
{
    class SizeDialog : Form
    {
        // Risultato: null = non toccare; NaN = automatica; altrimenti millimetri
        public double? NewWidth { get; private set; }
        public double? NewHeight { get; private set; }

        readonly NumericUpDown w, h;
        readonly CheckBox wAuto, hAuto;
        bool wTouched, hTouched;

        // width/height: valori di partenza in mm (null = quella riga non c'è); auto*: testo della casella "automatica"
        public SizeDialog(string title, string info, double? width, bool widthAuto, string autoW, double? height, bool heightAuto, string autoH, float scale)
        {
            Func<int, int> S = px => (int)Math.Round(px * scale);
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Segoe UI", 9f);
            AutoScaleMode = AutoScaleMode.None;

            int y = S(12);
            var lb = new Label { Text = info, Location = new Point(S(12), y), AutoSize = true, MaximumSize = new Size(S(360), 0) };
            Controls.Add(lb);
            y += lb.PreferredHeight + S(10);

            Func<string, double?, bool, string, Action, Tuple<NumericUpDown, CheckBox>> row = (label, val, auto, autoText, touched) =>
            {
                if (val == null) return Tuple.Create<NumericUpDown, CheckBox>(null, null);
                Controls.Add(new Label { Text = label, Location = new Point(S(12), y + S(3)), AutoSize = true });
                var n = new NumericUpDown { Minimum = 1, Maximum = 2000, DecimalPlaces = 1, Increment = 1, Location = new Point(S(130), y), Width = S(80), TextAlign = HorizontalAlignment.Right };
                n.Value = (decimal)Math.Max(1, Math.Min(2000, Math.Round(val.Value, 1)));
                Controls.Add(new Label { Text = "mm", Location = new Point(S(214), y + S(3)), AutoSize = true });
                CheckBox c = null;
                if (autoText != null)
                {
                    c = new CheckBox { Text = autoText, Location = new Point(S(130), y + S(28)), AutoSize = true, Checked = auto };
                    Controls.Add(c);
                    n.Enabled = !auto;
                    c.CheckedChanged += delegate { n.Enabled = !c.Checked; touched(); };
                }
                n.ValueChanged += delegate { touched(); };
                n.KeyUp += delegate { touched(); };
                Controls.Add(n);
                y += c != null ? S(58) : S(34);
                return Tuple.Create(n, c);
            };
            var a = row(L.T("Larghezza:", "Width:"), width, widthAuto, autoW, () => wTouched = true);
            w = a.Item1; wAuto = a.Item2;
            var b = row(L.T("Altezza:", "Height:"), height, heightAuto, autoH, () => hTouched = true);
            h = b.Item1; hAuto = b.Item2;

            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Size = new Size(S(84), S(28)) };
            var cancel = new Button { Text = L.T("Annulla", "Cancel"), DialogResult = DialogResult.Cancel, Size = new Size(S(84), S(28)) };
            int right = Math.Max(S(300), lb.Right + S(12));
            cancel.Location = new Point(right - cancel.Width, y + S(6));
            ok.Location = new Point(cancel.Left - ok.Width - S(8), y + S(6));
            Controls.Add(ok); Controls.Add(cancel);
            AcceptButton = ok; CancelButton = cancel;
            ClientSize = new Size(right + S(12), cancel.Bottom + S(12));

            FormClosing += (s, e) =>
            {
                if (DialogResult != DialogResult.OK) return;
                NewWidth = Result(w, wAuto, wTouched);
                NewHeight = Result(h, hAuto, hTouched);
            };
            Shown += delegate { var first = w ?? h; if (first != null) { first.Select(); first.Select(0, first.Text.Length); } };
        }

        static double? Result(NumericUpDown n, CheckBox auto, bool touched)
        {
            if (n == null || !touched) return null;
            if (auto != null && auto.Checked) return double.NaN;
            return (double)n.Value;
        }

        public static string Mm(double v) { return v.ToString("0.#", CultureInfo.CurrentCulture); }
    }
}
