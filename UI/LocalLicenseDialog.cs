using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using my_addin.Services;

namespace MyAddin.UI
{
    public class LocalLicenseDialog : Form
    {
        private readonly ILicenseService _svc;
        private readonly IErrorHandlerService _err;
        private TextBox _txt;
        private Button _btn;
        private Label _lbl;
        public event Action OnLicensed;

        public LocalLicenseDialog(ILicenseService svc, IErrorHandlerService err)
        {
            _svc = svc; _err = err;
            Text = "License"; StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false;
            Width = 420; Height = 180;

            _txt = new TextBox { Left = 20, Top = 20, Width = 360 };
            _btn = new Button { Left = 20, Top = 60, Width = 120, Text = "Register" };
            _lbl = new Label { Left = 160, Top = 66, Width = 220, ForeColor = Color.Gray, Text = "" };
            Controls.AddRange(new Control[] { _txt, _btn, _lbl });

            _btn.Click += Register_Click;
            AcceptButton = _btn;
        }

        private async void Register_Click(object s, EventArgs e)
        {
            _btn.Enabled = false;
            var key = _txt.Text.Trim();
            try
            {
                var ok = await _svc.ValidateAsync(key);
                if (ok)
                {
                    OnLicensed?.Invoke(); // ok
                    DialogResult = DialogResult.OK;
                    Close();
                    return;
                }
                _lbl.ForeColor = Color.Firebrick;
                _lbl.Text = "Invalid";
            }
            finally { _btn.Enabled = true; }
        }
    }
}
