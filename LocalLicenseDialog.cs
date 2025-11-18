using my_addin.Services;
using my_addin.Utils;
using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace my_addin
{
    /// <summary>
    /// Expresto license dialog for entering and validating a local license key.
    /// Uses RSA signature verification to validate license keys against Machine ID.
    /// </summary>
    public partial class LocalLicenseDialog : Form
    {
        private readonly ILicenseService _licenseService;
        private readonly IErrorHandlerService _errorHandler;
        private TextBox _licenseKeyTextBox;
        private Button _registerButton;
        private Label _statusLabel;
        private Label _instructionLabel;
        private PictureBox _logoPictureBox;
        private TextBox _machineIdTextBox;
        private Button _copyMachineIdButton;
        private string _placeholderText = "ここにライセンスキーを入力してください";

        public LocalLicenseDialog(ILicenseService licenseService, IErrorHandlerService errorHandler)
        {
            _licenseService = licenseService ?? throw new ArgumentNullException(nameof(licenseService));
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));

            InitializeComponent();
            SetupEventHandlers();
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();

            // --- Form Settings ---
            this.Text = "Expresto ライセンスのアクティベーション";
            this.Size = new Size(500, 340);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = true;
            this.ShowInTaskbar = true;
            this.TopMost = false;
            this.BackColor = Color.White;
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

            // --- Logo ---
            _logoPictureBox = new PictureBox
            {
                Location = new Point(25, 25),
                Size = new Size(60, 60),
                BackColor = Color.Transparent
            };
            CreateExprestoLogo();

            // --- Heading ---
            var headingLabel = new Label
            {
                Text = "ライセンスキーが必要です",
                Location = new Point(100, 35),
                Size = new Size(300, 30),
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = Color.Black,
                BackColor = Color.Transparent
            };

            // --- Machine ID Section (above license field) ---
            var machineIdHeadingLabel = new Label
            {
                Text = "マシンID（ライセンス生成用）:",
                Location = new Point(25, 100),
                Size = new Size(300, 20),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(70, 70, 70),
                BackColor = Color.Transparent
            };

            _machineIdTextBox = new TextBox
            {
                Location = new Point(25, 125),
                Size = new Size(340, 25),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.Black,
                BackColor = Color.FromArgb(245, 245, 245),
                ReadOnly = true,
                BorderStyle = BorderStyle.FixedSingle,
                Text = GetMachineId()
            };

            _copyMachineIdButton = new Button
            {
                Text = "Copy",
                Location = new Point(380, 123),
                Size = new Size(85, 30),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                BackColor = Color.FromArgb(240, 240, 240),
                ForeColor = Color.Black,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            _copyMachineIdButton.FlatAppearance.BorderSize = 1;
            _copyMachineIdButton.FlatAppearance.BorderColor = Color.FromArgb(200, 200, 200);

            // --- Instruction ---
            _instructionLabel = new Label
            {
                Text = "ライセンスキー (XXXXX-XXXXX-XXXXX-XXXXX-XXXXX)",
                Location = new Point(25, 165),
                Size = new Size(440, 20),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(70, 70, 70),
                BackColor = Color.Transparent
            };

            // --- License Key TextBox (with placeholder support) ---
            _licenseKeyTextBox = new TextBox
            {
                Location = new Point(25, 195),
                Size = new Size(340, 25),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.Gray,
                Text = _placeholderText,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White
            };
            _licenseKeyTextBox.Enter += LicenseKeyTextBox_Enter;
            _licenseKeyTextBox.Leave += LicenseKeyTextBox_Leave;

            // --- Register Button ---
            _registerButton = new Button
            {
                Text = "アクティベート",
                Location = new Point(380, 193),
                Size = new Size(85, 30),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                BackColor = Color.FromArgb(0, 120, 215),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            _registerButton.FlatAppearance.BorderSize = 0;

            // --- Status Label ---
            _statusLabel = new Label
            {
                Text = "",
                Location = new Point(25, 235),
                Size = new Size(440, 40),
                ForeColor = Color.Gray,
                BackColor = Color.Transparent,
            };

            // Add controls
            this.Controls.Add(_logoPictureBox);
            this.Controls.Add(headingLabel);
            this.Controls.Add(machineIdHeadingLabel);
            this.Controls.Add(_machineIdTextBox);
            this.Controls.Add(_copyMachineIdButton);
            this.Controls.Add(_instructionLabel);
            this.Controls.Add(_licenseKeyTextBox);
            this.Controls.Add(_registerButton);
            this.Controls.Add(_statusLabel);

            this.ResumeLayout(false);
        }

        private void CreateExprestoLogo()
        {
            var bmp = new Bitmap(60, 60);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

                using (var cupBrush = new SolidBrush(Color.FromArgb(0, 120, 215)))
                {
                    g.FillRectangle(cupBrush, 15, 25, 30, 25);
                }

                using (var pen = new Pen(Color.FromArgb(0, 120, 215), 4))
                {
                    g.DrawArc(pen, 35, 25, 15, 20, -30, 200);
                }

                using (var pen = new Pen(Color.Gray, 2))
                {
                    g.DrawCurve(pen, new System.Drawing.Point[] {
                        new System.Drawing.Point(25, 10),
                        new System.Drawing.Point(28, 5),
                        new System.Drawing.Point(31, 10)
                    });
                    g.DrawCurve(pen, new System.Drawing.Point[] {
                        new System.Drawing.Point(33, 10),
                        new System.Drawing.Point(36, 5),
                        new System.Drawing.Point(39, 10)
                    });
                }
            }
            _logoPictureBox.Image = bmp;
        }

        private void SetupEventHandlers()
        {
            _registerButton.Click += RegisterButton_Click;
            _licenseKeyTextBox.KeyPress += LicenseKeyTextBox_KeyPress;
            _copyMachineIdButton.Click += CopyMachineIdButton_Click;
            this.KeyPreview = true;
            this.KeyDown += LocalLicenseDialog_KeyDown;
        }

        private string GetMachineId()
        {
            try
            {
                return MachineIdHelper.GetMachineId();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error getting machine ID");
                return "Error retrieving Machine ID";
            }
        }

        private void CopyMachineIdButton_Click(object sender, EventArgs e)
        {
            try
            {
                string machineId = _machineIdTextBox.Text.Trim();
                if (!string.IsNullOrEmpty(machineId))
                {
                    Clipboard.SetText(machineId);
                    ShowStatus("マシンIDをクリップボードにコピーしました！", Color.Green);
                    Task.Delay(2000).ContinueWith(_ =>
                    {
                        if (!IsDisposed && _statusLabel.Text.Contains("コピー"))
                        {
                            try { this.Invoke((Action)(() => { _statusLabel.Text = ""; _statusLabel.Visible = false; })); } catch { }
                        }
                    });
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error copying machine ID to clipboard");
                ShowStatus("マシン ID をクリップボードにコピーできませんでした。", Color.Red);
            }
        }

        private async void RegisterButton_Click(object sender, EventArgs e)
        {
            try
            {
                string licenseKey = SafeGetTextBoxText();
                if (string.IsNullOrWhiteSpace(licenseKey) || licenseKey == _placeholderText)
                {
                    ShowStatus("ライセンスキーを入力してください。", Color.Red);
                    return;
                }

                SafeUpdateButton(false, "検証中...");
                ShowStatus("ライセンスキーを検証中…", Color.FromArgb(0, 120, 215));

                var result = await _licenseService.ValidateLicenseAsync(licenseKey);

                if (result.IsValid)
                {
                    var pptSuccessColor = Color.FromArgb(68, 114, 196);
                    ShowStatus("ライセンスキーが検証されました。PowerPoint ツールとカラーパレットが有効になりました！", pptSuccessColor);

                    try
                    {
                        bool taskpanesCreated = await WaitForTaskPanesAsync(2000);
                        var thisAddIn = Globals.ThisAddIn;
                        if (thisAddIn != null)
                        {
                            var panes = thisAddIn.CustomTaskPanes;
                            foreach (Microsoft.Office.Tools.CustomTaskPane pane in panes)
                            {
                                pane.Visible = true;
                            }
                            ForceRefreshPowerPointUI();
                        }
                    }
                    catch (Exception ex)
                    {
                        _errorHandler.LogError(ex, "Could not enable panes after activation.");
                    }

                    await Task.Delay(1500);
                    SafeCloseDialog();
                }
                else
                {
                    ShowStatus(result.ErrorMessage ?? "検証に失敗しました。", Color.Red);
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error validating license");
                ShowStatus("検証中にエラーが発生しました。", Color.Red);
            }
            finally
            {
                SafeUpdateButton(true, "アクティベート");
            }
        }

        private void LicenseKeyTextBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == (char)Keys.Enter)
            {
                RegisterButton_Click(sender, e);
            }
        }

        private void LocalLicenseDialog_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape)
            {
                this.Close();
            }
        }

        private void LicenseKeyTextBox_Enter(object sender, EventArgs e)
        {
            if (_licenseKeyTextBox.Text == _placeholderText)
            {
                _licenseKeyTextBox.Text = "";
                _licenseKeyTextBox.ForeColor = Color.Black;
            }
        }

        private void LicenseKeyTextBox_Leave(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_licenseKeyTextBox.Text))
            {
                _licenseKeyTextBox.Text = _placeholderText;
                _licenseKeyTextBox.ForeColor = Color.Gray;
            }
        }

        private void ShowStatus(string message, Color color)
        {
            if (this.InvokeRequired)
            {
                this.Invoke((MethodInvoker)delegate
                {
                    _statusLabel.Visible = true;
                    _statusLabel.Text = message;
                    _statusLabel.ForeColor = color;
                    Application.DoEvents();
                });
            }
            else
            {
                _statusLabel.Visible = true;
                _statusLabel.Text = message;
                _statusLabel.ForeColor = color;
                Application.DoEvents();
            }
        }

        private void SafeUpdateButton(bool enabled, string text)
        {
            if (this.InvokeRequired)
            {
                this.Invoke((MethodInvoker)delegate
                {
                    _registerButton.Enabled = enabled;
                    _registerButton.Text = text;
                });
            }
            else
            {
                _registerButton.Enabled = enabled;
                _registerButton.Text = text;
            }
        }

        private void SafeCloseDialog()
        {
            if (this.InvokeRequired)
            {
                this.Invoke((MethodInvoker)delegate { this.Close(); });
            }
            else
            {
                this.Close();
            }
        }

        private string SafeGetTextBoxText()
        {
            if (this.InvokeRequired)
            {
                return (string)this.Invoke((Func<string>)(() => _licenseKeyTextBox.Text.Trim()));
            }
            else
            {
                return _licenseKeyTextBox.Text.Trim();
            }
        }

        private async Task<bool> WaitForTaskPanesAsync(int maxWaitMs = 2000)
        {
            try
            {
                int elapsed = 0;
                int pollInterval = 100;
                while (elapsed < maxWaitMs)
                {
                    var thisAddIn = Globals.ThisAddIn;
                    if (thisAddIn != null && thisAddIn.CustomTaskPanes.Count > 0)
                    {
                        _errorHandler.LogInfo($"Taskpanes detected after {elapsed}ms - found {thisAddIn.CustomTaskPanes.Count} panes");
                        return true;
                    }
                    await Task.Delay(pollInterval);
                    elapsed += pollInterval;
                }
                _errorHandler.LogWarning($"Timeout waiting for taskpanes after {maxWaitMs}ms");
                return false;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error waiting for taskpanes");
                return false;
            }
        }

        private void ForceRefreshPowerPointUI()
        {
            try
            {
                _errorHandler.LogInfo("Forcing PowerPoint UI refresh to show taskpanes...");
                var app = Globals.ThisAddIn.Application;
                if (app != null)
                {
                    Application.DoEvents();

                    var thisAddIn = Globals.ThisAddIn;
                    if (thisAddIn != null && thisAddIn.CustomTaskPanes.Count > 0)
                    {
                        foreach (Microsoft.Office.Tools.CustomTaskPane pane in thisAddIn.CustomTaskPanes)
                        {
                            try
                            {
                                bool wasVisible = pane.Visible;
                                pane.Visible = false;
                                Application.DoEvents();
                                pane.Visible = true;
                                Application.DoEvents();
                            }
                            catch (Exception paneEx)
                            {
                                _errorHandler.LogError(paneEx, $"Error refreshing taskpane {pane.Title}");
                            }
                        }
                    }

                    try
                    {
                        if (Ribbon.Current != null)
                        {
                            Ribbon.Current.RefreshExprestoTabVisibility();
                            Application.DoEvents();
                        }
                    }
                    catch (Exception ribbonEx)
                    {
                        _errorHandler.LogError(ribbonEx, "Error refreshing ribbon");
                    }

                    try
                    {
                        var activeWindow = app.ActiveWindow;
                        if (activeWindow != null)
                        {
                            _ = activeWindow.ViewType;
                            _ = activeWindow.Width;
                        }
                    }
                    catch (Exception winEx)
                    {
                        _errorHandler.LogError(winEx, "Error accessing active window for refresh");
                    }

                    Application.DoEvents();
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error refreshing PowerPoint UI");
            }
        }

        private async Task CheckLicenseServerAsync()
        {
            _licenseKeyTextBox.Enabled = false;
            _registerButton.Enabled = false;

            ShowStatus("ライセンスサーバーを確認中...", Color.Gray);

            try
            {
                var pingTask = _licenseService.PingAsync();
                var timeoutTask = Task.Delay(5000);
                var completed = await Task.WhenAny(pingTask, timeoutTask);

                _licenseKeyTextBox.Enabled = true;
                _registerButton.Enabled = true;
                _licenseKeyTextBox.Text = _placeholderText;
                _licenseKeyTextBox.ForeColor = Color.Gray;
                _licenseKeyTextBox.Focus();

                if (completed == pingTask)
                {
                    await pingTask;
                    ShowStatus("ライセンスサーバーに接続しました ✓", Color.Green);
                }
                else
                {
                    ShowStatus("サーバーが応答していません — 手動でアクティベートできます。", Color.DarkOrange);
                }

                await Task.Delay(1500);
                _statusLabel.Visible = false;
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error contacting license server");
                ShowStatus("サーバーへの接続エラーです。", Color.Red);

                _licenseKeyTextBox.Enabled = true;
                _registerButton.Enabled = true;
            }
        }

        protected override async void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            await CheckLicenseServerAsync();
        }
    }
}
