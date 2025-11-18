using System;
using System.Drawing;
using System.Windows.Forms;
using my_addin.Services;

namespace my_addin
{
    /// <summary>
    /// Custom task pane for user authentication
    /// </summary>
    public partial class AuthenticationTaskPane : UserControl
    {
        private readonly IAuthenticationService _authService;
        private readonly IErrorHandlerService _errorHandler;
        private bool _isSignUpMode = false;

        // UI Controls
        private Panel _mainPanel;
        private Label _titleLabel;
        private Label _subtitleLabel;
        private TextBox _emailTextBox;
        private TextBox _passwordTextBox;
        private TextBox _nameTextBox;
        private Button _signInButton;
        private Button _signUpButton;
        private Button _toggleModeButton;
        private Button _signOutButton;
        private Button _clearAuthButton;
        private Label _userInfoLabel;
        private Label _statusLabel;

        public AuthenticationTaskPane(IAuthenticationService authService, IErrorHandlerService errorHandler)
        {
            _authService = authService ?? throw new ArgumentNullException(nameof(authService));
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
            
            InitializeComponent();
            SetupEventHandlers();
            UpdateUI();
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();

            // Main panel
            _mainPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(10),
                BackColor = Color.White
            };

            // Title
            _titleLabel = new Label
            {
                Text = "PowerPoint アドイン",
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 120, 212),
                AutoSize = true,
                Location = new Point(10, 10)
            };

            // Subtitle
            _subtitleLabel = new Label
            {
                Text = "すべての機能にアクセスするにはサインインしてください",
                Font = new Font("Segoe UI", 10),
                ForeColor = Color.FromArgb(255, 140, 0), // Orange color for offline mode
                AutoSize = true,
                Location = new Point(10, 40)
            };

            // Email textbox
            _emailTextBox = new TextBox
            {
                Text = "メールアドレス",
                ForeColor = Color.Gray,
                Size = new Size(250, 30),
                Location = new Point(10, 80),
                Font = new Font("Segoe UI", 10)
            };
            _emailTextBox.Enter += EmailTextBox_Enter;
            _emailTextBox.Leave += EmailTextBox_Leave;

            // Password textbox
            _passwordTextBox = new TextBox
            {
                Text = "パスワード",
                ForeColor = Color.Gray,
                Size = new Size(250, 30),
                Location = new Point(10, 120),
                Font = new Font("Segoe UI", 10),
                UseSystemPasswordChar = true
            };
            _passwordTextBox.Enter += PasswordTextBox_Enter;
            _passwordTextBox.Leave += PasswordTextBox_Leave;

            // Name textbox (for sign up)
            _nameTextBox = new TextBox
            {
                Text = "氏名",
                ForeColor = Color.Gray,
                Size = new Size(250, 30),
                Location = new Point(10, 160),
                Font = new Font("Segoe UI", 10),
                Visible = false
            };
            _nameTextBox.Enter += NameTextBox_Enter;
            _nameTextBox.Leave += NameTextBox_Leave;

            // Sign in button
            _signInButton = new Button
            {
                Text = "サインイン",
                Size = new Size(120, 35),
                Location = new Point(10, 200),
                BackColor = Color.FromArgb(0, 120, 212),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _signInButton.FlatAppearance.BorderSize = 0;

            // Sign up button
            _signUpButton = new Button
            {
                Text = "登録",
                Size = new Size(120, 35),
                Location = new Point(140, 200),
                BackColor = Color.FromArgb(107, 107, 107),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Visible = false
            };
            _signUpButton.FlatAppearance.BorderSize = 0;

            // Toggle mode button
            _toggleModeButton = new Button
            {
                Text = "アカウントを作成",
                Size = new Size(120, 25),
                Location = new Point(10, 250),
                BackColor = Color.Transparent,
                ForeColor = Color.FromArgb(0, 120, 212),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9),
                Cursor = Cursors.Hand
            };
            _toggleModeButton.FlatAppearance.BorderSize = 0;

            // Sign out button
            _signOutButton = new Button
            {
                Text = "サインアウト",
                Size = new Size(120, 35),
                Location = new Point(10, 200),
                BackColor = Color.FromArgb(232, 17, 35),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Visible = false
            };
            _signOutButton.FlatAppearance.BorderSize = 0;

            // Clear auth button
            _clearAuthButton = new Button
            {
                Text = "認証をクリア",
                Size = new Size(120, 35),
                Location = new Point(140, 200),
                BackColor = Color.FromArgb(128, 128, 128),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Visible = false
            };
            _clearAuthButton.FlatAppearance.BorderSize = 0;

            // User info label
            _userInfoLabel = new Label
            {
                Font = new Font("Segoe UI", 10),
                ForeColor = Color.FromArgb(0, 120, 212),
                AutoSize = true,
                Location = new Point(10, 80),
                Visible = false
            };

            // Status label
            _statusLabel = new Label
            {
                Font = new Font("Segoe UI", 9),
                ForeColor = Color.Red,
                AutoSize = true,
                Location = new Point(10, 280),
                Visible = false
            };

            // Add controls to main panel
            _mainPanel.Controls.Add(_titleLabel);
            _mainPanel.Controls.Add(_subtitleLabel);
            _mainPanel.Controls.Add(_emailTextBox);
            _mainPanel.Controls.Add(_passwordTextBox);
            _mainPanel.Controls.Add(_nameTextBox);
            _mainPanel.Controls.Add(_signInButton);
            _mainPanel.Controls.Add(_signUpButton);
            _mainPanel.Controls.Add(_toggleModeButton);
            _mainPanel.Controls.Add(_signOutButton);
            _mainPanel.Controls.Add(_clearAuthButton);
            _mainPanel.Controls.Add(_userInfoLabel);
            _mainPanel.Controls.Add(_statusLabel);

            // Add main panel to control
            this.Controls.Add(_mainPanel);

            this.ResumeLayout(false);
        }

        private void SetupEventHandlers()
        {
            _signInButton.Click += SignInButton_Click;
            _signUpButton.Click += SignUpButton_Click;
            _toggleModeButton.Click += ToggleModeButton_Click;
            _signOutButton.Click += SignOutButton_Click;
            _clearAuthButton.Click += ClearAuthButton_Click;
            _authService.AuthenticationStateChanged += AuthService_AuthenticationStateChanged;
        }

        private void SignInButton_Click(object sender, EventArgs e)
        {
            try
            {
                ClearStatus();
                
                var email = _emailTextBox.Text.Trim();
                var password = _passwordTextBox.Text;

                if (string.IsNullOrEmpty(email) || email == "メールアドレス" || 
                    string.IsNullOrEmpty(password) || password == "パスワード")
                {
                    ShowStatus("メールアドレスとパスワードの両方を入力してください。", true);
                    return;
                }

                if (_authService.SignIn(email, password))
                {
                    ShowStatus("サインインに成功しました！", false);
                    ClearInputs();
                }
                else
                {
                    ShowStatus("サインインに失敗しました。認証情報を確認してください。", true);
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign in");
                ShowStatus("サインイン中にエラーが発生しました。", true);
            }
        }

        private void SignUpButton_Click(object sender, EventArgs e)
        {
            try
            {
                ClearStatus();
                
                var email = _emailTextBox.Text.Trim();
                var password = _passwordTextBox.Text;
                var name = _nameTextBox.Text.Trim();

                if (string.IsNullOrEmpty(email) || email == "メールアドレス" || 
                    string.IsNullOrEmpty(password) || password == "パスワード" ||
                    string.IsNullOrEmpty(name) || name == "氏名")
                {
                    ShowStatus("すべてのフィールドを入力してください。", true);
                    return;
                }

                if (_authService.SignUp(email, password, name))
                {
                    ShowStatus("登録に成功しました！", false);
                    ClearInputs();
                }
                else
                {
                    ShowStatus("登録に失敗しました。もう一度お試しください。", true);
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign up");
                ShowStatus("登録中にエラーが発生しました。", true);
            }
        }

        private void ToggleModeButton_Click(object sender, EventArgs e)
        {
            _isSignUpMode = !_isSignUpMode;
            UpdateUI();
            ClearInputs();
            ClearStatus();
        }

        private void SignOutButton_Click(object sender, EventArgs e)
        {
            try
            {
                _authService.SignOut();
                ClearInputs();
                ClearStatus();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign out");
                ShowStatus("サインアウト中にエラーが発生しました。", true);
            }
        }

        private void ClearAuthButton_Click(object sender, EventArgs e)
        {
            try
            {
                _authService.SignOut();
                ClearInputs();
                ClearStatus();
                ShowStatus("認証データがクリアされました。再度サインインできます。", false);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error clearing authentication data");
                ShowStatus("認証データのクリア中にエラーが発生しました。", true);
            }
        }

        private void AuthService_AuthenticationStateChanged(object sender, bool isAuthenticated)
        {
            if (InvokeRequired)
            {
                Invoke(new Action(() => UpdateUI()));
            }
            else
            {
                UpdateUI();
            }
        }

        private void UpdateUI()
        {
            if (_authService.IsAuthenticated)
            {
                // Show authenticated state
                _titleLabel.Text = "ようこそ！";
                _subtitleLabel.Text = $"{_authService.CurrentUserEmail} としてサインイン中";
                _subtitleLabel.ForeColor = Color.FromArgb(0, 120, 212);
                
                _emailTextBox.Visible = false;
                _passwordTextBox.Visible = false;
                _nameTextBox.Visible = false;
                _signInButton.Visible = false;
                _signUpButton.Visible = false;
                _toggleModeButton.Visible = false;
                _signOutButton.Visible = true;
                _clearAuthButton.Visible = true;
                _userInfoLabel.Visible = true;
                _userInfoLabel.Text = $"ようこそ、{_authService.CurrentUserEmail} さん！";
                _userInfoLabel.ForeColor = Color.FromArgb(0, 120, 212);
                
                // Update sign out button text and make it more prominent
                _signOutButton.Text = "サインアウト";
                _signOutButton.BackColor = Color.FromArgb(232, 17, 35);
                _signOutButton.Size = new Size(150, 40);
                _signOutButton.Location = new Point(10, 200);
            }
            else
            {
                // Show unauthenticated state
                _titleLabel.Text = "PowerPoint アドイン";
                _subtitleLabel.Text = _isSignUpMode ? "アカウントを作成（オフラインモード）" : "すべての機能にアクセスするにはサインインしてください（オフラインモード）";
                _subtitleLabel.ForeColor = Color.FromArgb(255, 140, 0); // Orange color for offline mode
                
                _emailTextBox.Visible = true;
                _passwordTextBox.Visible = true;
                _nameTextBox.Visible = _isSignUpMode;
                _signInButton.Visible = !_isSignUpMode;
                _signUpButton.Visible = _isSignUpMode;
                _toggleModeButton.Visible = true;
                _toggleModeButton.Text = _isSignUpMode ? "既にアカウントをお持ちですか？" : "アカウントを作成";
                _signOutButton.Visible = false;
                _clearAuthButton.Visible = false;
                _userInfoLabel.Visible = false;
            }
        }

        private void ShowStatus(string message, bool isError)
        {
            _statusLabel.Text = message;
            _statusLabel.ForeColor = isError ? Color.Red : Color.Green;
            _statusLabel.Visible = true;
        }

        private void ClearStatus()
        {
            _statusLabel.Visible = false;
        }

        private void ClearInputs()
        {
            _emailTextBox.Text = "メールアドレス";
            _emailTextBox.ForeColor = Color.Gray;
            _passwordTextBox.Text = "パスワード";
            _passwordTextBox.ForeColor = Color.Gray;
            _passwordTextBox.UseSystemPasswordChar = false;
            _nameTextBox.Text = "氏名";
            _nameTextBox.ForeColor = Color.Gray;
        }

        private void EmailTextBox_Enter(object sender, EventArgs e)
        {
            if (_emailTextBox.Text == "メールアドレス")
            {
                _emailTextBox.Text = "";
                _emailTextBox.ForeColor = Color.Black;
            }
        }

        private void EmailTextBox_Leave(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_emailTextBox.Text))
            {
                _emailTextBox.Text = "メールアドレス";
                _emailTextBox.ForeColor = Color.Gray;
            }
        }

        private void PasswordTextBox_Enter(object sender, EventArgs e)
        {
            if (_passwordTextBox.Text == "パスワード")
            {
                _passwordTextBox.Text = "";
                _passwordTextBox.ForeColor = Color.Black;
                _passwordTextBox.UseSystemPasswordChar = true;
            }
        }

        private void PasswordTextBox_Leave(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_passwordTextBox.Text))
            {
                _passwordTextBox.Text = "パスワード";
                _passwordTextBox.ForeColor = Color.Gray;
                _passwordTextBox.UseSystemPasswordChar = false;
            }
        }

        private void NameTextBox_Enter(object sender, EventArgs e)
        {
            if (_nameTextBox.Text == "氏名")
            {
                _nameTextBox.Text = "";
                _nameTextBox.ForeColor = Color.Black;
            }
        }

        private void NameTextBox_Leave(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_nameTextBox.Text))
            {
                _nameTextBox.Text = "氏名";
                _nameTextBox.ForeColor = Color.Gray;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _authService.AuthenticationStateChanged -= AuthService_AuthenticationStateChanged;
            }
            base.Dispose(disposing);
        }
    }
}
