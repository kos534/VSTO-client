using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;
using my_addin.Core;

namespace my_addin
{
    public partial class CompanyTemplateDialog : Form
    {
        private ListBox lstTemplates;
        private TextBox txtCompanyName;
        private TextBox txtTemplateName;
        private TextBox txtDescription;
        private TextBox txtUserName;
        private TextBox txtSearch;
        private Button btnSave;
        private Button btnLoad;
        private Button btnEdit;
        private Button btnDelete;
        private Button btnExportCsv;
        private Button btnImportCsv;
        private Button btnOK;
        private Button btnCancel;
        private Label lblCompanyName;
        private Label lblTemplateName;
        private Label lblDescription;
        private Label lblUserName;
        private Label lblSearch;
        private GroupBox grpTemplateInfo;
        private GroupBox grpActions;
        private Panel pnlColorPreview;
        private Panel pnlTemplateList;
        private Label lblTemplateCount;
        private Label lblColorCount;
        private Label lblCreatedDate;
        private ToolTip toolTip;

        public CompanyTemplateManager.CompanyTemplate SelectedTemplate { get; private set; }

        public CompanyTemplateDialog()
        {
            InitializeComponent();
            LoadTemplates();
        }

        private void InitializeComponent()
        {
            this.Text = "Company Color Palette Templates";
            this.Size = new Size(1000, 750);
            this.MinimumSize = new Size(900, 650);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.MaximizeBox = true;
            this.MinimizeBox = true;
            this.BackColor = Color.FromArgb(248, 249, 250);
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

            // Template list container
            pnlTemplateList = new Panel
            {
                Location = new Point(12, 12),
                Size = new Size(350, 500),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White
            };

            // Search box
            lblSearch = new Label
            {
                Text = "Search Templates:",
                Location = new Point(10, 10),
                Size = new Size(120, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };
            pnlTemplateList.Controls.Add(lblSearch);

            txtSearch = new TextBox
            {
                Location = new Point(10, 35),
                Size = new Size(330, 23),
                Font = new Font("Segoe UI", 9F)
            };
            txtSearch.TextChanged += TxtSearch_TextChanged;
            pnlTemplateList.Controls.Add(txtSearch);

            // Template count label
            lblTemplateCount = new Label
            {
                Text = "Templates: 0",
                Location = new Point(10, 65),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8F, FontStyle.Italic),
                ForeColor = Color.Gray
            };
            pnlTemplateList.Controls.Add(lblTemplateCount);

            // Template list
            lstTemplates = new ListBox
            {
                Location = new Point(10, 90),
                Size = new Size(330, 400),
                Font = new Font("Segoe UI", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = 25
            };
            lstTemplates.SelectedIndexChanged += LstTemplates_SelectedIndexChanged;
            lstTemplates.DrawItem += LstTemplates_DrawItem;
            lstTemplates.MouseMove += LstTemplates_MouseMove;
            lstTemplates.MouseLeave += LstTemplates_MouseLeave;
            pnlTemplateList.Controls.Add(lstTemplates);

            // Initialize tooltip
            toolTip = new ToolTip
            {
                IsBalloon = false,
                ToolTipTitle = "Template Details",
                ShowAlways = false
            };

            Controls.Add(pnlTemplateList);

            // Template info group
            grpTemplateInfo = new GroupBox
            {
                Text = "Template Information",
                Location = new Point(380, 12),
                Size = new Size(600, 280),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 51, 51)
            };

            lblCompanyName = new Label
            {
                Text = "Company Name:",
                Location = new Point(15, 30),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };
            grpTemplateInfo.Controls.Add(lblCompanyName);

            txtCompanyName = new TextBox
            {
                Location = new Point(15, 50),
                Size = new Size(280, 23),
                Font = new Font("Segoe UI", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                ReadOnly = true
            };
            grpTemplateInfo.Controls.Add(txtCompanyName);

            lblTemplateName = new Label
            {
                Text = "Template Name:",
                Location = new Point(310, 30),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };
            grpTemplateInfo.Controls.Add(lblTemplateName);

            txtTemplateName = new TextBox
            {
                Location = new Point(310, 50),
                Size = new Size(270, 23),
                Font = new Font("Segoe UI", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                ReadOnly = true
            };
            grpTemplateInfo.Controls.Add(txtTemplateName);

            lblUserName = new Label
            {
                Text = "Created By:",
                Location = new Point(15, 85),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };
            grpTemplateInfo.Controls.Add(lblUserName);

            txtUserName = new TextBox
            {
                Location = new Point(15, 105),
                Size = new Size(280, 23),
                Font = new Font("Segoe UI", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                ReadOnly = true
            };
            grpTemplateInfo.Controls.Add(txtUserName);

            // Metadata labels
            lblColorCount = new Label
            {
                Text = "Colors: 0",
                Location = new Point(310, 85),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
                ForeColor = Color.FromArgb(102, 102, 102)
            };
            grpTemplateInfo.Controls.Add(lblColorCount);

            lblCreatedDate = new Label
            {
                Text = "Created: -",
                Location = new Point(310, 105),
                Size = new Size(150, 20),
                Font = new Font("Segoe UI", 8F, FontStyle.Italic),
                ForeColor = Color.FromArgb(102, 102, 102)
            };
            grpTemplateInfo.Controls.Add(lblCreatedDate);

            lblDescription = new Label
            {
                Text = "Description:",
                Location = new Point(15, 140),
                Size = new Size(100, 20),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };
            grpTemplateInfo.Controls.Add(lblDescription);

            txtDescription = new TextBox
            {
                Location = new Point(15, 160),
                Size = new Size(565, 100),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("Segoe UI", 9F),
                BorderStyle = BorderStyle.FixedSingle,
                ReadOnly = true
            };
            grpTemplateInfo.Controls.Add(txtDescription);

            Controls.Add(grpTemplateInfo);

            // Actions group
            grpActions = new GroupBox
            {
                Text = "Actions",
                Location = new Point(380, 310),
                Size = new Size(600, 120),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 51, 51)
            };

            // Template buttons (first row)
            btnSave = new Button
            {
                Text = "Add Template",
                Location = new Point(15, 30),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(0, 123, 255),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += BtnSave_Click;
            grpActions.Controls.Add(btnSave);

            btnLoad = new Button
            {
                Text = "Load Template",
                Location = new Point(155, 30),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnLoad.FlatAppearance.BorderSize = 0;
            btnLoad.Click += BtnLoad_Click;
            grpActions.Controls.Add(btnLoad);

            btnEdit = new Button
            {
                Text = "Edit Template",
                Location = new Point(295, 30),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(255, 193, 7),
                ForeColor = Color.Black,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnEdit.FlatAppearance.BorderSize = 0;
            btnEdit.Click += BtnEdit_Click;
            grpActions.Controls.Add(btnEdit);

            btnDelete = new Button
            {
                Text = "Delete Template",
                Location = new Point(435, 30),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(220, 53, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnDelete.FlatAppearance.BorderSize = 0;
            btnDelete.Click += BtnDelete_Click;
            grpActions.Controls.Add(btnDelete);

            // CSV buttons (second row)
            btnExportCsv = new Button
            {
                Text = "Export CSV",
                Location = new Point(15, 75),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnExportCsv.FlatAppearance.BorderSize = 0;
            btnExportCsv.Click += BtnExportCsv_Click;
            grpActions.Controls.Add(btnExportCsv);

            btnImportCsv = new Button
            {
                Text = "Import CSV",
                Location = new Point(155, 75),
                Size = new Size(130, 35),
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(255, 193, 7),
                ForeColor = Color.Black,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnImportCsv.FlatAppearance.BorderSize = 0;
            btnImportCsv.Click += BtnImportCsv_Click;
            grpActions.Controls.Add(btnImportCsv);

            Controls.Add(grpActions);

            // Color palette preview
            var lblPreview = new Label
            {
                Text = "🎨 Color Palette Preview",
                Location = new Point(12, 530),
                Size = new Size(200, 25),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 51, 51)
            };
            Controls.Add(lblPreview);

            // Color preview panel
            pnlColorPreview = new Panel
            {
                Location = new Point(12, 560),
                Size = new Size(350, 100),
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };
            Controls.Add(pnlColorPreview);

            // Footer buttons
            btnOK = new Button
            {
                Text = "✓ OK",
                Location = new Point(780, 680),
                Size = new Size(90, 35),
                DialogResult = DialogResult.OK,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnOK.FlatAppearance.BorderSize = 0;
            Controls.Add(btnOK);

            btnCancel = new Button
            {
                Text = "✗ Cancel",
                Location = new Point(880, 680),
                Size = new Size(90, 35),
                DialogResult = DialogResult.Cancel,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnCancel.FlatAppearance.BorderSize = 0;
            Controls.Add(btnCancel);

            this.AcceptButton = btnOK;
            this.CancelButton = btnCancel;
            
            // Add resize event handler for responsive behavior
            this.Resize += CompanyTemplateDialog_Resize;
        }

        private void CompanyTemplateDialog_Resize(object sender, EventArgs e)
        {
            // Ensure minimum sizes are maintained
            if (this.Width < 900) this.Width = 900;
            if (this.Height < 650) this.Height = 650;
            
            // Update template list panel height to fill available space
            if (pnlTemplateList != null)
            {
                int availableHeight = this.ClientSize.Height - 200; // Leave space for color preview and footer
                pnlTemplateList.Height = Math.Max(300, availableHeight);
                
                // Update list box height within the panel
                if (lstTemplates != null)
                {
                    lstTemplates.Height = pnlTemplateList.Height - 100; // Leave space for search and count
                }
            }
        }

        private void LoadTemplates()
        {
            lstTemplates.Items.Clear();
            var templates = CompanyTemplateManager.GetAllTemplates();
            
            foreach (var template in templates)
            {
                lstTemplates.Items.Add(template);
            }
            
            // Update template count
            if (lblTemplateCount != null)
            {
                lblTemplateCount.Text = $"Templates: {templates.Count}";
            }
        }

        private void LstTemplates_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (lstTemplates.SelectedIndex >= 0)
            {
                var template = lstTemplates.SelectedItem as CompanyTemplateManager.CompanyTemplate;
                if (template != null)
                {
                    LoadTemplateInfo(template);
                    
                    // Reset to normal mode when selecting a different template
                    if (btnEdit.Text == "Update Template")
                    {
                        ResetToNormalMode();
                    }
                }
            }
        }

        private void LoadTemplateInfo(CompanyTemplateManager.CompanyTemplate template)
        {
            txtCompanyName.Text = template.CompanyName;
            txtTemplateName.Text = template.TemplateName;
            txtUserName.Text = template.UserName;
            txtDescription.Text = template.Description;
            SelectedTemplate = template;
            
            // Update metadata labels
            if (lblColorCount != null)
            {
                lblColorCount.Text = $"Colors: {template.Colors?.Count ?? 0}";
            }
            
            if (lblCreatedDate != null)
            {
                lblCreatedDate.Text = $"Created: {template.CreatedDate:yyyy-MM-dd HH:mm}";
            }
            
            // Update color preview
            UpdateColorPreview(template);
        }

        private void UpdateColorPreview(CompanyTemplateManager.CompanyTemplate template)
        {
            if (pnlColorPreview == null || template == null) return;
            
            pnlColorPreview.Controls.Clear();
            
            if (template.Colors == null || template.Colors.Count == 0)
            {
                var noColorsLabel = new Label
                {
                    Text = "No colors in this template",
                    Location = new Point(10, 40),
                    Size = new Size(200, 20),
                    Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                    ForeColor = Color.Gray,
                    TextAlign = ContentAlignment.MiddleCenter
                };
                pnlColorPreview.Controls.Add(noColorsLabel);
                return;
            }
            
            int x = 8, y = 8;
            int colorSize = 24;
            int maxColorsPerRow = 13;
            int currentRow = 0;
            int colorCount = 0;
            
            foreach (var colorHex in template.Colors.Take(39)) // Show max 39 colors (3 rows)
            {
                try
                {
                    var color = ColorPaletteDefinition.FromHex(colorHex);
                    var colorBox = new Panel
                    {
                        Location = new Point(x, y),
                        Size = new Size(colorSize, colorSize),
                        BackColor = color,
                        BorderStyle = BorderStyle.FixedSingle
                    };
                    
                    // Add tooltip with color information
                    var tooltip = new ToolTip();
                    tooltip.SetToolTip(colorBox, $"Color {colorCount + 1}: {colorHex}\nRGB: {color.R}, {color.G}, {color.B}");
                    
                    pnlColorPreview.Controls.Add(colorBox);
                    
                    x += colorSize + 3;
                    currentRow++;
                    colorCount++;
                    
                    if (currentRow >= maxColorsPerRow)
                    {
                        x = 8;
                        y += colorSize + 3;
                        currentRow = 0;
                    }
                }
                catch { }
            }
            
            // Add "more colors" indicator if there are more than 39 colors
            if (template.Colors.Count > 39)
            {
                var moreLabel = new Label
                {
                    Text = $"+{template.Colors.Count - 39} more",
                    Location = new Point(x, y),
                    Size = new Size(80, 20),
                    Font = new Font("Segoe UI", 8F, FontStyle.Italic),
                    ForeColor = Color.Gray
                };
                pnlColorPreview.Controls.Add(moreLabel);
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            // If fields are read-only, enable editing for new template
            if (txtCompanyName.ReadOnly)
            {
                // Enable editing for new template
                txtCompanyName.ReadOnly = false;
                txtTemplateName.ReadOnly = false;
                txtUserName.ReadOnly = false;
                txtDescription.ReadOnly = false;
                
                // Clear fields for new template
                txtCompanyName.Text = "";
                txtTemplateName.Text = "";
                txtUserName.Text = "";
                txtDescription.Text = "";
                
                // Focus on first field
                txtCompanyName.Focus();
                return;
            }

            if (string.IsNullOrWhiteSpace(txtCompanyName.Text) || string.IsNullOrWhiteSpace(txtTemplateName.Text))
            {
                MessageBox.Show("会社名とテンプレート名の両方を入力してください。", "検証エラー", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                bool isUpdate = btnEdit.Text == "Update Template";
                CompanyTemplateManager.CompanyTemplate template;
                
                if (isUpdate && SelectedTemplate != null)
                {
                    // Update existing template
                    template = new CompanyTemplateManager.CompanyTemplate
                    {
                        CompanyName = txtCompanyName.Text.Trim(),
                        TemplateName = txtTemplateName.Text.Trim(),
                        UserName = txtUserName.Text.Trim(),
                        Description = txtDescription.Text.Trim(),
                        Colors = new List<string>(SelectedTemplate.Colors), // Keep existing colors
                        CreatedDate = SelectedTemplate.CreatedDate, // Keep original creation date
                        ModifiedDate = DateTime.Now
                    };
                    
                    // Delete old template if company or template name changed
                    if (SelectedTemplate.CompanyName != template.CompanyName || 
                        SelectedTemplate.TemplateName != template.TemplateName)
                    {
                        CompanyTemplateManager.DeleteTemplate(SelectedTemplate.CompanyName, SelectedTemplate.TemplateName);
                    }
                }
                else
                {
                    // Create new template
                    var currentPalette = ColorPaletteStorage.LoadOrDefault();
                    template = new CompanyTemplateManager.CompanyTemplate
                    {
                        CompanyName = txtCompanyName.Text.Trim(),
                        TemplateName = txtTemplateName.Text.Trim(),
                        UserName = txtUserName.Text.Trim(),
                        Description = txtDescription.Text.Trim(),
                        Colors = new List<string>(currentPalette.Colors),
                        CreatedDate = DateTime.Now,
                        ModifiedDate = DateTime.Now
                    };
                }

                if (CompanyTemplateManager.SaveCompanyTemplate(template))
                {
                    string message = isUpdate ? "テンプレートが正常に更新されました！" : "テンプレートが正常に保存されました！";
                    MessageBox.Show(message, "成功", 
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    
                    // Reset to normal mode
                    ResetToNormalMode();
                    LoadTemplates();
                }
                else
                {
                    string message = isUpdate ? "テンプレートの更新に失敗しました。" : "テンプレートの保存に失敗しました。";
                    MessageBox.Show(message, "エラー", 
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                string message = btnEdit.Text == "Update Template" ? "Error updating template" : "Error saving template";
                MessageBox.Show($"{message}: {ex.Message}", "Error", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            if (SelectedTemplate == null)
            {
                MessageBox.Show("Please select a template to load.", "No Selection", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var palette = CompanyTemplateManager.ToColorPaletteDefinition(SelectedTemplate);
                ColorPaletteStorage.Save(palette);
                
                MessageBox.Show("Template loaded successfully! The color palette has been updated.", "Success", 
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading template: {ex.Message}", "Error", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            if (SelectedTemplate == null)
            {
                MessageBox.Show("Please select a template to edit.", "No Selection", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                // Enable editing of template fields
                txtCompanyName.ReadOnly = false;
                txtTemplateName.ReadOnly = false;
                txtUserName.ReadOnly = false;
                txtDescription.ReadOnly = false;
                
                // Change Edit button text to indicate update mode
                btnEdit.Text = "Update Template";
                btnEdit.BackColor = Color.FromArgb(40, 167, 69);
                btnEdit.ForeColor = Color.White;
                
                // Focus on the first field
                txtCompanyName.Focus();
                txtCompanyName.SelectAll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error entering edit mode: {ex.Message}", "Error", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (SelectedTemplate == null)
            {
                MessageBox.Show("Please select a template to delete.", "No Selection", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var result = MessageBox.Show(
                $"Are you sure you want to delete the template '{SelectedTemplate.CompanyName} - {SelectedTemplate.TemplateName}'?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    if (CompanyTemplateManager.DeleteTemplate(SelectedTemplate.CompanyName, SelectedTemplate.TemplateName))
                    {
                        MessageBox.Show("Template deleted successfully!", "Success", 
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                        LoadTemplates();
                        ClearTemplateInfo();
                    }
                    else
                    {
                        MessageBox.Show("Failed to delete template.", "Error", 
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error deleting template: {ex.Message}", "Error", 
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnExportCsv_Click(object sender, EventArgs e)
        {
            if (SelectedTemplate == null)
            {
                MessageBox.Show("Please select a template to export.", "No Selection", 
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var saveDialog = new SaveFileDialog
                {
                    Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*",
                    FileName = $"{SelectedTemplate.CompanyName}_{SelectedTemplate.TemplateName}.csv",
                    Title = "Export Template as CSV"
                };

                if (saveDialog.ShowDialog() == DialogResult.OK)
                {
                    var csvPath = CompanyTemplateManager.GetCsvFilePath(SelectedTemplate.CompanyName, SelectedTemplate.TemplateName);
                    if (System.IO.File.Exists(csvPath))
                    {
                        System.IO.File.Copy(csvPath, saveDialog.FileName, true);
                        MessageBox.Show("Template exported successfully!", "Success", 
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("Template file not found.", "Error", 
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error exporting template: {ex.Message}", "Error", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnImportCsv_Click(object sender, EventArgs e)
        {
            try
            {
                var openDialog = new OpenFileDialog
                {
                    Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*",
                    Title = "Import Template from CSV"
                };

                if (openDialog.ShowDialog() == DialogResult.OK)
                {
                    var lines = System.IO.File.ReadAllLines(openDialog.FileName);
                    var colors = new List<string>();
                    
                    foreach (var line in lines)
                    {
                        var trimmed = line.Trim();
                        if (!string.IsNullOrWhiteSpace(trimmed) && !trimmed.StartsWith("#"))
                        {
                            colors.Add(trimmed);
                        }
                    }

                    if (colors.Count > 0)
                    {
                        var palette = new ColorPaletteDefinition
                        {
                            Name = "Imported Template",
                            Colors = colors
                        };
                        
                        ColorPaletteStorage.Save(palette);
                        MessageBox.Show($"Imported {colors.Count} colors successfully!", "Success", 
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("No valid colors found in the CSV file.", "Import Error", 
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error importing CSV: {ex.Message}", "Error", 
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ClearTemplateInfo()
        {
            txtCompanyName.Text = "";
            txtTemplateName.Text = "";
            txtUserName.Text = "";
            txtDescription.Text = "";
            SelectedTemplate = null;
            
            // Clear metadata labels
            if (lblColorCount != null)
            {
                lblColorCount.Text = "Colors: 0";
            }
            
            if (lblCreatedDate != null)
            {
                lblCreatedDate.Text = "Created: -";
            }
            
            // Clear color preview
            if (pnlColorPreview != null)
            {
                pnlColorPreview.Controls.Clear();
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            FilterTemplates();
        }

        private void FilterTemplates()
        {
            if (lstTemplates == null) return;
            
            var searchText = txtSearch?.Text?.ToLower() ?? "";
            var allTemplates = CompanyTemplateManager.GetAllTemplates();
            
            lstTemplates.Items.Clear();
            
            var filteredTemplates = string.IsNullOrWhiteSpace(searchText) 
                ? allTemplates 
                : allTemplates.Where(t => 
                    t.CompanyName.ToLower().Contains(searchText) ||
                    t.TemplateName.ToLower().Contains(searchText) ||
                    (t.Description?.ToLower().Contains(searchText) ?? false) ||
                    (t.UserName?.ToLower().Contains(searchText) ?? false)
                ).ToList();
            
            foreach (var template in filteredTemplates)
            {
                lstTemplates.Items.Add(template);
            }
            
            // Update template count
            if (lblTemplateCount != null)
            {
                lblTemplateCount.Text = $"Templates: {filteredTemplates.Count}";
            }
        }

        private void LstTemplates_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            
            var template = lstTemplates.Items[e.Index] as CompanyTemplateManager.CompanyTemplate;
            if (template == null) return;
            
            e.DrawBackground();
            
            // Determine colors based on selection
            Color textColor = (e.State & DrawItemState.Selected) == DrawItemState.Selected 
                ? Color.White 
                : Color.FromArgb(51, 51, 51);
            
            Color backColor = (e.State & DrawItemState.Selected) == DrawItemState.Selected 
                ? Color.FromArgb(0, 123, 255) 
                : (e.Index % 2 == 0 ? Color.White : Color.FromArgb(248, 249, 250));
            
            Color secondaryTextColor = (e.State & DrawItemState.Selected) == DrawItemState.Selected 
                ? Color.FromArgb(200, 200, 200) 
                : Color.FromArgb(102, 102, 102);
            
            // Fill background
            using (var brush = new SolidBrush(backColor))
            {
                e.Graphics.FillRectangle(brush, e.Bounds);
            }
            
            // Draw border for better separation
            if ((e.State & DrawItemState.Selected) != DrawItemState.Selected)
            {
                using (var pen = new Pen(Color.FromArgb(230, 230, 230), 1))
                {
                    e.Graphics.DrawLine(pen, e.Bounds.X, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
                }
            }
            
            // Draw template information
            var font = new Font("Segoe UI", 9F, FontStyle.Regular);
            var boldFont = new Font("Segoe UI", 9.5F, FontStyle.Bold);
            var smallFont = new Font("Segoe UI", 8F, FontStyle.Regular);
            
            var textBrush = new SolidBrush(textColor);
            var secondaryBrush = new SolidBrush(secondaryTextColor);
            
            // Company name (bold, larger)
            var companyRect = new Rectangle(e.Bounds.X + 12, e.Bounds.Y + 4, e.Bounds.Width - 20, 16);
            e.Graphics.DrawString(template.CompanyName, boldFont, textBrush, companyRect);
            
            // Template name (smaller, secondary color) - only show if not "sample"
            if (!string.Equals(template.TemplateName, "sample", StringComparison.OrdinalIgnoreCase))
            {
                var templateRect = new Rectangle(e.Bounds.X + 12, e.Bounds.Y + 20, e.Bounds.Width - 20, 14);
                e.Graphics.DrawString(template.TemplateName, font, secondaryBrush, templateRect);
            }
            
            e.DrawFocusRectangle();
            
            font.Dispose();
            boldFont.Dispose();
            smallFont.Dispose();
            textBrush.Dispose();
            secondaryBrush.Dispose();
        }

        private void LstTemplates_MouseMove(object sender, MouseEventArgs e)
        {
            int index = lstTemplates.IndexFromPoint(e.Location);
            if (index >= 0 && index < lstTemplates.Items.Count)
            {
                var template = lstTemplates.Items[index] as CompanyTemplateManager.CompanyTemplate;
                if (template != null)
                {
                    var tooltipText = $"Company: {template.CompanyName}\nTemplate: {template.TemplateName}\nColors: {template.Colors?.Count ?? 0}";
                    if (!string.IsNullOrWhiteSpace(template.Description))
                    {
                        tooltipText += $"\nDescription: {template.Description}";
                    }
                    if (!string.IsNullOrWhiteSpace(template.UserName))
                    {
                        tooltipText += $"\nCreated by: {template.UserName}";
                    }
                    tooltipText += $"\nCreated: {template.CreatedDate:yyyy-MM-dd HH:mm}";
                    
                    toolTip.SetToolTip(lstTemplates, tooltipText);
                }
            }
            else
            {
                toolTip.SetToolTip(lstTemplates, "");
            }
        }

        private void LstTemplates_MouseLeave(object sender, EventArgs e)
        {
            toolTip.SetToolTip(lstTemplates, "");
        }

        private void ResetToNormalMode()
        {
            // Make fields read-only again
            txtCompanyName.ReadOnly = true;
            txtTemplateName.ReadOnly = true;
            txtUserName.ReadOnly = true;
            txtDescription.ReadOnly = true;
            
            // Reset Edit button to normal state
            btnEdit.Text = "Edit Template";
            btnEdit.BackColor = Color.FromArgb(255, 193, 7);
            btnEdit.ForeColor = Color.Black;
            
            // Clear template info
            ClearTemplateInfo();
        }

        private void FillRoundedRectangle(Graphics g, Brush brush, Rectangle rect, int radius)
        {
            using (var path = new GraphicsPath())
            {
                path.AddArc(rect.X, rect.Y, radius * 2, radius * 2, 180, 90);
                path.AddArc(rect.Right - radius * 2, rect.Y, radius * 2, radius * 2, 270, 90);
                path.AddArc(rect.Right - radius * 2, rect.Bottom - radius * 2, radius * 2, radius * 2, 0, 90);
                path.AddArc(rect.X, rect.Bottom - radius * 2, radius * 2, radius * 2, 90, 90);
                path.CloseFigure();
                g.FillPath(brush, path);
            }
        }
    }
}
