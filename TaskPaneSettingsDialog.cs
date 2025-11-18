using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using my_addin.Core;
using my_addin.Models;

namespace my_addin
{
    /// <summary>
    /// Settings dialog for customizing TaskPane appearance and functionality
    /// </summary>
    public partial class TaskPaneSettingsDialog : Form
    {
        private Panel leftNavigationPanel;
        private Panel rightContentPanel;
        private Panel buttonPanel;
        private Button btnSave;
        private Button btnApply;
        private Button btnCancel;
        private Button btnResetDefaults;

        // Navigation buttons
        private Button btnNavSections;
        private Button btnNavAppearance;
        private Button btnNavAbout;

        // Content panels
        private Panel pnlSectionsContent;
        private Panel pnlAppearanceContent;
        private Panel pnlAboutContent;

        // Settings being edited
        private TaskPaneSettings _settings;
        private string _currentView = "Sections";

        // Section checkboxes
        private CheckBox chkPresentation;
        private CheckBox chkWizards;
        private CheckBox chkSmartElements;
        private CheckBox chkPosition;
        private CheckBox chkSize;
        private CheckBox chkShape;
        private CheckBox chkColor;
        private CheckBox chkText;
        private CheckBox chkNavigation;
        private CheckBox chkExpertTools;

        // Sub-button checkboxes organized by section
        private Dictionary<string, Dictionary<string, CheckBox>> subButtonCheckboxes;

        // Expand/collapse buttons for sections
        private Dictionary<string, Button> expandButtons;
        private Dictionary<string, Panel> subButtonPanels;
        
        // Animation timer for smooth expand/collapse
        private Dictionary<string, Timer> animationTimers;
        private Dictionary<string, bool> isExpanding;

        // Appearance controls
        private RadioButton rbSmallButtons;
        private RadioButton rbMediumButtons;
        private RadioButton rbLargeButtons;

        public TaskPaneSettingsDialog()
        {
            // Load current settings
            _settings = TaskPaneSettingsManager.Load();

            // Initialize dictionaries for sub-button controls
            subButtonCheckboxes = new Dictionary<string, Dictionary<string, CheckBox>>();
            expandButtons = new Dictionary<string, Button>();
            subButtonPanels = new Dictionary<string, Panel>();
            animationTimers = new Dictionary<string, Timer>();
            isExpanding = new Dictionary<string, bool>();

            InitializeComponent();
            InitializeNavigation();
            
            // Defer content initialization until form is loaded and has proper size
            this.Load += (s, e) =>
            {
                InitializeContent();
                LoadSettings();
                ShowView("Sections");
            };
        }

        private void InitializeComponent()
        {
            this.Text = "TaskPane Settings";
            this.Size = new Size(800, 600);
            this.MinimumSize = new Size(700, 500);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.MaximizeBox = true;
            this.MinimizeBox = true;
            this.BackColor = Color.FromArgb(240, 240, 240);
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

            // Button panel at bottom (add first so it gets bottom space)
            buttonPanel = new Panel
            {
                Height = 70,
                Dock = DockStyle.Bottom,
                BackColor = Color.FromArgb(240, 240, 240),
                Padding = new Padding(20, 15, 20, 15)
            };
            this.Controls.Add(buttonPanel);

            // Left navigation panel (sidebar) (add second so it gets left space)
            leftNavigationPanel = new Panel
            {
                Width = 200,
                Dock = DockStyle.Left,
                BackColor = Color.FromArgb(45, 45, 48),
                Padding = new Padding(0, 20, 0, 0)
            };
            this.Controls.Add(leftNavigationPanel);

            // Right content panel (add last so it fills remaining space)
            rightContentPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(230, 30, 30, 80)
            };
            this.Controls.Add(rightContentPanel);

            // Save button
            btnSave = new Button
            {
                Text = "Save",
                Size = new Size(80, 32),
                Location = new Point(this.ClientSize.Width - 480, 17),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            btnSave.FlatAppearance.BorderSize = 1;
            btnSave.FlatAppearance.BorderColor = Color.Gray;
            btnSave.Click += BtnSave_Click;
            buttonPanel.Controls.Add(btnSave);

            // Apply button
            btnApply = new Button
            {
                Text = "Apply",
                Size = new Size(80, 32),
                Location = new Point(this.ClientSize.Width - 390, 17),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            btnApply.FlatAppearance.BorderSize = 1;
            btnApply.FlatAppearance.BorderColor = Color.Gray;
            btnApply.Click += BtnApply_Click;
            buttonPanel.Controls.Add(btnApply);

            // Cancel button
            btnCancel = new Button
            {
                Text = "Cancel",
                Size = new Size(80, 32),
                Location = new Point(this.ClientSize.Width - 300, 17),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            btnCancel.FlatAppearance.BorderSize = 1;
            btnCancel.FlatAppearance.BorderColor = Color.Gray;
            btnCancel.Click += BtnCancel_Click;
            buttonPanel.Controls.Add(btnCancel);

            // Reset defaults button
            btnResetDefaults = new Button
            {
                Text = "Reset to Defaults",
                Size = new Size(130, 32),
                Location = new Point(20, 17),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            btnResetDefaults.FlatAppearance.BorderSize = 1;
            btnResetDefaults.FlatAppearance.BorderColor = Color.Gray;
            btnResetDefaults.Click += BtnResetDefaults_Click;
            buttonPanel.Controls.Add(btnResetDefaults);

            this.AcceptButton = btnSave;
            this.CancelButton = btnCancel;
        }

        private void InitializeNavigation()
        {
            int yPosition = 10;

            // Sections button
            btnNavSections = CreateNavigationButton("Sections", "", yPosition);
            btnNavSections.Click += (s, e) => ShowView("Sections");
            leftNavigationPanel.Controls.Add(btnNavSections);
            yPosition += 50;

            // Appearance button
            btnNavAppearance = CreateNavigationButton("Appearance", "", yPosition);
            btnNavAppearance.Click += (s, e) => ShowView("Appearance");
            leftNavigationPanel.Controls.Add(btnNavAppearance);
            yPosition += 50;

            // About button
            btnNavAbout = CreateNavigationButton("About", "", yPosition);
            btnNavAbout.Click += (s, e) => ShowView("About");
            leftNavigationPanel.Controls.Add(btnNavAbout);
        }

        private Button CreateNavigationButton(string text, string icon, int yPosition)
        {
            var btn = new Button
            {
                Text = $"  {icon}  {text}",
                Size = new Size(200, 45),
                Location = new Point(0, yPosition),
                BackColor = Color.Transparent,
                ForeColor = Color.FromArgb(220, 220, 220),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10F, FontStyle.Regular),
                TextAlign = ContentAlignment.MiddleLeft,
                Cursor = Cursors.Hand,
                Tag = text
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(60, 60, 62);

            return btn;
        }

        private void InitializeContent()
        {
            // Get the actual width available for content (form width - left panel - padding)
            int contentWidth = this.ClientSize.Width - leftNavigationPanel.Width - 60; // 60 for padding
            
            System.Diagnostics.Debug.WriteLine($"Initializing content with width: {contentWidth}");
            
            // Initialize Sections content
            pnlSectionsContent = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.White,
                Width = contentWidth
            };
            InitializeSectionsContent(pnlSectionsContent, contentWidth);

            // Initialize Appearance content
            pnlAppearanceContent = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.White,
                Width = contentWidth
            };
            InitializeAppearanceContent(pnlAppearanceContent, contentWidth);

            // Initialize About content
            pnlAboutContent = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.White,
                Width = contentWidth
            };
            InitializeAboutContent(pnlAboutContent, contentWidth);
        }

        private void InitializeSectionsContent(Panel panel, int availableWidth)
        {
            var title = new Label
            {
                Text = "Section Visibility",
                Location = new Point(0, 0),
                Size = new Size(availableWidth, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.Black
            };
            panel.Controls.Add(title);

            var subtitle = new Label
            {
                Text = "Select which sections and buttons to display in the TaskPane",
                Location = new Point(0, 35),
                Size = new Size(availableWidth, 20),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.Gray
            };
            panel.Controls.Add(subtitle);

            // Create a FlowLayoutPanel to automatically handle section positioning
            var sectionsFlowPanel = new FlowLayoutPanel
            {
                Location = new Point(0, 65),
                Size = new Size(availableWidth, 2000),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.White
            };
            panel.Controls.Add(sectionsFlowPanel);

            // Create hierarchical checkboxes for each section with sub-buttons
            CreateExpandableSection("Presentation", "File operations", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnNew", "New" },
                    { "btnOpen", "Open" },
                    { "btnSave", "Save" },
                    { "btnSaveAs", "Save As" },
                    { "btnPrint", "Print" }
                }, out chkPresentation);

            CreateExpandableSection("Wizards", "Smart wizards for content creation", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnAgenda", "Agenda" },
                    { "btnMaster", "Master" },
                    { "btnElement", "Element" },
                    { "btnText", "Text Wizard" },
                    { "btnFormat", "Format" },
                    { "btnMap", "Map" }
                }, out chkWizards);

            CreateExpandableSection("SmartElements", "Diagrams, Tables, and more", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnChart", "Chart" },
                    { "btnDiagram", "Diagram" },
                    { "btnTable", "Table" },
                    { "btnMatrixTable", "Matrix Table" },
                    { "btnStickyNote", "Sticky Note" },
                    { "btnCitation", "Citation" },
                    { "btnStandardObjects", "Standard Objects" }
                }, out chkSmartElements);

            CreateExpandableSection("Position", "Alignment and positioning tools", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnAlignLeft", "Align Left" },
                    { "btnAlignCenter", "Align Center" },
                    { "btnAlignRight", "Align Right" },
                    { "btnAlignTop", "Align Top" },
                    { "btnAlignBottom", "Align Bottom" },
                    { "btnAlignMiddle", "Align Middle" },
                    { "btnDockLeft", "Dock Left" },
                    { "btnDockRight", "Dock Right" },
                    { "btnDockTop", "Dock Top" },
                    { "btnDockBottom", "Dock Bottom" },
                    { "btnDistribute", "Distribute" },
                    { "btnDistributeHorizontal", "Distribute Horizontal" },
                    { "btnDistributeVertical", "Distribute Vertical" },
                    { "btnMatchBoth", "Match Both" },
                    { "btnMatchHeight", "Match Height" },
                    { "btnMatchWidth", "Match Width" },
                    { "btnMakeVertical", "Make Vertical" },
                    { "btnMakeHorizontal", "Make Horizontal" },
                    { "btnSwapLocations", "Swap Locations" },
                    { "btnGoldenCanon", "Golden Canon" },
                    { "btnAlignMatrix", "Align Matrix" },
                    { "btnSliceShape", "Slice Shape" },
                    { "btnDuplicateRight", "Duplicate Right" },
                    { "btnCenterTopLeft", "Center Top Left" },
                    { "btnSavePosition", "Save Position" },
                    { "btnApplyPosition", "Apply Position" },
                    { "btnRemoveMarginObjects", "Remove Margin Objects" }
                }, out chkPosition);

            CreateExpandableSection("Size", "Width, height, and size controls", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "cmbSlideSize", "Slide Size Combo" },
                    { "nudWidth", "Width Control" },
                    { "nudHeight", "Height Control" },
                    { "btnApplySize", "Apply Size" }
                }, out chkSize);

            CreateExpandableSection("Shape", "Shape-specific tools", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnAlignProcessChain", "Align Process Chain" },
                    { "btnAlignAngles", "Align Angles" },
                    { "btnAlignToProcessArrow", "Align To Process Arrow" },
                    { "btnAdjustPentagonHeader", "Adjust Pentagon Header" },
                    { "btnAlignBlockArrows", "Align Block Arrows" },
                    { "btnAlignRoundedRectangleRadius", "Align Rounded Rectangle Radius" }
                }, out chkShape);

            CreateExpandableSection("Color", "Fill, text, and outline colors", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnFillColor", "Fill Color" },
                    { "btnTextColor", "Text Color" },
                    { "btnOutlineColor", "Outline Color" }
                }, out chkColor);

            CreateExpandableSection("Text", "Text formatting options", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnBold", "Bold" },
                    { "btnItalic", "Italic" },
                    { "btnUnderline", "Underline" },
                    { "btnBullets", "Bullets" },
                    { "btnWrapText", "Wrap Text" }
                }, out chkText);

            CreateExpandableSection("Navigation", "Zoom and view controls", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnZoomIn", "Zoom In" },
                    { "btnZoomOut", "Zoom Out" },
                    { "btnFitToWindow", "Fit To Window" }
                }, out chkNavigation);

            CreateExpandableSection("ExpertTools", "Advanced features", sectionsFlowPanel, availableWidth,
                new Dictionary<string, string>
                {
                    { "btnFreeWebinar", "Free Webinar" }
                }, out chkExpertTools);
        }

        /// <summary>
        /// Creates an expandable section with main checkbox and sub-button checkboxes
        /// </summary>
        private void CreateExpandableSection(string sectionName, string description, 
            FlowLayoutPanel parentPanel, int availableWidth, Dictionary<string, string> subButtons, out CheckBox mainCheckbox)
        {
            // Main container that holds both the section header and sub-panel
            var mainContainer = new Panel
            {
                Width = availableWidth - 40,
                Height = 45,
                Margin = new Padding(10, 2, 10, 2),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AutoSize = false
            };

            // Expand/collapse button
            var expandButton = new Button
            {
                Text = "+",
                Location = new Point(5, 8),
                Size = new Size(25, 25),
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Tag = sectionName,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            expandButton.FlatAppearance.BorderSize = 1;
            expandButton.FlatAppearance.BorderColor = Color.Gray;
            
            mainContainer.Controls.Add(expandButton);
            expandButtons[sectionName] = expandButton;

            // Main section checkbox
            var sectionCheckbox = new CheckBox
            {
                Text = sectionName,
                Location = new Point(35, 12),
                Size = new Size(availableWidth - 80, 20),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Checked = true,
                Tag = sectionName
            };
            mainContainer.Controls.Add(sectionCheckbox);
            mainCheckbox = sectionCheckbox;

            // Sub-buttons panel (initially collapsed)
            var subPanel = new Panel
            {
                Location = new Point(0, 47),
                Size = new Size(availableWidth - 40, 0),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                BackColor = Color.White,
                BorderStyle = BorderStyle.None,
                Visible = false,
                AutoSize = false
            };
            
            mainContainer.Controls.Add(subPanel);
            subButtonPanels[sectionName] = subPanel;

            // Create checkboxes for sub-buttons
            var subCheckboxes = new Dictionary<string, CheckBox>();
            int subY = 5;
            
            foreach (var kvp in subButtons)
            {
                var subCheckbox = new CheckBox
                {
                    Text = kvp.Value,
                    Location = new Point(35, subY),
                    Size = new Size(availableWidth - 80, 20),
                    Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                    Font = new Font("Segoe UI", 9F),
                    Checked = true,
                    Tag = kvp.Key
                };
                
                subPanel.Controls.Add(subCheckbox);
                subCheckboxes[kvp.Key] = subCheckbox;
                
                subY += 22;
            }
            subButtonCheckboxes[sectionName] = subCheckboxes;

            // Set the actual height of sub panel based on content
            int actualSubPanelHeight = subY + 5;
            subPanel.Tag = actualSubPanelHeight; // Store the expanded height

            // Expand/collapse functionality with smooth animation
            expandButton.Click += (s, e) =>
            {
                bool currentlyExpanded = subPanel.Visible;
                ToggleSection(sectionName, !currentlyExpanded, mainContainer);
            };

            // Main checkbox change: enable/disable all sub-buttons
            sectionCheckbox.CheckedChanged += (s, e) =>
            {
                foreach (var subChk in subCheckboxes.Values)
                {
                    subChk.Enabled = sectionCheckbox.Checked;
                    if (!sectionCheckbox.Checked)
                    {
                        subChk.Checked = false;
                    }
                }
            };

            // Add the main container to the parent FlowLayoutPanel
            parentPanel.Controls.Add(mainContainer);
        }

        /// <summary>
        /// Toggles section expansion with smooth animation and repositions container
        /// </summary>
        private void ToggleSection(string sectionName, bool expand, Panel mainContainer)
        {
            if (!subButtonPanels.ContainsKey(sectionName) || !expandButtons.ContainsKey(sectionName))
                return;

            var subPanel = subButtonPanels[sectionName];
            var expandButton = expandButtons[sectionName];
            var targetHeight = (int)subPanel.Tag;

            // Cancel any existing animation
            if (animationTimers.ContainsKey(sectionName) && animationTimers[sectionName] != null)
            {
                animationTimers[sectionName].Stop();
                animationTimers[sectionName].Dispose();
            }

            isExpanding[sectionName] = expand;

            if (expand)
            {
                subPanel.Visible = true;
                subPanel.Height = 0;
                expandButton.Text = "-";
                
                // Animate expansion
                var timer = new Timer { Interval = 10 };
                var step = Math.Max(targetHeight / 15, 5);
                var initialHeight = mainContainer.Height;
                
                timer.Tick += (s, e) =>
                {
                    if (subPanel.Height < targetHeight)
                    {
                        int newSubPanelHeight = Math.Min(subPanel.Height + step, targetHeight);
                        subPanel.Height = newSubPanelHeight;
                        // Expand the main container to accommodate the sub-panel
                        mainContainer.Height = 47 + newSubPanelHeight;
                    }
                    else
                    {
                        subPanel.Height = targetHeight;
                        mainContainer.Height = 47 + targetHeight;
                        timer.Stop();
                        timer.Dispose();
                    }
                };
                
                animationTimers[sectionName] = timer;
                timer.Start();
            }
            else
            {
                expandButton.Text = "+";
                
                // Animate collapse
                var timer = new Timer { Interval = 10 };
                var step = Math.Max(targetHeight / 15, 5);
                
                timer.Tick += (s, e) =>
                {
                    if (subPanel.Height > 0)
                    {
                        int newSubPanelHeight = Math.Max(subPanel.Height - step, 0);
                        subPanel.Height = newSubPanelHeight;
                        // Shrink the main container as the sub-panel collapses
                        mainContainer.Height = 47 + newSubPanelHeight;
                    }
                    else
                    {
                        subPanel.Height = 0;
                        subPanel.Visible = false;
                        mainContainer.Height = 47;
                        timer.Stop();
                        timer.Dispose();
                    }
                };
                
                animationTimers[sectionName] = timer;
                timer.Start();
            }
        }

        private void InitializeAppearanceContent(Panel panel, int availableWidth)
        {
            var title = new Label
            {
                Text = "Appearance Settings",
                Location = new Point(0, 0),
                Size = new Size(availableWidth, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.Black
            };
            panel.Controls.Add(title);

            var subtitle = new Label
            {
                Text = "Customize the visual appearance and size of TaskPane elements",
                Location = new Point(0, 35),
                Size = new Size(availableWidth, 20),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.Gray
            };
            panel.Controls.Add(subtitle);

            // Button size section
            var btnSizeLabel = new Label
            {
                Text = "Button Size:",
                Location = new Point(10, 70),
                Size = new Size(200, 20),
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
            };
            panel.Controls.Add(btnSizeLabel);

            var groupBox = new GroupBox
            {
                Location = new Point(10, 95),
                Size = new Size(availableWidth - 20, 90),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Text = ""
            };
            panel.Controls.Add(groupBox);

            rbSmallButtons = new RadioButton
            {
                Text = "Small",
                Location = new Point(15, 20),
                Size = new Size(300, 20),
                Font = new Font("Segoe UI", 9F)
            };
            groupBox.Controls.Add(rbSmallButtons);

            rbMediumButtons = new RadioButton
            {
                Text = "Medium - Recommended",
                Location = new Point(15, 45),
                Size = new Size(300, 20),
                Font = new Font("Segoe UI", 9F),
                Checked = true
            };
            groupBox.Controls.Add(rbMediumButtons);

            rbLargeButtons = new RadioButton
            {
                Text = "Large",
                Location = new Point(15, 70),
                Size = new Size(300, 20),
                Font = new Font("Segoe UI", 9F)
            };
            groupBox.Controls.Add(rbLargeButtons);

            // Note about restart
            var noteLabel = new Label
            {
                Text = "Note: Some changes may require restarting PowerPoint.",
                Location = new Point(10, 200),
                Size = new Size(availableWidth - 20, 20),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic),
                ForeColor = Color.Gray
            };
            panel.Controls.Add(noteLabel);
        }

        private void InitializeAboutContent(Panel panel, int availableWidth)
        {
            var title = new Label
            {
                Text = "About TaskPane Settings",
                Location = new Point(0, 0),
                Size = new Size(availableWidth, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                ForeColor = Color.Black
            };
            panel.Controls.Add(title);

            var description = new Label
            {
                Text = @"This settings dialog allows you to customize the Expresto TaskPane to suit your workflow.

• Section Visibility: Show or hide entire sections to reduce clutter and focus on the tools you use most.

• Appearance: Adjust button sizes and other visual elements for better usability.

• Settings are saved automatically and persist across PowerPoint sessions.

• Use 'Reset to Defaults' to restore all settings to their original state.",
                Location = new Point(10, 60),
                Size = new Size(availableWidth - 20, 200),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 10F),
                ForeColor = Color.FromArgb(70, 70, 70),
                AutoSize = false
            };
            panel.Controls.Add(description);

            var versionLabel = new Label
            {
                Text = "Expresto PowerPoint Add-in\nVersion 1.0",
                Location = new Point(10, 280),
                Size = new Size(300, 50),
                Font = new Font("Segoe UI", 9F, FontStyle.Italic),
                ForeColor = Color.FromArgb(120, 120, 120)
            };
            panel.Controls.Add(versionLabel);
        }

        private void ShowView(string viewName)
        {
            _currentView = viewName;

            // Clear current content
            rightContentPanel.Controls.Clear();

            // Update navigation button colors
            UpdateNavigationButtonColors();

            // Show appropriate content
            switch (viewName)
            {
                case "Sections":
                    rightContentPanel.Controls.Add(pnlSectionsContent);
                    break;
                case "Appearance":
                    rightContentPanel.Controls.Add(pnlAppearanceContent);
                    break;
                case "About":
                    rightContentPanel.Controls.Add(pnlAboutContent);
                    break;
            }
        }

        private void UpdateNavigationButtonColors()
        {
            // Reset all buttons
            foreach (Control ctrl in leftNavigationPanel.Controls)
            {
                if (ctrl is Button btn)
                {
                    if (btn.Tag?.ToString() == _currentView)
                    {
                        btn.BackColor = Color.FromArgb(0, 120, 215);
                        btn.ForeColor = Color.White;
                        btn.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
                    }
                    else
                    {
                        btn.BackColor = Color.Transparent;
                        btn.ForeColor = Color.FromArgb(220, 220, 220);
                        btn.Font = new Font("Segoe UI", 10F, FontStyle.Regular);
                    }
                }
            }
        }

        private void LoadSettings()
        {
            // Load section visibility
            chkPresentation.Checked = _settings.PresentationVisible;
            chkWizards.Checked = _settings.WizardsVisible;
            chkSmartElements.Checked = _settings.SmartElementsVisible;
            chkPosition.Checked = _settings.PositionVisible;
            chkSize.Checked = _settings.SizeVisible;
            chkShape.Checked = _settings.ShapeVisible;
            chkColor.Checked = _settings.ColorVisible;
            chkText.Checked = _settings.TextVisible;
            chkNavigation.Checked = _settings.NavigationVisible;
            chkExpertTools.Checked = _settings.ExpertToolsVisible;

            // Load sub-button visibility for each section
            LoadSubButtonSettings("Presentation", _settings.PresentationButtons);
            LoadSubButtonSettings("Wizards", _settings.WizardsButtons);
            LoadSubButtonSettings("SmartElements", _settings.SmartElementsButtons);
            LoadSubButtonSettings("Position", _settings.PositionButtons);
            LoadSubButtonSettings("Size", _settings.SizeButtons);
            LoadSubButtonSettings("Shape", _settings.ShapeButtons);
            LoadSubButtonSettings("Color", _settings.ColorButtons);
            LoadSubButtonSettings("Text", _settings.TextButtons);
            LoadSubButtonSettings("Navigation", _settings.NavigationButtons);
            LoadSubButtonSettings("ExpertTools", _settings.ExpertToolsButtons);

            // Load button size
            switch (_settings.ButtonSize)
            {
                case ButtonSizeOption.Small:
                    rbSmallButtons.Checked = true;
                    break;
                case ButtonSizeOption.Medium:
                    rbMediumButtons.Checked = true;
                    break;
                case ButtonSizeOption.Large:
                    rbLargeButtons.Checked = true;
                    break;
            }
        }

        private void LoadSubButtonSettings(string sectionName, Dictionary<string, bool> buttonSettings)
        {
            if (!subButtonCheckboxes.ContainsKey(sectionName) || buttonSettings == null)
                return;

            var checkboxes = subButtonCheckboxes[sectionName];
            foreach (var kvp in buttonSettings)
            {
                if (checkboxes.ContainsKey(kvp.Key))
                {
                    checkboxes[kvp.Key].Checked = kvp.Value;
                }
            }
        }

        private void SaveSettings()
        {
            // Save section visibility
            _settings.PresentationVisible = chkPresentation.Checked;
            _settings.WizardsVisible = chkWizards.Checked;
            _settings.SmartElementsVisible = chkSmartElements.Checked;
            _settings.PositionVisible = chkPosition.Checked;
            _settings.SizeVisible = chkSize.Checked;
            _settings.ShapeVisible = chkShape.Checked;
            _settings.ColorVisible = chkColor.Checked;
            _settings.TextVisible = chkText.Checked;
            _settings.NavigationVisible = chkNavigation.Checked;
            _settings.ExpertToolsVisible = chkExpertTools.Checked;

            // Save sub-button visibility for each section
            SaveSubButtonSettings("Presentation", _settings.PresentationButtons);
            SaveSubButtonSettings("Wizards", _settings.WizardsButtons);
            SaveSubButtonSettings("SmartElements", _settings.SmartElementsButtons);
            SaveSubButtonSettings("Position", _settings.PositionButtons);
            SaveSubButtonSettings("Size", _settings.SizeButtons);
            SaveSubButtonSettings("Shape", _settings.ShapeButtons);
            SaveSubButtonSettings("Color", _settings.ColorButtons);
            SaveSubButtonSettings("Text", _settings.TextButtons);
            SaveSubButtonSettings("Navigation", _settings.NavigationButtons);
            SaveSubButtonSettings("ExpertTools", _settings.ExpertToolsButtons);

            // Save button size
            if (rbSmallButtons.Checked)
                _settings.ButtonSize = ButtonSizeOption.Small;
            else if (rbMediumButtons.Checked)
                _settings.ButtonSize = ButtonSizeOption.Medium;
            else if (rbLargeButtons.Checked)
                _settings.ButtonSize = ButtonSizeOption.Large;

            // Persist to disk
            TaskPaneSettingsManager.Save(_settings);
        }

        private void SaveSubButtonSettings(string sectionName, Dictionary<string, bool> buttonSettings)
        {
            if (!subButtonCheckboxes.ContainsKey(sectionName) || buttonSettings == null)
                return;

            var checkboxes = subButtonCheckboxes[sectionName];
            foreach (var kvp in checkboxes)
            {
                if (buttonSettings.ContainsKey(kvp.Key))
                {
                    buttonSettings[kvp.Key] = kvp.Value.Checked;
                }
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            try
            {
                SaveSettings();
                
                // Apply settings immediately to the TaskPane
                ApplySettingsToTaskPane();
                
                this.DialogResult = DialogResult.OK;
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Error saving settings: {ex.Message}",
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        private void BtnApply_Click(object sender, EventArgs e)
        {
            try
            {
                SaveSettings();
                
                // Apply settings immediately to the TaskPane
                ApplySettingsToTaskPane();
                
                // Show feedback but don't close the dialog
                MessageBox.Show(
                    "Settings applied successfully!",
                    "Settings Applied",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Error applying settings: {ex.Message}",
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        /// <summary>
        /// Applies the saved settings immediately to the TaskPane without restart
        /// </summary>
        private void ApplySettingsToTaskPane()
        {
            try
            {
                // Get the TaskPane instance from Ribbon
                var taskPaneInstance = Ribbon.TaskPaneInstance;
                
                if (taskPaneInstance != null && !taskPaneInstance.IsDisposed)
                {
                    // Get the TaskPaneControl
                    var taskPaneControl = taskPaneInstance.TaskPaneControl;
                    
                    if (taskPaneControl != null)
                    {
                        // Refresh the settings
                        taskPaneControl.RefreshSettings();
                        System.Diagnostics.Debug.WriteLine("TaskPane settings applied immediately");
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine("TaskPaneControl not found");
                    }
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine("TaskPane not visible or not initialized");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error applying settings to TaskPane: {ex.Message}");
                // Don't throw - settings are still saved, just not applied immediately
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }

        private void BtnResetDefaults_Click(object sender, EventArgs e)
        {
            var result = MessageBox.Show(
                "Are you sure you want to reset all settings to their default values?",
                "Reset to Defaults",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                _settings = TaskPaneSettings.CreateDefault();
                LoadSettings();
                SaveSettings();
                ApplySettingsToTaskPane();
            }
        }
    }
}

