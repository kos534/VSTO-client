using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;

namespace my_addin
{
    /// <summary>
    /// Scroll panel with a strictly fixed content width; horizontal scroll disabled.
    /// </summary>
    public sealed class CustomFlowLayoutPanel : FlowLayoutPanel
    {
        public const int ContentWidth = 100; // visible content width only

        public CustomFlowLayoutPanel()
        {
            // Fixed width, flexible height
            MinimumSize = new Size(ContentWidth, 1);
            MaximumSize = new Size(ContentWidth, int.MaxValue);
            Size = new Size(ContentWidth, 560);

            AutoScroll = true;
            WrapContents = false;
            FlowDirection = FlowDirection.TopDown;
            Padding = new Padding(0);
            Margin = new Padding(0);
            HorizontalScroll.Enabled = false;
            HorizontalScroll.Visible = false;
            HorizontalScroll.Maximum = 0;
            HorizontalScroll.Value = 0;

            // Don�t let parent stretch us horizontally
            Anchor = AnchorStyles.Top | AnchorStyles.Left;
        }

        // Hard-clamp width
        protected override void SetBoundsCore(int x, int y, int width, int height, BoundsSpecified specified)
        {
            if ((specified & BoundsSpecified.Width) != 0)
                width = ContentWidth;

            base.SetBoundsCore(x, y, width, height, specified);
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            if (Width != ContentWidth)
                Width = ContentWidth;

            base.OnSizeChanged(e);
        }

        // Remove WS_HSCROLL to suppress horizontal scrollbar entirely
        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                const int WS_HSCROLL = 0x00100000;
                cp.Style &= ~WS_HSCROLL;
                return cp;
            }
        }

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);

            if (HorizontalScroll.Visible || HorizontalScroll.Enabled)
            {
                HorizontalScroll.Enabled = false;
                HorizontalScroll.Visible = false;
                HorizontalScroll.Maximum = 0;
                HorizontalScroll.Value = 0;
            }
        }
    }

    /// <summary>
    /// Color palette taskpane control; the pane width is fixed at 132 by the host.
    /// This control fills the pane. Inner column stays 120px wide.
    /// </summary>
    public sealed class ColorPaletteControl : UserControl
    {
        // One source of truth (inner column width + gutter)
        private const int ContentWidth = CustomFlowLayoutPanel.ContentWidth; // 120
        private const int Gutter = 12;                                 // left padding/gutter
        private const int OuterWidth = ContentWidth + Gutter;              // 132 (pane width)

        private CustomFlowLayoutPanel palettePanel;
        private Button btnEdit;
        private Core.ColorPaletteDefinition palette;

        public ColorPaletteControl()
        {
            // Let Office size us to the custom task pane � this avoids "invisible" content.
            Dock = DockStyle.Fill;

            // Visuals
            AutoScaleMode = AutoScaleMode.Font;
            BackColor = Color.White;

            BuildUi();

            // Load palette and populate
            palette = Core.ColorPaletteStorage.LoadOrDefault();
            BuildPaletteRows();

            // Re-layout when host changes height
            SizeChanged += (_, __) => LayoutControls();
        }

        private void BuildUi()
        {
            SuspendLayout();

            // Edit button (centered horizontally within fixed OUTER width)
            btnEdit = new Button
            {
                Text = "Edit",
                Size = new Size(60, 28),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Color.Black,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                TabStop = false
            };
            btnEdit.FlatAppearance.BorderSize = 1;
            btnEdit.FlatAppearance.BorderColor = Color.FromArgb(50, 100, 150);
            btnEdit.MouseEnter += (_, __) =>
            {
                btnEdit.BackColor = Color.FromArgb(90, 150, 200);
                btnEdit.FlatAppearance.BorderColor = Color.FromArgb(70, 130, 180);
            };
            btnEdit.MouseLeave += (_, __) =>
            {
                btnEdit.BackColor = Color.FromArgb(70, 130, 180);
                btnEdit.FlatAppearance.BorderColor = Color.FromArgb(50, 100, 150);
            };
            btnEdit.Click += (_, __) => EditPalette();
            Controls.Add(btnEdit);

            // Scrollable colors column (fixed content width, no H-scroll)
            palettePanel = new CustomFlowLayoutPanel
            {
                Location = new Point(6, 36), // 6px left gutter
                Size = new Size(ContentWidth, Math.Max(50, Height - 48)),
                AutoScroll = true,
                BackColor = Color.White
            };
            Controls.Add(palettePanel);

            ResumeLayout(false);

            // Ensure correct stacking order (just in case)
            btnEdit.BringToFront();
            palettePanel.BringToFront();

            LayoutControls();
        }

        private void LayoutControls()
        {
            const int padding = 5;
            btnEdit.SetBounds(10, padding, btnEdit.Width, btnEdit.Height);

            // Place the palette under the button, height fills the rest
            int top = btnEdit.Bottom + padding;
            int height = Math.Max(50, Height - top - padding);
            palettePanel.SetBounds(padding, top, ContentWidth, height);

            // Ensure topmost
            btnEdit.BringToFront();
            palettePanel.BringToFront();

            ResizeRowWidths();
        }

        private void BuildPaletteRows()
        {
            palettePanel.SuspendLayout();
            palettePanel.Controls.Clear();

            // First row: Clear Fill, Clear Outline, Clear Text
            var firstRow = NewRow();

            // "No Fill" circular swatch
            var noFill = new Panel
            {
                Width = 24,
                Height = 24,
                Location = new Point(0, 0),
                BackColor = Color.White,
                BorderStyle = BorderStyle.None,
                Cursor = Cursors.Hand
            };
            noFill.Paint += (s, e) =>
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                var rect = new Rectangle(1, 1, noFill.Width - 2, noFill.Height - 2);
                using (var brush = new SolidBrush(Color.White))
                    g.FillEllipse(brush, rect);
                using (var pen = new Pen(Color.Gray, 1))
                    g.DrawEllipse(pen, rect);
            };
            noFill.Click += (_, __) => ClearFill();
            firstRow.Controls.Add(noFill);

            // "No Outline" (X)
            var noOutline = new Label
            {
                Width = 24,
                Height = 24,
                Location = new Point(26, 0),
                Text = "X",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.Red,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                BackColor = Color.White
            };
            noOutline.Click += (_, __) => ClearOutline();
            firstRow.Controls.Add(noOutline);

            // "Clear Text" (theme default)
            var noText = new Button
            {
                Width = 24,
                Height = 24,
                Location = new Point(52, 0),
                Text = "A",
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = Color.Black,
                BackColor = Color.White,
                Cursor = Cursors.Hand
            };
            noText.FlatAppearance.BorderSize = 0;
            noText.Click += (_, __) => ClearTextColor();
            firstRow.Controls.Add(noText);

            palettePanel.Controls.Add(firstRow);

            // Divider
            var divider = new Panel
            {
                Width = ContentWidth,
                Height = 1,
                Margin = new Padding(0, 4, 0, 8),
                BackColor = Color.FromArgb(200, 200, 200)
            };
            palettePanel.Controls.Add(divider);

            // Color rows
            foreach (var hex in palette.Colors)
            {
                var color = Core.ColorPaletteDefinition.FromHex(hex);
                var row = NewRow();

                // Fill circle
                var swatch = new Panel
                {
                    Width = 24,
                    Height = 24,
                    Location = new Point(0, 0),
                    BackColor = Color.Transparent,
                    Cursor = Cursors.Hand,
                    Tag = color
                };
                swatch.Paint += (_, e) =>
                {
                    var g = e.Graphics;
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                    var rect = new Rectangle(2, 2, swatch.Width - 4, swatch.Height - 4);
                    using (var b = new SolidBrush((Color)swatch.Tag))
                        g.FillEllipse(b, rect);
                    using (var pen = new Pen(Color.Gray, 1))
                        g.DrawEllipse(pen, rect);
                };
                swatch.Click += (s, __) => ApplyFill((Color)((Panel)s).Tag);
                row.Controls.Add(swatch);

                // Border outline circle
                var btnBorder = new Button
                {
                    Width = 24,
                    Height = 24,
                    Location = new Point(30, 0),
                    FlatStyle = FlatStyle.Flat,
                    BackColor = Color.White,
                    Cursor = Cursors.Hand,
                    Tag = color
                };
                btnBorder.FlatAppearance.BorderSize = 0;
                btnBorder.Paint += (s, e) =>
                {
                    var g = e.Graphics;
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                    var rect = new Rectangle(3, 3, btnBorder.Width - 6, btnBorder.Height - 6);
                    using (var pen = new Pen((Color)btnBorder.Tag, 2))
                        g.DrawEllipse(pen, rect);
                };
                btnBorder.Click += (s, __) => ApplyBorder((Color)((Button)s).Tag);
                row.Controls.Add(btnBorder);

                // Text �A�
                var btnText = new Button
                {
                    Width = 24,
                    Height = 24,
                    Location = new Point(54, 0),
                    Text = "A",
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                    ForeColor = color,
                    BackColor = Color.White,
                    TextAlign = ContentAlignment.MiddleCenter,
                    Padding = new Padding(0),
                    Cursor = Cursors.Hand,
                    Tag = color
                };
                btnText.FlatAppearance.BorderSize = 0;
                btnText.Click += (s, __) => ApplyText((Color)((Button)s).Tag);
                row.Controls.Add(btnText);

                palettePanel.Controls.Add(row);
            }

            palettePanel.ResumeLayout(true);

            // Safety: ensure palette sits above background
            palettePanel.BringToFront();
        }

        private Panel NewRow()
        {
            return new Panel
            {
                Width = ContentWidth,
                Height = 24,
                Margin = new Padding(0, 2, 0, 2)
            };
        }

        private void ResizeRowWidths()
        {
            int w = ContentWidth;
            foreach (Control c in palettePanel.Controls)
            {
                if (c is Panel row)
                    row.Width = w;
            }
        }

        private void EditPalette()
        {
            using (var dlg = new ColorPaletteEditorDialog(palette))
            {
                if (dlg.ShowDialog(FindForm()) == DialogResult.OK)
                {
                    Core.ColorPaletteStorage.Save(dlg.Palette);
                    palette = dlg.Palette;
                    BuildPaletteRows();
                }
            }
        }

        private void ApplyBorder(Color color)
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null || sel.Type != PowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0) return;

                foreach (PowerPoint.Shape s in sel.ShapeRange)
                {
                    s.Line.Visible = Office.MsoTriState.msoTrue;
                    s.Line.ForeColor.RGB = ColorTranslator.ToOle(color);
                    if (s.Line.Weight < 1) s.Line.Weight = 1;
                }
            }
            catch { /* non-fatal UI errors */ }
        }

        private void ApplyFill(Color color)
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null || sel.Type != PowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0) return;

                foreach (PowerPoint.Shape s in sel.ShapeRange)
                {
                    s.Fill.Visible = Office.MsoTriState.msoTrue;
                    s.Fill.ForeColor.RGB = ColorTranslator.ToOle(color);
                }
            }
            catch { }
        }

        private void ApplyText(Color color)
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null) return;

                if (sel.Type == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    sel.TextRange.Font.Color.RGB = ColorTranslator.ToOle(color);
                }
                else if (sel.Type == PowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange != null && sel.ShapeRange.Count > 0)
                {
                    foreach (PowerPoint.Shape s in sel.ShapeRange)
                    {
                        if (s.HasTextFrame == Office.MsoTriState.msoTrue)
                        {
                            var tr = s.TextFrame.TextRange;
                            tr.Font.Color.RGB = ColorTranslator.ToOle(color);
                        }
                    }
                }
            }
            catch { }
        }

        private void ClearTextColor()
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null) return;

                if (sel.Type == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    try { sel.TextRange.Font.Color.ObjectThemeColor = Office.MsoThemeColorIndex.msoThemeColorDark1; }
                    catch { sel.TextRange.Font.Color.RGB = ColorTranslator.ToOle(Color.Black); }
                }
                else if (sel.Type == PowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange != null && sel.ShapeRange.Count > 0)
                {
                    foreach (PowerPoint.Shape s in sel.ShapeRange)
                    {
                        if (s.HasTextFrame == Office.MsoTriState.msoTrue)
                        {
                            var tr = s.TextFrame.TextRange;
                            try { tr.Font.Color.ObjectThemeColor = Office.MsoThemeColorIndex.msoThemeColorDark1; }
                            catch { tr.Font.Color.RGB = ColorTranslator.ToOle(Color.Black); }
                        }
                    }
                }
            }
            catch { }
        }

        private void ClearFill()
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null || sel.Type != PowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0) return;

                foreach (PowerPoint.Shape s in sel.ShapeRange)
                    s.Fill.Visible = Office.MsoTriState.msoFalse;
            }
            catch { }
        }

        private void ClearOutline()
        {
            try
            {
                var app = Globals.ThisAddIn.Application;
                var sel = app?.ActiveWindow?.Selection;
                if (sel == null || sel.Type != PowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0) return;

                foreach (PowerPoint.Shape s in sel.ShapeRange)
                    s.Line.Visible = Office.MsoTriState.msoFalse;
            }
            catch { }
        }
    }
}
