using System;
using System.Collections.Generic;

namespace my_addin.Models
{
    /// <summary>
    /// Settings model for TaskPane customization
    /// </summary>
    [Serializable]
    public class TaskPaneSettings
    {
        public TaskPaneSettings()
        {
            // Default all sections to visible
            PresentationVisible = true;
            WizardsVisible = true;
            SmartElementsVisible = true;
            PositionVisible = true;
            SizeVisible = true;
            ShapeVisible = true;
            ColorVisible = true;
            TextVisible = true;
            NavigationVisible = true;
            ExpertToolsVisible = true;

            // Default button size
            ButtonSize = ButtonSizeOption.Medium;

            // Default icon size
            IconSize = 32;

            // Initialize sub-button visibility dictionaries with defaults
            InitializeSubButtonVisibility();
        }

        // Section visibility settings
        public bool PresentationVisible { get; set; }
        public bool WizardsVisible { get; set; }
        public bool SmartElementsVisible { get; set; }
        public bool PositionVisible { get; set; }
        public bool SizeVisible { get; set; }
        public bool ShapeVisible { get; set; }
        public bool ColorVisible { get; set; }
        public bool TextVisible { get; set; }
        public bool NavigationVisible { get; set; }
        public bool ExpertToolsVisible { get; set; }

        // Sub-button visibility settings - using dictionaries for flexibility
        public Dictionary<string, bool> PresentationButtons { get; set; }
        public Dictionary<string, bool> WizardsButtons { get; set; }
        public Dictionary<string, bool> SmartElementsButtons { get; set; }
        public Dictionary<string, bool> PositionButtons { get; set; }
        public Dictionary<string, bool> SizeButtons { get; set; }
        public Dictionary<string, bool> ShapeButtons { get; set; }
        public Dictionary<string, bool> ColorButtons { get; set; }
        public Dictionary<string, bool> TextButtons { get; set; }
        public Dictionary<string, bool> NavigationButtons { get; set; }
        public Dictionary<string, bool> ExpertToolsButtons { get; set; }

        // Display settings
        public ButtonSizeOption ButtonSize { get; set; }
        public int IconSize { get; set; }

        /// <summary>
        /// Initialize all sub-button visibility settings with default values
        /// </summary>
        private void InitializeSubButtonVisibility()
        {
            // Presentation buttons
            PresentationButtons = new Dictionary<string, bool>
            {
                { "btnNew", true },
                { "btnOpen", true },
                { "btnSave", true },
                { "btnSaveAs", true },
                { "btnPrint", true }
            };

            // Wizards buttons
            WizardsButtons = new Dictionary<string, bool>
            {
                { "btnAgenda", true },
                { "btnMaster", true },
                { "btnElement", true },
                { "btnText", true },
                { "btnFormat", true },
                { "btnMap", true }
            };

            // Smart Elements buttons
            SmartElementsButtons = new Dictionary<string, bool>
            {
                { "btnChart", true },
                { "btnDiagram", true },
                { "btnTable", true },
                { "btnMatrixTable", true },
                { "btnStickyNote", true },
                { "btnCitation", true },
                { "btnStandardObjects", true }
            };

            // Position buttons
            PositionButtons = new Dictionary<string, bool>
            {
                { "btnAlignLeft", true },
                { "btnAlignCenter", true },
                { "btnAlignRight", true },
                { "btnAlignTop", true },
                { "btnAlignBottom", true },
                { "btnAlignMiddle", true },
                { "btnDockLeft", true },
                { "btnDockRight", true },
                { "btnDockTop", true },
                { "btnDockBottom", true },
                { "btnDistribute", true },
                { "btnDistributeHorizontal", true },
                { "btnDistributeVertical", true },
                { "btnMatchBoth", true },
                { "btnMatchHeight", true },
                { "btnMatchWidth", true },
                { "btnMakeVertical", true },
                { "btnMakeHorizontal", true },
                { "btnSwapLocations", true },
                { "btnGoldenCanon", true },
                { "btnAlignMatrix", true },
                { "btnSliceShape", true },
                { "btnDuplicateRight", true },
                { "btnCenterTopLeft", true },
                { "btnSavePosition", true },
                { "btnApplyPosition", true },
                { "btnRemoveMarginObjects", true }
            };

            // Size buttons
            SizeButtons = new Dictionary<string, bool>
            {
                { "cmbSlideSize", true },
                { "nudWidth", true },
                { "nudHeight", true },
                { "btnApplySize", true }
            };

            // Shape buttons
            ShapeButtons = new Dictionary<string, bool>
            {
                { "btnAlignProcessChain", true },
                { "btnAlignAngles", true },
                { "btnAlignToProcessArrow", true },
                { "btnAdjustPentagonHeader", true },
                { "btnAlignBlockArrows", true },
                { "btnAlignRoundedRectangleRadius", true }
            };

            // Color buttons
            ColorButtons = new Dictionary<string, bool>
            {
                { "btnFillColor", true },
                { "btnTextColor", true },
                { "btnOutlineColor", true }
            };

            // Text buttons
            TextButtons = new Dictionary<string, bool>
            {
                { "btnBold", true },
                { "btnItalic", true },
                { "btnUnderline", true },
                { "btnBullets", true },
                { "btnWrapText", true }
            };

            // Navigation buttons
            NavigationButtons = new Dictionary<string, bool>
            {
                { "btnZoomIn", true },
                { "btnZoomOut", true },
                { "btnFitToWindow", true }
            };

            // Expert Tools buttons
            ExpertToolsButtons = new Dictionary<string, bool>
            {
                { "btnFreeWebinar", true }
            };
        }

        /// <summary>
        /// Gets the actual button size based on the selected option
        /// </summary>
        public int GetButtonPixelSize()
        {
            switch (ButtonSize)
            {
                case ButtonSizeOption.Small:
                    return 18;
                case ButtonSizeOption.Medium:
                    return 23;
                case ButtonSizeOption.Large:
                    return 28;
                default:
                    return 23;
            }
        }

        /// <summary>
        /// Gets the button dictionary for a specific section
        /// </summary>
        public Dictionary<string, bool> GetButtonsForSection(string sectionName)
        {
            switch (sectionName)
            {
                case "Presentation":
                    return PresentationButtons;
                case "Wizards":
                    return WizardsButtons;
                case "SmartElements":
                    return SmartElementsButtons;
                case "Position":
                    return PositionButtons;
                case "Size":
                    return SizeButtons;
                case "Shape":
                    return ShapeButtons;
                case "Color":
                    return ColorButtons;
                case "Text":
                    return TextButtons;
                case "Navigation":
                    return NavigationButtons;
                case "ExpertTools":
                    return ExpertToolsButtons;
                default:
                    return new Dictionary<string, bool>();
            }
        }

        /// <summary>
        /// Ensures all button dictionaries are initialized (for backward compatibility)
        /// </summary>
        public void EnsureInitialized()
        {
            if (PresentationButtons == null || WizardsButtons == null || 
                SmartElementsButtons == null || PositionButtons == null ||
                SizeButtons == null || ShapeButtons == null || 
                ColorButtons == null || TextButtons == null ||
                NavigationButtons == null || ExpertToolsButtons == null)
            {
                InitializeSubButtonVisibility();
            }
        }

        /// <summary>
        /// Creates a default settings instance
        /// </summary>
        public static TaskPaneSettings CreateDefault()
        {
            return new TaskPaneSettings();
        }
    }

    /// <summary>
    /// Button size options for TaskPane
    /// </summary>
    public enum ButtonSizeOption
    {
        Small,
        Medium,
        Large
    }
}

