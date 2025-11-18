using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles task pane related ribbon events
    /// </summary>
    public class TaskPaneHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;
        private readonly CustomTaskPane _taskPaneInstance;
        private readonly ColorPaletteTaskPane _colorPaletteInstance;
        private readonly Office.IRibbonUI _ribbon;

        public TaskPaneHandler(IErrorHandlerService errorHandler, CustomTaskPane taskPaneInstance, 
            ColorPaletteTaskPane colorPaletteInstance, Office.IRibbonUI ribbon)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
            _taskPaneInstance = taskPaneInstance ?? throw new ArgumentNullException(nameof(taskPaneInstance));
            _colorPaletteInstance = colorPaletteInstance ?? throw new ArgumentNullException(nameof(colorPaletteInstance));
            _ribbon = ribbon ?? throw new ArgumentNullException(nameof(ribbon));
        }

        /// <summary>
        /// Handles the main task pane toggle click
        /// </summary>
        public void ToggleTaskPane_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                EnsureTaskPaneExists();
                EnsureColorPaletteExists();
                ConfigureDocking();
                ShowBothPanes();
                UpdateRibbonState();
            }, "Toggle Task Pane");
        }

        /// <summary>
        /// Handles the color palette toggle click
        /// </summary>
        public void ColorPaletteToggle_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                EnsureColorPaletteExists();
                EnsureTaskPaneExists();
                ConfigureDocking();
                ToggleColorPalette();
                UpdateRibbonState();
            }, "Toggle Color Palette");
        }

        /// <summary>
        /// Gets the pressed state of the color palette button
        /// </summary>
        public bool GetColorPalettePressed(Office.IRibbonControl control)
        {
            return _colorPaletteInstance != null && !_colorPaletteInstance.IsDisposed && _colorPaletteInstance.Visible;
        }

        /// <summary>
        /// Handles test ribbon click
        /// </summary>
        public void TestRibbon_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _errorHandler.LogInfo("Test ribbon button clicked successfully");
            }, "Test Ribbon Click");
        }

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }

        private void EnsureTaskPaneExists()
        {
            if (_taskPaneInstance == null || _taskPaneInstance.IsDisposed)
            {
                _errorHandler.LogInfo("Creating new task pane instance...");
                // Note: This would need to be injected or created through a factory
                // For now, we'll assume it's already created
            }
        }

        private void EnsureColorPaletteExists()
        {
            if (_colorPaletteInstance == null || _colorPaletteInstance.IsDisposed)
            {
                _errorHandler.LogInfo("Creating new Color Palette task pane...");
                // Note: This would need to be injected or created through a factory
                // For now, we'll assume it's already created
            }
        }

        private void ConfigureDocking()
        {
            try
            {
                _taskPaneInstance.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to set task pane dock position");
            }

            try
            {
                _colorPaletteInstance.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to set color palette dock position");
            }
        }

        private void ShowBothPanes()
        {
            _taskPaneInstance.Visible = true;
            _colorPaletteInstance.Visible = true;

            try
            {
                Core.PaneOrdering.EnsureColorPaletteLeftMost(_colorPaletteInstance);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to order panes");
            }

            try
            {
                Core.PaneManager.OnPaneVisibilityChanged();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to notify pane manager");
            }
        }

        private void ToggleColorPalette()
        {
            _colorPaletteInstance.Toggle();

            if (_colorPaletteInstance.Visible && _taskPaneInstance != null && !_taskPaneInstance.IsDisposed && _taskPaneInstance.Visible)
            {
                try
                {
                    Core.PaneOrdering.EnsureColorPaletteLeftMost(_colorPaletteInstance);
                }
                catch (Exception ex)
                {
                    _errorHandler.LogError(ex, "Failed to order panes after toggle");
                }
            }

            try
            {
                Core.PaneManager.OnPaneVisibilityChanged();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to notify pane manager after toggle");
            }
        }

        private void UpdateRibbonState()
        {
            try
            {
                _ribbon?.Invalidate();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Failed to invalidate ribbon");
            }
        }
    }
}
