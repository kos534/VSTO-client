using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles file operation related ribbon events
    /// </summary>
    public class FileOperationHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;
        private readonly CustomTaskPane _taskPaneInstance;

        public FileOperationHandler(IErrorHandlerService errorHandler, CustomTaskPane taskPaneInstance)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
            _taskPaneInstance = taskPaneInstance ?? throw new ArgumentNullException(nameof(taskPaneInstance));
        }

        /// <summary>
        /// Handles new file creation
        /// </summary>
        public void New_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteNewFile();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Create New File");
        }

        /// <summary>
        /// Handles open file operation
        /// </summary>
        public void Open_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteOpenFile();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Open File");
        }

        /// <summary>
        /// Handles save file operation
        /// </summary>
        public void Save_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteSaveFile();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Save File");
        }

        /// <summary>
        /// Handles save as file operation
        /// </summary>
        public void SaveAs_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteSaveAsFile();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Save As File");
        }

        /// <summary>
        /// Handles export operation
        /// </summary>
        public void Export_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteExport();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Export File");
        }

        /// <summary>
        /// Handles share operation
        /// </summary>
        public void Share_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                if (_taskPaneInstance != null && !_taskPaneInstance.IsDisposed)
                {
                    _taskPaneInstance.ExecuteShare();
                }
                else
                {
                    _errorHandler.ShowWarning("Task pane is not available. Please try again.", "Task Pane Error");
                }
            }, "Share File");
        }

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }
    }
}
