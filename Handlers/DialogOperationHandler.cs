using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles dialog operation related ribbon events
    /// </summary>
    public class DialogOperationHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;

        public DialogOperationHandler(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
        }

        /// <summary>
        /// Handles company templates dialog
        /// </summary>
        public void CompanyTemplates_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new CompanyTemplateDialog();
                dialog.ShowDialog();
            }, "Open Company Templates Dialog");
        }

        /// <summary>
        /// Handles slide template dialog
        /// </summary>
        public void SlideTemplate_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new SlideTemplateDialog();
                dialog.ShowDialog();
            }, "Open Slide Template Dialog");
        }

        /// <summary>
        /// Handles matrix table dialog
        /// </summary>
        public void MatrixTable_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new MatrixTableDialog();
                dialog.ShowDialog();
            }, "Open Matrix Table Dialog");
        }

        /// <summary>
        /// Handles simple table dialog
        /// </summary>
        public void SimpleTable_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new SimpleTableDialog();
                dialog.ShowDialog();
            }, "Open Simple Table Dialog");
        }

        /// <summary>
        /// Handles object template dialog
        /// </summary>
        public void ObjectTemplate_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new ObjectTemplateDialog();
                dialog.ShowDialog();
            }, "Open Object Template Dialog");
        }

        /// <summary>
        /// Handles standard objects dialog
        /// </summary>
        public void StandardObjects_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new StandardObjectsDialog();
                dialog.ShowDialog();
            }, "Open Standard Objects Dialog");
        }

        /// <summary>
        /// Handles sticky note dialog
        /// </summary>
        public void StickyNote_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var dialog = new StickyNoteDialog();
                dialog.ShowDialog();
            }, "Open Sticky Note Dialog");
        }

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }
    }
}
