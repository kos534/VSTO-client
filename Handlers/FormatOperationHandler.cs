using System;
using Office = Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles format operation related ribbon events
    /// </summary>
    public class FormatOperationHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;

        public FormatOperationHandler(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
        }

        // Size matching operations
        public void UniformSizes_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchSize(), "Uniform Sizes");
        public void MatchWidth_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchWidth(), "Match Width");
        public void MatchHeight_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchHeight(), "Match Height");
        public void MatchSize_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchSize(), "Match Size");

        // Color matching operations
        public void MatchColors_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFill(), "Match Colors");
        public void MatchFill_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFill(), "Match Fill");
        public void MatchFont_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFontColor(), "Match Font Color");
        public void MatchOutline_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchOutline(), "Match Outline");

        // Font matching operations
        public void AlignFonts_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFontSize(), "Align Fonts");
        public void MatchFontSize_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFontSize(), "Match Font Size");
        public void MatchFontFamily_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFontFamily(), "Match Font Family");
        public void MatchFontColor_Click(Office.IRibbonControl control) => ExecuteFormatOperation(() => Core.FormatTools.MatchFontColor(), "Match Font Color");

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }

        private void ExecuteFormatOperation(Action operation, string operationName)
        {
            _errorHandler.ExecuteWithErrorHandling(operation, operationName);
        }
    }
}
