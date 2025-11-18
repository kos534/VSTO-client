using System;
using Office = Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles preset operation related ribbon events
    /// </summary>
    public class PresetOperationHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;

        public PresetOperationHandler(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
        }

        // Preset 1 operations
        public void Preset1_Apply(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ApplyPreset(1), "Apply Preset 1");
        public void Preset1_Save(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.SavePreset(1), "Save Preset 1");
        public void Preset1_Clear(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ClearPreset(1), "Clear Preset 1");

        // Preset 2 operations
        public void Preset2_Apply(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ApplyPreset(2), "Apply Preset 2");
        public void Preset2_Save(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.SavePreset(2), "Save Preset 2");
        public void Preset2_Clear(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ClearPreset(2), "Clear Preset 2");

        // Preset 3 operations
        public void Preset3_Apply(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ApplyPreset(3), "Apply Preset 3");
        public void Preset3_Save(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.SavePreset(3), "Save Preset 3");
        public void Preset3_Clear(Office.IRibbonControl control) => ExecutePresetOperation(() => Core.ShapePresetStorage.ClearPreset(3), "Clear Preset 3");

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }

        private void ExecutePresetOperation(Action operation, string operationName)
        {
            _errorHandler.ExecuteWithErrorHandling(operation, operationName);
        }
    }
}
