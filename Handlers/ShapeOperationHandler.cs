using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using my_addin.Services;

namespace my_addin.Handlers
{
    /// <summary>
    /// Handles shape operation related ribbon events
    /// </summary>
    public class ShapeOperationHandler : IRibbonHandler
    {
        private readonly IErrorHandlerService _errorHandler;

        public ShapeOperationHandler(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
        }

        /// <summary>
        /// Handles group operation
        /// </summary>
        public void Group_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var app = Globals.ThisAddIn.Application;
                var selection = app.ActiveWindow.Selection;

                ValidateSelectionForGrouping(selection);
                var shapes = selection.ShapeRange;
                ValidateShapesForGrouping(shapes);
                GroupShapes(shapes);
            }, "Group Shapes");
        }

        /// <summary>
        /// Handles ungroup operation
        /// </summary>
        public void Ungroup_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var app = Globals.ThisAddIn.Application;
                var selection = app.ActiveWindow.Selection;

                ValidateSelectionForUngrouping(selection);
                var shapes = selection.ShapeRange;
                UngroupShapes(shapes);
            }, "Ungroup Shapes");
        }

        /// <summary>
        /// Handles wrap toggle operation
        /// </summary>
        public void WrapToggle_Click(Office.IRibbonControl control)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                var app = Globals.ThisAddIn.Application;
                var selection = app?.ActiveWindow?.Selection;
                
                if (selection?.Type != PowerPoint.PpSelectionType.ppSelectionShapes || 
                    selection.ShapeRange == null || selection.ShapeRange.Count < 1)
                    return;

                ToggleTextWrap(selection.ShapeRange);
            }, "Toggle Text Wrap");
        }

        public void HandleClick(Office.IRibbonControl control)
        {
            // This method is required by the interface but not used in this context
            // Individual click methods are called directly from the ribbon
        }

        private void ValidateSelectionForGrouping(PowerPoint.Selection selection)
        {
            if (selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes)
            {
                // Use the notification system instead of MessageBox
                var taskPaneControl = Globals.ThisAddIn.GetTaskPaneControl();
                taskPaneControl?.ShowNotification("オブジェクトを選択してください");
                throw new InvalidOperationException("Invalid selection for grouping");
            }
        }

        private void ValidateShapesForGrouping(PowerPoint.ShapeRange shapes)
        {
            if (shapes.Count < 2)
            {
                // Use the notification system instead of MessageBox
                var taskPaneControl = Globals.ThisAddIn.GetTaskPaneControl();
                taskPaneControl?.ShowNotification("オブジェクトを選択してください");
                throw new InvalidOperationException("Insufficient shapes for grouping");
            }

            for (int i = 1; i <= shapes.Count; i++)
            {
                var shape = shapes[i];
                
                // Check if shape is accessible
                try
                {
                    if (shape.LockAspectRatio == Office.MsoTriState.msoTrue)
                    {
                        // Test access to shape properties
                    }
                }
                catch
                {
                    MessageBox.Show("1つ以上の図形をグループ化できません。ロックされているか、保護されているか、スライドマスターの一部である可能性があります。", 
                        "グループ化", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    throw new InvalidOperationException("Shape not accessible for grouping");
                }

                // Skip certain shape types that cannot be grouped
                if (shape.Type == Office.MsoShapeType.msoPlaceholder ||
                    shape.Type == Office.MsoShapeType.msoComment)
                {
                    MessageBox.Show("プレースホルダーまたはコメント図形はグループ化できません。通常の図形のみを選択してください。", 
                        "グループ化", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    throw new InvalidOperationException("Invalid shape type for grouping");
                }
            }
        }

        private void GroupShapes(PowerPoint.ShapeRange shapes)
        {
            var groupedShape = shapes.Group();
            
            // Remove the grouped objects after grouping (no success message needed)
            groupedShape.Delete();
        }

        private void ValidateSelectionForUngrouping(PowerPoint.Selection selection)
        {
            if (selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes)
            {
                MessageBox.Show("グループ化されたオブジェクトを選択して、グループ解除してください。", "グループ解除", 
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                throw new InvalidOperationException("Invalid selection for ungrouping");
            }
        }

        private void UngroupShapes(PowerPoint.ShapeRange shapes)
        {
            if (shapes.Count < 1)
            {
                MessageBox.Show("グループ化されたオブジェクトを選択して、グループ解除してください。", "グループ解除", 
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var ungroupedShapes = shapes.Ungroup();
        }

        private void ToggleTextWrap(PowerPoint.ShapeRange shapes)
        {
            // Determine current wrap setting from first shape with text
            Office.MsoTriState? current = null;
            for (int i = 1; i <= shapes.Count; i++)
            {
                var shape = shapes[i];
                if (shape.HasTextFrame == Office.MsoTriState.msoTrue)
                {
                    current = shape.TextFrame2.WordWrap;
                    break;
                }
            }

            var newVal = (current == Office.MsoTriState.msoTrue) ? 
                Office.MsoTriState.msoFalse : Office.MsoTriState.msoTrue;

            for (int i = 1; i <= shapes.Count; i++)
            {
                var shape = shapes[i];
                if (shape.HasTextFrame == Office.MsoTriState.msoTrue)
                {
                    shape.TextFrame2.WordWrap = newVal;
                }
            }
        }
    }
}
