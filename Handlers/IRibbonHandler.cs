using Office = Microsoft.Office.Core;

namespace my_addin.Handlers
{
    /// <summary>
    /// Interface for ribbon event handlers
    /// </summary>
    public interface IRibbonHandler
    {
        /// <summary>
        /// Handles ribbon control click events
        /// </summary>
        /// <param name="control">The ribbon control that was clicked</param>
        void HandleClick(Office.IRibbonControl control);
    }
}
