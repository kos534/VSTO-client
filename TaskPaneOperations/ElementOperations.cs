using System;
using System.Windows.Forms;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Core;
using my_addin.Services;

namespace my_addin.TaskPaneOperations
{
    /// <summary>
    /// Handles element operations for the task pane
    /// </summary>
    public class ElementOperations
    {
        private readonly IErrorHandlerService _errorHandler;
        private readonly IShapeService _shapeService;
        private readonly IPowerPointService _powerPointService;

        public ElementOperations(IErrorHandlerService errorHandler, IShapeService shapeService, IPowerPointService powerPointService)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
            _shapeService = shapeService ?? throw new ArgumentNullException(nameof(shapeService));
            _powerPointService = powerPointService ?? throw new ArgumentNullException(nameof(powerPointService));
        }

        /// <summary>
        /// Inserts a shape
        /// </summary>
        /// <param name="shapeType">The type of shape to insert</param>
        public void InsertShape(MsoAutoShapeType shapeType)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertShape(shapeType);
            }, "Insert Shape");
        }

        /// <summary>
        /// Inserts a chart
        /// </summary>
        /// <param name="chartType">The type of chart to insert</param>
        public void InsertChart(Excel.XlChartType chartType)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertChart(chartType);
            }, "Insert Chart");
        }

        /// <summary>
        /// Inserts a table
        /// </summary>
        /// <param name="rows">Number of rows</param>
        /// <param name="columns">Number of columns</param>
        public void InsertTable(int rows, int columns)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertTable(rows, columns);
            }, "Insert Table");
        }

        /// <summary>
        /// Inserts a text box
        /// </summary>
        /// <param name="text">The text to insert</param>
        public void InsertTextBox(string text = "")
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertTextBox(text);
            }, "Insert Text Box");
        }

        /// <summary>
        /// Inserts a picture
        /// </summary>
        /// <param name="filePath">Path to the picture file</param>
        public void InsertPicture(string filePath)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertPicture(filePath);
            }, "Insert Picture");
        }

        /// <summary>
        /// Inserts a smart art
        /// </summary>
        /// <param name="smartArtType">The type of smart art to insert</param>
        public void InsertSmartArt(string smartArtType)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertSmartArt(smartArtType);
            }, "Insert Smart Art");
        }

        /// <summary>
        /// Inserts a hyperlink
        /// </summary>
        /// <param name="text">The link text</param>
        /// <param name="url">The URL to link to</param>
        public void InsertHyperlink(string text, string url)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertHyperlink(text, url);
            }, "Insert Hyperlink");
        }

        /// <summary>
        /// Inserts a date and time
        /// </summary>
        /// <param name="format">The date/time format</param>
        public void InsertDateTime(string format = "dd/MM/yyyy")
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertDateTime(format);
            }, "Insert Date and Time");
        }

        /// <summary>
        /// Inserts a slide number
        /// </summary>
        public void InsertSlideNumber()
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertSlideNumber();
            }, "Insert Slide Number");
        }

        /// <summary>
        /// Inserts a footer
        /// </summary>
        /// <param name="text">The footer text</param>
        public void InsertFooter(string text)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertFooter(text);
            }, "Insert Footer");
        }

        /// <summary>
        /// Inserts a header
        /// </summary>
        /// <param name="text">The header text</param>
        public void InsertHeader(string text)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertHeader(text);
            }, "Insert Header");
        }

        /// <summary>
        /// Inserts a comment
        /// </summary>
        /// <param name="text">The comment text</param>
        public void InsertComment(string text)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertComment(text);
            }, "Insert Comment");
        }

        /// <summary>
        /// Inserts a note
        /// </summary>
        /// <param name="text">The note text</param>
        public void InsertNote(string text)
        {
            _errorHandler.ExecuteWithErrorHandling(() =>
            {
                _shapeService.InsertNote(text);
            }, "Insert Note");
        }

        /// <summary>
        /// Gets available shape types
        /// </summary>
        /// <returns>Array of available shape type names</returns>
        public string[] GetAvailableShapeTypes()
        {
            try
            {
                return _shapeService.GetAvailableShapeTypes();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error getting available shape types");
                return new string[0];
            }
        }

        /// <summary>
        /// Gets available chart types
        /// </summary>
        /// <returns>Array of available chart type names</returns>
        public string[] GetAvailableChartTypes()
        {
            try
            {
                return _shapeService.GetAvailableChartTypes();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error getting available chart types");
                return new string[0];
            }
        }

        /// <summary>
        /// Gets available smart art types
        /// </summary>
        /// <returns>Array of available smart art type names</returns>
        public string[] GetAvailableSmartArtTypes()
        {
            try
            {
                return _shapeService.GetAvailableSmartArtTypes();
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error getting available smart art types");
                return new string[0];
            }
        }
    }
}
