using Microsoft.Win32;
using my_addin.Core;
using my_addin.Services;
using my_addin.Utils;
using System;
using System.IO;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace my_addin
{
    public partial class ThisAddIn
    {
        private IErrorHandlerService _errorHandler;
        private ILicenseService _licenseService;
        private CustomTaskPane _taskPaneInstance;
        private ColorPaletteTaskPane _colorPaletteInstance;
        private Microsoft.Office.Tools.CustomTaskPane _authTaskPaneInstance;
        private LocalLicenseDialog _licenseDialogInstance; // Store modeless dialog instance

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                // Capture the UI SynchronizationContext now
                my_addin.Utils.UiDispatcher.Initialize();

                CheckAndCleanupOldVersion();

                // Ensure ServiceContainer is initialized
                var container = my_addin.Core.ServiceContainer.Instance;
                if (container == null)
                {
                    throw new InvalidOperationException("ServiceContainer failed to initialize");
                }

                // Initialize error handler first
                _errorHandler = container.GetService<IErrorHandlerService>();

                // LOCAL LICENSE SYSTEM: Initialize license service
                try
                {
                    _licenseService = container.GetService<ILicenseService>();
                    if (_licenseService != null)
                    {
                        _licenseService.CheckLicenseOnStartup();
                        _licenseService.LicenseStateChanged += LicenseService_LicenseStateChanged;
                        _errorHandler.LogInfo("Local license system initialized successfully");

                        // DEBUG: Check license status immediately
                        _errorHandler.LogInfo($"License status after startup: IsLicensed={_licenseService.IsLicensed}");

                        // If no license found, show dialog after PowerPoint UI loads
                        if (!_licenseService.IsLicensed)
                        {
                            _errorHandler.LogInfo("No license found on startup - will show license dialog after UI loads");
                            // Use timer to delay showing dialog until PowerPoint UI is fully loaded
                            System.Windows.Forms.Timer delayTimer = new System.Windows.Forms.Timer();
                            delayTimer.Interval = 1000; // 1 second delay
                            delayTimer.Tick += (s, args) =>
                            {
                                delayTimer.Stop();
                                delayTimer.Dispose();
                                ShowLicenseDialog();
                            };
                            delayTimer.Start();
                        }
                    }
                    else
                    {
                        _errorHandler.LogWarning("License service is null - license system not available");
                    }
                }
                catch (Exception licenseEx)
                {
                    _errorHandler?.LogError(licenseEx, "Failed to initialize license service");
                }

                _errorHandler.LogInfo("Add-in initialized - local license system active");

                // Other initialization code...
            }
            catch (Exception ex)
            {
                _errorHandler?.HandleError(ex, "PowerPoint アドインの初期化に失敗しました", "初期化エラー");
            }
        }
        private void CreateTaskPanes()
        {
            // LOCAL LICENSE SYSTEM: Check license before creating task panes
            if (_licenseService != null && _licenseService.IsLicensed)
            {
                CreateAuthenticatedTaskPanes();
                _errorHandler.LogInfo("Task panes created - license validated");
            }
            else
            {
                _errorHandler.LogInfo("No valid license found - task panes will be created after license validation");
                // Task panes will be created after license validation
            }
        }

        private void CreateAuthenticatedTaskPanes()
        {
            try
            {
                _errorHandler.LogInfo("=== Creating authenticated task panes ===");
                
                // Clean up existing task panes first to prevent duplicates
                if (_taskPaneInstance != null)
                {
                    _errorHandler.LogInfo("Disposing existing PowerPoint Tools taskpane");
                    _taskPaneInstance.Dispose();
                    _taskPaneInstance = null;
                }

                if (_colorPaletteInstance != null)
                {
                    _errorHandler.LogInfo("Disposing existing Color Palette taskpane");
                    _colorPaletteInstance.Dispose();
                    _colorPaletteInstance = null;
                }
                
                // Create new task panes
                _errorHandler.LogInfo("Creating PowerPoint Tools taskpane...");
                _taskPaneInstance = new CustomTaskPane();
                if (Ribbon.Current != null)
                {
                    Ribbon.TaskPaneInstance = _taskPaneInstance;
                    _errorHandler.LogInfo("PowerPoint Tools taskpane assigned to Ribbon");
                }
                else
                {
                    _errorHandler.LogWarning("Ribbon.Current is null - cannot assign PowerPoint Tools taskpane");
                }
                _errorHandler.LogInfo("PowerPoint Tools taskpane created successfully");

                _errorHandler.LogInfo("Creating Color Palette taskpane...");
                _colorPaletteInstance = new ColorPaletteTaskPane();
                if (Ribbon.Current != null)
                {
                    Ribbon.ColorPaletteInstance = _colorPaletteInstance;
                    _errorHandler.LogInfo("Color Palette taskpane assigned to Ribbon");
                }
                else
                {
                    _errorHandler.LogWarning("Ribbon.Current is null - cannot assign Color Palette taskpane");
                }
                _errorHandler.LogInfo("Color Palette taskpane created successfully");
                
                // Force immediate visibility and ribbon update
                _errorHandler.LogInfo("Forcing task panes to be visible and updating ribbon...");
                
                // Ensure task panes are visible
                if (_taskPaneInstance != null)
                {
                    var taskPaneControl = _taskPaneInstance.GetTaskPaneControl();
                    if (taskPaneControl != null)
                    {
                        _errorHandler.LogInfo("PowerPoint Tools taskpane control is available");
                    }
                }
                
                if (_colorPaletteInstance != null)
                {
                    _errorHandler.LogInfo("Color Palette taskpane instance is available");
                }
                
                // Force ribbon refresh
                if (Ribbon.Current != null)
                {
                    _errorHandler.LogInfo("Forcing ribbon refresh...");
                    Ribbon.Current.InvalidateRibbon();
                    _errorHandler.LogInfo("Ribbon refresh completed");
                }
                else
                {
                    _errorHandler.LogWarning("Ribbon.Current is null - will retry ribbon refresh after delay");
                }
                
                _errorHandler.LogInfo("=== Task panes creation completed ===");
                
                // Additional step: Force show task panes if they exist
                ShowTaskPanesIfAvailable();
                
                // Delayed ribbon refresh to ensure ribbon is fully loaded and Expresto tab appears
                System.Windows.Forms.Timer ribbonRefreshTimer = new System.Windows.Forms.Timer();
                ribbonRefreshTimer.Interval = 500; // 500ms delay to ensure ribbon is loaded
                ribbonRefreshTimer.Tick += (s, args) =>
                {
                    ribbonRefreshTimer.Stop();
                    ribbonRefreshTimer.Dispose();
                    
                    try
                    {
                        if (Ribbon.Current != null)
                        {
                            _errorHandler.LogInfo("Delayed ribbon refresh - calling RefreshExprestoTabVisibility to show tab...");
                            Ribbon.Current.RefreshExprestoTabVisibility();
                            System.Windows.Forms.Application.DoEvents();
                            _errorHandler.LogInfo("RefreshExprestoTabVisibility called - Expresto tab should now be visible");
                        }
                        else
                        {
                            _errorHandler.LogWarning("Ribbon.Current still null after delay - cannot refresh ribbon");
                        }
                    }
                    catch (Exception ex)
                    {
                        _errorHandler.LogError(ex, "Error during delayed ribbon refresh");
                    }
                };
                ribbonRefreshTimer.Start();
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error creating authenticated task panes");
            }
        }

        private void ShowTaskPanesIfAvailable()
        {
            try
            {
                _errorHandler.LogInfo("Checking if task panes are available and visible...");
                
                if (_taskPaneInstance != null)
                {
                    var taskPaneControl = _taskPaneInstance.GetTaskPaneControl();
                    if (taskPaneControl != null)
                    {
                        _errorHandler.LogInfo("PowerPoint Tools taskpane is available and ready");
                    }
                }
                
                if (_colorPaletteInstance != null)
                {
                    _errorHandler.LogInfo("Color Palette taskpane is available and ready");
                }
                
                _errorHandler.LogInfo("Task panes should now be visible in PowerPoint");
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error checking task pane availability");
            }
        }

        // COMMENTED OUT: Authentication task pane creation - no longer needed for unrestricted usage
        /*
        private void CreateAuthenticationTaskPane()
        {
            try
            {
                _errorHandler.LogInfo("Creating authentication task pane...");
                
                var authControl = new AuthenticationTaskPane(_authService, _errorHandler);
                _authTaskPaneInstance = this.CustomTaskPanes.Add(authControl, "Authentication");
                _authTaskPaneInstance.Visible = true;
                _authTaskPaneInstance.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                _authTaskPaneInstance.Width = 300;
                
                _errorHandler.LogInfo("Authentication task pane created successfully");
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error creating authentication task pane");
            }
        }
        */

        // COMMENTED OUT: License dialog functionality - no longer needed for unrestricted usage
        /*
        private void ShowLicenseDialog()
        {
            try
            {
                _errorHandler.LogInfo("Showing license dialog...");
                
                using (var licenseDialog = new LicenseDialog(_licenseService, _errorHandler))
                {
                    var result = licenseDialog.ShowDialog();
                    
                    if (result == DialogResult.OK)
                    {
                        _errorHandler.LogInfo("License validated successfully");
                        // Continue with normal startup flow
                        CreateTaskPanes();
                    }
                    else
                    {
                        _errorHandler.LogInfo("License dialog cancelled or failed");
                        // Show a message and exit the add-in
                        MessageBox.Show("A valid license is required to use this add-in. The add-in will now close. Please restart PowerPoint and enter your license key when prompted.", 
                            "License Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        
                        // Close the add-in since no valid license was provided
                        // Note: In VSTO, we can't programmatically close the add-in, so we just return
                        // The user will need to restart PowerPoint
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error showing license dialog");
                MessageBox.Show("An error occurred while showing the license dialog. The add-in will now close. Please restart PowerPoint and try again.", 
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                
                // Close the add-in due to error
                // Note: In VSTO, we can't programmatically close the add-in, so we just return
                // The user will need to restart PowerPoint
                return;
            }
        }
        */

        // LOCAL LICENSE SYSTEM: License state change handler
        private void LicenseService_LicenseStateChanged(object sender, bool isLicensed)
        {
            // Ensure event handlers (which touch UI) run on UI thread
            my_addin.Utils.UiDispatcher.Run(() =>
            {
                try
                {
                    _errorHandler.LogInfo($"License state changed: {(isLicensed ? "Licensed" : "Not Licensed")}");
                    _errorHandler.LogInfo($"(UI-dispatched) Current thread: {System.Threading.Thread.CurrentThread.ManagedThreadId}");

                    if (isLicensed)
                    {
                        // License validated - create task panes (now definitely on UI thread)
                        CreateAuthenticatedTaskPanes(); // now definitely on UI thread
                        System.Windows.Forms.Application.DoEvents();

                        if (Ribbon.Current != null)
                        {
                            Ribbon.Current.InvalidateRibbon();
                        }

                        var refreshTimer = new System.Windows.Forms.Timer { Interval = 100 };
                        refreshTimer.Tick += (s, args) =>
                        {
                            refreshTimer.Stop();
                            refreshTimer.Dispose();
                            System.Windows.Forms.Application.DoEvents();
                        };
                        refreshTimer.Start();
                    }
                    else
                    {
                        // License invalid - hide task panes and show license dialog
                        HideTaskPanes();
                        if (Ribbon.Current != null) Ribbon.Current.InvalidateRibbon();

                        var delayTimer = new System.Windows.Forms.Timer { Interval = 500 };
                        delayTimer.Tick += (s, args) =>
                        {
                            delayTimer.Stop();
                            delayTimer.Dispose();
                            ShowLicenseDialog();
                        };
                        delayTimer.Start();
                    }
                }
                catch (Exception ex)
                {
                    _errorHandler.LogError(ex, "Error handling license state change (UI thread)");
                }
            });
        }

        // LOCAL LICENSE SYSTEM: Hide task panes when license is invalid
        private void HideTaskPanes()
        {
            try
            {
                if (_taskPaneInstance != null)
                {
                    _taskPaneInstance.Dispose();
                    _taskPaneInstance = null;
                }
                
                if (_colorPaletteInstance != null)
                {
                    _colorPaletteInstance.Dispose();
                    _colorPaletteInstance = null;
                }
                
                _errorHandler.LogInfo("Task panes hidden due to invalid license");
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error hiding task panes");
            }
        }

        // LOCAL LICENSE SYSTEM: Show license dialog (modeless - allows PowerPoint interaction)
        private void ShowLicenseDialog()
        {
            try
            {
                _errorHandler?.LogInfo("ShowLicenseDialog method called");

                if (_licenseService == null || _errorHandler == null)
                {
                    _errorHandler?.LogError(new InvalidOperationException("License service or error handler is null"), "License system not available");
                    MessageBox.Show("ライセンスシステムが利用できません。PowerPointを再起動してください。",
                        "システムエラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // Check if dialog is already open
                if (_licenseDialogInstance != null && !_licenseDialogInstance.IsDisposed)
                {
                    _errorHandler.LogInfo("License dialog is already open - bringing to front");
                    _licenseDialogInstance.BringToFront();
                    _licenseDialogInstance.Activate();
                    return;
                }

                _errorHandler.LogInfo("Showing modeless license dialog...");

                // Create modeless dialog (non-blocking)
                _licenseDialogInstance = new LocalLicenseDialog(_licenseService, _errorHandler);

                // Handle dialog closing
                _licenseDialogInstance.FormClosed += (s, args) =>
                {
                    _errorHandler.LogInfo("License dialog closed");
                    if (_licenseDialogInstance != null)
                    {
                        _licenseDialogInstance.Dispose();
                        _licenseDialogInstance = null;
                    }
                };

                _errorHandler.LogInfo("License dialog created, showing as modeless...");
                _licenseDialogInstance.Show(); // Show modeless (non-blocking)
                _errorHandler.LogInfo("Modeless license dialog displayed - user can continue working in PowerPoint");
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error showing license dialog");
                MessageBox.Show($"ライセンスダイアログの表示エラー: {ex.Message}",
                    "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public bool TryPasteIntoMatrix()
        {
            try
            {
                return false;
            }
            catch
            {
                return false;
            }
        }

        // COMMENTED OUT: Authentication state change handler - no longer needed for unrestricted usage
        /*
        private void AuthService_AuthenticationStateChanged(object sender, bool isAuthenticated)
        {
            try
            {
                _errorHandler?.LogInfo($"Authentication state changed: {(isAuthenticated ? "Authenticated" : "Not authenticated")}");
                
                CleanupTaskPanes();
                
                CreateTaskPanes();
                
                try
                {
                    var ribbon = Ribbon.Current;
                    if (ribbon != null)
                    {
                        ribbon.InvalidateRibbon();
                        _errorHandler?.LogInfo("Ribbon invalidated to refresh group visibility");
                    }
                    else
                    {
                        _errorHandler?.LogWarning("Ribbon.Current is null - cannot refresh ribbon visibility");
                    }
                }
                catch (Exception ribbonEx)
                {
                    _errorHandler?.LogError(ribbonEx, "Error invalidating ribbon");
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error handling authentication state change");
            }
        }
        */

        // COMMENTED OUT: License state change handler - no longer needed for unrestricted usage
        /*
        private void LicenseService_LicenseStateChanged(object sender, bool isLicensed)
        {
            try
            {
                _errorHandler?.LogInfo($"License state changed: {(isLicensed ? "Licensed" : "Not licensed")}");
                
                if (!isLicensed)
                {
                    // License became invalid - show license dialog
                    CleanupTaskPanes();
                    ShowLicenseDialog();
                }
                else
                {
                    // License became valid - create task panes
                    CleanupTaskPanes();
                    CreateTaskPanes();
                }
                
                try
                {
                    var ribbon = Ribbon.Current;
                    if (ribbon != null)
                    {
                        ribbon.InvalidateRibbon();
                        _errorHandler?.LogInfo("Ribbon invalidated to refresh group visibility");
                    }
                    else
                    {
                        _errorHandler?.LogWarning("Ribbon.Current is null - cannot refresh ribbon visibility");
                    }
                }
                catch (Exception ribbonEx)
                {
                    _errorHandler?.LogError(ribbonEx, "Error invalidating ribbon");
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error handling license state change");
            }
        }
        */

        private void CleanupTaskPanes()
        {
            try
            {
                _taskPaneInstance?.Dispose();
                _taskPaneInstance = null;
                
                _colorPaletteInstance?.Dispose();
                _colorPaletteInstance = null;
                
                _authTaskPaneInstance?.Dispose();
                _authTaskPaneInstance = null;
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error cleaning up task panes");
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                _errorHandler?.LogInfo("=== PowerPoint Add-in Shutdown ===");
                
                Application.WindowActivate -= Application_WindowActivate;
                Application.WindowSelectionChange -= Application_WindowSelectionChange;
                Application.PresentationOpen -= Application_PresentationOpen;
                
                // Clean up license dialog if still open
                if (_licenseDialogInstance != null && !_licenseDialogInstance.IsDisposed)
                {
                    _licenseDialogInstance.Close();
                    _licenseDialogInstance.Dispose();
                    _licenseDialogInstance = null;
                }
                
                // Unsubscribe from license service events
                if (_licenseService != null)
                {
                    _licenseService.LicenseStateChanged -= LicenseService_LicenseStateChanged;
                }
                
                CleanupTaskPanes();
                
                _errorHandler?.CleanupOldLogs();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error during shutdown: {ex.Message}");
            }
        }

        private void Application_WindowActivate(PowerPoint.Presentation Pres, PowerPoint.DocumentWindow Wn)
        {
            try
            {
                var ribbon = Ribbon.Current;
                if (ribbon != null)
                {
                    ribbon.InvalidateRibbon();
                    System.Diagnostics.Debug.WriteLine("Window activated - syncing ruler state");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error in Application_WindowActivate: {ex.Message}");
            }
        }

        private void Application_WindowSelectionChange(PowerPoint.Selection Sel)
        {
            try
            {
                var ribbon = Ribbon.Current;
                if (ribbon != null)
                {
                    System.Diagnostics.Debug.WriteLine("Selection changed - checking for guide movement");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error in Application_WindowSelectionChange: {ex.Message}");
            }
        }

        private void Application_PresentationOpen(PowerPoint.Presentation presentation)
        {
            try
            {
                _errorHandler?.LogInfo($"Presentation opened: {presentation.Name}");
                
                // LOCAL LICENSE SYSTEM: Check license when presentation is opened
                if (_licenseService != null)
                {
                    _errorHandler.LogInfo($"License service available - IsLicensed: {_licenseService.IsLicensed}");
                    
                    if (!_licenseService.IsLicensed)
                    {
                        _errorHandler.LogInfo("No valid license found - will show license dialog after presentation loads");
                        // Use timer to delay showing dialog until presentation UI is fully loaded
                        System.Windows.Forms.Timer delayTimer = new System.Windows.Forms.Timer();
                        delayTimer.Interval = 500; // 500ms delay
                        delayTimer.Tick += (s, args) =>
                        {
                            delayTimer.Stop();
                            delayTimer.Dispose();
                            ShowLicenseDialog();
                        };
                        delayTimer.Start();
                    }
                    else
                    {
                        _errorHandler.LogInfo("Valid license found - presentation can be used normally");
                    }
                }
                else
                {
                    _errorHandler.LogWarning("License service not available");
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error handling presentation open");
            }
        }

        // COMMENTED OUT: License check for existing presentations - no longer needed for unrestricted usage
        /*
        private void CheckExistingPresentations()
        {
            try
            {
                if (Application.Presentations.Count > 0)
                {
                    _errorHandler?.LogInfo($"Found {Application.Presentations.Count} existing presentation(s) - checking license");
                    
                    if (!_licenseService.IsLicensed)
                    {
                        _errorHandler.LogInfo("No valid license found for existing presentations - showing license dialog");
                        ShowLicenseDialog();
                    }
                    else
                    {
                        _errorHandler.LogInfo("Valid license found for existing presentations");
                    }
                }
                else
                {
                    _errorHandler?.LogInfo("No existing presentations found");
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error checking existing presentations");
            }
        }
        */
        
        private void CheckAndCleanupOldVersion()
        {
            try
            {
                var currentVersion = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
                var lastVersion = GetLastInstalledVersion();
                
                if (lastVersion != null && currentVersion > lastVersion)
                {
                    _errorHandler?.LogInfo($"Detected version upgrade from {lastVersion} to {currentVersion}");
                    CleanupOldVersionFiles();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Version check error: {ex.Message}");
            }
        }

        private Version GetLastInstalledVersion()
        {
            try
            {
                string versionKey = @"Software\Microsoft\Office\PowerPoint\Addins\my-addin";
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(versionKey))
                {
                    if (key != null)
                    {
                        string versionString = key.GetValue("Version")?.ToString();
                        if (!string.IsNullOrEmpty(versionString) && Version.TryParse(versionString, out Version version))
                        {
                            return version;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error getting last version: {ex.Message}");
            }
            return null;
        }

        private void CleanupOldVersionFiles()
        {
            try
            {
                string[] pathsToClean = {
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "my-addin"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "my-addin")
                };

                foreach (string path in pathsToClean)
                {
                    try
                    {
                        if (Directory.Exists(path))
                        {
                            Directory.Delete(path, true);
                            _errorHandler?.LogInfo($"Cleaned up old version directory: {path}");
                        }
                    }
                    catch (Exception ex)
                    {
                        _errorHandler?.LogError(ex, $"Failed to clean directory {path}");
                    }
                }
            }
            catch (Exception ex)
            {
                _errorHandler?.LogError(ex, "Error during old version cleanup");
            }
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }

        /// <summary>
        /// Get the task pane control instance for accessing notification system
        /// </summary>
        /// <returns>TaskPaneControl instance or null if not available</returns>
        public TaskPaneControl GetTaskPaneControl()
        {
            return _taskPaneInstance?.GetTaskPaneControl();
        }

        #endregion
    }
}