using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using SpecHelper.Models;
using SpecHelper.Services;
using SpecHelper.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper
{
    [ComVisible(true)]
    [Guid("A19845E6-5F24-4B78-8316-D4E03C1247AA")]
    [ProgId("SpecHelper.AddIn")]
    public class AddIn : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        private static readonly string LogFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "SpecHelper", "addin_debug.log"
        );

        public static void Log(string message)
        {
            try
            {
                var dir = Path.GetDirectoryName(LogFile);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.AppendAllText(LogFile, $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}] {message}\r\n");
            }
            catch { }
        }

        static AddIn()
        {
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                try
                {
                    var requestedName = new System.Reflection.AssemblyName(args.Name).Name;
                    var assemblyDir = System.IO.Path.GetDirectoryName(typeof(AddIn).Assembly.Location);
                    if (!string.IsNullOrEmpty(assemblyDir))
                    {
                        var candidateFile = System.IO.Path.Combine(assemblyDir, requestedName + ".dll");
                        if (System.IO.File.Exists(candidateFile))
                        {
                            return System.Reflection.Assembly.LoadFrom(candidateFile);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Log($"AssemblyResolve error for {args.Name}: {ex.Message}");
                }
                return null;
            };
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        private Excel.Application _excelApp;
        private readonly Dictionary<int, CustomTaskPane> _taskPanes = new Dictionary<int, CustomTaskPane>();
        private readonly Dictionary<int, SpecPaneControl> _paneControls = new Dictionary<int, SpecPaneControl>();
        private CatalogStore _catalogStore;
        private Form _floatingForm;
        private SpecPaneControl _floatingPaneControl;
        private ICTPFactory _ctpFactory;
        private IRibbonUI _ribbon;
        private WindowsFormsSynchronizationContext _uiContext;
        private CancellationTokenSource _shutdownCts;
        private bool _eventsSubscribed;

        public int TrackedPaneCount => _taskPanes.Count;
        public CatalogStore SharedCatalogStore => _catalogStore;

        private static void ReleaseComObjectSafe(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try { Marshal.ReleaseComObject(comObj); } catch { }
            }
        }

        private void EnsureUiContext()
        {
            if (_shutdownCts == null)
            {
                _shutdownCts = new CancellationTokenSource();
            }

            if (_uiContext == null)
            {
                _uiContext = new WindowsFormsSynchronizationContext();
            }
        }

        private void EnsureCatalogStore()
        {
            if (_catalogStore == null || _catalogStore.IsDisposed)
            {
                _catalogStore = new CatalogStore();
                _catalogStore.EnsureInitialized();
            }
        }

        private void SubscribeExcelEvents()
        {
            if (_eventsSubscribed || _excelApp == null)
            {
                return;
            }

            try
            {
                var events = (Excel.AppEvents_Event)_excelApp;
                events.WindowActivate += OnExcelWindowActivate;
                events.WorkbookBeforeClose += OnExcelWorkbookBeforeClose;
                _eventsSubscribed = true;
            }
            catch (Exception ex)
            {
                Log($"Failed to subscribe Excel events: {ex.Message}");
            }
        }

        private void UnsubscribeExcelEvents()
        {
            if (!_eventsSubscribed || _excelApp == null)
            {
                return;
            }

            try
            {
                var events = (Excel.AppEvents_Event)_excelApp;
                events.WindowActivate -= OnExcelWindowActivate;
                events.WorkbookBeforeClose -= OnExcelWorkbookBeforeClose;
            }
            catch { }
            finally
            {
                _eventsSubscribed = false;
            }
        }

        private void OnExcelWindowActivate(Excel.Workbook wb, Excel.Window wn)
        {
            CleanupClosedWindowPanes();
        }

        private void OnExcelWorkbookBeforeClose(Excel.Workbook wb, ref bool cancel)
        {
            CleanupClosedWindowPanes();

            if (cancel || _excelApp == null)
            {
                return;
            }

            // Если закрывается последняя видимая книга пользователя — закрываем скрытую книгу шаблонов
            if (TemplateService.IsBackgroundWorkbookOpen)
            {
                Excel.Workbooks workbooks = null;
                try
                {
                    workbooks = _excelApp.Workbooks;
                    int visibleUserWorkbooks = 0;
                    int count = workbooks.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        Excel.Workbook book = null;
                        try
                        {
                            book = workbooks[i];
                            if (book != null && !TemplateService.IsBackgroundWorkbook(book))
                            {
                                visibleUserWorkbooks++;
                            }
                        }
                        finally
                        {
                            ReleaseComObjectSafe(book);
                        }
                    }

                    if (visibleUserWorkbooks <= 1)
                    {
                        Log("Last visible workbook is closing; closing background template workbook.");
                        TemplateService.CloseBackgroundWorkbook();
                    }
                }
                catch (Exception ex)
                {
                    Log($"OnExcelWorkbookBeforeClose check failed: {ex.Message}");
                }
                finally
                {
                    ReleaseComObjectSafe(workbooks);
                }
            }
        }

        public int CleanupClosedWindowPanes()
        {
            int cleaned = 0;
            var allKeys = _taskPanes.Keys.Union(_paneControls.Keys).ToList();

            foreach (int hwnd in allKeys)
            {
                bool alive = false;
                if (IsWindow(new IntPtr(hwnd)))
                {
                    if (_taskPanes.TryGetValue(hwnd, out var pane))
                    {
                        object paneWindow = null;
                        try
                        {
                            paneWindow = pane?.Window;
                            alive = paneWindow != null;
                        }
                        catch
                        {
                            alive = false;
                        }
                        finally
                        {
                            ReleaseComObjectSafe(paneWindow);
                        }
                    }
                }

                if (!alive)
                {
                    if (_paneControls.TryGetValue(hwnd, out var ctrl))
                    {
                        _paneControls.Remove(hwnd);
                        try { ctrl?.Dispose(); } catch { }
                    }

                    if (_taskPanes.TryGetValue(hwnd, out var pane))
                    {
                        _taskPanes.Remove(hwnd);
                        try { pane.Visible = false; } catch { }
                        ReleaseComObjectSafe(pane);
                    }

                    cleaned++;
                    Log($"Cleaned up closed window task pane for Hwnd={hwnd}");
                }
            }

            return cleaned;
        }

        #region IDTExtensibility2 Members

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            Log("OnConnection start");
            _excelApp = (Excel.Application)Application;
            EnsureUiContext();
            EnsureCatalogStore();
            SubscribeExcelEvents();
            Log("OnConnection completed");
        }

        public void OnStartupComplete(ref Array custom)
        {
            Log("OnStartupComplete start");
            EnsureUiContext();
            EnsureCatalogStore();
            SubscribeExcelEvents();
            UpdateService.CheckForUpdatesAsync(_excelApp, _uiContext, _shutdownCts.Token);
            Log("OnStartupComplete end");
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Log("OnDisconnection");
            try { _shutdownCts?.Cancel(); } catch { }
            try { _shutdownCts?.Dispose(); } catch { }
            _shutdownCts = null;

            UnsubscribeExcelEvents();

            try { TemplateService.CloseBackgroundWorkbook(); } catch { }

            foreach (var ctrl in _paneControls.Values)
            {
                try { ctrl?.Dispose(); } catch { }
            }
            _paneControls.Clear();

            foreach (var pane in _taskPanes.Values)
            {
                try { pane.Visible = false; } catch { }
                ReleaseComObjectSafe(pane);
            }
            _taskPanes.Clear();

            if (_floatingForm != null && !_floatingForm.IsDisposed)
            {
                try { _floatingForm.Close(); _floatingForm.Dispose(); } catch { }
                _floatingForm = null;
            }

            _floatingPaneControl?.Dispose();
            _floatingPaneControl = null;

            try { _catalogStore?.Dispose(); } catch { }
            _catalogStore = null;

            ReleaseComObjectSafe(_ctpFactory);
            _ctpFactory = null;
            ReleaseComObjectSafe(_ribbon);
            _ribbon = null;

            _excelApp = null;

            try { _uiContext?.Dispose(); } catch { }
            _uiContext = null;
        }

        public void OnBeginShutdown(ref Array custom)
        {
            Log("OnBeginShutdown");
            try { _shutdownCts?.Cancel(); } catch { }
            try { TemplateService.CloseBackgroundWorkbook(); } catch { }
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        #endregion

        #region ICustomTaskPaneConsumer Members

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            Log("CTPFactoryAvailable received (on-demand mode)");
            _ctpFactory = CTPFactoryInst;
        }

        private void CreateAndShowPaneForActiveWindow()
        {
            if (_excelApp == null) return;

            CleanupClosedWindowPanes();
            EnsureCatalogStore();

            Excel.Window activeWindow = null;
            try
            {
                activeWindow = _excelApp.ActiveWindow;
                if (activeWindow == null)
                {
                    Log("ActiveWindow is null. Switching to fallback floating window.");
                    CreateOrShowFloatingWindow();
                    return;
                }

                int hwnd = activeWindow.Hwnd;

                if (_ctpFactory != null)
                {
                    try
                    {
                        Log($"Creating CustomTaskPane for active window Hwnd={hwnd}...");
                        CustomTaskPane pane = _ctpFactory.CreateCTP(
                            "SpecHelper.UI.SpecPaneControl",
                            "Справочник спецификаций",
                            activeWindow
                        );
                        Log("CreateCTP succeeded!");

                        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                        pane.DockPositionRestrict = MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNone;

                        try
                        {
                            pane.Width = 560;
                        }
                        catch (Exception wEx)
                        {
                            Log($"Width set error: {wEx.Message}");
                        }

                        SpecPaneControl control = pane.ContentControl as SpecPaneControl;
                        if (control != null)
                        {
                            Log("Initializing SpecPaneControl in CustomTaskPane...");
                            control.Initialize(_excelApp, pane, _catalogStore);
                            Log("SpecPaneControl initialized successfully");
                        }

                        pane.DockPositionStateChange += (CustomTaskPane ctp) =>
                        {
                            try
                            {
                                if (ctp.DockPosition == MsoCTPDockPosition.msoCTPDockPositionRight ||
                                    ctp.DockPosition == MsoCTPDockPosition.msoCTPDockPositionLeft)
                                {
                                    try { ctp.Width = 560; } catch { }
                                }
                                else if (ctp.DockPosition == MsoCTPDockPosition.msoCTPDockPositionBottom ||
                                         ctp.DockPosition == MsoCTPDockPosition.msoCTPDockPositionTop)
                                {
                                    try { ctp.Height = 360; } catch { }
                                }

                                control?.OnDockPositionChanged();
                            }
                            catch { }
                        };

                        _taskPanes[hwnd] = pane;
                        _paneControls[hwnd] = control;

                        pane.Visible = true;
                        Log($"CustomTaskPane visible is now true for Hwnd={hwnd}");
                        return;
                    }
                    catch (Exception ex)
                    {
                        Log($"CreateCTP failed or blocked by policy: {ex.Message}. Switching to fallback floating window.");
                        if (_paneControls.TryGetValue(hwnd, out var oldCtrl))
                        {
                            _paneControls.Remove(hwnd);
                            try { oldCtrl?.Dispose(); } catch { }
                        }
                        if (_taskPanes.TryGetValue(hwnd, out var oldPane))
                        {
                            _taskPanes.Remove(hwnd);
                            ReleaseComObjectSafe(oldPane);
                        }
                    }
                }
                else
                {
                    Log("CTPFactory is null. Switching to fallback floating window.");
                }
            }
            finally
            {
                ReleaseComObjectSafe(activeWindow);
            }

            CreateOrShowFloatingWindow();
        }

        private void CreateOrShowFloatingWindow()
        {
            try
            {
                if (_floatingForm == null || _floatingForm.IsDisposed)
                {
                    Log("Creating fallback floating window (Form TopMost)...");
                    _floatingForm = new Form
                    {
                        Text = "Справочник спецификаций",
                        Width = 580,
                        Height = 720,
                        MinimumSize = new System.Drawing.Size(350, 400),
                        StartPosition = FormStartPosition.CenterScreen,
                        TopMost = true,
                        ShowIcon = false
                    };

                    _floatingPaneControl = new SpecPaneControl
                    {
                        Dock = DockStyle.Fill
                    };
                    _floatingForm.Controls.Add(_floatingPaneControl);

                    _floatingForm.FormClosing += (s, e) =>
                    {
                        if (e.CloseReason == CloseReason.UserClosing)
                        {
                            e.Cancel = true;
                            _floatingForm.Hide();
                        }
                    };

                    if (_excelApp != null)
                    {
                        EnsureCatalogStore();
                        _floatingPaneControl.Initialize(_excelApp, null, _catalogStore);
                    }
                    Log("Fallback floating window created successfully.");
                }

                if (!_floatingForm.Visible)
                {
                    _floatingForm.Show();
                }
                _floatingForm.BringToFront();
            }
            catch (Exception ex)
            {
                Log($"Error in CreateOrShowFloatingWindow: {ex.Message}");
            }
        }

        private void ReloadAllOpenCatalogs()
        {
            CleanupClosedWindowPanes();
            EnsureCatalogStore();
            _ = _catalogStore.ReloadAllAsync(_shutdownCts?.Token ?? CancellationToken.None);
        }

        #endregion

        #region IRibbonExtensibility Members

        public string GetCustomUI(string RibbonID)
        {
            Log($"GetCustomUI requested for {RibbonID}");
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""tabSpecHelper"" label=""Спецификация"">
        <group id=""grpSpecHelper"" label=""Справочник БД"">
          <button id=""btnTogglePane"" label=""Справочник БД"" size=""large"" onAction=""OnTogglePaneClicked"" imageMso=""TableInsert"" supertip=""Открыть или скрыть боковую панель справочника"" />
          <separator id=""sep1"" />
          <button id=""btnRefresh"" label=""Обновить базы"" size=""normal"" onAction=""OnRefreshClicked"" imageMso=""Refresh"" supertip=""Перечитать файлы баз данных с диска"" />
          <button id=""btnSettings"" label=""Настройки"" size=""normal"" onAction=""OnSettingsClicked"" imageMso=""ServerSettings"" supertip=""Настроить пути к файлам баз данных"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnRibbonLoad(IRibbonUI ribbonUI)
        {
            Log("OnRibbonLoad");
            _ribbon = ribbonUI;
        }

        public void OnTogglePaneClicked(IRibbonControl control)
        {
            Log("OnTogglePaneClicked");
            TogglePane();
        }

        public void OnRefreshClicked(IRibbonControl control)
        {
            Log("OnRefreshClicked");
            ReloadAllOpenCatalogs();
        }

        public void OnSettingsClicked(IRibbonControl control)
        {
            Log("OnSettingsClicked");
            CleanupClosedWindowPanes();
            EnsureCatalogStore();
            var config = _catalogStore.Config;
            using (var form = new SettingsForm(config))
            {
                if (form.ShowDialog() == DialogResult.OK)
                {
                    _ = _catalogStore.UpdateConfigAsync(form.CurrentConfig, reloadAll: true, _shutdownCts?.Token ?? CancellationToken.None);
                }
            }
        }

        public void TogglePane()
        {
            try
            {
                CleanupClosedWindowPanes();

                if (_excelApp != null)
                {
                    Excel.Window activeWindow = null;
                    int hwnd = 0;
                    bool hasActiveWindow = false;
                    try
                    {
                        activeWindow = _excelApp.ActiveWindow;
                        if (activeWindow != null)
                        {
                            hwnd = activeWindow.Hwnd;
                            hasActiveWindow = true;
                        }
                    }
                    finally
                    {
                        ReleaseComObjectSafe(activeWindow);
                    }

                    if (hasActiveWindow)
                    {
                        if (_taskPanes.TryGetValue(hwnd, out CustomTaskPane existingPane))
                        {
                            try
                            {
                                existingPane.Visible = !existingPane.Visible;
                                Log($"TogglePane: Hwnd={hwnd}, CTP visible now {existingPane.Visible}");
                                return;
                            }
                            catch
                            {
                                if (_paneControls.TryGetValue(hwnd, out var deadCtrl))
                                {
                                    _paneControls.Remove(hwnd);
                                    try { deadCtrl?.Dispose(); } catch { }
                                }
                                _taskPanes.Remove(hwnd);
                                ReleaseComObjectSafe(existingPane);
                            }
                        }

                        CreateAndShowPaneForActiveWindow();
                        return;
                    }
                }

                if (_floatingForm != null && !_floatingForm.IsDisposed)
                {
                    if (_floatingForm.Visible)
                    {
                        _floatingForm.Hide();
                    }
                    else
                    {
                        _floatingForm.Show();
                        _floatingForm.BringToFront();
                    }
                    Log($"TogglePane: Floating form visible now {_floatingForm.Visible}");
                }
                else
                {
                    CreateOrShowFloatingWindow();
                }
            }
            catch (Exception ex)
            {
                Log($"TogglePane error: {ex.Message}");
            }
        }

        #endregion
    }
}
