using System;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Office.Core;
using SpecHelper.Models;
using SpecHelper.Services;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.UI
{
    [ComVisible(true)]
    [Guid("D86F2C74-3208-4CE0-A4F7-1B8C512F9E82")]
    [ProgId("SpecHelper.UI.SpecPaneControl")]
    public class SpecPaneControl : UserControl
    {
        private const int ConfigSaveDebounceMs = 500;

        public Excel.Application ExcelApp { get; set; }
        public CustomTaskPane TaskPane { get; set; }
        public event Action HotkeyToggleRequested;

        private PluginConfig _config;
        private CatalogStore _store;
        private bool _ownsStore;

        private TabControl tabCatalogs;
        private TabPage tabMaterials;
        private TabPage tabHardware;
        private TabPage tabComponents;
        private TabPage tabTemplates;
        private TabPage tabTechProcesses;

        private CatalogTabControl _catalogTab;
        private TemplatesTabControl _templatesTab;
        private TechProcessesTabControl _tpTab;

        internal CatalogTabControl CatalogTab => _catalogTab;
        internal TemplatesTabControl TemplatesTab => _templatesTab;
        internal TechProcessesTabControl TechProcessesTab => _tpTab;

        private bool _isUpdatingUi;
        private bool _isApplyingLayout;
        private bool _configDirty;
        private bool _pendingCatalogViewRefresh;
        private System.Windows.Forms.Timer _configSaveTimer;
        private Action<PluginConfig> _saveConfigAction = ConfigManager.Save;
        private CancellationTokenSource _disposeCts = new CancellationTokenSource();

        public SpecPaneControl()
        {
            InitializeComponent();
        }

        private CancellationToken GetDisposeToken()
        {
            var cts = _disposeCts;
            if (cts == null)
            {
                return new CancellationToken(canceled: true);
            }

            try
            {
                return cts.Token;
            }
            catch (ObjectDisposedException)
            {
                return new CancellationToken(canceled: true);
            }
        }

        private void RunOnUi(Action action, bool markPendingIfNoHandle = false)
        {
            if (action == null || this.IsDisposed)
            {
                return;
            }

            if (!this.IsHandleCreated)
            {
                if (markPendingIfNoHandle)
                {
                    _pendingCatalogViewRefresh = true;
                }
                return;
            }

            UiHelpers.RunOnUi(this, action);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_pendingCatalogViewRefresh && _store != null && _store.IsLoaded)
            {
                _pendingCatalogViewRefresh = false;
                ApplyCatalogsReloadedUi();
            }
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            this.Size = new Size(500, 700);
            this.BackColor = Color.FromArgb(240, 243, 246);
            this.ForeColor = Color.FromArgb(20, 20, 20);

            _configSaveTimer = new System.Windows.Forms.Timer { Interval = ConfigSaveDebounceMs };
            _configSaveTimer.Tick += (s, e) => FlushPendingConfigSave();

            this.SizeChanged += (s, e) =>
            {
                if (_isApplyingLayout || _isUpdatingUi || _config == null || !this.IsHandleCreated)
                {
                    return;
                }
                CapturePaneSizeToConfig();
            };

            tabCatalogs = new TabControl
            {
                Dock = DockStyle.Top,
                Height = 30,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular)
            };
            tabMaterials = new TabPage("Материалы");
            tabHardware = new TabPage("Метизы и крепеж");
            tabComponents = new TabPage("Комплектующие");
            tabTemplates = new TabPage("Шаблоны");
            tabTechProcesses = new TabPage("ТП");

            tabCatalogs.TabPages.AddRange(new TabPage[] { tabMaterials, tabHardware, tabComponents, tabTemplates, tabTechProcesses });
            tabCatalogs.SelectedIndexChanged += TabCatalogs_SelectedIndexChanged;

            _catalogTab = new CatalogTabControl
            {
                Dock = DockStyle.Fill,
                Visible = true
            };
            _catalogTab.RefreshRequested += ReloadAllCatalogs;
            _catalogTab.SettingsRequested += OpenSettingsDialog;
            _catalogTab.DockToggleRequested += BtnDockToggle_Click;
            _catalogTab.ConfigChanged += ScheduleConfigSave;

            _templatesTab = new TemplatesTabControl
            {
                Dock = DockStyle.Fill,
                Visible = false
            };
            _templatesTab.SettingsRequested += OpenSettingsDialog;

            _tpTab = new TechProcessesTabControl
            {
                Dock = DockStyle.Fill,
                Visible = false
            };
            _tpTab.SettingsRequested += OpenSettingsDialog;
            _tpTab.ConfigChanged += ScheduleConfigSave;

            // Z-order: tabCatalogs (Dock.Top) добавляется последним, чтобы всегда оставаться сверху
            this.Controls.Add(_tpTab);
            this.Controls.Add(_templatesTab);
            this.Controls.Add(_catalogTab);
            this.Controls.Add(tabCatalogs);

            this.ResumeLayout(false);
            this.PerformLayout();
        }

        public void Initialize(Excel.Application excelApp, CustomTaskPane taskPane = null, CatalogStore store = null)
        {
            ExcelApp = excelApp;
            TaskPane = taskPane;

            DetachStore();
            if (store != null)
            {
                _store = store;
                _ownsStore = false;
            }
            else
            {
                _store = new CatalogStore();
                _ownsStore = true;
            }

            _store.EnsureInitialized();
            _config = _store.Config;

            bool prevUpdating = _isUpdatingUi;
            bool prevApplying = _isApplyingLayout;
            _isUpdatingUi = true;
            _isApplyingLayout = true;
            try
            {
                _catalogTab.BindContext(() => ExcelApp, _store, _config);
                _templatesTab.BindContext(() => ExcelApp, _config);
                _tpTab.BindContext(() => ExcelApp, _config);

                try
                {
                    AdaptOrientation();
                }
                catch { }

                _catalogTab.ApplyInitialLayoutState(_config, taskPane != null, GetDockButtonText());
                _catalogTab.SetCatalogType(CurrentCatalogType, clearSearch: false);
            }
            finally
            {
                _isUpdatingUi = prevUpdating;
                _isApplyingLayout = prevApplying;
            }

            _store.DatabaseFileChanged += Store_DatabaseFileChanged;
            _store.ConfigUpdated += Store_ConfigUpdated;
            _store.CatalogsReloaded += Store_CatalogsReloaded;

            if (_store.IsLoaded)
            {
                _catalogTab.RefreshView();
            }
            else
            {
                _catalogTab.SetStatusMessage("Загрузка баз данных...", isError: false);
                _ = _store.EnsureLoadedAsync(GetDisposeToken());
            }
        }

        private void DetachStore()
        {
            if (_store == null)
            {
                return;
            }

            _store.DatabaseFileChanged -= Store_DatabaseFileChanged;
            _store.ConfigUpdated -= Store_ConfigUpdated;
            _store.CatalogsReloaded -= Store_CatalogsReloaded;

            if (_ownsStore)
            {
                _store.Dispose();
            }

            _store = null;
            _ownsStore = false;
        }

        private bool IsCatalogTabActive =>
            tabCatalogs.SelectedTab == null ||
            tabCatalogs.SelectedTab == tabMaterials ||
            tabCatalogs.SelectedTab == tabHardware ||
            tabCatalogs.SelectedTab == tabComponents;

        private CatalogType CurrentCatalogType
        {
            get
            {
                if (tabCatalogs.SelectedTab == null || tabCatalogs.SelectedTab == tabMaterials) return CatalogType.Materials;
                if (tabCatalogs.SelectedTab == tabHardware) return CatalogType.Hardware;
                return CatalogType.Components;
            }
        }

        private void TabCatalogs_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabCatalogs.SelectedTab == tabTemplates)
            {
                _catalogTab.Visible = false;
                _tpTab.Visible = false;
                _templatesTab.Visible = true;
                _templatesTab.BringToFront();
                _templatesTab.OnTabActivated();
            }
            else if (tabCatalogs.SelectedTab == tabTechProcesses)
            {
                _catalogTab.Visible = false;
                _templatesTab.Visible = false;
                _tpTab.Visible = true;
                _tpTab.BringToFront();
                _tpTab.ReloadTechProcesses();
            }
            else
            {
                _templatesTab.Visible = false;
                _tpTab.Visible = false;
                _catalogTab.Visible = true;
                _catalogTab.BringToFront();
                _catalogTab.SetCatalogType(CurrentCatalogType, clearSearch: true);
            }
        }

        private void ScheduleConfigSave()
        {
            if (_config == null)
            {
                return;
            }

            _configDirty = true;
            if (_configSaveTimer != null)
            {
                _configSaveTimer.Stop();
                _configSaveTimer.Start();
            }
        }

        internal void FlushPendingConfigSave()
        {
            if (_configSaveTimer != null && _configSaveTimer.Enabled)
            {
                _configSaveTimer.Stop();
            }

            if (_configDirty && _config != null)
            {
                _configDirty = false;
                try
                {
                    _saveConfigAction?.Invoke(_config);
                }
                catch { }
            }
        }

        private void CapturePaneSizeToConfig()
        {
            if (_config == null)
            {
                return;
            }

            bool changed = false;
            try
            {
                if (TaskPane != null)
                {
                    if (TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionBottom ||
                        TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionTop)
                    {
                        int h = ConfigManager.ClampPaneHeight(TaskPane.Height);
                        if (_config.WindowHeight != h)
                        {
                            _config.WindowHeight = h;
                            changed = true;
                        }
                    }
                    else
                    {
                        int w = ConfigManager.ClampPaneWidth(TaskPane.Width);
                        if (_config.WindowWidth != w)
                        {
                            _config.WindowWidth = w;
                            changed = true;
                        }
                    }
                }
                else
                {
                    Form hostForm = this.FindForm();
                    if (hostForm != null && hostForm.Width > 0)
                    {
                        int w = ConfigManager.ClampPaneWidth(hostForm.Width);
                        if (_config.WindowWidth != w)
                        {
                            _config.WindowWidth = w;
                            changed = true;
                        }
                    }
                }
            }
            catch { }

            if (changed)
            {
                ScheduleConfigSave();
            }
        }

        private void AdaptOrientation()
        {
            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                Orientation targetOrientation = Orientation.Horizontal;
                if (TaskPane != null &&
                    (TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionBottom ||
                     TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionTop))
                {
                    targetOrientation = Orientation.Vertical;
                }

                _catalogTab?.SetOrientation(targetOrientation);
                _tpTab?.SetOrientation(targetOrientation);
            }
            catch { }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        private string GetDockButtonText()
        {
            if (TaskPane == null)
            {
                return "Закрепить внизу";
            }

            return (TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionBottom ||
                    TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionTop)
                ? "Закрепить справа"
                : "Закрепить внизу";
        }

        public void OnDockPositionChanged()
        {
            if (TaskPane != null && _config != null)
            {
                string dockName = ConfigManager.NormalizeDockPosition(
                    TaskPane.DockPosition.ToString().Replace("msoCTPDockPosition", ""));
                if (!string.Equals(_config.DockPosition, dockName, StringComparison.OrdinalIgnoreCase))
                {
                    _config.DockPosition = dockName;
                    ScheduleConfigSave();
                }
            }

            AdaptOrientation();
            _catalogTab?.UpdateDockButton(TaskPane != null, GetDockButtonText());
        }

        private void BtnDockToggle_Click()
        {
            if (TaskPane == null)
            {
                return;
            }

            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                if (TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionBottom ||
                    TaskPane.DockPosition == MsoCTPDockPosition.msoCTPDockPositionTop)
                {
                    TaskPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                    try { TaskPane.Width = ConfigManager.ClampPaneWidth(_config?.WindowWidth ?? 0); } catch { }
                    if (_config != null && !string.Equals(_config.DockPosition, "Right", StringComparison.OrdinalIgnoreCase))
                    {
                        _config.DockPosition = "Right";
                        ScheduleConfigSave();
                    }
                }
                else
                {
                    TaskPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionBottom;
                    try { TaskPane.Height = ConfigManager.ClampPaneHeight(_config?.WindowHeight ?? 0); } catch { }
                    if (_config != null && !string.Equals(_config.DockPosition, "Bottom", StringComparison.OrdinalIgnoreCase))
                    {
                        _config.DockPosition = "Bottom";
                        ScheduleConfigSave();
                    }
                }

                AdaptOrientation();
                _catalogTab?.UpdateDockButton(true, GetDockButtonText());
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[SpecPaneControl] Ошибка смены Dock: {ex.Message}");
            }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        public void ReloadAllCatalogs()
        {
            try
            {
                if (_store == null)
                {
                    return;
                }

                _catalogTab?.SetStatusMessage("Чтение баз данных...", isError: false);
                _ = _store.ReloadAllAsync(GetDisposeToken());
            }
            catch (Exception ex)
            {
                _catalogTab?.SetStatusMessage($"Ошибка загрузки: {ex.Message}", isError: true);
            }
        }

        public void FocusActiveSearchBox()
        {
            if (tabCatalogs?.SelectedTab == tabTemplates)
            {
                _templatesTab?.FocusSearchBox();
            }
            else if (tabCatalogs?.SelectedTab == tabTechProcesses)
            {
                _tpTab?.FocusSearchBox();
            }
            else
            {
                _catalogTab?.FocusSearchBox();
            }
        }

        private void RefreshActiveTab()
        {
            if (tabCatalogs?.SelectedTab == tabTemplates)
            {
                _templatesTab?.RefreshTemplatesSafely();
            }
            else if (tabCatalogs?.SelectedTab == tabTechProcesses)
            {
                _tpTab?.ReloadTechProcesses();
            }
            else
            {
                ReloadAllCatalogs();
            }
        }

        private void OpenSettingsDialog()
        {
            FlushPendingConfigSave();
            using (var form = new SettingsForm(_config))
            {
                if (form.ShowDialog(this) == DialogResult.OK)
                {
                    _config = form.CurrentConfig;
                    _catalogTab?.UpdateConfig(_config);
                    _templatesTab?.UpdateConfig(_config);
                    _tpTab?.UpdateConfig(_config);

                    if (_store != null)
                    {
                        _ = _store.UpdateConfigAsync(_config, reloadAll: true, GetDisposeToken());
                    }
                    else
                    {
                        ReloadAllCatalogs();
                    }
                }
            }
        }

        private void Store_CatalogsReloaded()
        {
            RunOnUi(ApplyCatalogsReloadedUi, markPendingIfNoHandle: true);
        }

        private void ApplyCatalogsReloadedUi()
        {
            if (IsCatalogTabActive)
            {
                _catalogTab?.SetCatalogType(CurrentCatalogType, clearSearch: false);

                string currentErr = _store?.GetLoadError(CurrentCatalogType);
                var allErrors = _store?.GetAllLoadErrors();
                if (currentErr != null)
                {
                    _catalogTab?.SetStatusMessage(currentErr, isError: true);
                }
                else if (allErrors != null && allErrors.Count > 0)
                {
                    _catalogTab?.SetStatusMessage($"Обновлено с ошибками ({allErrors.Count}): {allErrors.Values.First()}", isError: true);
                }
                else
                {
                    _catalogTab?.SetStatusMessage($"Базы обновлены в {DateTime.Now:HH:mm:ss}", isError: false);
                }
            }
            else if (tabCatalogs.SelectedTab == tabTemplates)
            {
                _templatesTab?.RefreshTemplatesSafely();
            }
            else if (tabCatalogs.SelectedTab == tabTechProcesses)
            {
                _tpTab?.ReloadTechProcesses();
            }
        }

        private void Store_ConfigUpdated(PluginConfig updatedConfig)
        {
            RunOnUi(() =>
            {
                _config = updatedConfig ?? ConfigManager.Load();
                _catalogTab?.UpdateConfig(_config);
                _templatesTab?.UpdateConfig(_config);
                _tpTab?.UpdateConfig(_config);

                if (tabCatalogs.SelectedTab == tabTemplates)
                {
                    _templatesTab?.ReloadTemplates();
                }
                else if (tabCatalogs.SelectedTab == tabTechProcesses)
                {
                    _tpTab?.ReloadTechProcesses();
                }
            });
        }

        private void Store_DatabaseFileChanged(DatabaseKind kind, string filePath)
        {
            RunOnUi(() =>
            {
                if (DatabaseWatcher.TryToCatalogType(kind, out var catalogType))
                {
                    if (IsCatalogTabActive && CurrentCatalogType == catalogType)
                    {
                        _catalogTab?.SetCatalogType(catalogType, clearSearch: false);
                    }

                    _catalogTab?.SetStatusMessage($"Автосинхронизация: {catalogType} обновлена в {DateTime.Now:HH:mm:ss}", isError: false);
                }
                else if (kind == DatabaseKind.Templates)
                {
                    if (tabCatalogs.SelectedTab == tabTemplates)
                    {
                        _templatesTab?.RefreshTemplatesSafely();
                        _templatesTab?.SetStatusMessage($"Автосинхронизация: шаблоны обновлены в {DateTime.Now:HH:mm:ss}", isError: false);
                    }
                    else
                    {
                        TemplateService.CloseBackgroundWorkbook();
                    }
                }
                else if (kind == DatabaseKind.TechProcesses)
                {
                    if (tabCatalogs.SelectedTab == tabTechProcesses)
                    {
                        _tpTab?.ReloadTechProcesses();
                        _tpTab?.SetStatusMessage($"Автосинхронизация: техпроцессы обновлены в {DateTime.Now:HH:mm:ss}", isError: false);
                    }
                }
            });
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F5)
            {
                RefreshActiveTab();
                return true;
            }

            if (keyData == (Keys.Control | Keys.F))
            {
                FocusActiveSearchBox();
                return true;
            }

            if (keyData == (Keys.Control | Keys.Shift | Keys.B))
            {
                var handler = HotkeyToggleRequested;
                if (handler != null)
                {
                    handler.Invoke();
                }
                else if (TaskPane != null)
                {
                    try { TaskPane.Visible = !TaskPane.Visible; } catch { }
                }
                else
                {
                    FocusActiveSearchBox();
                }
                return true;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                FlushPendingConfigSave();

                var configTimer = _configSaveTimer;
                _configSaveTimer = null;
                if (configTimer != null)
                {
                    try { configTimer.Stop(); } catch { }
                    try { configTimer.Dispose(); } catch { }
                }

                var cts = _disposeCts;
                _disposeCts = null;
                if (cts != null)
                {
                    try { cts.Cancel(); } catch { }
                    try { cts.Dispose(); } catch { }
                }

                DetachStore();
                TaskPane = null;
                ExcelApp = null;
            }
            base.Dispose(disposing);
        }
    }
}
