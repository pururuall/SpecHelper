using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using SpecHelper.Models;
using SpecHelper.Services;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.UI
{
    [ComVisible(false)]
    public class CatalogTabControl : UserControl
    {
        private const int SearchDebounceMs = 140;

        public event Action RefreshRequested;
        public event Action SettingsRequested;
        public event Action DockToggleRequested;
        public event Action ConfigChanged;

        private Func<Excel.Application> _getExcelApp;
        private CatalogStore _store;
        private PluginConfig _config;
        private CatalogType _currentCatalogType = CatalogType.Materials;

        private Panel pnlHeader;
        private FlowLayoutPanel flowSearchRow;
        private FlowLayoutPanel flowButtonsRow;
        private Label lblSearch;
        private TextBox txtSearch;
        private Button btnClearSearch;
        private CheckBox chkInFolder;
        private Button btnToggleTree;
        private Button btnRefresh;
        private Button btnSettings;
        private Button btnDockToggle;
        private ToolTip _toolTip;

        private SplitContainer splitContainer;
        private TreeView treeView;
        private DataGridView gridItems;
        private TextBox txtItemDetails;

        private Panel pnlFooter;
        private Label lblStatus;
        private Button btnInsert;

        private bool _isUpdatingUi;
        private bool _isApplyingLayout;
        private Orientation _lastCatalogOrientation = Orientation.Horizontal;
        private int _lastCatalogExtent = -1;
        private System.Windows.Forms.Timer _searchDebounceTimer;

        public CatalogTabControl()
        {
            InitializeComponent();
        }

        internal void BindContext(Func<Excel.Application> getExcelApp, CatalogStore store, PluginConfig config)
        {
            _getExcelApp = getExcelApp;
            _store = store;
            _config = config;
        }

        public void UpdateConfig(PluginConfig config)
        {
            _config = config;
        }

        public void ApplyInitialLayoutState(PluginConfig config, bool dockVisible, string dockButtonText)
        {
            _config = config;
            bool prevUpdating = _isUpdatingUi;
            bool prevApplying = _isApplyingLayout;
            _isUpdatingUi = true;
            _isApplyingLayout = true;
            try
            {
                if (_config != null)
                {
                    SetTreeCollapsed(_config.IsTreeCollapsed, persist: false);
                    chkInFolder.Checked = _config.SearchCurrentFolderOnly;
                }
                UpdateDockButton(dockVisible, dockButtonText);
                ApplyCatalogSplitterFromConfig();
            }
            finally
            {
                _isUpdatingUi = prevUpdating;
                _isApplyingLayout = prevApplying;
            }
        }

        public void SetCatalogType(CatalogType type, bool clearSearch = true)
        {
            _currentCatalogType = type;
            if (clearSearch)
            {
                StopCatalogSearchDebounce();
                bool prevUpdating = _isUpdatingUi;
                _isUpdatingUi = true;
                try
                {
                    txtSearch.Clear();
                }
                finally
                {
                    _isUpdatingUi = prevUpdating;
                }
            }
            RefreshView();
        }

        public void UpdateDockButton(bool visible, string text)
        {
            if (btnDockToggle == null)
            {
                return;
            }

            btnDockToggle.Visible = visible;
            if (!string.IsNullOrEmpty(text))
            {
                btnDockToggle.Text = text;
            }
        }

        public void SetOrientation(Orientation orientation)
        {
            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                splitContainer.Orientation = orientation;
                ApplyCatalogSplitterFromConfig();
            }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        public void ApplyCatalogSplitterFromConfig()
        {
            if (splitContainer == null)
            {
                return;
            }

            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                int target = ConfigManager.GetCatalogSplitterDistance(_config, splitContainer.Orientation);
                UiHelpers.SetSafeSplitterDistance(splitContainer, target);
                _lastCatalogOrientation = splitContainer.Orientation;
                _lastCatalogExtent = splitContainer.Orientation == Orientation.Horizontal
                    ? splitContainer.Height
                    : splitContainer.Width;
            }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        public void RefreshView()
        {
            _isUpdatingUi = true;
            try
            {
                treeView.Nodes.Clear();

                if (_store != null)
                {
                    var catalog = _store.GetCatalog(_currentCatalogType);
                    if (catalog.Root != null)
                    {
                        var rootNode = CreateTreeNode(catalog.Root);
                        treeView.Nodes.Add(rootNode);
                        rootNode.Expand();
                        treeView.SelectedNode = rootNode;
                    }
                }
            }
            finally
            {
                _isUpdatingUi = false;
            }

            ApplyFilter();
        }

        public void ApplyFilter()
        {
            ApplyFilterCore(scopeToSelectedFolderWhenQueryEmpty: false);
        }

        public void SetStatusMessage(string message, bool isError = false)
        {
            UiHelpers.SetStatus(lblStatus, message, isError);
        }

        public void FocusSearchBox()
        {
            if (txtSearch != null)
            {
                txtSearch.Focus();
                txtSearch.SelectAll();
            }
        }

        public void InsertSelectedItem()
        {
            if (gridItems.CurrentRow?.DataBoundItem is CatalogItem selectedItem)
            {
                Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
                var result = ExcelInsertionService.InsertItem(excelApp, selectedItem, _config);
                lblStatus.Text = result.Message;
                if (!result.Success)
                {
                    System.Media.SystemSounds.Beep.Play();
                }
            }
            else
            {
                lblStatus.Text = "Выберите строку в таблице для вставки.";
            }
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            this.BackColor = Color.FromArgb(240, 243, 246);
            this.ForeColor = Color.FromArgb(20, 20, 20);

            // Верхняя панель инструментов
            pnlHeader = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(235, 238, 242),
                Padding = new Padding(4, 4, 4, 4)
            };

            flowSearchRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            lblSearch = new Label
            {
                Text = "Поиск:",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoSize = true,
                Margin = new Padding(4, 7, 2, 2)
            };

            txtSearch = new TextBox
            {
                Width = 180,
                Height = 24,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 15, 15),
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(2, 4, 0, 2)
            };
            txtSearch.TextChanged += (s, e) =>
            {
                if (_isUpdatingUi)
                {
                    return;
                }

                if (string.IsNullOrEmpty(txtSearch.Text))
                {
                    StopCatalogSearchDebounce();
                    ApplyFilter();
                }
                else
                {
                    RestartCatalogSearchDebounce();
                }
            };
            txtSearch.KeyDown += TxtSearch_KeyDown;

            _searchDebounceTimer = new System.Windows.Forms.Timer { Interval = SearchDebounceMs };
            _searchDebounceTimer.Tick += (s, e) =>
            {
                _searchDebounceTimer.Stop();
                ApplyFilter();
            };

            btnClearSearch = UiHelpers.CreateStyledButton("✕", 26, 25);
            btnClearSearch.Font = new Font("Segoe UI", 8F, FontStyle.Bold);
            btnClearSearch.Margin = new Padding(1, 4, 6, 2);
            btnClearSearch.Click += (s, e) => { txtSearch.Clear(); txtSearch.Focus(); };

            chkInFolder = new CheckBox
            {
                Text = "В выбранной папке",
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoSize = true,
                Margin = new Padding(4, 6, 4, 2)
            };
            chkInFolder.CheckedChanged += (s, e) =>
            {
                if (_isUpdatingUi || _isApplyingLayout)
                {
                    return;
                }

                if (_config != null)
                {
                    _config.SearchCurrentFolderOnly = chkInFolder.Checked;
                    ConfigChanged?.Invoke();
                }
                StopCatalogSearchDebounce();
                ApplyFilter();
            };

            flowSearchRow.Controls.AddRange(new Control[] { lblSearch, txtSearch, btnClearSearch, chkInFolder });

            flowButtonsRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 4, 0, 0)
            };

            btnToggleTree = UiHelpers.CreateStyledButton("▲ Скрыть папки", 125, 27);
            btnToggleTree.Click += (s, e) => SetTreeCollapsed(!splitContainer.Panel1Collapsed);

            btnRefresh = UiHelpers.CreateStyledButton("Обновить", 85, 27);
            btnRefresh.Click += (s, e) => RefreshRequested?.Invoke();

            btnSettings = UiHelpers.CreateStyledButton("Настройки", 90, 27);
            btnSettings.Click += (s, e) => SettingsRequested?.Invoke();

            btnDockToggle = UiHelpers.CreateStyledButton("Закрепить внизу", 125, 27);
            btnDockToggle.Click += (s, e) => DockToggleRequested?.Invoke();

            flowButtonsRow.Controls.AddRange(new Control[] { btnToggleTree, btnRefresh, btnSettings, btnDockToggle });

            pnlHeader.Controls.Add(flowButtonsRow);
            pnlHeader.Controls.Add(flowSearchRow);

            _toolTip = new ToolTip();
            _toolTip.SetToolTip(btnToggleTree, "Скрыть или показать дерево папок");
            _toolTip.SetToolTip(btnClearSearch, "Очистить строку поиска");
            _toolTip.SetToolTip(btnRefresh, "Перечитать базы данных с диска");
            _toolTip.SetToolTip(btnSettings, "Открыть окно настроек путей к файлам");
            _toolTip.SetToolTip(btnDockToggle, "Переключить прикрепление панели (справа / снизу листа)");

            // Нижняя панель
            pnlFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 44,
                Padding = new Padding(8, 6, 8, 6),
                BackColor = Color.FromArgb(232, 235, 240)
            };

            btnInsert = new Button
            {
                Text = "Вставить в спецификацию [Enter]",
                Dock = DockStyle.Right,
                Width = 240,
                Height = 32,
                BackColor = Color.FromArgb(16, 124, 65),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnInsert.FlatAppearance.BorderSize = 0;
            btnInsert.Click += (s, e) => InsertSelectedItem();

            lblStatus = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Готово к работе",
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoEllipsis = true
            };

            pnlFooter.Controls.Add(lblStatus);
            pnlFooter.Controls.Add(btnInsert);

            // Центральный SplitContainer
            splitContainer = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterWidth = 6,
                Panel1MinSize = 30,
                Panel2MinSize = 30,
                BackColor = Color.FromArgb(215, 220, 226)
            };
            splitContainer.SplitterMoved += (s, e) =>
            {
                if (_isApplyingLayout || _isUpdatingUi || splitContainer.Panel1Collapsed || _config == null)
                {
                    return;
                }

                int currentExtent = splitContainer.Orientation == Orientation.Horizontal
                    ? splitContainer.Height
                    : splitContainer.Width;
                if (splitContainer.Orientation != _lastCatalogOrientation || currentExtent != _lastCatalogExtent)
                {
                    return;
                }

                if (ConfigManager.SetCatalogSplitterDistance(_config, splitContainer.Orientation, splitContainer.SplitterDistance))
                {
                    ConfigChanged?.Invoke();
                }
            };
            splitContainer.SizeChanged += (s, e) =>
            {
                if (!_isApplyingLayout && !splitContainer.Panel1Collapsed && _config != null)
                {
                    ApplyCatalogSplitterFromConfig();
                }
            };

            treeView = new TreeView
            {
                Dock = DockStyle.Fill,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                ShowLines = true,
                ShowPlusMinus = true,
                FullRowSelect = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 15, 15),
                LineColor = Color.FromArgb(120, 130, 140),
                ItemHeight = 22
            };
            treeView.AfterSelect += TreeView_AfterSelect;
            splitContainer.Panel1.Controls.Add(treeView);

            gridItems = new DataGridView
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AllowUserToResizeColumns = true,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                AutoGenerateColumns = false,
                ShowCellToolTips = true,
                GridColor = Color.FromArgb(220, 225, 232),
                RowTemplate = { Height = 26 },
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                EnableHeadersVisualStyles = false
            };

            UiHelpers.StyleDataGridView(gridItems);

            var colDesig = new DataGridViewTextBoxColumn
            {
                HeaderText = "Обозначение",
                DataPropertyName = "Designation",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 45,
                MinimumWidth = 120,
                SortMode = DataGridViewColumnSortMode.Automatic
            };

            var colName = new DataGridViewTextBoxColumn
            {
                HeaderText = "Наименование",
                DataPropertyName = "Name",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 55,
                MinimumWidth = 140,
                SortMode = DataGridViewColumnSortMode.Automatic
            };

            gridItems.Columns.AddRange(new DataGridViewColumn[] { colDesig, colName });
            gridItems.CellDoubleClick += GridItems_CellDoubleClick;
            gridItems.KeyDown += GridItems_KeyDown;
            gridItems.SelectionChanged += (s, e) => UpdateCatalogItemDetails();
            gridItems.CellToolTipTextNeeded += GridItems_CellToolTipTextNeeded;

            txtItemDetails = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 52,
                Visible = false,
                ReadOnly = true,
                Multiline = true,
                WordWrap = true,
                ScrollBars = ScrollBars.Vertical,
                TabStop = false,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(245, 247, 250),
                ForeColor = Color.FromArgb(25, 30, 38),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
            };

            splitContainer.Panel2.Controls.Add(gridItems);
            splitContainer.Panel2.Controls.Add(txtItemDetails);

            // Z-order для корректного Docking
            this.Controls.Add(splitContainer);
            this.Controls.Add(pnlHeader);
            this.Controls.Add(pnlFooter);

            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private TreeNode CreateTreeNode(CatalogNode catalogNode)
        {
            int count = catalogNode.TotalItemCount;
            string label = count > 0 ? $"{catalogNode.Name} [{count}]" : catalogNode.Name;
            var treeNode = new TreeNode(label) { Tag = catalogNode };

            foreach (var child in catalogNode.Children)
            {
                treeNode.Nodes.Add(CreateTreeNode(child));
            }

            return treeNode;
        }

        private void RestartCatalogSearchDebounce()
        {
            if (_searchDebounceTimer == null)
            {
                return;
            }

            _searchDebounceTimer.Stop();
            _searchDebounceTimer.Start();
        }

        private void StopCatalogSearchDebounce()
        {
            if (_searchDebounceTimer != null && _searchDebounceTimer.Enabled)
            {
                _searchDebounceTimer.Stop();
            }
        }

        private void ApplyFilterCore(bool scopeToSelectedFolderWhenQueryEmpty)
        {
            if (_isUpdatingUi)
            {
                return;
            }

            StopCatalogSearchDebounce();

            var allItems = _store != null ? _store.GetCatalog(_currentCatalogType).Items : null;
            string loadError = _store?.GetLoadError(_currentCatalogType);
            if (allItems == null)
            {
                gridItems.DataSource = null;
                UpdateCatalogItemDetails();
                if (loadError != null)
                {
                    UiHelpers.SetStatus(lblStatus, loadError, isError: true);
                }
                else
                {
                    UiHelpers.SetStatus(lblStatus, "База пуста или файл не выбран в настройках.", isError: false);
                }
                return;
            }

            CatalogNode selectedFolder = treeView.SelectedNode?.Tag as CatalogNode;
            string query = txtSearch.Text.Trim();
            bool useFolderScope = selectedFolder != null &&
                (chkInFolder.Checked || (scopeToSelectedFolderWhenQueryEmpty && string.IsNullOrEmpty(query)));

            IEnumerable<CatalogItem> candidateItems = useFolderScope
                ? selectedFolder.GetAllItems()
                : allItems;

            var resultList = CatalogSearchEngine.FilterCatalogItems(candidateItems, query);
            UiHelpers.BindSortableData(gridItems, resultList);
            if (loadError != null)
            {
                UiHelpers.SetStatus(lblStatus, $"{loadError} (показан кэш: {resultList.Count})", isError: true);
            }
            else if (useFolderScope)
            {
                UiHelpers.SetStatus(lblStatus, $"Папка: {selectedFolder.Name} | Позиций: {resultList.Count}", isError: false);
            }
            else
            {
                UiHelpers.SetStatus(lblStatus, $"Найдено: {resultList.Count} из {allItems.Count}", isError: false);
            }

            UpdateCatalogItemDetails();
        }

        private void TreeView_AfterSelect(object sender, TreeViewEventArgs e)
        {
            if (_isUpdatingUi)
            {
                return;
            }

            if (e.Node?.Tag is CatalogNode)
            {
                if (chkInFolder.Checked || string.IsNullOrWhiteSpace(txtSearch.Text))
                {
                    ApplyFilterCore(scopeToSelectedFolderWhenQueryEmpty: true);
                }
            }
        }

        private void SetTreeCollapsed(bool collapsed, bool persist = true)
        {
            splitContainer.Panel1Collapsed = collapsed;
            btnToggleTree.Text = collapsed ? "▼ Показать папки" : "▲ Скрыть папки";

            if (persist && _config != null && _config.IsTreeCollapsed != collapsed)
            {
                _config.IsTreeCollapsed = collapsed;
                ConfigChanged?.Invoke();
            }
        }

        private void UpdateCatalogItemDetails()
        {
            if (txtItemDetails == null)
            {
                return;
            }

            if (gridItems.CurrentRow?.DataBoundItem is CatalogItem item &&
                item.ExtraColumns != null &&
                item.ExtraColumns.Count > 0)
            {
                txtItemDetails.Text = CatalogSearchEngine.FormatCatalogItemDetails(item);
                txtItemDetails.Visible = true;
            }
            else
            {
                txtItemDetails.Text = string.Empty;
                txtItemDetails.Visible = false;
            }
        }

        private void GridItems_CellToolTipTextNeeded(object sender, DataGridViewCellToolTipTextNeededEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= gridItems.Rows.Count)
            {
                return;
            }

            if (gridItems.Rows[e.RowIndex].DataBoundItem is CatalogItem item)
            {
                e.ToolTipText = CatalogSearchEngine.FormatCatalogItemDetails(item);
            }
        }

        private void GridItems_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            InsertSelectedItem();
        }

        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down)
            {
                StopCatalogSearchDebounce();
                ApplyFilter();
                if (gridItems.Rows.Count > 0)
                {
                    if (gridItems.CurrentRow == null)
                    {
                        gridItems.CurrentCell = gridItems.Rows[0].Cells[0];
                    }
                    gridItems.Focus();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Enter)
            {
                StopCatalogSearchDebounce();
                ApplyFilter();
                if (gridItems.Rows.Count > 0)
                {
                    if (gridItems.CurrentRow == null)
                    {
                        gridItems.CurrentCell = gridItems.Rows[0].Cells[0];
                    }
                    InsertSelectedItem();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape && !string.IsNullOrEmpty(txtSearch.Text))
            {
                txtSearch.Clear();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void GridItems_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                InsertSelectedItem();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                FocusSearchBox();
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                var debounceTimer = _searchDebounceTimer;
                _searchDebounceTimer = null;
                if (debounceTimer != null)
                {
                    try { debounceTimer.Stop(); } catch { }
                    try { debounceTimer.Dispose(); } catch { }
                }

                var tip = _toolTip;
                _toolTip = null;
                if (tip != null)
                {
                    try { tip.Dispose(); } catch { }
                }

                _store = null;
                _getExcelApp = null;
            }
            base.Dispose(disposing);
        }
    }
}
