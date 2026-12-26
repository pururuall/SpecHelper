using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using SpecHelper.Models;
using SpecHelper.Services;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.UI
{
    [ComVisible(false)]
    public class TechProcessesTabControl : UserControl
    {
        public event Action SettingsRequested;
        public event Action ConfigChanged;

        private Func<Excel.Application> _getExcelApp;
        private PluginConfig _config;

        private Panel pnlTpHeader;
        private FlowLayoutPanel flowTpSearchRow;
        private FlowLayoutPanel flowTpActionsRow;
        private Label lblSearchTp;
        private TextBox txtSearchTp;
        private Button btnClearSearchTp;
        private Button btnResetOps;
        private Button btnRefreshTp;
        private Button btnSettingsTp;
        private SplitContainer splitTpContainer;
        private Label lblOperationsTitle;
        private TabControl tabOperationSheets;
        private DataGridView gridOperations;
        private Label lblTechProcessesTitle;
        private DataGridView gridTechProcesses;
        private TextBox txtTpDetails;
        private Panel pnlTpFooter;
        private Label lblTpStatus;
        private Button btnInsertTp;

        private TechProcessCatalogData _tpData = new TechProcessCatalogData();
        private Dictionary<string, TechOperationItem> _operationLookup = new Dictionary<string, TechOperationItem>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _selectedOperationCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool _isUpdatingOpGrid;
        private bool _isApplyingLayout;
        private Orientation _lastTpOrientation = Orientation.Horizontal;
        private int _lastTpExtent = -1;
        private CancellationTokenSource _disposeCts = new CancellationTokenSource();
        private int _tpLoadSeq;

        public TechProcessesTabControl()
        {
            InitializeComponent();
        }

        internal void BindContext(Func<Excel.Application> getExcelApp, PluginConfig config)
        {
            _getExcelApp = getExcelApp;
            _config = config;
        }

        public void UpdateConfig(PluginConfig config)
        {
            _config = config;
        }

        public void SetOrientation(Orientation orientation)
        {
            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                if (splitTpContainer != null)
                {
                    splitTpContainer.Orientation = orientation;
                    ApplyTpSplitterFromConfig();
                }
            }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        public void ApplyTpSplitterFromConfig()
        {
            if (splitTpContainer == null)
            {
                return;
            }

            bool prevApplying = _isApplyingLayout;
            _isApplyingLayout = true;
            try
            {
                int total = splitTpContainer.Orientation == Orientation.Horizontal
                    ? splitTpContainer.Height
                    : splitTpContainer.Width;
                _lastTpOrientation = splitTpContainer.Orientation;
                _lastTpExtent = total;
                if (total <= splitTpContainer.Panel1MinSize + splitTpContainer.Panel2MinSize + 10)
                {
                    return;
                }

                int target = ConfigManager.GetTpSplitterDistance(_config, splitTpContainer.Orientation, total);
                UiHelpers.SetSafeSplitterDistance(splitTpContainer, target);
            }
            finally
            {
                _isApplyingLayout = prevApplying;
            }
        }

        public void FocusSearchBox()
        {
            if (txtSearchTp != null)
            {
                txtSearchTp.Focus();
                txtSearchTp.SelectAll();
            }
        }

        public void SetStatusMessage(string message, bool isError = false)
        {
            UiHelpers.SetStatus(lblTpStatus, message, isError);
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

        private void InitializeComponent()
        {
            this.SuspendLayout();
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            this.BackColor = Color.FromArgb(240, 243, 246);
            this.ForeColor = Color.FromArgb(20, 20, 20);

            pnlTpHeader = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(235, 238, 242),
                Padding = new Padding(4)
            };

            flowTpSearchRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            lblSearchTp = new Label
            {
                Text = "Поиск:",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoSize = true,
                Margin = new Padding(4, 7, 2, 2)
            };

            txtSearchTp = new TextBox
            {
                Width = 175,
                Height = 24,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 15, 15),
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(2, 4, 0, 2)
            };
            txtSearchTp.TextChanged += (s, e) =>
            {
                PopulateOperationsGrid();
                ApplyTechProcessFilter();
            };
            txtSearchTp.KeyDown += TxtSearchTp_KeyDown;

            btnClearSearchTp = UiHelpers.CreateStyledButton("✕", 26, 25);
            btnClearSearchTp.Font = new Font("Segoe UI", 8F, FontStyle.Bold);
            btnClearSearchTp.Margin = new Padding(1, 4, 6, 2);
            btnClearSearchTp.Click += (s, e) => { txtSearchTp.Clear(); txtSearchTp.Focus(); };

            btnResetOps = UiHelpers.CreateStyledButton("Сбросить галочки", 130, 25);
            btnResetOps.Margin = new Padding(2, 4, 4, 2);
            btnResetOps.Enabled = false;
            btnResetOps.Click += (s, e) =>
            {
                _selectedOperationCodes.Clear();
                UpdateResetOpsButton();
                PopulateOperationsGrid();
                ApplyTechProcessFilter();
            };

            flowTpSearchRow.Controls.AddRange(new Control[] { lblSearchTp, txtSearchTp, btnClearSearchTp, btnResetOps });

            flowTpActionsRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 4, 0, 0)
            };

            btnRefreshTp = UiHelpers.CreateStyledButton("Обновить", 85, 27);
            btnRefreshTp.Click += (s, e) => ReloadTechProcesses();

            btnSettingsTp = UiHelpers.CreateStyledButton("Настройки", 90, 27);
            btnSettingsTp.Click += (s, e) => SettingsRequested?.Invoke();

            flowTpActionsRow.Controls.AddRange(new Control[] { btnRefreshTp, btnSettingsTp });

            pnlTpHeader.Controls.Add(flowTpActionsRow);
            pnlTpHeader.Controls.Add(flowTpSearchRow);

            pnlTpFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 44,
                Padding = new Padding(8, 6, 8, 6),
                BackColor = Color.FromArgb(232, 235, 240)
            };

            btnInsertTp = new Button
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
            btnInsertTp.FlatAppearance.BorderSize = 0;
            btnInsertTp.Click += (s, e) => InsertSelectedTechProcess();

            lblTpStatus = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Выберите операции галочками для поиска техпроцесса",
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoEllipsis = true
            };

            pnlTpFooter.Controls.Add(lblTpStatus);
            pnlTpFooter.Controls.Add(btnInsertTp);

            splitTpContainer = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterWidth = 6,
                Panel1MinSize = 80,
                Panel2MinSize = 80,
                BackColor = Color.FromArgb(215, 220, 226)
            };
            splitTpContainer.SplitterMoved += (s, e) =>
            {
                if (_isApplyingLayout || _config == null)
                {
                    return;
                }

                int currentExtent = splitTpContainer.Orientation == Orientation.Horizontal
                    ? splitTpContainer.Height
                    : splitTpContainer.Width;
                if (splitTpContainer.Orientation != _lastTpOrientation || currentExtent != _lastTpExtent)
                {
                    return;
                }

                if (ConfigManager.SetTpSplitterDistance(_config, splitTpContainer.Orientation, splitTpContainer.SplitterDistance))
                {
                    ConfigChanged?.Invoke();
                }
            };
            splitTpContainer.SizeChanged += (s, e) =>
            {
                if (!_isApplyingLayout && _config != null)
                {
                    ApplyTpSplitterFromConfig();
                }
            };

            // Верхняя секция: операции
            lblOperationsTitle = new Label
            {
                Dock = DockStyle.Top,
                Height = 24,
                Text = "  Операции",
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                BackColor = Color.FromArgb(230, 234, 240),
                ForeColor = Color.FromArgb(20, 20, 20)
            };

            tabOperationSheets = new TabControl
            {
                Dock = DockStyle.Top,
                Height = 26,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            tabOperationSheets.SelectedIndexChanged += (s, e) => PopulateOperationsGrid();

            gridOperations = new DataGridView
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AllowUserToResizeColumns = true,
                ReadOnly = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                AutoGenerateColumns = false,
                ShowCellToolTips = true,
                GridColor = Color.FromArgb(220, 225, 232),
                RowTemplate = { Height = 24 },
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                EnableHeadersVisualStyles = false
            };
            UiHelpers.StyleDataGridView(gridOperations);

            var colOpCheck = new DataGridViewCheckBoxColumn
            {
                Name = "colOpSelected",
                HeaderText = "✓",
                DataPropertyName = "IsSelected",
                Width = 32,
                Resizable = DataGridViewTriState.False,
                ReadOnly = false,
                SortMode = DataGridViewColumnSortMode.Automatic
            };
            var colOpCode = new DataGridViewTextBoxColumn
            {
                Name = "colOpCode",
                HeaderText = "Обозначение",
                DataPropertyName = "Code",
                Width = 90,
                ReadOnly = true,
                SortMode = DataGridViewColumnSortMode.Automatic
            };
            var colOpName = new DataGridViewTextBoxColumn
            {
                Name = "colOpName",
                HeaderText = "Наименование",
                DataPropertyName = "Name",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                MinimumWidth = 120,
                ReadOnly = true,
                SortMode = DataGridViewColumnSortMode.Automatic
            };

            gridOperations.Columns.AddRange(new DataGridViewColumn[] { colOpCheck, colOpCode, colOpName });
            gridOperations.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (gridOperations.IsCurrentCellDirty)
                {
                    gridOperations.CommitEdit(DataGridViewDataErrorContexts.Commit);
                }
            };
            gridOperations.CellValueChanged += GridOperations_CellValueChanged;
            gridOperations.CellClick += GridOperations_CellClick;
            gridOperations.KeyDown += GridOperations_KeyDown;
            gridOperations.CellToolTipTextNeeded += GridOperations_CellToolTipTextNeeded;

            splitTpContainer.Panel1.Controls.Add(gridOperations);
            splitTpContainer.Panel1.Controls.Add(tabOperationSheets);
            splitTpContainer.Panel1.Controls.Add(lblOperationsTitle);

            // Нижняя секция: техпроцессы
            lblTechProcessesTitle = new Label
            {
                Dock = DockStyle.Top,
                Height = 24,
                Text = "  Техпроцессы",
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                BackColor = Color.FromArgb(230, 234, 240),
                ForeColor = Color.FromArgb(20, 20, 20)
            };

            gridTechProcesses = new DataGridView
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
            UiHelpers.StyleDataGridView(gridTechProcesses);

            var colTpDesig = new DataGridViewTextBoxColumn
            {
                HeaderText = "Обозначение",
                DataPropertyName = "Designation",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 42,
                MinimumWidth = 110,
                SortMode = DataGridViewColumnSortMode.Automatic
            };
            var colTpComp = new DataGridViewTextBoxColumn
            {
                HeaderText = "Наименование / состав техпроцесса",
                DataPropertyName = "DisplayComposition",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 58,
                MinimumWidth = 140,
                SortMode = DataGridViewColumnSortMode.Automatic
            };

            gridTechProcesses.Columns.AddRange(new DataGridViewColumn[] { colTpDesig, colTpComp });
            gridTechProcesses.CellDoubleClick += GridTechProcesses_CellDoubleClick;
            gridTechProcesses.SelectionChanged += (s, e) => UpdateTechProcessDetails();
            gridTechProcesses.CellToolTipTextNeeded += GridTechProcesses_CellToolTipTextNeeded;
            gridTechProcesses.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    InsertSelectedTechProcess();
                }
                else if (e.KeyCode == Keys.Escape)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    FocusSearchBox();
                }
            };

            txtTpDetails = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 56,
                ReadOnly = true,
                Multiline = true,
                WordWrap = true,
                ScrollBars = ScrollBars.Vertical,
                TabStop = false,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(245, 247, 250),
                ForeColor = Color.FromArgb(25, 30, 38),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
                Text = "Выберите техпроцесс для просмотра расшифровки маршрута и комментария."
            };

            splitTpContainer.Panel2.Controls.Add(gridTechProcesses);
            splitTpContainer.Panel2.Controls.Add(txtTpDetails);
            splitTpContainer.Panel2.Controls.Add(lblTechProcessesTitle);

            this.Controls.Add(splitTpContainer);
            this.Controls.Add(pnlTpHeader);
            this.Controls.Add(pnlTpFooter);

            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private string GetTechProcessesFilePath()
        {
            if (_config != null && !string.IsNullOrWhiteSpace(_config.TechProcessesPath) && File.Exists(_config.TechProcessesPath))
            {
                return _config.TechProcessesPath;
            }

            string baseDir = Path.GetDirectoryName(typeof(TechProcessesTabControl).Assembly.Location) ?? AppDomain.CurrentDomain.BaseDirectory;
            string localAppDataDb = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SpecHelper", "databases");
            string[] candidates = new[]
            {
                Path.Combine(localAppDataDb, "Техпроцессы.xls"),
                Path.Combine(localAppDataDb, "Техпроцессы.xlsx"),
                Path.Combine(baseDir, "databases", "Техпроцессы.xls"),
                Path.Combine(baseDir, "databases", "Техпроцессы.xlsx"),
                Path.Combine(baseDir, "Техпроцессы.xls"),
                Path.Combine(baseDir, "Техпроцессы.xlsx")
            };

            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }

            return _config?.TechProcessesPath ?? string.Empty;
        }

        public void ReloadTechProcesses()
        {
            string path = GetTechProcessesFilePath();
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                Interlocked.Increment(ref _tpLoadSeq);
                _tpData = new TechProcessCatalogData();
                _operationLookup.Clear();
                tabOperationSheets.TabPages.Clear();
                gridOperations.DataSource = null;
                gridTechProcesses.DataSource = null;
                UpdateTechProcessDetails();
                UiHelpers.SetStatus(lblTpStatus, "Укажите файл Техпроцессы.xls в Настройках", isError: false);
                return;
            }

            int seq = Interlocked.Increment(ref _tpLoadSeq);
            string prevTabName = tabOperationSheets.SelectedTab?.Text;
            CancellationToken ct = GetDisposeToken();
            UiHelpers.SetStatus(lblTpStatus, "Чтение базы техпроцессов...", isError: false);

            Task.Run(() =>
            {
                try
                {
                    var data = ExcelCatalogReader.LoadTechProcesses(path, ct);
                    UiHelpers.RunOnUi(this, () =>
                    {
                        if (seq != _tpLoadSeq || this.IsDisposed)
                        {
                            return;
                        }

                        _tpData = data;
                        _operationLookup = TechProcessSearchEngine.BuildOperationLookup(_tpData);
                        tabOperationSheets.TabPages.Clear();
                        foreach (var sheetPair in _tpData.OperationSheets)
                        {
                            tabOperationSheets.TabPages.Add(new TabPage(sheetPair.Key));
                        }

                        if (!string.IsNullOrEmpty(prevTabName))
                        {
                            foreach (TabPage tp in tabOperationSheets.TabPages)
                            {
                                if (string.Equals(tp.Text, prevTabName, StringComparison.OrdinalIgnoreCase))
                                {
                                    tabOperationSheets.SelectedTab = tp;
                                    break;
                                }
                            }
                        }

                        PopulateOperationsGrid();
                        ApplyTechProcessFilter();
                    });
                }
                catch (OperationCanceledException)
                {
                }
                catch (Exception ex)
                {
                    UiHelpers.RunOnUi(this, () =>
                    {
                        if (seq == _tpLoadSeq && !this.IsDisposed)
                        {
                            UiHelpers.SetStatus(lblTpStatus, $"Ошибка загрузки ТП: {ex.Message}", isError: true);
                        }
                    });
                }
            }, ct);
        }

        private void PopulateOperationsGrid()
        {
            _isUpdatingOpGrid = true;
            try
            {
                int idx = tabOperationSheets.SelectedIndex;
                if (idx < 0 || idx >= _tpData.OperationSheets.Count)
                {
                    gridOperations.DataSource = null;
                    return;
                }

                var ops = _tpData.OperationSheets[idx].Value;
                var filteredOps = TechProcessSearchEngine.FilterOperations(ops, txtSearchTp.Text);

                var rows = filteredOps.Select(o => new TechOperationRowView
                {
                    IsSelected = _selectedOperationCodes.Contains(o.Code),
                    Code = o.Code,
                    Name = o.Name,
                    Comment = o.Comment
                }).ToList();

                UiHelpers.BindSortableData(gridOperations, rows);
            }
            finally
            {
                _isUpdatingOpGrid = false;
            }
        }

        private void GridOperations_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_isUpdatingOpGrid || e.RowIndex < 0 || e.ColumnIndex != 0)
            {
                return;
            }

            if (gridOperations.Rows[e.RowIndex].DataBoundItem is TechOperationRowView rowView)
            {
                if (rowView.IsSelected)
                {
                    _selectedOperationCodes.Add(rowView.Code);
                }
                else
                {
                    _selectedOperationCodes.Remove(rowView.Code);
                }

                UpdateResetOpsButton();
                ApplyTechProcessFilter();
            }
        }

        private void GridOperations_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex <= 0)
            {
                return;
            }

            ToggleOperationRow(e.RowIndex);
        }

        private void GridOperations_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space && gridOperations.CurrentRow != null && gridOperations.CurrentRow.Index >= 0)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                ToggleOperationRow(gridOperations.CurrentRow.Index);
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                FocusSearchBox();
            }
        }

        private void ToggleOperationRow(int rowIndex)
        {
            if (rowIndex < 0 || rowIndex >= gridOperations.Rows.Count)
            {
                return;
            }

            if (gridOperations.IsCurrentCellInEditMode)
            {
                gridOperations.EndEdit();
            }

            if (gridOperations.Rows[rowIndex].DataBoundItem is TechOperationRowView rowView)
            {
                _isUpdatingOpGrid = true;
                try
                {
                    rowView.IsSelected = !rowView.IsSelected;
                    if (rowView.IsSelected)
                    {
                        _selectedOperationCodes.Add(rowView.Code);
                    }
                    else
                    {
                        _selectedOperationCodes.Remove(rowView.Code);
                    }
                    gridOperations.InvalidateRow(rowIndex);
                }
                finally
                {
                    _isUpdatingOpGrid = false;
                }

                UpdateResetOpsButton();
                ApplyTechProcessFilter();
            }
        }

        private void GridOperations_CellToolTipTextNeeded(object sender, DataGridViewCellToolTipTextNeededEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= gridOperations.Rows.Count)
            {
                return;
            }

            if (gridOperations.Rows[e.RowIndex].DataBoundItem is TechOperationRowView row)
            {
                string tip = $"{row.Code} \u2014 {row.Name}";
                if (!string.IsNullOrWhiteSpace(row.Comment))
                {
                    tip += "\r\nКомментарий: " + row.Comment.Trim();
                }
                e.ToolTipText = tip;
            }
        }

        private void GridTechProcesses_CellToolTipTextNeeded(object sender, DataGridViewCellToolTipTextNeededEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= gridTechProcesses.Rows.Count)
            {
                return;
            }

            if (gridTechProcesses.Rows[e.RowIndex].DataBoundItem is TechProcessItem tp)
            {
                e.ToolTipText = TechProcessSearchEngine.BuildDetailsText(tp, _operationLookup, _selectedOperationCodes);
            }
        }

        private void UpdateTechProcessDetails()
        {
            if (txtTpDetails == null)
            {
                return;
            }

            if (gridTechProcesses.CurrentRow?.DataBoundItem is TechProcessItem selectedTp)
            {
                txtTpDetails.Text = TechProcessSearchEngine.BuildDetailsText(selectedTp, _operationLookup, _selectedOperationCodes);
            }
            else
            {
                txtTpDetails.Text = "Выберите техпроцесс для просмотра расшифровки маршрута и комментария.";
            }
        }

        private void UpdateResetOpsButton()
        {
            int count = _selectedOperationCodes.Count;
            btnResetOps.Enabled = count > 0;
            btnResetOps.Text = count > 0 ? $"Сбросить ({count})" : "Сбросить галочки";
        }

        private void ApplyTechProcessFilter()
        {
            if (_tpData == null || _tpData.Processes == null)
            {
                gridTechProcesses.DataSource = null;
                UpdateTechProcessDetails();
                return;
            }

            var list = TechProcessSearchEngine.FilterAndRankProcesses(
                _tpData.Processes,
                _selectedOperationCodes,
                txtSearchTp.Text,
                _operationLookup);

            UiHelpers.BindSortableData(gridTechProcesses, list);
            lblTechProcessesTitle.Text = $"  Техпроцессы ({list.Count} из {_tpData.Processes.Count})";

            if (_selectedOperationCodes.Count > 0)
            {
                int exactCount = list.Count(tp => TechProcessSearchEngine.CountExtraOperations(tp, _selectedOperationCodes) == 0);
                string selectedList = string.Join(" + ", _selectedOperationCodes);
                string exactSuffix = exactCount > 0 ? $" (точных: {exactCount})" : string.Empty;
                UiHelpers.SetStatus(lblTpStatus, $"Выбрано операций: {_selectedOperationCodes.Count} [{selectedList}] | Найдено ТП: {list.Count}{exactSuffix}", isError: false);
            }
            else
            {
                UiHelpers.SetStatus(lblTpStatus, $"Всего техпроцессов: {list.Count}. Отметьте операции галочками для подбора.", isError: false);
            }

            UpdateTechProcessDetails();
        }

        private void GridTechProcesses_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
            {
                return;
            }
            InsertSelectedTechProcess();
        }

        private void InsertSelectedTechProcess()
        {
            if (gridTechProcesses.CurrentRow?.DataBoundItem is TechProcessItem selectedTp)
            {
                Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
                var result = ExcelInsertionService.InsertSingleValue(excelApp, selectedTp.Designation, _config);
                lblTpStatus.Text = result.Message;
                if (!result.Success)
                {
                    System.Media.SystemSounds.Beep.Play();
                }
            }
            else
            {
                lblTpStatus.Text = "Выберите техпроцесс в нижней таблице для вставки.";
                System.Media.SystemSounds.Beep.Play();
            }
        }

        private void TxtSearchTp_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down)
            {
                if (gridTechProcesses.Rows.Count > 0)
                {
                    if (gridTechProcesses.CurrentRow == null)
                    {
                        gridTechProcesses.CurrentCell = gridTechProcesses.Rows[0].Cells[0];
                    }
                    gridTechProcesses.Focus();
                }
                else if (gridOperations.Rows.Count > 0)
                {
                    if (gridOperations.CurrentRow == null)
                    {
                        gridOperations.CurrentCell = gridOperations.Rows[0].Cells[0];
                    }
                    gridOperations.Focus();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Enter)
            {
                if (gridTechProcesses.Rows.Count > 0)
                {
                    if (gridTechProcesses.CurrentRow == null)
                    {
                        gridTechProcesses.CurrentCell = gridTechProcesses.Rows[0].Cells[0];
                    }
                    InsertSelectedTechProcess();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape && !string.IsNullOrEmpty(txtSearchTp.Text))
            {
                txtSearchTp.Clear();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private class TechOperationRowView
        {
            public bool IsSelected { get; set; }
            public string Code { get; set; }
            public string Name { get; set; }
            public string Comment { get; set; }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                var cts = _disposeCts;
                _disposeCts = null;
                if (cts != null)
                {
                    try { cts.Cancel(); } catch { }
                    try { cts.Dispose(); } catch { }
                }

                _getExcelApp = null;
            }
            base.Dispose(disposing);
        }
    }
}
