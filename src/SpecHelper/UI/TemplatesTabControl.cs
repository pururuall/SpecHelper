using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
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
    public class TemplatesTabControl : UserControl
    {
        public event Action SettingsRequested;

        private Func<Excel.Application> _getExcelApp;
        private PluginConfig _config;

        private Panel pnlTemplatesHeader;
        private FlowLayoutPanel flowTemplatesSearch;
        private FlowLayoutPanel flowTemplatesActions;
        private Label lblSearchTemplates;
        private TextBox txtSearchTemplates;
        private Button btnClearSearchTemplates;
        private Button btnRefreshTemplates;
        private Button btnUndoTemplate;
        private Button btnOpenTemplateFile;
        private Button btnSettingsTemplates;
        private ListBox lstTemplates;
        private Panel pnlTemplatesFooter;
        private Label lblTemplateStatus;
        private Button btnInsertTemplate;

        private List<TemplateItem> _allTemplates = new List<TemplateItem>();
        private CancellationTokenSource _disposeCts = new CancellationTokenSource();
        private int _templatesLoadSeq;

        public TemplatesTabControl()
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

        public void OnTabActivated()
        {
            if (btnUndoTemplate != null)
            {
                btnUndoTemplate.Enabled = TemplateService.CanUndoLastInsert;
            }
            ReloadTemplates();
        }

        public void ReloadTemplates()
        {
            StartTemplatesLoad(closeBackgroundFirst: false, isManualRefresh: false);
        }

        public void RefreshTemplatesSafely()
        {
            StartTemplatesLoad(closeBackgroundFirst: true, isManualRefresh: true);
        }

        public void FocusSearchBox()
        {
            if (txtSearchTemplates != null)
            {
                txtSearchTemplates.Focus();
                txtSearchTemplates.SelectAll();
            }
        }

        public void SetStatusMessage(string message, bool isError = false)
        {
            UiHelpers.SetStatus(lblTemplateStatus, message, isError);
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

            pnlTemplatesHeader = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(235, 238, 242),
                Padding = new Padding(4)
            };

            flowTemplatesSearch = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            lblSearchTemplates = new Label
            {
                Text = "Поиск:",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoSize = true,
                Margin = new Padding(4, 7, 2, 2)
            };

            txtSearchTemplates = new TextBox
            {
                Width = 180,
                Height = 24,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 15, 15),
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(2, 4, 0, 2)
            };
            txtSearchTemplates.TextChanged += (s, e) => ApplyTemplateFilter();
            txtSearchTemplates.KeyDown += TxtSearchTemplates_KeyDown;

            btnClearSearchTemplates = UiHelpers.CreateStyledButton("✕", 26, 25);
            btnClearSearchTemplates.Font = new Font("Segoe UI", 8F, FontStyle.Bold);
            btnClearSearchTemplates.Margin = new Padding(1, 4, 6, 2);
            btnClearSearchTemplates.Click += (s, e) => { txtSearchTemplates.Clear(); txtSearchTemplates.Focus(); };

            flowTemplatesSearch.Controls.AddRange(new Control[] { lblSearchTemplates, txtSearchTemplates, btnClearSearchTemplates });

            flowTemplatesActions = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 4, 0, 0)
            };

            btnRefreshTemplates = UiHelpers.CreateStyledButton("🔄 Обновить", 110, 27);
            btnRefreshTemplates.Click += (s, e) => RefreshTemplatesSafely();

            btnUndoTemplate = UiHelpers.CreateStyledButton("↩ Отменить вставку", 150, 27);
            btnUndoTemplate.Enabled = false;
            btnUndoTemplate.Click += (s, e) => UndoLastTemplateInsert();

            btnOpenTemplateFile = UiHelpers.CreateStyledButton("📁 Открыть файл шаблонов", 195, 27);
            btnOpenTemplateFile.Click += (s, e) => OpenTemplateFile();

            btnSettingsTemplates = UiHelpers.CreateStyledButton("Настройки", 90, 27);
            btnSettingsTemplates.Click += (s, e) => SettingsRequested?.Invoke();

            flowTemplatesActions.Controls.AddRange(new Control[] { btnRefreshTemplates, btnUndoTemplate, btnOpenTemplateFile, btnSettingsTemplates });

            pnlTemplatesHeader.Controls.Add(flowTemplatesActions);
            pnlTemplatesHeader.Controls.Add(flowTemplatesSearch);

            pnlTemplatesFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 84,
                Padding = new Padding(8, 6, 8, 8),
                BackColor = Color.FromArgb(232, 235, 240)
            };

            lblTemplateStatus = new Label
            {
                Dock = DockStyle.Top,
                Height = 28,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Выберите шаблон и целевую ячейку в столбце A",
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                ForeColor = Color.FromArgb(20, 20, 20),
                AutoEllipsis = true
            };

            btnInsertTemplate = new Button
            {
                Text = "Вставить шаблон [Enter]",
                Dock = DockStyle.Bottom,
                Height = 38,
                BackColor = Color.FromArgb(16, 124, 65),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnInsertTemplate.FlatAppearance.BorderSize = 0;
            btnInsertTemplate.Click += (s, e) => InsertSelectedTemplate();

            pnlTemplatesFooter.Controls.Add(btnInsertTemplate);
            pnlTemplatesFooter.Controls.Add(lblTemplateStatus);

            lstTemplates = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 10F, FontStyle.Regular),
                ItemHeight = 32,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 15, 15),
                IntegralHeight = false,
                DrawMode = DrawMode.OwnerDrawFixed
            };
            lstTemplates.DrawItem += LstTemplates_DrawItem;
            lstTemplates.SelectedIndexChanged += LstTemplates_SelectedIndexChanged;
            lstTemplates.MouseDoubleClick += (s, e) =>
            {
                if (lstTemplates.IndexFromPoint(e.Location) == ListBox.NoMatches)
                {
                    return;
                }
                InsertSelectedTemplate();
            };
            lstTemplates.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    InsertSelectedTemplate();
                }
                else if (e.KeyCode == Keys.Escape)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    FocusSearchBox();
                }
            };

            this.Controls.Add(lstTemplates);
            this.Controls.Add(pnlTemplatesHeader);
            this.Controls.Add(pnlTemplatesFooter);

            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private void LstTemplates_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= lstTemplates.Items.Count) return;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            Color bg = selected ? Color.FromArgb(16, 124, 65) : (e.Index % 2 == 0 ? Color.White : Color.FromArgb(248, 249, 251));
            Color fg = selected ? Color.White : Color.FromArgb(20, 20, 20);
            Color subFg = selected ? Color.FromArgb(220, 240, 225) : Color.FromArgb(120, 130, 140);

            using (var b = new SolidBrush(bg))
            {
                e.Graphics.FillRectangle(b, e.Bounds);
            }

            if (lstTemplates.Items[e.Index] is TemplateItem t)
            {
                Font baseFont = e.Font ?? lstTemplates.Font ?? this.Font;
                using (var fontMain = new Font(baseFont.FontFamily, 9.5F, FontStyle.Bold))
                using (var fontSub = new Font(baseFont.FontFamily, 8.5F, FontStyle.Regular))
                using (var brushFg = new SolidBrush(fg))
                using (var brushSub = new SolidBrush(subFg))
                using (var sf = new StringFormat { LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
                using (var sfRight = new StringFormat { Alignment = StringAlignment.Far, LineAlignment = StringAlignment.Center })
                {
                    var rectMain = new Rectangle(e.Bounds.X + 8, e.Bounds.Y + 4, e.Bounds.Width - 95, e.Bounds.Height - 8);
                    e.Graphics.DrawString(t.Name, fontMain, brushFg, rectMain, sf);

                    string countText = $"{t.RowCount} стр.";
                    var rectSub = new Rectangle(e.Bounds.Right - 85, e.Bounds.Y + 4, 75, e.Bounds.Height - 8);
                    e.Graphics.DrawString(countText, fontSub, brushSub, rectSub, sfRight);
                }
            }
        }

        private void LstTemplates_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (lstTemplates.SelectedItem is TemplateItem t)
            {
                lblTemplateStatus.Text = $"Выбран: {t.Name} (строки {t.StartRow}–{t.EndRow}, {t.RowCount} строк)";
            }
            else
            {
                lblTemplateStatus.Text = "Выберите шаблон и целевую ячейку в столбце A";
            }
        }

        private void StartTemplatesLoad(bool closeBackgroundFirst, bool isManualRefresh)
        {
            try
            {
                int seq = Interlocked.Increment(ref _templatesLoadSeq);
                UiHelpers.SetStatus(
                    lblTemplateStatus,
                    isManualRefresh ? "Перезагрузка книги шаблонов..." : "Чтение файла шаблонов...",
                    isError: false);

                if (closeBackgroundFirst)
                {
                    TemplateService.CloseBackgroundWorkbook();
                }

                string path = TemplateService.GetTemplatesFilePath(_config);
                CancellationToken ct = GetDisposeToken();

                Task.Run(() =>
                {
                    try
                    {
                        var loadResult = TemplateService.LoadTemplatesWithStatus(path, ct);
                        UiHelpers.RunOnUi(this, () =>
                        {
                            if (seq != _templatesLoadSeq || this.IsDisposed)
                            {
                                return;
                            }

                            if (!loadResult.Success)
                            {
                                _allTemplates = new List<TemplateItem>();
                                ApplyTemplateFilter();
                                UiHelpers.SetStatus(lblTemplateStatus, loadResult.ErrorMessage, isError: true);
                                return;
                            }

                            _allTemplates = loadResult.Templates;
                            ApplyTemplateFilter();

                            Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
                            TemplateService.EnsureBackgroundWorkbookOpened(excelApp, path);

                            if (_allTemplates.Count > 0)
                            {
                                string status = isManualRefresh
                                    ? $"Шаблоны обновлены в {DateTime.Now:HH:mm:ss} (загружено: {_allTemplates.Count})"
                                    : $"Загружено шаблонов: {_allTemplates.Count}";
                                if (loadResult.SkippedEmptyTemplates > 0)
                                {
                                    status += $" (пропущено пустых: {loadResult.SkippedEmptyTemplates})";
                                }
                                UiHelpers.SetStatus(lblTemplateStatus, status, isError: false);
                            }
                            else
                            {
                                UiHelpers.SetStatus(lblTemplateStatus, $"Шаблоны не найдены в файле {Path.GetFileName(path)}", isError: false);
                            }
                        });
                    }
                    catch (OperationCanceledException)
                    {
                    }
                    catch (Exception ex)
                    {
                        UiHelpers.RunOnUi(this, () =>
                        {
                            if (seq == _templatesLoadSeq && !this.IsDisposed)
                            {
                                string prefix = isManualRefresh ? "Ошибка обновления" : "Ошибка загрузки шаблонов";
                                UiHelpers.SetStatus(lblTemplateStatus, $"{prefix}: {ex.Message}", isError: true);
                            }
                        });
                    }
                }, ct);
            }
            catch (Exception ex)
            {
                string prefix = isManualRefresh ? "Ошибка обновления" : "Ошибка загрузки шаблонов";
                UiHelpers.SetStatus(lblTemplateStatus, $"{prefix}: {ex.Message}", isError: true);
            }
        }

        private void ApplyTemplateFilter()
        {
            var items = CatalogSearchEngine.FilterTemplates(_allTemplates, txtSearchTemplates.Text);

            lstTemplates.BeginUpdate();
            lstTemplates.Items.Clear();
            foreach (var t in items)
            {
                lstTemplates.Items.Add(t);
            }
            if (lstTemplates.Items.Count > 0)
            {
                lstTemplates.SelectedIndex = 0;
            }
            lstTemplates.EndUpdate();
        }

        private void InsertSelectedTemplate()
        {
            if (lstTemplates.SelectedItem is TemplateItem selected)
            {
                string path = TemplateService.GetTemplatesFilePath(_config);
                Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
                var result = TemplateService.InsertTemplate(excelApp, path, selected);
                lblTemplateStatus.Text = result.Message;
                if (btnUndoTemplate != null)
                {
                    btnUndoTemplate.Enabled = TemplateService.CanUndoLastInsert;
                }
                if (!result.Success)
                {
                    System.Media.SystemSounds.Beep.Play();
                }
            }
            else
            {
                lblTemplateStatus.Text = "Выберите шаблон из списка для вставки.";
                System.Media.SystemSounds.Beep.Play();
            }
        }

        private void UndoLastTemplateInsert()
        {
            Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
            var result = TemplateService.UndoLastTemplateInsert(excelApp);
            lblTemplateStatus.Text = result.Message;
            if (btnUndoTemplate != null)
            {
                btnUndoTemplate.Enabled = TemplateService.CanUndoLastInsert;
            }
            if (!result.Success)
            {
                System.Media.SystemSounds.Beep.Play();
            }
        }

        private void OpenTemplateFile()
        {
            string path = TemplateService.GetTemplatesFilePath(_config);
            Excel.Application excelApp = _getExcelApp != null ? _getExcelApp() : null;
            TemplateService.OpenTemplateFile(excelApp, path);
        }

        private void TxtSearchTemplates_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down)
            {
                if (lstTemplates.Items.Count > 0)
                {
                    if (lstTemplates.SelectedIndex < 0)
                    {
                        lstTemplates.SelectedIndex = 0;
                    }
                    lstTemplates.Focus();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Enter)
            {
                if (lstTemplates.Items.Count > 0)
                {
                    if (lstTemplates.SelectedIndex < 0)
                    {
                        lstTemplates.SelectedIndex = 0;
                    }
                    InsertSelectedTemplate();
                }
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape && !string.IsNullOrEmpty(txtSearchTemplates.Text))
            {
                txtSearchTemplates.Clear();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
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
