using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using SpecHelper.Models;
using SpecHelper.Services;

namespace SpecHelper.UI
{
    [ComVisible(false)]
    public class SettingsForm : Form
    {
        private TextBox txtMaterials;
        private TextBox txtHardware;
        private TextBox txtComponents;
        private TextBox txtTemplates;
        private TextBox txtTechProcesses;

        private Label lblStatusMaterials;
        private Label lblStatusHardware;
        private Label lblStatusComponents;
        private Label lblStatusTemplates;
        private Label lblStatusTechProcesses;

        private CheckBox chkAutoSync;
        private CheckBox chkAutoAdvance;
        private CheckBox chkConfirmOverwrite;
        private NumericUpDown numDebounce;
        private Button btnSave;
        private Button btnCancel;

        public PluginConfig CurrentConfig { get; private set; }

        public SettingsForm(PluginConfig config)
        {
            CurrentConfig = config ?? new PluginConfig();
            InitializeComponent();
            LoadValues();
        }

        public static (bool Found, string Text) EvaluatePathStatus(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return (false, "не указан");
            }

            try
            {
                return File.Exists(path.Trim())
                    ? (true, "\u2713 найден")
                    : (false, "\u2715 не найден");
            }
            catch
            {
                return (false, "\u2715 не найден");
            }
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            this.Text = "Настройки справочников SpecHelper";
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.AutoSize = true;
            this.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular);

            var mainTable = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                Padding = new Padding(12),
                Margin = new Padding(0)
            };
            mainTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            mainTable.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            mainTable.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var lblHeader = new Label
            {
                Text = "Пути к файлам баз данных (.xlsx / .xls):",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, 8)
            };
            mainTable.Controls.Add(lblHeader, 0, 0);
            mainTable.SetColumnSpan(lblHeader, 3);

            int row = 1;
            AddPathRow(mainTable, ref row, "Материалы:", "Выберите файл базы Материалов", out txtMaterials, out lblStatusMaterials);
            AddPathRow(mainTable, ref row, "Метизы и стандартные изделия:", "Выберите файл базы Метизов", out txtHardware, out lblStatusHardware);
            AddPathRow(mainTable, ref row, "Покупные комплектующие:", "Выберите файл базы Комплектующих", out txtComponents, out lblStatusComponents);
            AddPathRow(mainTable, ref row, "База шаблонов узлов и изделий:", "Выберите файл базы Шаблонов", out txtTemplates, out lblStatusTemplates);
            AddPathRow(mainTable, ref row, "База техпроцессов и операций:", "Выберите файл базы Техпроцессов", out txtTechProcesses, out lblStatusTechProcesses);

            // Опции
            chkAutoSync = new CheckBox
            {
                Text = "Фоновое автообновление при изменении файлов на диске",
                AutoSize = true,
                Margin = new Padding(0, 10, 0, 4)
            };
            mainTable.Controls.Add(chkAutoSync, 0, row++);
            mainTable.SetColumnSpan(chkAutoSync, 3);

            chkAutoAdvance = new CheckBox
            {
                Text = "Автоматически переходить на строку ниже после вставки позиции",
                AutoSize = true,
                Margin = new Padding(0, 2, 0, 4)
            };
            mainTable.Controls.Add(chkAutoAdvance, 0, row++);
            mainTable.SetColumnSpan(chkAutoAdvance, 3);

            chkConfirmOverwrite = new CheckBox
            {
                Text = "Предупреждать перед перезаписью непустых ячеек",
                AutoSize = true,
                Margin = new Padding(0, 2, 0, 6)
            };
            mainTable.Controls.Add(chkConfirmOverwrite, 0, row++);
            mainTable.SetColumnSpan(chkConfirmOverwrite, 3);

            var flowDebounce = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(0, 2, 0, 10)
            };

            var lblDebounce = new Label
            {
                Text = "Задержка обновления (мс):",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 4, 8, 0)
            };

            numDebounce = new NumericUpDown
            {
                Width = 84,
                Minimum = 200,
                Maximum = 5000,
                Increment = 100,
                Margin = new Padding(0, 1, 0, 0)
            };

            flowDebounce.Controls.Add(lblDebounce);
            flowDebounce.Controls.Add(numDebounce);
            mainTable.Controls.Add(flowDebounce, 0, row++);
            mainTable.SetColumnSpan(flowDebounce, 3);

            // Кнопки
            var flowButtons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                Margin = new Padding(0, 4, 0, 0)
            };

            btnCancel = new Button
            {
                Text = "Отмена",
                DialogResult = DialogResult.Cancel,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(92, 30),
                Padding = new Padding(10, 2, 10, 2),
                Margin = new Padding(6, 0, 0, 0)
            };

            btnSave = new Button
            {
                Text = "Сохранить",
                DialogResult = DialogResult.OK,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(96, 30),
                Padding = new Padding(10, 2, 10, 2),
                Margin = new Padding(0)
            };
            btnSave.Click += BtnSave_Click;

            flowButtons.Controls.Add(btnCancel);
            flowButtons.Controls.Add(btnSave);
            mainTable.Controls.Add(flowButtons, 0, row++);
            mainTable.SetColumnSpan(flowButtons, 3);

            this.AcceptButton = btnSave;
            this.CancelButton = btnCancel;
            this.Controls.Add(mainTable);
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        private void AddPathRow(
            TableLayoutPanel table,
            ref int row,
            string caption,
            string dialogTitle,
            out TextBox textBox,
            out Label statusLabel)
        {
            var lblCaption = new Label
            {
                Text = caption,
                AutoSize = true,
                Margin = new Padding(0, 4, 0, 2)
            };
            table.Controls.Add(lblCaption, 0, row++);
            table.SetColumnSpan(lblCaption, 3);

            var tb = new TextBox
            {
                Dock = DockStyle.Fill,
                MinimumSize = new Size(340, 0),
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = new Padding(0, 2, 8, 4)
            };

            var lblStatus = new Label
            {
                AutoSize = true,
                MinimumSize = new Size(92, 0),
                Anchor = AnchorStyles.Left,
                Text = "не указан",
                ForeColor = Color.FromArgb(110, 118, 128),
                Margin = new Padding(0, 2, 8, 4)
            };

            var btnBrowse = new Button
            {
                Text = "Обзор...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(82, 26),
                Anchor = AnchorStyles.Right,
                Padding = new Padding(8, 1, 8, 1),
                Margin = new Padding(0, 1, 0, 4)
            };

            tb.TextChanged += (s, e) => UpdatePathStatusLabel(tb, lblStatus);
            btnBrowse.Click += (s, e) => BrowseFile(tb, dialogTitle);

            table.Controls.Add(tb, 0, row);
            table.Controls.Add(lblStatus, 1, row);
            table.Controls.Add(btnBrowse, 2, row);
            row++;

            textBox = tb;
            statusLabel = lblStatus;
        }

        private static void UpdatePathStatusLabel(TextBox textBox, Label statusLabel)
        {
            if (textBox == null || statusLabel == null)
            {
                return;
            }

            var status = EvaluatePathStatus(textBox.Text);
            statusLabel.Text = status.Text;
            if (string.IsNullOrWhiteSpace(textBox.Text))
            {
                statusLabel.ForeColor = Color.FromArgb(110, 118, 128);
            }
            else if (status.Found)
            {
                statusLabel.ForeColor = Color.FromArgb(16, 124, 65);
            }
            else
            {
                statusLabel.ForeColor = Color.FromArgb(180, 30, 30);
            }
        }

        private void LoadValues()
        {
            txtMaterials.Text = CurrentConfig.MaterialsPath ?? string.Empty;
            txtHardware.Text = CurrentConfig.HardwarePath ?? string.Empty;
            txtComponents.Text = CurrentConfig.ComponentsPath ?? string.Empty;
            txtTemplates.Text = CurrentConfig.TemplatesPath ?? string.Empty;
            txtTechProcesses.Text = CurrentConfig.TechProcessesPath ?? string.Empty;

            UpdatePathStatusLabel(txtMaterials, lblStatusMaterials);
            UpdatePathStatusLabel(txtHardware, lblStatusHardware);
            UpdatePathStatusLabel(txtComponents, lblStatusComponents);
            UpdatePathStatusLabel(txtTemplates, lblStatusTemplates);
            UpdatePathStatusLabel(txtTechProcesses, lblStatusTechProcesses);

            chkAutoSync.Checked = CurrentConfig.AutoSyncEnabled;
            chkAutoAdvance.Checked = CurrentConfig.AutoAdvanceRow;
            chkConfirmOverwrite.Checked = CurrentConfig.ConfirmOverwrite;
            numDebounce.Value = Math.Max(200, Math.Min(5000, CurrentConfig.SyncDebounceMs));
        }

        private void BrowseFile(TextBox targetBox, string title)
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = title;
                ofd.Filter = "Книги Excel (*.xlsx;*.xls)|*.xlsx;*.xls|Все файлы (*.*)|*.*";
                if (!string.IsNullOrWhiteSpace(targetBox.Text))
                {
                    try
                    {
                        if (File.Exists(targetBox.Text))
                        {
                            ofd.InitialDirectory = Path.GetDirectoryName(targetBox.Text);
                            ofd.FileName = Path.GetFileName(targetBox.Text);
                        }
                    }
                    catch { }
                }
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    targetBox.Text = ofd.FileName;
                }
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            CurrentConfig.MaterialsPath = txtMaterials.Text.Trim();
            CurrentConfig.HardwarePath = txtHardware.Text.Trim();
            CurrentConfig.ComponentsPath = txtComponents.Text.Trim();
            CurrentConfig.TemplatesPath = txtTemplates.Text.Trim();
            CurrentConfig.TechProcessesPath = txtTechProcesses.Text.Trim();
            CurrentConfig.AutoSyncEnabled = chkAutoSync.Checked;
            CurrentConfig.AutoAdvanceRow = chkAutoAdvance.Checked;
            CurrentConfig.ConfirmOverwrite = chkConfirmOverwrite.Checked;
            CurrentConfig.SyncDebounceMs = (int)numDebounce.Value;

            ConfigManager.Save(CurrentConfig);
        }
    }
}
