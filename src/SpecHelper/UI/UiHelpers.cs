using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using SpecHelper.Models;

namespace SpecHelper.UI
{
    [ComVisible(false)]
    public static class UiHelpers
    {
        public static void StyleDataGridView(DataGridView dgv)
        {
            if (dgv == null)
            {
                return;
            }

            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(225, 230, 238);
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(20, 20, 20);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
            dgv.ColumnHeadersHeight = 28;

            dgv.DefaultCellStyle.BackColor = Color.White;
            dgv.DefaultCellStyle.ForeColor = Color.FromArgb(15, 15, 15);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(16, 124, 65);
            dgv.DefaultCellStyle.SelectionForeColor = Color.White;

            dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(245, 247, 251);
            dgv.AlternatingRowsDefaultCellStyle.ForeColor = Color.FromArgb(15, 15, 15);
            dgv.AlternatingRowsDefaultCellStyle.SelectionBackColor = Color.FromArgb(16, 124, 65);
            dgv.AlternatingRowsDefaultCellStyle.SelectionForeColor = Color.White;
        }

        public static Button CreateStyledButton(string text, int width, int height)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                Cursor = Cursors.Hand,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(226, 230, 236),
                ForeColor = Color.FromArgb(20, 20, 20),
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                Margin = new Padding(2, 2, 4, 2)
            };
            btn.FlatAppearance.BorderColor = Color.FromArgb(170, 176, 186);
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(210, 218, 228);
            return btn;
        }

        public static void SetStatus(Label label, string message, bool isError = false)
        {
            if (label == null)
            {
                return;
            }

            label.Text = message;
            label.ForeColor = isError ? Color.FromArgb(180, 30, 30) : Color.FromArgb(20, 20, 20);
        }

        public static void BindSortableData<T>(DataGridView grid, IList<T> items)
        {
            if (grid == null)
            {
                return;
            }

            DataGridViewColumn prevCol = grid.SortedColumn;
            SortOrder prevOrder = grid.SortOrder;

            grid.DataSource = new SortableBindingList<T>(items ?? new List<T>());

            if (prevCol != null &&
                grid.Columns.Contains(prevCol) &&
                (prevOrder == SortOrder.Ascending || prevOrder == SortOrder.Descending))
            {
                var direction = prevOrder == SortOrder.Ascending
                    ? ListSortDirection.Ascending
                    : ListSortDirection.Descending;
                try
                {
                    grid.Sort(prevCol, direction);
                }
                catch { }
            }
        }

        public static void SetSafeSplitterDistance(SplitContainer container, int targetDistance)
        {
            if (container == null)
            {
                return;
            }

            try
            {
                int total = container.Orientation == Orientation.Horizontal
                    ? container.Height
                    : container.Width;

                if (total <= 50)
                {
                    return;
                }

                int min = container.Panel1MinSize + 5;
                int max = total - container.Panel2MinSize - 5;

                if (max > min)
                {
                    int clamped = Math.Max(min, Math.Min(targetDistance, max));
                    if (container.SplitterDistance != clamped)
                    {
                        container.SplitterDistance = clamped;
                    }
                }
            }
            catch { }
        }

        public static void RunOnUi(Control control, Action action)
        {
            if (control == null || action == null || control.IsDisposed || !control.IsHandleCreated)
            {
                return;
            }

            if (control.InvokeRequired)
            {
                try
                {
                    control.BeginInvoke(new Action(() =>
                    {
                        if (!control.IsDisposed)
                        {
                            action();
                        }
                    }));
                }
                catch { }
                return;
            }

            action();
        }
    }
}
