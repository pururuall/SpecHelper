using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using SpecHelper.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.Services
{
    public static class ExcelInsertionService
    {
        private const int VBA_E_IGNORE = unchecked((int)0x800AC472);

        private static readonly Regex FractionOrRangeRegex = new Regex(
            @"^\d+\s*[/\-]\s*\d+(\s*[/\-]\s*\d+)?$",
            RegexOptions.Compiled
        );

        private static readonly string[] SafeClipboardFormats = new[]
        {
            DataFormats.UnicodeText,
            DataFormats.Text,
            DataFormats.Html,
            DataFormats.Rtf,
            DataFormats.CommaSeparatedValue,
            DataFormats.FileDrop
        };

        public static string SanitizeCellText(string value, bool trim = false)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            var sb = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                sb.Append(c < 0x20 ? ' ' : c);
            }

            string result = sb.ToString();
            return trim ? result.Trim() : result;
        }

        public static string EscapeTsvField(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            if (value.IndexOf('"') >= 0 || value.IndexOf('\t') >= 0 || value.IndexOf('\r') >= 0 || value.IndexOf('\n') >= 0)
            {
                return "\"" + value.Replace("\"", "\"\"") + "\"";
            }

            return value;
        }

        public static bool RequiresTypedXmlPaste(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return false;
            }

            string trimmed = value.Trim();
            char first = trimmed[0];
            if (first == '=' || first == '+' || first == '-' || first == '@')
            {
                return true;
            }

            if (string.Equals(trimmed, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(trimmed, "FALSE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(trimmed, "ИСТИНА", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(trimmed, "ЛОЖЬ", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (FractionOrRangeRegex.IsMatch(trimmed))
            {
                return true;
            }

            if (double.TryParse(trimmed, NumberStyles.Any, CultureInfo.CurrentCulture, out _) ||
                double.TryParse(trimmed, NumberStyles.Any, CultureInfo.InvariantCulture, out _))
            {
                return true;
            }

            if (DateTime.TryParse(trimmed, CultureInfo.CurrentCulture, DateTimeStyles.NoCurrentDateDefault, out _) ||
                DateTime.TryParse(trimmed, CultureInfo.InvariantCulture, DateTimeStyles.NoCurrentDateDefault, out _))
            {
                return true;
            }

            return false;
        }

        public static string BuildXmlSpreadsheetPayload(params string[] values)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
            sb.Append("<?mso-application progid=\"Excel.Sheet\"?>");
            sb.Append("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">");
            sb.Append("<Worksheet ss:Name=\"Sheet1\"><Table><Row>");

            if (values != null)
            {
                foreach (string raw in values)
                {
                    string escaped = SecurityElement.Escape(raw ?? string.Empty) ?? string.Empty;
                    sb.Append("<Cell><Data ss:Type=\"String\">");
                    sb.Append(escaped);
                    sb.Append("</Data></Cell>");
                }
            }

            sb.Append("</Row></Table></Worksheet></Workbook>");
            return sb.ToString();
        }

        public static (bool Success, string Message) InsertItem(Excel.Application excelApp, CatalogItem item, PluginConfig config)
        {
            if (item == null)
            {
                return (false, "Позиция не выбрана.");
            }

            string designation = SanitizeCellText(item.Designation);
            string name = SanitizeCellText(item.Name);

            return InsertRowValues(excelApp, new[] { designation, name }, $"Вставлено: {designation}", config);
        }

        public static (bool Success, string Message) InsertSingleValue(Excel.Application excelApp, string value, PluginConfig config)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return (false, "Значение для вставки пустое.");
            }

            string cleanValue = SanitizeCellText(value, trim: true);
            if (string.IsNullOrEmpty(cleanValue))
            {
                return (false, "Значение для вставки пустое.");
            }

            return InsertRowValues(excelApp, new[] { cleanValue }, $"Вставлен ТП: {cleanValue}", config);
        }

        private static (bool Success, string Message) InsertRowValues(
            Excel.Application excelApp,
            string[] values,
            string successMessage,
            PluginConfig config)
        {
            if (excelApp == null)
            {
                return (false, "Приложение Excel не подключено.");
            }

            if (values == null || values.Length == 0)
            {
                return (false, "Нет данных для вставки.");
            }

            Excel.Range activeCell = null;
            Excel.Worksheet worksheet = null;
            Excel.Range wsRows = null;
            Excel.Range wsColumns = null;
            Excel.Range nextRowCell = null;
            object commandBars = null;
            MemoryStream xmlStream = null;
            var targetCells = new List<Excel.Range>(values.Length);

            try
            {
                if (!excelApp.Ready)
                {
                    return (false, "Excel занят. Завершите текущую операцию в Excel.");
                }

                try
                {
                    activeCell = excelApp.ActiveCell;
                }
                catch (COMException comEx) when (comEx.ErrorCode == VBA_E_IGNORE)
                {
                    return (false, "Excel находится в режиме редактирования ячейки. Нажмите Enter или Esc на листе и повторите.");
                }

                if (activeCell == null)
                {
                    return (false, "На листе Excel не выбрана активная ячейка.");
                }

                worksheet = activeCell.Worksheet;
                if (worksheet != null && worksheet.ProtectContents)
                {
                    return (false, "Лист Excel защищен от изменений. Снимите защиту листа.");
                }

                int maxRows = 1048576;
                int maxCols = 16384;
                if (worksheet != null)
                {
                    wsRows = worksheet.Rows;
                    wsColumns = worksheet.Columns;
                    maxRows = wsRows.Count;
                    maxCols = wsColumns.Count;
                }

                int startRow = activeCell.Row;
                int startCol = activeCell.Column;
                if (startCol + values.Length - 1 > maxCols)
                {
                    return (false, "Невозможно вставить позицию: недостаточно столбцов справа (активная ячейка у края листа).");
                }

                bool hasExistingData = false;
                for (int i = 0; i < values.Length; i++)
                {
                    Excel.Range cell = (i == 0) ? activeCell : activeCell.Offset[0, i];
                    if (i > 0)
                    {
                        targetCells.Add(cell);
                    }

                    if (IsMergedCell(cell))
                    {
                        return (false, "Вставка невозможна: целевая или соседняя ячейка является объединённой.");
                    }

                    if (config != null && config.ConfirmOverwrite && !hasExistingData)
                    {
                        object existingVal = cell.Value2;
                        if (existingVal != null && !string.IsNullOrWhiteSpace(Convert.ToString(existingVal, CultureInfo.CurrentCulture)))
                        {
                            hasExistingData = true;
                        }
                    }
                }

                if (hasExistingData && !ConfirmOverwriteWithUser(excelApp))
                {
                    return (false, "Вставка отменена пользователем.");
                }

                bool useTypedXml = values.Any(RequiresTypedXmlPaste);
                bool usedFallbackDirectWrite = false;
                DataObject previousClipboardSnapshot = SnapshotClipboard();

                try
                {
                    commandBars = excelApp.CommandBars;
                    bool pasteVerified = false;

                    for (int attempt = 0; attempt < 2; attempt++)
                    {
                        if (useTypedXml)
                        {
                            if (xmlStream != null)
                            {
                                try { xmlStream.Dispose(); } catch { }
                                xmlStream = null;
                            }

                            string xml = BuildXmlSpreadsheetPayload(values);
                            byte[] xmlBytes = Encoding.UTF8.GetBytes(xml);
                            xmlStream = new MemoryStream(xmlBytes, writable: false);
                            var xmlData = new DataObject();
                            xmlData.SetData("XML Spreadsheet", xmlStream);
                            Clipboard.SetDataObject(xmlData, true, 5, 50);
                        }
                        else
                        {
                            string pasteText = string.Join("\t", values.Select(EscapeTsvField));
                            Clipboard.SetDataObject(pasteText, true, 5, 50);
                        }

                        activeCell.Select();
                        ((dynamic)commandBars).ExecuteMso("Paste");

                        if (VerifyPastedCells(activeCell, targetCells, values))
                        {
                            pasteVerified = true;
                            break;
                        }
                    }

                    if (!pasteVerified)
                    {
                        throw new InvalidOperationException("ExecuteMso('Paste') не записал данные в целевую ячейку.");
                    }
                }
                catch (Exception pasteEx)
                {
                    AddIn.Log($"ExecuteMso('Paste') fallback to direct Value2 write: {pasteEx.Message}");
                    usedFallbackDirectWrite = true;

                    try
                    {
                        for (int i = 0; i < values.Length; i++)
                        {
                            Excel.Range cell = (i == 0) ? activeCell : targetCells[i - 1];
                            string val = values[i] ?? string.Empty;
                            cell.Value2 = RequiresTypedXmlPaste(val) ? ("'" + val) : val;
                        }
                    }
                    catch (Exception writeEx)
                    {
                        return (false, $"Ошибка записи в ячейку: {writeEx.Message}");
                    }
                }
                finally
                {
                    RestoreClipboard(previousClipboardSnapshot);

                    if (xmlStream != null)
                    {
                        try { xmlStream.Dispose(); } catch { }
                        xmlStream = null;
                    }
                }

                if (config != null && config.AutoAdvanceRow && startRow < maxRows)
                {
                    try
                    {
                        nextRowCell = activeCell.Offset[1, 0];
                        nextRowCell.Select();
                    }
                    catch { }
                }

                string finalMessage = usedFallbackDirectWrite
                    ? successMessage + " (без отмены Ctrl+Z)"
                    : successMessage;

                return (true, finalMessage);
            }
            catch (COMException comEx)
            {
                if (comEx.ErrorCode == VBA_E_IGNORE)
                {
                    return (false, "Excel находится в режиме редактирования ячейки. Нажмите Enter или Esc на листе и повторите.");
                }

                return (false, $"Ошибка Excel COM (0x{comEx.ErrorCode:X8}): {comEx.Message}");
            }
            catch (Exception ex)
            {
                return (false, $"Ошибка вставки: {ex.Message}");
            }
            finally
            {
                if (xmlStream != null)
                {
                    try { xmlStream.Dispose(); } catch { }
                }

                foreach (var cell in targetCells)
                {
                    ReleaseComObjectSafe(cell);
                }

                ReleaseComObjectSafe(nextRowCell);
                ReleaseComObjectSafe(commandBars);
                ReleaseComObjectSafe(wsColumns);
                ReleaseComObjectSafe(wsRows);
                ReleaseComObjectSafe(worksheet);
                ReleaseComObjectSafe(activeCell);
            }
        }

        private static bool VerifyPastedCells(Excel.Range activeCell, List<Excel.Range> targetCells, string[] values)
        {
            for (int i = 0; i < values.Length; i++)
            {
                string expected = values[i] ?? string.Empty;
                if (expected.Length == 0)
                {
                    continue;
                }

                Excel.Range cell = (i == 0) ? activeCell : targetCells[i - 1];
                object actualObj = cell.Value2;
                if (actualObj == null)
                {
                    return false;
                }

                string actual = Convert.ToString(actualObj, CultureInfo.CurrentCulture) ?? string.Empty;
                if (!string.Equals(actual, expected, StringComparison.Ordinal))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsMergedCell(Excel.Range cell)
        {
            if (cell == null)
            {
                return false;
            }

            try
            {
                object mergeState = cell.MergeCells;
                return mergeState is bool isMerged && isMerged;
            }
            catch
            {
                return false;
            }
        }

        private static bool ConfirmOverwriteWithUser(Excel.Application excelApp)
        {
            const string msg = "В целевой или соседней ячейке уже есть данные.\r\nПерезаписать их?";
            IntPtr hwnd = IntPtr.Zero;
            try
            {
                if (excelApp != null)
                {
                    hwnd = new IntPtr(excelApp.Hwnd);
                }
            }
            catch { }

            DialogResult result = hwnd != IntPtr.Zero
                ? MessageBox.Show(new WindowOwner(hwnd), msg, "Подтверждение перезаписи", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                : MessageBox.Show(msg, "Подтверждение перезаписи", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            return result == DialogResult.Yes;
        }

        internal static DataObject SnapshotClipboard()
        {
            try
            {
                IDataObject current = Clipboard.GetDataObject();
                if (current == null)
                {
                    return null;
                }

                var snapshot = new DataObject();
                bool hasData = false;

                foreach (string format in SafeClipboardFormats)
                {
                    try
                    {
                        if (!current.GetDataPresent(format, autoConvert: false))
                        {
                            continue;
                        }

                        object data = current.GetData(format, autoConvert: false);
                        if (data != null)
                        {
                            snapshot.SetData(format, false, data);
                            hasData = true;
                        }
                    }
                    catch { }
                }

                return hasData ? snapshot : null;
            }
            catch
            {
                return null;
            }
        }

        internal static void RestoreClipboard(DataObject snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            try
            {
                Clipboard.SetDataObject(snapshot, true, 5, 50);
            }
            catch { }
        }

        private static void ReleaseComObjectSafe(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try { Marshal.ReleaseComObject(comObj); } catch { }
            }
        }

        private class WindowOwner : IWin32Window
        {
            private readonly IntPtr _hwnd;
            public WindowOwner(IntPtr handle) { _hwnd = handle; }
            public IntPtr Handle => _hwnd;
        }
    }
}
