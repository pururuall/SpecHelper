using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using ExcelDataReader;
using SpecHelper.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.Services
{
    public sealed class TemplateLoadResult
    {
        public List<TemplateItem> Templates { get; set; } = new List<TemplateItem>();
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = string.Empty;
        public int SkippedEmptyTemplates { get; set; }
    }

    public static class TemplateService
    {
        private const int VBA_E_IGNORE = unchecked((int)0x800AC472);
        // Основные столбцы спецификации A..S (0..18). Заметки/расчёты в столбцах T..AA не должны склеивать шаблоны.
        private const int CoreTemplateColumnCount = 19;

        private static Excel.Workbook _cachedWorkbook = null;
        private static string _cachedWorkbookPath = null;
        private static bool _isOpenedByUs = false;
        private static readonly object _syncLock = new object();

        private static readonly Regex RefY1Regex = new Regex(
            @"(?<![A-Za-z0-9_])\$?Y\$?1(?![0-9])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled
        );

        private static readonly Regex RefZ1Regex = new Regex(
            @"(?<![A-Za-z0-9_])\$?Z\$?1(?![0-9])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled
        );

        private sealed class TemplateInsertRecord
        {
            public string WorkbookFullName { get; set; }
            public string WorkbookName { get; set; }
            public string WorksheetName { get; set; }
            public string TemplateName { get; set; }
            public int StartRow { get; set; }
            public int RowCount { get; set; }
        }

        private static TemplateInsertRecord _lastInsertRecord;

        public static bool CanUndoLastInsert
        {
            get
            {
                lock (_syncLock)
                {
                    return _lastInsertRecord != null;
                }
            }
        }

        public static string GetTemplatesFilePath(PluginConfig config)
        {
            if (config != null && !string.IsNullOrWhiteSpace(config.TemplatesPath) && File.Exists(config.TemplatesPath))
            {
                return config.TemplatesPath;
            }

            string[] searchFolders = new string[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SpecHelper", "databases"),
                Path.Combine(Path.GetDirectoryName(typeof(TemplateService).Assembly.Location) ?? "", "databases"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SpecHelper", "databases"),
                @"D:\EXCEL mibil\databases"
            };

            foreach (var folder in searchFolders)
            {
                if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) continue;
                string candidate = Path.Combine(folder, "Шаблоны.xlsx");
                if (File.Exists(candidate))
                {
                    if (config != null)
                    {
                        config.TemplatesPath = candidate;
                        ConfigManager.Save(config);
                    }
                    return candidate;
                }
            }

            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SpecHelper", "databases", "Шаблоны.xlsx");
        }

        public static List<TemplateItem> LoadTemplates(string filePath)
        {
            return LoadTemplatesWithStatus(filePath).Templates;
        }

        public static TemplateLoadResult LoadTemplatesWithStatus(
            string filePath,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (string.IsNullOrWhiteSpace(filePath))
            {
                return new TemplateLoadResult
                {
                    Success = false,
                    ErrorMessage = "Путь к файлу шаблонов не указан в настройках."
                };
            }

            if (!File.Exists(filePath))
            {
                return new TemplateLoadResult
                {
                    Success = false,
                    ErrorMessage = $"Файл шаблонов не найден: {Path.GetFileName(filePath)}"
                };
            }

            FileStream stream = null;
            int retries = 4;
            int delayMs = 250;

            for (int i = 0; i < retries; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                    break;
                }
                catch (IOException ex)
                {
                    if (i == retries - 1)
                    {
                        AddIn.Log($"[TemplateService] Файл шаблонов заблокирован '{filePath}': {ex.Message}");
                        return new TemplateLoadResult
                        {
                            Success = false,
                            ErrorMessage = $"Файл шаблонов заблокирован другим процессом: {Path.GetFileName(filePath)}"
                        };
                    }
                    if (cancellationToken.CanBeCanceled)
                    {
                        if (cancellationToken.WaitHandle.WaitOne(delayMs))
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                        }
                    }
                    else
                    {
                        Thread.Sleep(delayMs);
                    }
                }
            }

            if (stream == null)
            {
                return new TemplateLoadResult
                {
                    Success = false,
                    ErrorMessage = $"Не удалось открыть файл шаблонов: {Path.GetFileName(filePath)}"
                };
            }

            try
            {
                using (stream)
                using (var reader = ExcelReaderFactory.CreateReader(stream))
                {
                    var dataSet = reader.AsDataSet(new ExcelDataSetConfiguration()
                    {
                        ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                        {
                            UseHeaderRow = false
                        }
                    });

                    if (dataSet.Tables.Count == 0)
                    {
                        return new TemplateLoadResult { Success = true };
                    }

                    return ParseTemplatesFromTable(dataSet.Tables[0]);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                AddIn.Log($"[TemplateService] Ошибка парсинга шаблонов '{filePath}': {ex.Message}");
                return new TemplateLoadResult
                {
                    Success = false,
                    ErrorMessage = $"Ошибка чтения файла шаблонов: {ex.Message}"
                };
            }
        }

        public static TemplateLoadResult ParseTemplatesFromTable(DataTable table)
        {
            var result = new TemplateLoadResult { Success = true };
            if (table == null || table.Rows.Count == 0)
            {
                return result;
            }

            int totalRows = table.Rows.Count;

            for (int r = 0; r < totalRows; r++)
            {
                var row = table.Rows[r];
                string colA = row[0]?.ToString()?.Trim() ?? string.Empty;
                string colB = row.Table.Columns.Count > 1 ? (row[1]?.ToString()?.Trim() ?? string.Empty) : string.Empty;

                if (colA == "#" && !string.IsNullOrEmpty(colB))
                {
                    string templateName = colB;
                    int headerRow = r + 1; // 1-based index in Excel

                    // Пропускаем пустые строки после заголовка (по схеме 2 пустые строки)
                    int startR = r + 1;
                    while (startR < totalRows && IsRowEmpty(table.Rows[startR]))
                    {
                        startR++;
                    }

                    if (startR >= totalRows)
                    {
                        result.SkippedEmptyTemplates++;
                        AddIn.Log($"[TemplateService] Пропущен пустой шаблон в конце листа: '{templateName}' (строка {headerRow}).");
                        break;
                    }

                    // Если сразу встретился следующий заголовок '#' — текущий шаблон пуст, не теряем следующий
                    string startColA = table.Rows[startR][0]?.ToString()?.Trim() ?? string.Empty;
                    if (startColA == "#")
                    {
                        result.SkippedEmptyTemplates++;
                        AddIn.Log($"[TemplateService] Пропущен пустой шаблон: '{templateName}' (строка {headerRow}).");
                        r = startR - 1;
                        continue;
                    }

                    int endR = startR;
                    int currR = startR;
                    while (currR < totalRows)
                    {
                        var cRow = table.Rows[currR];
                        string cA = cRow[0]?.ToString()?.Trim() ?? string.Empty;
                        if (cA == "#")
                        {
                            break;
                        }

                        if (IsRowEmpty(cRow))
                        {
                            // 2 последовательные пустые строки означают окончание блока шаблона
                            if (currR + 1 < totalRows && IsRowEmpty(table.Rows[currR + 1]))
                            {
                                break;
                            }
                        }
                        else
                        {
                            endR = currR;
                        }

                        currR++;
                    }

                    result.Templates.Add(new TemplateItem
                    {
                        Name = templateName,
                        HeaderRow = headerRow,
                        StartRow = startR + 1, // 1-based index in Excel
                        EndRow = endR + 1      // 1-based index in Excel
                    });

                    r = currR - 1;
                }
            }

            return result;
        }

        private static bool IsRowEmpty(DataRow row)
        {
            if (row == null) return true;
            int colLimit = Math.Min(CoreTemplateColumnCount, row.Table.Columns.Count);
            for (int c = 0; c < colLimit; c++)
            {
                var val = row[c]?.ToString()?.Trim();
                if (!string.IsNullOrEmpty(val)) return false;
            }
            return true;
        }

        public static void EnsureBackgroundWorkbookOpened(Excel.Application excelApp, string templatePath)
        {
            if (excelApp == null || string.IsNullOrWhiteSpace(templatePath) || !File.Exists(templatePath))
                return;

            try
            {
                GetOrOpenTemplateWorkbook(excelApp, templatePath);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TemplateService] Ошибка предзагрузки фоновой книги: {ex.Message}");
            }
        }

        public static bool IsBackgroundWorkbookOpen
        {
            get
            {
                lock (_syncLock)
                {
                    if (_cachedWorkbook == null || !_isOpenedByUs)
                    {
                        return false;
                    }

                    try
                    {
                        string _ = _cachedWorkbook.Name;
                        return true;
                    }
                    catch
                    {
                        return false;
                    }
                }
            }
        }

        internal static bool IsBackgroundWorkbook(Excel.Workbook wb)
        {
            if (wb == null)
            {
                return false;
            }

            lock (_syncLock)
            {
                if (_cachedWorkbook == null || !_isOpenedByUs)
                {
                    return false;
                }

                try
                {
                    string cachedFull = _cachedWorkbook.FullName;
                    string cachedName = _cachedWorkbook.Name;
                    string candidateFull = wb.FullName;
                    string candidateName = wb.Name;

                    if (!string.IsNullOrEmpty(cachedFull) && !string.IsNullOrEmpty(candidateFull) &&
                        string.Equals(cachedFull, candidateFull, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }

                    return !string.IsNullOrEmpty(cachedName) &&
                           string.Equals(cachedName, candidateName, StringComparison.OrdinalIgnoreCase);
                }
                catch
                {
                    return false;
                }
            }
        }

        private static string SafeGetFullPath(string path)
        {
            try
            {
                return string.IsNullOrWhiteSpace(path) ? string.Empty : Path.GetFullPath(path.Trim());
            }
            catch
            {
                return path?.Trim() ?? string.Empty;
            }
        }

        public static Excel.Workbook GetOrOpenTemplateWorkbook(Excel.Application excelApp, string templatePath)
        {
            lock (_syncLock)
            {
                string requestedFullPath = SafeGetFullPath(templatePath);

                if (_cachedWorkbook != null)
                {
                    try
                    {
                        // Проверка доступности COM-объекта и соответствия запрошенному пути
                        string cachedFullName = _cachedWorkbook.FullName;
                        string _ = _cachedWorkbook.Name;

                        bool pathMatches =
                            (!string.IsNullOrEmpty(_cachedWorkbookPath) &&
                             string.Equals(_cachedWorkbookPath, requestedFullPath, StringComparison.OrdinalIgnoreCase)) ||
                            (!string.IsNullOrEmpty(cachedFullName) &&
                             string.Equals(SafeGetFullPath(cachedFullName), requestedFullPath, StringComparison.OrdinalIgnoreCase));

                        if (pathMatches)
                        {
                            return _cachedWorkbook;
                        }

                        AddIn.Log($"[TemplateService] Путь к файлу шаблонов изменился ('{_cachedWorkbookPath}' -> '{requestedFullPath}'). Переоткрываем фоновую книгу.");
                        CloseBackgroundWorkbook();
                    }
                    catch
                    {
                        ReleaseComObjectSafe(_cachedWorkbook);
                        _cachedWorkbook = null;
                        _cachedWorkbookPath = null;
                        _isOpenedByUs = false;
                    }
                }

                if (excelApp == null || string.IsNullOrWhiteSpace(templatePath) || !File.Exists(templatePath))
                    return null;

                // Проверяем, открыта ли книга уже в Excel (например, самим пользователем)
                string templateFileName = Path.GetFileName(templatePath);
                Excel.Workbooks workbooks = null;
                try
                {
                    workbooks = excelApp.Workbooks;
                    int count = workbooks.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        Excel.Workbook wb = null;
                        bool matched = false;
                        try
                        {
                            wb = workbooks[i];
                            if (wb != null &&
                                (string.Equals(SafeGetFullPath(wb.FullName), requestedFullPath, StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(wb.Name, templateFileName, StringComparison.OrdinalIgnoreCase)))
                            {
                                _cachedWorkbook = wb;
                                _cachedWorkbookPath = requestedFullPath;
                                _isOpenedByUs = false;
                                matched = true;
                                return _cachedWorkbook;
                            }
                        }
                        finally
                        {
                            if (!matched && wb != null)
                            {
                                ReleaseComObjectSafe(wb);
                            }
                        }
                    }

                    // Открываем скрыто в фоновом режиме (ReadOnly: true, Visible = false)
                    _cachedWorkbook = workbooks.Open(
                        templatePath,
                        UpdateLinks: false,
                        ReadOnly: true
                    );
                    _cachedWorkbookPath = requestedFullPath;
                    _isOpenedByUs = true;
                    try { _cachedWorkbook.Saved = true; } catch { }

                    Excel.Windows windows = null;
                    Excel.Window firstWindow = null;
                    try
                    {
                        windows = _cachedWorkbook.Windows;
                        if (windows != null && windows.Count > 0)
                        {
                            firstWindow = windows[1];
                            firstWindow.Visible = false;
                        }
                    }
                    catch { }
                    finally
                    {
                        ReleaseComObjectSafe(firstWindow);
                        ReleaseComObjectSafe(windows);
                    }

                    try { _cachedWorkbook.Saved = true; } catch { }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[TemplateService] Ошибка фонового открытия книги шаблонов: {ex.Message}");
                    ReleaseComObjectSafe(_cachedWorkbook);
                    _cachedWorkbook = null;
                    _cachedWorkbookPath = null;
                    _isOpenedByUs = false;
                }
                finally
                {
                    ReleaseComObjectSafe(workbooks);
                }

                return _cachedWorkbook;
            }
        }

        public static void CloseBackgroundWorkbook()
        {
            lock (_syncLock)
            {
                if (_cachedWorkbook != null)
                {
                    try
                    {
                        if (_isOpenedByUs && _cachedWorkbook != null)
                        {
                            try { _cachedWorkbook.Saved = true; } catch { }
                            _cachedWorkbook.Close(false);
                        }
                    }
                    catch { }
                    finally
                    {
                        try
                        {
                            Marshal.ReleaseComObject(_cachedWorkbook);
                        }
                        catch { }
                        _cachedWorkbook = null;
                        _cachedWorkbookPath = null;
                        _isOpenedByUs = false;
                    }
                }
            }
        }

        public static (bool Success, string Message) InsertTemplate(Excel.Application excelApp, string templatePath, TemplateItem template)
        {
            if (excelApp == null)
            {
                return (false, "Excel не подключен.");
            }

            if (template == null)
            {
                return (false, "Шаблон не выбран. Выберите шаблон из списка.");
            }

            if (template.RowCount <= 0)
            {
                return (false, "Выбранный шаблон не содержит строк для вставки.");
            }

            if (string.IsNullOrWhiteSpace(templatePath) || !File.Exists(templatePath))
            {
                return (false, $"Файл шаблонов не найден:\n{templatePath}");
            }

            Excel.Range targetCell = null;
            Excel.Worksheet targetWs = null;
            Excel.Workbook targetWb = null;
            Excel.Range wsRows = null;
            Excel.Worksheet templateWs = null;
            Excel.Range rowStart = null;
            Excel.Range rowEnd = null;
            Excel.Range templateRowsRange = null;
            Excel.Range templateEntireRow = null;
            Excel.Range targetEntireRow = null;

            try
            {
                if (!excelApp.Ready)
                {
                    return (false, "Excel занят. Завершите текущую операцию в Excel.");
                }

                try
                {
                    targetCell = excelApp.ActiveCell;
                }
                catch (COMException comEx) when (comEx.ErrorCode == VBA_E_IGNORE)
                {
                    return (false, "Excel находится в режиме редактирования ячейки. Нажмите Enter или Esc на листе и повторите.");
                }

                if (targetCell == null)
                {
                    return (false, "На листе Excel не выбрана активная ячейка. Выделите ячейку в столбце A.");
                }

                targetWs = targetCell.Worksheet;
                if (targetWs != null && targetWs.ProtectContents)
                {
                    return (false, "Лист Excel защищен от изменений. Снимите защиту листа.");
                }

                int targetRow = targetCell.Row;
                if (targetRow == 1 && targetWs != null && IsRowNonEmpty(excelApp, targetWs, 1))
                {
                    return (false, "Нельзя вставлять шаблон в 1-ю строку с заголовками/параметрами (Y1/Z1). Выберите ячейку со 2-й строки.");
                }

                if (targetWs != null)
                {
                    wsRows = targetWs.Rows;
                    int maxRows = wsRows.Count;
                    if (targetRow + template.RowCount - 1 > maxRows)
                    {
                        return (false, "Недостаточно строк на листе для вставки шаблона.");
                    }
                }

                // Быстрое получение уже открытой фоновой книги (без задержки открытия с диска)
                Excel.Workbook templateWb = GetOrOpenTemplateWorkbook(excelApp, templatePath);
                if (templateWb == null)
                {
                    return (false, "Не удалось получить доступ к книге шаблонов.");
                }

                DataObject previousClipboard = ExcelInsertionService.SnapshotClipboard();

                try
                {
                    // Отключаем обновление экрана для исключения визуальных рывков
                    try
                    {
                        excelApp.ScreenUpdating = false;
                    }
                    catch { }

                    templateWs = (Excel.Worksheet)templateWb.Worksheets[1];
                    rowStart = (Excel.Range)templateWs.Rows[template.StartRow];
                    rowEnd = (Excel.Range)templateWs.Rows[template.EndRow];
                    templateRowsRange = templateWs.Range[rowStart, rowEnd];

                    List<string> missingParams = targetWs != null
                        ? DetectMissingDimensionParams(excelApp, templateWs, templateRowsRange, targetWs)
                        : new List<string>();

                    // 1. Копируем строки шаблона целиком
                    templateEntireRow = templateRowsRange.EntireRow;
                    templateEntireRow.Copy();

                    // 2. Вставляем со сдвигом существующих данных вниз
                    targetEntireRow = targetCell.EntireRow;
                    targetEntireRow.Insert(Excel.XlInsertShiftDirection.xlShiftDown);

                    // 3. Запоминаем вставку для одношаговой отмены
                    string wbFullName = string.Empty;
                    string wbName = string.Empty;
                    string wsName = string.Empty;
                    if (targetWs != null)
                    {
                        wsName = targetWs.Name ?? string.Empty;
                        targetWb = targetWs.Parent as Excel.Workbook;
                        if (targetWb != null)
                        {
                            wbFullName = targetWb.FullName ?? string.Empty;
                            wbName = targetWb.Name ?? string.Empty;
                        }
                    }

                    lock (_syncLock)
                    {
                        _lastInsertRecord = new TemplateInsertRecord
                        {
                            WorkbookFullName = wbFullName,
                            WorkbookName = wbName,
                            WorksheetName = wsName,
                            TemplateName = template.Name ?? string.Empty,
                            StartRow = targetRow,
                            RowCount = template.RowCount
                        };
                    }

                    string msg = $"Вставлен шаблон «{template.Name}» ({template.RowCount} строк)";
                    if (missingParams.Count > 0)
                    {
                        msg += $" — внимание: заполните {string.Join(", ", missingParams)} для расчёта формул!";
                    }

                    return (true, msg);
                }
                finally
                {
                    // Снимаем бегущую рамку выделения
                    try
                    {
                        excelApp.CutCopyMode = (Excel.XlCutCopyMode)0;
                    }
                    catch { }

                    ExcelInsertionService.RestoreClipboard(previousClipboard);

                    if (_cachedWorkbook != null && _isOpenedByUs)
                    {
                        try { _cachedWorkbook.Saved = true; } catch { }
                    }

                    // Гарантированно возвращаем обновление экрана
                    try
                    {
                        excelApp.ScreenUpdating = true;
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                return (false, $"Ошибка при вставке шаблона: {ex.Message}");
            }
            finally
            {
                ReleaseComObjectSafe(targetEntireRow);
                ReleaseComObjectSafe(templateEntireRow);
                ReleaseComObjectSafe(templateRowsRange);
                ReleaseComObjectSafe(rowEnd);
                ReleaseComObjectSafe(rowStart);
                ReleaseComObjectSafe(templateWs);
                ReleaseComObjectSafe(wsRows);
                ReleaseComObjectSafe(targetWb);
                ReleaseComObjectSafe(targetWs);
                ReleaseComObjectSafe(targetCell);
            }
        }

        public static (bool Success, string Message) UndoLastTemplateInsert(Excel.Application excelApp)
        {
            if (excelApp == null)
            {
                return (false, "Excel не подключен.");
            }

            TemplateInsertRecord record;
            lock (_syncLock)
            {
                record = _lastInsertRecord;
            }

            if (record == null)
            {
                return (false, "Нет вставленного шаблона для отмены.");
            }

            Excel.Workbook activeWb = null;
            Excel.Worksheet activeWs = null;
            Excel.Range rowStart = null;
            Excel.Range rowEnd = null;
            Excel.Range deleteRange = null;
            Excel.Range entireRow = null;

            try
            {
                if (!excelApp.Ready)
                {
                    return (false, "Excel занят. Завершите текущую операцию в Excel.");
                }

                activeWb = excelApp.ActiveWorkbook;
                activeWs = excelApp.ActiveSheet as Excel.Worksheet;
                if (activeWb == null || activeWs == null)
                {
                    return (false, "Нет активного листа Excel для отмены вставки шаблона.");
                }

                bool sameWorkbook =
                    (!string.IsNullOrEmpty(record.WorkbookFullName) &&
                     string.Equals(activeWb.FullName, record.WorkbookFullName, StringComparison.OrdinalIgnoreCase)) ||
                    string.Equals(activeWb.Name, record.WorkbookName, StringComparison.OrdinalIgnoreCase);

                bool sameWorksheet = string.Equals(activeWs.Name, record.WorksheetName, StringComparison.OrdinalIgnoreCase);

                if (!sameWorkbook || !sameWorksheet)
                {
                    return (false, $"Отмена возможна только на листе «{record.WorksheetName}» книги «{record.WorkbookName}», куда был вставлен шаблон.");
                }

                if (activeWs.ProtectContents)
                {
                    return (false, "Лист Excel защищен от изменений. Снимите защиту листа.");
                }

                try
                {
                    try
                    {
                        excelApp.ScreenUpdating = false;
                    }
                    catch { }

                    int endRow = record.StartRow + record.RowCount - 1;
                    rowStart = (Excel.Range)activeWs.Rows[record.StartRow];
                    rowEnd = (Excel.Range)activeWs.Rows[endRow];
                    deleteRange = activeWs.Range[rowStart, rowEnd];
                    entireRow = deleteRange.EntireRow;
                    entireRow.Delete(Excel.XlDeleteShiftDirection.xlShiftUp);

                    lock (_syncLock)
                    {
                        _lastInsertRecord = null;
                    }

                    return (true, $"Отменена вставка шаблона «{record.TemplateName}» (удалено строк: {record.RowCount})");
                }
                finally
                {
                    try
                    {
                        excelApp.ScreenUpdating = true;
                    }
                    catch { }
                }
            }
            catch (COMException comEx) when (comEx.ErrorCode == VBA_E_IGNORE)
            {
                return (false, "Excel находится в режиме редактирования ячейки. Нажмите Enter или Esc на листе и повторите.");
            }
            catch (Exception ex)
            {
                return (false, $"Ошибка при отмене вставки шаблона: {ex.Message}");
            }
            finally
            {
                ReleaseComObjectSafe(entireRow);
                ReleaseComObjectSafe(deleteRange);
                ReleaseComObjectSafe(rowEnd);
                ReleaseComObjectSafe(rowStart);
                ReleaseComObjectSafe(activeWs);
                ReleaseComObjectSafe(activeWb);
            }
        }

        private static bool IsRowNonEmpty(Excel.Application excelApp, Excel.Worksheet worksheet, int rowIndex)
        {
            Excel.Range rowRange = null;
            Excel.WorksheetFunction wf = null;
            try
            {
                rowRange = (Excel.Range)worksheet.Rows[rowIndex];
                wf = excelApp.WorksheetFunction;
                double count = wf.CountA(rowRange);
                return count > 0;
            }
            catch
            {
                return false;
            }
            finally
            {
                ReleaseComObjectSafe(wf);
                ReleaseComObjectSafe(rowRange);
            }
        }

        private static List<string> DetectMissingDimensionParams(
            Excel.Application excelApp,
            Excel.Worksheet templateWs,
            Excel.Range templateRowsRange,
            Excel.Worksheet targetWs)
        {
            var missing = new List<string>();
            Excel.Range usedRange = null;
            Excel.Range intersection = null;

            try
            {
                usedRange = templateWs.UsedRange;
                if (usedRange == null)
                {
                    return missing;
                }

                intersection = excelApp.Intersect(templateRowsRange, usedRange);
                if (intersection == null)
                {
                    return missing;
                }

                bool usesY1 = false;
                bool usesZ1 = false;

                object formulasObj = intersection.Formula;
                if (formulasObj is object[,] arr)
                {
                    int rLow = arr.GetLowerBound(0);
                    int rHigh = arr.GetUpperBound(0);
                    int cLow = arr.GetLowerBound(1);
                    int cHigh = arr.GetUpperBound(1);
                    for (int r = rLow; r <= rHigh && !(usesY1 && usesZ1); r++)
                    {
                        for (int c = cLow; c <= cHigh && !(usesY1 && usesZ1); c++)
                        {
                            string f = arr[r, c] as string;
                            if (!string.IsNullOrEmpty(f) && f.StartsWith("=", StringComparison.Ordinal))
                            {
                                if (!usesY1 && RefY1Regex.IsMatch(f)) usesY1 = true;
                                if (!usesZ1 && RefZ1Regex.IsMatch(f)) usesZ1 = true;
                            }
                        }
                    }
                }
                else if (formulasObj is string singleFormula && singleFormula.StartsWith("=", StringComparison.Ordinal))
                {
                    if (RefY1Regex.IsMatch(singleFormula)) usesY1 = true;
                    if (RefZ1Regex.IsMatch(singleFormula)) usesZ1 = true;
                }

                if (usesY1 && IsCellValueEmpty(targetWs, "Y1"))
                {
                    missing.Add("Y1");
                }
                if (usesZ1 && IsCellValueEmpty(targetWs, "Z1"))
                {
                    missing.Add("Z1");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TemplateService] Ошибка проверки Y1/Z1: {ex.Message}");
            }
            finally
            {
                ReleaseComObjectSafe(intersection);
                ReleaseComObjectSafe(usedRange);
            }

            return missing;
        }

        private static bool IsCellValueEmpty(Excel.Worksheet worksheet, string address)
        {
            Excel.Range cell = null;
            try
            {
                cell = worksheet.Range[address];
                object val = cell.Value2;
                return val == null || string.IsNullOrWhiteSpace(Convert.ToString(val));
            }
            catch
            {
                return false;
            }
            finally
            {
                ReleaseComObjectSafe(cell);
            }
        }

        private static void ReleaseComObjectSafe(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try { Marshal.ReleaseComObject(comObj); } catch { }
            }
        }

        public static void OpenTemplateFile(Excel.Application excelApp, string templatePath)
        {
            if (string.IsNullOrWhiteSpace(templatePath) || !File.Exists(templatePath))
            {
                MessageBox.Show($"Файл шаблонов не найден по пути:\n{templatePath}", "Шаблоны SpecHelper", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                // Безопасно закрываем фоновую скрытую книгу, чтобы пользователь мог открыть файл для редактирования
                CloseBackgroundWorkbook();

                if (excelApp != null)
                {
                    Excel.Workbooks workbooks = null;
                    Excel.Workbook openedWb = null;
                    try
                    {
                        workbooks = excelApp.Workbooks;
                        string fileName = Path.GetFileName(templatePath);
                        int count = workbooks.Count;

                        for (int i = 1; i <= count; i++)
                        {
                            Excel.Workbook wb = null;
                            try
                            {
                                wb = workbooks[i];
                                if (wb != null &&
                                    (string.Equals(wb.FullName, templatePath, StringComparison.OrdinalIgnoreCase) ||
                                     string.Equals(wb.Name, fileName, StringComparison.OrdinalIgnoreCase)))
                                {
                                    Excel.Windows windows = null;
                                    Excel.Window firstWindow = null;
                                    try
                                    {
                                        windows = wb.Windows;
                                        if (windows != null && windows.Count > 0)
                                        {
                                            firstWindow = windows[1];
                                            firstWindow.Visible = true;
                                        }
                                    }
                                    catch { }
                                    finally
                                    {
                                        ReleaseComObjectSafe(firstWindow);
                                        ReleaseComObjectSafe(windows);
                                    }

                                    wb.Activate();
                                    excelApp.Visible = true;
                                    return;
                                }
                            }
                            finally
                            {
                                ReleaseComObjectSafe(wb);
                            }
                        }

                        openedWb = workbooks.Open(templatePath, ReadOnly: false);
                        excelApp.Visible = true;
                        return;
                    }
                    finally
                    {
                        ReleaseComObjectSafe(openedWb);
                        ReleaseComObjectSafe(workbooks);
                    }
                }
            }
            catch { }

            try
            {
                Process.Start(new ProcessStartInfo(templatePath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Не удалось открыть файл шаблонов: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
