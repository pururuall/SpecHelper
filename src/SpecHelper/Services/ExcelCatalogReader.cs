using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using ExcelDataReader;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    public static class ExcelCatalogReader
    {
        private const int MaxHeaderSearchRows = 10;

        public static (CatalogNode RootNode, List<CatalogItem> AllItems) LoadCatalog(
            string filePath,
            CatalogType catalogType,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();

            var root = new CatalogNode("Все разделы", string.Empty);
            var allItems = new List<CatalogItem>();

            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return (root, allItems);
            }

            FileStream stream = OpenFileWithRetry(filePath, cancellationToken);
            if (stream == null)
            {
                return (root, allItems);
            }

            using (stream)
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                var result = reader.AsDataSet(new ExcelDataSetConfiguration()
                {
                    ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                    {
                        UseHeaderRow = false
                    }
                });

                return ParseCatalogFromDataSet(result, catalogType);
            }
        }

        public static (CatalogNode RootNode, List<CatalogItem> AllItems) ParseCatalogFromDataSet(
            DataSet dataSet,
            CatalogType catalogType)
        {
            var root = new CatalogNode("Все разделы", string.Empty);
            var allItems = new List<CatalogItem>();

            if (dataSet == null || dataSet.Tables.Count == 0)
            {
                return (root, allItems);
            }

            var detectedSheets = new List<(DataTable Table, HeaderMatch Match)>();
            foreach (DataTable table in dataSet.Tables)
            {
                if (table == null || table.Rows.Count < 2 || table.Columns.Count == 0)
                {
                    continue;
                }

                var match = DetectHeaderRow(table);
                if (match.MatchedRoles >= 1)
                {
                    detectedSheets.Add((table, match));
                }
            }

            if (detectedSheets.Count == 0)
            {
                // Fallback: первый непустой лист со старыми/нестандартными заголовками
                foreach (DataTable table in dataSet.Tables)
                {
                    if (table != null && table.Rows.Count >= 2 && table.Columns.Count > 0)
                    {
                        var fallback = new HeaderMatch
                        {
                            RowIndex = 0,
                            ColDesignation = 0,
                            ColName = table.Columns.Count > 1 ? 1 : -1,
                            ColFolder = table.Columns.Count > 2 ? 2 : -1,
                            MatchedRoles = 0
                        };
                        detectedSheets.Add((table, fallback));
                        break;
                    }
                }
            }

            bool multipleSheets = detectedSheets.Count > 1;
            foreach (var entry in detectedSheets)
            {
                ParseCatalogSheet(entry.Table, entry.Match, catalogType, multipleSheets, root, allItems);
            }

            return (root, allItems);
        }

        private struct HeaderMatch
        {
            public int RowIndex;
            public int ColDesignation;
            public int ColName;
            public int ColFolder;
            public int MatchedRoles;
        }

        private static HeaderMatch DetectHeaderRow(DataTable table)
        {
            var best = new HeaderMatch
            {
                RowIndex = -1,
                ColDesignation = -1,
                ColName = -1,
                ColFolder = -1,
                MatchedRoles = 0
            };

            int limit = Math.Min(MaxHeaderSearchRows, table.Rows.Count);
            for (int r = 0; r < limit; r++)
            {
                int colDesig = -1;
                int colName = -1;
                int colFolder = -1;
                var row = table.Rows[r];

                for (int c = 0; c < table.Columns.Count; c++)
                {
                    var val = row[c]?.ToString()?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(val))
                    {
                        continue;
                    }

                    if (colDesig == -1 && (
                        string.Equals(val, "Обозначение", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Артикул", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Код", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Шифр", StringComparison.OrdinalIgnoreCase)))
                    {
                        colDesig = c;
                    }
                    else if (colName == -1 && (
                        string.Equals(val, "Наименование", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Название", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Описание", StringComparison.OrdinalIgnoreCase)))
                    {
                        colName = c;
                    }
                    else if (colFolder == -1 && (
                        string.Equals(val, "Папка", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Наименование папки", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Категория", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Раздел", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(val, "Группа", StringComparison.OrdinalIgnoreCase)))
                    {
                        colFolder = c;
                    }
                }

                int roles = (colDesig >= 0 ? 1 : 0) + (colName >= 0 ? 1 : 0) + (colFolder >= 0 ? 1 : 0);
                if (roles > best.MatchedRoles)
                {
                    best = new HeaderMatch
                    {
                        RowIndex = r,
                        ColDesignation = colDesig,
                        ColName = colName,
                        ColFolder = colFolder,
                        MatchedRoles = roles
                    };
                }
            }

            return best;
        }

        private static void ParseCatalogSheet(
            DataTable table,
            HeaderMatch match,
            CatalogType catalogType,
            bool useSheetNameWhenFolderEmpty,
            CatalogNode root,
            List<CatalogItem> allItems)
        {
            int colDesignation = match.ColDesignation;
            int colName = match.ColName;
            int colFolder = match.ColFolder;

            if (match.MatchedRoles == 0)
            {
                if (colDesignation == -1) colDesignation = 0;
                if (colName == -1 && table.Columns.Count > 1) colName = 1;
                if (colFolder == -1 && table.Columns.Count > 2) colFolder = 2;
            }
            else
            {
                if (colDesignation == -1 && colName != 0 && colFolder != 0) colDesignation = 0;
                if (colName == -1 && table.Columns.Count > 1 && colDesignation != 1 && colFolder != 1) colName = 1;
            }

            var headerRow = table.Rows[match.RowIndex];
            var extraColumns = new List<KeyValuePair<int, string>>();
            var seenExtraNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int c = 0; c < table.Columns.Count; c++)
            {
                if (c == colDesignation || c == colName || c == colFolder)
                {
                    continue;
                }

                string headerName = headerRow[c]?.ToString()?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(headerName) && seenExtraNames.Add(headerName))
                {
                    extraColumns.Add(new KeyValuePair<int, string>(c, headerName));
                }
            }

            string sheetFallbackFolder = useSheetNameWhenFolderEmpty
                ? (table.TableName?.Trim() ?? string.Empty)
                : string.Empty;

            for (int r = match.RowIndex + 1; r < table.Rows.Count; r++)
            {
                var row = table.Rows[r];
                var designation = GetCellText(row, colDesignation);
                var name = GetCellText(row, colName);
                var folder = GetCellText(row, colFolder);

                if (string.IsNullOrEmpty(designation) && string.IsNullOrEmpty(name))
                {
                    continue;
                }

                if (string.IsNullOrEmpty(folder) && !string.IsNullOrEmpty(sheetFallbackFolder))
                {
                    folder = sheetFallbackFolder;
                }

                var item = new CatalogItem
                {
                    Designation = designation,
                    Name = name,
                    CategoryPath = folder,
                    CatalogType = catalogType
                };

                for (int e = 0; e < extraColumns.Count; e++)
                {
                    string extraVal = GetCellText(row, extraColumns[e].Key);
                    if (!string.IsNullOrEmpty(extraVal))
                    {
                        item.ExtraColumns[extraColumns[e].Value] = extraVal;
                    }
                }

                allItems.Add(item);
                AddCatalogItemToTree(root, item);
            }
        }

        public static TechProcessCatalogData LoadTechProcesses(
            string filePath,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();

            var data = new TechProcessCatalogData();
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return data;
            }

            FileStream stream = OpenFileWithRetry(filePath, cancellationToken);
            if (stream == null)
            {
                return data;
            }

            using (stream)
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                var result = reader.AsDataSet(new ExcelDataSetConfiguration()
                {
                    ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                    {
                        UseHeaderRow = false
                    }
                });

                if (result.Tables.Count == 0)
                {
                    return data;
                }

                // Ищем лист "Техпроцессы" (или берем первый лист)
                DataTable tpTable = null;
                foreach (DataTable t in result.Tables)
                {
                    if (string.Equals(t.TableName?.Trim(), "Техпроцессы", StringComparison.OrdinalIgnoreCase))
                    {
                        tpTable = t;
                        break;
                    }
                }
                if (tpTable == null)
                {
                    tpTable = result.Tables[0];
                }

                // Парсинг листа техпроцессов
                if (tpTable.Rows.Count >= 2)
                {
                    int colDesig = -1, colName = -1, colComment = -1, colComp = -1;
                    var header = tpTable.Rows[0];
                    for (int c = 0; c < tpTable.Columns.Count; c++)
                    {
                        var val = header[c]?.ToString()?.Trim() ?? string.Empty;
                        if (string.Equals(val, "Обозначение", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(val, "Код", StringComparison.OrdinalIgnoreCase))
                            colDesig = c;
                        else if (string.Equals(val, "Наименование", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(val, "Название", StringComparison.OrdinalIgnoreCase))
                            colName = c;
                        else if (string.Equals(val, "Комментарий", StringComparison.OrdinalIgnoreCase))
                            colComment = c;
                        else if (val.IndexOf("Состав", StringComparison.OrdinalIgnoreCase) >= 0)
                            colComp = c;
                    }

                    if (colDesig == -1) colDesig = 0;
                    if (colName == -1 && tpTable.Columns.Count > 1) colName = 1;
                    if (colComment == -1 && tpTable.Columns.Count > 2) colComment = 2;
                    if (colComp == -1)
                        colComp = tpTable.Columns.Count >= 5 ? 4 : tpTable.Columns.Count - 1;

                    for (int r = 1; r < tpTable.Rows.Count; r++)
                    {
                        var row = tpTable.Rows[r];
                        string desig = GetCellText(row, colDesig);
                        string name = GetCellText(row, colName);
                        string comment = GetCellText(row, colComment);
                        string comp = GetCellText(row, colComp);

                        if (string.IsNullOrEmpty(desig) && string.IsNullOrEmpty(name))
                            continue;

                        var codes = comp
                            .Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries)
                            .Select(x => x.Trim())
                            .Where(x => !string.IsNullOrEmpty(x))
                            .ToList();

                        data.Processes.Add(new TechProcessItem
                        {
                            Designation = desig,
                            Name = name,
                            Comment = comment,
                            Composition = comp,
                            OperationCodes = codes
                        });
                    }
                }

                // Все остальные листы в книге ("Операции новые", "ЦМК" и будущие) — вкладки операций
                foreach (DataTable opTable in result.Tables)
                {
                    if (opTable == tpTable || opTable.Rows.Count < 2)
                        continue;

                    int colCode = -1, colName = -1, colComment = -1;
                    var header = opTable.Rows[0];
                    for (int c = 0; c < opTable.Columns.Count; c++)
                    {
                        var val = header[c]?.ToString()?.Trim() ?? string.Empty;
                        if (string.Equals(val, "Обозначение", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(val, "Код", StringComparison.OrdinalIgnoreCase))
                            colCode = c;
                        else if (string.Equals(val, "Наименование", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(val, "Название", StringComparison.OrdinalIgnoreCase))
                            colName = c;
                        else if (string.Equals(val, "Комментарий", StringComparison.OrdinalIgnoreCase))
                            colComment = c;
                    }

                    if (colCode == -1) colCode = 0;
                    if (colName == -1 && opTable.Columns.Count > 1) colName = 1;
                    if (colComment == -1 && opTable.Columns.Count > 2) colComment = 2;

                    var ops = new List<TechOperationItem>();
                    for (int r = 1; r < opTable.Rows.Count; r++)
                    {
                        var row = opTable.Rows[r];
                        string code = GetCellText(row, colCode);
                        string name = GetCellText(row, colName);
                        string comment = GetCellText(row, colComment);

                        if (string.IsNullOrEmpty(code) && string.IsNullOrEmpty(name))
                            continue;

                        ops.Add(new TechOperationItem
                        {
                            Code = code,
                            Name = name,
                            Comment = comment,
                            SheetName = opTable.TableName
                        });
                    }

                    data.OperationSheets.Add(new KeyValuePair<string, List<TechOperationItem>>(opTable.TableName, ops));
                }
            }

            return data;
        }

        private static string GetCellText(DataRow row, int colIndex)
        {
            if (colIndex < 0 || colIndex >= row.Table.Columns.Count)
                return string.Empty;
            return row[colIndex]?.ToString()?.Trim() ?? string.Empty;
        }

        private static FileStream OpenFileWithRetry(string filePath, CancellationToken cancellationToken = default(CancellationToken))
        {
            int retries = 4;
            int delayMs = 250;

            for (int i = 0; i < retries; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    return new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                }
                catch (IOException)
                {
                    if (i == retries - 1)
                        throw;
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

            return null;
        }

        private static void AddCatalogItemToTree(CatalogNode root, CatalogItem item)
        {
            if (string.IsNullOrWhiteSpace(item.CategoryPath))
            {
                root.DirectItems.Add(item);
                return;
            }

            var parts = item.CategoryPath.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
            var currentNode = root;

            foreach (var part in parts)
            {
                currentNode = currentNode.FindOrCreateChild(part);
            }

            currentNode.DirectItems.Add(item);
        }
    }
}
