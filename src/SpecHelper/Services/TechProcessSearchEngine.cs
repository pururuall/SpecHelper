using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    [ComVisible(false)]
    public static class TechProcessSearchEngine
    {
        public static Dictionary<string, TechOperationItem> BuildOperationLookup(TechProcessCatalogData data)
        {
            var lookup = new Dictionary<string, TechOperationItem>(StringComparer.OrdinalIgnoreCase);
            if (data == null || data.OperationSheets == null)
            {
                return lookup;
            }

            foreach (var sheet in data.OperationSheets)
            {
                if (sheet.Value == null)
                {
                    continue;
                }

                foreach (var op in sheet.Value)
                {
                    if (op == null || string.IsNullOrWhiteSpace(op.Code))
                    {
                        continue;
                    }

                    string code = op.Code.Trim();
                    if (!lookup.ContainsKey(code))
                    {
                        lookup[code] = op;
                    }
                }
            }

            return lookup;
        }

        public static string DecodeRoute(TechProcessItem tp, IDictionary<string, TechOperationItem> opLookup)
        {
            if (tp == null || tp.OperationCodes == null || tp.OperationCodes.Count == 0)
            {
                return string.Empty;
            }

            var parts = new List<string>(tp.OperationCodes.Count);
            foreach (var rawCode in tp.OperationCodes)
            {
                if (string.IsNullOrWhiteSpace(rawCode))
                {
                    continue;
                }

                string code = rawCode.Trim();
                if (opLookup != null &&
                    opLookup.TryGetValue(code, out var op) &&
                    op != null &&
                    !string.IsNullOrWhiteSpace(op.Name))
                {
                    parts.Add($"{code} {op.Name.Trim()}");
                }
                else
                {
                    parts.Add(code);
                }
            }

            return string.Join(" \u2192 ", parts);
        }

        public static int CountExtraOperations(TechProcessItem tp, ICollection<string> selectedOperationCodes)
        {
            if (tp == null || tp.OperationCodes == null || tp.OperationCodes.Count == 0)
            {
                return 0;
            }

            var uniqueCodes = new HashSet<string>(
                tp.OperationCodes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(c => c.Trim()),
                StringComparer.OrdinalIgnoreCase);

            if (selectedOperationCodes == null || selectedOperationCodes.Count == 0)
            {
                return uniqueCodes.Count;
            }

            var selectedSet = selectedOperationCodes as HashSet<string>;
            if (selectedSet == null || selectedSet.Comparer != StringComparer.OrdinalIgnoreCase)
            {
                selectedSet = new HashSet<string>(
                    selectedOperationCodes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(c => c.Trim()),
                    StringComparer.OrdinalIgnoreCase);
            }

            int extra = 0;
            foreach (var code in uniqueCodes)
            {
                if (!selectedSet.Contains(code))
                {
                    extra++;
                }
            }

            return extra;
        }

        public static string BuildDetailsText(
            TechProcessItem tp,
            IDictionary<string, TechOperationItem> opLookup,
            ICollection<string> selectedOperationCodes = null)
        {
            if (tp == null)
            {
                return string.Empty;
            }

            var lines = new List<string>(4);
            string header = string.IsNullOrWhiteSpace(tp.Name)
                ? tp.Designation
                : $"{tp.Designation} \u2014 {tp.Name}";
            lines.Add(header);

            bool hasOps = tp.OperationCodes != null && tp.OperationCodes.Count > 0;
            if (hasOps)
            {
                lines.Add("Маршрут: " + DecodeRoute(tp, opLookup));
            }
            else
            {
                lines.Add("Маршрут: без состава операций");
            }

            if (selectedOperationCodes != null && selectedOperationCodes.Count > 0 && hasOps)
            {
                int extra = CountExtraOperations(tp, selectedOperationCodes);
                lines.Add(extra == 0 ? "Совпадение: точное" : $"Совпадение: +{extra} доп. опер.");
            }

            if (!string.IsNullOrWhiteSpace(tp.Comment))
            {
                lines.Add("Комментарий: " + tp.Comment.Trim());
            }

            return string.Join("\r\n", lines);
        }

        public static List<TechOperationItem> FilterOperations(IEnumerable<TechOperationItem> operations, string query)
        {
            if (operations == null)
            {
                return new List<TechOperationItem>();
            }

            string[] tokens = CatalogSearchEngine.Tokenize(query);
            if (tokens.Length == 0)
            {
                return operations.Where(o => o != null).ToList();
            }

            var result = new List<TechOperationItem>();
            foreach (var op in operations)
            {
                if (op != null && CatalogSearchEngine.MatchesTokens(tokens, op.Code, op.Name, op.Comment))
                {
                    result.Add(op);
                }
            }

            return result;
        }

        public static List<TechProcessItem> FilterAndRankProcesses(
            IEnumerable<TechProcessItem> processes,
            ICollection<string> selectedOperationCodes,
            string query,
            IDictionary<string, TechOperationItem> opLookup = null)
        {
            if (processes == null)
            {
                return new List<TechProcessItem>();
            }

            HashSet<string> selectedSet = null;
            if (selectedOperationCodes != null && selectedOperationCodes.Count > 0)
            {
                selectedSet = new HashSet<string>(
                    selectedOperationCodes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(c => c.Trim()),
                    StringComparer.OrdinalIgnoreCase);
                if (selectedSet.Count == 0)
                {
                    selectedSet = null;
                }
            }

            string[] tokens = CatalogSearchEngine.Tokenize(query);
            var matched = new List<TechProcessItem>();

            foreach (var tp in processes)
            {
                if (tp == null)
                {
                    continue;
                }

                if (selectedSet != null)
                {
                    bool containsAllSelected = true;
                    foreach (var reqCode in selectedSet)
                    {
                        if (tp.OperationCodes == null ||
                            !tp.OperationCodes.Any(c => string.Equals(c?.Trim(), reqCode, StringComparison.OrdinalIgnoreCase)))
                        {
                            containsAllSelected = false;
                            break;
                        }
                    }

                    if (!containsAllSelected)
                    {
                        continue;
                    }
                }

                if (tokens.Length > 0)
                {
                    var fields = new List<string>(4 + (tp.OperationCodes != null ? tp.OperationCodes.Count * 3 : 0))
                    {
                        tp.Designation,
                        tp.Name,
                        tp.Comment,
                        tp.Composition
                    };

                    if (tp.OperationCodes != null)
                    {
                        foreach (var rawCode in tp.OperationCodes)
                        {
                            if (string.IsNullOrWhiteSpace(rawCode))
                            {
                                continue;
                            }

                            string code = rawCode.Trim();
                            fields.Add(code);
                            if (opLookup != null && opLookup.TryGetValue(code, out var op) && op != null)
                            {
                                fields.Add(op.Name);
                                fields.Add(op.Comment);
                            }
                        }
                    }

                    if (!CatalogSearchEngine.MatchesTokens(tokens, fields.ToArray()))
                    {
                        continue;
                    }
                }

                matched.Add(tp);
            }

            if (selectedSet != null)
            {
                var naturalComparer = Comparer<string>.Create(SortableBindingList<string>.CompareNaturalStrings);
                return matched
                    .OrderBy(tp => CountExtraOperations(tp, selectedSet))
                    .ThenBy(tp => tp.OperationCodes?.Count ?? 0)
                    .ThenBy(tp => tp.Designation, naturalComparer)
                    .ToList();
            }

            return matched;
        }
    }
}
