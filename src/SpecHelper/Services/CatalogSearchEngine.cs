using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    [ComVisible(false)]
    public static class CatalogSearchEngine
    {
        public static string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            var sb = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                char c = char.ToLowerInvariant(text[i]);
                switch (c)
                {
                    case 'ё':
                    case 'e':
                        sb.Append('е');
                        break;
                    case 'x':
                    case '\u00D7': // ×
                    case '*':
                        sb.Append('х'); // кириллическая 'х' (\u0445)
                        break;
                    case ',':
                        sb.Append('.');
                        break;
                    case '\u2013': // –
                    case '\u2014': // —
                    case '\u2212': // −
                        sb.Append('-');
                        break;
                    case 'a':
                        sb.Append('а');
                        break;
                    case 'c':
                        sb.Append('с');
                        break;
                    case 'h':
                        sb.Append('н');
                        break;
                    case 'k':
                        sb.Append('к');
                        break;
                    case 'm':
                        sb.Append('м');
                        break;
                    case 'o':
                        sb.Append('о');
                        break;
                    case 'p':
                        sb.Append('р');
                        break;
                    case 't':
                        sb.Append('т');
                        break;
                    default:
                        sb.Append(c);
                        break;
                }
            }

            return sb.ToString();
        }

        public static string[] Tokenize(string query)
        {
            if (string.IsNullOrWhiteSpace(query))
            {
                return new string[0];
            }

            return Normalize(query).Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
        }

        public static bool MatchesTokens(string[] normalizedTokens, params string[] fields)
        {
            if (normalizedTokens == null || normalizedTokens.Length == 0)
            {
                return true;
            }

            if (fields == null || fields.Length == 0)
            {
                return false;
            }

            var sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                string field = fields[i];
                if (string.IsNullOrEmpty(field))
                {
                    continue;
                }

                if (sb.Length > 0)
                {
                    sb.Append(' ');
                }
                sb.Append(Normalize(field));
            }

            if (sb.Length == 0)
            {
                return false;
            }

            string haystack = sb.ToString();
            for (int i = 0; i < normalizedTokens.Length; i++)
            {
                if (haystack.IndexOf(normalizedTokens[i], StringComparison.Ordinal) < 0)
                {
                    return false;
                }
            }

            return true;
        }

        public static bool Matches(string query, params string[] fields)
        {
            return MatchesTokens(Tokenize(query), fields);
        }

        public static List<CatalogItem> FilterCatalogItems(IEnumerable<CatalogItem> items, string query)
        {
            if (items == null)
            {
                return new List<CatalogItem>();
            }

            string[] tokens = Tokenize(query);
            if (tokens.Length == 0)
            {
                return items.Where(i => i != null).ToList();
            }

            var result = new List<CatalogItem>();
            foreach (var item in items)
            {
                if (item == null)
                {
                    continue;
                }

                if (item.ExtraColumns == null || item.ExtraColumns.Count == 0)
                {
                    if (MatchesTokens(tokens, item.Designation, item.Name, item.CategoryPath))
                    {
                        result.Add(item);
                    }
                }
                else
                {
                    var fields = new string[3 + item.ExtraColumns.Count];
                    fields[0] = item.Designation;
                    fields[1] = item.Name;
                    fields[2] = item.CategoryPath;
                    int idx = 3;
                    foreach (var val in item.ExtraColumns.Values)
                    {
                        fields[idx++] = val;
                    }

                    if (MatchesTokens(tokens, fields))
                    {
                        result.Add(item);
                    }
                }
            }

            return result;
        }

        public static string FormatCatalogItemDetails(CatalogItem item)
        {
            if (item == null)
            {
                return string.Empty;
            }

            var lines = new List<string>(2 + (item.ExtraColumns?.Count ?? 0));
            bool hasDesig = !string.IsNullOrWhiteSpace(item.Designation);
            bool hasName = !string.IsNullOrWhiteSpace(item.Name);

            if (hasDesig && hasName)
            {
                lines.Add($"{item.Designation} \u2014 {item.Name}");
            }
            else if (hasDesig)
            {
                lines.Add(item.Designation);
            }
            else if (hasName)
            {
                lines.Add(item.Name);
            }

            if (!string.IsNullOrWhiteSpace(item.CategoryPath))
            {
                lines.Add("Раздел: " + item.CategoryPath.Trim());
            }

            if (item.ExtraColumns != null && item.ExtraColumns.Count > 0)
            {
                foreach (var kv in item.ExtraColumns)
                {
                    if (!string.IsNullOrWhiteSpace(kv.Key) && !string.IsNullOrWhiteSpace(kv.Value))
                    {
                        lines.Add($"{kv.Key.Trim()}: {kv.Value.Trim()}");
                    }
                }
            }

            return string.Join("\r\n", lines);
        }

        public static List<TemplateItem> FilterTemplates(IEnumerable<TemplateItem> templates, string query)
        {
            if (templates == null)
            {
                return new List<TemplateItem>();
            }

            string[] tokens = Tokenize(query);
            if (tokens.Length == 0)
            {
                return templates.Where(t => t != null).ToList();
            }

            var result = new List<TemplateItem>();
            foreach (var template in templates)
            {
                if (template != null && MatchesTokens(tokens, template.Name))
                {
                    result.Add(template);
                }
            }

            return result;
        }
    }
}
