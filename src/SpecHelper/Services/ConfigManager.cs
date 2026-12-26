using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Newtonsoft.Json;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    public static class ConfigManager
    {
        public const int DefaultPaneWidth = 560;
        public const int MinPaneWidth = 320;
        public const int MaxPaneWidth = 1200;
        public const int DefaultPaneHeight = 360;
        public const int MinPaneHeight = 180;
        public const int MaxPaneHeight = 900;
        public const int DefaultCatalogSplitterHorizontal = 180;
        public const int DefaultCatalogSplitterVertical = 220;

        private static readonly object _ioLock = new object();

        private static readonly string ConfigDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "SpecHelper"
        );

        private static readonly string ConfigFilePath = Path.Combine(ConfigDirectory, "config.json");

        public static int ClampPaneWidth(int width)
        {
            if (width <= 0)
            {
                return DefaultPaneWidth;
            }
            return Math.Max(MinPaneWidth, Math.Min(MaxPaneWidth, width));
        }

        public static int ClampPaneHeight(int height)
        {
            if (height <= 0)
            {
                return DefaultPaneHeight;
            }
            return Math.Max(MinPaneHeight, Math.Min(MaxPaneHeight, height));
        }

        public static string NormalizeDockPosition(string dockPosition)
        {
            if (string.IsNullOrWhiteSpace(dockPosition))
            {
                return "Right";
            }

            switch (dockPosition.Trim().ToLowerInvariant())
            {
                case "left":
                    return "Left";
                case "bottom":
                    return "Bottom";
                case "top":
                    return "Top";
                default:
                    return "Right";
            }
        }

        public static int GetCatalogSplitterDistance(PluginConfig config, Orientation orientation)
        {
            if (config == null)
            {
                return orientation == Orientation.Horizontal
                    ? DefaultCatalogSplitterHorizontal
                    : DefaultCatalogSplitterVertical;
            }

            if (orientation == Orientation.Horizontal)
            {
                if (config.SplitterDistanceHorizontal > 0)
                {
                    return config.SplitterDistanceHorizontal;
                }
                if (config.SplitterDistance > 0)
                {
                    return config.SplitterDistance;
                }
                return DefaultCatalogSplitterHorizontal;
            }

            return config.SplitterDistanceVertical > 0
                ? config.SplitterDistanceVertical
                : DefaultCatalogSplitterVertical;
        }

        public static bool SetCatalogSplitterDistance(PluginConfig config, Orientation orientation, int distance)
        {
            if (config == null || distance <= 0)
            {
                return false;
            }

            if (orientation == Orientation.Horizontal)
            {
                if (config.SplitterDistanceHorizontal == distance && config.SplitterDistance == distance)
                {
                    return false;
                }
                config.SplitterDistanceHorizontal = distance;
                config.SplitterDistance = distance;
                return true;
            }

            if (config.SplitterDistanceVertical == distance)
            {
                return false;
            }
            config.SplitterDistanceVertical = distance;
            return true;
        }

        public static int GetTpSplitterDistance(PluginConfig config, Orientation orientation, int containerSize)
        {
            if (config != null)
            {
                int saved = orientation == Orientation.Horizontal
                    ? config.TpSplitterDistanceHorizontal
                    : config.TpSplitterDistanceVertical;
                if (saved > 0)
                {
                    return saved;
                }
            }

            return (int)(containerSize * 0.48);
        }

        public static bool SetTpSplitterDistance(PluginConfig config, Orientation orientation, int distance)
        {
            if (config == null || distance <= 0)
            {
                return false;
            }

            if (orientation == Orientation.Horizontal)
            {
                if (config.TpSplitterDistanceHorizontal == distance)
                {
                    return false;
                }
                config.TpSplitterDistanceHorizontal = distance;
                return true;
            }

            if (config.TpSplitterDistanceVertical == distance)
            {
                return false;
            }
            config.TpSplitterDistanceVertical = distance;
            return true;
        }

        public static PluginConfig Load()
        {
            try
            {
                lock (_ioLock)
                {
                    if (File.Exists(ConfigFilePath))
                    {
                        var json = File.ReadAllText(ConfigFilePath, Encoding.UTF8);
                        var config = JsonConvert.DeserializeObject<PluginConfig>(json);
                        if (config != null)
                        {
                            ValidateOrFillDefaults(config);
                            return config;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ConfigManager] Ошибка чтения конфигурации: {ex.Message}");
            }

            var defaultConfig = new PluginConfig();
            ValidateOrFillDefaults(defaultConfig);
            Save(defaultConfig);
            return defaultConfig;
        }

        public static void Save(PluginConfig config)
        {
            if (config == null)
            {
                return;
            }

            try
            {
                lock (_ioLock)
                {
                    if (!Directory.Exists(ConfigDirectory))
                    {
                        Directory.CreateDirectory(ConfigDirectory);
                    }

                    var json = JsonConvert.SerializeObject(config, Formatting.Indented);
                    File.WriteAllText(ConfigFilePath, json, new UTF8Encoding(false));
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ConfigManager] Ошибка записи конфигурации: {ex.Message}");
            }
        }

        public static string[] GetDefaultDatabaseSearchFolders()
        {
            var folders = new List<string>
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SpecHelper", "databases")
            };

            string assemblyDir = Path.GetDirectoryName(typeof(ConfigManager).Assembly.Location);
            if (!string.IsNullOrEmpty(assemblyDir))
            {
                folders.Add(Path.Combine(assemblyDir, "databases"));
            }

            folders.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SpecHelper", "databases"));
            return folders.ToArray();
        }

        public static void FillMissingDefaultPaths(PluginConfig config, IEnumerable<string> searchFolders = null)
        {
            if (config == null)
            {
                return;
            }

            // Список потенциальных каталогов для баз данных при первом запуске
            IEnumerable<string> folders = searchFolders ?? GetDefaultDatabaseSearchFolders();

            foreach (var folder in folders)
            {
                if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) continue;

                if (string.IsNullOrWhiteSpace(config.MaterialsPath) && File.Exists(Path.Combine(folder, "Материалы.xlsx")))
                {
                    config.MaterialsPath = Path.Combine(folder, "Материалы.xlsx");
                }
                if (string.IsNullOrWhiteSpace(config.HardwarePath) && File.Exists(Path.Combine(folder, "Метизы.xlsx")))
                {
                    config.HardwarePath = Path.Combine(folder, "Метизы.xlsx");
                }
                if (string.IsNullOrWhiteSpace(config.ComponentsPath) && File.Exists(Path.Combine(folder, "Комплектующие.xlsx")))
                {
                    config.ComponentsPath = Path.Combine(folder, "Комплектующие.xlsx");
                }
                if (string.IsNullOrWhiteSpace(config.TemplatesPath) && File.Exists(Path.Combine(folder, "Шаблоны.xlsx")))
                {
                    config.TemplatesPath = Path.Combine(folder, "Шаблоны.xlsx");
                }
                if (string.IsNullOrWhiteSpace(config.TechProcessesPath))
                {
                    string tpXls = Path.Combine(folder, "Техпроцессы.xls");
                    string tpXlsx = Path.Combine(folder, "Техпроцессы.xlsx");
                    if (File.Exists(tpXls))
                    {
                        config.TechProcessesPath = tpXls;
                    }
                    else if (File.Exists(tpXlsx))
                    {
                        config.TechProcessesPath = tpXlsx;
                    }
                }
            }
        }

        private static void ValidateOrFillDefaults(PluginConfig config)
        {
            FillMissingDefaultPaths(config);
        }
    }
}
