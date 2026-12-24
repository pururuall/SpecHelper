using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    public enum DatabaseKind
    {
        Materials,
        Hardware,
        Components,
        Templates,
        TechProcesses
    }

    public class DatabaseWatcher : IDisposable
    {
        public event Action<CatalogType, string> FileChanged;
        public event Action<DatabaseKind, string> DatabaseChanged;

        private const int DefaultPollIntervalMs = 30000;
        private const int ReconnectDelayMs = 3000;

        private readonly Dictionary<DatabaseKind, string> _watchedPaths = new Dictionary<DatabaseKind, string>();
        private readonly Dictionary<DatabaseKind, DateTime> _lastWriteTimesUtc = new Dictionary<DatabaseKind, DateTime>();
        private readonly Dictionary<string, FileSystemWatcher> _dirWatchers = new Dictionary<string, FileSystemWatcher>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<DatabaseKind, Timer> _debounceTimers = new Dictionary<DatabaseKind, Timer>();
        private readonly object _lock = new object();

        private Timer _pollTimer;
        private Timer _reconnectTimer;
        private PluginConfig _lastConfig;
        private int _debounceMs;
        private int _pollIntervalMs;
        private bool _autoSyncEnabled;
        private bool _disposed;

        public DatabaseWatcher(int debounceMs = 800, int pollIntervalMs = DefaultPollIntervalMs)
        {
            _debounceMs = Math.Max(200, debounceMs);
            _pollIntervalMs = Math.Max(0, pollIntervalMs);
        }

        public void UpdatePaths(PluginConfig config)
        {
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }

                _lastConfig = config;
                _debounceMs = Math.Max(200, config?.SyncDebounceMs ?? 800);
                _autoSyncEnabled = config?.AutoSyncEnabled ?? false;

                RebuildWatchersLocked();
            }
        }

        private void RebuildWatchersLocked()
        {
            DisposeWatchersAndTimersLocked();

            _watchedPaths.Clear();
            _lastWriteTimesUtc.Clear();

            if (_disposed || !_autoSyncEnabled || _lastConfig == null)
            {
                return;
            }

            RegisterPathLocked(DatabaseKind.Materials, _lastConfig.MaterialsPath);
            RegisterPathLocked(DatabaseKind.Hardware, _lastConfig.HardwarePath);
            RegisterPathLocked(DatabaseKind.Components, _lastConfig.ComponentsPath);
            RegisterPathLocked(DatabaseKind.Templates, _lastConfig.TemplatesPath);
            RegisterPathLocked(DatabaseKind.TechProcesses, _lastConfig.TechProcessesPath);

            // Создаём по одному наблюдателю на каждый уникальный каталог для надёжного перехвата atomic-save Excel (*.tmp -> rename)
            var directories = _watchedPaths.Values
                .Select(SafeGetDirectoryName)
                .Where(d => !string.IsNullOrEmpty(d) && Directory.Exists(d))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            foreach (string dir in directories)
            {
                try
                {
                    var watcher = new FileSystemWatcher(dir, "*")
                    {
                        IncludeSubdirectories = false,
                        InternalBufferSize = 32768,
                        NotifyFilter = NotifyFilters.LastWrite |
                                       NotifyFilters.Size |
                                       NotifyFilters.FileName |
                                       NotifyFilters.CreationTime
                    };

                    watcher.Changed += (s, e) => OnDirectoryFileEvent(dir, e.Name);
                    watcher.Created += (s, e) => OnDirectoryFileEvent(dir, e.Name);
                    watcher.Renamed += (s, e) =>
                    {
                        OnDirectoryFileEvent(dir, e.Name);
                        OnDirectoryFileEvent(dir, e.OldName);
                    };
                    watcher.Error += OnWatcherError;

                    watcher.EnableRaisingEvents = true;
                    _dirWatchers[dir] = watcher;
                }
                catch (Exception ex)
                {
                    AddIn.Log($"[DatabaseWatcher] Не удалось создать FileSystemWatcher для '{dir}': {ex.Message}");
                    ScheduleReconnectLocked();
                }
            }

            if (_pollIntervalMs > 0 && _watchedPaths.Count > 0)
            {
                _pollTimer = new Timer(OnPollTick, null, _pollIntervalMs, _pollIntervalMs);
            }
        }

        private void RegisterPathLocked(DatabaseKind kind, string rawPath)
        {
            if (string.IsNullOrWhiteSpace(rawPath))
            {
                return;
            }

            string fullPath = SafeGetFullPath(rawPath);
            if (string.IsNullOrEmpty(fullPath))
            {
                return;
            }

            _watchedPaths[kind] = fullPath;
            _lastWriteTimesUtc[kind] = SafeGetLastWriteTimeUtc(fullPath);
        }

        private void OnDirectoryFileEvent(string directory, string relativeName)
        {
            if (string.IsNullOrEmpty(relativeName))
            {
                return;
            }

            List<DatabaseKind> matchedKinds = null;
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }

                string candidateFileName = Path.GetFileName(relativeName);
                foreach (var kv in _watchedPaths)
                {
                    string watchedDir = SafeGetDirectoryName(kv.Value);
                    string watchedName = Path.GetFileName(kv.Value);
                    if (string.Equals(watchedDir, directory, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(watchedName, candidateFileName, StringComparison.OrdinalIgnoreCase))
                    {
                        if (matchedKinds == null)
                        {
                            matchedKinds = new List<DatabaseKind>(2);
                        }
                        matchedKinds.Add(kv.Key);
                    }
                }

                if (matchedKinds != null)
                {
                    foreach (var kind in matchedKinds)
                    {
                        ScheduleDebounceLocked(kind);
                    }
                }
            }
        }

        private void ScheduleDebounceLocked(DatabaseKind kind)
        {
            if (_disposed)
            {
                return;
            }

            if (_debounceTimers.TryGetValue(kind, out var existingTimer))
            {
                try { existingTimer.Change(_debounceMs, Timeout.Infinite); } catch { }
            }
            else
            {
                var newTimer = new Timer(OnDebounceElapsed, kind, _debounceMs, Timeout.Infinite);
                _debounceTimers[kind] = newTimer;
            }
        }

        private void OnDebounceElapsed(object state)
        {
            var kind = (DatabaseKind)state;
            string currentPath;

            lock (_lock)
            {
                if (_disposed || !_watchedPaths.TryGetValue(kind, out currentPath))
                {
                    return;
                }

                _lastWriteTimesUtc[kind] = SafeGetLastWriteTimeUtc(currentPath);
            }

            RaiseDatabaseChanged(kind, currentPath);
        }

        private void OnPollTick(object state)
        {
            List<KeyValuePair<DatabaseKind, string>> changed = null;

            lock (_lock)
            {
                if (_disposed || !_autoSyncEnabled)
                {
                    return;
                }

                foreach (var kv in _watchedPaths)
                {
                    DateTime currentWrite = SafeGetLastWriteTimeUtc(kv.Value);
                    if (currentWrite == DateTime.MinValue)
                    {
                        continue;
                    }

                    _lastWriteTimesUtc.TryGetValue(kv.Key, out var previousWrite);
                    if (currentWrite != previousWrite)
                    {
                        _lastWriteTimesUtc[kv.Key] = currentWrite;
                        if (changed == null)
                        {
                            changed = new List<KeyValuePair<DatabaseKind, string>>(2);
                        }
                        changed.Add(kv);
                    }
                }
            }

            if (changed != null)
            {
                foreach (var item in changed)
                {
                    RaiseDatabaseChanged(item.Key, item.Value);
                }
            }
        }

        private void OnWatcherError(object sender, ErrorEventArgs e)
        {
            AddIn.Log($"[DatabaseWatcher] Ошибка FileSystemWatcher: {e?.GetException()?.Message}. Планируем переподключение...");
            lock (_lock)
            {
                if (!_disposed)
                {
                    ScheduleReconnectLocked();
                }
            }
        }

        private void ScheduleReconnectLocked()
        {
            if (_disposed)
            {
                return;
            }

            if (_reconnectTimer == null)
            {
                _reconnectTimer = new Timer(_ =>
                {
                    lock (_lock)
                    {
                        if (!_disposed && _autoSyncEnabled && _lastConfig != null)
                        {
                            AddIn.Log("[DatabaseWatcher] Переподключение наблюдателей...");
                            RebuildWatchersLocked();
                        }
                    }
                }, null, ReconnectDelayMs, Timeout.Infinite);
            }
            else
            {
                try { _reconnectTimer.Change(ReconnectDelayMs, Timeout.Infinite); } catch { }
            }
        }

        private void RaiseDatabaseChanged(DatabaseKind kind, string filePath)
        {
            try
            {
                DatabaseChanged?.Invoke(kind, filePath);
            }
            catch (Exception ex)
            {
                AddIn.Log($"[DatabaseWatcher] Ошибка в обработчике DatabaseChanged ({kind}): {ex.Message}");
            }

            if (TryToCatalogType(kind, out var catalogType))
            {
                try
                {
                    FileChanged?.Invoke(catalogType, filePath);
                }
                catch (Exception ex)
                {
                    AddIn.Log($"[DatabaseWatcher] Ошибка в обработчике FileChanged ({catalogType}): {ex.Message}");
                }
            }
        }

        public static bool TryToCatalogType(DatabaseKind kind, out CatalogType catalogType)
        {
            switch (kind)
            {
                case DatabaseKind.Materials:
                    catalogType = CatalogType.Materials;
                    return true;
                case DatabaseKind.Hardware:
                    catalogType = CatalogType.Hardware;
                    return true;
                case DatabaseKind.Components:
                    catalogType = CatalogType.Components;
                    return true;
                default:
                    catalogType = CatalogType.Materials;
                    return false;
            }
        }

        private static string SafeGetFullPath(string path)
        {
            try
            {
                return Path.GetFullPath(path.Trim());
            }
            catch
            {
                return path?.Trim() ?? string.Empty;
            }
        }

        private static string SafeGetDirectoryName(string path)
        {
            try
            {
                return Path.GetDirectoryName(path) ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private static DateTime SafeGetLastWriteTimeUtc(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    return File.GetLastWriteTimeUtc(path);
                }
            }
            catch { }

            return DateTime.MinValue;
        }

        private void DisposeWatchersAndTimersLocked()
        {
            if (_pollTimer != null)
            {
                try { _pollTimer.Dispose(); } catch { }
                _pollTimer = null;
            }

            foreach (var watcher in _dirWatchers.Values)
            {
                try
                {
                    watcher.EnableRaisingEvents = false;
                    watcher.Dispose();
                }
                catch { }
            }
            _dirWatchers.Clear();

            foreach (var timer in _debounceTimers.Values)
            {
                try { timer.Dispose(); } catch { }
            }
            _debounceTimers.Clear();
        }

        public void Dispose()
        {
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }

                _disposed = true;

                if (_reconnectTimer != null)
                {
                    try { _reconnectTimer.Dispose(); } catch { }
                    _reconnectTimer = null;
                }

                DisposeWatchersAndTimersLocked();
                _watchedPaths.Clear();
                _lastWriteTimesUtc.Clear();
            }
        }
    }
}
