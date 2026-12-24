using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using SpecHelper.Models;

namespace SpecHelper.Services
{
    /// <summary>
    /// Общий кэш каталогов и единый DatabaseWatcher на весь экземпляр надстройки Excel.
    /// Исключает дублирование FileSystemWatcher и повторное чтение Excel-баз на каждое окно SDI.
    /// </summary>
    public sealed class CatalogStore : IDisposable
    {
        public event Action<CatalogType, string> CatalogFileChanged;
        public event Action<DatabaseKind, string> DatabaseFileChanged;
        public event Action<PluginConfig> ConfigUpdated;
        public event Action CatalogsReloaded;

        private readonly object _lock = new object();
        private readonly SemaphoreSlim _reloadGate = new SemaphoreSlim(1, 1);
        private readonly Dictionary<CatalogType, CatalogNode> _catalogRoots = new Dictionary<CatalogType, CatalogNode>();
        private readonly Dictionary<CatalogType, List<CatalogItem>> _catalogItems = new Dictionary<CatalogType, List<CatalogItem>>();
        private readonly Dictionary<CatalogType, string> _loadErrors = new Dictionary<CatalogType, string>();

        private PluginConfig _config;
        private DatabaseWatcher _watcher;
        private bool _isInitialized;
        private bool _isLoaded;
        private bool _disposed;

        public bool IsDisposed => _disposed;

        public bool IsLoaded
        {
            get
            {
                lock (_lock)
                {
                    return _isLoaded;
                }
            }
        }

        public PluginConfig Config
        {
            get
            {
                lock (_lock)
                {
                    if (_config == null)
                    {
                        _config = ConfigManager.Load();
                    }
                    return _config;
                }
            }
        }

        public void EnsureInitialized()
        {
            lock (_lock)
            {
                if (_disposed || _isInitialized)
                {
                    return;
                }

                if (_config == null)
                {
                    _config = ConfigManager.Load();
                }

                _watcher = new DatabaseWatcher(_config.SyncDebounceMs);
                _watcher.DatabaseChanged += OnWatcherDatabaseChanged;
                _watcher.UpdatePaths(_config);
                _isInitialized = true;
            }
        }

        public void EnsureLoaded()
        {
            EnsureInitialized();

            bool needLoad;
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }
                needLoad = !_isLoaded;
            }

            if (needLoad)
            {
                ReloadAll();
            }
        }

        public Task EnsureLoadedAsync(CancellationToken cancellationToken = default(CancellationToken))
        {
            EnsureInitialized();
            if (IsLoaded)
            {
                return Task.CompletedTask;
            }

            return ReloadAllAsync(cancellationToken);
        }

        public Task ReloadAllAsync(CancellationToken cancellationToken = default(CancellationToken))
        {
            return Task.Run(async () =>
            {
                bool entered = false;
                try
                {
                    if (_disposed || cancellationToken.IsCancellationRequested)
                    {
                        return;
                    }

                    await _reloadGate.WaitAsync(cancellationToken).ConfigureAwait(false);
                    entered = true;

                    PluginConfig cfg;
                    lock (_lock)
                    {
                        if (_disposed)
                        {
                            return;
                        }
                        if (_config == null)
                        {
                            _config = ConfigManager.Load();
                        }
                        cfg = _config;
                    }

                    ReloadSingle(CatalogType.Materials, cfg.MaterialsPath, cancellationToken);
                    ReloadSingle(CatalogType.Hardware, cfg.HardwarePath, cancellationToken);
                    ReloadSingle(CatalogType.Components, cfg.ComponentsPath, cancellationToken);

                    lock (_lock)
                    {
                        if (_disposed)
                        {
                            return;
                        }
                        _isLoaded = true;
                    }

                    CatalogsReloaded?.Invoke();
                }
                catch (OperationCanceledException)
                {
                }
                catch (ObjectDisposedException)
                {
                }
                catch (Exception ex)
                {
                    AddIn.Log($"[CatalogStore] Ошибка фоновой перезагрузки каталогов: {ex.Message}");
                }
                finally
                {
                    if (entered)
                    {
                        try { _reloadGate.Release(); } catch (ObjectDisposedException) { }
                    }
                }
            }, cancellationToken);
        }

        public void ReloadAll()
        {
            PluginConfig cfg;
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }
                if (_config == null)
                {
                    _config = ConfigManager.Load();
                }
                cfg = _config;
            }

            ReloadSingle(CatalogType.Materials, cfg.MaterialsPath);
            ReloadSingle(CatalogType.Hardware, cfg.HardwarePath);
            ReloadSingle(CatalogType.Components, cfg.ComponentsPath);

            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }
                _isLoaded = true;
            }

            CatalogsReloaded?.Invoke();
        }

        public void ReloadSingle(
            CatalogType type,
            string path,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();

            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }
            }

            if (string.IsNullOrWhiteSpace(path))
            {
                lock (_lock)
                {
                    if (!_disposed)
                    {
                        _catalogRoots.Remove(type);
                        _catalogItems.Remove(type);
                        _loadErrors[type] = "Путь к файлу базы не указан в настройках.";
                    }
                }
                return;
            }

            if (!File.Exists(path))
            {
                lock (_lock)
                {
                    if (!_disposed)
                    {
                        _catalogRoots.Remove(type);
                        _catalogItems.Remove(type);
                        _loadErrors[type] = $"Файл не найден: {Path.GetFileName(path)}";
                    }
                }
                return;
            }

            try
            {
                var result = ExcelCatalogReader.LoadCatalog(path, type, cancellationToken);
                lock (_lock)
                {
                    if (_disposed)
                    {
                        return;
                    }
                    _catalogRoots[type] = result.RootNode;
                    _catalogItems[type] = result.AllItems;
                    _loadErrors.Remove(type);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                AddIn.Log($"[CatalogStore] Ошибка загрузки {type} ('{path}'): {ex.Message}");
                lock (_lock)
                {
                    if (!_disposed)
                    {
                        _loadErrors[type] = $"Ошибка чтения ({Path.GetFileName(path)}): {ex.Message}";
                    }
                }
            }
        }

        public string GetLoadError(CatalogType type)
        {
            lock (_lock)
            {
                return _loadErrors.TryGetValue(type, out var err) ? err : null;
            }
        }

        public Dictionary<CatalogType, string> GetAllLoadErrors()
        {
            lock (_lock)
            {
                return new Dictionary<CatalogType, string>(_loadErrors);
            }
        }

        public (CatalogNode Root, List<CatalogItem> Items) GetCatalog(CatalogType type)
        {
            lock (_lock)
            {
                _catalogRoots.TryGetValue(type, out var root);
                _catalogItems.TryGetValue(type, out var items);
                return (root, items);
            }
        }

        public Task UpdateConfigAsync(
            PluginConfig newConfig,
            bool reloadAll = true,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            ApplyConfigUpdate(newConfig);

            if (reloadAll)
            {
                return ReloadAllAsync(cancellationToken);
            }

            return Task.CompletedTask;
        }

        public void UpdateConfig(PluginConfig newConfig, bool reloadAll = true)
        {
            ApplyConfigUpdate(newConfig);

            if (reloadAll)
            {
                ReloadAll();
            }
        }

        private void ApplyConfigUpdate(PluginConfig newConfig)
        {
            PluginConfig effectiveConfig;
            DatabaseWatcher watcher;
            bool templatesPathChanged;

            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }

                string oldTemplatesPath = _config?.TemplatesPath;
                _config = newConfig ?? ConfigManager.Load();
                effectiveConfig = _config;
                templatesPathChanged = !string.Equals(
                    (oldTemplatesPath ?? string.Empty).Trim(),
                    (effectiveConfig.TemplatesPath ?? string.Empty).Trim(),
                    StringComparison.OrdinalIgnoreCase);

                if (_watcher == null)
                {
                    _watcher = new DatabaseWatcher(effectiveConfig.SyncDebounceMs);
                    _watcher.DatabaseChanged += OnWatcherDatabaseChanged;
                    _isInitialized = true;
                }
                watcher = _watcher;
            }

            if (templatesPathChanged)
            {
                try { TemplateService.CloseBackgroundWorkbook(); } catch { }
            }

            watcher.UpdatePaths(effectiveConfig);
            ConfigUpdated?.Invoke(effectiveConfig);
        }

        private void OnWatcherDatabaseChanged(DatabaseKind kind, string filePath)
        {
            if (_disposed)
            {
                return;
            }

            if (DatabaseWatcher.TryToCatalogType(kind, out var catalogType))
            {
                ReloadSingle(catalogType, filePath);
                CatalogFileChanged?.Invoke(catalogType, filePath);
            }

            DatabaseFileChanged?.Invoke(kind, filePath);
        }

        public void Dispose()
        {
            DatabaseWatcher watcherToDispose;
            lock (_lock)
            {
                if (_disposed)
                {
                    return;
                }
                _disposed = true;
                watcherToDispose = _watcher;
                _watcher = null;
                _catalogRoots.Clear();
                _catalogItems.Clear();
                _loadErrors.Clear();
            }

            if (watcherToDispose != null)
            {
                watcherToDispose.DatabaseChanged -= OnWatcherDatabaseChanged;
                watcherToDispose.Dispose();
            }

            try { _reloadGate.Dispose(); } catch { }
        }
    }
}
