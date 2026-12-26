using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace SpecHelper.Services
{
    public static class UpdateService
    {
        public const string DefaultVersionJsonUrl = "https://raw.githubusercontent.com/pururuall/SpecHelper/main/version.json";
        public static string VersionJsonUrl = DefaultVersionJsonUrl;

        private const string AllowedReleaseHost = "github.com";
        private const string AllowedReleasePathPrefix = "/pururuall/SpecHelper/releases/download/";
        private const int MaxArchiveEntries = 200;
        private const long MaxArchiveExtractedBytes = 100L * 1024 * 1024;

        public class UpdateManifest
        {
            [JsonProperty("version")]
            public string version { get; set; }

            [JsonProperty("url")]
            public string url { get; set; }

            [JsonProperty("sha256")]
            public string sha256 { get; set; }

            [JsonProperty("notes")]
            public string notes { get; set; }
        }

        public static void CheckForUpdatesAsync(
            Excel.Application excelApp,
            SynchronizationContext uiContext = null,
            CancellationToken cancellationToken = default(CancellationToken),
            string manifestUrl = null,
            bool? autoConfirm = null)
        {
            var targetUiContext = uiContext ?? SynchronizationContext.Current;
            string url = manifestUrl ?? VersionJsonUrl;

            Task.Run(() =>
            {
                try
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        return;
                    }

                    var manifest = FetchAvailableUpdate(url, out var currentVersion, out var remoteVersion);
                    if (manifest == null || cancellationToken.IsCancellationRequested)
                    {
                        return;
                    }

                    if (targetUiContext == null)
                    {
                        if (excelApp != null || !autoConfirm.HasValue)
                        {
                            AddIn.Log("No UI SynchronizationContext available; skipping cross-thread update prompt.");
                            return;
                        }

                        HandleUpdateAvailable(null, manifest, currentVersion, remoteVersion, autoConfirm);
                        return;
                    }

                    PostToUi(targetUiContext, cancellationToken, () =>
                        HandleUpdateAvailableAsyncFlow(excelApp, manifest, currentVersion, remoteVersion, targetUiContext, cancellationToken, autoConfirm));
                }
                catch (Exception ex)
                {
                    AddIn.Log($"Silent update check failed: {ex.Message}");
                }
            }, cancellationToken);
        }

        public static UpdateManifest FetchAvailableUpdate(string manifestUrl, out Version currentVersion, out Version remoteVersion)
        {
            currentVersion = GetCurrentAssemblyFileVersion();
            remoteVersion = null;

            string url = manifestUrl ?? VersionJsonUrl;
            if (string.IsNullOrWhiteSpace(url))
            {
                return null;
            }

            try
            {
                AddIn.Log($"Checking for updates from {url}...");

                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

                string jsonContent = null;
                using (var client = new TimeoutWebClient(5000))
                {
                    client.Headers[HttpRequestHeader.UserAgent] = "SpecHelper-Updater";
                    client.Encoding = System.Text.Encoding.UTF8;
                    jsonContent = client.DownloadString(url);
                }

                if (string.IsNullOrWhiteSpace(jsonContent))
                {
                    AddIn.Log("Update manifest is empty.");
                    return null;
                }

                var manifest = ParseManifest(jsonContent);
                if (manifest == null || string.IsNullOrWhiteSpace(manifest.version) || string.IsNullOrWhiteSpace(manifest.url))
                {
                    AddIn.Log("Failed to parse update manifest.");
                    return null;
                }

                if (!Version.TryParse(manifest.version, out remoteVersion))
                {
                    AddIn.Log($"Invalid remote version format: {manifest.version}");
                    return null;
                }

                AddIn.Log($"Current version: {currentVersion}, Remote version: {remoteVersion}");

                if (remoteVersion <= currentVersion)
                {
                    AddIn.Log("No update required. Current version is up-to-date.");
                    return null;
                }

                if (!IsAllowedUpdateUrl(manifest.url))
                {
                    AddIn.Log($"Update rejected: disallowed update URL '{manifest.url}'.");
                    return null;
                }

                if (NormalizeSha256(manifest.sha256) == null)
                {
                    AddIn.Log("Update rejected: missing or invalid SHA-256 digest in manifest.");
                    return null;
                }

                return manifest;
            }
            catch (Exception ex)
            {
                AddIn.Log($"Update check exception (silent): {ex.Message}");
                return null;
            }
        }

        public static bool CheckForUpdates(Excel.Application excelApp, string manifestUrl = null, bool? autoConfirm = null)
        {
            var manifest = FetchAvailableUpdate(manifestUrl ?? VersionJsonUrl, out var currentVersion, out var remoteVersion);
            if (manifest == null)
            {
                return false;
            }

            HandleUpdateAvailable(excelApp, manifest, currentVersion, remoteVersion, autoConfirm);
            return true;
        }

        private static void PostToUi(SynchronizationContext uiContext, CancellationToken cancellationToken, Action action)
        {
            if (cancellationToken.IsCancellationRequested || uiContext == null || action == null)
            {
                return;
            }

            try
            {
                uiContext.Post(_ =>
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        return;
                    }

                    try
                    {
                        action();
                    }
                    catch (Exception ex)
                    {
                        AddIn.Log($"UI-marshaled update action failed: {ex.Message}");
                    }
                }, null);
            }
            catch (Exception ex)
            {
                AddIn.Log($"PostToUi error: {ex.Message}");
            }
        }

        private static bool IsExcelReadyForUpdatePrompt(Excel.Application excelApp)
        {
            if (excelApp == null)
            {
                return true;
            }

            try
            {
                if (!excelApp.Ready)
                {
                    AddIn.Log("Update prompt deferred: Excel is not ready.");
                    return false;
                }
                return true;
            }
            catch (COMException comEx)
            {
                AddIn.Log($"Update prompt deferred: Excel COM busy (0x{comEx.ErrorCode:X8}): {comEx.Message}");
                return false;
            }
            catch (Exception ex)
            {
                AddIn.Log($"Update prompt deferred: {ex.Message}");
                return false;
            }
        }

        public static Version GetCurrentAssemblyFileVersion()
        {
            try
            {
                var asm = typeof(UpdateService).Assembly;
                var attr = (AssemblyFileVersionAttribute)Attribute.GetCustomAttribute(asm, typeof(AssemblyFileVersionAttribute));
                if (attr != null && Version.TryParse(attr.Version, out var v))
                {
                    return v;
                }

                var fvi = FileVersionInfo.GetVersionInfo(asm.Location);
                if (!string.IsNullOrEmpty(fvi.FileVersion) && Version.TryParse(fvi.FileVersion, out var fv))
                {
                    return fv;
                }
            }
            catch (Exception ex)
            {
                AddIn.Log($"Error reading AssemblyFileVersion: {ex.Message}");
            }

            return new Version(1, 0, 0, 0);
        }

        private static UpdateManifest ParseManifest(string json)
        {
            try
            {
                var manifest = JsonConvert.DeserializeObject<UpdateManifest>(json);
                if (manifest != null && !string.IsNullOrWhiteSpace(manifest.version))
                {
                    return manifest;
                }
            }
            catch { }

            try
            {
                var matchVer = Regex.Match(json, @"""version""\s*:\s*""([^""]+)""", RegexOptions.IgnoreCase);
                var matchUrl = Regex.Match(json, @"""url""\s*:\s*""([^""]+)""", RegexOptions.IgnoreCase);
                var matchSha = Regex.Match(json, @"""sha256""\s*:\s*""([^""]+)""", RegexOptions.IgnoreCase);
                var matchNotes = Regex.Match(json, @"""notes""\s*:\s*""([^""]+)""", RegexOptions.IgnoreCase);

                if (matchVer.Success && matchUrl.Success)
                {
                    return new UpdateManifest
                    {
                        version = matchVer.Groups[1].Value.Trim(),
                        url = matchUrl.Groups[1].Value.Trim(),
                        sha256 = matchSha.Success ? matchSha.Groups[1].Value.Trim() : null,
                        notes = matchNotes.Success ? matchNotes.Groups[1].Value : ""
                    };
                }
            }
            catch { }

            return null;
        }

        public static List<string> GetUnsavedWorkbookNames(Excel.Application excelApp)
        {
            var unsaved = new List<string>();
            if (excelApp == null)
            {
                return unsaved;
            }

            Excel.Workbooks workbooks = null;
            try
            {
                workbooks = excelApp.Workbooks;
                if (workbooks == null)
                {
                    return unsaved;
                }

                int count = workbooks.Count;
                for (int i = 1; i <= count; i++)
                {
                    Excel.Workbook wb = null;
                    try
                    {
                        wb = workbooks[i];
                        if (wb != null && !wb.Saved)
                        {
                            unsaved.Add(wb.Name);
                        }
                    }
                    catch (Exception ex)
                    {
                        AddIn.Log($"Error checking workbook #{i} saved state: {ex.Message}");
                    }
                    finally
                    {
                        if (wb != null)
                        {
                            try { Marshal.ReleaseComObject(wb); } catch { }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                AddIn.Log($"Error enumerating open workbooks: {ex.Message}");
            }
            finally
            {
                if (workbooks != null)
                {
                    try { Marshal.ReleaseComObject(workbooks); } catch { }
                }
            }

            return unsaved;
        }

        private static DialogResult ShowMessage(Excel.Application excelApp, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            IntPtr hwnd = IntPtr.Zero;
            try
            {
                if (excelApp != null)
                {
                    hwnd = new IntPtr(excelApp.Hwnd);
                }
            }
            catch { }

            if (hwnd != IntPtr.Zero)
            {
                return MessageBox.Show(new WindowOwner(hwnd), text, caption, buttons, icon);
            }

            return MessageBox.Show(text, caption, buttons, icon);
        }

        private static void NotifyUnsavedWorkbooks(Excel.Application excelApp, List<string> unsavedNames, bool silent)
        {
            string joinedNames = string.Join(", ", unsavedNames);
            AddIn.Log($"Update postponed: unsaved workbooks detected ({joinedNames}).");

            if (silent)
            {
                return;
            }

            string listText = string.Join("\r\n", unsavedNames);
            string message = "Обновление отложено, так как в Excel есть несохранённые книги:\r\n\r\n" +
                             listText + "\r\n\r\n" +
                             "Пожалуйста, сохраните все документы и перезапустите Excel для безопасной установки обновления.";

            ShowMessage(excelApp, message, "Обновление SpecHelper", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private static DialogResult PromptUserForUpdate(Excel.Application excelApp, UpdateManifest manifest, Version currentVersion, Version remoteVersion, bool? autoConfirm)
        {
            if (autoConfirm.HasValue)
            {
                return autoConfirm.Value ? DialogResult.Yes : DialogResult.No;
            }

            string message = $"Доступно обновление надстройки SpecHelper!\r\n\r\n" +
                             $"Текущая версия: {currentVersion}\r\n" +
                             $"Новая версия: {remoteVersion}\r\n\r\n" +
                             (string.IsNullOrWhiteSpace(manifest.notes) ? "" : $"Описание изменений:\r\n{manifest.notes}\r\n\r\n") +
                             "Чтобы установить обновление, необходимо закрыть Excel.\r\n" +
                             "Закрыть Excel и обновить сейчас?";

            return ShowMessage(excelApp, message, "Обновление SpecHelper", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
        }

        private static void HandleUpdateAvailableAsyncFlow(
            Excel.Application excelApp,
            UpdateManifest manifest,
            Version currentVersion,
            Version remoteVersion,
            SynchronizationContext uiContext,
            CancellationToken cancellationToken,
            bool? autoConfirm)
        {
            if (cancellationToken.IsCancellationRequested)
            {
                return;
            }

            if (!IsExcelReadyForUpdatePrompt(excelApp))
            {
                return;
            }

            bool silent = autoConfirm.HasValue;
            DialogResult result = PromptUserForUpdate(excelApp, manifest, currentVersion, remoteVersion, autoConfirm);
            if (result != DialogResult.Yes)
            {
                AddIn.Log("User postponed update.");
                return;
            }

            var unsaved = GetUnsavedWorkbookNames(excelApp);
            if (unsaved.Count > 0)
            {
                NotifyUnsavedWorkbooks(excelApp, unsaved, silent);
                return;
            }

            Task.Run(() =>
            {
                try
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        return;
                    }

                    var (tempDir, extractedPath) = DownloadAndExtractUpdate(manifest);

                    if (cancellationToken.IsCancellationRequested)
                    {
                        try { Directory.Delete(tempDir, true); } catch { }
                        return;
                    }

                    PostToUi(uiContext, cancellationToken, () =>
                        LaunchUpdateAndQuitOnUiThread(excelApp, tempDir, extractedPath, silent, cancellationToken));
                }
                catch (Exception ex)
                {
                    AddIn.Log($"ExecuteUpdate error: {ex}");
                    if (!silent)
                    {
                        PostToUi(uiContext, cancellationToken, () =>
                            ShowMessage(excelApp, $"Не удалось выполнить обновление:\r\n{ex.Message}", "Ошибка обновления", MessageBoxButtons.OK, MessageBoxIcon.Error));
                    }
                }
            }, cancellationToken);
        }

        private static void HandleUpdateAvailable(Excel.Application excelApp, UpdateManifest manifest, Version currentVersion, Version remoteVersion, bool? autoConfirm = null)
        {
            if (!IsExcelReadyForUpdatePrompt(excelApp))
            {
                return;
            }

            bool silent = autoConfirm.HasValue;
            DialogResult result = PromptUserForUpdate(excelApp, manifest, currentVersion, remoteVersion, autoConfirm);

            if (result != DialogResult.Yes)
            {
                AddIn.Log("User postponed update.");
                return;
            }

            var unsaved = GetUnsavedWorkbookNames(excelApp);
            if (unsaved.Count > 0)
            {
                NotifyUnsavedWorkbooks(excelApp, unsaved, silent);
                return;
            }

            ExecuteUpdate(excelApp, manifest, silent);
        }

        public static string ResolveInstallDirectory()
        {
            try
            {
                var asm = typeof(UpdateService).Assembly;
                string location = asm.Location;
                if (!string.IsNullOrWhiteSpace(location))
                {
                    string dir = Path.GetDirectoryName(location);
                    if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir))
                    {
                        return dir.TrimEnd('\\', '/');
                    }
                }
            }
            catch (Exception ex)
            {
                AddIn.Log($"ResolveInstallDirectory (Location) error: {ex.Message}");
            }

            try
            {
                var asm = typeof(UpdateService).Assembly;
                string codeBase = asm.CodeBase;
                if (!string.IsNullOrWhiteSpace(codeBase))
                {
                    string localPath = new Uri(codeBase).LocalPath;
                    string dir = Path.GetDirectoryName(localPath);
                    if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir))
                    {
                        return dir.TrimEnd('\\', '/');
                    }
                }
            }
            catch (Exception ex)
            {
                AddIn.Log($"ResolveInstallDirectory (CodeBase) error: {ex.Message}");
            }

            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "SpecHelper"
            );
        }

        private static string EscapeBatchValue(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            return value.TrimEnd('\\', '/').Replace("%", "%%");
        }

        public static string BuildUpdateBatchScript(
            string targetDir,
            string extractedPath,
            string tempDir,
            int excelPid,
            int maxWaitSeconds = 300,
            bool launchExcel = true)
        {
            int safeMaxWait = Math.Max(1, maxWaitSeconds);
            string safeTargetDir = EscapeBatchValue(targetDir);
            string safeExtractedDir = EscapeBatchValue(extractedPath);
            string safeTempDir = EscapeBatchValue(tempDir);

            string launchSection = launchExcel
                ? "echo Запуск Excel... >> \"%LOGFILE%\"\nstart \"\" excel.exe\n\n"
                : string.Empty;

            string script =
@"@echo off
chcp 65001 >nul
setlocal
title Обновление SpecHelper...
set ""LOGFILE=%~dp0update.log""
set ""EXCEL_PID=" + excelPid + @"""
set ""MAX_WAIT=" + safeMaxWait + @"""
set ""TEMP_DIR=" + safeTempDir + @"""
echo [START] %DATE% %TIME% (PID=%EXCEL_PID%) > ""%LOGFILE%""
echo ========================================================
echo           ОБНОВЛЕНИЕ SPECHELPER ДЛЯ EXCEL
echo ========================================================
echo.
echo Ожидание закрытия Excel...

set /a WAIT_COUNT=0
:wait_loop
tasklist /FI ""IMAGENAME eq EXCEL.EXE"" 2>NUL | find /I /N ""EXCEL.EXE"">NUL
if not ""%ERRORLEVEL%""==""0"" goto excel_closed
set /a WAIT_COUNT+=1
if %WAIT_COUNT% equ 10 echo Excel ещё открыт. Сохраните документы и закройте все окна Excel для продолжения обновления...
if %WAIT_COUNT% equ 10 echo [WAIT] Excel всё ещё открыт (10s). Ожидание закрытия без принудительного завершения... >> ""%LOGFILE%""
if %WAIT_COUNT% geq %MAX_WAIT% goto wait_timeout
timeout /t 1 /nobreak >nul
goto wait_loop

:wait_timeout
echo.
echo [ABORTED] Превышено время ожидания закрытия Excel (%MAX_WAIT%s). >> ""%LOGFILE%""
echo [ABORTED] Обновление безопасно отменено, данные сохранены.
echo Закройте все окна Excel и запустите Excel заново для повторной попытки обновления.
timeout /t 5 /nobreak >nul
cd /d ""%TEMP%""
(goto) 2>nul & rmdir /s /q ""%TEMP_DIR%"" >nul 2>&1 & exit /b 1

:excel_closed
echo Применение обновления... >> ""%LOGFILE%""
set ""TARGET_DIR=" + safeTargetDir + @"""
set ""EXTRACTED_DIR=" + safeExtractedDir + @"""

if exist ""%EXTRACTED_DIR%\bin\SpecHelper.dll"" set ""EXTRACTED_DIR=%EXTRACTED_DIR%\bin""
if exist ""%EXTRACTED_DIR%\SpecHelper_РабочийПК\bin\SpecHelper.dll"" set ""EXTRACTED_DIR=%EXTRACTED_DIR%\SpecHelper_РабочийПК\bin""

echo Копирование библиотек из %EXTRACTED_DIR% в %TARGET_DIR%... >> ""%LOGFILE%""
xcopy ""%EXTRACTED_DIR%\*"" ""%TARGET_DIR%\"" /E /Y /I >> ""%LOGFILE%"" 2>&1
set ""XCOPY_ERR=%ERRORLEVEL%""
if not ""%XCOPY_ERR%""==""0"" goto copy_error

if exist ""%TARGET_DIR%\mscorlib.dll"" del /f /q ""%TARGET_DIR%\mscorlib.dll"" >nul 2>&1
if exist ""%TARGET_DIR%\System.*.dll"" del /f /q ""%TARGET_DIR%\System.*.dll"" >nul 2>&1
if exist ""%TARGET_DIR%\OFFICE.DLL"" del /f /q ""%TARGET_DIR%\OFFICE.DLL"" >nul 2>&1
if exist ""%TARGET_DIR%\Microsoft.Office.Interop.Excel.dll"" del /f /q ""%TARGET_DIR%\Microsoft.Office.Interop.Excel.dll"" >nul 2>&1
if exist ""%TARGET_DIR%\extensibility.dll"" del /f /q ""%TARGET_DIR%\extensibility.dll"" >nul 2>&1

echo Снятие блокировки Windows... >> ""%LOGFILE%""
powershell -NoProfile -ExecutionPolicy Bypass -Command ""Get-ChildItem -LiteralPath $env:TARGET_DIR -Recurse -ErrorAction SilentlyContinue | Unblock-File"" >> ""%LOGFILE%"" 2>&1

" + launchSection + @"echo [SUCCESS] Обновление завершено. >> ""%LOGFILE%""
timeout /t 2 /nobreak >nul
cd /d ""%TEMP%""
(goto) 2>nul & rmdir /s /q ""%TEMP_DIR%"" >nul 2>&1 & exit /b 0

:copy_error
echo [ERROR] Ошибка копирования файлов обновления (xcopy errorlevel=%XCOPY_ERR%). >> ""%LOGFILE%""
echo Ошибка копирования файлов обновления. Подробности в %LOGFILE%
timeout /t 5 /nobreak >nul
exit /b 1
";

            return script.Replace("\r\n", "\n").Replace("\n", "\r\n");
        }

        public static bool IsAllowedUpdateUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return false;
            }

            if (url.Contains("..") || url.Contains("\\"))
            {
                return false;
            }

            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri))
            {
                return false;
            }

            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (uri.Port != 443 || !string.IsNullOrEmpty(uri.UserInfo))
            {
                return false;
            }

            if (!string.Equals(uri.Host, AllowedReleaseHost, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string decodedPath;
            try
            {
                decodedPath = Uri.UnescapeDataString(uri.AbsolutePath);
            }
            catch
            {
                return false;
            }

            if (decodedPath.Contains("..") || decodedPath.Contains("\\"))
            {
                return false;
            }

            if (!decodedPath.StartsWith(AllowedReleasePathPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (decodedPath.Length <= AllowedReleasePathPrefix.Length)
            {
                return false;
            }

            return true;
        }

        public static string NormalizeSha256(string sha256)
        {
            if (string.IsNullOrWhiteSpace(sha256))
            {
                return null;
            }

            string value = sha256.Trim();
            if (value.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase))
            {
                value = value.Substring("sha256:".Length).Trim();
            }

            if (value.Length != 64)
            {
                return null;
            }

            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                bool isHex = (c >= '0' && c <= '9') ||
                             (c >= 'a' && c <= 'f') ||
                             (c >= 'A' && c <= 'F');
                if (!isHex)
                {
                    return null;
                }
            }

            return value.ToLowerInvariant();
        }

        public static string ComputeFileSha256(string filePath)
        {
            using (var sha = SHA256.Create())
            using (var stream = File.OpenRead(filePath))
            {
                byte[] hash = sha.ComputeHash(stream);
                var sb = new StringBuilder(hash.Length * 2);
                for (int i = 0; i < hash.Length; i++)
                {
                    sb.Append(hash[i].ToString("x2"));
                }
                return sb.ToString();
            }
        }

        public static bool VerifyFileSha256(string filePath, string expectedSha256)
        {
            string normalizedExpected = NormalizeSha256(expectedSha256);
            if (normalizedExpected == null || string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return false;
            }

            string actual = ComputeFileSha256(filePath);
            if (actual.Length != normalizedExpected.Length)
            {
                return false;
            }

            int diff = 0;
            for (int i = 0; i < actual.Length; i++)
            {
                diff |= actual[i] ^ normalizedExpected[i];
            }

            return diff == 0;
        }

        public static void ExtractUpdateArchiveSafely(string zipPath, string destinationDirectory)
        {
            if (string.IsNullOrWhiteSpace(zipPath) || !File.Exists(zipPath))
            {
                throw new FileNotFoundException("Архив обновления не найден.", zipPath);
            }

            Directory.CreateDirectory(destinationDirectory);
            string fullDestDir = Path.GetFullPath(destinationDirectory);
            if (!fullDestDir.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
            {
                fullDestDir += Path.DirectorySeparatorChar;
            }

            long totalBytesWritten = 0;
            bool foundSpecHelperDll = false;
            byte[] buffer = new byte[81920];

            using (var archive = ZipFile.OpenRead(zipPath))
            {
                if (archive.Entries.Count > MaxArchiveEntries)
                {
                    throw new InvalidDataException($"Архив обновления содержит слишком много файлов ({archive.Entries.Count} > {MaxArchiveEntries}).");
                }

                foreach (var entry in archive.Entries)
                {
                    if (string.IsNullOrEmpty(entry.Name))
                    {
                        continue;
                    }

                    string rawName = entry.FullName ?? string.Empty;
                    string normalizedRelative = rawName
                        .Replace('/', Path.DirectorySeparatorChar)
                        .Replace('\\', Path.DirectorySeparatorChar);

                    if (Path.IsPathRooted(normalizedRelative))
                    {
                        throw new InvalidDataException($"Недопустимый абсолютный путь в архиве: {rawName}");
                    }

                    string[] segments = normalizedRelative.Split(new[] { Path.DirectorySeparatorChar }, StringSplitOptions.RemoveEmptyEntries);
                    for (int s = 0; s < segments.Length; s++)
                    {
                        if (segments[s] == "..")
                        {
                            throw new InvalidDataException($"Обнаружена попытка выхода за пределы каталога (Zip Slip): {rawName}");
                        }
                    }

                    string destPath = Path.GetFullPath(Path.Combine(fullDestDir, normalizedRelative));
                    if (!destPath.StartsWith(fullDestDir, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidDataException($"Обнаружена попытка выхода за пределы каталога (Zip Slip): {rawName}");
                    }

                    string ext = Path.GetExtension(entry.Name);
                    if (!string.Equals(ext, ".dll", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(ext, ".pdb", StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidDataException($"Запрещённый тип файла в архиве обновления: {rawName}");
                    }

                    if (string.Equals(entry.Name, "mscorlib.dll", StringComparison.OrdinalIgnoreCase) ||
                        (entry.Name.StartsWith("System.", StringComparison.OrdinalIgnoreCase) &&
                         entry.Name.EndsWith(".dll", StringComparison.OrdinalIgnoreCase)))
                    {
                        AddIn.Log($"Skipping banned system library from update archive: {entry.Name}");
                        continue;
                    }

                    string parentDir = Path.GetDirectoryName(destPath);
                    if (!string.IsNullOrEmpty(parentDir))
                    {
                        Directory.CreateDirectory(parentDir);
                    }

                    using (var entryStream = entry.Open())
                    using (var outStream = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        int bytesRead;
                        while ((bytesRead = entryStream.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            totalBytesWritten += bytesRead;
                            if (totalBytesWritten > MaxArchiveExtractedBytes)
                            {
                                throw new InvalidDataException($"Превышен максимальный размер распакованного архива ({MaxArchiveExtractedBytes} байт).");
                            }
                            outStream.Write(buffer, 0, bytesRead);
                        }
                    }

                    if (string.Equals(entry.Name, "SpecHelper.dll", StringComparison.OrdinalIgnoreCase))
                    {
                        foundSpecHelperDll = true;
                    }
                }
            }

            if (!foundSpecHelperDll)
            {
                throw new InvalidDataException("Архив обновления не содержит SpecHelper.dll.");
            }
        }

        private static (string TempDir, string ExtractedPath) DownloadAndExtractUpdate(UpdateManifest manifest)
        {
            if (manifest == null || !IsAllowedUpdateUrl(manifest.url))
            {
                throw new InvalidDataException($"Недопустимый URL архива обновления: {manifest?.url}");
            }

            string expectedSha256 = NormalizeSha256(manifest.sha256);
            if (expectedSha256 == null)
            {
                throw new InvalidDataException("В манифесте обновления отсутствует или некорректен SHA-256.");
            }

            string tempDir = Path.Combine(Path.GetTempPath(), "SpecHelper_Update");
            if (Directory.Exists(tempDir))
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
            Directory.CreateDirectory(tempDir);

            try
            {
                string zipPath = Path.Combine(tempDir, "update.zip");
                string extractedPath = Path.Combine(tempDir, "extracted");

                AddIn.Log($"Downloading update archive from {manifest.url}...");
                using (var client = new TimeoutWebClient(60000))
                {
                    client.Headers[HttpRequestHeader.UserAgent] = "SpecHelper-Updater";
                    client.DownloadFile(manifest.url, zipPath);
                }

                if (!VerifyFileSha256(zipPath, expectedSha256))
                {
                    string actualSha256 = File.Exists(zipPath) ? ComputeFileSha256(zipPath) : "<missing>";
                    AddIn.Log($"SHA-256 mismatch! Expected={expectedSha256}, Actual={actualSha256}");
                    throw new InvalidDataException("Контрольная сумма SHA-256 архива обновления не совпадает.");
                }

                AddIn.Log($"SHA-256 verified: {expectedSha256}");
                AddIn.Log($"Extracting archive safely to {extractedPath}...");
                ExtractUpdateArchiveSafely(zipPath, extractedPath);

                return (tempDir, extractedPath);
            }
            catch
            {
                try { Directory.Delete(tempDir, true); } catch { }
                throw;
            }
        }

        private static void LaunchUpdateAndQuitOnUiThread(
            Excel.Application excelApp,
            string tempDir,
            string extractedPath,
            bool silent,
            CancellationToken cancellationToken)
        {
            if (cancellationToken.IsCancellationRequested)
            {
                try { Directory.Delete(tempDir, true); } catch { }
                return;
            }

            var unsavedAfterDownload = GetUnsavedWorkbookNames(excelApp);
            if (unsavedAfterDownload.Count > 0)
            {
                NotifyUnsavedWorkbooks(excelApp, unsavedAfterDownload, silent);
                try { Directory.Delete(tempDir, true); } catch { }
                return;
            }

            string targetDir = ResolveInstallDirectory();
            AddIn.Log($"Resolved install directory: {targetDir}");

            int currentPid = Process.GetCurrentProcess().Id;
            string batPath = Path.Combine(tempDir, "apply_update.bat");
            string batContent = BuildUpdateBatchScript(targetDir, extractedPath, tempDir, currentPid);

            File.WriteAllText(batPath, batContent, new UTF8Encoding(false));

            AddIn.Log($"Starting updater script: {batPath}");
            var psi = new ProcessStartInfo
            {
                FileName = batPath,
                UseShellExecute = true,
                WorkingDirectory = tempDir
            };
            Process.Start(psi);

            AddIn.Log("Closing background template workbook before Excel exit...");
            try
            {
                TemplateService.CloseBackgroundWorkbook();
            }
            catch { }

            AddIn.Log("Requesting Excel exit...");
            try
            {
                if (excelApp != null)
                {
                    excelApp.Quit();
                }
            }
            catch (Exception ex)
            {
                AddIn.Log($"excelApp.Quit error: {ex.Message}");
            }
        }

        private static void ExecuteUpdate(Excel.Application excelApp, UpdateManifest manifest, bool silent = false)
        {
            try
            {
                var (tempDir, extractedPath) = DownloadAndExtractUpdate(manifest);
                LaunchUpdateAndQuitOnUiThread(excelApp, tempDir, extractedPath, silent, CancellationToken.None);
            }
            catch (Exception ex)
            {
                AddIn.Log($"ExecuteUpdate error: {ex}");
                if (!silent)
                {
                    ShowMessage(excelApp, $"Не удалось выполнить обновление:\r\n{ex.Message}", "Ошибка обновления", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private class TimeoutWebClient : WebClient
        {
            private readonly int _timeoutMs;

            public TimeoutWebClient(int timeoutMs = 5000)
            {
                _timeoutMs = timeoutMs;
            }

            protected override WebRequest GetWebRequest(Uri address)
            {
                var request = base.GetWebRequest(address);
                if (request != null)
                {
                    request.Timeout = _timeoutMs;
                }
                return request;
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
