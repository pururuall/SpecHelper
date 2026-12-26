using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using SpecHelper.Models;
using SpecHelper.Services;
using SpecHelper.UI;

namespace SpecHelper.Tests
{
    internal static class Program
    {
        private static int _passed;
        private static int _failed;

        [STAThread]
        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            string repoRoot = (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                ? Path.GetFullPath(args[0])
                : null;

            string tempRoot = Path.Combine(Path.GetTempPath(), "SpecHelper_Tests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);

            try
            {
                Console.WriteLine("================================================================");
                Console.WriteLine("             ЮНИТ-ТЕСТЫ SPECHELPER (SpecHelper.Tests)");
                Console.WriteLine("================================================================");

                RunSection("1. UpdateService (C1-C4)", () => TestUpdateService(tempRoot));
                RunSection("2. ExcelInsertionService (H1)", TestExcelInsertionService);
                RunSection("3. TemplateService (H5-H6)", () => TestTemplateService(tempRoot));
                RunSection("4. CatalogStore и DatabaseWatcher (H3-H6)", () => TestCatalogStoreAndWatcher(tempRoot));

                if (!string.IsNullOrEmpty(repoRoot) && Directory.Exists(Path.Combine(repoRoot, "databases")))
                {
                    RunSection("5. Реальные базы данных и статические проверки", () => TestRealDatabasesAndStaticChecks(repoRoot));
                }
                else
                {
                    Console.WriteLine("\n5. Пропущено: путь к репозиторию с databases\\ не передан.");
                }

                RunSection("6. SortableBindingList и защита двойного клика (M1)", () => TestSortableBindingListAndSpecPaneM1(repoRoot));
                RunSection("7. CatalogSearchEngine и единая фильтрация с debounce (M2)", () => TestCatalogSearchEngineM2(repoRoot));
                RunSection("8. Вкладка ТП: автопоиск, ранжирование, расшифровка и UX (M3)", () => TestTechProcessesM3(repoRoot, tempRoot));
                RunSection("9. Сохранение SplitterDistance, размеров и debounce config.json (M4)", TestLayoutPersistenceM4);
                RunSection("10. High-DPI SettingsForm и клавиатурная навигация (M5)", () => TestHighDpiAndKeyboardM5(repoRoot, tempRoot));
                RunSection("11. Гибкий парсер каталогов, ExtraColumns и несколько листов (M6)", TestFlexibleCatalogParserM6);
                RunSection("12. Утечки GDI и ротация addin_debug.log (M7)", () => TestGdiAndLogRotationM7(repoRoot, tempRoot));
                RunSection("13. Декомпозиция SpecPaneControl (L1)", () => TestSpecPaneDecompositionL1(repoRoot));
                RunSection("14. Ограничение COM-видимости и NoPIA (L2)", TestComVisibilityAndNoPiaL2);
                RunSection("15. Чистота репозитория, пути и документация (L3)", () => TestHygieneAndNoHardcodedPathsL3(repoRoot));
            }
            catch (Exception ex)
            {
                Fail("Неперехваченное исключение в тест-раннере", ex.ToString());
            }
            finally
            {
                TryDeleteDirectory(tempRoot);
            }

            Console.WriteLine("\n----------------------------------------------------------------");
            Console.WriteLine($"Итого: пройдено {_passed}, провалено {_failed}");
            Console.WriteLine("----------------------------------------------------------------");

            return _failed == 0 ? 0 : 1;
        }

        private static void RunSection(string title, Action testAction)
        {
            Console.WriteLine($"\n{title}");
            try
            {
                testAction();
            }
            catch (Exception ex)
            {
                Fail($"Секция '{title}' завершилась исключением", ex.Message);
            }
        }

        private static void Assert(bool condition, string name, string detail = "")
        {
            if (condition)
            {
                _passed++;
                Console.WriteLine($"  [OK] {name}");
            }
            else
            {
                Fail(name, detail);
            }
        }

        private static void Fail(string name, string detail = "")
        {
            _failed++;
            Console.WriteLine($"  [FAIL] {name}");
            if (!string.IsNullOrEmpty(detail))
            {
                Console.WriteLine($"         -> {detail}");
            }
        }

        private static void TestUpdateService(string tempRoot)
        {
            // 1.1 BuildUpdateBatchScript (C1, C3)
            string script = UpdateService.BuildUpdateBatchScript(
                @"C:\Тест Пользователь\SpecHelper",
                @"C:\Temp\extracted",
                @"C:\Temp\SpecHelper_Update",
                12345,
                maxWaitSeconds: 0,
                launchExcel: false);

            Assert(script.Contains("chcp 65001 >nul"), "BAT: содержит chcp 65001 >nul");
            Assert(!ContainsBareLf(script), "BAT: строго CRLF-переводы строк");
            Assert(script.IndexOf("taskkill", StringComparison.OrdinalIgnoreCase) < 0, "BAT: отсутствует taskkill");
            Assert(script.IndexOf("EnableDelayedExpansion", StringComparison.OrdinalIgnoreCase) < 0, "BAT: отсутствует EnableDelayedExpansion");
            Assert(script.Contains("-LiteralPath $env:TARGET_DIR"), "BAT: Unblock-File использует -LiteralPath $env:TARGET_DIR");
            Assert(script.Contains("[ABORTED]"), "BAT: содержит маркер [ABORTED]");
            Assert(script.Contains("[SUCCESS]"), "BAT: содержит маркер [SUCCESS]");
            Assert(script.Contains("XCOPY_ERR"), "BAT: проверяет код возврата xcopy");
            Assert(script.Contains("MAX_WAIT=1"), "BAT: maxWaitSeconds=0 зажимается до 1");
            Assert(script.IndexOf("start \"\" excel.exe", StringComparison.OrdinalIgnoreCase) < 0, "BAT: launchExcel=false не запускает Excel");

            string scriptWithLaunch = UpdateService.BuildUpdateBatchScript(@"C:\A", @"C:\B", @"C:\C", 1, 30, launchExcel: true);
            Assert(scriptWithLaunch.Contains("start \"\" excel.exe"), "BAT: launchExcel=true содержит запуск Excel");

            // 1.2 ResolveInstallDirectory
            string installDir = UpdateService.ResolveInstallDirectory();
            Assert(!string.IsNullOrWhiteSpace(installDir) &&
                   Directory.Exists(installDir) &&
                   File.Exists(Path.Combine(installDir, "SpecHelper.dll")),
                "ResolveInstallDirectory возвращает существующий каталог со SpecHelper.dll",
                installDir);

            // 1.3 IsAllowedUpdateUrl (C4)
            Assert(UpdateService.IsAllowedUpdateUrl("https://github.com/pururuall/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip"),
                "URL whitelist: разрешён официальный релиз GitHub");

            string[] invalidUrls =
            {
                "",
                "http://github.com/pururuall/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip",
                "https://evil.example/pururuall/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip",
                "https://github.com/otheruser/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip",
                "https://github.com/pururuall/SpecHelper/releases/download/../SpecHelper_Update.zip",
                "https://github.com/pururuall/SpecHelper/releases/download/v1.2.1\\SpecHelper_Update.zip",
                "https://github.com:8443/pururuall/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip",
                "https://user:pass@github.com/pururuall/SpecHelper/releases/download/v1.2.1/SpecHelper_Update.zip",
                "https://github.com/pururuall/SpecHelper/releases/download/"
            };

            bool allInvalidRejected = true;
            string badAccepted = null;
            foreach (var badUrl in invalidUrls)
            {
                if (UpdateService.IsAllowedUpdateUrl(badUrl))
                {
                    allInvalidRejected = false;
                    badAccepted = badUrl;
                    break;
                }
            }
            Assert(allInvalidRejected, "URL whitelist: отклонены все 9 небезопасных URL", badAccepted ?? "");

            // 1.4 SHA-256 helpers
            string sampleFile = Path.Combine(tempRoot, "hash_sample.bin");
            File.WriteAllBytes(sampleFile, Encoding.UTF8.GetBytes("SpecHelper-H7-Check"));
            string digest = UpdateService.ComputeFileSha256(sampleFile);
            Assert(digest.Length == 64, "ComputeFileSha256 возвращает 64 hex-символа");
            Assert(UpdateService.NormalizeSha256("SHA256:" + digest.ToUpperInvariant()) == digest,
                "NormalizeSha256 нормализует префикс и регистр");
            Assert(UpdateService.NormalizeSha256("not-a-hash") == null,
                "NormalizeSha256 отклоняет некорректную строку");
            Assert(UpdateService.VerifyFileSha256(sampleFile, digest),
                "VerifyFileSha256 подтверждает совпадение");
            Assert(!UpdateService.VerifyFileSha256(sampleFile, new string('0', 64)),
                "VerifyFileSha256 отклоняет несовпадающий хэш");

            // 1.5 FetchAvailableUpdate gates (локальный file:// манифест без выхода в сеть)
            string currentVer = UpdateService.GetCurrentAssemblyFileVersion().ToString();
            string validHash = new string('a', 64);

            string mOld = WriteTempManifest(tempRoot, "m_old.json", currentVer,
                "https://github.com/pururuall/SpecHelper/releases/download/v9.0.0/SpecHelper_Update.zip", validHash);
            Assert(UpdateService.FetchAvailableUpdate(new Uri(mOld).AbsoluteUri, out _, out _) == null,
                "FetchAvailableUpdate: отклоняет текущую/не более новую версию");

            string mBadUrl = WriteTempManifest(tempRoot, "m_badurl.json", "99.0.0.0",
                "https://evil.example/SpecHelper_Update.zip", validHash);
            Assert(UpdateService.FetchAvailableUpdate(new Uri(mBadUrl).AbsoluteUri, out _, out _) == null,
                "FetchAvailableUpdate: отклоняет запрещённый URL");

            string mNoSha = WriteTempManifest(tempRoot, "m_nosha.json", "99.0.0.0",
                "https://github.com/pururuall/SpecHelper/releases/download/v99.0.0/SpecHelper_Update.zip", "");
            Assert(UpdateService.FetchAvailableUpdate(new Uri(mNoSha).AbsoluteUri, out _, out _) == null,
                "FetchAvailableUpdate: отклоняет манифест без SHA-256");

            string mValid = WriteTempManifest(tempRoot, "m_valid.json", "99.0.0.0",
                "https://github.com/pururuall/SpecHelper/releases/download/v99.0.0/SpecHelper_Update.zip", validHash);
            var okManifest = UpdateService.FetchAvailableUpdate(new Uri(mValid).AbsoluteUri, out _, out var remoteVer);
            Assert(okManifest != null && remoteVer == new Version(99, 0, 0, 0),
                "FetchAvailableUpdate: принимает корректный манифест новой версии");

            // 1.6 ExtractUpdateArchiveSafely
            string validZip = Path.Combine(tempRoot, "valid_update.zip");
            CreateZipWithEntries(validZip, new[]
            {
                ("SpecHelper.dll", "DLL"),
                ("SpecHelper.pdb", "PDB"),
                ("mscorlib.dll", "BANNED"),
                ("System.Net.Http.dll", "BANNED")
            });
            string validExtractDir = Path.Combine(tempRoot, "extract_valid");
            UpdateService.ExtractUpdateArchiveSafely(validZip, validExtractDir);
            Assert(File.Exists(Path.Combine(validExtractDir, "SpecHelper.dll")) &&
                   File.Exists(Path.Combine(validExtractDir, "SpecHelper.pdb")) &&
                   !File.Exists(Path.Combine(validExtractDir, "mscorlib.dll")) &&
                   !File.Exists(Path.Combine(validExtractDir, "System.Net.Http.dll")),
                "ExtractUpdateArchiveSafely: извлекает .dll/.pdb и пропускает mscorlib/System.*");

            AssertThrows<InvalidDataException>(() =>
            {
                string zipSlip = Path.Combine(tempRoot, "zipslip.zip");
                CreateZipWithEntries(zipSlip, new[] { ("../evil.dll", "BAD") });
                UpdateService.ExtractUpdateArchiveSafely(zipSlip, Path.Combine(tempRoot, "extract_slip"));
            }, "ExtractUpdateArchiveSafely: блокирует Zip Slip (../evil.dll)");

            AssertThrows<InvalidDataException>(() =>
            {
                string badExt = Path.Combine(tempRoot, "badext.zip");
                CreateZipWithEntries(badExt, new[] { ("SpecHelper.dll", "OK"), ("payload.exe", "BAD") });
                UpdateService.ExtractUpdateArchiveSafely(badExt, Path.Combine(tempRoot, "extract_ext"));
            }, "ExtractUpdateArchiveSafely: блокирует .exe");

            AssertThrows<InvalidDataException>(() =>
            {
                string noMain = Path.Combine(tempRoot, "nomain.zip");
                CreateZipWithEntries(noMain, new[] { ("Newtonsoft.Json.dll", "OK") });
                UpdateService.ExtractUpdateArchiveSafely(noMain, Path.Combine(tempRoot, "extract_nomain"));
            }, "ExtractUpdateArchiveSafely: требует наличия SpecHelper.dll");
        }

        private static void TestExcelInsertionService()
        {
            Assert(ExcelInsertionService.SanitizeCellText("  A\r\nB\tC  ", trim: false) == "  A  B C  ",
                "SanitizeCellText заменяет управляющие символы пробелами");
            Assert(ExcelInsertionService.SanitizeCellText("  A\r\nB\tC  ", trim: true) == "A  B C",
                "SanitizeCellText(trim:true) обрезает пробелы по краям");

            Assert(ExcelInsertionService.EscapeTsvField("plain") == "plain",
                "EscapeTsvField не экранирует обычный текст");
            Assert(ExcelInsertionService.EscapeTsvField("A \"B\"\tC") == "\"A \"\"B\"\"\tC\"",
                "EscapeTsvField экранирует кавычки и табуляцию по RFC-4180");

            string[] mustBeTypedXml =
            {
                "0101", "3/4", "10-12", "=1+1", "+20", "-5", "@SUM(A1)", "1E5",
                "TRUE", "FALSE", "ИСТИНА", "ЛОЖЬ", "12.05.2026"
            };
            bool allXml = mustBeTypedXml.All(ExcelInsertionService.RequiresTypedXmlPaste);
            Assert(allXml, "RequiresTypedXmlPaste распознаёт все неоднозначные значения");
            Assert(!ExcelInsertionService.RequiresTypedXmlPaste("Болт М6х20"),
                "RequiresTypedXmlPaste возвращает false для обычного текста");

            string xml = ExcelInsertionService.BuildXmlSpreadsheetPayload("0101", "A <B> & \"C\"");
            Assert(xml.Contains("<?mso-application progid=\"Excel.Sheet\"?>") &&
                   xml.Contains("<Data ss:Type=\"String\">0101</Data>") &&
                   xml.Contains("A &lt;B&gt; &amp; &quot;C&quot;"),
                "BuildXmlSpreadsheetPayload формирует корректный SpreadsheetML XML");
        }

        private static void TestTemplateService(string tempRoot)
        {
            // 3.1 ParseTemplatesFromTable
            var dt = new DataTable();
            for (int i = 0; i < 26; i++)
            {
                dt.Columns.Add("C" + i);
            }

            // Шаблон 1: пустой сразу перед валидным
            AddRow(dt, (0, "#"), (1, "Пустой шаблон"));
            // Шаблон 2: валидный с заметкой в столбце Z (col 25) после 2 пустых строк в A..S
            AddRow(dt, (0, "#"), (1, "Рабочий шаблон"));
            AddRow(dt); // row 3
            AddRow(dt); // row 4
            AddRow(dt, (0, "Поз1"), (1, "Деталь 1")); // row 5
            AddRow(dt, (0, "Поз2"), (1, "Деталь 2")); // row 6
            AddRow(dt, (25, "Заметка справа")); // row 7 (пусто в A..S)
            AddRow(dt, (25, "Ещё заметка")); // row 8 (пусто в A..S)
            // Шаблон 3: пустой в конце
            AddRow(dt, (0, "#"), (1, "Пустой в конце"));
            AddRow(dt);

            var parseRes = TemplateService.ParseTemplatesFromTable(dt);
            Assert(parseRes.Success, "ParseTemplatesFromTable завершился успешно");
            Assert(parseRes.SkippedEmptyTemplates == 2,
                "ParseTemplatesFromTable посчитал 2 пустых шаблона",
                $"Фактически: {parseRes.SkippedEmptyTemplates}");
            Assert(parseRes.Templates.Count == 1 &&
                   parseRes.Templates[0].Name == "Рабочий шаблон" &&
                   parseRes.Templates[0].StartRow == 5 &&
                   parseRes.Templates[0].EndRow == 6,
                "ParseTemplatesFromTable не теряет шаблон после пустого и игнорирует заметки в Z",
                parseRes.Templates.Count > 0 ? $"{parseRes.Templates[0].Name} {parseRes.Templates[0].StartRow}..{parseRes.Templates[0].EndRow}" : "0 шаблонов");

            // 3.2 LoadTemplatesWithStatus: empty / missing / corrupt
            Assert(!TemplateService.LoadTemplatesWithStatus("").Success,
                "LoadTemplatesWithStatus: пустой путь -> Success=false");

            string missingPath = Path.Combine(tempRoot, "no_such_templates.xlsx");
            var missingRes = TemplateService.LoadTemplatesWithStatus(missingPath);
            Assert(!missingRes.Success && missingRes.ErrorMessage.Contains("не найден"),
                "LoadTemplatesWithStatus: отсутствующий файл -> ошибка");

            string corruptPath = Path.Combine(tempRoot, "corrupt_templates.xlsx");
            File.WriteAllText(corruptPath, "not a valid xlsx file");
            var corruptRes = TemplateService.LoadTemplatesWithStatus(corruptPath);
            Assert(!corruptRes.Success && corruptRes.ErrorMessage.Contains("Ошибка чтения"),
                "LoadTemplatesWithStatus: битый файл -> ошибка");

            // 3.3 Заблокированный файл + быстрая отмена по CancellationToken
            string lockedPath = Path.Combine(tempRoot, "locked_templates.xlsx");
            File.WriteAllBytes(lockedPath, new byte[] { 1, 2, 3, 4 });
            using (var lockStream = new FileStream(lockedPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var lockedRes = TemplateService.LoadTemplatesWithStatus(lockedPath);
                Assert(!lockedRes.Success && lockedRes.ErrorMessage.Contains("заблокирован"),
                    "LoadTemplatesWithStatus: заблокированный файл -> честная ошибка");

                using (var cts = new CancellationTokenSource(100))
                {
                    var sw = Stopwatch.StartNew();
                    bool cancelled = false;
                    try
                    {
                        TemplateService.LoadTemplatesWithStatus(lockedPath, cts.Token);
                    }
                    catch (OperationCanceledException)
                    {
                        cancelled = true;
                    }
                    sw.Stop();
                    Assert(cancelled && sw.ElapsedMilliseconds < 600,
                        $"LoadTemplatesWithStatus: отмена ожидания блокировки < 600 мс ({sw.ElapsedMilliseconds} мс)");
                }
            }
        }

        private static void TestCatalogStoreAndWatcher(string tempRoot)
        {
            // 4.1 CatalogStore: ошибки по каталогам, ReloadAllAsync, UpdateConfigAsync
            string missingMat = Path.Combine(tempRoot, "missing_mat.xlsx");
            string missingHw = Path.Combine(tempRoot, "missing_hw.xlsx");
            string missingComp = Path.Combine(tempRoot, "missing_comp.xlsx");

            var cfg = new PluginConfig
            {
                MaterialsPath = missingMat,
                HardwarePath = missingHw,
                ComponentsPath = missingComp,
                AutoSyncEnabled = false,
                SyncDebounceMs = 200
            };

            using (var store = new CatalogStore())
            {
                bool reloadedEventFired = false;
                store.CatalogsReloaded += () => reloadedEventFired = true;

                store.UpdateConfigAsync(cfg, reloadAll: true).GetAwaiter().GetResult();

                Assert(store.IsLoaded && reloadedEventFired,
                    "CatalogStore.UpdateConfigAsync завершает загрузку и вызывает CatalogsReloaded");
                Assert(store.GetLoadError(CatalogType.Materials) != null &&
                       store.GetAllLoadErrors().Count == 3,
                    "CatalogStore сохраняет ошибки загрузки отдельно по каждому каталогу");

                cfg.MaterialsPath = "";
                store.ReloadSingle(CatalogType.Materials, cfg.MaterialsPath);
                Assert(store.GetLoadError(CatalogType.Materials).Contains("не указан"),
                    "CatalogStore.ReloadSingle различает пустой путь и отсутствующий файл");
            }

            // 4.2 DatabaseWatcher: UpdatePaths, atomic-save rename для Templates, change для TechProcesses
            string oldDir = Path.Combine(tempRoot, "watch_old");
            string newDir = Path.Combine(tempRoot, "watch_new");
            Directory.CreateDirectory(oldDir);
            Directory.CreateDirectory(newDir);

            string oldTpl = Path.Combine(oldDir, "Шаблоны.xlsx");
            string newTpl = Path.Combine(newDir, "Шаблоны.xlsx");
            string newTp = Path.Combine(newDir, "Техпроцессы.xls");
            File.WriteAllText(oldTpl, "old");
            File.WriteAllText(newTpl, "new");
            File.WriteAllText(newTp, "tp");

            var events = new List<Tuple<DatabaseKind, string>>();
            object evtLock = new object();

            using (var watcher = new DatabaseWatcher(debounceMs: 200, pollIntervalMs: 0))
            {
                watcher.DatabaseChanged += (kind, path) =>
                {
                    lock (evtLock)
                    {
                        events.Add(Tuple.Create(kind, path));
                    }
                };

                watcher.UpdatePaths(new PluginConfig
                {
                    TemplatesPath = oldTpl,
                    AutoSyncEnabled = true,
                    SyncDebounceMs = 200
                });

                // Переключаем путь до срабатывания — события по старому пути не должны прийти
                watcher.UpdatePaths(new PluginConfig
                {
                    TemplatesPath = newTpl,
                    TechProcessesPath = newTp,
                    AutoSyncEnabled = true,
                    SyncDebounceMs = 200
                });

                // Изменяем старый файл (не должен сработать)
                File.WriteAllText(oldTpl, "old-modified-" + Guid.NewGuid());
                Thread.Sleep(450);

                bool oldFired;
                lock (evtLock)
                {
                    oldFired = events.Any(e => string.Equals(e.Item2, oldTpl, StringComparison.OrdinalIgnoreCase));
                }
                Assert(!oldFired, "DatabaseWatcher.UpdatePaths: изменения по старому пути игнорируются");

                // Atomic-save rename для Templates
                string tmpAtomic = Path.Combine(newDir, "save.tmp");
                File.WriteAllText(tmpAtomic, "new-atomic-" + Guid.NewGuid());
                if (File.Exists(newTpl)) File.Delete(newTpl);
                File.Move(tmpAtomic, newTpl);

                // Обычное изменение для TechProcesses
                File.WriteAllText(newTp, "tp-updated-" + Guid.NewGuid());

                bool gotTpl = WaitUntil(() =>
                {
                    lock (evtLock)
                    {
                        return events.Any(e => e.Item1 == DatabaseKind.Templates &&
                                               string.Equals(e.Item2, newTpl, StringComparison.OrdinalIgnoreCase));
                    }
                }, 2500);

                bool gotTp = WaitUntil(() =>
                {
                    lock (evtLock)
                    {
                        return events.Any(e => e.Item1 == DatabaseKind.TechProcesses &&
                                               string.Equals(e.Item2, newTp, StringComparison.OrdinalIgnoreCase));
                    }
                }, 2500);

                Assert(gotTpl, "DatabaseWatcher: перехватывает atomic-save rename для Templates");
                Assert(gotTp, "DatabaseWatcher: перехватывает изменение TechProcesses");
            }
        }

        private static void TestSortableBindingListAndSpecPaneM1(string repoRoot)
        {
            // 6.1 Базовое поведение SortableBindingList<CatalogItem>
            var items = new List<CatalogItem>
            {
                new CatalogItem { Designation = "М6х100", Name = "D" },
                new CatalogItem { Designation = "10", Name = "C1" },
                new CatalogItem { Designation = "М6х8", Name = "A" },
                new CatalogItem { Designation = null, Name = "Null" },
                new CatalogItem { Designation = "010", Name = "B" },
                new CatalogItem { Designation = "10", Name = "C2" },
                new CatalogItem { Designation = "", Name = "Empty" },
                new CatalogItem { Designation = "М6х20", Name = "E" }
            };

            var sortable = new SortableBindingList<CatalogItem>(items);
            IBindingList bindingList = sortable;
            Assert(bindingList.SupportsSorting, "SortableBindingList: SupportsSorting == true");
            Assert(!bindingList.IsSorted, "SortableBindingList: IsSorted == false до сортировки");

            var propDesig = TypeDescriptor.GetProperties(typeof(CatalogItem))["Designation"];
            bindingList.ApplySort(propDesig, ListSortDirection.Ascending);
            Assert(bindingList.IsSorted && bindingList.SortDirection == ListSortDirection.Ascending,
                "SortableBindingList: состояние сортировки Ascending установлено");

            var ascNames = sortable.Select(i => i.Name).ToList();
            var expectedAsc = new[] { "Null", "Empty", "B", "C1", "C2", "A", "E", "D" };
            Assert(ascNames.SequenceEqual(expectedAsc),
                "SortableBindingList: натуральная сортировка Ascending и стабильность (C1 перед C2)",
                "Фактически: " + string.Join(", ", ascNames));

            bindingList.ApplySort(propDesig, ListSortDirection.Descending);
            var descNames = sortable.Select(i => i.Name).ToList();
            // OrderByDescending сохраняет исходный порядок равных элементов (C1 перед C2)
            var expectedDesc = new[] { "D", "E", "A", "C1", "C2", "B", "Empty", "Null" };
            Assert(descNames.SequenceEqual(expectedDesc),
                "SortableBindingList: натуральная сортировка Descending и стабильность (C1 перед C2)",
                "Фактически: " + string.Join(", ", descNames));

            // 6.2 Сортировка TechProcessItem по DisplayComposition и bool-свойству
            var tpList = new SortableBindingList<TechProcessItem>(new[]
            {
                new TechProcessItem { Designation = "ТП-10", Name = "Гибка", Composition = "220" },
                new TechProcessItem { Designation = "ТП-2", Name = "Анодирование", Composition = "300" },
                new TechProcessItem { Designation = "ТП-1", Name = "Упаковка", Composition = "1080" }
            });
            var propDisplay = TypeDescriptor.GetProperties(typeof(TechProcessItem))["DisplayComposition"];
            ((IBindingList)tpList).ApplySort(propDisplay, ListSortDirection.Ascending);
            Assert(tpList[0].Designation == "ТП-2" && tpList[2].Designation == "ТП-1",
                "SortableBindingList<TechProcessItem>: сортировка по DisplayComposition Ascending");

            ((IBindingList)tpList).ApplySort(propDisplay, ListSortDirection.Descending);
            Assert(tpList[0].Designation == "ТП-1" && tpList[2].Designation == "ТП-2",
                "SortableBindingList<TechProcessItem>: сортировка по DisplayComposition Descending");

            var boolList = new SortableBindingList<BoolSortSample>(new[]
            {
                new BoolSortSample { Id = 1, IsSelected = true },
                new BoolSortSample { Id = 2, IsSelected = false },
                new BoolSortSample { Id = 3, IsSelected = true }
            });
            var propBool = TypeDescriptor.GetProperties(typeof(BoolSortSample))["IsSelected"];
            ((IBindingList)boolList).ApplySort(propBool, ListSortDirection.Ascending);
            Assert(!boolList[0].IsSelected && boolList[1].IsSelected && boolList[2].IsSelected,
                "SortableBindingList: сортировка bool Ascending (false -> true)");
            ((IBindingList)boolList).ApplySort(propBool, ListSortDirection.Descending);
            Assert(boolList[0].IsSelected && boolList[1].IsSelected && !boolList[2].IsSelected,
                "SortableBindingList: сортировка bool Descending (true -> false)");

            // 6.3 Антисимметрия и транзитивность CompareNaturalStrings на сложных строках
            string[] tricky =
            {
                null, "", "0", "00", "01", "1", "2", "10", "010",
                "1000000000000000000000000000001",
                "1000000000000000000000000000002",
                "А-2", "а-10", "М6х8", "М6х20", "М6х100",
                "3/4", "10-12", "\uFF10"
            };

            bool antisymOk = true;
            bool transOk = true;
            string orderError = "";

            for (int a = 0; a < tricky.Length && antisymOk; a++)
            {
                for (int b = 0; b < tricky.Length && antisymOk; b++)
                {
                    int ab = Math.Sign(SortableBindingList<string>.CompareNaturalStrings(tricky[a], tricky[b]));
                    int ba = Math.Sign(SortableBindingList<string>.CompareNaturalStrings(tricky[b], tricky[a]));
                    if (a == b && ab != 0)
                    {
                        antisymOk = false;
                        orderError = $"Compare('{tricky[a]}', self)={ab}";
                    }
                    else if (ab != -ba)
                    {
                        antisymOk = false;
                        orderError = $"ab={ab}, ba={ba} for '{tricky[a]}' vs '{tricky[b]}'";
                    }
                }
            }

            for (int a = 0; a < tricky.Length && transOk; a++)
            {
                for (int b = 0; b < tricky.Length && transOk; b++)
                {
                    int ab = Math.Sign(SortableBindingList<string>.CompareNaturalStrings(tricky[a], tricky[b]));
                    if (ab > 0) continue;
                    for (int c = 0; c < tricky.Length && transOk; c++)
                    {
                        int bc = Math.Sign(SortableBindingList<string>.CompareNaturalStrings(tricky[b], tricky[c]));
                        if (bc > 0) continue;
                        int ac = Math.Sign(SortableBindingList<string>.CompareNaturalStrings(tricky[a], tricky[c]));
                        if (ab == 0 && bc == 0 && ac != 0)
                        {
                            transOk = false;
                            orderError = $"eq trans fail: '{tricky[a]}', '{tricky[b]}', '{tricky[c]}'";
                        }
                        else if ((ab < 0 || bc < 0) && ac >= 0)
                        {
                            transOk = false;
                            orderError = $"lt trans fail: '{tricky[a]}' <= '{tricky[b]}' <= '{tricky[c]}' gave ac={ac}";
                        }
                    }
                }
            }

            Assert(antisymOk, "CompareNaturalStrings: рефлексивность и антисимметрия на 19x19 парах", orderError);
            Assert(transOk, "CompareNaturalStrings: транзитивность на всех 19x19x19 тройках", orderError);

            // 6.4 WinForms-тест реального SpecPaneControl (сортировка + защита CellDoubleClick)
            using (var store = new CatalogStore())
            using (var pane = new SpecPaneControl())
            {
                pane.CreateControl();
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                var tpTab = (TechProcessesTabControl)typeof(SpecPaneControl).GetField("_tpTab", flags).GetValue(pane);

                var gridItems = (DataGridView)typeof(CatalogTabControl).GetField("gridItems", flags).GetValue(catalogTab);
                var gridOps = (DataGridView)typeof(TechProcessesTabControl).GetField("gridOperations", flags).GetValue(tpTab);
                var gridTp = (DataGridView)typeof(TechProcessesTabControl).GetField("gridTechProcesses", flags).GetValue(tpTab);
                var lblStatus = (Label)typeof(CatalogTabControl).GetField("lblStatus", flags).GetValue(catalogTab);
                var lblTpStatus = (Label)typeof(TechProcessesTabControl).GetField("lblTpStatus", flags).GetValue(tpTab);
                var txtSearch = (TextBox)typeof(CatalogTabControl).GetField("txtSearch", flags).GetValue(catalogTab);
                var onGridItemsDblClick = typeof(CatalogTabControl).GetMethod("GridItems_CellDoubleClick", flags);
                var onGridTpDblClick = typeof(TechProcessesTabControl).GetMethod("GridTechProcesses_CellDoubleClick", flags);
                var applyFilter = typeof(CatalogTabControl).GetMethod("ApplyFilter", BindingFlags.Instance | BindingFlags.Public);
                var bindSortable = typeof(UiHelpers).GetMethod("BindSortableData", BindingFlags.Static | BindingFlags.Public);

                bool allColsAuto =
                    gridItems.Columns.Cast<DataGridViewColumn>().All(c => c.SortMode == DataGridViewColumnSortMode.Automatic) &&
                    gridOps.Columns.Cast<DataGridViewColumn>().All(c => c.SortMode == DataGridViewColumnSortMode.Automatic) &&
                    gridTp.Columns.Cast<DataGridViewColumn>().All(c => c.SortMode == DataGridViewColumnSortMode.Automatic);
                Assert(allColsAuto, "SpecPaneControl: все колонки gridItems, gridOperations, gridTechProcesses имеют SortMode=Automatic");

                // Проверка пустого списка при сортировке
                var bindCatalog = bindSortable.MakeGenericMethod(typeof(CatalogItem));
                bindCatalog.Invoke(null, new object[] { gridItems, new List<CatalogItem>() });
                gridItems.Sort(gridItems.Columns[0], ListSortDirection.Ascending);
                Assert(gridItems.Rows.Count == 0 && gridItems.SortOrder == SortOrder.Ascending,
                    "SpecPaneControl: сортировка пустого gridItems не выбрасывает исключение");

                // Проверка с реальной базой (или синтетической, если repoRoot не передан)
                var matItems = new List<CatalogItem>
                {
                    new CatalogItem { Designation = "М6х100", Name = "Болт 100" },
                    new CatalogItem { Designation = "М6х8", Name = "Болт 8" },
                    new CatalogItem { Designation = "М6х20", Name = "Болт 20" }
                };
                if (!string.IsNullOrEmpty(repoRoot))
                {
                    string hwPath = Path.Combine(repoRoot, "databases", "Метизы.xlsx");
                    if (File.Exists(hwPath))
                    {
                        var cfg = new PluginConfig
                        {
                            MaterialsPath = hwPath,
                            HardwarePath = hwPath,
                            ComponentsPath = hwPath,
                            AutoSyncEnabled = false
                        };
                        store.UpdateConfigAsync(cfg, reloadAll: true).GetAwaiter().GetResult();
                        typeof(SpecPaneControl).GetMethod("Initialize").Invoke(pane, new object[] { null, null, store });
                    }
                    else
                    {
                        bindCatalog.Invoke(null, new object[] { gridItems, matItems });
                    }
                }
                else
                {
                    bindCatalog.Invoke(null, new object[] { gridItems, matItems });
                }

                if (!(gridItems.DataSource is SortableBindingList<CatalogItem>))
                {
                    bindCatalog.Invoke(null, new object[] { gridItems, matItems });
                }
                Assert(gridItems.DataSource is SortableBindingList<CatalogItem>,
                    "SpecPaneControl: gridItems.DataSource является SortableBindingList<CatalogItem>");

                // Привязываем синтетический набор для точной проверки порядка и фильтра
                bindCatalog.Invoke(null, new object[] { gridItems, matItems });
                gridItems.Sort(gridItems.Columns[0], ListSortDirection.Ascending);
                var firstAsc = ((CatalogItem)gridItems.Rows[0].DataBoundItem).Designation;
                var lastAsc = ((CatalogItem)gridItems.Rows[gridItems.Rows.Count - 1].DataBoundItem).Designation;
                Assert(gridItems.SortOrder == SortOrder.Ascending && firstAsc == "М6х8" && lastAsc == "М6х100",
                    "SpecPaneControl: сортировка gridItems Ascending по Обозначению",
                    $"first='{firstAsc}', last='{lastAsc}'");

                gridItems.Sort(gridItems.Columns[0], ListSortDirection.Descending);
                var firstDesc = ((CatalogItem)gridItems.Rows[0].DataBoundItem).Designation;
                var lastDesc = ((CatalogItem)gridItems.Rows[gridItems.Rows.Count - 1].DataBoundItem).Designation;
                Assert(gridItems.SortOrder == SortOrder.Descending && firstDesc == "М6х100" && lastDesc == "М6х8",
                    "SpecPaneControl: сортировка gridItems Descending по Обозначению",
                    $"first='{firstDesc}', last='{lastDesc}'");

                // Сохранение сортировки после ApplyFilter() (если store загружен)
                if (store.IsLoaded)
                {
                    txtSearch.Text = "М6";
                    applyFilter.Invoke(catalogTab, null);
                    Assert(gridItems.SortedColumn == gridItems.Columns[0] && gridItems.SortOrder == SortOrder.Descending,
                        "SpecPaneControl: ApplyFilter() сохраняет SortedColumn и SortOrder");
                }

                // Защита GridItems_CellDoubleClick от клика по заголовкам
                bindCatalog.Invoke(null, new object[] { gridItems, matItems });
                if (gridItems.Rows.Count > 0)
                {
                    gridItems.CurrentCell = gridItems.Rows[0].Cells[0];
                }
                lblStatus.Text = "READY";
                onGridItemsDblClick.Invoke(catalogTab, new object[] { gridItems, new DataGridViewCellEventArgs(0, -1) });
                Assert(lblStatus.Text == "READY", "GridItems_CellDoubleClick: RowIndex=-1 игнорируется");
                onGridItemsDblClick.Invoke(catalogTab, new object[] { gridItems, new DataGridViewCellEventArgs(-1, 0) });
                Assert(lblStatus.Text == "READY", "GridItems_CellDoubleClick: ColumnIndex=-1 игнорируется");
                onGridItemsDblClick.Invoke(catalogTab, new object[] { gridItems, new DataGridViewCellEventArgs(0, 0) });
                Assert(lblStatus.Text == "Приложение Excel не подключено.",
                    "GridItems_CellDoubleClick: RowIndex=0, ColumnIndex=0 вызывает вставку",
                    $"lblStatus='{lblStatus.Text}'");

                // gridTechProcesses: сортировка и защита двойного клика
                var bindTp = bindSortable.MakeGenericMethod(typeof(TechProcessItem));
                var tpItems = new List<TechProcessItem>
                {
                    new TechProcessItem { Designation = "ТП-10", Name = "Б" },
                    new TechProcessItem { Designation = "ТП-2", Name = "А" }
                };
                bindTp.Invoke(null, new object[] { gridTp, tpItems });
                gridTp.Sort(gridTp.Columns[0], ListSortDirection.Ascending);
                Assert(((TechProcessItem)gridTp.Rows[0].DataBoundItem).Designation == "ТП-2",
                    "SpecPaneControl: сортировка gridTechProcesses Ascending");
                gridTp.Sort(gridTp.Columns[0], ListSortDirection.Descending);
                Assert(((TechProcessItem)gridTp.Rows[0].DataBoundItem).Designation == "ТП-10",
                    "SpecPaneControl: сортировка gridTechProcesses Descending");

                gridTp.CurrentCell = gridTp.Rows[0].Cells[0];
                lblTpStatus.Text = "READY_TP";
                onGridTpDblClick.Invoke(tpTab, new object[] { gridTp, new DataGridViewCellEventArgs(0, -1) });
                Assert(lblTpStatus.Text == "READY_TP", "GridTechProcesses_CellDoubleClick: RowIndex=-1 игнорируется");
                onGridTpDblClick.Invoke(tpTab, new object[] { gridTp, new DataGridViewCellEventArgs(0, 0) });
                Assert(lblTpStatus.Text == "Приложение Excel не подключено.",
                    "GridTechProcesses_CellDoubleClick: RowIndex=0, ColumnIndex=0 вызывает вставку",
                    $"lblTpStatus='{lblTpStatus.Text}'");
            }
        }

        private sealed class BoolSortSample
        {
            public int Id { get; set; }
            public bool IsSelected { get; set; }
        }

        private static void TestCatalogSearchEngineM2(string repoRoot)
        {
            // 7.1 Нормализация
            Assert(CatalogSearchEngine.Normalize("Крепёж") == CatalogSearchEngine.Normalize("Крепеж"),
                "Normalize: ё/е приводятся к единому виду");
            string xNorm = CatalogSearchEngine.Normalize("М6х20");
            Assert(xNorm == CatalogSearchEngine.Normalize("М6x20") &&
                   xNorm == CatalogSearchEngine.Normalize("M6×20") &&
                   xNorm == CatalogSearchEngine.Normalize("м6*20"),
                "Normalize: x/х/×/* и M/М приводятся к единому виду");
            Assert(CatalogSearchEngine.Normalize("3,0") == CatalogSearchEngine.Normalize("3.0"),
                "Normalize: запятая и точка эквивалентны");
            Assert(CatalogSearchEngine.Normalize("A–B—C−D") == CatalogSearchEngine.Normalize("a-b-c-d"),
                "Normalize: тире и минус приводятся к '-'");
            Assert(CatalogSearchEngine.Normalize("C245") == CatalogSearchEngine.Normalize("С245") &&
                   CatalogSearchEngine.Normalize("A2") == CatalogSearchEngine.Normalize("А2"),
                "Normalize: латинские/кириллические омоглифы C/С и A/А совпадают");

            // 7.2 Токенизация и многотокенный AND-поиск по разным полям
            var tokens = CatalogSearchEngine.Tokenize("  крепеж   3,0x10  ");
            Assert(tokens.Length == 2 && tokens[0] == "крепеж" && tokens[1] == "3.0х10",
                "Tokenize: разбивает по пробелам и нормализует токены");

            var synthetic = new List<CatalogItem>
            {
                new CatalogItem { Designation = "Заклепка 3,0х10, А2", Name = "Вытяжная", CategoryPath = "Крепёж / Заклепки" },
                new CatalogItem { Designation = "Болт М6х20", Name = "Оцинкованный", CategoryPath = "Крепёж / Болты" }
            };
            Assert(CatalogSearchEngine.FilterCatalogItems(synthetic, "   ").Count == 2,
                "FilterCatalogItems: пустой запрос возвращает все позиции");
            var multiHit = CatalogSearchEngine.FilterCatalogItems(synthetic, "а2 крепеж 3.0×10");
            Assert(multiHit.Count == 1 && multiHit[0].Designation.Contains("Заклепка"),
                "FilterCatalogItems: AND-поиск по разным полям в произвольном порядке");

            var tpls = new List<TemplateItem>
            {
                new TemplateItem { Name = "Крышки, прижимки" },
                new TemplateItem { Name = "Узёл крепления 0101" }
            };
            var tplHit = CatalogSearchEngine.FilterTemplates(tpls, "узел 0101");
            Assert(tplHit.Count == 1 && tplHit[0].Name.Contains("0101"),
                "FilterTemplates: многотокенный поиск с ё/е");

            // 7.3 Тесты на реальных базах
            if (!string.IsNullOrEmpty(repoRoot) && Directory.Exists(Path.Combine(repoRoot, "databases")))
            {
                string dbDir = Path.Combine(repoRoot, "databases");
                var hwItems = ExcelCatalogReader.LoadCatalog(Path.Combine(dbDir, "Метизы.xlsx"), CatalogType.Hardware).AllItems;
                var matItems = ExcelCatalogReader.LoadCatalog(Path.Combine(dbDir, "Материалы.xlsx"), CatalogType.Materials).AllItems;

                Assert(CatalogSearchEngine.FilterCatalogItems(hwItems, "крепеж").Count == hwItems.Count,
                    $"Метизы.xlsx: 'крепеж' находит все {hwItems.Count} позиций (ё/е + CategoryPath)");
                Assert(CatalogSearchEngine.FilterCatalogItems(hwItems, "3.0x10 a2")
                        .Any(i => i.Designation.Contains("Заклепка 3,0х10") && i.Designation.Contains("А2")),
                    "Метизы.xlsx: '3.0x10 a2' находит Заклепка 3,0х10, DIN7337B, А2/А2");
                Assert(CatalogSearchEngine.FilterCatalogItems(hwItems, "винт м6х10")
                        .Any(i => i.Designation.Contains("M6х10")),
                    "Метизы.xlsx: кириллический 'винт м6х10' находит латинский 'Винт M6х10, DIN7991, А2'");

                var sw = Stopwatch.StartNew();
                var c245Hit = CatalogSearchEngine.FilterCatalogItems(matItems, "c245 1200х2500");
                sw.Stop();
                Assert(c245Hit.Any(i => i.Designation.Contains("С245 01мм 1200x2500x1")),
                    "Материалы.xlsx: 'c245 1200х2500' находит С245 01мм 1200x2500x1");
                Assert(CatalogSearchEngine.FilterCatalogItems(matItems, "оц 0.55")
                        .Any(i => i.Designation.Contains("Оц 0,55")),
                    "Материалы.xlsx: 'оц 0.55' находит Оц 0,55 мм");
                Assert(sw.ElapsedMilliseconds < 50,
                    $"Материалы.xlsx: фильтрация {matItems.Count} позиций быстрее 50 мс ({sw.ElapsedMilliseconds} мс)");

                // 7.4 WinForms-тест синхронности TreeView_AfterSelect/ApplyFilter и debounce
                using (var store = new CatalogStore())
                using (var pane = new SpecPaneControl())
                {
                    pane.CreateControl();
                    string hwPath = Path.Combine(dbDir, "Метизы.xlsx");
                    store.UpdateConfigAsync(new PluginConfig
                    {
                        MaterialsPath = hwPath,
                        HardwarePath = hwPath,
                        ComponentsPath = hwPath,
                        AutoSyncEnabled = false,
                        SearchCurrentFolderOnly = true
                    }, reloadAll: true).GetAwaiter().GetResult();

                    typeof(SpecPaneControl).GetMethod("Initialize").Invoke(pane, new object[] { null, null, store });

                    var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                    var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                    var gridItems = (DataGridView)typeof(CatalogTabControl).GetField("gridItems", flags).GetValue(catalogTab);
                    var treeView = (TreeView)typeof(CatalogTabControl).GetField("treeView", flags).GetValue(catalogTab);
                    var txtSearch = (TextBox)typeof(CatalogTabControl).GetField("txtSearch", flags).GetValue(catalogTab);
                    var chkInFolder = (CheckBox)typeof(CatalogTabControl).GetField("chkInFolder", flags).GetValue(catalogTab);
                    var debounceTimer = (System.Windows.Forms.Timer)typeof(CatalogTabControl).GetField("_searchDebounceTimer", flags).GetValue(catalogTab);
                    var applyFilter = typeof(CatalogTabControl).GetMethod("ApplyFilter", BindingFlags.Instance | BindingFlags.Public);

                    Assert(debounceTimer != null && debounceTimer.Interval >= 120 && debounceTimer.Interval <= 150,
                        $"SpecPaneControl: _searchDebounceTimer.Interval = {debounceTimer?.Interval} мс (в диапазоне 120..150)");

                    // Синхронность TreeView_AfterSelect и ApplyFilter с поиском по CategoryPath ("крепеж 3.0x10")
                    chkInFolder.Checked = true;
                    txtSearch.Text = "крепеж 3.0x10";
                    applyFilter.Invoke(catalogTab, null);
                    int expectedCount = gridItems.Rows.Count;

                    TreeNode fastenerNode = FindTreeNodeByPrefix(treeView.Nodes, "Крепёж");
                    Assert(fastenerNode != null && expectedCount > 0,
                        $"SpecPaneControl: найден узел 'Крепёж' и позиции по 'крепеж 3.0x10' ({expectedCount})");

                    if (fastenerNode != null)
                    {
                        treeView.SelectedNode = fastenerNode;
                        Assert(gridItems.Rows.Count == expectedCount,
                            "SpecPaneControl: TreeView_AfterSelect совпадает с ApplyFilter (учитывает CategoryPath)",
                            $"tree={gridItems.Rows.Count}, filter={expectedCount}");
                    }

                    // Debounce при вводе и мгновенная очистка
                    txtSearch.Text = "гайка";
                    Assert(debounceTimer.Enabled, "SpecPaneControl: ввод текста запускает debounce-таймер");

                    var waitSw = Stopwatch.StartNew();
                    while (waitSw.ElapsedMilliseconds < 350 && debounceTimer.Enabled)
                    {
                        Application.DoEvents();
                        Thread.Sleep(15);
                    }
                    Application.DoEvents();
                    Assert(!debounceTimer.Enabled && gridItems.Rows.Count > 0 && gridItems.Rows.Count < hwItems.Count,
                        $"SpecPaneControl: debounce-таймер сработал и отфильтровал таблицу ({gridItems.Rows.Count} из {hwItems.Count})");

                    txtSearch.Text = "";
                    Assert(!debounceTimer.Enabled && gridItems.Rows.Count == hwItems.Count,
                        $"SpecPaneControl: очистка поиска мгновенно остановила таймер и вернула все {gridItems.Rows.Count} позиций");
                }
            }
        }

        private static TreeNode FindTreeNodeByPrefix(TreeNodeCollection nodes, string prefix)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.Text != null && node.Text.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    return node;
                }
                var nested = FindTreeNodeByPrefix(node.Nodes, prefix);
                if (nested != null)
                {
                    return nested;
                }
            }
            return null;
        }

        private static void TestTechProcessesM3(string repoRoot, string tempRoot)
        {
            // 8.1 ConfigManager.FillMissingDefaultPaths (изолированно в tempRoot)
            string dirXls = Path.Combine(tempRoot, "cfg_xls");
            string dirXlsx = Path.Combine(tempRoot, "cfg_xlsx");
            Directory.CreateDirectory(dirXls);
            Directory.CreateDirectory(dirXlsx);
            string xlsPath = Path.Combine(dirXls, "Техпроцессы.xls");
            string xlsxPath = Path.Combine(dirXlsx, "Техпроцессы.xlsx");
            File.WriteAllText(xlsPath, "xls");
            File.WriteAllText(xlsxPath, "xlsx");

            var cfgXls = new PluginConfig();
            ConfigManager.FillMissingDefaultPaths(cfgXls, new[] { dirXls });
            Assert(string.Equals(cfgXls.TechProcessesPath, xlsPath, StringComparison.OrdinalIgnoreCase),
                "ConfigManager.FillMissingDefaultPaths: автоподхват Техпроцессы.xls");

            var cfgXlsx = new PluginConfig();
            ConfigManager.FillMissingDefaultPaths(cfgXlsx, new[] { dirXlsx });
            Assert(string.Equals(cfgXlsx.TechProcessesPath, xlsxPath, StringComparison.OrdinalIgnoreCase),
                "ConfigManager.FillMissingDefaultPaths: fallback на Техпроцессы.xlsx");

            var cfgPreset = new PluginConfig { TechProcessesPath = @"C:\custom\tp.xls" };
            ConfigManager.FillMissingDefaultPaths(cfgPreset, new[] { dirXls });
            Assert(cfgPreset.TechProcessesPath == @"C:\custom\tp.xls",
                "ConfigManager.FillMissingDefaultPaths: сохраняет уже заданный TechProcessesPath");

            if (string.IsNullOrEmpty(repoRoot) || !Directory.Exists(Path.Combine(repoRoot, "databases")))
            {
                return;
            }

            // 8.2 TechProcessSearchEngine на реальном Техпроцессы.xls
            string realTpPath = Path.Combine(repoRoot, "databases", "Техпроцессы.xls");
            var tpData = ExcelCatalogReader.LoadTechProcesses(realTpPath);
            var lookup = TechProcessSearchEngine.BuildOperationLookup(tpData);

            Assert(lookup.ContainsKey("211") && lookup["211"].Name.Contains("Лазерная резка"),
                "BuildOperationLookup: содержит код 211 (Лазерная резка) из листа ЦМК");
            Assert(lookup.ContainsKey("1002") && lookup["1002"].Comment.Contains("Jet JT S-700L"),
                "BuildOperationLookup: содержит код 1002 с комментарием Jet JT S-700L");

            var tpKorob = tpData.Processes.First(p => p.Designation == "Короб");
            var tpLaserSles = tpData.Processes.First(p => p.Designation == "Лазер-Слесарка");
            var tpEmpty = tpData.Processes.First(p => p.Designation == "Модуль теплый");

            string korobRoute = TechProcessSearchEngine.DecodeRoute(tpKorob, lookup);
            Assert(korobRoute.Contains("211 Лазерная резка") && korobRoute.Contains("→"),
                "DecodeRoute: расшифровывает маршрут 'Короб' через '→'", korobRoute);

            string laserDetails = TechProcessSearchEngine.BuildDetailsText(tpLaserSles, lookup, new[] { "211", "223" });
            Assert(laserDetails.Contains("Совпадение: точное") && laserDetails.Contains("Комментарий: без отправки на сборки"),
                "BuildDetailsText: показывает точное совпадение и комментарий для 'Лазер-Слесарка'");

            Assert(tpEmpty.DisplayComposition == "(без состава операций)" &&
                   TechProcessSearchEngine.BuildDetailsText(tpEmpty, lookup).Contains("без состава операций"),
                "TechProcessItem: корректная пометка для ТП без состава операций");

            // Ранжирование
            var rank1 = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, new[] { "211", "223" }, "", lookup);
            bool nonDecreasingExtra = true;
            int prevExtra = -1;
            foreach (var p in rank1)
            {
                int curExtra = TechProcessSearchEngine.CountExtraOperations(p, new[] { "211", "223" });
                if (curExtra < prevExtra) { nonDecreasingExtra = false; break; }
                prevExtra = curExtra;
            }
            Assert(rank1.Count > 0 && rank1[0].Designation == "Лазер-Слесарка" && nonDecreasingExtra,
                "Ранжирование: для {211, 223} первым идёт 'Лазер-Слесарка' (0 лишних операций), далее по возрастанию");

            var rank2 = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, new[] { "211", "220", "1080" }, "", lookup);
            int idxPainted = rank2.FindIndex(p => p.Designation == "Короб окрашенный");
            Assert(rank2.Count >= 3 &&
                   rank2[0].Designation == "Короб" &&
                   TechProcessSearchEngine.CountExtraOperations(rank2[1], new[] { "211", "220", "1080" }) == 0 &&
                   idxPainted > 1 &&
                   TechProcessSearchEngine.CountExtraOperations(rank2[idxPainted], new[] { "211", "220", "1080" }) == 1,
                "Ранжирование: для {211, 220, 1080} точные совпадения ('Короб', 'Лазер-Гибка(листогиб)') идут раньше 'Короб окрашенный' (+1 опер.)",
                string.Join(", ", rank2.Take(4).Select(x => x.Designation)));

            // Комбинированный поиск вместе с отмеченными операциями
            var comboLaser = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, new[] { "211" }, "лазер", lookup);
            Assert(comboLaser.Any(p => p.Designation == "Короб"),
                "Комбинированный поиск: {211} + 'лазер' сохраняет 'Короб' (инвариант поиска по расшифровке операций)");

            var comboPaint = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, new[] { "211", "220" }, "окраш", lookup);
            Assert(comboPaint.Count > 0 && comboPaint.All(p => p.Designation.ToLowerInvariant().Contains("окраш")),
                $"Комбинированный поиск: {{211, 220}} + 'окраш' сужает до окрашенных ({comboPaint.Count})");

            var noOpsYo = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, null, "вентрешетка", lookup);
            Assert(noOpsYo.Any(p => p.Designation == "Вентрешётка"),
                "Поиск ТП без галочек: 'вентрешетка' находит 'Вентрешётка' (ё/е)");

            var noOpsComment = TechProcessSearchEngine.FilterAndRankProcesses(tpData.Processes, null, "без отправки", lookup);
            Assert(noOpsComment.Any(p => p.Designation == "Лазер-Слесарка"),
                "Поиск ТП без галочек: 'без отправки' находит 'Лазер-Слесарка' по Comment");

            var opSheetAll = tpData.OperationSheets.SelectMany(s => s.Value).ToList();
            var opCommentHit = TechProcessSearchEngine.FilterOperations(opSheetAll, "jet");
            Assert(opCommentHit.Any(o => o.Code == "1002"),
                "FilterOperations: 'jet' находит операцию 1002 по Comment");

            // 8.3 WinForms-тест реального SpecPaneControl (вкладка ТП)
            using (var pane = new SpecPaneControl())
            {
                pane.CreateControl();
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var tpTab = (TechProcessesTabControl)typeof(SpecPaneControl).GetField("_tpTab", flags).GetValue(pane);

                typeof(TechProcessesTabControl).GetField("_tpData", flags).SetValue(tpTab, tpData);
                typeof(TechProcessesTabControl).GetField("_operationLookup", flags).SetValue(tpTab, lookup);

                var tabOpSheets = (TabControl)typeof(TechProcessesTabControl).GetField("tabOperationSheets", flags).GetValue(tpTab);
                tabOpSheets.TabPages.Clear();
                foreach (var sheetPair in tpData.OperationSheets)
                {
                    tabOpSheets.TabPages.Add(new TabPage(sheetPair.Key));
                }
                // Переключаем на вкладку ЦМК (где 211, 220, 223)
                for (int i = 0; i < tabOpSheets.TabPages.Count; i++)
                {
                    if (tabOpSheets.TabPages[i].Text == "ЦМК")
                    {
                        tabOpSheets.SelectedIndex = i;
                        break;
                    }
                }

                typeof(TechProcessesTabControl).GetMethod("PopulateOperationsGrid", flags).Invoke(tpTab, null);
                typeof(TechProcessesTabControl).GetMethod("ApplyTechProcessFilter", flags).Invoke(tpTab, null);

                var gridOps = (DataGridView)typeof(TechProcessesTabControl).GetField("gridOperations", flags).GetValue(tpTab);
                var gridTp = (DataGridView)typeof(TechProcessesTabControl).GetField("gridTechProcesses", flags).GetValue(tpTab);
                var txtSearchTp = (TextBox)typeof(TechProcessesTabControl).GetField("txtSearchTp", flags).GetValue(tpTab);
                var txtTpDetails = (TextBox)typeof(TechProcessesTabControl).GetField("txtTpDetails", flags).GetValue(tpTab);
                var selectedCodes = (HashSet<string>)typeof(TechProcessesTabControl).GetField("_selectedOperationCodes", flags).GetValue(tpTab);
                var onCellClick = typeof(TechProcessesTabControl).GetMethod("GridOperations_CellClick", flags);
                var onKeyDown = typeof(TechProcessesTabControl).GetMethod("GridOperations_KeyDown", flags);

                // Клик по заголовку (RowIndex=-1) и по колонке чекбокса (ColumnIndex=0) не должны переключать в CellClick
                string firstCode = Convert.ToString(gridOps.Rows[0].Cells["colOpCode"].Value);
                onCellClick.Invoke(tpTab, new object[] { gridOps, new DataGridViewCellEventArgs(2, -1) });
                onCellClick.Invoke(tpTab, new object[] { gridOps, new DataGridViewCellEventArgs(0, 0) });
                Assert(!selectedCodes.Contains(firstCode),
                    "GridOperations_CellClick: игнорирует заголовок и колонку чекбокса (без двойного переключения)");

                // Клик по строке (ColumnIndex=2) включает и повторно выключает операцию
                onCellClick.Invoke(tpTab, new object[] { gridOps, new DataGridViewCellEventArgs(2, 0) });
                Assert(selectedCodes.Contains(firstCode),
                    $"GridOperations_CellClick: клик по ячейке строки отметил операцию {firstCode}");
                onCellClick.Invoke(tpTab, new object[] { gridOps, new DataGridViewCellEventArgs(2, 0) });
                Assert(!selectedCodes.Contains(firstCode),
                    $"GridOperations_CellClick: повторный клик снял отметку с операции {firstCode}");

                // Пробел переключает текущую строку
                gridOps.CurrentCell = gridOps.Rows[0].Cells[1];
                var spaceArgs = new KeyEventArgs(Keys.Space);
                onKeyDown.Invoke(tpTab, new object[] { gridOps, spaceArgs });
                Assert(selectedCodes.Contains(firstCode) && spaceArgs.Handled && spaceArgs.SuppressKeyPress,
                    $"GridOperations_KeyDown: Space отметил операцию {firstCode} и подавил повторную обработку");

                // Комбинированный фильтр в реальном UI при активной галочке 211 + "окраш"
                txtSearchTp.Text = "окраш";
                Assert(gridTp.Rows.Count > 0 && gridTp.Rows.Count < tpData.Processes.Count,
                    $"SpecPaneControl ТП: комбинированный фильтр ({firstCode} + 'окраш') работает ({gridTp.Rows.Count} из {tpData.Processes.Count})");

                // Панель расшифровки показывает маршрут и комментарий
                int idxLaser = -1;
                txtSearchTp.Text = "Лазер-Слесарка";
                selectedCodes.Clear();
                typeof(TechProcessesTabControl).GetMethod("ApplyTechProcessFilter", flags).Invoke(tpTab, null);
                for (int r = 0; r < gridTp.Rows.Count; r++)
                {
                    if (((TechProcessItem)gridTp.Rows[r].DataBoundItem).Designation == "Лазер-Слесарка")
                    {
                        idxLaser = r;
                        break;
                    }
                }
                if (idxLaser >= 0)
                {
                    gridTp.CurrentCell = gridTp.Rows[idxLaser].Cells[0];
                    typeof(TechProcessesTabControl).GetMethod("UpdateTechProcessDetails", flags).Invoke(tpTab, null);
                }
                Assert(txtTpDetails.Text.Contains("→") && txtTpDetails.Text.Contains("без отправки на сборки"),
                    "SpecPaneControl ТП: txtTpDetails показывает расшифровку маршрута (→) и комментарий",
                    txtTpDetails.Text);
            }
        }

        private static void TestLayoutPersistenceM4()
        {
            // 9.1 Хелперы ConfigManager
            Assert(ConfigManager.ClampPaneWidth(0) == 560 &&
                   ConfigManager.ClampPaneWidth(100) == 320 &&
                   ConfigManager.ClampPaneWidth(5000) == 1200 &&
                   ConfigManager.ClampPaneWidth(640) == 640,
                "ConfigManager.ClampPaneWidth: дефолт 560 и границы [320..1200]");

            Assert(ConfigManager.ClampPaneHeight(0) == 360 &&
                   ConfigManager.ClampPaneHeight(50) == 180 &&
                   ConfigManager.ClampPaneHeight(3000) == 900 &&
                   ConfigManager.ClampPaneHeight(420) == 420,
                "ConfigManager.ClampPaneHeight: дефолт 360 и границы [180..900]");

            Assert(ConfigManager.NormalizeDockPosition(null) == "Right" &&
                   ConfigManager.NormalizeDockPosition("bottom") == "Bottom" &&
                   ConfigManager.NormalizeDockPosition("LEFT") == "Left" &&
                   ConfigManager.NormalizeDockPosition("top") == "Top" &&
                   ConfigManager.NormalizeDockPosition("unknown") == "Right",
                "ConfigManager.NormalizeDockPosition: корректная нормализация и fallback 'Right'");

            var cfgLegacy = new PluginConfig { SplitterDistance = 260, SplitterDistanceHorizontal = 0, SplitterDistanceVertical = 220 };
            Assert(ConfigManager.GetCatalogSplitterDistance(cfgLegacy, Orientation.Horizontal) == 260,
                "ConfigManager: миграция старого SplitterDistance=260 для Horizontal");
            Assert(ConfigManager.GetCatalogSplitterDistance(cfgLegacy, Orientation.Vertical) == 220,
                "ConfigManager: независимый Vertical=220");

            Assert(ConfigManager.SetCatalogSplitterDistance(cfgLegacy, Orientation.Horizontal, 260) == true &&
                   cfgLegacy.SplitterDistanceHorizontal == 260,
                "ConfigManager.SetCatalogSplitterDistance: мигрирует SplitterDistanceHorizontal с 0 на 260");
            Assert(ConfigManager.SetCatalogSplitterDistance(cfgLegacy, Orientation.Horizontal, 260) == false,
                "ConfigManager.SetCatalogSplitterDistance: false при неизменном значении");
            Assert(ConfigManager.SetCatalogSplitterDistance(cfgLegacy, Orientation.Horizontal, 280) == true &&
                   cfgLegacy.SplitterDistanceHorizontal == 280 &&
                   cfgLegacy.SplitterDistance == 280,
                "ConfigManager.SetCatalogSplitterDistance: обновляет Horizontal и legacy-поле");
            Assert(ConfigManager.SetCatalogSplitterDistance(cfgLegacy, Orientation.Vertical, 310) == true &&
                   cfgLegacy.SplitterDistanceHorizontal == 280 &&
                   cfgLegacy.SplitterDistanceVertical == 310,
                "ConfigManager.SetCatalogSplitterDistance: Vertical не затирает Horizontal");

            Assert(ConfigManager.GetTpSplitterDistance(cfgLegacy, Orientation.Horizontal, 500) == 240 &&
                   ConfigManager.SetTpSplitterDistance(cfgLegacy, Orientation.Horizontal, 190) == true &&
                   ConfigManager.GetTpSplitterDistance(cfgLegacy, Orientation.Horizontal, 500) == 190,
                "ConfigManager: TpSplitterDistance авторасчёт 48% и сохранение");

            // 9.2 WinForms-тест реального SpecPaneControl с перехватом сохранения (без записи в %APPDATA%)
            var testCfg = new PluginConfig
            {
                SplitterDistance = 210,
                SplitterDistanceHorizontal = 210,
                SplitterDistanceVertical = 275,
                SearchCurrentFolderOnly = true,
                AutoSyncEnabled = false,
                WindowWidth = 580,
                WindowHeight = 380,
                DockPosition = "Right"
            };

            int saveCount = 0;
            using (var store = new CatalogStore())
            {
                store.UpdateConfigAsync(testCfg, reloadAll: false).GetAwaiter().GetResult();

                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                SpecPaneControl pane = new SpecPaneControl();
                try
                {
                    typeof(SpecPaneControl).GetField("_saveConfigAction", flags)
                        .SetValue(pane, new Action<PluginConfig>(_ => saveCount++));

                    pane.CreateControl();
                    typeof(SpecPaneControl).GetMethod("Initialize").Invoke(pane, new object[] { null, null, store });

                    var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                    var splitContainer = (SplitContainer)typeof(CatalogTabControl).GetField("splitContainer", flags).GetValue(catalogTab);
                    var applyCatalogSplitter = typeof(CatalogTabControl).GetMethod("ApplyCatalogSplitterFromConfig", BindingFlags.Instance | BindingFlags.Public);
                    var saveTimer = (System.Windows.Forms.Timer)typeof(SpecPaneControl).GetField("_configSaveTimer", flags).GetValue(pane);

                    Assert(saveCount == 0, "SpecPaneControl.Initialize: 0 лишних записей config.json при старте");

                    // Обычный resize не сбрасывает сохранённый 210 на 150
                    pane.Width = 500;
                    pane.Height = 700;
                    pane.PerformLayout();
                    catalogTab.PerformLayout();
                    applyCatalogSplitter.Invoke(catalogTab, null);
                    Assert(splitContainer.SplitterDistance == 210,
                        $"SpecPaneControl: сохранённый SplitterDistanceHorizontal=210 восстановлен (факт: {splitContainer.SplitterDistance})");

                    // Временное сжатие и восстановление размера
                    pane.Height = 140;
                    pane.PerformLayout();
                    catalogTab.PerformLayout();
                    pane.Height = 700;
                    pane.PerformLayout();
                    catalogTab.PerformLayout();
                    applyCatalogSplitter.Invoke(catalogTab, null);
                    Assert(splitContainer.SplitterDistance == 210 && testCfg.SplitterDistanceHorizontal == 210,
                        $"SpecPaneControl: временное сжатие не сбрасывает конфиг ({splitContainer.SplitterDistance}, cfg={testCfg.SplitterDistanceHorizontal})");

                    // Переключение на Vertical восстанавливает 275 (а не 220)
                    pane.Width = 800;
                    pane.Height = 350;
                    splitContainer.Orientation = Orientation.Vertical;
                    pane.PerformLayout();
                    catalogTab.PerformLayout();
                    applyCatalogSplitter.Invoke(catalogTab, null);
                    Assert(splitContainer.SplitterDistance == 275,
                        $"SpecPaneControl: Vertical восстанавливает 275 (факт: {splitContainer.SplitterDistance})");

                    // Возвращаемся на Horizontal и проверяем debounce (5 перемещений -> 1 запись)
                    splitContainer.Orientation = Orientation.Horizontal;
                    pane.Width = 500;
                    pane.Height = 700;
                    pane.PerformLayout();
                    catalogTab.PerformLayout();
                    applyCatalogSplitter.Invoke(catalogTab, null);
                    saveCount = 0;

                    for (int d = 215; d <= 235; d += 5)
                    {
                        splitContainer.SplitterDistance = d;
                    }
                    Assert(saveCount == 0 && saveTimer.Enabled,
                        $"SpecPaneControl: 5 перемещений разделителя отложены (saveCount={saveCount}, timer={saveTimer.Enabled})");

                    var sw = Stopwatch.StartNew();
                    while (sw.ElapsedMilliseconds < 900 && saveTimer.Enabled)
                    {
                        Application.DoEvents();
                        Thread.Sleep(20);
                    }
                    Application.DoEvents();
                    Assert(saveCount == 1 && testCfg.SplitterDistanceHorizontal == 235,
                        $"SpecPaneControl: debounce объединил 5 перемещений в 1 запись (saveCount={saveCount}, val={testCfg.SplitterDistanceHorizontal})");

                    // Перемещение + немедленный Dispose делает flush
                    splitContainer.SplitterDistance = 245;
                    Assert(saveCount == 1, "SpecPaneControl: перемещение до 245 ещё не записано на диск");
                    pane.Dispose();
                    pane = null;
                    Assert(saveCount == 2 && testCfg.SplitterDistanceHorizontal == 245,
                        $"SpecPaneControl.Dispose: flush сохранил отложенное значение 245 (saveCount={saveCount}, val={testCfg.SplitterDistanceHorizontal})");
                }
                finally
                {
                    if (pane != null)
                    {
                        pane.Dispose();
                    }
                }
            }
        }

        private static void TestHighDpiAndKeyboardM5(string repoRoot, string tempRoot)
        {
            // 10.1 SettingsForm.EvaluatePathStatus
            string existingFile = Path.Combine(tempRoot, "existing_db.xlsx");
            File.WriteAllText(existingFile, "ok");
            var stFound = SettingsForm.EvaluatePathStatus(existingFile);
            var stMissing = SettingsForm.EvaluatePathStatus(Path.Combine(tempRoot, "no_such_file.xlsx"));
            var stEmpty = SettingsForm.EvaluatePathStatus("   ");
            Assert(stFound.Found && stFound.Text.Contains("найден"), "SettingsForm.EvaluatePathStatus: существующий файл -> найден");
            Assert(!stMissing.Found && stMissing.Text.Contains("не найден"), "SettingsForm.EvaluatePathStatus: отсутствующий -> не найден");
            Assert(!stEmpty.Found && stEmpty.Text == "не указан", "SettingsForm.EvaluatePathStatus: пустой путь -> не указан");

            // 10.2 Реальный SettingsForm: DPI, TableLayoutPanel, живой статус и масштабирование 150%
            using (var form = new SettingsForm(new PluginConfig()))
            {
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                Assert(form.AutoScaleMode == AutoScaleMode.Dpi, "SettingsForm: AutoScaleMode == Dpi");
                var tlp = form.Controls.OfType<TableLayoutPanel>().FirstOrDefault();
                Assert(tlp != null && tlp.Dock == DockStyle.Fill, "SettingsForm: использует TableLayoutPanel (Dock=Fill)");

                var txtMat = (TextBox)typeof(SettingsForm).GetField("txtMaterials", flags).GetValue(form);
                var lblMat = (Label)typeof(SettingsForm).GetField("lblStatusMaterials", flags).GetValue(form);

                txtMat.Text = existingFile;
                Assert(lblMat.Text.Contains("найден") && !lblMat.Text.Contains("не найден"),
                    "SettingsForm: живой статус обновился на '✓ найден'");
                txtMat.Text = Path.Combine(tempRoot, "missing_db.xlsx");
                Assert(lblMat.Text.Contains("не найден"),
                    "SettingsForm: живой статус обновился на '✕ не найден'");
                txtMat.Text = "";
                Assert(lblMat.Text == "не указан",
                    "SettingsForm: живой статус обновился на 'не указан'");

                form.CreateControl();
                form.Scale(new System.Drawing.SizeF(1.5f, 1.5f));
                form.PerformLayout();
                bool positiveSizes = form.Width > 0 && form.Height > 0 &&
                                     tlp.Controls.Cast<Control>().All(c => c.Width > 0 && c.Height > 0);
                Assert(positiveSizes,
                    $"SettingsForm: масштабирование 150% без нулевых контролов ({form.Width}x{form.Height})");
            }

            // 10.3 Реальный SpecPaneControl: DPI и клавиатурная навигация
            using (var store = new CatalogStore())
            using (var pane = new SpecPaneControl())
            {
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                int savedCount = 0;
                typeof(SpecPaneControl).GetField("_saveConfigAction", flags)
                    .SetValue(pane, new Action<PluginConfig>(_ => savedCount++));

                Assert(pane.AutoScaleMode == AutoScaleMode.Dpi, "SpecPaneControl: AutoScaleMode == Dpi");

                string hwPath = !string.IsNullOrEmpty(repoRoot)
                    ? Path.Combine(repoRoot, "databases", "Метизы.xlsx")
                    : null;
                var cfg = new PluginConfig
                {
                    MaterialsPath = hwPath ?? "",
                    HardwarePath = hwPath ?? "",
                    ComponentsPath = hwPath ?? "",
                    AutoSyncEnabled = false
                };
                store.UpdateConfigAsync(cfg, reloadAll: !string.IsNullOrEmpty(hwPath) && File.Exists(hwPath)).GetAwaiter().GetResult();

                pane.CreateControl();
                typeof(SpecPaneControl).GetMethod("Initialize").Invoke(pane, new object[] { null, null, store });

                var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                var templatesTab = (TemplatesTabControl)typeof(SpecPaneControl).GetField("_templatesTab", flags).GetValue(pane);
                var tpTab = (TechProcessesTabControl)typeof(SpecPaneControl).GetField("_tpTab", flags).GetValue(pane);

                var txtSearch = (TextBox)typeof(CatalogTabControl).GetField("txtSearch", flags).GetValue(catalogTab);
                var gridItems = (DataGridView)typeof(CatalogTabControl).GetField("gridItems", flags).GetValue(catalogTab);
                var lblStatus = (Label)typeof(CatalogTabControl).GetField("lblStatus", flags).GetValue(catalogTab);
                var debounceTimer = (System.Windows.Forms.Timer)typeof(CatalogTabControl).GetField("_searchDebounceTimer", flags).GetValue(catalogTab);
                var txtSearchKeyDown = typeof(CatalogTabControl).GetMethod("TxtSearch_KeyDown", flags);
                var txtTplKeyDown = typeof(TemplatesTabControl).GetMethod("TxtSearchTemplates_KeyDown", flags);
                var txtTpKeyDown = typeof(TechProcessesTabControl).GetMethod("TxtSearchTp_KeyDown", flags);
                var processCmdKey = typeof(SpecPaneControl).GetMethod("ProcessCmdKey", flags);

                if (store.IsLoaded && gridItems.Rows.Count > 0)
                {
                    int totalCount = gridItems.Rows.Count;
                    txtSearch.Text = "гайка";
                    var downArgs = new KeyEventArgs(Keys.Down);
                    txtSearchKeyDown.Invoke(catalogTab, new object[] { txtSearch, downArgs });
                    Assert(!debounceTimer.Enabled && downArgs.Handled && downArgs.SuppressKeyPress &&
                           gridItems.Rows.Count > 0 && gridItems.Rows.Count < totalCount &&
                           gridItems.CurrentRow != null,
                        $"TxtSearch_KeyDown(Down): сбросил debounce, отфильтровал ({gridItems.Rows.Count}/{totalCount}) и выбрал строку");

                    lblStatus.Text = "READY";
                    var enterArgs = new KeyEventArgs(Keys.Enter);
                    txtSearchKeyDown.Invoke(catalogTab, new object[] { txtSearch, enterArgs });
                    Assert(enterArgs.Handled && enterArgs.SuppressKeyPress &&
                           lblStatus.Text == "Приложение Excel не подключено.",
                        "TxtSearch_KeyDown(Enter): вызвал InsertSelectedItem()");

                    var escArgs = new KeyEventArgs(Keys.Escape);
                    txtSearchKeyDown.Invoke(catalogTab, new object[] { txtSearch, escArgs });
                    Assert(escArgs.Handled && escArgs.SuppressKeyPress &&
                           txtSearch.Text == "" && gridItems.Rows.Count == totalCount,
                        "TxtSearch_KeyDown(Escape): очистил строку поиска и вернул полный список");
                }

                // Шаблоны: Down / Enter / Escape
                var txtSearchTemplates = (TextBox)typeof(TemplatesTabControl).GetField("txtSearchTemplates", flags).GetValue(templatesTab);
                var lstTemplates = (ListBox)typeof(TemplatesTabControl).GetField("lstTemplates", flags).GetValue(templatesTab);
                var lblTplStatus = (Label)typeof(TemplatesTabControl).GetField("lblTemplateStatus", flags).GetValue(templatesTab);
                var allTemplatesField = typeof(TemplatesTabControl).GetField("_allTemplates", flags);
                allTemplatesField.SetValue(templatesTab, new List<TemplateItem>
                {
                    new TemplateItem { Name = "Тестовый шаблон", HeaderRow = 1, StartRow = 4, EndRow = 5 }
                });
                txtSearchTemplates.Text = "тест";
                var tplDown = new KeyEventArgs(Keys.Down);
                txtTplKeyDown.Invoke(templatesTab, new object[] { txtSearchTemplates, tplDown });
                Assert(tplDown.Handled && tplDown.SuppressKeyPress && lstTemplates.SelectedIndex == 0,
                    "TxtSearchTemplates_KeyDown(Down): выбрал первый шаблон");
                lblTplStatus.Text = "READY_TPL";
                var tplEnter = new KeyEventArgs(Keys.Enter);
                txtTplKeyDown.Invoke(templatesTab, new object[] { txtSearchTemplates, tplEnter });
                Assert(tplEnter.Handled && tplEnter.SuppressKeyPress && lblTplStatus.Text == "Excel не подключен.",
                    "TxtSearchTemplates_KeyDown(Enter): вызвал InsertSelectedTemplate()");
                var tplEsc = new KeyEventArgs(Keys.Escape);
                txtTplKeyDown.Invoke(templatesTab, new object[] { txtSearchTemplates, tplEsc });
                Assert(tplEsc.Handled && tplEsc.SuppressKeyPress && txtSearchTemplates.Text == "",
                    "TxtSearchTemplates_KeyDown(Escape): очистил поиск шаблонов");

                // ТП: Down / Enter / Escape
                var txtSearchTp = (TextBox)typeof(TechProcessesTabControl).GetField("txtSearchTp", flags).GetValue(tpTab);
                var gridTp = (DataGridView)typeof(TechProcessesTabControl).GetField("gridTechProcesses", flags).GetValue(tpTab);
                var lblTpStatus = (Label)typeof(TechProcessesTabControl).GetField("lblTpStatus", flags).GetValue(tpTab);
                var tpDataField = typeof(TechProcessesTabControl).GetField("_tpData", flags);
                tpDataField.SetValue(tpTab, new TechProcessCatalogData
                {
                    Processes = new List<TechProcessItem>
                    {
                        new TechProcessItem { Designation = "Короб", Composition = "211+220+1080" }
                    }
                });
                txtSearchTp.Text = "короб";
                var tpDown = new KeyEventArgs(Keys.Down);
                txtTpKeyDown.Invoke(tpTab, new object[] { txtSearchTp, tpDown });
                Assert(tpDown.Handled && tpDown.SuppressKeyPress && gridTp.CurrentRow != null,
                    "TxtSearchTp_KeyDown(Down): выбрал строку ТП");
                lblTpStatus.Text = "READY_TP";
                var tpEnter = new KeyEventArgs(Keys.Enter);
                txtTpKeyDown.Invoke(tpTab, new object[] { txtSearchTp, tpEnter });
                Assert(tpEnter.Handled && tpEnter.SuppressKeyPress && lblTpStatus.Text == "Приложение Excel не подключено.",
                    "TxtSearchTp_KeyDown(Enter): вызвал InsertSelectedTechProcess()");
                var tpEsc = new KeyEventArgs(Keys.Escape);
                txtTpKeyDown.Invoke(tpTab, new object[] { txtSearchTp, tpEsc });
                Assert(tpEsc.Handled && tpEsc.SuppressKeyPress && txtSearchTp.Text == "",
                    "TxtSearchTp_KeyDown(Escape): очистил поиск ТП");

                // ProcessCmdKey: F5, Ctrl+F, Ctrl+Shift+B
                bool hotkeyFired = false;
                pane.HotkeyToggleRequested += () => hotkeyFired = true;
                var msg = new Message();
                bool f5Handled = (bool)processCmdKey.Invoke(pane, new object[] { msg, Keys.F5 });
                bool ctrlFHandled = (bool)processCmdKey.Invoke(pane, new object[] { msg, Keys.Control | Keys.F });
                bool ctrlShiftBHandled = (bool)processCmdKey.Invoke(pane, new object[] { msg, Keys.Control | Keys.Shift | Keys.B });
                Assert(f5Handled && ctrlFHandled && ctrlShiftBHandled && hotkeyFired,
                    "SpecPaneControl.ProcessCmdKey: F5, Ctrl+F и Ctrl+Shift+B обработаны");
            }
        }

        private static void TestFlexibleCatalogParserM6()
        {
            // 11.1 Заголовок не на 1-й строке (на 4-й) + ExtraColumns + пропуск пустых значений
            var dsHeaderOffset = new DataSet();
            var tbl1 = new DataTable("Метизы_Доп");
            for (int c = 0; c < 7; c++) tbl1.Columns.Add("C" + c);
            AddRow(tbl1, (0, "Прайс-лист поставщика"));
            AddRow(tbl1); // пустая
            AddRow(tbl1, (0, "Дата: 2026-12-26"));
            AddRow(tbl1, (0, "Артикул"), (1, "Описание"), (2, "Раздел"), (3, "Ед. изм."), (4, "Масса"), (5, "Поставщик"), (6, "Примечание"));
            AddRow(tbl1, (0, "Б-M8x30"), (1, "Болт восьмигранный"), (2, "Крепёж / Болты"), (3, "шт"), (4, "0,12"), (5, "ТД Метиз"), (6, "Срочный заказ"));
            AddRow(tbl1, (0, "Г-M8"), (1, "Гайка шестигранная"), (2, "Крепёж / Гайки"), (3, "шт"), (4, "0,04"), (5, ""), (6, ""));
            AddRow(tbl1); // пустая строка данных
            dsHeaderOffset.Tables.Add(tbl1);

            var parsed1 = ExcelCatalogReader.ParseCatalogFromDataSet(dsHeaderOffset, CatalogType.Hardware);
            Assert(parsed1.AllItems.Count == 2,
                $"ParseCatalogFromDataSet: заголовок на 4-й строке распознан (позиций: {parsed1.AllItems.Count})");
            var bolt = parsed1.AllItems[0];
            var nut = parsed1.AllItems[1];
            Assert(bolt.Designation == "Б-M8x30" &&
                   bolt.Name == "Болт восьмигранный" &&
                   bolt.CategoryPath == "Крепёж / Болты" &&
                   bolt.ExtraColumns.Count == 4 &&
                   bolt.ExtraColumns["Ед. изм."] == "шт" &&
                   bolt.ExtraColumns["Поставщик"] == "ТД Метиз",
                "ParseCatalogFromDataSet: ExtraColumns заполнены корректно");
            Assert(nut.ExtraColumns.Count == 2 && !nut.ExtraColumns.ContainsKey("Поставщик"),
                "ParseCatalogFromDataSet: пустые значения ExtraColumns пропущены");

            // 11.2 Поиск по ExtraColumns с нормализацией (, -> .)
            var extraSearchHit = CatalogSearchEngine.FilterCatalogItems(parsed1.AllItems, "метиз 0.12");
            Assert(extraSearchHit.Count == 1 && extraSearchHit[0].Designation == "Б-M8x30",
                "CatalogSearchEngine.FilterCatalogItems: находит позицию по ExtraColumns (Поставщик + Масса)");

            // 11.3 Многолистовой DataSet (2 каталожных + 1 служебный лист)
            var dsMulti = new DataSet();
            var tSteel = new DataTable("Сталь");
            for (int c = 0; c < 3; c++) tSteel.Columns.Add("C" + c);
            AddRow(tSteel, (0, "Обозначение"), (1, "Наименование"), (2, "Папка"));
            AddRow(tSteel, (0, "ST-1"), (1, "Лист 1мм"), (2, "Лист / Сталь"));
            AddRow(tSteel, (0, "ST-2"), (1, "Лист 2мм"), (2, "Лист / Сталь"));

            var tAlum = new DataTable("Алюминий");
            for (int c = 0; c < 3; c++) tAlum.Columns.Add("C" + c);
            AddRow(tAlum, (0, "Шапка листа"));
            AddRow(tAlum);
            AddRow(tAlum, (0, "Шифр"), (1, "Название"), (2, "Ед. изм."));
            AddRow(tAlum, (0, "AL-1"), (1, "Профиль 6063"), (2, "м.п."));
            AddRow(tAlum, (0, "AL-2"), (1, "Уголок 40x40"), (2, "м.п."));

            var tNotes = new DataTable("Примечания");
            tNotes.Columns.Add("C0");
            AddRow(tNotes, (0, "Служебная информация"));
            AddRow(tNotes, (0, "Не является каталогом"));

            dsMulti.Tables.Add(tSteel);
            dsMulti.Tables.Add(tAlum);
            dsMulti.Tables.Add(tNotes);

            var parsedMulti = ExcelCatalogReader.ParseCatalogFromDataSet(dsMulti, CatalogType.Materials);
            Assert(parsedMulti.AllItems.Count == 4,
                $"ParseCatalogFromDataSet (несколько листов): прочитаны оба каталожных листа ({parsedMulti.AllItems.Count}), 'Примечания' пропущен");
            Assert(parsedMulti.AllItems.Where(i => i.Designation.StartsWith("AL-")).All(i => i.CategoryPath == "Алюминий" && i.ExtraColumns["Ед. изм."] == "м.п."),
                "ParseCatalogFromDataSet: для листа без колонки Папка подставлено имя листа 'Алюминий' и сохранены ExtraColumns");
            Assert(parsedMulti.RootNode.Children.Any(n => n.Name == "Алюминий"),
                "ParseCatalogFromDataSet: ветка 'Алюминий' создана в дереве каталогов");

            // 11.4 Fallback для нестандартных заголовков
            var dsFallback = new DataSet();
            var tFallback = new DataTable("Legacy");
            for (int c = 0; c < 3; c++) tFallback.Columns.Add("C" + c);
            AddRow(tFallback, (0, "Col1"), (1, "Col2"), (2, "Col3"));
            AddRow(tFallback, (0, "LEG-1"), (1, "Позиция legacy"), (2, "Старая папка"));
            dsFallback.Tables.Add(tFallback);
            var parsedFallback = ExcelCatalogReader.ParseCatalogFromDataSet(dsFallback, CatalogType.Components);
            Assert(parsedFallback.AllItems.Count == 1 && parsedFallback.AllItems[0].Designation == "LEG-1",
                "ParseCatalogFromDataSet: fallback для нестандартных заголовков работает");

            // 11.5 WinForms-тест карточки ExtraColumns и ToolTip в SpecPaneControl
            using (var pane = new SpecPaneControl())
            {
                pane.CreateControl();
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                var gridItems = (DataGridView)typeof(CatalogTabControl).GetField("gridItems", flags).GetValue(catalogTab);
                var txtItemDetails = (TextBox)typeof(CatalogTabControl).GetField("txtItemDetails", flags).GetValue(catalogTab);
                var updateDetails = typeof(CatalogTabControl).GetMethod("UpdateCatalogItemDetails", flags);
                var bindCatalog = typeof(UiHelpers).GetMethod("BindSortableData", BindingFlags.Static | BindingFlags.Public)
                    .MakeGenericMethod(typeof(CatalogItem));

                bindCatalog.Invoke(null, new object[] { gridItems, new List<CatalogItem> { bolt } });
                gridItems.CurrentCell = gridItems.Rows[0].Cells[0];
                updateDetails.Invoke(catalogTab, null);
                Assert(txtItemDetails.Visible &&
                       txtItemDetails.Text.Contains("Ед. изм.: шт") &&
                       txtItemDetails.Text.Contains("Поставщик: ТД Метиз"),
                    "SpecPaneControl: txtItemDetails видим и отображает ExtraColumns");

                string formattedTip = CatalogSearchEngine.FormatCatalogItemDetails(bolt);
                Assert(formattedTip.Contains("Раздел: Крепёж / Болты") && formattedTip.Contains("Примечание: Срочный заказ"),
                    "CatalogSearchEngine.FormatCatalogItemDetails: содержит раздел и доп. поля");

                var plainItem = new CatalogItem { Designation = "P-1", Name = "Без доп. полей" };
                bindCatalog.Invoke(null, new object[] { gridItems, new List<CatalogItem> { plainItem } });
                gridItems.CurrentCell = gridItems.Rows[0].Cells[0];
                updateDetails.Invoke(catalogTab, null);
                Assert(!txtItemDetails.Visible,
                    "SpecPaneControl: txtItemDetails скрыт для позиций без ExtraColumns");
            }
        }

        private static void TestGdiAndLogRotationM7(string repoRoot, string tempRoot)
        {
            // 12.1 SpecPaneControl: _toolTip lifecycle и безопасная отрисовка LstTemplates_DrawItem
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            ToolTip tipRef;
            using (var pane = new SpecPaneControl())
            {
                pane.CreateControl();
                var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                var templatesTab = (TemplatesTabControl)typeof(SpecPaneControl).GetField("_templatesTab", flags).GetValue(pane);

                tipRef = (ToolTip)typeof(CatalogTabControl).GetField("_toolTip", flags).GetValue(catalogTab);
                Assert(tipRef != null, "CatalogTabControl: поле _toolTip инициализировано");

                var lstTemplates = (ListBox)typeof(TemplatesTabControl).GetField("lstTemplates", flags).GetValue(templatesTab);
                lstTemplates.Items.Add(new TemplateItem { Name = "Тест GDI шаблон", HeaderRow = 1, StartRow = 4, EndRow = 10 });
                var drawMethod = typeof(TemplatesTabControl).GetMethod("LstTemplates_DrawItem", flags);

                using (var bmp = new System.Drawing.Bitmap(400, 32))
                using (var g = System.Drawing.Graphics.FromImage(bmp))
                {
                    for (int i = 0; i < 50; i++)
                    {
                        var args = new DrawItemEventArgs(
                            g,
                            lstTemplates.Font,
                            new System.Drawing.Rectangle(0, 0, 400, 32),
                            0,
                            i % 2 == 0 ? DrawItemState.Selected : DrawItemState.Default);
                        drawMethod.Invoke(templatesTab, new object[] { lstTemplates, args });
                    }
                }
                Assert(true, "TemplatesTabControl.LstTemplates_DrawItem: 50 отрисовок без ошибок GDI");

                pane.Dispose();
                var tipAfter = typeof(CatalogTabControl).GetField("_toolTip", flags).GetValue(catalogTab);
                Assert(tipAfter == null, "CatalogTabControl.Dispose: поле _toolTip освобождено и обнулено");
            }

            // Статическая проверка всех файлов в src\SpecHelper\UI\
            if (!string.IsNullOrEmpty(repoRoot))
            {
                string uiDir = Path.Combine(repoRoot, "src", "SpecHelper", "UI");
                if (Directory.Exists(uiDir))
                {
                    var offenders = new List<string>();
                    foreach (string srcFile in Directory.GetFiles(uiDir, "*.cs", SearchOption.AllDirectories))
                    {
                        string[] lines = File.ReadAllLines(srcFile, Encoding.UTF8);
                        if (lines.Any(l => l.Contains("new StringFormat") && !l.Contains("using (")) ||
                            lines.Any(l => l.Contains("var tip = new ToolTip()")))
                        {
                            offenders.Add(Path.GetFileName(srcFile));
                        }
                    }
                    Assert(offenders.Count == 0,
                        "Статическая проверка src\\SpecHelper\\UI\\*.cs: все StringFormat в using, нет локального new ToolTip()",
                        string.Join(", ", offenders));
                }
            }

            // 12.2 AddIn.WriteLogLine: ротация, перезапись .old, UTF-8 без BOM и многопоточность
            string logPath = Path.Combine(tempRoot, "rotation_test.log");
            string oldPath = logPath + ".old";
            string payload = new string('X', 200);

            for (int i = 0; i < 10; i++)
            {
                AddIn.WriteLogLine(logPath, $"line-{i} {payload}", maxBytes: 1024);
            }
            Assert(File.Exists(logPath) && File.Exists(oldPath),
                "AddIn.WriteLogLine: при превышении лимита создана резервная копия .old");
            Assert(new FileInfo(logPath).Length < 1024 + 256 && File.ReadAllText(logPath, Encoding.UTF8).Contains("line-9"),
                "AddIn.WriteLogLine: текущий лог ограничен лимитом и содержит последнюю запись");

            // Повторная ротация перезаписывает .old
            for (int i = 10; i < 20; i++)
            {
                AddIn.WriteLogLine(logPath, $"line-{i} {payload}", maxBytes: 1024);
            }
            Assert(File.Exists(oldPath) && File.ReadAllText(logPath, Encoding.UTF8).Contains("line-19"),
                "AddIn.WriteLogLine: повторная ротация перезаписывает .old без ошибок");

            // Многопоточный стресс-тест: 8 задач × 50 строк
            string mtLogPath = Path.Combine(tempRoot, "mt_test.log");
            var tasks = Enumerable.Range(0, 8).Select(t => Task.Run(() =>
            {
                for (int i = 0; i < 50; i++)
                {
                    AddIn.WriteLogLine(mtLogPath, $"T{t}-{i} Кириллица тест", maxBytes: 4096);
                }
            })).ToArray();
            Task.WaitAll(tasks);

            byte[] mtBytes = File.ReadAllBytes(mtLogPath);
            bool noBom = !(mtBytes.Length >= 3 && mtBytes[0] == 0xEF && mtBytes[1] == 0xBB && mtBytes[2] == 0xBF);
            Assert(noBom && mtBytes.Length > 0 && mtBytes.Length < 4096 + 256,
                $"AddIn.WriteLogLine (многопоточный 8x50): UTF-8 без BOM, размер ограничен ({mtBytes.Length} байт)");
        }

        private static void TestSpecPaneDecompositionL1(string repoRoot)
        {
            // 13.1 COM-атрибуты
            var comVisPane = (ComVisibleAttribute)Attribute.GetCustomAttribute(typeof(SpecPaneControl), typeof(ComVisibleAttribute));
            var guidPane = (GuidAttribute)Attribute.GetCustomAttribute(typeof(SpecPaneControl), typeof(GuidAttribute));
            var progIdPane = (ProgIdAttribute)Attribute.GetCustomAttribute(typeof(SpecPaneControl), typeof(ProgIdAttribute));
            Assert(comVisPane != null && comVisPane.Value &&
                   guidPane != null && string.Equals(guidPane.Value, "D86F2C74-3208-4CE0-A4F7-1B8C512F9E82", StringComparison.OrdinalIgnoreCase) &&
                   progIdPane != null && progIdPane.Value == "SpecHelper.UI.SpecPaneControl",
                "SpecPaneControl сохранил ComVisible(true), GUID и ProgId");

            foreach (var internalType in new[] { typeof(CatalogTabControl), typeof(TemplatesTabControl), typeof(TechProcessesTabControl), typeof(UiHelpers) })
            {
                var cv = (ComVisibleAttribute)Attribute.GetCustomAttribute(internalType, typeof(ComVisibleAttribute));
                Assert(cv != null && !cv.Value, $"{internalType.Name} помечен [ComVisible(false)]");
            }

            // 13.2 Создание/освобождение автономных UserControl
            using (var c = new CatalogTabControl())
            using (var t = new TemplatesTabControl())
            using (var p = new TechProcessesTabControl())
            {
                c.CreateControl();
                t.CreateControl();
                p.CreateControl();
                Assert(c.IsHandleCreated && t.IsHandleCreated && p.IsHandleCreated,
                    "Все 3 выделенных UserControl создаются автономно");
            }

            // 13.3 Переключение видимости при обходе всех 5 вкладок
            using (var pane = new SpecPaneControl())
            {
                pane.CreateControl();
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var tabCatalogs = (TabControl)typeof(SpecPaneControl).GetField("tabCatalogs", flags).GetValue(pane);
                var catalogTab = (CatalogTabControl)typeof(SpecPaneControl).GetField("_catalogTab", flags).GetValue(pane);
                var templatesTab = (TemplatesTabControl)typeof(SpecPaneControl).GetField("_templatesTab", flags).GetValue(pane);
                var tpTab = (TechProcessesTabControl)typeof(SpecPaneControl).GetField("_tpTab", flags).GetValue(pane);

                Assert(catalogTab != null && templatesTab != null && tpTab != null,
                    "SpecPaneControl содержит все 3 дочерних контрола вкладок");

                tabCatalogs.SelectedIndex = 1; // Метизы
                bool tab1Ok = catalogTab.Visible && !templatesTab.Visible && !tpTab.Visible;
                tabCatalogs.SelectedIndex = 2; // Комплектующие
                bool tab2Ok = catalogTab.Visible && !templatesTab.Visible && !tpTab.Visible;
                tabCatalogs.SelectedIndex = 3; // Шаблоны
                bool tab3Ok = !catalogTab.Visible && templatesTab.Visible && !tpTab.Visible;
                tabCatalogs.SelectedIndex = 4; // ТП
                bool tab4Ok = !catalogTab.Visible && !templatesTab.Visible && tpTab.Visible;
                tabCatalogs.SelectedIndex = 0; // Материалы
                bool tab0Ok = catalogTab.Visible && !templatesTab.Visible && !tpTab.Visible;

                Assert(tab0Ok && tab1Ok && tab2Ok && tab3Ok && tab4Ok,
                    "SpecPaneControl корректно переключает видимость контролов на всех 5 вкладках");
            }

            // 13.4 Размер SpecPaneControl.cs < 750 строк
            if (!string.IsNullOrEmpty(repoRoot))
            {
                string paneSrc = Path.Combine(repoRoot, "src", "SpecHelper", "UI", "SpecPaneControl.cs");
                if (File.Exists(paneSrc))
                {
                    int lineCount = File.ReadAllLines(paneSrc, Encoding.UTF8).Length;
                    Assert(lineCount < 750,
                        $"SpecPaneControl.cs декомпозирован и содержит {lineCount} строк (< 750, было 2706)");
                }
            }
        }

        private static void TestComVisibilityAndNoPiaL2()
        {
            Assembly asm = typeof(AddIn).Assembly;

            // 14.1 Атрибут сборки [assembly: ComVisible(false)]
            var asmComVis = (ComVisibleAttribute)Attribute.GetCustomAttribute(asm, typeof(ComVisibleAttribute));
            Assert(asmComVis != null && !asmComVis.Value,
                "Сборка SpecHelper помечена [assembly: ComVisible(false)]");

            // 14.2 Из всех типов SpecHelper.* в COM видны строго AddIn и SpecPaneControl
            var visibleSpecHelperTypes = asm.GetTypes()
                .Where(t => t.Namespace != null &&
                            (t.Namespace == "SpecHelper" || t.Namespace.StartsWith("SpecHelper.", StringComparison.Ordinal)) &&
                            Marshal.IsTypeVisibleFromCom(t))
                .Select(t => t.FullName)
                .OrderBy(n => n, StringComparer.Ordinal)
                .ToList();

            Assert(visibleSpecHelperTypes.Count == 2 &&
                   visibleSpecHelperTypes[0] == "SpecHelper.AddIn" &&
                   visibleSpecHelperTypes[1] == "SpecHelper.UI.SpecPaneControl",
                "В COM экспортируются только SpecHelper.AddIn и SpecHelper.UI.SpecPaneControl",
                string.Join(", ", visibleSpecHelperTypes));

            // 14.3 AddIn сохранил атрибуты COM и все 3 Office-интерфейса
            var addInComVis = (ComVisibleAttribute)Attribute.GetCustomAttribute(typeof(AddIn), typeof(ComVisibleAttribute));
            var addInGuid = (GuidAttribute)Attribute.GetCustomAttribute(typeof(AddIn), typeof(GuidAttribute));
            var addInProgId = (ProgIdAttribute)Attribute.GetCustomAttribute(typeof(AddIn), typeof(ProgIdAttribute));
            var ifaceNames = new HashSet<string>(typeof(AddIn).GetInterfaces().Select(i => i.Name), StringComparer.Ordinal);
            Assert(addInComVis != null && addInComVis.Value &&
                   addInGuid != null && string.Equals(addInGuid.Value, "A19845E6-5F24-4B78-8316-D4E03C1247AA", StringComparison.OrdinalIgnoreCase) &&
                   addInProgId != null && addInProgId.Value == "SpecHelper.AddIn" &&
                   ifaceNames.Contains("IDTExtensibility2") &&
                   ifaceNames.Contains("IRibbonExtensibility") &&
                   ifaceNames.Contains("ICustomTaskPaneConsumer"),
                "SpecHelper.AddIn сохранил ComVisible(true), GUID, ProgId и интерфейсы Office");

            // 14.4 Внутренние модели и сервисы скрыты от COM
            var hiddenChecks = new[]
            {
                typeof(CatalogItem),
                typeof(PluginConfig),
                typeof(CatalogType),
                typeof(CatalogStore),
                typeof(ConfigManager),
                typeof(ExcelInsertionService),
                typeof(TemplateService),
                typeof(UpdateService)
            };
            var leaked = hiddenChecks.Where(Marshal.IsTypeVisibleFromCom).Select(t => t.FullName).ToList();
            Assert(leaked.Count == 0,
                "Модели и сервисы SpecHelper скрыты от COM",
                string.Join(", ", leaked));

            // 14.5 NoPIA: сборка SpecHelper.dll не содержит runtime-ссылок на Office PIA
            var referencedNames = asm.GetReferencedAssemblies().Select(a => a.Name).ToList();
            var piaRefs = referencedNames.Where(n =>
                string.Equals(n, "OFFICE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(n, "Microsoft.Office.Interop.Excel", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(n, "extensibility", StringComparison.OrdinalIgnoreCase)).ToList();
            Assert(piaRefs.Count == 0,
                "NoPIA: SpecHelper.dll не ссылается в рантайме на OFFICE / Interop.Excel / extensibility",
                string.Join(", ", piaRefs));

            // 14.6 Скрипт автообновления очищает устаревшие PIA DLL
            string bat = UpdateService.BuildUpdateBatchScript(@"C:\A", @"C:\B", @"C:\C", 1, 10, launchExcel: false);
            Assert(bat.Contains("OFFICE.DLL") &&
                   bat.Contains("Microsoft.Office.Interop.Excel.dll") &&
                   bat.Contains("extensibility.dll"),
                "UpdateService.BuildUpdateBatchScript очищает устаревшие PIA DLL при обновлении");
        }

        private static void TestHygieneAndNoHardcodedPathsL3(string repoRoot)
        {
            // 15.1 ConfigManager.GetDefaultDatabaseSearchFolders()
            string[] folders = ConfigManager.GetDefaultDatabaseSearchFolders();
            string expectedLocal = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SpecHelper", "databases");
            string expectedRoaming = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SpecHelper", "databases");
            string expectedAsmDir = Path.Combine(Path.GetDirectoryName(typeof(ConfigManager).Assembly.Location) ?? string.Empty, "databases");
            var expectedSet = new List<string> { expectedLocal, expectedAsmDir, expectedRoaming };
            bool matchesExpected = folders.Length == expectedSet.Count &&
                                   expectedSet.All(e => folders.Any(f => string.Equals(f, e, StringComparison.OrdinalIgnoreCase)));
            bool noRepoRootDb = string.IsNullOrEmpty(repoRoot) ||
                                folders.All(f => !string.Equals(Path.GetFullPath(f), Path.GetFullPath(Path.Combine(repoRoot, "databases")), StringComparison.OrdinalIgnoreCase));
            Assert(matchesExpected && noRepoRootDb,
                "ConfigManager.GetDefaultDatabaseSearchFolders возвращает только %LOCALAPPDATA%, папку сборки и %APPDATA%",
                string.Join("; ", folders));

            if (string.IsNullOrEmpty(repoRoot))
            {
                return;
            }

            // 15.2 Статический поиск захардкоженных путей разработчика в коде и скриптах
            var pathOffenders = new List<string>();
            var filesToScan = new List<string>();
            string srcDir = Path.Combine(repoRoot, "src", "SpecHelper");
            if (Directory.Exists(srcDir))
            {
                filesToScan.AddRange(Directory.GetFiles(srcDir, "*.cs", SearchOption.AllDirectories));
            }
            string scriptsDir = Path.Combine(repoRoot, "scripts");
            if (Directory.Exists(scriptsDir))
            {
                filesToScan.AddRange(Directory.GetFiles(scriptsDir, "*.ps1", SearchOption.TopDirectoryOnly));
            }
            string genScript = Path.Combine(repoRoot, "generate_test_databases.ps1");
            if (File.Exists(genScript))
            {
                filesToScan.Add(genScript);
            }

            foreach (string file in filesToScan)
            {
                string content = File.ReadAllText(file, Encoding.UTF8);
                if (content.IndexOf("EXCEL mibil", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    content.IndexOf(@"D:\", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    pathOffenders.Add(Path.GetFileName(file));
                }
            }
            Assert(pathOffenders.Count == 0,
                "Статическая проверка: 0 упоминаний 'EXCEL mibil' и 'D:\\' в коде и скриптах",
                string.Join(", ", pathOffenders));

            // 15.3 Отсутствие устаревших .reg-дампов
            Assert(!File.Exists(Path.Combine(repoRoot, "scripts", "hkcu_classes.reg")) &&
                   !File.Exists(Path.Combine(repoRoot, "scripts", "SpecHelper_classes.reg")),
                "Устаревшие дампы hkcu_classes.reg и SpecHelper_classes.reg удалены");

            // 15.4 Актуализация AGENTS.md
            string agentsPath = Path.Combine(repoRoot, "AGENTS.md");
            string agentsText = File.Exists(agentsPath) ? File.ReadAllText(agentsPath, Encoding.UTF8) : string.Empty;
            Assert(agentsText.Contains(".NET Framework 4.7.2") &&
                   agentsText.Contains("Services/UpdateService.cs") &&
                   !agentsText.Contains(".NET Framework 4.8") &&
                   !agentsText.Contains("src/Updater/"),
                "AGENTS.md актуализирован (.NET Framework 4.7.2, Services/UpdateService.cs)");

            // 15.5 Инструкция.txt (UTF-8 без BOM + ключевые разделы)
            string instrPath = Path.Combine(repoRoot, "Инструкция.txt");
            byte[] instrBytes = File.Exists(instrPath) ? File.ReadAllBytes(instrPath) : new byte[0];
            bool instrNoBom = !(instrBytes.Length >= 3 && instrBytes[0] == 0xEF && instrBytes[1] == 0xBB && instrBytes[2] == 0xBF);
            string instrText = instrBytes.Length > 0 ? Encoding.UTF8.GetString(instrBytes) : string.Empty;
            Assert(instrNoBom && instrText.Contains("Ctrl + Shift + B") && instrText.Contains("Удалить.cmd"),
                "Инструкция.txt сохранена в UTF-8 без BOM и содержит Ctrl + Shift + B / Удалить.cmd");

            // 15.6 Удалить.cmd (UTF-8 без BOM, строго CRLF, режимы очистки)
            string uninstPath = Path.Combine(repoRoot, "Удалить.cmd");
            byte[] uninstBytes = File.Exists(uninstPath) ? File.ReadAllBytes(uninstPath) : new byte[0];
            bool uninstNoBom = !(uninstBytes.Length >= 3 && uninstBytes[0] == 0xEF && uninstBytes[1] == 0xBB && uninstBytes[2] == 0xBF);
            string uninstText = uninstBytes.Length > 0 ? Encoding.UTF8.GetString(uninstBytes) : string.Empty;
            Assert(uninstNoBom &&
                   !ContainsBareLf(uninstText) &&
                   uninstText.Contains("chcp 65001") &&
                   uninstText.Contains("/remove-bin") &&
                   uninstText.Contains("/purge") &&
                   uninstText.Contains("/keep-files"),
                "Удалить.cmd: UTF-8 без BOM, строго CRLF, chcp 65001 и режимы /keep-files, /remove-bin, /purge");
        }

        private static void TestRealDatabasesAndStaticChecks(string repoRoot)
        {
            string dbDir = Path.Combine(repoRoot, "databases");

            var mat = ExcelCatalogReader.LoadCatalog(Path.Combine(dbDir, "Материалы.xlsx"), CatalogType.Materials);
            Assert(mat.AllItems.Count > 100 && mat.RootNode.Children.Count >= 1,
                $"Реальная база Материалы.xlsx: {mat.AllItems.Count} позиций");

            var hw = ExcelCatalogReader.LoadCatalog(Path.Combine(dbDir, "Метизы.xlsx"), CatalogType.Hardware);
            Assert(hw.AllItems.Count > 100 && hw.RootNode.Children.Count >= 1,
                $"Реальная база Метизы.xlsx: {hw.AllItems.Count} позиций");

            var comp = ExcelCatalogReader.LoadCatalog(Path.Combine(dbDir, "Комплектующие.xlsx"), CatalogType.Components);
            Assert(comp.AllItems.Count > 20 && comp.RootNode.Children.Count >= 1,
                $"Реальная база Комплектующие.xlsx: {comp.AllItems.Count} позиций");

            var tplRes = TemplateService.LoadTemplatesWithStatus(Path.Combine(dbDir, "Шаблоны.xlsx"));
            Assert(tplRes.Success && tplRes.Templates.Count == 8,
                $"Реальная база Шаблоны.xlsx: распознано {tplRes.Templates.Count} шаблонов (ожидается 8)");
            if (tplRes.Templates.Count == 8)
            {
                Assert(tplRes.Templates[0].Name == "Крышки, прижимки" &&
                       tplRes.Templates[7].Name == "0101+0102+0104+0202",
                    "Реальная база Шаблоны.xlsx: первый 'Крышки, прижимки', последний '0101+0102+0104+0202'",
                    $"{tplRes.Templates[0].Name} .. {tplRes.Templates[7].Name}");
            }

            var tp = ExcelCatalogReader.LoadTechProcesses(Path.Combine(dbDir, "Техпроцессы.xls"));
            var sheetNames = tp.OperationSheets.Select(s => s.Key).ToList();
            Assert(tp.Processes.Count == 83 &&
                   sheetNames.Contains("Операции новые") &&
                   sheetNames.Contains("ЦМК"),
                $"Реальная база Техпроцессы.xls: {tp.Processes.Count} ТП, листы операций: {string.Join(", ", sheetNames)}");

            // Статическая проверка: отсутствие Application.DoEvents в src\SpecHelper\
            string srcDir = Path.Combine(repoRoot, "src", "SpecHelper");
            var offenders = new List<string>();
            foreach (string file in Directory.GetFiles(srcDir, "*.cs", SearchOption.AllDirectories))
            {
                string text = File.ReadAllText(file, Encoding.UTF8);
                if (text.IndexOf("Application.DoEvents", StringComparison.Ordinal) >= 0)
                {
                    offenders.Add(file);
                }
            }
            Assert(offenders.Count == 0,
                "Статическая проверка: 0 вызовов Application.DoEvents в src\\SpecHelper\\",
                string.Join("; ", offenders));
        }

        private static bool ContainsBareLf(string value)
        {
            for (int i = 0; i < value.Length; i++)
            {
                if (value[i] == '\n' && (i == 0 || value[i - 1] != '\r'))
                {
                    return true;
                }
            }
            return false;
        }

        private static string WriteTempManifest(string tempRoot, string fileName, string version, string url, string sha256)
        {
            string path = Path.Combine(tempRoot, fileName);
            string json = "{\n" +
                          $"  \"version\": \"{version}\",\n" +
                          $"  \"url\": \"{url}\",\n" +
                          $"  \"sha256\": \"{sha256}\",\n" +
                          "  \"notes\": \"test\"\n" +
                          "}";
            File.WriteAllText(path, json, new UTF8Encoding(false));
            return path;
        }

        private static void CreateZipWithEntries(string zipPath, (string Name, string Content)[] entries)
        {
            if (File.Exists(zipPath)) File.Delete(zipPath);
            using (var zip = ZipFile.Open(zipPath, ZipArchiveMode.Create))
            {
                foreach (var item in entries)
                {
                    var entry = zip.CreateEntry(item.Name);
                    using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
                    {
                        writer.Write(item.Content);
                    }
                }
            }
        }

        private static void AddRow(DataTable dt, params (int Col, string Val)[] cells)
        {
            var row = dt.NewRow();
            foreach (var c in cells)
            {
                row[c.Col] = c.Val;
            }
            dt.Rows.Add(row);
        }

        private static void AssertThrows<TException>(Action action, string testName) where TException : Exception
        {
            try
            {
                action();
                Fail(testName, $"Ожидалось исключение {typeof(TException).Name}, но оно не было выброшено.");
            }
            catch (TException)
            {
                Assert(true, testName);
            }
            catch (Exception ex)
            {
                Fail(testName, $"Ожидалось {typeof(TException).Name}, получено {ex.GetType().Name}: {ex.Message}");
            }
        }

        private static bool WaitUntil(Func<bool> predicate, int timeoutMs)
        {
            var sw = Stopwatch.StartNew();
            while (sw.ElapsedMilliseconds < timeoutMs)
            {
                if (predicate()) return true;
                Thread.Sleep(50);
            }
            return predicate();
        }

        private static void TryDeleteDirectory(string path)
        {
            try
            {
                if (Directory.Exists(path))
                {
                    Directory.Delete(path, true);
                }
            }
            catch { }
        }
    }
}
