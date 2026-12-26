# ROADMAP — SpecHelper

Актуальный список выполненных исправлений, оставшихся задач по стабилизации и идей по развитию надстройки **SpecHelper** (Excel COM Add-in).

> **Текущий статус:** закрыты все **23 из 23** пунктов стабилизации: **6 критических** (`C1`–`C6`), **7 высокой критичности** (`H1`–`H7`), **7 средней критичности** (`M1`–`M7`) и **3 низкой критичности** (`L1`–`L3`). Остались только идеи новых функций (раздел 3).  
> **Версия в `version.json`:** `1.3.0.0` (релиз `v1.3.0`).

---

## 1. Выполненные исправления (`C1`–`C6`, `H1`–`H7`, `M1`–`M7`, `L1`–`L3`)

### 🔴 Критическая (Critical)
- [x] **C1. Безопасное закрытие Excel при автообновлении** (`src/SpecHelper/Services/UpdateService.cs`) — удалён `taskkill /F /IM EXCEL.EXE`, добавлена проверка несохранённых книг (`GetUnsavedWorkbookNames`), ожидание закрытия с таймаутом и безопасной отменой (`[ABORTED]`), проверка `errorlevel` после `xcopy`.
- [x] **C2. Маршалинг COM и UI в главный STA-поток Excel** (`src/SpecHelper/AddIn.cs`, `src/SpecHelper/Services/UpdateService.cs`) — введены `WindowsFormsSynchronizationContext` и `CancellationTokenSource`; загрузка манифеста и архива осталась в `Task.Run`, а `excelApp.Ready`, `MessageBox.Show`, `Workbooks`, `Quit()` перенесены строго на UI-поток Excel.
- [x] **C3. Поддержка кириллических профилей Windows и динамического каталога установки** (`src/SpecHelper/Services/UpdateService.cs`) — `apply_update.bat` записывается в UTF-8 без BOM с `chcp 65001 >nul` и CRLF, без `EnableDelayedExpansion`, `Unblock-File` через `-LiteralPath $env:TARGET_DIR`, безопасное самоудаление через `(goto) 2>nul & rmdir ...`, путь установки вычисляется через `ResolveInstallDirectory()`.
- [x] **C4. Целостность и безопасность автообновления** (`src/SpecHelper/Services/UpdateService.cs`, `src/SpecHelper/SpecHelper.csproj`, `version.json`) — whitelist URL (`https://github.com/pururuall/SpecHelper/releases/download/...`), обязательная проверка `SHA-256`, защита от Zip Slip, белый список расширений (`.dll`, `.pdb`), пропуск `mscorlib.dll`/`System.*.dll`, лимиты размера и числа файлов, требование наличия `SpecHelper.dll`.
- [x] **C5. Воспроизводимая сборка из чистого клона** (`src/SpecHelper/packages.config`, `nuget.config`, `src/SpecHelper/SpecHelper.csproj`) — добавлены `packages.config`, `nuget.config` (`repositoryPath=packages`) и `EnsureNuGetPackageBuildImports` с `BeforeTargets="GetReferenceAssemblyPaths;PrepareForBuild"`.
- [x] **C6. Безопасный установщик и стабильная версия COM** (`Установить.cmd`, `src/SpecHelper/Properties/AssemblyInfo.cs`) — `AssemblyVersion` зафиксирован на `1.0.0.0` (меняется только `AssemblyFileVersion`), `Установить.cmd` проверяет закрытие Excel и коды ошибок `mkdir`/`copy`/`reg add`, снимает Mark-of-the-Web (`Unblock-File`), не перезаписывает существующие пользовательские базы в `databases/`, выравнивает реестр HKCU на `Version=1.0.0.0`.

### 🟠 Высокая (High)
- [x] **H1. Безопасная вставка и честный `Ctrl+Z`** (`src/SpecHelper/Services/ExcelInsertionService.cs`, `src/SpecHelper/Models/PluginConfig.cs`, `src/SpecHelper/UI/SettingsForm.cs`) — гибридная вставка (RFC-4180 TSV с сохранением стиля ячеек + SpreadsheetML `XML Spreadsheet` с `ss:Type="String"` для ведущих нулей, дробей, дат, формульных префиксов, чисел и булевых значений), проверки объединённых ячеек и границ листа, опциональное подтверждение перезаписи (`ConfirmOverwrite`), облегчённый `SnapshotClipboard()`, освобождение COM RCW.
- [x] **H2. Защита вставки шаблонов и отмена** (`src/SpecHelper/Services/TemplateService.cs`, `src/SpecHelper/Services/ExcelInsertionService.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`) — блокировка вставки в непустую 1-ю строку (`Y1`/`Z1`), проверка переполнения строк листа, предупреждение о пустых опорных ячейках `Y1`/`Z1`, сохранение/восстановление буфера обмена, одношаговая отмена `UndoLastTemplateInsert` и кнопка `↩ Отменить вставку`, освобождение COM RCW.
- [x] **H3. Общий `CatalogStore` и жизненный цикл SDI-окон** (`src/SpecHelper/Services/CatalogStore.cs`, `src/SpecHelper/AddIn.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/Services/TemplateService.cs`) — единый кэш и `DatabaseWatcher` на весь процесс Excel, очистка закрытых окон через `IsWindow` и события `WindowActivate`/`WorkbookBeforeClose`, автозакрытие фоновой книги шаблонов при закрытии последней видимой книги, удаление `CloseBackgroundWorkbook()` из `SpecPaneControl.Dispose()`, освобождение COM RCW.
- [x] **H4. Исправления `DatabaseWatcher` и смены путей** (`src/SpecHelper/Services/DatabaseWatcher.cs`, `src/SpecHelper/Services/TemplateService.cs`, `src/SpecHelper/Services/CatalogStore.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`) — устранение устаревшего `filePath` в debounce-таймере, отслеживание всех 5 баз (`Materials`, `Hardware`, `Components`, `Templates`, `TechProcesses`), перехват atomic-save Excel (`*.tmp` → rename), автопереподключение при `Error`, polling для SMB (`30 с`), сверка канонического пути в `GetOrOpenTemplateWorkbook`, изоляция обновления по активной вкладке (`IsCatalogTabActive`).
- [x] **H5. Парсер шаблонов и честная индикация ошибок загрузки** (`src/SpecHelper/Services/TemplateService.cs`, `src/SpecHelper/Services/CatalogStore.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`) — добавлены `TemplateLoadResult`, `ParseTemplatesFromTable`, `LoadTemplatesWithStatus`; пустые шаблоны не теряют следующие; `IsRowEmpty` проверяет только столбцы `A..S`; ошибки чтения/блокировки/отсутствия файла отображаются красным в UI вместо ложного «Базы обновлены».
- [x] **H6. Асинхронная загрузка без `Application.DoEvents()`** (`src/SpecHelper/Services/ExcelCatalogReader.cs`, `src/SpecHelper/Services/TemplateService.cs`, `src/SpecHelper/Services/CatalogStore.cs`, `src/SpecHelper/AddIn.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`) — удалены все 3 вызова `Application.DoEvents()`, добавлены `CancellationToken` (мгновенная отмена ожидания при блокировке файла), `SemaphoreSlim`, счётчики поколений, отложенное обновление `OnHandleCreated` (`_pendingCatalogViewRefresh`). Также исправлены 2 скрытых бага: `tabCatalogs.SelectedTab == null` до создания handle и вызов `ApplyFilter()` при `_isUpdatingUi == true` внутри `RefreshCurrentView()`.
- [x] **H7. Сборка, автотесты и чистота `Установить.cmd`** (`scripts/build.ps1`, `scripts/full_verification.ps1`, `src/SpecHelper.Tests/`, `src/SpecHelper.sln`, `Установить.cmd`, `.gitignore`) — `scripts/build.ps1` собирает оба релизных архива (`SpecHelper_Setup.zip` с `*.xlsx` и `*.xls`, `SpecHelper_Update.zip`) и `checksums.sha256.txt` в `dist/` с самопроверкой через `UpdateService`; добавлен автономный проект юнит-тестов `SpecHelper.Tests` на синтетических фикстурах и реальных базах (включая `Техпроцессы.xls` и 8 шаблонов); `full_verification.ps1` обновлён под актуальную версию, изолированную проверку установщика в кириллическом пути и реальные интеграционные проверки Excel COM; в `Установить.cmd` устранён двойной вывод `.xlsx` баз (замена маски на `*.xls*` + фильтр в `:copy_db`); в `.gitignore` добавлен `dist/` и удалена устаревшая строка `!SpecHelper_РабочийПК/databases/*.xlsx`.

### 🟡 Средняя (Medium)
- [x] **M1. Защита двойного клика по заголовкам и сортировка таблиц** (`src/SpecHelper/Models/SortableBindingList.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/SpecHelper.csproj`, `src/SpecHelper.Tests/Program.cs`) — добавлен `SortableBindingList<T>` с натуральным сравнением строк (произвольная длина чисел без переполнения, `IgnoreCase` для текста, стабильная сортировка), переведены все привязки `gridItems`, `gridOperations`, `gridTechProcesses` на `BindSortableData(...)` с сохранением `SortedColumn`/`SortOrder`, всем колонкам задан `SortMode = Automatic`, в `GridItems_CellDoubleClick` и `GridTechProcesses_CellDoubleClick` добавлена проверка `e.RowIndex < 0 || e.ColumnIndex < 0`, а в `lstTemplates` — `MouseDoubleClick` с проверкой `IndexFromPoint`.
- [x] **M2. Инженерный поиск, нормализация символов и debounce** (`src/SpecHelper/Services/CatalogSearchEngine.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/SpecHelper.csproj`, `src/SpecHelper.Tests/Program.cs`) — выделен `CatalogSearchEngine` с нормализацией `ё/е`, `x/х/×/*`, `,/.`, тире и визуальных омоглифов (`a/c/e/h/k/m/o/p/t`), многотокенным `AND`-поиском по всем полям (включая `CategoryPath`) и фильтрацией шаблонов; унифицированы `ApplyFilter` и `TreeView_AfterSelect` через `ApplyFilterCore`; добавлен debounce `140 мс` (`System.Windows.Forms.Timer`) с мгновенной очисткой.
- [x] **M3. Логика и UX вкладки «ТП»** (`src/SpecHelper/Services/ConfigManager.cs`, `src/SpecHelper/Services/TechProcessSearchEngine.cs`, `src/SpecHelper/Models/PluginConfig.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/SpecHelper.csproj`, `src/SpecHelper.Tests/Program.cs`) — добавлен автопоиск `TechProcessesPath` (`.xls`/`.xlsx`) в `ConfigManager.FillMissingDefaultPaths`; выделен `TechProcessSearchEngine` (комбинированный поиск по отмеченным операциям + тексту с учётом расшифрованных имён операций и `Comment`, ранжирование по числу лишних операций — точные совпадения первыми); добавлена панель расшифровки маршрута `txtTpDetails`, подсказки ячеек (`CellToolTipTextNeeded`), пометка `(без состава операций)` для пустых ТП и переключение чекбокса кликом по строке и клавишей `Space` без двойного переключения. Попутно в `ExcelInsertionService` исправлена гонка буфера обмена (`copy: true` + `VerifyPastedCells`).
- [x] **M4. Сохранение `SplitterDistance`, размеров панели и отложенная запись `config.json`** (`src/SpecHelper/Models/PluginConfig.cs`, `src/SpecHelper/Services/ConfigManager.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/AddIn.cs`, `src/SpecHelper.Tests/Program.cs`) — добавлены раздельные `SplitterDistanceHorizontal`/`Vertical`, `TpSplitterDistanceHorizontal`/`Vertical`, `WindowWidth` (единый дефолт `560`), `WindowHeight` (`360`), `DockPosition` с миграцией старого `SplitterDistance`; устранён сброс разделителя при `SizeChanged`; добавлена защита `_isApplyingLayout` (0 лишних записей при старте), debounce `500 мс` (`_configSaveTimer`) и flush в `Dispose`/`OnBeginShutdown`/перед открытием `SettingsForm`.
- [x] **M5. High-DPI (125%–200%) и клавиатурная навигация** (`src/SpecHelper/UI/SettingsForm.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/AddIn.cs`, `src/SpecHelper.Tests/Program.cs`) — `SettingsForm` перевёрстан на `TableLayoutPanel` с `AutoScaleMode.Dpi` и живыми индикаторами `✓ найден` / `✕ не найден` / `не указан`; в `SpecPaneControl` включён `AutoScaleMode.Dpi`, добавлена клавиатурная навигация `↓` / `Enter` / `Esc` на всех 3 вкладках, `F5`, `Ctrl+F` и `Ctrl+Shift+B`; в `AddIn` установлен потоково-локальный `WH_KEYBOARD` хук для `Ctrl+Shift+B` (показать/фокус в поиск/скрыть).
- [x] **M6. Гибкий парсер каталогов, `ExtraColumns` и несколько листов** (`src/SpecHelper/Services/ExcelCatalogReader.cs`, `src/SpecHelper/Services/CatalogSearchEngine.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper.Tests/Program.cs`) — выделен `ParseCatalogFromDataSet` с автопоиском строки заголовков в первых 10 строках, поддержкой нескольких каталожных листов (с подстановкой имени листа при пустой `Папка` и пропуском служебных листов), fallback для нестандартных заголовков и заполнением `CatalogItem.ExtraColumns`; добавлены поиск по `ExtraColumns`, `FormatCatalogItemDetails`, всплывающие подсказки `CellToolTipTextNeeded` и адаптивная карточка `txtItemDetails` (скрыта, если доп. полей нет).
- [x] **M7. Устранение утечек GDI и ротация `addin_debug.log`** (`src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/AddIn.cs`, `src/SpecHelper.Tests/Program.cs`) — в `LstTemplates_DrawItem` оба `StringFormat` обёрнуты в `using` (с безопасным fallback шрифта), `ToolTip` перенесён в поле `_toolTip` и освобождается в `Dispose()`; в `AddIn` добавлен `WriteLogLine` с `lock (_logLock)`, записью строго в UTF-8 без BOM и ротацией в `.old` при превышении `2 МБ` (с fallback-усечением).

### 🟢 Низкая (Low)
- [x] **L1. Декомпозиция `SpecPaneControl.cs`** (`src/SpecHelper/UI/UiHelpers.cs`, `src/SpecHelper/UI/CatalogTabControl.cs`, `src/SpecHelper/UI/TemplatesTabControl.cs`, `src/SpecHelper/UI/TechProcessesTabControl.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`, `src/SpecHelper/SpecHelper.csproj`, `src/SpecHelper.Tests/Program.cs`) — вынесены общие UI-хелперы (`UiHelpers`) и три автономных `UserControl` (`[ComVisible(false)]`): `CatalogTabControl`, `TemplatesTabControl`, `TechProcessesTabControl`. `SpecPaneControl` сокращён с `2706` до `717` строк и стал тонким COM-координатором с сохранением GUID/ProgId и всей логики `C1`–`M7`.
- [x] **L2. Ограничение COM-видимости и отказ от лишних PIA-библиотек** (`src/SpecHelper/Properties/AssemblyInfo.cs`, `src/SpecHelper/SpecHelper.csproj`, `src/SpecHelper/Services/UpdateService.cs`, `Установить.cmd`, `scripts/build.ps1`, `scripts/full_verification.ps1`, `src/SpecHelper.Tests/Program.cs`) — на уровне сборки выставлено `[assembly: ComVisible(false)]` (в COM экспортируются строго `SpecHelper.AddIn` и `SpecHelper.UI.SpecPaneControl`); благодаря NoPIA (`EmbedInteropTypes=True`) убрано копирование и упаковка ~2,1 МБ неиспользуемых `OFFICE.DLL`, `Microsoft.Office.Interop.Excel.dll` и `extensibility.dll` (теперь в `bin/` и `SpecHelper_Update.zip` строго 4 DLL), а в `Установить.cmd` и `apply_update.bat` добавлена очистка устаревших PIA DLL при обновлении.
- [x] **L3. Удаление захардкоженных путей, старых `.reg` и актуализация документации** (`src/SpecHelper/Services/ConfigManager.cs`, `src/SpecHelper/Services/TemplateService.cs`, `scripts/register_addin.ps1`, `scripts/unregister_addin.ps1`, `scripts/test_catalog_logic.ps1`, `generate_test_databases.ps1`, `Удалить.cmd`, `AGENTS.md`, `Инструкция.txt`, `README.md`, `scripts/full_verification.ps1`, `src/SpecHelper.Tests/Program.cs`) — выделен `ConfigManager.GetDefaultDatabaseSearchFolders()` без `D:\EXCEL mibil\databases`, переведены скрипты на `$PSScriptRoot` (временные `.reg` создаются в `%TEMP%` и удаляются в `finally`), удалены устаревшие `scripts/hkcu_classes.reg` и `scripts/SpecHelper_classes.reg`, модернизирован `Удалить.cmd` (UTF-8 без BOM, CRLF, очистка legacy-ключей и 3 режима работы с локальными файлами: `/keep-files`, `/remove-bin`, `/purge`), актуализированы `AGENTS.md`, `Инструкция.txt` и `README.md`.

---

## 2. Оставшиеся недостатки к исправлению

Все запланированные недостатки (`C1`–`L3`) устранены. Дальнейшее развитие описано ниже в разделе **«Идеи новых функций»**.

---

## 3. Идеи новых функций (Roadmap развития)

### A. Умная вставка под реальную структуру спецификации
1. **Умная привязка к столбцам (Smart Column Mapping):**
   - Автоматически определять столбцы по шапке активного листа (ориентир — `Пример спецификации.xlsx`):
     - **Материалы** → `Материал обозначение` (C) + `Материал наименование` (D) (+ `Материал ЕИ`);
     - **Метизы / Комплектующие** → `Обозначение` (A) + `Наименование` (B) + автозаполнение `Тип связи = комплектующие` (H) и `ЕИ` (J);
     - **ТП** → `Шаблон техпроцесса` (G) текущей строки независимо от активной колонки.
   - Переключатель режима: *«В активную ячейку»* / *«Умная вставка по столбцам»*.
2. **Параметрический предпросмотр шаблонов и создание шаблонов из Excel:**
   - Предпросмотр состава строк шаблона перед вставкой с показом текущих значений `$Y$1`, `$Z$1` и опцией массово проставить цвет `VGB_Color` / RAL.
   - Кнопка *«Создать шаблон из выделенных строк»* — автоматическая запись нового блока с маркером `#` и отступами в `Шаблоны.xlsx`.
3. **Пакетная вставка (Multi-Select / «Корзина»):**
   - Выбор нескольких позиций (например, болт + гайка + 2 шайбы) и вставка пакетом за один клик с указанием количества.

### B. Ускорение ежедневного поиска
4. **Избранное (★) и история недавних позиций:**
   - Сохранение часто используемых позиций и последних вставок в `%APPDATA%\SpecHelper\favorites.json`.
5. **Глобальный поиск по всем базам сразу:**
   - Переключатель «Искать во всех справочниках» (`Материалы` + `Метизы` + `Комплектующие`) с бейджем источника.
6. **Расшифровка маршрута ТП и заявка технологу:**
   - Расшифровка кодов (`211+220+1080` → `Лазерная резка → Гибка → Упаковка`).
   - Переключатель «Точное совпадение набора операций» / «Содержит выбранные».
   - При отсутствии готового ТП — кнопка *«Скопировать заявку на новый ТП»* в буфер обмена.

### C. Контроль качества спецификации (перед выгрузкой в ERP)
7. **Кнопка «Проверить спецификацию» на ленте Excel:**
   - Поиск артикулов и материалов, отсутствующих в актуальных базах.
   - Сверка пар `Обозначение ↔ Наименование` с базой и автообновление (превью diff «Было → Стало»).
   - Проверка пустых обязательных полей (у `детали` нет ТП или материала), отрицательных/нулевых длин (`L <= 0`), ошибок формул (`#REF!`, `#NAME?`, `#VALUE!`, `#N/A`), дубликатов позиций в одном узле.

### D. Командная работа и эксплуатация
8. **Динамические пользовательские справочники и общий профиль отдела (`team_config.json`):**
   - Подключение произвольного числа баз (например, «Стеклопакеты», «Краски RAL», «Упаковка») и автоматический подхват общих сетевых путей из `team_config.json` рядом с базами.
9. **Кнопка «О программе / Проверить обновления / Открыть лог» на ленте:**
   - Ручная проверка обновлений, просмотр текущей версии (`AssemblyFileVersion`) и быстрый доступ к логу для техподдержки.
10. **Поддержка тёмной темы Office и глобальный хоткей (`Ctrl+Shift+B`):**
    - Адаптация палитры панели под светлую/тёмную тему Excel и быстрый вызов панели / фокуса на строку поиска.
11. **CI/CD релизов в GitHub Actions:**
    - По пушу тега `v*.*.*` автоматически собирать Release, прогонять тесты, паковать `SpecHelper_Setup.zip` и `SpecHelper_Update.zip`, вычислять `SHA-256`, обновлять `version.json` и создавать GitHub Release.
