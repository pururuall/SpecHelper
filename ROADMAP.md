# ROADMAP — SpecHelper

Актуальный список выполненных исправлений, оставшихся задач по стабилизации и идей по развитию надстройки **SpecHelper** (Excel COM Add-in).

> **Текущий статус:** закрыты все **6 критических** пунктов (`C1`–`C6`) и **6 из 7** пунктов высокой критичности (`H1`–`H6`). Остались `H7`, `M1`–`M7`, `L1`–`L3` и идеи новых функций.  
> **Версия в `version.json`:** `1.2.1.0` (указывает на опубликованный релиз `v1.2.1`; новый релиз с текущими правками ещё не публиковался).

---

## 1. Выполненные исправления (`C1`–`C6`, `H1`–`H6`)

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

---

## 2. Оставшиеся недостатки к исправлению

### 🟠 Высокая (High)

- [ ] **H7. Устаревшие скрипты сборки, автотестов и мелкая косметика в `Установить.cmd`**
  - **Где:** `scripts/build.ps1`, `scripts/full_verification.ps1`, `Установить.cmd`.
  - **Суть проблемы:**
    - `scripts/build.ps1` копирует только `*.xlsx` (теряет `Техпроцессы.xls`), кладёт `SpecHelper_Update.zip` в корень репозитория и не формирует `SpecHelper_Setup.zip` и `SHA-256`.
    - `scripts/full_verification.ps1` проверяет несуществующую папку `SpecHelper_РабочийПК`, старую версию `1.1.0.0` и 3 старых мебельных демо-шаблона вместо 8 реальных фасадных шаблонов; вкладка «ТП» не покрыта тестами.
    - В `Установить.cmd` маска `*.xls` в `cmd.exe` дополнительно совпадает с `*.xlsx`, поэтому существующие `.xlsx`-базы выводятся в лог дважды (на сохранность данных не влияет).
  - **Исправление:**
    - Сделать единый `scripts/build.ps1` с выводом обоих архивов (`SpecHelper_Setup.zip`, `SpecHelper_Update.zip`) и `SHA-256` в `dist/`, с копированием `*.xlsx` и `*.xls`.
    - Вынести юнит-тесты парсеров, поиска, шаблонов и ТП в отдельный проект `SpecHelper.Tests` на синтетических фикстурах, а в `full_verification.ps1` оставить интеграционную проверку COM/Excel.
    - В `Установить.cmd` заменить двойную маску на проверку уникальных расширений (или `*.xls*` с фильтром `.xls`/`.xlsx`).

### 🟡 Средняя (Medium)

- [ ] **M1. Двойной клик по заголовку таблицы и отсутствие сортировки**
  - **Где:** `src/SpecHelper/UI/SpecPaneControl.cs` (`gridItems.CellDoubleClick`, `gridTechProcesses.CellDoubleClick`, привязка `DataSource = List<T>`).
  - **Суть проблемы:** отсутствует проверка `if (e.RowIndex < 0) return;` — двойной клик по заголовку вставляет текущую строку в Excel; нельзя сортировать таблицу по клику на столбец.
  - **Исправление:** добавить проверку `e.RowIndex < 0` во все `CellDoubleClick` и реализовать `SortableBindingList<T>` (или обработку `ColumnHeaderMouseClick`).

- [ ] **M2. Слабый поиск по инженерной номенклатуре и рассинхрон с деревом**
  - **Где:** `src/SpecHelper/UI/SpecPaneControl.cs` (`ApplyFilter`, `TreeView_AfterSelect`).
  - **Суть проблемы:** поиск ищет только точную непрерывную подстроку без нормализации символов (`ё/е` — `Крепёж` ≠ `Крепеж`, `х/x/×` — `М6х20` ≠ `М6x20`, `,/.` — `3,0` ≠ `3.0`). Кроме того, `TreeView_AfterSelect` не проверяет `CategoryPath`, в отличие от `ApplyFilter`.
  - **Исправление:** выделить сервис `CatalogSearchEngine`: разбиение запроса на токены по пробелам (`AND`), нормализация символов, единый метод фильтрации и debounce `120–150 мс` при вводе.

- [ ] **M3. Логические и UX-недочёты вкладки «ТП» (Техпроцессы)**
  - **Где:** `src/SpecHelper/Services/ConfigManager.cs` (`ValidateOrFillDefaults`), `src/SpecHelper/UI/SpecPaneControl.cs` (`ApplyTechProcessFilter`).
  - **Суть проблемы:**
    - `ConfigManager` не подхватывает `Техпроцессы.xls/.xlsx` автоматически при первом запуске.
    - При хотя бы одной отмеченной операции текстовый поиск в нижней таблице ТП полностью отключается.
    - Результаты не ранжируются (точные совпадения теряются среди ТП с множеством лишних операций).
    - Отображаются только коды (`211+220+1080`) без расшифровки названий операций и поля `Comment`; 7 строк в реальном `Техпроцессы.xls` не имеют состава операций.
  - **Исправление:** добавить автопоиск `TechProcessesPath`, сочетать фильтр операций с текстовым поиском, сортировать по числу лишних операций (точные совпадения первыми), добавить подсказку/панель расшифровки операций и `Comment`, разрешить переключение чекбокса кликом по строке/пробелом.

- [ ] **M4. Сломанное сохранение `SplitterDistance`, неиспользуемый `WindowWidth` и частая запись `config.json`**
  - **Где:** `src/SpecHelper/UI/SpecPaneControl.cs` (`SplitterMoved`, `SizeChanged`, `AdaptOrientation`), `src/SpecHelper/Models/PluginConfig.cs`.
  - **Суть проблемы:** `_config.SplitterDistance` сохраняется на каждый пиксель перетаскивания, но не восстанавливается (`SizeChanged` сбрасывает на `150`/`220`). `WindowWidth` в конфиге не используется (`AddIn.cs` ставит `560`, `BtnDockToggle_Click` — `500`, `PluginConfig` — `450`).
  - **Исправление:** хранить и восстанавливать отдельные значения `SplitterDistance` для вертикальной и горизонтальной ориентации и ширину/высоту панели; сохранять `config.json` с debounce или при закрытии/изменении настройки.

- [ ] **M5. High-DPI (125%–200%) и клавиатурная навигация**
  - **Где:** `src/SpecHelper/UI/SettingsForm.cs`, `src/SpecHelper/UI/SpecPaneControl.cs`.
  - **Суть проблемы:** `SettingsForm` сверстан на жёстких координатах `Point(...)` без `TableLayoutPanel` и `AutoScaleMode.Dpi`, нет индикации наличия выбранных файлов. Из строки поиска нельзя перейти в таблицу стрелкой `↓`, нажать `Enter` для вставки или `Esc` для очистки; не работают `F5` и `Ctrl+Shift+B`.
  - **Исправление:** переверстать `SettingsForm` на `TableLayoutPanel` с `AutoScaleMode.Dpi` и статусом `✓ найден` / `✕ не найден`; добавить полноценные горячие клавиши (`↓`, `Enter`, `Esc`, `F5`, `Ctrl+Shift+B`).

- [ ] **M6. Жёсткий парсер каталогов и неиспользуемое `ExtraColumns`**
  - **Где:** `src/SpecHelper/Services/ExcelCatalogReader.cs`, `src/SpecHelper/Models/CatalogItem.cs`.
  - **Суть проблемы:** читается только первый лист и строго первая строка как заголовок; `CatalogItem.ExtraColumns` объявлено, но не заполняется.
  - **Исправление:** искать строку заголовков в первых 10 строках, заполнять `ExtraColumns` для доп. столбцов (`Ед. изм.`, `Масса`, `Поставщик`, `Примечание`) и показывать их в карточке/подсказке; поддержать несколько листов.

- [ ] **M7. Утечки GDI и бесконечный рост `addin_debug.log`**
  - **Где:** `src/SpecHelper/UI/SpecPaneControl.cs` (`LstTemplates_DrawItem`, `ToolTip`), `src/SpecHelper/AddIn.cs` (`Log`).
  - **Суть проблемы:** в `LstTemplates_DrawItem` создаются `StringFormat` без `using`/`Dispose()`, локальный `ToolTip` не освобождается; `addin_debug.log` пишется без `lock` и без лимита размера.
  - **Исправление:** обернуть `StringFormat` в `using` (или вынести в `static readonly`), хранить `ToolTip` в поле и освобождать в `Dispose()`; добавить в `AddIn.Log` блокировку и ротацию файла при превышении ~2 МБ.

### 🟢 Низкая (Low)

- [ ] **L1. Декомпозиция `SpecPaneControl.cs` (God Object)**
  - **Где:** `src/SpecHelper/UI/SpecPaneControl.cs`.
  - **Суть проблемы:** в одном классе смешаны 3 экрана, ручная вёрстка WinForms, поиск, работа с конфигом и Excel.
  - **Исправление:** выделить отдельные `UserControl`: `CatalogTabControl`, `TemplatesTabControl`, `TechProcessesTabControl`.

- [ ] **L2. Избыточная COM-видимость и лишние PIA-библиотеки**
  - **Где:** `src/SpecHelper/Properties/AssemblyInfo.cs`, `src/SpecHelper/SpecHelper.csproj`, `scripts/SpecHelper_classes.reg`.
  - **Суть проблемы:** `[assembly: ComVisible(true)]` экспортирует в COM внутренние модели; при `<EmbedInteropTypes>True</EmbedInteropTypes>` (NoPIA) всё равно копируются `OFFICE.DLL`, `Microsoft.Office.Interop.Excel.dll` и `extensibility.dll`.
  - **Исправление:** поставить `[assembly: ComVisible(false)]` на уровне сборки (оставив `[ComVisible(true)]` только на `AddIn` и `SpecPaneControl`), убрать копирование лишних PIA DLL после проверки на целевых версиях Office.

- [ ] **L3. Захардкоженные пути разработчика, старые `.reg` и актуализация документации**
  - **Где:** `src/SpecHelper/Services/ConfigManager.cs`, `src/SpecHelper/Services/TemplateService.cs`, `scripts/register_addin.ps1`, `scripts/hkcu_classes.reg`, `scripts/SpecHelper_classes.reg`, `AGENTS.md`, `Инструкция.txt`, `Удалить.cmd`.
  - **Суть проблемы:** путь `D:\EXCEL mibil\databases` зашит в production-коде; в `AGENTS.md` указаны `.NET Framework 4.8` и `src/Updater/` вместо `4.7.2` и `Services/UpdateService.cs`; `Удалить.cmd` не предлагает удалять файлы/кэш в `%LOCALAPPDATA%\SpecHelper`.
  - **Исправление:** убрать абсолютные пути (использовать `$PSScriptRoot`), удалить устаревшие `.reg` дампы, обновить `AGENTS.md` и `Инструкция.txt`, добавить опциональную очистку файлов в `Удалить.cmd`.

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
