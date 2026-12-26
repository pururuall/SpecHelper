# Полная комплексная проверка готовности SpecHelper (сборка + юнит-тесты + реальный Excel COM)
param(
    [switch]$SkipBuild
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$sw = [System.Diagnostics.Stopwatch]::StartNew()

Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "        КОМПЛЕКСНОЕ ТЕСТИРОВАНИЕ НАДСТРОЙКИ SPECHELPER" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan

$passCount = 0
$failCount = 0

function Assert-Test($condition, $testName, $detail = "") {
    if ($condition) {
        $script:passCount++
        Write-Host "  [OK] $testName" -ForegroundColor Green
        if ($detail) { Write-Host "       -> $detail" -ForegroundColor Gray }
    } else {
        $script:failCount++
        Write-Host "  [FAIL] $testName" -ForegroundColor Red
        if ($detail) { Write-Host "       -> $detail" -ForegroundColor Yellow }
    }
}

function Wait-ExcelExit([int]$TimeoutSeconds = 5) {
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        if (-not (Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue)) {
            return $true
        }
        Start-Sleep -Milliseconds 250
    }
    return -not (Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue)
}

function Release-Com($obj) {
    if ($null -ne $obj -and [System.Runtime.InteropServices.Marshal]::IsComObject($obj)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {}
    }
}

$rootDir = (Resolve-Path "$PSScriptRoot\..").Path
$distDir = Join-Path $rootDir "dist"
$binDir = Join-Path $rootDir "bin"
$setupZip = Join-Path $distDir "SpecHelper_Setup.zip"
$updateZip = Join-Path $distDir "SpecHelper_Update.zip"
$checksumsPath = Join-Path $distDir "checksums.sha256.txt"
$testExe = Join-Path $rootDir "src\SpecHelper.Tests\bin\Release\SpecHelper.Tests.exe"

# Предварительная проверка, что Excel не запущен
if (Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue) {
    Write-Host "ОШИБКА: обнаружен запущенный EXCEL.EXE. Закройте Excel перед запуском проверки." -ForegroundColor Red
    exit 1
}

# ----------------------------------------------------------------------
if (-not $SkipBuild) {
    Write-Host "`n0. Запуск скрипта сборки scripts\build.ps1..." -ForegroundColor Yellow
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "build.ps1")
    if ($LASTEXITCODE -ne 0) {
        throw "scripts\build.ps1 завершился с ошибкой (ExitCode=$LASTEXITCODE)."
    }
}

# ----------------------------------------------------------------------
Write-Host "`n1. Проверка артефактов сборки, версий и кодировок..." -ForegroundColor Yellow
# ----------------------------------------------------------------------
$reqDlls = @(
    "SpecHelper.dll",
    "ExcelDataReader.dll",
    "ExcelDataReader.DataSet.dll",
    "Newtonsoft.Json.dll"
)
$bannedPiaDlls = @(
    "OFFICE.DLL",
    "Microsoft.Office.Interop.Excel.dll",
    "extensibility.dll"
)

Assert-Test (Test-Path -LiteralPath $binDir) "Корневая папка bin\ существует"
Assert-Test (Test-Path -LiteralPath $setupZip) "dist\SpecHelper_Setup.zip существует"
Assert-Test (Test-Path -LiteralPath $updateZip) "dist\SpecHelper_Update.zip существует"
Assert-Test (Test-Path -LiteralPath $checksumsPath) "dist\checksums.sha256.txt существует"

foreach ($dll in $reqDlls) {
    Assert-Test (Test-Path -LiteralPath (Join-Path $binDir $dll)) "В bin\ присутствует $dll"
}

$bannedR = Get-ChildItem -LiteralPath $binDir -File | Where-Object {
    $_.Name -ieq "mscorlib.dll" -or $_.Name -ilike "System.*.dll"
}
Assert-Test ($bannedR.Count -eq 0) "В bin\ отсутствуют mscorlib.dll и System.*.dll"

$foundPiaInBin = Get-ChildItem -LiteralPath $binDir -File | Where-Object {
    $bannedPiaDlls -contains $_.Name
}
Assert-Test ($foundPiaInBin.Count -eq 0) "В bin\ отсутствуют лишние PIA DLL (NoPIA: OFFICE/Interop.Excel/extensibility)" ($foundPiaInBin.Name -join ", ")

$specDllPath = Join-Path $binDir "SpecHelper.dll"
$asmVer = [System.Reflection.AssemblyName]::GetAssemblyName($specDllPath).Version.ToString()
$fileVer = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($specDllPath).FileVersion
$versionJsonBytes = [System.IO.File]::ReadAllBytes((Join-Path $rootDir "version.json"))
$hasBomVersionJson = ($versionJsonBytes.Length -ge 3 -and $versionJsonBytes[0] -eq 0xEF -and $versionJsonBytes[1] -eq 0xBB -and $versionJsonBytes[2] -eq 0xBF)
$versionJson = [System.Text.Encoding]::UTF8.GetString($versionJsonBytes) | ConvertFrom-Json

Assert-Test ($asmVer -eq "1.0.0.0") "AssemblyVersion зафиксирован на 1.0.0.0" "Фактически: $asmVer"
Assert-Test ($fileVer -eq $versionJson.version) "AssemblyFileVersion совпадает с version.json ($fileVer)" "version.json=$($versionJson.version)"
Assert-Test (-not $hasBomVersionJson) "version.json сохранён в UTF-8 без BOM"

# Проверка UTF-8 без BOM для конфигов, документации и .cmd; для .ps1 с кириллицей проверяем UTF-8 BOM + парсинг (требование Windows PowerShell 5.1)
foreach ($cfgFile in @(".gitignore", "Установить.cmd", "Удалить.cmd", "AGENTS.md", "Инструкция.txt", "README.md", "ROADMAP.md")) {
    $full = Join-Path $rootDir $cfgFile
    $bytes = [System.IO.File]::ReadAllBytes($full)
    $noBom = -not ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
    Assert-Test $noBom "$cfgFile сохранён в UTF-8 без BOM"
}
foreach ($psFile in @("scripts\build.ps1", "scripts\full_verification.ps1", "scripts\register_addin.ps1", "scripts\unregister_addin.ps1", "scripts\test_catalog_logic.ps1", "generate_test_databases.ps1")) {
    $full = Join-Path $rootDir $psFile
    $bytes = [System.IO.File]::ReadAllBytes($full)
    $hasUtf8Bom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($full, [ref]$null, [ref]$parseErrors)
    $parseOk = ($null -eq $parseErrors -or $parseErrors.Count -eq 0)
    Assert-Test ($hasUtf8Bom -and $parseOk) "${psFile}: UTF-8 с BOM и синтаксис PowerShell 5.1 без ошибок" ($parseErrors -join "; ")
}

Assert-Test ((-not (Test-Path -LiteralPath (Join-Path $rootDir "scripts\hkcu_classes.reg"))) -and
             (-not (Test-Path -LiteralPath (Join-Path $rootDir "scripts\SpecHelper_classes.reg")))) `
    "Устаревшие дампы scripts\hkcu_classes.reg и scripts\SpecHelper_classes.reg отсутствуют"

$giText = [System.IO.File]::ReadAllText((Join-Path $rootDir ".gitignore"), [System.Text.Encoding]::UTF8)
Assert-Test ($giText -match "(?m)^dist/\s*$" -and $giText -notmatch "РабочийПК") ".gitignore содержит dist/ и не содержит устаревший SpecHelper_РабочийПК"

# ----------------------------------------------------------------------
Write-Host "`n2. Запуск юнит-тестов (SpecHelper.Tests.exe)..." -ForegroundColor Yellow
# ----------------------------------------------------------------------
Assert-Test (Test-Path -LiteralPath $testExe) "SpecHelper.Tests.exe существует"
if (Test-Path -LiteralPath $testExe) {
    & $testExe $rootDir
    Assert-Test ($LASTEXITCODE -eq 0) "Все юнит-тесты SpecHelper.Tests пройдены (ExitCode=0)" "ExitCode=$LASTEXITCODE"
}

# ----------------------------------------------------------------------
Write-Host "`n3. Изолированное тестирование Установить.cmd из SpecHelper_Setup.zip..." -ForegroundColor Yellow
# ----------------------------------------------------------------------
Add-Type -AssemblyName System.IO.Compression.FileSystem
$clsidAddIn = "{A19845E6-5F24-4B78-8316-D4E03C1247AA}"
$clsidCtrl = "{D86F2C74-3208-4CE0-A4F7-1B8C512F9E82}"
$clsidLegacyItem = "{715D94E9-DF39-3518-9AA8-13AA143E6A35}"
$clsidLegacyConfig = "{8142D23F-F561-3BC8-964D-E8B2646B93B1}"
$recordLegacyType = "{A4F999EA-1F8A-3503-92E7-44A21DD816F1}"

$hkcuKeys = @(
    "HKCU\Software\Classes\SpecHelper.AddIn",
    "HKCU\Software\Classes\WOW6432Node\SpecHelper.AddIn",
    "HKCU\Software\Classes\SpecHelper.UI.SpecPaneControl",
    "HKCU\Software\Classes\WOW6432Node\SpecHelper.UI.SpecPaneControl",
    "HKCU\Software\Classes\SpecHelper.Models.CatalogItem",
    "HKCU\Software\Classes\WOW6432Node\SpecHelper.Models.CatalogItem",
    "HKCU\Software\Classes\SpecHelper.Models.PluginConfig",
    "HKCU\Software\Classes\WOW6432Node\SpecHelper.Models.PluginConfig",
    "HKCU\Software\Classes\CLSID\$clsidAddIn",
    "HKCU\Software\Classes\WOW6432Node\CLSID\$clsidAddIn",
    "HKCU\Software\Classes\CLSID\$clsidCtrl",
    "HKCU\Software\Classes\WOW6432Node\CLSID\$clsidCtrl",
    "HKCU\Software\Classes\CLSID\$clsidLegacyItem",
    "HKCU\Software\Classes\WOW6432Node\CLSID\$clsidLegacyItem",
    "HKCU\Software\Classes\CLSID\$clsidLegacyConfig",
    "HKCU\Software\Classes\WOW6432Node\CLSID\$clsidLegacyConfig",
    "HKCU\Software\Classes\Record\$recordLegacyType",
    "HKCU\Software\Classes\WOW6432Node\Record\$recordLegacyType",
    "HKCU\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn",
    "HKCU\Software\Wow6432Node\Microsoft\Office\Excel\Addins\SpecHelper.AddIn"
)

$isoRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("SpecHelper_IsoTest_" + [Guid]::NewGuid().ToString("N"))
$backupDir = Join-Path $isoRoot "reg_backup"
$setupExtract = Join-Path $isoRoot "setup"
$fakeLocalAppData = Join-Path $isoRoot "Профиль тест\AppData\Local"
$fakeAppData = Join-Path $isoRoot "Профиль тест\AppData\Roaming"
$isoTargetDir = Join-Path $fakeLocalAppData "SpecHelper"
$isoAppDataDir = Join-Path $fakeAppData "SpecHelper"
$origLocalAppData = $env:LOCALAPPDATA
$origAppData = $env:APPDATA

New-Item -ItemType Directory -Path $backupDir -Force | Out-Null
New-Item -ItemType Directory -Path $setupExtract -Force | Out-Null
New-Item -ItemType Directory -Path $fakeLocalAppData -Force | Out-Null
New-Item -ItemType Directory -Path $fakeAppData -Force | Out-Null

$keyBackups = @()
for ($i = 0; $i -lt $hkcuKeys.Count; $i++) {
    $k = $hkcuKeys[$i]
    $regFile = Join-Path $backupDir ("key_{0}.reg" -f $i)
    cmd /c "reg query `"$k`" >nul 2>&1"
    $existed = ($LASTEXITCODE -eq 0)
    if ($existed) {
        cmd /c "reg export `"$k`" `"$regFile`" /y >nul 2>&1"
    }
    $keyBackups += [PSCustomObject]@{ Key = $k; Existed = $existed; File = $regFile }
}

try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory($setupZip, $setupExtract)
    $setupCmd = Join-Path $setupExtract "Установить.cmd"
    $env:LOCALAPPDATA = $fakeLocalAppData

    # 3.1 Блокировка установки при запущенном Excel
    $excelGuard = New-Object -ComObject Excel.Application
    $excelGuard.Visible = $false
    try {
        $guardOut = cmd /c "`"$setupCmd`" < nul 2>&1"
        $guardExit = $LASTEXITCODE
        Assert-Test ($guardExit -eq 1) "Установить.cmd блокирует установку при запущенном Excel (ExitCode=1)" "ExitCode=$guardExit"
    }
    finally {
        try { $excelGuard.Quit() } catch {}
        Release-Com $excelGuard
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Assert-Test (Wait-ExcelExit 5) "EXCEL.EXE завершился после проверки блокировки"

    # 3.2 Вешаем Mark-of-the-Web (Zone.Identifier) на SpecHelper.dll в распакованном пакете
    $unpackedDll = Join-Path $setupExtract "bin\SpecHelper.dll"
    Set-Content -LiteralPath $unpackedDll -Stream "Zone.Identifier" -Value "[ZoneTransfer]`r`nZoneId=3"

    # 3.3 Первый запуск установки в кириллический LOCALAPPDATA
    $out1 = (cmd /c "`"$setupCmd`" < nul 2>&1") | Out-String
    $exit1 = $LASTEXITCODE
    Assert-Test ($exit1 -eq 0) "Установить.cmd в кириллический путь завершился успешно (ExitCode=0)" "ExitCode=$exit1"

    # Проверка отсутствия дублей баз в выводе
    $dbLogLines = $out1 -split "`r?`n" | Where-Object { $_ -match "Скопирована база:" }
    $uniqueDbLogLines = $dbLogLines | Select-Object -Unique
    Assert-Test ($dbLogLines.Count -eq 5 -and $uniqueDbLogLines.Count -eq 5) `
        "Установить.cmd выводит ровно 5 уникальных строк копирования баз (без дублей *.xls/*.xlsx)" `
        "Всего строк: $($dbLogLines.Count), уникальных: $($uniqueDbLogLines.Count)"

    # Проверка снятия MOTW и отсутствия лишних PIA DLL
    $installedDll = Join-Path $isoTargetDir "SpecHelper.dll"
    $motwStream = Get-Item -LiteralPath $installedDll -Stream "Zone.Identifier" -ErrorAction SilentlyContinue
    Assert-Test ($null -eq $motwStream) "Установить.cmd снял Mark-of-the-Web (Zone.Identifier) с установленной SpecHelper.dll"

    $isoPiaFirst = Get-ChildItem -LiteralPath $isoTargetDir -File | Where-Object { $bannedPiaDlls -contains $_.Name }
    Assert-Test ($isoPiaFirst.Count -eq 0) "Установить.cmd не копирует лишние PIA DLL (NoPIA)" ($isoPiaFirst.Name -join ", ")

    # Проверка всех 5 баз
    foreach ($db in @("Материалы.xlsx", "Метизы.xlsx", "Комплектующие.xlsx", "Шаблоны.xlsx", "Техпроцессы.xls")) {
        Assert-Test (Test-Path -LiteralPath (Join-Path $isoTargetDir "databases\$db")) "База $db скопирована в изолированный каталог"
    }

    # Проверка реестра HKCU Version=1.0.0.0 и отсутствия устаревшего 1.1.0.0
    $regAddIn = Get-ItemProperty -Path "HKCU:\Software\Classes\CLSID\$clsidAddIn\InprocServer32" -ErrorAction SilentlyContinue
    $regStale = Test-Path "HKCU:\Software\Classes\CLSID\$clsidAddIn\InprocServer32\1.1.0.0"
    $regExcel = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" -ErrorAction SilentlyContinue
    Assert-Test ($null -ne $regAddIn -and $regAddIn.Assembly -like "*Version=1.0.0.0*" -and -not $regStale) `
        "Реестр CLSID AddIn настроен на Version=1.0.0.0 без устаревшего ключа 1.1.0.0"
    Assert-Test ($null -ne $regExcel -and $regExcel.LoadBehavior -eq 3) `
        "Реестр Excel Addins: LoadBehavior=3"

    # 3.4 Проверка сохранения пользовательской базы и очистки устаревших PIA DLL при повторной установке
    $userTplPath = Join-Path $isoTargetDir "databases\Шаблоны.xlsx"
    $markerBytes = [System.Text.Encoding]::UTF8.GetBytes("USER_CUSTOM_DB_MARKER")
    [System.IO.File]::WriteAllBytes($userTplPath, $markerBytes)
    foreach ($legacyPia in $bannedPiaDlls) {
        [System.IO.File]::WriteAllBytes((Join-Path $isoTargetDir $legacyPia), [byte[]]@(1, 2, 3))
    }
    $out2 = (cmd /c "`"$setupCmd`" < nul 2>&1") | Out-String
    $exit2 = $LASTEXITCODE
    $preservedContent = [System.Text.Encoding]::UTF8.GetString([System.IO.File]::ReadAllBytes($userTplPath))
    $savedLines = $out2 -split "`r?`n" | Where-Object { $_ -match "Сохранена существующая база пользователя:" }
    $isoPiaAfterUpgrade = Get-ChildItem -LiteralPath $isoTargetDir -File | Where-Object { $bannedPiaDlls -contains $_.Name }
    Assert-Test ($exit2 -eq 0 -and $preservedContent -eq "USER_CUSTOM_DB_MARKER" -and $savedLines.Count -eq 5) `
        "Повторная установка сохранила пользовательский Шаблоны.xlsx и вывела 5 строк без дублей" `
        "Строк 'Сохранена': $($savedLines.Count)"
    Assert-Test ($isoPiaAfterUpgrade.Count -eq 0) `
        "Повторная установка удалила устаревшие PIA DLL из целевого каталога" `
        ($isoPiaAfterUpgrade.Name -join ", ")

    # 3.5 Проверка COM-активации (AddIn + SpecPaneControl) в отдельном процессе (без PIA DLL)
    $prevIsoEnv = $env:ISO_TARGET_DIR
    $env:ISO_TARGET_DIR = $isoTargetDir
    try {
        $probeScript = @'
$ErrorActionPreference = "Stop"
$tAddIn = [Type]::GetTypeFromProgID("SpecHelper.AddIn")
$tPane = [Type]::GetTypeFromProgID("SpecHelper.UI.SpecPaneControl")
if ($null -eq $tAddIn -or $null -eq $tPane) { throw "Missing ProgID" }
$addInObj = [Activator]::CreateInstance($tAddIn)
$asm = $addInObj.GetType().Assembly
$xml = $addInObj.GetCustomUI("Microsoft.Excel.Workbook")
$paneObj = [Activator]::CreateInstance($tPane)
try {
    $hasRibbon = ($xml -like "*tabSpecHelper*")
    $loc = $asm.Location
    $fromIso = $loc.StartsWith($env:ISO_TARGET_DIR, [System.StringComparison]::OrdinalIgnoreCase)
    $modelVis = [System.Runtime.InteropServices.Marshal]::IsTypeVisibleFromCom($asm.GetType("SpecHelper.Models.CatalogItem"))
    Write-Output ("COM_OK|Ribbon=" + $hasRibbon + "|FromIso=" + $fromIso + "|ModelVis=" + $modelVis)
} finally {
    if ($paneObj -is [IDisposable]) { $paneObj.Dispose() }
}
'@
        $encodedProbe = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($probeScript))
        $comProbeOut = & powershell -NoProfile -Sta -EncodedCommand $encodedProbe
        $comProbeExit = $LASTEXITCODE
    }
    finally {
        $env:ISO_TARGET_DIR = $prevIsoEnv
    }
    $comProbeLine = ($comProbeOut | Out-String).Trim()
    Assert-Test ($comProbeExit -eq 0 -and $comProbeLine -eq "COM_OK|Ribbon=True|FromIso=True|ModelVis=False") `
        "COM-активация AddIn (GetCustomUI) и SpecPaneControl работает из изолированной NoPIA-папки, модели скрыты" `
        "$comProbeLine"

    # 3.6 Реальная загрузка COM-надстройки в Excel из кириллического пути (NoPIA)
    $excelLoad = New-Object -ComObject Excel.Application
    $excelLoad.Visible = $false
    $excelLoad.DisplayAlerts = $false
    try {
        $addin = $excelLoad.COMAddIns.Item("SpecHelper.AddIn")
        Assert-Test ($null -ne $addin) "SpecHelper.AddIn обнаружена в Excel.COMAddIns"
        $addin.Connect = $true
        Assert-Test ($addin.Connect -eq $true) "SpecHelper.AddIn успешно загрузилась в Excel (Connect = True) из кириллического пути"
        $addin.Connect = $false
    }
    finally {
        try { $excelLoad.Quit() } catch {}
        Release-Com $excelLoad
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Assert-Test (Wait-ExcelExit 5) "EXCEL.EXE завершился после проверки загрузки надстройки"

    # 3.7 Изолированное тестирование режимов Удалить.cmd (по умолчанию, /remove-bin, /purge)
    $uninstallCmd = Join-Path $setupExtract "Удалить.cmd"
    $env:APPDATA = $fakeAppData
    New-Item -ItemType Directory -Path $isoAppDataDir -Force | Out-Null
    $cfgMarkerPath = Join-Path $isoAppDataDir "config.json"
    [System.IO.File]::WriteAllText($cfgMarkerPath, '{"marker":true}', (New-Object System.Text.UTF8Encoding($false)))
    [System.IO.File]::WriteAllText((Join-Path $isoAppDataDir "addin_debug.log"), "test", (New-Object System.Text.UTF8Encoding($false)))

    # 3.7.1 Режим по умолчанию (Enter / < nul): реестр очищен, файлы и пользовательские базы сохранены
    $unOut1 = (cmd /c "`"$uninstallCmd`" < nul 2>&1") | Out-String
    $unExit1 = $LASTEXITCODE
    $regGone = (-not (Test-Path "HKCU:\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn")) -and
               (-not (Test-Path "HKCU:\Software\Classes\CLSID\$clsidAddIn")) -and
               (-not (Test-Path "HKCU:\Software\Classes\CLSID\$clsidLegacyItem"))
    $keptDefault = (Test-Path -LiteralPath (Join-Path $isoTargetDir "SpecHelper.dll")) -and
                   (Test-Path -LiteralPath $userTplPath) -and
                   ([System.Text.Encoding]::UTF8.GetString([System.IO.File]::ReadAllBytes($userTplPath)) -eq "USER_CUSTOM_DB_MARKER") -and
                   (Test-Path -LiteralPath $cfgMarkerPath)
    Assert-Test ($unExit1 -eq 0 -and $regGone -and $keptDefault) `
        "Удалить.cmd (по умолчанию): реестр и legacy-ключи очищены, DLL, базы и настройки сохранены" `
        "ExitCode=$unExit1, regGone=$regGone, keptDefault=$keptDefault"

    # 3.7.2 Режим /remove-bin: DLL/PDB удалены, базы и настройки сохранены
    $unOut2 = (cmd /c "`"$uninstallCmd`" /remove-bin 2>&1") | Out-String
    $unExit2 = $LASTEXITCODE
    $remainingBins = @(Get-ChildItem -LiteralPath $isoTargetDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -ieq ".dll" -or $_.Extension -ieq ".pdb" })
    $keptData = (Test-Path -LiteralPath $userTplPath) -and
                ([System.Text.Encoding]::UTF8.GetString([System.IO.File]::ReadAllBytes($userTplPath)) -eq "USER_CUSTOM_DB_MARKER") -and
                (Test-Path -LiteralPath $cfgMarkerPath)
    Assert-Test ($unExit2 -eq 0 -and $remainingBins.Count -eq 0 -and $keptData) `
        "Удалить.cmd (/remove-bin): удалены DLL/PDB, сохранены базы и настройки" `
        "ExitCode=$unExit2, remainingBins=$($remainingBins.Count), keptData=$keptData"

    # 3.7.3 Режим /purge: полное удаление %LOCALAPPDATA%\SpecHelper и %APPDATA%\SpecHelper
    [System.IO.File]::WriteAllBytes((Join-Path $isoTargetDir "SpecHelper.dll"), [byte[]]@(1, 2, 3))
    $unOut3 = (cmd /c "`"$uninstallCmd`" /purge 2>&1") | Out-String
    $unExit3 = $LASTEXITCODE
    Assert-Test ($unExit3 -eq 0 -and (-not (Test-Path -LiteralPath $isoTargetDir)) -and (-not (Test-Path -LiteralPath $isoAppDataDir))) `
        "Удалить.cmd (/purge): полностью удалены %LOCALAPPDATA%\SpecHelper и %APPDATA%\SpecHelper" `
        "ExitCode=$unExit3"
}
finally {
    $env:LOCALAPPDATA = $origLocalAppData
    $env:APPDATA = $origAppData
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    foreach ($kb in $keyBackups) {
        cmd /c "reg delete `"$($kb.Key)`" /f >nul 2>&1"
        if ($kb.Existed -and (Test-Path -LiteralPath $kb.File)) {
            cmd /c "reg import `"$($kb.File)`" >nul 2>&1"
        }
    }
    $ErrorActionPreference = $prevEap

    if (Test-Path -LiteralPath $isoRoot) {
        Remove-Item -LiteralPath $isoRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# ----------------------------------------------------------------------
Write-Host "`n4. Интеграционные тесты реального Excel COM (вставка, шаблоны, SDI)..." -ForegroundColor Yellow
# ----------------------------------------------------------------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Path $specDllPath

$realTemplatesPath = Join-Path $rootDir "databases\Шаблоны.xlsx"
$templates = [SpecHelper.Services.TemplateService]::LoadTemplates($realTemplatesPath)
Assert-Test ($templates.Count -eq 8) "Загружено 8 реальных фасадных шаблонов из databases\Шаблоны.xlsx"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $null
$ws = $null
$wsTpl = $null
$wb2 = $null
$addinObj = $null
$savedLoadBehaviors = @{}
$loadBehaviorKeys = @(
    "HKCU:\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn",
    "HKCU:\Software\Wow6432Node\Microsoft\Office\Excel\Addins\SpecHelper.AddIn"
)
foreach ($lbKey in $loadBehaviorKeys) {
    if (Test-Path $lbKey) {
        $prop = Get-ItemProperty -Path $lbKey -Name "LoadBehavior" -ErrorAction SilentlyContinue
        if ($null -ne $prop) {
            $savedLoadBehaviors[$lbKey] = $prop.LoadBehavior
        }
    }
}

$origClip = $null
try {
    if ([System.Windows.Forms.Clipboard]::ContainsText()) {
        $origClip = [System.Windows.Forms.Clipboard]::GetText()
    }
} catch {}

try {
    $wb = $excel.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)

    $cfg = New-Object SpecHelper.Models.PluginConfig
    $cfg.AutoAdvanceRow = $true
    $cfg.ConfirmOverwrite = $false

    # 4.1 Обычная вставка с кавычками + сохранение стиля + AutoAdvance + Undo + буфер обмена
    [System.Windows.Forms.Clipboard]::SetText("CLIPBOARD_GUARD_1")
    $ws.Range("B5").Font.Bold = $true
    $ws.Range("B5").Select() | Out-Null

    $itemQuotes = New-Object SpecHelper.Models.CatalogItem
    $itemQuotes.Designation = 'BOLT-"M6"'
    $itemQuotes.Name = "Болт оцинкованный"

    $r1 = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemQuotes, $cfg)
    Assert-Test ($r1.Item1 -eq $true -and $ws.Range("B5").Value2 -eq 'BOLT-"M6"' -and $ws.Range("C5").Value2 -eq "Болт оцинкованный") `
        "H1: вставка с кавычками прошла корректно" "$($r1.Item2)"
    Assert-Test ($ws.Range("B5").Font.Bold -eq $true) "H1: форматирование ячейки (Bold) сохранено"
    Assert-Test ($excel.ActiveCell.Address() -eq '$B$6') "H1: AutoAdvanceRow перевёл курсор на B6"
    Assert-Test ([System.Windows.Forms.Clipboard]::GetText() -eq "CLIPBOARD_GUARD_1") "H1: буфер обмена восстановлен"

    $excel.Undo()
    Assert-Test ($null -eq $ws.Range("B5").Value2 -and $null -eq $ws.Range("C5").Value2) "H1: Ctrl+Z (Undo) откатил обычную вставку"

    # 4.2 Неоднозначные значения (ведущий ноль, дробь, формульный префикс) + Undo
    $ws.Range("B8").Select() | Out-Null
    $itemAmb = New-Object SpecHelper.Models.CatalogItem
    $itemAmb.Designation = "0101"
    $itemAmb.Name = "3/4"
    $rAmb = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemAmb, $cfg)
    Assert-Test ($rAmb.Item1 -eq $true -and [string]$ws.Range("B8").Value2 -eq "0101" -and [string]$ws.Range("C8").Value2 -eq "3/4") `
        "H1: ведущий ноль '0101' и дробь '3/4' сохранены как строки" "B8='$($ws.Range("B8").Value2)', C8='$($ws.Range("C8").Value2)'"
    $excel.Undo()
    Assert-Test ($null -eq $ws.Range("B8").Value2 -and $null -eq $ws.Range("C8").Value2) "H1: Ctrl+Z (Undo) откатил XML-вставку"

    # 4.3 InsertSingleValue (техпроцесс)
    $ws.Range("G10").Select() | Out-Null
    $rTp = [SpecHelper.Services.ExcelInsertionService]::InsertSingleValue($excel, "211+220+1080", $cfg)
    $g10Val = [string]$ws.Range("G10").Value2
    Assert-Test ($rTp.Item1 -eq $true -and $g10Val -eq "211+220+1080") `
        "H1: InsertSingleValue вставил маршрут ТП '211+220+1080'" "ok=$($rTp.Item1), msg='$($rTp.Item2)', G10='$g10Val'"

    # 4.4 Объединённая ячейка
    $ws.Range("D12:E12").Merge()
    $ws.Range("D12").Select() | Out-Null
    $rMerge = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemQuotes, $cfg)
    Assert-Test ($rMerge.Item1 -eq $false -and $rMerge.Item2 -like "*объедин*") "H1: вставка в объединённую ячейку заблокирована"

    # 4.5 Правая граница листа (XFD1) и нижняя строка (A1048576)
    $ws.Range("XFD1").Select() | Out-Null
    $rEdge = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemQuotes, $cfg)
    Assert-Test ($rEdge.Item1 -eq $false -and $rEdge.Item2 -like "*недостаточно столбцов*") "H1: защита на правой границе XFD1"

    $ws.Range("A1048576").Select() | Out-Null
    $rBottom = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemQuotes, $cfg)
    Assert-Test ($rBottom.Item1 -eq $true) "H1: вставка в последнюю строку A1048576 без сбоя AutoAdvance"

    # 4.6 Защищённый лист
    $ws.Protect("test_pw") | Out-Null
    $ws.Range("B2").Select() | Out-Null
    $rProt = [SpecHelper.Services.ExcelInsertionService]::InsertItem($excel, $itemQuotes, $cfg)
    Assert-Test ($rProt.Item1 -eq $false -and $rProt.Item2 -like "*защищен*") "H1: защита от вставки на защищённый лист"
    $ws.Unprotect("test_pw") | Out-Null

    # 4.7 TemplateService: реальный Шаблоны.xlsx
    $wsTpl = $wb.Worksheets.Add()
    $wsTpl.Name = "СпецификацияТест"
    $wsTpl.Cells.Item(1, 1).Value2 = "Обозначение"
    $wsTpl.Cells.Item(2, 1).Value2 = "Строка ниже"

    $tplFirst = $templates[0] # Крышки, прижимки (6..20)
    $wsTpl.Cells.Item(1, 1).Select() | Out-Null
    $tRow1 = [SpecHelper.Services.TemplateService]::InsertTemplate($excel, $realTemplatesPath, $tplFirst)
    Assert-Test ($tRow1.Item1 -eq $false -and $tRow1.Item2 -like "*1-ю строку*") "H2: вставка шаблона в непустую 1-ю строку заблокирована"

    [System.Windows.Forms.Clipboard]::SetText("CLIPBOARD_GUARD_TPL")
    $wsTpl.Cells.Item(2, 1).Select() | Out-Null
    $tOk = [SpecHelper.Services.TemplateService]::InsertTemplate($excel, $realTemplatesPath, $tplFirst)
    Assert-Test ($tOk.Item1 -eq $true) "H2: реальный шаблон '$($tplFirst.Name)' вставлен со 2-й строки" "$($tOk.Item2)"
    Assert-Test ($tOk.Item2 -like "*Y1*" -or $tOk.Item2 -like "*Z1*") "H2: предупреждение о пустых Y1/Z1 выдано" "$($tOk.Item2)"
    Assert-Test ($wsTpl.Range("E2").Formula -eq '=$Y$1-28') "H2: формула E2 перенесена как '=\$Y\$1-28'" "E2='$($wsTpl.Range("E2").Formula)'"
    Assert-Test ([System.Windows.Forms.Clipboard]::GetText() -eq "CLIPBOARD_GUARD_TPL") "H2: буфер обмена сохранён после вставки шаблона"
    Assert-Test ([SpecHelper.Services.TemplateService]::IsBackgroundWorkbookOpen -eq $true) "H3: фоновая книга шаблонов открыта"

    # Блокировка отмены на чужом листе
    $ws.Activate()
    $uWrong = [SpecHelper.Services.TemplateService]::UndoLastTemplateInsert($excel)
    Assert-Test ($uWrong.Item1 -eq $false -and $uWrong.Item2 -like "*Отмена возможна только на листе*") "H2: UndoLastTemplateInsert заблокирован на чужом листе"

    # Успешная отмена на целевом листе
    $wsTpl.Activate()
    $uOk = [SpecHelper.Services.TemplateService]::UndoLastTemplateInsert($excel)
    Assert-Test ($uOk.Item1 -eq $true -and $wsTpl.Cells.Item(2, 1).Value2 -eq "Строка ниже") `
        "H2: UndoLastTemplateInsert откатил вставку шаблона" "$($uOk.Item2)"

    # 4.8 Жизненный цикл фоновой книги при закрытии последней видимой книги (SDI)
    $addinObj = $excel.COMAddIns.Item("SpecHelper.AddIn")
    $addinObj.Connect = $true
    $wb2 = $excel.Workbooks.Add()
    $wb.Close($false)
    Release-Com $wb
    $wb = $null
    # После закрытия первой книги есть вторая — фоновая книга должна закрываться только при закрытии последней
    $wb2.Close($false)
    Release-Com $wb2
    $wb2 = $null
    Start-Sleep -Milliseconds 300
    [SpecHelper.Services.TemplateService]::CloseBackgroundWorkbook()
    Assert-Test (-not [SpecHelper.Services.TemplateService]::IsBackgroundWorkbookOpen) "H3: фоновая книга шаблонов закрыта после закрытия всех видимых книг"
    $addinObj.Connect = $false
}
finally {
    try { [SpecHelper.Services.TemplateService]::CloseBackgroundWorkbook() } catch {}
    if ($null -ne $wb2) { try { $wb2.Close($false) } catch {}; Release-Com $wb2 }
    if ($null -ne $wb) { try { $wb.Close($false) } catch {}; Release-Com $wb }
    if ($null -ne $wsTpl) { Release-Com $wsTpl }
    if ($null -ne $ws) { Release-Com $ws }
    if ($null -ne $addinObj) { Release-Com $addinObj }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    try { $excel.Quit() } catch {}
    Release-Com $excel
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()

    try {
        if ($null -ne $origClip) {
            [System.Windows.Forms.Clipboard]::SetText($origClip)
        }
    } catch {}

    foreach ($lbEntry in $savedLoadBehaviors.GetEnumerator()) {
        try {
            if (Test-Path $lbEntry.Key) {
                Set-ItemProperty -Path $lbEntry.Key -Name "LoadBehavior" -Value $lbEntry.Value -Type DWord -ErrorAction SilentlyContinue
            }
        } catch {}
    }
}

$noLeftover = Wait-ExcelExit 10
Assert-Test $noLeftover "После всех тестов не осталось висящих процессов EXCEL.EXE"

$sw.Stop()

# ----------------------------------------------------------------------
Write-Host "`n================================================================" -ForegroundColor Cyan
Write-Host "ИТОГ ПРОВЕРКИ:" -ForegroundColor Cyan
Write-Host "  Пройдено проверок: $passCount" -ForegroundColor Green
Write-Host "  Провалено проверок: $failCount" -ForegroundColor $(if ($failCount -eq 0) { "Green" } else { "Red" })
Write-Host "  Общее время тестирования: $($sw.Elapsed.TotalSeconds.ToString('F2')) сек" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan

if ($failCount -gt 0) {
    exit 1
}
exit 0
