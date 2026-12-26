# Единый скрипт сборки и упаковки релиза SpecHelper
param(
    [string]$OutputDir = "",
    [switch]$SkipRestore
)

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir = (Resolve-Path "$scriptDir\..").Path
$solutionPath = Join-Path $rootDir "src\SpecHelper.sln"
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $rootDir "dist"
}

Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "             СБОРКА АВТОНОМНОГО РЕЛИЗА SPECHELPER" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan

# [1/5] Восстановление NuGet-пакетов
$nugetPath = Join-Path $rootDir ".tools\nuget.exe"
if ($SkipRestore) {
    Write-Host "`n[1/5] Пропуск nuget restore (-SkipRestore)." -ForegroundColor Gray
} elseif (Test-Path $nugetPath) {
    Write-Host "`n[1/5] Восстановление NuGet пакетов..." -ForegroundColor Yellow
    & $nugetPath restore $solutionPath
    if ($LASTEXITCODE -ne 0) {
        throw "Ошибка восстановления NuGet пакетов (ExitCode=$LASTEXITCODE)."
    }
} else {
    Write-Host "`n[1/5] nuget.exe не найден, используем имеющиеся пакеты..." -ForegroundColor Gray
}

# [2/5] Поиск MSBuild и сборка Release
$msbuildCandidates = @(
    "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files (x86)\Microsoft Visual Studio\2019\BuildTools\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files (x86)\Microsoft Visual Studio\2019\Community\MSBuild\Current\Bin\MSBuild.exe"
)

$msbuild = $msbuildCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $msbuild) {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        $vsInstallPath = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath
        if ($vsInstallPath) {
            $candidate = Join-Path $vsInstallPath "MSBuild\Current\Bin\MSBuild.exe"
            if (Test-Path $candidate) { $msbuild = $candidate }
        }
    }
}

if (-not $msbuild) {
    throw "MSBuild.exe не найден. Установите Visual Studio или Build Tools."
}

Write-Host "`n[2/5] Сборка SpecHelper.sln (Rebuild Release)..." -ForegroundColor Yellow
& $msbuild $solutionPath /p:Configuration=Release /t:Rebuild /v:minimal
if ($LASTEXITCODE -ne 0) {
    throw "Ошибка компиляции решения SpecHelper.sln."
}

# [3/5] Формирование корневой папки bin/ и проверка версий сборки
$allowedDlls = @(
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

$releaseBin = Join-Path $rootDir "src\SpecHelper\bin\Release"
$rootBin = Join-Path $rootDir "bin"

Write-Host "`n[3/5] Формирование автономной папки bin/..." -ForegroundColor Yellow
if (Test-Path $rootBin) {
    Remove-Item -LiteralPath $rootBin -Recurse -Force
}
New-Item -ItemType Directory -Path $rootBin -Force | Out-Null

foreach ($dll in $allowedDlls) {
    $source = Join-Path $releaseBin $dll
    if (-not (Test-Path -LiteralPath $source)) {
        throw "Обязательная библиотека '$dll' не найдена в Release ($releaseBin)!"
    }

    Copy-Item -LiteralPath $source -Destination (Join-Path $rootBin $dll) -Force
    Write-Host "  -> скопирован: $dll" -ForegroundColor Gray
}

$pdb = Join-Path $releaseBin "SpecHelper.pdb"
if (Test-Path $pdb) {
    Copy-Item -LiteralPath $pdb -Destination (Join-Path $rootBin "SpecHelper.pdb") -Force
    Write-Host "  -> скопирован: SpecHelper.pdb" -ForegroundColor Gray
}

# Защита от запрещённых системных библиотек и лишних PIA (Office interop встроен через NoPIA)
$bannedInBin = Get-ChildItem -LiteralPath $rootBin -File | Where-Object {
    $_.Name -ieq "mscorlib.dll" -or
    $_.Name -ilike "System.*.dll" -or
    ($bannedPiaDlls -contains $_.Name)
}
if ($bannedInBin.Count -gt 0) {
    throw "В bin/ обнаружены запрещённые системные или лишние PIA DLL: $($bannedInBin.Name -join ', ')"
}

$specDllPath = Join-Path $rootBin "SpecHelper.dll"
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($specDllPath)
$asmVersion = $asmName.Version.ToString()
$fileVersion = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($specDllPath).FileVersion

if ($asmVersion -ne "1.0.0.0") {
    throw "Ожидалась AssemblyVersion=1.0.0.0 (COM-совместимость), фактически: $asmVersion"
}
Write-Host "  AssemblyVersion: $asmVersion | AssemblyFileVersion: $fileVersion" -ForegroundColor Green

# [4/5] Сборка архивов в dist/ (SpecHelper_Update.zip, SpecHelper_Setup.zip, checksums.sha256.txt)
Write-Host "`n[4/5] Упаковка релизных архивов в: $OutputDir" -ForegroundColor Yellow
if (Test-Path $OutputDir) {
    Remove-Item -LiteralPath $OutputDir -Recurse -Force
}
New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null

Add-Type -AssemblyName System.IO.Compression.FileSystem

$stageUpdate = Join-Path $OutputDir "_stage_update"
$stageSetup = Join-Path $OutputDir "_stage_setup"
$updateZip = Join-Path $OutputDir "SpecHelper_Update.zip"
$setupZip = Join-Path $OutputDir "SpecHelper_Setup.zip"
$checksumsPath = Join-Path $OutputDir "checksums.sha256.txt"

try {
    # SpecHelper_Update.zip: строго 4 DLL (NoPIA — Office interop встроен в SpecHelper.dll)
    New-Item -ItemType Directory -Path $stageUpdate -Force | Out-Null
    foreach ($dll in $allowedDlls) {
        Copy-Item -LiteralPath (Join-Path $rootBin $dll) -Destination (Join-Path $stageUpdate $dll) -Force
    }
    [System.IO.Compression.ZipFile]::CreateFromDirectory($stageUpdate, $updateZip)

    # SpecHelper_Setup.zip: скрипты, инструкция, bin/ и databases/ (*.xlsx и *.xls)
    New-Item -ItemType Directory -Path (Join-Path $stageSetup "bin") -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $stageSetup "databases") -Force | Out-Null

    foreach ($rootFile in @("Установить.cmd", "Удалить.cmd", "Инструкция.txt")) {
        $src = Join-Path $rootDir $rootFile
        if (-not (Test-Path -LiteralPath $src)) {
            throw "Не найден обязательный файл пакета: $src"
        }
        Copy-Item -LiteralPath $src -Destination (Join-Path $stageSetup $rootFile) -Force
    }

    Copy-Item -Path (Join-Path $rootBin "*") -Destination (Join-Path $stageSetup "bin") -Force

    $srcDb = Join-Path $rootDir "databases"
    if (Test-Path -LiteralPath $srcDb) {
        Get-ChildItem -LiteralPath $srcDb -File | Where-Object {
            $_.Extension -ieq ".xlsx" -or $_.Extension -ieq ".xls"
        } | ForEach-Object {
            Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $stageSetup "databases\$($_.Name)") -Force
            Write-Host "  -> в Setup добавлена база: $($_.Name)" -ForegroundColor Gray
        }
    }

    [System.IO.Compression.ZipFile]::CreateFromDirectory($stageSetup, $setupZip)
}
finally {
    if (Test-Path -LiteralPath $stageUpdate) { Remove-Item -LiteralPath $stageUpdate -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $stageSetup) { Remove-Item -LiteralPath $stageSetup -Recurse -Force -ErrorAction SilentlyContinue }
}

$updateSha = (Get-FileHash -LiteralPath $updateZip -Algorithm SHA256).Hash.ToLowerInvariant()
$setupSha = (Get-FileHash -LiteralPath $setupZip -Algorithm SHA256).Hash.ToLowerInvariant()

$checksumLines = @(
    "$updateSha  SpecHelper_Update.zip",
    "$setupSha  SpecHelper_Setup.zip"
) -join "`r`n"
[System.IO.File]::WriteAllText($checksumsPath, $checksumLines + "`r`n", (New-Object System.Text.UTF8Encoding($false)))

Write-Host "  SpecHelper_Update.zip: $updateSha" -ForegroundColor Green
Write-Host "  SpecHelper_Setup.zip : $setupSha" -ForegroundColor Green

# [5/5] Самопроверка архивов через UpdateService
Write-Host "`n[5/5] Самопроверка архивов..." -ForegroundColor Yellow
Add-Type -Path $specDllPath

$verifyTemp = Join-Path ([System.IO.Path]::GetTempPath()) ("SpecHelper_BuildVerify_" + [Guid]::NewGuid().ToString("N"))
try {
    $hashOk = [SpecHelper.Services.UpdateService]::VerifyFileSha256($updateZip, $updateSha)
    if (-not $hashOk) {
        throw "UpdateService.VerifyFileSha256 не подтвердил SHA-256 для SpecHelper_Update.zip."
    }

    $extractDir = Join-Path $verifyTemp "update"
    [SpecHelper.Services.UpdateService]::ExtractUpdateArchiveSafely($updateZip, $extractDir)

    $extractedDlls = Get-ChildItem -LiteralPath $extractDir -File | Select-Object -ExpandProperty Name
    foreach ($dll in $allowedDlls) {
        if ($extractedDlls -notcontains $dll) {
            throw "В SpecHelper_Update.zip отсутствует библиотека: $dll"
        }
    }
    if ($extractedDlls.Count -ne $allowedDlls.Count) {
        throw "В SpecHelper_Update.zip обнаружены лишние файлы: $($extractedDlls -join ', ')"
    }

    $setupEntries = [System.IO.Compression.ZipFile]::OpenRead($setupZip)
    try {
        $entryNames = $setupEntries.Entries | ForEach-Object { $_.FullName -replace '\\', '/' }
        foreach ($req in @(
            "Установить.cmd",
            "Удалить.cmd",
            "Инструкция.txt",
            "bin/SpecHelper.dll",
            "databases/Материалы.xlsx",
            "databases/Метизы.xlsx",
            "databases/Комплектующие.xlsx",
            "databases/Шаблоны.xlsx",
            "databases/Техпроцессы.xls"
        )) {
            if ($entryNames -notcontains $req) {
                throw "В SpecHelper_Setup.zip отсутствует обязательный элемент: $req"
            }
        }
        foreach ($pia in $bannedPiaDlls) {
            if ($entryNames -contains ("bin/" + $pia)) {
                throw "В SpecHelper_Setup.zip обнаружена лишняя PIA-библиотека: bin/$pia"
            }
        }
    }
    finally {
        $setupEntries.Dispose()
    }
    Write-Host "  Архивы прошли самопроверку UpdateService и состава Setup." -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $verifyTemp) {
        Remove-Item -LiteralPath $verifyTemp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "`n================================================================" -ForegroundColor Cyan
Write-Host "СБОРКА УСПЕШНО ЗАВЕРШЕНА!" -ForegroundColor Green
Write-Host "  bin/                  : $rootBin" -ForegroundColor Green
Write-Host "  SpecHelper_Setup.zip  : $setupZip" -ForegroundColor Green
Write-Host "  SpecHelper_Update.zip : $updateZip" -ForegroundColor Green
Write-Host "  checksums.sha256.txt  : $checksumsPath" -ForegroundColor Green
Write-Host "`nФрагмент для version.json (при публикации релиза):" -ForegroundColor Yellow
Write-Host @"
{
  "version": "$fileVersion",
  "url": "https://github.com/pururuall/SpecHelper/releases/download/v$fileVersion/SpecHelper_Update.zip",
  "sha256": "$updateSha",
  "notes": "..."
}
"@ -ForegroundColor Gray
Write-Host "================================================================" -ForegroundColor Cyan
