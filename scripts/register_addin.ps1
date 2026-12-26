# Скрипт регистрации COM надстройки SpecHelper для Excel в HKCU (без необходимости прав администратора)
$ErrorActionPreference = "Stop"

$rootDir = (Resolve-Path "$PSScriptRoot\..").Path
$dllPath = Join-Path $rootDir "src\SpecHelper\bin\Release\SpecHelper.dll"
if (-not (Test-Path -LiteralPath $dllPath)) {
    throw "Файл надстройки не найден: $dllPath. Сначала выполните сборку проекта."
}

$tempDir = [System.IO.Path]::GetTempPath()
$runId = [Guid]::NewGuid().ToString("N")
$tempReg = Join-Path $tempDir "SpecHelper_temp_classes_$runId.reg"
$hkcuReg = Join-Path $tempDir "SpecHelper_hkcu_classes_$runId.reg"
$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"

try {
    Write-Host "1. Генерация regasm .reg файла..." -ForegroundColor Cyan
    & $regasm $dllPath /codebase /regfile:$tempReg | Out-Null

    if (-not (Test-Path -LiteralPath $tempReg)) {
        throw "Не удалось сгенерировать файл регистрации."
    }

    Write-Host "2. Адаптация путей реестра для HKEY_CURRENT_USER..." -ForegroundColor Cyan
    $regContent = Get-Content -LiteralPath $tempReg -Raw -Encoding Default
    # Заменяем HKEY_CLASSES_ROOT на HKEY_CURRENT_USER\Software\Classes
    $hkcuContent = $regContent -replace '\[HKEY_CLASSES_ROOT\\', '[HKEY_CURRENT_USER\Software\Classes\'

    # Добавляем маркеры ActiveX для SpecPaneControl и регистрацию в Excel Addins
    $clsidCtrl = "{D86F2C74-3208-4CE0-A4F7-1B8C512F9E82}"
    $extraReg = @"

[HKEY_CURRENT_USER\Software\Classes\CLSID\$clsidCtrl\Control]

[HKEY_CURRENT_USER\Software\Classes\CLSID\$clsidCtrl\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}]

[HKEY_CURRENT_USER\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn]
"FriendlyName"="Справочник спецификаций (SpecHelper)"
"Description"="Вставка позиций спецификации из баз данных Excel"
"LoadBehavior"=dword:00000003
"CommandLineSafe"=dword:00000000

"@

    $finalContent = $hkcuContent + "`r`n" + $extraReg
    [System.IO.File]::WriteAllText($hkcuReg, $finalContent, [System.Text.Encoding]::Unicode)

    Write-Host "3. Импорт в реестр текущего пользователя..." -ForegroundColor Cyan
    reg import $hkcuReg
    if ($LASTEXITCODE -ne 0) {
        throw "Ошибка импорта файла регистрации в HKCU (ExitCode=$LASTEXITCODE)."
    }

    Write-Host "Надстройка SpecHelper успешно зарегистрирована в реестре текущего пользователя!" -ForegroundColor Green
}
finally {
    Remove-Item -LiteralPath $tempReg -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $hkcuReg -Force -ErrorAction SilentlyContinue
}
