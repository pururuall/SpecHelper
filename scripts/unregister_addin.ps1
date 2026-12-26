# Скрипт удаления регистрации надстройки SpecHelper (32-bit и 64-bit HKCU + legacy-ключи)
$ErrorActionPreference = "SilentlyContinue"

Write-Host "Удаление регистрации SpecHelper Add-In..." -ForegroundColor Yellow

$clsidAddIn = "{A19845E6-5F24-4B78-8316-D4E03C1247AA}"
$clsidControl = "{D86F2C74-3208-4CE0-A4F7-1B8C512F9E82}"
$clsidLegacyItem = "{715D94E9-DF39-3518-9AA8-13AA143E6A35}"
$clsidLegacyConfig = "{8142D23F-F561-3BC8-964D-E8B2646B93B1}"
$recordLegacyType = "{A4F999EA-1F8A-3503-92E7-44A21DD816F1}"

Remove-Item -Path "HKCU:\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" -Recurse -Force
Remove-Item -Path "HKCU:\Software\Wow6432Node\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" -Recurse -Force

foreach ($base in @("HKCU:\Software\Classes", "HKCU:\Software\Classes\WOW6432Node")) {
    Remove-Item -Path "$base\SpecHelper.AddIn" -Recurse -Force
    Remove-Item -Path "$base\SpecHelper.UI.SpecPaneControl" -Recurse -Force
    Remove-Item -Path "$base\SpecHelper.Models.CatalogItem" -Recurse -Force
    Remove-Item -Path "$base\SpecHelper.Models.PluginConfig" -Recurse -Force
    Remove-Item -Path "$base\CLSID\$clsidAddIn" -Recurse -Force
    Remove-Item -Path "$base\CLSID\$clsidControl" -Recurse -Force
    Remove-Item -Path "$base\CLSID\$clsidLegacyItem" -Recurse -Force
    Remove-Item -Path "$base\CLSID\$clsidLegacyConfig" -Recurse -Force
    Remove-Item -Path "$base\Record\$recordLegacyType" -Recurse -Force
}

Write-Host "Надстройка SpecHelper успешно удалена из реестра." -ForegroundColor Green
