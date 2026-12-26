@echo off
chcp 65001 >nul
setlocal

set "CLEAN_MODE="
set "NO_PAUSE=0"

:parse_args
if "%~1"=="" goto args_done
if /i "%~1"=="/keep-files" (
    set "CLEAN_MODE=1"
    set "NO_PAUSE=1"
    shift
    goto parse_args
)
if /i "%~1"=="/remove-bin" (
    set "CLEAN_MODE=2"
    set "NO_PAUSE=1"
    shift
    goto parse_args
)
if /i "%~1"=="/purge" (
    set "CLEAN_MODE=3"
    set "NO_PAUSE=1"
    shift
    goto parse_args
)
if /i "%~1"=="/nopause" (
    set "NO_PAUSE=1"
    shift
    goto parse_args
)
shift
goto parse_args

:args_done
echo ========================================================
echo        УДАЛЕНИЕ НАДСТРОЙКИ SPECHELPER ИЗ EXCEL
echo ========================================================
echo.

set "CLSID_ADDIN={A19845E6-5F24-4B78-8316-D4E03C1247AA}"
set "CLSID_CTRL={D86F2C74-3208-4CE0-A4F7-1B8C512F9E82}"
set "CLSID_LEGACY_ITEM={715D94E9-DF39-3518-9AA8-13AA143E6A35}"
set "CLSID_LEGACY_CONFIG={8142D23F-F561-3BC8-964D-E8B2646B93B1}"
set "RECORD_LEGACY_TYPE={A4F999EA-1F8A-3503-92E7-44A21DD816F1}"
set "TARGET_DIR=%LOCALAPPDATA%\SpecHelper"
set "APPDATA_DIR=%APPDATA%\SpecHelper"

echo [1/2] Отключение надстройки и очистка реестра HKCU (32-bit и 64-bit)...
reg delete "HKCU\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" /f >nul 2>&1
reg delete "HKCU\Software\Wow6432Node\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" /f >nul 2>&1

for %%B in ("HKCU\Software\Classes" "HKCU\Software\Classes\WOW6432Node") do (
    reg delete "%%~B\SpecHelper.AddIn" /f >nul 2>&1
    reg delete "%%~B\SpecHelper.UI.SpecPaneControl" /f >nul 2>&1
    reg delete "%%~B\SpecHelper.Models.CatalogItem" /f >nul 2>&1
    reg delete "%%~B\SpecHelper.Models.PluginConfig" /f >nul 2>&1
    reg delete "%%~B\Record\%RECORD_LEGACY_TYPE%" /f >nul 2>&1
)

for %%B in ("HKCU\Software\Classes\CLSID" "HKCU\Software\Classes\WOW6432Node\CLSID") do (
    reg delete "%%~B\%CLSID_ADDIN%" /f >nul 2>&1
    reg delete "%%~B\%CLSID_CTRL%" /f >nul 2>&1
    reg delete "%%~B\%CLSID_LEGACY_ITEM%" /f >nul 2>&1
    reg delete "%%~B\%CLSID_LEGACY_CONFIG%" /f >nul 2>&1
)

echo   + Записи реестра Excel и COM удалены.
echo.

echo [2/2] Локальные файлы программы и данных:
set "HAS_FILES=0"
if exist "%TARGET_DIR%" set "HAS_FILES=1"
if exist "%APPDATA_DIR%" set "HAS_FILES=1"
if "%HAS_FILES%"=="0" goto no_local_files

if not "%CLEAN_MODE%"=="" set "CLEAN_CHOICE=%CLEAN_MODE%"
if not "%CLEAN_MODE%"=="" goto apply_choice

set "CLEAN_CHOICE=1"
echo   Программа: %TARGET_DIR%
echo   Настройки: %APPDATA_DIR%
echo.
echo   [1] Ничего не удалять (сохранить файлы и базы — по умолчанию)
echo   [2] Удалить только библиотеки программы в %TARGET_DIR%
echo       (сохранить пользовательские базы в databases\ и настройки)
echo   [3] Полностью удалить %TARGET_DIR% (включая databases\) и %APPDATA_DIR%
echo.
set /p "CLEAN_CHOICE=Выберите действие [1/2/3] (Enter = 1): "

:apply_choice
if "%CLEAN_CHOICE%"=="2" goto do_remove_bin
if "%CLEAN_CHOICE%"=="3" goto do_purge
echo   = Локальные файлы, базы данных и настройки сохранены.
goto finish_ok

:do_remove_bin
tasklist /FI "IMAGENAME eq EXCEL.EXE" 2>NUL | find /I /N "EXCEL.EXE" >NUL
if "%ERRORLEVEL%"=="0" goto excel_running
if exist "%TARGET_DIR%" (
    del /f /q "%TARGET_DIR%\*.dll" >nul 2>&1
    del /f /q "%TARGET_DIR%\*.pdb" >nul 2>&1
    rmdir "%TARGET_DIR%" >nul 2>&1
)
echo   + Библиотеки программы удалены; пользовательские базы и настройки сохранены.
goto finish_ok

:do_purge
tasklist /FI "IMAGENAME eq EXCEL.EXE" 2>NUL | find /I /N "EXCEL.EXE" >NUL
if "%ERRORLEVEL%"=="0" goto excel_running
if exist "%TARGET_DIR%" rmdir /s /q "%TARGET_DIR%" >nul 2>&1
if exist "%APPDATA_DIR%" rmdir /s /q "%APPDATA_DIR%" >nul 2>&1
echo   + Папки %TARGET_DIR% и %APPDATA_DIR% полностью удалены.
goto finish_ok

:no_local_files
echo   = Локальные файлы SpecHelper не найдены.

:finish_ok
echo.
echo Надстройка SpecHelper успешно удалена!
echo.
if "%NO_PAUSE%"=="0" pause
exit /b 0

:excel_running
echo.
echo ПРЕДУПРЕЖДЕНИЕ: Реестр очищен, но Microsoft Excel сейчас запущен!
echo Закройте все окна Excel и повторите запуск Удалить.cmd для удаления файлов.
echo.
if "%NO_PAUSE%"=="0" pause
exit /b 1
