@echo off
chcp 65001 >nul
setlocal

echo ========================================================
echo       УСТАНОВКА НАДСТРОЙКИ SPECHELPER ДЛЯ EXCEL
echo           (Права администратора НЕ требуются)
echo ========================================================
echo.

rem Проверка запущенного Excel до любых операций копирования
tasklist /FI "IMAGENAME eq EXCEL.EXE" 2>NUL | find /I /N "EXCEL.EXE" >NUL
if "%ERRORLEVEL%"=="0" goto excel_running

set "BIN_DIR=%~dp0bin"
set "DB_DIR=%~dp0databases"
set "TARGET_DIR=%LOCALAPPDATA%\SpecHelper"

rem Проверка наличия обязательных библиотек надстройки
if not exist "%BIN_DIR%\SpecHelper.dll" goto missing_bin
if not exist "%BIN_DIR%\ExcelDataReader.dll" goto missing_bin
if not exist "%BIN_DIR%\ExcelDataReader.DataSet.dll" goto missing_bin
if not exist "%BIN_DIR%\Newtonsoft.Json.dll" goto missing_bin

echo [1/4] Копирование файлов в: %TARGET_DIR%...
if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"
if errorlevel 1 goto copy_error
if not exist "%TARGET_DIR%\databases" mkdir "%TARGET_DIR%\databases"
if errorlevel 1 goto copy_error

rem Удаление возможных конфликтующих системных библиотек .NET
if exist "%TARGET_DIR%\mscorlib.dll" del /f /q "%TARGET_DIR%\mscorlib.dll" >nul 2>&1
if exist "%TARGET_DIR%\System.*.dll" del /f /q "%TARGET_DIR%\System.*.dll" >nul 2>&1

rem Копирование обязательных библиотек надстройки
copy /y "%BIN_DIR%\SpecHelper.dll" "%TARGET_DIR%\" >nul
if errorlevel 1 goto copy_error
copy /y "%BIN_DIR%\ExcelDataReader.dll" "%TARGET_DIR%\" >nul
if errorlevel 1 goto copy_error
copy /y "%BIN_DIR%\ExcelDataReader.DataSet.dll" "%TARGET_DIR%\" >nul
if errorlevel 1 goto copy_error
copy /y "%BIN_DIR%\Newtonsoft.Json.dll" "%TARGET_DIR%\" >nul
if errorlevel 1 goto copy_error

rem Копирование дополнительных Office interop библиотек, если они входят в пакет
if exist "%BIN_DIR%\OFFICE.DLL" (
    copy /y "%BIN_DIR%\OFFICE.DLL" "%TARGET_DIR%\" >nul
    if errorlevel 1 goto copy_error
)
if exist "%BIN_DIR%\Microsoft.Office.Interop.Excel.dll" (
    copy /y "%BIN_DIR%\Microsoft.Office.Interop.Excel.dll" "%TARGET_DIR%\" >nul
    if errorlevel 1 goto copy_error
)
if exist "%BIN_DIR%\extensibility.dll" (
    copy /y "%BIN_DIR%\extensibility.dll" "%TARGET_DIR%\" >nul
    if errorlevel 1 goto copy_error
)

rem Защита пользовательских баз данных: копируем только отсутствующие файлы
if exist "%DB_DIR%" (
    for %%F in ("%DB_DIR%\*.xlsx" "%DB_DIR%\*.xls") do (
        if not exist "%TARGET_DIR%\databases\%%~nxF" (
            copy /y "%%~fF" "%TARGET_DIR%\databases\%%~nxF" >nul
            if errorlevel 1 goto copy_error
            echo   + Скопирована база: %%~nxF
        ) else (
            echo   = Сохранена существующая база пользователя: %%~nxF
        )
    )
)

echo [2/4] Снятие блокировки Windows (Mark-of-the-Web)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath $env:TARGET_DIR -Recurse -ErrorAction SilentlyContinue | Unblock-File" >nul 2>&1

echo [3/4] Регистрация в реестре HKCU (32-bit и 64-bit Office)...

set "CLSID_ADDIN={A19845E6-5F24-4B78-8316-D4E03C1247AA}"
set "CLSID_CTRL={D86F2C74-3208-4CE0-A4F7-1B8C512F9E82}"
set "SLASH_DIR=%TARGET_DIR:\=/%"
set "CODEBASE=file:///%SLASH_DIR%/SpecHelper.dll"
set "ASM_FULL=SpecHelper, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"

rem Регистрация ProgID для 64-bit и 32-bit
for %%B in ("HKCU\Software\Classes" "HKCU\Software\Classes\WOW6432Node") do (
    reg add "%%~B\SpecHelper.AddIn" /ve /d "SpecHelper.AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\SpecHelper.AddIn\CLSID" /ve /d "%CLSID_ADDIN%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\SpecHelper.UI.SpecPaneControl" /ve /d "SpecHelper.UI.SpecPaneControl" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\SpecHelper.UI.SpecPaneControl\CLSID" /ve /d "%CLSID_CTRL%" /f >nul
    if errorlevel 1 goto reg_error
)

rem Регистрация CLSID AddIn в обе ветки (AssemblyVersion зафиксирован на 1.0.0.0)
for %%B in ("HKCU\Software\Classes\CLSID" "HKCU\Software\Classes\WOW6432Node\CLSID") do (
    reg delete "%%~B\%CLSID_ADDIN%\InprocServer32\1.1.0.0" /f >nul 2>&1
    reg add "%%~B\%CLSID_ADDIN%" /ve /d "SpecHelper.AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\ProgId" /ve /d "SpecHelper.AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /ve /d "mscoree.dll" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /v "ThreadingModel" /d "Both" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /v "Class" /d "SpecHelper.AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /v "Assembly" /d "%ASM_FULL%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /v "RuntimeVersion" /d "v4.0.30319" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32" /v "CodeBase" /d "%CODEBASE%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32\1.0.0.0" /v "Class" /d "SpecHelper.AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32\1.0.0.0" /v "Assembly" /d "%ASM_FULL%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32\1.0.0.0" /v "RuntimeVersion" /d "v4.0.30319" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_ADDIN%\InprocServer32\1.0.0.0" /v "CodeBase" /d "%CODEBASE%" /f >nul
    if errorlevel 1 goto reg_error
)

rem Регистрация CLSID SpecPaneControl с обязательными маркерами ActiveX в обе ветки
for %%B in ("HKCU\Software\Classes\CLSID" "HKCU\Software\Classes\WOW6432Node\CLSID") do (
    reg delete "%%~B\%CLSID_CTRL%\InprocServer32\1.1.0.0" /f >nul 2>&1
    reg add "%%~B\%CLSID_CTRL%" /ve /d "SpecHelper.UI.SpecPaneControl" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\ProgId" /ve /d "SpecHelper.UI.SpecPaneControl" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /ve /d "mscoree.dll" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /v "ThreadingModel" /d "Both" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /v "Class" /d "SpecHelper.UI.SpecPaneControl" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /v "Assembly" /d "%ASM_FULL%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /v "RuntimeVersion" /d "v4.0.30319" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32" /v "CodeBase" /d "%CODEBASE%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32\1.0.0.0" /v "Class" /d "SpecHelper.UI.SpecPaneControl" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32\1.0.0.0" /v "Assembly" /d "%ASM_FULL%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32\1.0.0.0" /v "RuntimeVersion" /d "v4.0.30319" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\InprocServer32\1.0.0.0" /v "CodeBase" /d "%CODEBASE%" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\Control" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~B\%CLSID_CTRL%\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" /f >nul
    if errorlevel 1 goto reg_error
)

echo [4/4] Активация в Excel (LoadBehavior = 3)...
for %%K in ("HKCU\Software\Microsoft\Office\Excel\Addins\SpecHelper.AddIn" "HKCU\Software\Wow6432Node\Microsoft\Office\Excel\Addins\SpecHelper.AddIn") do (
    reg add "%%~K" /v "FriendlyName" /d "SpecHelper" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~K" /v "Description" /d "SpecHelper Excel AddIn" /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~K" /v "LoadBehavior" /t REG_DWORD /d 3 /f >nul
    if errorlevel 1 goto reg_error
    reg add "%%~K" /v "CommandLineSafe" /t REG_DWORD /d 0 /f >nul
    if errorlevel 1 goto reg_error
)

echo.
echo ========================================================
echo          УСТАНОВКА УСПЕШНО ЗАВЕРШЕНА!
echo ========================================================
echo.
echo Откройте Excel — надстройка готова к работе.
echo.
pause
exit /b 0

:excel_running
echo ОШИБКА: Microsoft Excel сейчас запущен!
echo Сохраните документы, полностью закройте Excel и повторите установку.
echo.
pause
exit /b 1

:missing_bin
echo ОШИБКА: Обязательные файлы надстройки не найдены!
echo Убедитесь, что папка "bin" находится рядом с Установить.cmd
echo и содержит SpecHelper.dll, ExcelDataReader.dll, ExcelDataReader.DataSet.dll и Newtonsoft.Json.dll.
echo.
pause
exit /b 1

:copy_error
echo ОШИБКА: Не удалось скопировать файлы в %TARGET_DIR%.
echo Убедитесь, что Excel закрыт и у пользователя есть права записи в папку профиля.
echo.
pause
exit /b 1

:reg_error
echo ОШИБКА: Не удалось записать ключи регистрации в реестр HKCU.
echo.
pause
exit /b 1
