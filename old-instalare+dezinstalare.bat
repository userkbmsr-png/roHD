@echo off
setlocal enabledelayedexpansion

REM === DEFINEȘTE DESTINAȚIA ===
set "DEST=%LOCALAPPDATA%\roDisp"
set "SHORTCUTD=%USERPROFILE%\Desktop\roDisp.docm.lnk"
set "SHORTCUTH=%USERPROFILE%\Desktop\roHot.docm.lnk"

REM === INSTALL SAU UNINSTALL ===
if "%~1"=="" goto :uninstall

echo ========================================
echo          roDisp INSTALLER
echo ========================================
echo ZIP: %~1
echo Dest: %DEST%
echo.

REM 1. CREAZĂ FOLDER
if not exist "%DEST%" mkdir "%DEST%"

REM === 2. EXTRAGE ZIP ÎN FOLDER TEMPORAR ===
set "TEMPZIP=%DEST%\_temp_extract"
if exist "%TEMPZIP%" rmdir /s /q "%TEMPZIP%"
mkdir "%TEMPZIP%"

powershell -Command "Expand-Archive '%~1' -DestinationPath '%TEMPZIP%' -Force"

if not exist "%TEMPZIP%\roDisp.docm" (
    echo Eroare: roDisp.docm NU a fost gasit in ZIP!
    pause >nul
    exit /b 1
)

REM === 3. COPIERE SELECTIVĂ (NU suprascrie dispozitii.txt / hotarari.txt) ===
echo Verific fisiere protejate...

if exist "%DEST%\dispozitii.txt" (
    echo dispozitii.txt exista deja - NU se suprascrie
    del "%TEMPZIP%\dispozitii.txt" 2>nul
)

if exist "%DEST%\hotarari.txt" (
    echo hotarari.txt exista deja - NU se suprascrie
    del "%TEMPZIP%\hotarari.txt" 2>nul
)

if exist "%DEST%\config.ini" (
    echo config.ini exista deja - NU se suprascrie
    del "%TEMPZIP%\hconfig.ini" 2>nul
)
echo Copiez fisierele...
xcopy "%TEMPZIP%\*" "%DEST%\" /E /Y >nul

REM Curata folderul temporar
rmdir /s /q "%TEMPZIP%"

REM 4. GĂSEȘTE WORD
set "WORD_PATH="
for %%p in (
    "C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
    "C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"
    "C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"
    "C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE"
    "C:\Program Files\Microsoft Office\Office15\WINWORD.EXE"
    "C:\Program Files (x86)\Microsoft Office\Office15\WINWORD.EXE"
) do (
    if exist "%%~p" (
        set "WORD_PATH=%%~p"
        goto :word_found
    )
)
echo Eroare: Microsoft Word NU este instalat!
pause >nul
exit /b 1

:word_found
echo Word gasit: %WORD_PATH%

REM 5. CREAZĂ SCURTĂTURA roDisp
powershell -ExecutionPolicy Bypass -Command ^
 "$ws = New-Object -ComObject WScript.Shell;" ^
 "$lnk = $ws.CreateShortcut('%SHORTCUTD%');" ^
 "$lnk.TargetPath = '%DEST%\roDisp.docm';" ^
 "$lnk.WorkingDirectory = '%DEST%';" ^
 "$lnk.IconLocation = '%WORD_PATH%,3';" ^
 "$lnk.Arguments = '';" ^
 "$lnk.Description = 'roDisp - Dispozitii';" ^
 "$lnk.Save(); Write-Host 'roDisp.lnk CREAT pe Desktop'"

REM 6. CREAZĂ SCURTĂTURA roHot
powershell -ExecutionPolicy Bypass -Command ^
 "$ws = New-Object -ComObject WScript.Shell;" ^
 "$lnk = $ws.CreateShortcut('%SHORTCUTH%');" ^
 "$lnk.TargetPath = '%DEST%\roHot.docm';" ^
 "$lnk.WorkingDirectory = '%DEST%';" ^
 "$lnk.IconLocation = '%WORD_PATH%,8';" ^
 "$lnk.Arguments = '';" ^
 "$lnk.Description = 'roHot - Hotarari';" ^
 "$lnk.Save(); Write-Host 'roHot.lnk CREAT pe Desktop'"

REM 7. DESCHIDE roDisp
if exist "%SHORTCUTD%" (
    echo roDisp.lnk gasita pe Desktop - deschid...
    start "" "%SHORTCUTD%"
) else (
    echo Avertisment: roDisp.lnk NU s-a creat!
)

echo.
echo ========================================
echo      INSTALARE FINALIZATA
echo ========================================
echo Folder: %DEST%
echo Desktop: roDisp.docm.lnk, roHot.docm.lnk
pause >nul
exit /b 0

:uninstall
echo ========================================
echo        roDisp UNINSTALLER
echo ========================================
echo Sterg: %DEST%
echo Sterg: %SHORTCUTD%
echo Sterg: %SHORTCUTH%
echo.

REM ȘTERGE SCURTĂTURI
if exist "%SHORTCUTD%" (del /f /q "%SHORTCUTD%" && echo roDisp.lnk sters) else (echo roDisp.lnk nu exista)
if exist "%SHORTCUTH%" (del /f /q "%SHORTCUTH%" && echo roHot.lnk sters) else (echo roHot.lnk nu exista)
if exist "%PUBLIC%\Desktop\roDisp.docm.lnk" (del /f /q "%PUBLIC%\Desktop\roDisp.docm.lnk" && echo Public roDisp.lnk sters)
if exist "%PUBLIC%\Desktop\roHot.docm.lnk" (del /f /q "%PUBLIC%\Desktop\roHot.docm.lnk" && echo Public roHot.lnk sters)

REM ȘTERGE FOLDER
if exist "%DEST%" (
    rmdir /s /q "%DEST%" && echo Folder sters
) else (
    echo Folderul nu exista
)

echo.
echo DEZINSTALARE FINALIZATA
pause >nul
exit /b 0