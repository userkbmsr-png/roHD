@echo off&setlocal enabledelayedexpansion
set "D=%LOCALAPPDATA%\roDisp"&set "SD=%USERPROFILE%\Desktop\roDisp.docm.lnk"&set "SH=%USERPROFILE%\Desktop\roHot.docm.lnk"
if "%~1"=="" goto u
echo.&echo ---INSTALARE/ ACTUALIZARE---
if not exist "%D%" md "%D%"
set "T=%D%\_t"&if exist "%T%" rd /s /q "%T%"&md "%T%"
powershell -c "Expand-Archive '%~1' '%T%' -Force"
if not exist "%T%\roDisp.docm" exit /b 1
for %%f in (dispozitii.txt hotarari.txt config.ini) do if exist "%D%\%%f" del "%T%\%%f" 2>nul
xcopy "%T%\*" "%D%\" /E /Y >nul&rd /s /q "%T%"

set "W="&for %%p in (
"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"
"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"
"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE"
"C:\Program Files\Microsoft Office\Office15\WINWORD.EXE"
"C:\Program Files (x86)\Microsoft Office\Office15\WINWORD.EXE"
) do if exist "%%~p" (set "W=%%~p"&goto w)
echo.&echo !!! Microsoft Word NU a fost gasit !!!
pause>nul
echo.&echo ---instalare anulata---
exit /b 1

:w
powershell -c "$s=New-Object -ComObject WScript.Shell;$l=$s.CreateShortcut('%SD%');$l.TargetPath='%D%\roDisp.docm';$l.WorkingDirectory='%D%';$l.IconLocation='%D%\word\disp.ico';$l.Save()"
powershell -c "$s=New-Object -ComObject WScript.Shell;$l=$s.CreateShortcut('%SH%');$l.TargetPath='%D%\roHot.docm';$l.WorkingDirectory='%D%';$l.IconLocation='%D%\word\hcl.ico';$l.Save()"
if exist "%SD%" start "" "%SD%"
exit /b 0

:u
echo.&echo ----DEZINSTALARE----
if exist "%SD%" del /f /q "%SD%"
if exist "%SH%" del /f /q "%SH%"
if exist "%PUBLIC%\Desktop\roDisp.docm.lnk" del /f /q "%PUBLIC%\Desktop\roDisp.docm.lnk"
if exist "%PUBLIC%\Desktop\roHot.docm.lnk" del /f /q "%PUBLIC%\Desktop\roHot.docm.lnk"
if exist "%D%" rd /s /q "%D%"
echo finalizata cu succes
pause >nul
exit /b 0