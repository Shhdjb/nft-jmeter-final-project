@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0.."
set REPORT_HTML=%CD%\results\html_report\index.html
set REPORT_PDF=%CD%\results\load_test_report.pdf
set BROWSER=

if not exist "%REPORT_HTML%" (
  echo ERROR: HTML report not found. Run run_load_test.bat first.
  exit /b 1
)

for %%P in (
  "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"
  "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"
  "%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"
  "%ProgramFiles%\Google\Chrome\Application\chrome.exe"
  "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
  "%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"
) do (
  if not defined BROWSER if exist %%~P set "BROWSER=%%~P"
)

if not defined BROWSER (
  echo ERROR: Neither Microsoft Edge nor Google Chrome was found.
  echo Please open %REPORT_HTML% in a browser and use Print -^> Save as PDF.
  exit /b 1
)

echo Exporting HTML report to PDF using: %BROWSER%
set "FILE_URL=file:///%REPORT_HTML:\=/%"
"%BROWSER%" --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="%REPORT_PDF%" "%FILE_URL%"

if exist "%REPORT_PDF%" (
  echo PDF saved to: %REPORT_PDF%
  exit /b 0
)

echo ERROR: PDF was not created. Try opening the HTML report manually:
echo %REPORT_HTML%
exit /b 1
