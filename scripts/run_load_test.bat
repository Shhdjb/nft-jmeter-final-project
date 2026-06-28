@echo off
setlocal
cd /d "%~dp0.."
set JMETER_HOME=%CD%\tools\apache-jmeter-5.6.3
set TEST_PLAN=%CD%\test-plans\automationexercise_load_test.jmx
set RESULTS=%CD%\results\load_test_results.jtl
set REPORT=%CD%\results\html_report

if not exist "%CD%\results" mkdir "%CD%\results"
if exist "%REPORT%" rmdir /s /q "%REPORT%"
if exist "%RESULTS%" del /q "%RESULTS%"

echo ============================================================
echo Load Test: 10 concurrent users for 20 minutes (1200 sec)
echo This will take approximately 20 minutes. Please wait...
echo ============================================================

"%JMETER_HOME%\bin\jmeter.bat" -n -t "%TEST_PLAN%" -l "%RESULTS%" -Jthreads=10 -Jduration=1200 -Jrampup=10 -e -o "%REPORT%"

echo.
echo HTML Report generated at: %REPORT%\index.html
echo To export PDF, run: scripts\export_report_to_pdf.bat
pause
