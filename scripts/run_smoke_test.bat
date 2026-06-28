@echo off
setlocal
cd /d "%~dp0.."
set JMETER_HOME=%CD%\tools\apache-jmeter-5.6.3
set TEST_PLAN=%CD%\test-plans\automationexercise_load_test.jmx
set RESULTS=%CD%\results\smoke_results.jtl
set REPORT=%CD%\results\smoke_html_report

if not exist "%CD%\results" mkdir "%CD%\results"
if exist "%REPORT%" rmdir /s /q "%REPORT%"
if exist "%RESULTS%" del /q "%RESULTS%"

echo Running smoke test (1 user, 1 iteration)...
"%JMETER_HOME%\bin\jmeter.bat" -n -t "%TEST_PLAN%" -l "%RESULTS%" -Jthreads=1 -Jduration=60 -Jrampup=1 -e -o "%REPORT%"
echo Done. Open %REPORT%\index.html
