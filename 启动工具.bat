@echo off
chcp 65001
echo ==============================================
echo 系统信息采集工具
echo ==============================================
echo.
echo 请选择要执行的操作:
echo.
echo 1. 采集硬件资产信息
echo 2. 采集系统运行状态
echo 3. 采集用户环境配置
echo 4. 采集全部信息
echo 5. 采集全部信息并导出为JSON格式
echo 6. 采集全部信息并导出为CSV格式
echo 7. 进入交互模式
echo.
set /p choice=请输入选项 (1-7): 

if "%choice%"=="1" goto hardware
if "%choice%"=="2" goto systemstatus
if "%choice%"=="3" goto userconfig
if "%choice%"=="4" goto all
if "%choice%"=="5" goto json
if "%choice%"=="6" goto csv
if "%choice%"=="7" goto interactive

echo 无效选项
pause
exit

:hardware
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -Hardware
pause
exit

:systemstatus
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -SystemStatus
pause
exit

:userconfig
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -UserConfig
pause
exit

:all
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All
pause
exit

:json
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All -ExportFormat JSON
pause
exit

:csv
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All -ExportFormat CSV
pause
exit

:interactive
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1"
pause
exit