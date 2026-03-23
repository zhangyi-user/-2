系统信息采集工具使用说明

## 功能介绍

本工具是一个PowerShell脚本工具，用于采集Windows系统的硬件资产、系统运行状态和用户环境配置信息，并支持导出为多种格式。

## 文件说明
- SystemInfoCollector.ps1  - 主脚本文件（英文版本，稳定可用）
- 系统信息采集工具.ps1  - 中文版本（可能存在编码问题，建议使用英文版本）

## 使用方法

### 方法一：交互模式（推荐）
直接双击运行脚本，或在PowerShell中执行：
```powershell
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1"
```

### 方法二：命令行模式
```powershell
采集硬件信息：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -Hardware

采集系统状态：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -SystemStatus

采集用户配置：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -UserConfig

采集全部信息并导出为JSON：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All -ExportFormat JSON

采集全部信息并导出为CSV：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All -ExportFormat CSV

采集全部信息并导出为TXT：
powershell -ExecutionPolicy Bypass -File "SystemInfoCollector.ps1" -All -ExportFormat TXT
```

## 功能列表

1. 硬件资产信息采集
   - CPU型号、核心数、线程数、主频、制造商
   - 内存总容量、内存模块数、每个内存模块详情
   - 主板制造商、型号、版本、序列号
   - 显卡型号、显存、分辨率
   - 磁盘型号、接口类型、容量、分区信息

2. 系统运行状态
   - 最后启动时间、系统运行时长
   - CPU当前使用率
   - 内存使用状态
   - 磁盘空间使用情况
   - 网络连接状态

3. 用户环境配置
   - 系统环境变量
   - 开机启动项
   - 计划任务
   - 网络适配器配置

4. 导出功能
   - TXT格式（默认）
   - JSON格式
   - CSV格式

## 注意事项

1. 建议以管理员身份运行以获取完整信息
2. 部分信息需要PowerShell 3.0及以上版本支持
3. 如遇中文乱码问题，请使用英文版本脚本