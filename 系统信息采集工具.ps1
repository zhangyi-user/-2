<#
.SYNOPSIS
系统信息采集工具 - 用于采集硬件资产、系统状态和用户环境配置的命令行工具
.DESCRIPTION
功能包括：
1. 采集硬件资产明细 - CPU、内存、主板、显卡、磁盘信息
2. 记录系统运行状态 - 开机时长、CPU使用率、内存使用率、磁盘空间、网络状态
3. 导出用户环境配置 - 环境变量、启动项、计划任务、网络适配器
4. 记录系统服务状态 - 服务名称、显示名称、运行状态、启动类型
5. 生成快速诊断摘要 - 系统健康度提示、关键指标汇总
6. 支持导出为JSON、CSV、TXT格式
#>

param(
    [Parameter(Mandatory = $false)]
    [switch]$硬件信息,
    
    [Parameter(Mandatory = $false)]
    [switch]$系统状态,
    
    [Parameter(Mandatory = $false)]
    [switch]$用户配置,
    
    [Parameter(Mandatory = $false)]
    [switch]$服务状态,
    
    [Parameter(Mandatory = $false)]
    [switch]$诊断摘要,
    
    [Parameter(Mandatory = $false)]
    [switch]$全部信息,
    
    [Parameter(Mandatory = $false)]
    [string]$导出格式 = "TXT",
    
    [Parameter(Mandatory = $false)]
    [string]$输出路径 = ".\系统信息报告"
)

$Script:脚本版本 = "1.1.0"
$Script:报告数据 = @{}

function 转换为可读大小 {
    param([double]$字节数)
    $单位 = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    $单位索引 = 0
    while ($字节数 -ge 1024 -and $单位索引 -lt $单位.Count - 1) {
        $字节数 /= 1024
        $单位索引++
    }
    return [string]::Format("{0:N2} {1}", $字节数, $单位[$单位索引])
}

function 获取时间间隔字符串 {
    param([TimeSpan]$时间间隔)
    $部分 = @()
    if ($时间间隔.Days -gt 0) { $部分 += "$($时间间隔.Days) 天" }
    if ($时间间隔.Hours -gt 0) { $部分 += "$($时间间隔.Hours) 小时" }
    if ($时间间隔.Minutes -gt 0) { $部分 += "$($时间间隔.Minutes) 分钟" }
    if ($时间间隔.Seconds -gt 0) { $部分 += "$($时间间隔.Seconds) 秒" }
    return $部分 -join " "
}

function 写入区域标题 {
    param([string]$标题)
    $分隔线 = "=" * 60
    Write-Host ""
    Write-Host $分隔线 -ForegroundColor Cyan
    Write-Host "  $标题" -ForegroundColor White
    Write-Host $分隔线 -ForegroundColor Cyan
}

function 写入项目 {
    param([string]$名称, [string]$值, [ConsoleColor]$颜色 = [ConsoleColor]::Gray)
    Write-Host ("  {0,-20} : {1}" -f $名称, $值) -ForegroundColor $颜色
}

function 获取硬件信息 {
    写入区域标题 "硬件资产信息"
    
    $硬件数据 = @{}
    
    try {
        $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
        $cpu信息 = @{
            "型号" = $cpu.Name
            "核心数" = $cpu.NumberOfCores
            "线程数" = $cpu.NumberOfLogicalProcessors
            "主频" = "$($cpu.MaxClockSpeed) MHz"
            "制造商" = $cpu.Manufacturer
        }
        $硬件数据["处理器"] = $cpu信息
        
        Write-Host ""
        Write-Host "【处理器信息】" -ForegroundColor Yellow
        写入项目 "型号" $cpu信息.型号
        写入项目 "核心/线程" "$($cpu信息.核心数) 核 / $($cpu信息.线程数) 线程"
        写入项目 "主频" $cpu信息.主频
        写入项目 "制造商" $cpu信息.制造商
    }
    catch {
        Write-Host "  获取CPU信息失败: $_" -ForegroundColor Red
    }
    
    try {
        $总内存 = Get-CimInstance Win32_ComputerSystem | Select-Object -ExpandProperty TotalPhysicalMemory
        $内存模块 = Get-CimInstance Win32_PhysicalMemory
        $总内存GB = [math]::Round($总内存 / 1GB, 2)
        
        $内存信息 = @{
            "总容量" = "$总内存GB GB"
            "模块数" = $内存模块.Count
            "模块详情" = @()
        }
        
        foreach ($模块 in $内存模块) {
            $模块详情 = @{
                "位置" = $模块.DeviceLocator
                "容量" = "$([math]::Round($模块.Capacity / 1GB, 2)) GB"
                "速度" = "$($模块.Speed) MHz"
                "型号" = $模块.PartNumber.Trim()
            }
            $内存信息["模块详情"] += $模块详情
        }
        $硬件数据["内存"] = $内存信息
        
        Write-Host ""
        Write-Host "【内存信息】" -ForegroundColor Yellow
        写入项目 "总容量" $内存信息.总容量
        写入项目 "内存模块数" $内存信息.模块数
        $i = 1
        foreach ($模块 in $内存模块) {
            写入项目 "模块$i" "位置: $($模块.DeviceLocator), 容量: $([math]::Round($模块.Capacity / 1GB, 2)) GB, 速度: $($模块.Speed) MHz"
            $i++
        }
    }
    catch {
        Write-Host "  获取内存信息失败: $_" -ForegroundColor Red
    }
    
    try {
        $主板 = Get-CimInstance Win32_BaseBoard
        $主板信息 = @{
            "制造商" = $主板.Manufacturer
            "型号" = $主板.Product
            "版本" = $主板.Version
            "序列号" = $主板.SerialNumber
        }
        $硬件数据["主板"] = $主板信息
        
        Write-Host ""
        Write-Host "【主板信息】" -ForegroundColor Yellow
        写入项目 "制造商" $主板信息.制造商
        写入项目 "型号" $主板信息.型号
        写入项目 "版本" $主板信息.版本
        写入项目 "序列号" $主板信息.序列号
    }
    catch {
        Write-Host "  获取主板信息失败: $_" -ForegroundColor Red
    }
    
    try {
        $显卡 = Get-CimInstance Win32_VideoController
        $显卡列表 = @()
        Write-Host ""
        Write-Host "【显卡信息】" -ForegroundColor Yellow
        $i = 1
        foreach ($gpu in $显卡) {
            $gpu信息 = @{
                "型号" = $gpu.Name
                "显存" = if ($gpu.AdapterRAM) { "$([math]::Round($gpu.AdapterRAM / 1GB, 2)) GB" } else { "未知" }
                "分辨率" = if ($gpu.CurrentHorizontalResolution) { "$($gpu.CurrentHorizontalResolution) x $($gpu.CurrentVerticalResolution)" } else { "未知" }
                "驱动版本" = $gpu.DriverVersion
            }
            $显卡列表 += $gpu信息
            写入项目 "显卡$i" $gpu信息.型号
            写入项目 "显存" $gpu信息.显存
            写入项目 "当前分辨率" $gpu信息.分辨率
            $i++
        }
        $硬件数据["显卡"] = $显卡列表
    }
    catch {
        Write-Host "  获取显卡信息失败: $_" -ForegroundColor Red
    }
    
    try {
        $磁盘驱动器 = Get-CimInstance Win32_DiskDrive
        $逻辑磁盘 = Get-CimInstance Win32_LogicalDisk
        $磁盘列表 = @()
        Write-Host ""
        Write-Host "【磁盘信息】" -ForegroundColor Yellow
        $i = 1
        foreach ($磁盘 in $磁盘驱动器) {
            $磁盘大小 = if ($磁盘.Size) { "$([math]::Round($磁盘.Size / 1GB, 2)) GB" } else { "未知" }
            $磁盘信息 = @{
                "型号" = $磁盘.Model
                "接口类型" = $磁盘.InterfaceType
                "容量" = $磁盘大小
                "分区" = @()
            }
            
            $分区 = Get-CimAssociatedInstance -InputObject $磁盘 -ResultClassName Win32_DiskPartition
            foreach ($分区项 in $分区) {
                $逻辑磁盘 | Where-Object { $_.DeviceID -eq $分区项.DeviceID } | ForEach-Object {
                    $分区信息 = @{
                        "盘符" = $_.DeviceID
                        "文件系统" = $_.FileSystem
                        "总大小" = if ($_.Size) { "$([math]::Round($_.Size / 1GB, 2)) GB" } else { "未知" }
                        "可用空间" = if ($_.FreeSpace) { "$([math]::Round($_.FreeSpace / 1GB, 2)) GB" } else { "未知" }
                    }
                    $磁盘信息["分区"] += $分区信息
                }
            }
            $磁盘列表 += $磁盘信息
            写入项目 "磁盘$i" "$($磁盘信息.型号) ($磁盘大小)"
            写入项目 "接口类型" $磁盘信息.接口类型
            $i++
        }
        $硬件数据["磁盘"] = $磁盘列表
    }
    catch {
        Write-Host "  获取磁盘信息失败: $_" -ForegroundColor Red
    }
    
    $Script:报告数据["硬件资产"] = $硬件数据
    return ,$硬件数据
}

function 获取系统状态 {
    写入区域标题 "系统运行状态"
    
    $状态数据 = @{}
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $最后启动时间 = $os.LastBootUpTime
        $运行时长 = (Get-Date) - $最后启动时间
        $运行时长字符串 = 获取时间间隔字符串 -时间间隔 $运行时长
        
        $启动信息 = @{
            "最后启动时间" = $最后启动时间.ToString("yyyy-MM-dd HH:mm:ss")
            "运行时长" = $运行时长字符串
        }
        $状态数据["开机信息"] = $启动信息
        
        Write-Host ""
        Write-Host "【开机信息】" -ForegroundColor Yellow
        写入项目 "最后启动时间" $启动信息.最后启动时间
        写入项目 "系统已运行" $启动信息.运行时长
    }
    catch {
        Write-Host "  获取开机信息失败: $_" -ForegroundColor Red
    }
    
    try {
        $CPU使用率 = Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average | Select-Object -ExpandProperty Average
        $CPU信息 = @{
            "当前使用率" = "$([math]::Round($CPU使用率, 2)) %"
        }
        $状态数据["CPU状态"] = $CPU信息
        
        Write-Host ""
        Write-Host "【CPU状态】" -ForegroundColor Yellow
        写入项目 "当前使用率" $CPU信息.当前使用率
    }
    catch {
        Write-Host "  获取CPU使用率失败: $_" -ForegroundColor Red
    }
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $总可见内存 = $os.TotalVisibleMemorySize * 1KB
        $可用物理内存 = $os.FreePhysicalMemory * 1KB
        $已用内存 = $总可见内存 - $可用物理内存
        $内存使用率 = [math]::Round(($已用内存 / $总可见内存) * 100, 2)
        
        $内存状态 = @{
            "总内存" = 转换为可读大小 -字节数 $总可见内存
            "已使用" = 转换为可读大小 -字节数 $已用内存
            "可用" = 转换为可读大小 -字节数 $可用物理内存
            "使用率" = "$内存使用率 %"
        }
        $状态数据["内存状态"] = $内存状态
        
        Write-Host ""
        Write-Host "【内存状态】" -ForegroundColor Yellow
        写入项目 "总内存" $内存状态.总内存
        写入项目 "已使用" $内存状态.已使用
        写入项目 "可用" $内存状态.可用
        写入项目 "使用率" $内存状态.使用率
    }
    catch {
        Write-Host "  获取内存状态失败: $_" -ForegroundColor Red
    }
    
    try {
        $逻辑磁盘 = Get-CimInstance Win32_LogicalDisk | Where-Object { $_.DriveType -eq 3 }
        $磁盘状态列表 = @()
        Write-Host ""
        Write-Host "【磁盘空间】" -ForegroundColor Yellow
        foreach ($磁盘 in $逻辑磁盘) {
            if ($磁盘.Size -and $磁盘.FreeSpace) {
                $总大小 = 转换为可读大小 -字节数 $磁盘.Size
                $可用空间 = 转换为可读大小 -字节数 $磁盘.FreeSpace
                $已用空间 = 转换为可读大小 -字节数 ($磁盘.Size - $磁盘.FreeSpace)
                $使用率 = [math]::Round((($磁盘.Size - $磁盘.FreeSpace) / $磁盘.Size) * 100, 2)
                
                $磁盘状态 = @{
                    "盘符" = $磁盘.DeviceID
                    "卷标" = $磁盘.VolumeName
                    "总容量" = $总大小
                    "已使用" = $已用空间
                    "可用" = $可用空间
                    "使用率" = "$使用率 %"
                }
                $磁盘状态列表 += $磁盘状态
                
                写入项目 "盘符 $($磁盘.DeviceID)" "卷标: $($磁盘.VolumeName), 总容量: $总大小, 可用: $可用空间, 使用率: $使用率 %"
            }
        }
        $状态数据["磁盘空间"] = $磁盘状态列表
    }
    catch {
        Write-Host "  获取磁盘空间失败: $_" -ForegroundColor Red
    }
    
    try {
        $网络适配器 = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -eq $true }
        $网络状态列表 = @()
        Write-Host ""
        Write-Host "【网络连接状态】" -ForegroundColor Yellow
        foreach ($适配器 in $网络适配器) {
            $适配器状态 = @{
                "描述" = $适配器.Description
                "IP地址" = $适配器.IPAddress -join ", "
                "子网掩码" = $适配器.IPSubnet -join ", "
                "网关" = if ($适配器.DefaultIPGateway) { $适配器.DefaultIPGateway -join ", " } else { "无" }
                "DNS服务器" = if ($适配器.DNSServerSearchOrder) { $适配器.DNSServerSearchOrder -join ", " } else { "无" }
                "DHCP启用" = if ($适配器.DHCPEnabled) { "是" } else { "否" }
            }
            $网络状态列表 += $适配器状态
            
            写入项目 "网卡" $适配器状态.描述
            写入项目 "IP地址" $适配器状态.IP地址
            写入项目 "网关" $适配器状态.网关
            写入项目 "DHCP" $适配器状态.DHCP启用
        }
        $状态数据["网络状态"] = $网络状态列表
    }
    catch {
        Write-Host "  获取网络状态失败: $_" -ForegroundColor Red
    }
    
    $Script:报告数据["系统状态"] = $状态数据
    return ,$状态数据
}

function 获取用户配置 {
    写入区域标题 "用户环境配置"
    
    $用户配置数据 = @{}
    
    try {
        $环境变量 = Get-ChildItem Env: | Select-Object Name, Value
        $环境变量列表 = @{}
        Write-Host ""
        Write-Host "【系统环境变量】" -ForegroundColor Yellow
        foreach ($env in $环境变量) {
            $环境变量列表[$env.Name] = $env.Value
            写入项目 $env.Name $env.Value
        }
        $用户配置数据["环境变量"] = $环境变量列表
    }
    catch {
        Write-Host "  获取环境变量失败: $_" -ForegroundColor Red
    }
    
    try {
        $启动项 = Get-CimInstance Win32_StartupCommand | Select-Object Name, Command, Location, User
        $启动项列表 = @()
        Write-Host ""
        Write-Host "【开机启动项】" -ForegroundColor Yellow
        if ($启动项.Count -gt 0) {
            foreach ($项 in $启动项) {
                $启动项信息 = @{
                    "名称" = $项.Name
                    "命令" = $项.Command
                    "位置" = $项.Location
                    "用户" = $项.User
                }
                $启动项列表 += $启动项信息
                写入项目 $项.Name "命令: $($项.Command)"
            }
        }
        else {
            Write-Host "  无开机启动项" -ForegroundColor Gray
        }
        $用户配置数据["开机启动项"] = $启动项列表
    }
    catch {
        Write-Host "  获取开机启动项失败: $_" -ForegroundColor Red
    }
    
    try {
        $计划任务 = Get-ScheduledTask | Where-Object { $_.State -eq 'Ready' -or $_.State -eq 'Running' }
        $任务列表 = @()
        Write-Host ""
        Write-Host "【计划任务】" -ForegroundColor Yellow
        if ($计划任务.Count -gt 0) {
            foreach ($任务 in $计划任务 | Select-Object -First 20) {
                $任务信息 = @{
                    "任务名称" = $任务.TaskName
                    "路径" = $任务.TaskPath
                    "状态" = $任务.State
                    "上次运行时间" = if ($任务.LastRunTime) { $任务.LastRunTime.ToString("yyyy-MM-dd HH:mm:ss") } else { "从未运行" }
                    "下次运行时间" = if ($任务.NextRunTime) { $任务.NextRunTime.ToString("yyyy-MM-dd HH:mm:ss") } else { "无" }
                }
                $任务列表 += $任务信息
                写入项目 $任务.TaskName "状态: $($任务.State), 上次运行: $($任务信息.上次运行时间)"
            }
            if ($计划任务.Count -gt 20) {
                Write-Host "  ... 还有 $($计划任务.Count - 20) 更多任务未显示" -ForegroundColor Gray
            }
        }
        else {
            Write-Host "  无活动的计划任务" -ForegroundColor Gray
        }
        $用户配置数据["计划任务"] = $任务列表
    }
    catch {
        Write-Host "  获取计划任务失败: $_" -ForegroundColor Red
    }
    
    try {
        $网络适配器 = Get-NetAdapter | Where-Object { $_.Status -eq 'Up' }
        $适配器列表 = @()
        Write-Host ""
        Write-Host "【网络适配器配置】" -ForegroundColor Yellow
        foreach ($适配器 in $网络适配器) {
            $适配器信息 = @{
                "名称" = $适配器.Name
                "描述" = $适配器.InterfaceDescription
                "状态" = $适配器.Status
                "Mac地址" = $适配器.MacAddress
                "速度" = $适配器.LinkSpeed
                "MTU" = $适配器.MtuSize
            }
            $适配器列表 += $适配器信息
            写入项目 $适配器信息.名称 "描述: $($适配器信息.描述), 速度: $($适配器信息.速度)"
        }
        $用户配置数据["网络适配器"] = $适配器列表
    }
    catch {
        Write-Host "  获取网络适配器失败: $_" -ForegroundColor Red
    }
    
    $Script:报告数据["用户配置"] = $用户配置数据
    return ,$用户配置数据
}

function 获取服务状态 {
    写入区域标题 "系统服务状态"
    
    $服务数据 = @{}
    
    try {
        $关键服务列表 = @(
            "wuauserv",      # Windows Update
            "bits",          # Background Intelligent Transfer Service
            "wuauserv",      # Windows Update
            "TermService",   # Remote Desktop Services
            "LanmanServer",  # Server
            "LanmanWorkstation", # Workstation
            "Dhcp",          # DHCP Client
            "Dnscache",      # DNS Client
            "RpcSs",         # Remote Procedure Call (RPC)
            "SamSs",         # Security Accounts Manager
            "Schedule",      # Task Scheduler
            "EventLog",      # Windows Event Log
            "Spooler",       # Print Spooler
            "Winmgmt",       # Windows Management Instrumentation
            "PlugPlay",      # Plug and Play
            "Power",         # Power
            "Themes",        # Themes
            "AudioSrv",      # Windows Audio
            "gpsvc",         # Group Policy Client
            "nlasvc",        # Network Location Awareness
            "netprofm",      # Network List Service
            "W32Time"        # Windows Time
        )
        
        $服务列表 = Get-CimInstance Win32_Service | Where-Object { $关键服务列表 -contains $_.Name -or $_.StartMode -eq "Auto" }
        $服务信息列表 = @()
        
        Write-Host ""
        Write-Host "【关键系统服务状态】" -ForegroundColor Yellow
        Write-Host ""
        
        foreach ($服务 in $服务列表) {
            $状态映射 = @{
                "Running" = "正在运行"
                "Stopped" = "已停止"
                "Paused" = "已暂停"
                "Start Pending" = "正在启动"
                "Stop Pending" = "正在停止"
                "Continue Pending" = "正在继续"
                "Pause Pending" = "正在暂停"
            }
            
            $启动类型映射 = @{
                "Auto" = "自动"
                "Manual" = "手动"
                "Disabled" = "已禁用"
                "Boot" = "启动"
                "System" = "系统"
            }
            
            $中文状态 = if ($状态映射.ContainsKey($服务.State)) { $状态映射[$服务.State] } else { $服务.State }
            $中文启动类型 = if ($启动类型映射.ContainsKey($服务.StartMode)) { $启动类型映射[$服务.StartMode] } else { $服务.StartMode }
            
            $服务信息 = @{
                "服务名称" = $服务.Name
                "显示名称" = $服务.DisplayName
                "运行状态" = $中文状态
                "启动类型" = $中文启动类型
                "进程ID" = $服务.ProcessId
                "路径" = $服务.PathName
            }
            $服务信息列表 += $服务信息
            
            $状态颜色 = if ($服务.State -eq "Running") { [ConsoleColor]::Green } else { [ConsoleColor]::Red }
            写入项目 $服务.DisplayName "状态: $中文状态, 启动类型: $中文启动类型, PID: $($服务.ProcessId)" $状态颜色
        }
        
        $服务数据["服务列表"] = $服务信息列表
        $服务数据["统计"] = @{
            "服务总数" = $服务列表.Count
            "正在运行" = ($服务列表 | Where-Object { $_.State -eq "Running" }).Count
            "已停止" = ($服务列表 | Where-Object { $_.State -ne "Running" }).Count
        }
        
        Write-Host ""
        写入项目 "服务总数" $服务数据["统计"].服务总数
        写入项目 "正在运行" $服务数据["统计"].正在运行
        写入项目 "已停止" $服务数据["统计"].已停止
    }
    catch {
        Write-Host "  获取服务状态失败: $_" -ForegroundColor Red
    }
    
    $Script:报告数据["服务状态"] = $服务数据
    return ,$服务数据
}

function 生成诊断摘要 {
    写入区域标题 "快速诊断摘要"
    
    $摘要数据 = @{}
    $预警列表 = @()
    $健康评分 = 100
    
    Write-Host ""
    Write-Host "【系统健康度评估】" -ForegroundColor Yellow
    Write-Host ""
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $最后启动时间 = $os.LastBootUpTime
        $运行时长 = (Get-Date) - $最后启动时间
        
        if ($运行时长.Days -gt 7) {
            $预警列表 += "系统已连续运行超过7天，建议适时重启"
            $健康评分 -= 5
        }
    }
    catch {}
    
    try {
        $CPU使用率 = Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average | Select-Object -ExpandProperty Average
        if ($CPU使用率 -gt 80) {
            $预警列表 += "CPU使用率过高 ($([math]::Round($CPU使用率, 2))%)，系统可能存在性能瓶颈"
            $健康评分 -= 15
        }
        elseif ($CPU使用率 -gt 60) {
            $预警列表 += "CPU使用率较高 ($([math]::Round($CPU使用率, 2))%)"
            $健康评分 -= 5
        }
        $摘要数据["CPU使用率"] = "$([math]::Round($CPU使用率, 2)) %"
    }
    catch {
        $摘要数据["CPU使用率"] = "获取失败"
    }
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $总可见内存 = $os.TotalVisibleMemorySize * 1KB
        $可用物理内存 = $os.FreePhysicalMemory * 1KB
        $已用内存 = $总可见内存 - $可用物理内存
        $内存使用率 = [math]::Round(($已用内存 / $总可见内存) * 100, 2)
        
        if ($内存使用率 -gt 85) {
            $预警列表 += "内存使用率过高 ($内存使用率%)，建议关闭不必要的程序"
            $健康评分 -= 20
        }
        elseif ($内存使用率 -gt 70) {
            $预警列表 += "内存使用率较高 ($内存使用率%)"
            $健康评分 -= 8
        }
        $摘要数据["内存使用率"] = "$内存使用率 %"
        $摘要数据["可用内存"] = 转换为可读大小 -字节数 $可用物理内存
    }
    catch {
        $摘要数据["内存使用率"] = "获取失败"
    }
    
    try {
        $逻辑磁盘 = Get-CimInstance Win32_LogicalDisk | Where-Object { $_.DriveType -eq 3 }
        $磁盘预警列表 = @()
        foreach ($磁盘 in $逻辑磁盘) {
            if ($磁盘.Size -and $磁盘.FreeSpace) {
                $可用空间百分比 = [math]::Round(($磁盘.FreeSpace / $磁盘.Size) * 100, 2)
                if ($可用空间百分比 -lt 10) {
                    $磁盘预警列表 += "$($磁盘.DeviceID) 磁盘空间严重不足 (剩余: $可用空间百分比%)"
                    $健康评分 -= 20
                }
                elseif ($可用空间百分比 -lt 20) {
                    $磁盘预警列表 += "$($磁盘.DeviceID) 磁盘空间不足 (剩余: $可用空间百分比%)"
                    $健康评分 -= 10
                }
            }
        }
        $预警列表 += $磁盘预警列表
        $摘要数据["磁盘检查"] = if ($磁盘预警列表.Count -gt 0) { "存在问题" } else { "正常" }
    }
    catch {
        $摘要数据["磁盘检查"] = "获取失败"
    }
    
    try {
        $服务列表 = Get-CimInstance Win32_Service | Where-Object { $_.StartMode -eq "Auto" -and $_.State -ne "Running" }
        if ($服务列表.Count -gt 0) {
            $预警列表 += "有 $($服务列表.Count) 个自动启动服务未正常运行"
            $健康评分 -= [math]::Min($服务列表.Count * 3, 15)
        }
        $摘要数据["服务状态"] = if ($服务列表.Count -gt 0) { "$($服务列表.Count) 个服务异常" } else { "全部正常" }
    }
    catch {
        $摘要数据["服务状态"] = "获取失败"
    }
    
    $健康状态 = if ($健康评分 -ge 90) { "优秀" }
                elseif ($健康评分 -ge 75) { "良好" }
                elseif ($健康评分 -ge 60) { "一般" }
                elseif ($健康评分 -ge 40) { "较差" }
                else { "危险" }
    
    $健康颜色 = if ($健康评分 -ge 75) { [ConsoleColor]::Green }
                elseif ($健康评分 -ge 60) { [ConsoleColor]::Yellow }
                else { [ConsoleColor]::Red }
    
    写入项目 "健康评分" "$健康评分 / 100" $健康颜色
    写入项目 "健康状态" $健康状态 $健康颜色
    
    if ($预警列表.Count -gt 0) {
        Write-Host ""
        Write-Host "【预警信息】" -ForegroundColor Red
        Write-Host ""
        foreach ($预警 in $预警列表) {
            Write-Host "  ⚠️  $预警" -ForegroundColor Yellow
        }
    }
    else {
        Write-Host ""
        Write-Host "  ✅  系统状态良好，未发现明显问题" -ForegroundColor Green
    }
    
    Write-Host ""
    Write-Host "【关键指标汇总】" -ForegroundColor Yellow
    Write-Host ""
    foreach ($项 in $摘要数据.Keys) {
        写入项目 $项 $摘要数据[$项]
    }
    
    $摘要数据["健康评分"] = $健康评分
    $摘要数据["健康状态"] = $健康状态
    $摘要数据["预警信息"] = $预警列表
    
    $Script:报告数据["诊断摘要"] = $摘要数据
    return ,$摘要数据
}

function 格式化复杂对象 {
    param([object]$对象, [int]$缩进级别 = 0)
    
    $缩进 = "  " * $缩进级别
    $结果 = @()
    
    if ($对象 -is [Hashtable] -or $对象 -is [System.Collections.Specialized.OrderedDictionary]) {
        foreach ($键 in $对象.Keys) {
            $值 = $对象[$键]
            if ($值 -is [Hashtable] -or $值 -is [System.Collections.Specialized.OrderedDictionary] -or $值 -is [Array] -or $值 -is [System.Collections.ArrayList]) {
                $结果 += "$缩进$键 :"
                $结果 += 格式化复杂对象 -对象 $值 -缩进级别 ($缩进级别 + 1)
            }
            else {
                $结果 += "$缩进$键 : $值"
            }
        }
    }
    elseif ($对象 -is [Array] -or $对象 -is [System.Collections.ArrayList]) {
        for ($i = 0; $i -lt $对象.Count; $i++) {
            $项 = $对象[$i]
            if ($项 -is [Hashtable] -or $项 -is [System.Collections.Specialized.OrderedDictionary] -or $项 -is [Array] -or $项 -is [System.Collections.ArrayList]) {
                $结果 += "$缩进[$i] :"
                $结果 += 格式化复杂对象 -对象 $项 -缩进级别 ($缩进级别 + 1)
            }
            else {
                $结果 += "$缩进[$i] : $项"
            }
        }
    }
    else {
        $结果 += "$缩进$对象"
    }
    
    return $结果
}

function 导出报告 {
    param(
        [Parameter(Mandatory = $true)]
        [string]$格式,
        [Parameter(Mandatory = $true)]
        [string]$路径
    )
    
    $时间戳 = Get-Date -Format "yyyyMMdd_HHmmss"
    $完整路径 = "$路径`_$时间戳"
    
    switch ($格式.ToUpper()) {
        "JSON" {
            $json路径 = "$完整路径.json"
            $Script:报告数据 | ConvertTo-Json -Depth 10 | Out-File -FilePath $json路径 -Encoding utf8
            Write-Host ""
            Write-Host "报告已导出到: $json路径" -ForegroundColor Green
        }
        "CSV" {
            $csv路径 = "$完整路径.csv"
            $csv数据 = @()
            foreach ($类别 in $Script:报告数据.Keys) {
                foreach ($项 in $Script:报告数据[$类别].Keys) {
                    $值 = $Script:报告数据[$类别][$项]
                    if ($值 -is [Hashtable] -or $值 -is [System.Collections.Specialized.OrderedDictionary] -or $值 -is [Array] -or $值 -is [System.Collections.ArrayList]) {
                        $格式化值 = (格式化复杂对象 -对象 $值 -缩进级别 0) -join "; "
                    }
                    else {
                        $格式化值 = [string]$值
                    }
                    $csv数据 += [PSCustomObject]@{
                        "类别" = $类别
                        "项目" = $项
                        "值" = $格式化值
                    }
                }
            }
            $csv数据 | Export-Csv -Path $csv路径 -Encoding utf8 -NoTypeInformation
            Write-Host ""
            Write-Host "报告已导出到: $csv路径" -ForegroundColor Green
        }
        "TXT" {
            $txt路径 = "$完整路径.txt"
            $输出 = @()
            $输出 += "=" * 60
            $输出 += "系统信息采集报告"
            $输出 += "生成时间: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")"
            $输出 += "=" * 60
            $输出 += ""
            
            foreach ($类别 in $Script:报告数据.Keys) {
                $输出 += "[$类别]"
                foreach ($项 in $Script:报告数据[$类别].Keys) {
                    $值 = $Script:报告数据[$类别][$项]
                    if ($值 -is [Hashtable] -or $值 -is [System.Collections.Specialized.OrderedDictionary] -or $值 -is [Array] -or $值 -is [System.Collections.ArrayList]) {
                        $输出 += "  $项 :"
                        $输出 += 格式化复杂对象 -对象 $值 -缩进级别 2
                    }
                    else {
                        $输出 += "  $项 : $值"
                    }
                }
                $输出 += ""
            }
            $输出 | Out-File -FilePath $txt路径 -Encoding utf8
            Write-Host ""
            Write-Host "报告已导出到: $txt路径" -ForegroundColor Green
        }
        default {
            Write-Host "不支持的导出格式: $格式" -ForegroundColor Red
        }
    }
}

function 显示菜单 {
    Clear-Host
    Write-Host "=" * 60 -ForegroundColor Cyan
    Write-Host "        系统信息采集工具 v$脚本版本" -ForegroundColor White
    Write-Host "=" * 60 -ForegroundColor Cyan
    Write-Host ""
    Write-Host "请选择要执行的操作:" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "1. 采集硬件资产信息"
    Write-Host "2. 采集系统运行状态"
    Write-Host "3. 采集用户环境配置"
    Write-Host "4. 采集系统服务状态"
    Write-Host "5. 生成快速诊断摘要"
    Write-Host "6. 采集全部信息"
    Write-Host "7. 设置导出格式 (当前: $导出格式)"
    Write-Host "8. 导出报告"
    Write-Host "9. 退出"
    Write-Host ""
    Write-Host "请输入选项 (1-9): " -NoNewline
}

if ($硬件信息 -or $系统状态 -or $用户配置 -or $服务状态 -or $诊断摘要 -or $全部信息) {
    if ($硬件信息) { $null = 获取硬件信息 }
    if ($系统状态) { $null = 获取系统状态 }
    if ($用户配置) { $null = 获取用户配置 }
    if ($服务状态) { $null = 获取服务状态 }
    if ($诊断摘要) { $null = 生成诊断摘要 }
    if ($全部信息) {
        $null = 获取硬件信息
        $null = 获取系统状态
        $null = 获取用户配置
        $null = 获取服务状态
        $null = 生成诊断摘要
    }
    
    if ($导出格式 -and $Script:报告数据.Count -gt 0) {
        导出报告 -格式 $导出格式 -路径 $输出路径
    }
}
else {
    do {
        显示菜单
        $选择 = Read-Host
        switch ($选择) {
            '1' {
                $null = 获取硬件信息
                Read-Host "按 Enter 继续..."
            }
            '2' {
                $null = 获取系统状态
                Read-Host "按 Enter 继续..."
            }
            '3' {
                $null = 获取用户配置
                Read-Host "按 Enter 继续..."
            }
            '4' {
                $null = 获取服务状态
                Read-Host "按 Enter 继续..."
            }
            '5' {
                $null = 生成诊断摘要
                Read-Host "按 Enter 继续..."
            }
            '6' {
                $null = 获取硬件信息
                $null = 获取系统状态
                $null = 获取用户配置
                $null = 获取服务状态
                $null = 生成诊断摘要
                Read-Host "按 Enter 继续..."
            }
            '7' {
                Write-Host ""
                Write-Host "请选择导出格式 (JSON/CSV/TXT): " -NoNewline
                $导出格式 = Read-Host
                Write-Host "导出格式已设置为: $导出格式" -ForegroundColor Green
                Read-Host "按 Enter 继续..."
            }
            '8' {
                if ($Script:报告数据.Count -gt 0) {
                    导出报告 -格式 $导出格式 -路径 $输出路径
                }
                else {
                    Write-Host "请先采集数据" -ForegroundColor Red
                }
                Read-Host "按 Enter 继续..."
            }
            '9' {
                Write-Host "正在退出..." -ForegroundColor Cyan
                exit
            }
            default {
                Write-Host "无效选项，请重新输入" -ForegroundColor Red
                Read-Host "按 Enter 继续..."
            }
        }
    } while ($true)
}
