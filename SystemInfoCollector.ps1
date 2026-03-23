<#
.SYNOPSIS
System Information Collector - Command-line tool for collecting hardware assets, system status and user configuration
.DESCRIPTION
Features:
1. Hardware Asset Collection - CPU, Memory, Motherboard, GPU, Disk Information
2. System Status Monitoring - Uptime, CPU Usage, Memory Usage, Disk Space, Network Status
3. User Configuration Export - Environment Variables, Startup Items, Scheduled Tasks, Network Adapters
4. Support exporting to JSON, CSV, TXT formats
#>

param(
    [Parameter(Mandatory = $false)]
    [switch]$Hardware,
    
    [Parameter(Mandatory = $false)]
    [switch]$SystemStatus,
    
    [Parameter(Mandatory = $false)]
    [switch]$UserConfig,
    
    [Parameter(Mandatory = $false)]
    [switch]$All,
    
    [Parameter(Mandatory = $false)]
    [string]$ExportFormat = "TXT",
    
    [Parameter(Mandatory = $false)]
    [string]$OutputPath = ".\SystemInfo_Report"
)

$Script:ScriptVersion = "1.0.0"
$Script:ReportData = @{}

function Convert-ToReadableSize {
    param([double]$SizeInBytes)
    $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    $unitIndex = 0
    while ($SizeInBytes -ge 1024 -and $unitIndex -lt $units.Count - 1) {
        $SizeInBytes /= 1024
        $unitIndex++
    }
    return [string]::Format("{0:N2} {1}", $SizeInBytes, $units[$unitIndex])
}

function Get-TimeSpanString {
    param([TimeSpan]$TimeSpan)
    $parts = @()
    if ($TimeSpan.Days -gt 0) { $parts += "$($TimeSpan.Days) days" }
    if ($TimeSpan.Hours -gt 0) { $parts += "$($TimeSpan.Hours) hours" }
    if ($TimeSpan.Minutes -gt 0) { $parts += "$($TimeSpan.Minutes) mins" }
    if ($TimeSpan.Seconds -gt 0) { $parts += "$($TimeSpan.Seconds) secs" }
    return $parts -join " "
}

function Write-SectionHeader {
    param([string]$Title)
    $line = "=" * 60
    Write-Host ""
    Write-Host $line -ForegroundColor Cyan
    Write-Host "  $Title" -ForegroundColor White
    Write-Host $line -ForegroundColor Cyan
}

function Write-Item {
    param([string]$Name, [string]$Value, [ConsoleColor]$Color = [ConsoleColor]::Gray)
    Write-Host ("  {0,-25} : {1}" -f $Name, $Value) -ForegroundColor $Color
}

function Get-HardwareInfo {
    Write-SectionHeader "Hardware Information"
    
    $hardwareData = @{}
    
    try {
        $cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
        $cpuInfo = @{
            "Model" = $cpu.Name
            "Cores" = $cpu.NumberOfCores
            "Threads" = $cpu.NumberOfLogicalProcessors
            "MaxClockSpeed" = "$($cpu.MaxClockSpeed) MHz"
            "Manufacturer" = $cpu.Manufacturer
        }
        $hardwareData["CPU"] = $cpuInfo
        
        Write-Host ""
        Write-Host "[ Processor Information ]" -ForegroundColor Yellow
        Write-Item "Model" $cpuInfo.Model
        Write-Item "Cores/Threads" "$($cpuInfo.Cores) cores / $($cpuInfo.Threads) threads"
        Write-Item "Max Clock Speed" $cpuInfo.MaxClockSpeed
        Write-Item "Manufacturer" $cpuInfo.Manufacturer
    }
    catch {
        Write-Host "  Failed to get CPU info: $_" -ForegroundColor Red
    }
    
    try {
        $totalMemory = Get-CimInstance Win32_ComputerSystem | Select-Object -ExpandProperty TotalPhysicalMemory
        $memoryModules = Get-CimInstance Win32_PhysicalMemory
        $totalMemoryGB = [math]::Round($totalMemory / 1GB, 2)
        
        $memoryInfo = @{
            "TotalCapacity" = "$totalMemoryGB GB"
            "ModuleCount" = $memoryModules.Count
            "Modules" = @()
        }
        
        foreach ($module in $memoryModules) {
            $moduleInfo = @{
                "Location" = $module.DeviceLocator
                "Capacity" = "$([math]::Round($module.Capacity / 1GB, 2)) GB"
                "Speed" = "$($module.Speed) MHz"
                "PartNumber" = $module.PartNumber.Trim()
            }
            $memoryInfo["Modules"] += $moduleInfo
        }
        $hardwareData["Memory"] = $memoryInfo
        
        Write-Host ""
        Write-Host "[ Memory Information ]" -ForegroundColor Yellow
        Write-Item "Total Capacity" $memoryInfo.TotalCapacity
        Write-Item "Module Count" $memoryInfo.ModuleCount
        $i = 1
        foreach ($module in $memoryModules) {
            Write-Item "Module $i" "Location: $($module.DeviceLocator), Capacity: $([math]::Round($module.Capacity / 1GB, 2)) GB, Speed: $($module.Speed) MHz"
            $i++
        }
    }
    catch {
        Write-Host "  Failed to get memory info: $_" -ForegroundColor Red
    }
    
    try {
        $baseboard = Get-CimInstance Win32_BaseBoard
        $baseboardInfo = @{
            "Manufacturer" = $baseboard.Manufacturer
            "Model" = $baseboard.Product
            "Version" = $baseboard.Version
            "SerialNumber" = $baseboard.SerialNumber
        }
        $hardwareData["Motherboard"] = $baseboardInfo
        
        Write-Host ""
        Write-Host "[ Motherboard Information ]" -ForegroundColor Yellow
        Write-Item "Manufacturer" $baseboardInfo.Manufacturer
        Write-Item "Model" $baseboardInfo.Model
        Write-Item "Version" $baseboardInfo.Version
        Write-Item "Serial Number" $baseboardInfo.SerialNumber
    }
    catch {
        Write-Host "  Failed to get motherboard info: $_" -ForegroundColor Red
    }
    
    try {
        $videoControllers = Get-CimInstance Win32_VideoController
        $gpuList = @()
        Write-Host ""
        Write-Host "[ Graphics Card Information ]" -ForegroundColor Yellow
        $i = 1
        foreach ($gpu in $videoControllers) {
            $gpuInfo = @{
                "Model" = $gpu.Name
                "VRAM" = if ($gpu.AdapterRAM) { "$([math]::Round($gpu.AdapterRAM / 1GB, 2)) GB" } else { "Unknown" }
                "Resolution" = if ($gpu.CurrentHorizontalResolution) { "$($gpu.CurrentHorizontalResolution) x $($gpu.CurrentVerticalResolution)" } else { "Unknown" }
                "DriverVersion" = $gpu.DriverVersion
            }
            $gpuList += $gpuInfo
            Write-Item "GPU $i" $gpuInfo.Model
            Write-Item "VRAM" $gpuInfo.VRAM
            Write-Item "Current Resolution" $gpuInfo.Resolution
            $i++
        }
        $hardwareData["GPU"] = $gpuList
    }
    catch {
        Write-Host "  Failed to get GPU info: $_" -ForegroundColor Red
    }
    
    try {
        $diskDrives = Get-CimInstance Win32_DiskDrive
        $logicalDisks = Get-CimInstance Win32_LogicalDisk
        $diskList = @()
        Write-Host ""
        Write-Host "[ Disk Information ]" -ForegroundColor Yellow
        $i = 1
        foreach ($disk in $diskDrives) {
            $diskSize = if ($disk.Size) { "$([math]::Round($disk.Size / 1GB, 2)) GB" } else { "Unknown" }
            $diskInfo = @{
                "Model" = $disk.Model
                "InterfaceType" = $disk.InterfaceType
                "Capacity" = $diskSize
                "Partitions" = @()
            }
            
            $partitions = Get-CimAssociatedInstance -InputObject $disk -ResultClassName Win32_DiskPartition
            foreach ($partition in $partitions) {
                $logicalDisks | Where-Object { $_.DeviceID -eq $partition.DeviceID } | ForEach-Object {
                    $partitionInfo = @{
                        "DriveLetter" = $_.DeviceID
                        "FileSystem" = $_.FileSystem
                        "TotalSize" = if ($_.Size) { "$([math]::Round($_.Size / 1GB, 2)) GB" } else { "Unknown" }
                        "FreeSpace" = if ($_.FreeSpace) { "$([math]::Round($_.FreeSpace / 1GB, 2)) GB" } else { "Unknown" }
                    }
                    $diskInfo["Partitions"] += $partitionInfo
                }
            }
            $diskList += $diskInfo
            Write-Item "Disk $i" "$($diskInfo.Model) ($diskSize)"
            Write-Item "Interface Type" $diskInfo.InterfaceType
            $i++
        }
        $hardwareData["Disks"] = $diskList
    }
    catch {
        Write-Host "  Failed to get disk info: $_" -ForegroundColor Red
    }
    
    $Script:ReportData["Hardware"] = $hardwareData
    return $hardwareData
}

function Get-SystemStatus {
    Write-SectionHeader "System Status"
    
    $statusData = @{}
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $lastBootUpTime = $os.LastBootUpTime
        $uptime = (Get-Date) - $lastBootUpTime
        $uptimeString = Get-TimeSpanString -TimeSpan $uptime
        
        $uptimeInfo = @{
            "LastBootTime" = $lastBootUpTime.ToString("yyyy-MM-dd HH:mm:ss")
            "Uptime" = $uptimeString
        }
        $statusData["BootInfo"] = $uptimeInfo
        
        Write-Host ""
        Write-Host "[ Boot Information ]" -ForegroundColor Yellow
        Write-Item "Last Boot Time" $uptimeInfo.LastBootTime
        Write-Item "System Uptime" $uptimeInfo.Uptime
    }
    catch {
        Write-Host "  Failed to get boot info: $_" -ForegroundColor Red
    }
    
    try {
        $cpuUsage = Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average | Select-Object -ExpandProperty Average
        $cpuUsageInfo = @{
            "CurrentUsage" = "$([math]::Round($cpuUsage, 2)) %"
        }
        $statusData["CPU"] = $cpuUsageInfo
        
        Write-Host ""
        Write-Host "[ CPU Status ]" -ForegroundColor Yellow
        Write-Item "Current Usage" $cpuUsageInfo.CurrentUsage
    }
    catch {
        Write-Host "  Failed to get CPU usage: $_" -ForegroundColor Red
    }
    
    try {
        $os = Get-CimInstance Win32_OperatingSystem
        $totalVisibleMemory = $os.TotalVisibleMemorySize * 1KB
        $freePhysicalMemory = $os.FreePhysicalMemory * 1KB
        $usedMemory = $totalVisibleMemory - $freePhysicalMemory
        $memoryUsagePercent = [math]::Round(($usedMemory / $totalVisibleMemory) * 100, 2)
        
        $memoryStatus = @{
            "TotalMemory" = Convert-ToReadableSize -SizeInBytes $totalVisibleMemory
            "UsedMemory" = Convert-ToReadableSize -SizeInBytes $usedMemory
            "FreeMemory" = Convert-ToReadableSize -SizeInBytes $freePhysicalMemory
            "UsagePercent" = "$memoryUsagePercent %"
        }
        $statusData["Memory"] = $memoryStatus
        
        Write-Host ""
        Write-Host "[ Memory Status ]" -ForegroundColor Yellow
        Write-Item "Total Memory" $memoryStatus.TotalMemory
        Write-Item "Used Memory" $memoryStatus.UsedMemory
        Write-Item "Free Memory" $memoryStatus.FreeMemory
        Write-Item "Usage Percent" $memoryStatus.UsagePercent
    }
    catch {
        Write-Host "  Failed to get memory status: $_" -ForegroundColor Red
    }
    
    try {
        $logicalDisks = Get-CimInstance Win32_LogicalDisk | Where-Object { $_.DriveType -eq 3 }
        $diskStatusList = @()
        Write-Host ""
        Write-Host "[ Disk Space ]" -ForegroundColor Yellow
        foreach ($disk in $logicalDisks) {
            if ($disk.Size -and $disk.FreeSpace) {
                $totalSize = Convert-ToReadableSize -SizeInBytes $disk.Size
                $freeSpace = Convert-ToReadableSize -SizeInBytes $disk.FreeSpace
                $usedSpace = Convert-ToReadableSize -SizeInBytes ($disk.Size - $disk.FreeSpace)
                $usagePercent = [math]::Round((($disk.Size - $disk.FreeSpace) / $disk.Size) * 100, 2)
                
                $diskStatus = @{
                    "Drive" = $disk.DeviceID
                    "VolumeName" = $disk.VolumeName
                    "TotalSize" = $totalSize
                    "UsedSpace" = $usedSpace
                    "FreeSpace" = $freeSpace
                    "UsagePercent" = "$usagePercent %"
                }
                $diskStatusList += $diskStatus
                
                Write-Item "Drive $($disk.DeviceID)" "Volume: $($disk.VolumeName), Total: $totalSize, Free: $freeSpace, Usage: $usagePercent %"
            }
        }
        $statusData["DiskSpace"] = $diskStatusList
    }
    catch {
        Write-Host "  Failed to get disk space: $_" -ForegroundColor Red
    }
    
    try {
        $networkAdapters = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -eq $true }
        $networkStatusList = @()
        Write-Host ""
        Write-Host "[ Network Connection Status ]" -ForegroundColor Yellow
        foreach ($adapter in $networkAdapters) {
            $adapterStatus = @{
                "Description" = $adapter.Description
                "IPAddress" = $adapter.IPAddress -join ", "
                "SubnetMask" = $adapter.IPSubnet -join ", "
                "Gateway" = if ($adapter.DefaultIPGateway) { $adapter.DefaultIPGateway -join ", " } else { "None" }
                "DNSServers" = if ($adapter.DNSServerSearchOrder) { $adapter.DNSServerSearchOrder -join ", " } else { "None" }
                "DHCPEnabled" = if ($adapter.DHCPEnabled) { "Yes" } else { "No" }
            }
            $networkStatusList += $adapterStatus
            
            Write-Item "Adapter" $adapterStatus.Description
            Write-Item "IP Address" $adapterStatus.IPAddress
            Write-Item "Gateway" $adapterStatus.Gateway
            Write-Item "DHCP Enabled" $adapterStatus.DHCPEnabled
        }
        $statusData["Network"] = $networkStatusList
    }
    catch {
        Write-Host "  Failed to get network status: $_" -ForegroundColor Red
    }
    
    $Script:ReportData["SystemStatus"] = $statusData
    return $statusData
}

function Get-UserConfig {
    Write-SectionHeader "User Configuration"
    
    $userConfigData = @{}
    
    try {
        $envVars = Get-ChildItem Env: | Select-Object Name, Value
        $envVarList = @{}
        Write-Host ""
        Write-Host "[ System Environment Variables ]" -ForegroundColor Yellow
        foreach ($env in $envVars) {
            $envVarList[$env.Name] = $env.Value
            Write-Item $env.Name $env.Value
        }
        $userConfigData["EnvironmentVariables"] = $envVarList
    }
    catch {
        Write-Host "  Failed to get environment variables: $_" -ForegroundColor Red
    }
    
    try {
        $startupItems = Get-CimInstance Win32_StartupCommand | Select-Object Name, Command, Location, User
        $startupList = @()
        Write-Host ""
        Write-Host "[ Startup Items ]" -ForegroundColor Yellow
        if ($startupItems.Count -gt 0) {
            foreach ($item in $startupItems) {
                $startupInfo = @{
                    "Name" = $item.Name
                    "Command" = $item.Command
                    "Location" = $item.Location
                    "User" = $item.User
                }
                $startupList += $startupInfo
                Write-Item $item.Name "Command: $($item.Command)"
            }
        }
        else {
            Write-Host "  No startup items" -ForegroundColor Gray
        }
        $userConfigData["StartupItems"] = $startupList
    }
    catch {
        Write-Host "  Failed to get startup items: $_" -ForegroundColor Red
    }
    
    try {
        $scheduledTasks = Get-ScheduledTask | Where-Object { $_.State -eq 'Ready' -or $_.State -eq 'Running' }
        $taskList = @()
        Write-Host ""
        Write-Host "[ Scheduled Tasks ]" -ForegroundColor Yellow
        if ($scheduledTasks.Count -gt 0) {
            foreach ($task in $scheduledTasks | Select-Object -First 20) {
                $taskInfo = @{
                    "TaskName" = $task.TaskName
                    "Path" = $task.TaskPath
                    "State" = $task.State
                    "LastRunTime" = if ($task.LastRunTime) { $task.LastRunTime.ToString("yyyy-MM-dd HH:mm:ss") } else { "Never" }
                    "NextRunTime" = if ($task.NextRunTime) { $task.NextRunTime.ToString("yyyy-MM-dd HH:mm:ss") } else { "None" }
                }
                $taskList += $taskInfo
                Write-Item $task.TaskName "State: $($task.State), Last Run: $($taskInfo.LastRunTime)"
            }
            if ($scheduledTasks.Count -gt 20) {
                Write-Host "  ... and $($scheduledTasks.Count - 20) more tasks not shown" -ForegroundColor Gray
            }
        }
        else {
            Write-Host "  No active scheduled tasks" -ForegroundColor Gray
        }
        $userConfigData["ScheduledTasks"] = $taskList
    }
    catch {
        Write-Host "  Failed to get scheduled tasks: $_" -ForegroundColor Red
    }
    
    try {
        $networkAdapters = Get-NetAdapter | Where-Object { $_.Status -eq 'Up' }
        $adapterList = @()
        Write-Host ""
        Write-Host "[ Network Adapter Configuration ]" -ForegroundColor Yellow
        foreach ($adapter in $networkAdapters) {
            $adapterInfo = @{
                "Name" = $adapter.Name
                "Description" = $adapter.InterfaceDescription
                "Status" = $adapter.Status
                "MacAddress" = $adapter.MacAddress
                "LinkSpeed" = $adapter.LinkSpeed
                "MTU" = $adapter.MtuSize
            }
            $adapterList += $adapterInfo
            Write-Item $adapterInfo.Name "Description: $($adapterInfo.Description), Speed: $($adapterInfo.LinkSpeed)"
        }
        $userConfigData["NetworkAdapters"] = $adapterList
    }
    catch {
        Write-Host "  Failed to get network adapters: $_" -ForegroundColor Red
    }
    
    $Script:ReportData["UserConfig"] = $userConfigData
    return $userConfigData
}

function Export-Report {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Format,
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    
    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $fullPath = "$Path`_$timestamp"
    
    switch ($Format.ToUpper()) {
        "JSON" {
            $jsonPath = "$fullPath.json"
            $Script:ReportData | ConvertTo-Json -Depth 10 | Out-File -FilePath $jsonPath -Encoding utf8
            Write-Host ""
            Write-Host "Report exported to: $jsonPath" -ForegroundColor Green
        }
        "CSV" {
            $csvPath = "$fullPath.csv"
            $csvData = @()
            foreach ($category in $Script:ReportData.Keys) {
                foreach ($item in $Script:ReportData[$category].Keys) {
                    $csvData += [PSCustomObject]@{
                        "Category" = $category
                        "Item" = $item
                        "Value" = $Script:ReportData[$category][$item]
                    }
                }
            }
            $csvData | Export-Csv -Path $csvPath -Encoding utf8 -NoTypeInformation
            Write-Host ""
            Write-Host "Report exported to: $csvPath" -ForegroundColor Green
        }
        "TXT" {
            $txtPath = "$fullPath.txt"
            $output = @()
            $output += "=" * 60
            $output += "System Information Collection Report"
            $output += "Generated: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")"
            $output += "=" * 60
            $output += ""
            
            foreach ($category in $Script:ReportData.Keys) {
                $output += "[$category]"
                foreach ($item in $Script:ReportData[$category].Keys) {
                    $output += "  $item : $($Script:ReportData[$category][$item])"
                }
                $output += ""
            }
            $output | Out-File -FilePath $txtPath -Encoding utf8
            Write-Host ""
            Write-Host "Report exported to: $txtPath" -ForegroundColor Green
        }
        default {
            Write-Host "Unsupported export format: $Format" -ForegroundColor Red
        }
    }
}

function Show-Menu {
    Clear-Host
    Write-Host "=" * 60 -ForegroundColor Cyan
    Write-Host "        System Information Collector v$ScriptVersion" -ForegroundColor White
    Write-Host "=" * 60 -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Please select an operation:" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "1. Collect Hardware Information"
    Write-Host "2. Collect System Status"
    Write-Host "3. Collect User Configuration"
    Write-Host "4. Collect All Information"
    Write-Host "5. Set Export Format (Current: $ExportFormat)"
    Write-Host "6. Export Report"
    Write-Host "7. Exit"
    Write-Host ""
    Write-Host "Enter your choice (1-7): " -NoNewline
}

if ($Hardware -or $SystemStatus -or $UserConfig -or $All) {
    if ($Hardware) { Get-HardwareInfo }
    if ($SystemStatus) { Get-SystemStatus }
    if ($UserConfig) { Get-UserConfig }
    if ($All) {
        Get-HardwareInfo
        Get-SystemStatus
        Get-UserConfig
    }
    
    if ($ExportFormat -and $Script:ReportData.Count -gt 0) {
        Export-Report -Format $ExportFormat -Path $OutputPath
    }
}
else {
    do {
        Show-Menu
        $choice = Read-Host
        switch ($choice) {
            '1' {
                Get-HardwareInfo
                Read-Host "Press Enter to continue..."
            }
            '2' {
                Get-SystemStatus
                Read-Host "Press Enter to continue..."
            }
            '3' {
                Get-UserConfig
                Read-Host "Press Enter to continue..."
            }
            '4' {
                Get-HardwareInfo
                Get-SystemStatus
                Get-UserConfig
                Read-Host "Press Enter to continue..."
            }
            '5' {
                Write-Host ""
                Write-Host "Select export format (JSON/CSV/TXT): " -NoNewline
                $ExportFormat = Read-Host
                Write-Host "Export format set to: $ExportFormat" -ForegroundColor Green
                Read-Host "Press Enter to continue..."
            }
            '6' {
                if ($Script:ReportData.Count -gt 0) {
                    Export-Report -Format $ExportFormat -Path $OutputPath
                }
                else {
                    Write-Host "Please collect data first" -ForegroundColor Red
                }
                Read-Host "Press Enter to continue..."
            }
            '7' {
                Write-Host "Exiting..." -ForegroundColor Cyan
                exit
            }
            default {
                Write-Host "Invalid option, please try again" -ForegroundColor Red
                Read-Host "Press Enter to continue..."
            }
        }
    } while ($true)
}
