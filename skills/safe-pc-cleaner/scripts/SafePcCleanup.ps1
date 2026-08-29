[CmdletBinding()]
param(
    [ValidateSet('Scan', 'Clean')]
    [string]$Mode = 'Scan',
    [ValidateSet('RecycleBin', 'UserTemp', 'WindowsTemp', 'WER')]
    [string[]]$Categories = @('RecycleBin', 'UserTemp', 'WindowsTemp', 'WER'),
    [switch]$ConfirmSafeCleanup,
    [int]$MinAgeDays = 7,
    [switch]$AsJson
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($Mode -eq 'Clean' -and -not $ConfirmSafeCleanup) {
    throw '安全停止：清理需要同时提供 -ConfirmSafeCleanup。请先扫描并取得用户对具体类别的明确确认。'
}
if ($MinAgeDays -lt 1) {
    throw '安全停止：MinAgeDays 必须至少为 1，避免删除刚生成的临时文件。'
}

$cutoff = (Get-Date).AddDays(-$MinAgeDays)
$tempTargets = @{
    UserTemp = $env:TEMP
    WindowsTemp = Join-Path $env:WINDIR 'Temp'
    WER = Join-Path $env:ProgramData 'Microsoft\Windows\WER'
}

function Get-OldFiles {
    param([string]$LiteralPath, [datetime]$OlderThan)
    if (-not (Test-Path -LiteralPath $LiteralPath)) { return @() }
    return @(Get-ChildItem -LiteralPath $LiteralPath -Force -File -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt $OlderThan })
}

function Get-RecycleBinBytes {
    try {
        $shell = New-Object -ComObject Shell.Application
        $bin = $shell.NameSpace(0xA)
        $total = [int64]0
        foreach ($item in @($bin.Items())) {
            $sizeText = $bin.GetDetailsOf($item, 2)
            if ($sizeText -match '([\d\.,]+)\s*(KB|MB|GB|TB|字节|Bytes)?') {
                $number = [double](($matches[1] -replace ',', ''))
                $factor = switch ($matches[2]) { 'KB' { 1KB } 'MB' { 1MB } 'GB' { 1GB } 'TB' { 1TB } default { 1 } }
                $total += [int64]($number * $factor)
            }
        }
        return $total
    } catch { return $null }
}

function Get-SafeCandidates {
    $result = [ordered]@{}
    foreach ($category in @('UserTemp', 'WindowsTemp', 'WER')) {
        $path = $tempTargets[$category]
        $files = @(Get-OldFiles -LiteralPath $path -OlderThan $cutoff)
        $bytes = [int64]0
        foreach ($file in $files) { $bytes += $file.Length }
        $result[$category] = [ordered]@{ Path = $path; Bytes = $bytes; Files = $files.Count; MinimumAgeDays = $MinAgeDays }
    }
    $result['RecycleBin'] = [ordered]@{ Path = 'Windows Recycle Bin'; Bytes = Get-RecycleBinBytes; Files = $null; MinimumAgeDays = 0 }
    return $result
}

function Remove-OldSafeFiles {
    param([string]$LiteralPath, [datetime]$OlderThan)
    $outcome = [ordered]@{ Deleted = 0; Skipped = 0; Errors = @() }
    foreach ($file in @(Get-OldFiles -LiteralPath $LiteralPath -OlderThan $OlderThan)) {
        try {
            Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop
            $outcome.Deleted++
        } catch {
            $outcome.Skipped++
            $outcome.Errors += $_.Exception.Message
        }
    }
    return $outcome
}

function Get-TopProcesses {
    return @(Get-Process -ErrorAction SilentlyContinue |
        Sort-Object WorkingSet64 -Descending |
        Select-Object -First 10 @{Name='Name';Expression={$_.ProcessName}}, Id, @{Name='WorkingSetBytes';Expression={$_.WorkingSet64}})
}

function Get-ScanReport {
    $logicalDisks = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType = 3' | Select-Object DeviceID, VolumeName, Size, FreeSpace)
    $os = Get-CimInstance Win32_OperatingSystem
    $memory = [ordered]@{
        TotalBytes = [int64]$os.TotalVisibleMemorySize * 1KB
        FreeBytes = [int64]$os.FreePhysicalMemory * 1KB
        UsedBytes = ([int64]$os.TotalVisibleMemorySize - [int64]$os.FreePhysicalMemory) * 1KB
        TopProcesses = Get-TopProcesses
    }
    return [ordered]@{
        Timestamp = (Get-Date).ToString('o')
        Computer = $env:COMPUTERNAME
        Drives = $logicalDisks
        Memory = $memory
        SafeCandidates = Get-SafeCandidates
        Notes = @(
            '仅列出低风险候选；不会扫描或删除个人文件、应用资料、浏览器资料、聊天数据或云盘目录。',
            '大文件与应用缓存需要逐项确认，不能仅根据大小自动删除。',
            '内存占用应通过保存工作后关闭不需要的软件或重启处理；脚本不会结束进程。'
        )
    }
}

if ($Mode -eq 'Scan') {
    $report = Get-ScanReport
    $report | ConvertTo-Json -Depth 6
    exit 0
}

$before = Get-ScanReport
$outcomes = [ordered]@{}
foreach ($category in $Categories) {
    if ($category -eq 'RecycleBin') {
        try {
            Clear-RecycleBin -Force -ErrorAction Stop
            $outcomes[$category] = [ordered]@{ Deleted = 'Recycle bin cleared'; Skipped = 0; Errors = @() }
        } catch {
            $outcomes[$category] = [ordered]@{ Deleted = 0; Skipped = 1; Errors = @($_.Exception.Message) }
        }
    } else {
        $outcomes[$category] = Remove-OldSafeFiles -LiteralPath $tempTargets[$category] -OlderThan $cutoff
    }
}
$after = Get-ScanReport
$result = [ordered]@{
    Timestamp = (Get-Date).ToString('o')
    Mode = 'Clean'
    ConfirmedCategories = $Categories
    MinimumAgeDays = $MinAgeDays
    Outcomes = $outcomes
    Before = $before
    After = $after
}
$result | ConvertTo-Json -Depth 8
