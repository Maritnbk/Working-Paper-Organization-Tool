param(
    [Parameter(Mandatory = $true)][string]$Exe,
    [int]$Runs = 5,
    [string]$OutputCsv = "",
    [string]$WindowTitlePrefix = "底稿资料整理",
    [int]$TimeoutSeconds = 60,
    [int]$SettleMs = 1500,
    [switch]$Trace
)

# 测量 Windows 打包版从进程启动到主窗口可见的耗时（热启动）。
# 用法：
#   powershell -ExecutionPolicy Bypass -File tools\measure_startup.ps1 -Exe .\dist\底稿资料整理.exe -Runs 5
# 加 -Trace 时会设置 WPO_STARTUP_TRACE=1，配合 gui_app.py 内部的启动计时日志。

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

if (-not (Test-Path -LiteralPath $Exe)) { throw "找不到 exe: $Exe" }
$Exe = (Resolve-Path -LiteralPath $Exe).Path
$exeName = [System.IO.Path]::GetFileNameWithoutExtension($Exe)

$existing = Get-Process -Name $exeName -ErrorAction SilentlyContinue
if ($existing) {
    throw "检测到已有同名进程在运行，请先关闭：$($existing.Id -join ', ')"
}

function Get-AppWindows {
    Get-Process -Name $exeName -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne 0 }
}

function Close-App {
    $windows = Get-AppWindows
    foreach ($w in $windows) {
        [void]$w.CloseMainWindow()
    }
    $deadline = (Get-Date).AddSeconds(5)
    while ((Get-Date) -lt $deadline) {
        if (-not (Get-Process -Name $exeName -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 100
    }
    Get-Process -Name $exeName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 300
}

$results = @()
for ($i = 1; $i -le $Runs; $i++) {
    Close-App
    $traceFile = Join-Path $env:TEMP ("wpo-startup-{0}.log" -f $i)
    if (Test-Path -LiteralPath $traceFile) { Remove-Item -LiteralPath $traceFile -Force }
    if ($Trace) {
        $env:WPO_STARTUP_TRACE = "1"
        $env:WPO_STARTUP_TRACE_FILE = $traceFile
    } else {
        Remove-Item Env:WPO_STARTUP_TRACE -ErrorAction SilentlyContinue
        Remove-Item Env:WPO_STARTUP_TRACE_FILE -ErrorAction SilentlyContinue
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $startedAt = Get-Date
    $proc = Start-Process -FilePath $Exe -PassThru
    $visibleAt = $null
    $windowTitle = ""
    $windowPid = 0

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $win = Get-AppWindows | Select-Object -First 1
        if ($win) {
            $sw.Stop()
            $visibleAt = $sw.Elapsed.TotalMilliseconds
            $windowTitle = $win.MainWindowTitle
            $windowPid = $win.Id
            break
        }
        Start-Sleep -Milliseconds 10
    }

    if ($null -eq $visibleAt) {
        $sw.Stop()
        Write-Warning "第 $i 次运行在 ${TimeoutSeconds}s 内未检测到主窗口"
        $visibleAt = -1
    }

    $row = [pscustomobject]@{
        Run            = $i
        StartedAt      = $startedAt.ToString("yyyy-MM-dd HH:mm:ss.fff")
        MsToWindow     = [math]::Round($visibleAt, 1)
        WindowPid      = $windowPid
        WindowTitle    = $windowTitle
        BootloaderPid  = $proc.Id
    }
    $results += $row
    $row | Format-List | Out-String | Write-Output

    Close-App
    if ($Trace -and (Test-Path -LiteralPath $traceFile)) {
        Write-Output "--- 内部计时日志: $traceFile ---"
        Get-Content -LiteralPath $traceFile -Encoding UTF8 | Write-Output
    }
    Start-Sleep -Milliseconds $SettleMs
}

if ($OutputCsv) {
    $results | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8
    Write-Output "已写入: $OutputCsv"
}

$valid = @($results | Where-Object { $_.MsToWindow -ge 0 } | ForEach-Object { $_.MsToWindow })
if ($valid.Count -gt 0) {
    $sorted = $valid | Sort-Object
    $median = if ($sorted.Count % 2 -eq 1) { $sorted[[int]($sorted.Count / 2)] } else { ($sorted[$sorted.Count / 2 - 1] + $sorted[$sorted.Count / 2]) / 2 }
    Write-Output ("有效次数: {0}  最小: {1:N1} ms  中位数: {2:N1} ms  最大: {3:N1} ms" -f $sorted.Count, $sorted[0], $median, $sorted[-1])
}
