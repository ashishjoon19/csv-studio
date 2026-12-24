<#
.SYNOPSIS
    Automated local folder watcher that converts any CSV dropped into the input folder to XLSX.
    100% offline: zero network calls, zero uploads.
#>

param(
    [string]$WatchDir = "",
    [string]$OutputDir = "",
    [string]$ProcessedDir = "",
    [string]$FailedDir = "",
    [ValidateSet("Auto", "Comma", "Semicolon", "Tab", "Pipe")][string]$Delimiter = "Auto",
    [ValidateSet("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")][string]$Encoding = "Auto",
    [switch]$KeepAllAsText,
    [switch]$NoPreserveLeadingZeros,
    [switch]$NoHeaderStyle,
    [switch]$NoFreezeHeader,
    [switch]$NoAutoFilter,
    [switch]$NoAutoFit,
    [switch]$KeepOriginals,
    [switch]$OverwriteOutput,
    [switch]$RunOnce,
    [int]$PollIntervalSeconds = 2
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$rootDir = Split-Path -Path $scriptDir -Parent

. (Join-Path $scriptDir "CsvToXlsx.Core.ps1")

if ([string]::IsNullOrWhiteSpace($WatchDir))     { $WatchDir     = Join-Path $rootDir "input" }
if ([string]::IsNullOrWhiteSpace($OutputDir))    { $OutputDir    = Join-Path $rootDir "output" }
if ([string]::IsNullOrWhiteSpace($ProcessedDir)) { $ProcessedDir = Join-Path $rootDir "processed" }
if ([string]::IsNullOrWhiteSpace($FailedDir))    { $FailedDir    = Join-Path $rootDir "failed" }
$logFile = Join-Path (Join-Path $rootDir "logs") "converter.log"

foreach ($dir in @($WatchDir, $OutputDir, $ProcessedDir, $FailedDir, (Split-Path -Path $logFile -Parent))) {
    if (-not (Test-Path -LiteralPath $dir)) {
        [void](New-Item -ItemType Directory -Path $dir -Force)
    }
}

function Wait-UntilFileReady {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [int]$TimeoutSeconds = 30
    )
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $lastSize = -1L
    while ((Get-Date) -lt $deadline) {
        if (-not (Test-Path -LiteralPath $FilePath)) { return $false }
        try {
            $fi = New-Object System.IO.FileInfo($FilePath)
            $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            $fs.Dispose()
            if ($fi.Length -eq $lastSize) {
                return $true
            }
            $lastSize = $fi.Length
        } catch {
            # File still being written or locked by another app
        }
        Start-Sleep -Milliseconds 350
    }
    return $false
}

function Invoke-WatchFileConversion {
    param([Parameter(Mandatory = $true)][string]$CsvPath)

    if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) { return }

    $fileName = [System.IO.Path]::GetFileName($CsvPath)
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($CsvPath)
    $stamp = Get-Date -Format "HH:mm:ss"

    Write-Host "[$stamp] Detected: $fileName (waiting for write to finish...)" -ForegroundColor Cyan

    if (-not (Wait-UntilFileReady -FilePath $CsvPath -TimeoutSeconds 30)) {
        Write-Host "[$stamp] [WARN] File is still locked/busy, will retry: $fileName" -ForegroundColor Yellow
        return
    }

    $desiredOut = Join-Path $OutputDir "$baseName.xlsx"
    $targetOut = if ($OverwriteOutput.IsPresent) { $desiredOut } else { Get-UniqueFilePath -DesiredPath $desiredOut }

    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $res = Convert-CsvFilesToXlsx -CsvPaths @($CsvPath) -OutputXlsxPath $targetOut `
            -Delimiter $Delimiter -Encoding $Encoding `
            -FormatHeader (-not $NoHeaderStyle.IsPresent) `
            -FreezeHeader (-not $NoFreezeHeader.IsPresent) `
            -AutoFilter (-not $NoAutoFilter.IsPresent) `
            -AutoFitColumns (-not $NoAutoFit.IsPresent) `
            -AutoDetectNumbers (-not $KeepAllAsText.IsPresent) `
            -PreserveLeadingZeros (-not $NoPreserveLeadingZeros.IsPresent) `
            -Overwrite $true
        $sw.Stop()

        $s = $res.Sheets[0]
        $msg = "Converted '$fileName' -> '$($res.OutputPath)' ($($s.Rows) rows x $($s.Columns) cols, delim='$($s.Delimiter)', $($sw.ElapsedMilliseconds) ms)"
        Write-Host "[$(Get-Date -Format 'HH:mm:ss')] [OK] $msg" -ForegroundColor Green
        Write-ConverterLog -LogFilePath $logFile -Level "OK" -Message $msg

        if (-not $KeepOriginals.IsPresent) {
            $destArchive = Get-UniqueFilePath -DesiredPath (Join-Path $ProcessedDir $fileName)
            Move-Item -LiteralPath $CsvPath -Destination $destArchive -Force
            Write-Host "          Moved original CSV -> $destArchive" -ForegroundColor Gray
        }
    } catch {
        $errMsg = $_.Exception.Message
        Write-Host "[$(Get-Date -Format 'HH:mm:ss')] [FAIL] $fileName : $errMsg" -ForegroundColor Red
        Write-ConverterLog -LogFilePath $logFile -Level "ERROR" -Message "Failed '$fileName': $errMsg"

        if (-not $KeepOriginals.IsPresent -and (Test-Path -LiteralPath $CsvPath)) {
            $destFailed = Get-UniqueFilePath -DesiredPath (Join-Path $FailedDir $fileName)
            try {
                Move-Item -LiteralPath $CsvPath -Destination $destFailed -Force
                $errFile = "$destFailed.error.txt"
                Set-Content -LiteralPath $errFile -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $errMsg" -Encoding UTF8
                Write-Host "          Moved failed CSV -> $destFailed" -ForegroundColor Yellow
            } catch {
                Write-Host "          Could not move failed CSV: $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}

Write-Host "========================================================" -ForegroundColor Cyan
Write-Host "  Local Automated CSV-to-Excel Folder Watcher (OFFLINE)" -ForegroundColor Cyan
Write-Host "========================================================" -ForegroundColor Cyan
Write-Host "Watch folder     : $WatchDir"
Write-Host "Output folder    : $OutputDir"
if (-not $KeepOriginals.IsPresent) {
    Write-Host "Processed folder : $ProcessedDir"
    Write-Host "Failed folder    : $FailedDir"
}
Write-Host "Log file         : $logFile"
Write-Host "Privacy          : 100% local (zero uploads, zero network)"
Write-Host "--------------------------------------------------------" -ForegroundColor DarkGray

Write-ConverterLog -LogFilePath $logFile -Level "INFO" -Message "Watcher started on '$WatchDir' -> '$OutputDir'"

# Track processed paths when KeepOriginals is enabled so we don't re-convert endlessly
$seenOriginalSignatures = @{}

function Invoke-ScanWatchFolder {
    $pending = @(Get-ChildItem -LiteralPath $WatchDir -File -Filter "*.csv" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
    foreach ($file in $pending) {
        if ($KeepOriginals.IsPresent) {
            $sig = "$($file.Length)|$($file.LastWriteTimeUtc.Ticks)"
            if ($seenOriginalSignatures.ContainsKey($file.FullName) -and $seenOriginalSignatures[$file.FullName] -eq $sig) {
                continue
            }
            Invoke-WatchFileConversion -CsvPath $file.FullName
            $seenOriginalSignatures[$file.FullName] = $sig
        } else {
            Invoke-WatchFileConversion -CsvPath $file.FullName
        }
    }
}

# Initial sweep for files already in the folder
Invoke-ScanWatchFolder

if ($RunOnce.IsPresent) {
    Write-Host "RunOnce complete." -ForegroundColor Cyan
    exit 0
}

Write-Host "Watching for new .csv files... Drop CSV files into the input folder." -ForegroundColor Green
Write-Host "Press Ctrl+C to stop." -ForegroundColor Gray
Write-Host ""

try {
    while ($true) {
        Invoke-ScanWatchFolder
        Start-Sleep -Seconds ([Math]::Max(1, $PollIntervalSeconds))
    }
} finally {
    Write-Host ""
    Write-Host "Watcher stopped." -ForegroundColor Yellow
    Write-ConverterLog -LogFilePath $logFile -Level "INFO" -Message "Watcher stopped."
}
