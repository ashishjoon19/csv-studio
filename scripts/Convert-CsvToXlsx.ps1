<#
.SYNOPSIS
    CLI and drag-and-drop launcher for the offline CSV-to-Excel converter.
.EXAMPLE
    .\Convert-CsvToXlsx.ps1 -Paths "C:\data\report.csv"
    .\Convert-CsvToXlsx.ps1 -Paths "C:\data\a.csv","C:\data\b.csv" -Combine -OutputPath "C:\data\combined.xlsx"
    .\Convert-CsvToXlsx.ps1 -Paths "C:\data\folder" -OutputDir "C:\data\excel"
    .\Convert-CsvToXlsx.ps1 -Paths "C:\data\employees.csv" -FilterColumn "Salary" -FilterOp GreaterThan -FilterValue "1000" -SortColumn "Salary" -SortDirection Descending -Top 100
#>

param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Paths,

    [string]$OutputDir = "",
    [string]$OutputPath = "",
    [switch]$Combine,
    [ValidateSet("Auto", "Comma", "Semicolon", "Tab", "Pipe")][string]$Delimiter = "Auto",
    [ValidateSet("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")][string]$Encoding = "Auto",
    [switch]$KeepAllAsText,
    [switch]$NoPreserveLeadingZeros,
    [switch]$NoHeaderStyle,
    [switch]$NoFreezeHeader,
    [switch]$NoAutoFilter,
    [switch]$NoAutoFit,
    [switch]$NoOverwrite,
    [switch]$Recurse,
    [switch]$PauseOnExit,

    # SQL-like local filter, search, sort & Top N options
    [string]$FilterColumn = "",
    [ValidateSet("None", "Equals", "NotEquals", "GreaterThan", "GreaterOrEqual", "LessThan", "LessOrEqual", "Contains", "NotContains", "StartsWith", "EndsWith", "Regex", "NotRegex", "Between", "IsEmpty", "NotEmpty")][string]$FilterOp = "None",
    [string]$FilterValue = "",
    [string]$FilterValue2 = "",
    [string]$Where = "",
    [string]$Sql = "",
    [switch]$CaseSensitive,
    [string]$SortColumn = "",
    [ValidateSet("Ascending", "Descending")][string]$SortDirection = "Descending",
    [ValidateSet("Auto", "Number", "Text", "Date")][string]$SortType = "Auto",
    [int]$Top = 0,
    [switch]$NoHeader,

    # Column clean / regex replace / unwrap ="..." options
    [switch]$UnwrapExcelText,
    [string]$CleanColumn = "*",
    [ValidateSet("", "UnwrapExcelText", "RegexReplace", "PlainReplace", "KeepDigitsOnly", "KeepLettersOnly", "TrimWhitespace", "UpperCase", "LowerCase", "TitleCase")][string]$CleanMode = "",
    [string]$CleanPattern = "",
    [string]$CleanReplace = ""
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$rootDir = Split-Path -Path $scriptDir -Parent
$logFile = Join-Path (Join-Path $rootDir "logs") "converter.log"

. (Join-Path $scriptDir "CsvToXlsx.Core.ps1")

function Resolve-InputCsvFiles {
    param([string[]]$RawPaths, [bool]$IncludeSubdirs)

    $resolved = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($raw in $RawPaths) {
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $trimmed = $raw.Trim('"')
        if (-not (Test-Path -LiteralPath $trimmed)) {
            Write-Host "[WARN] Path not found: $trimmed" -ForegroundColor Yellow
            continue
        }
        $item = Get-Item -LiteralPath $trimmed
        if ($item.PSIsContainer) {
            $files = Get-ChildItem -LiteralPath $item.FullName -File -Filter "*.csv" -Recurse:$IncludeSubdirs
            foreach ($f in $files) {
                if ($seen.Add($f.FullName)) { $resolved.Add($f.FullName) }
            }
        } else {
            if ($seen.Add($item.FullName)) { $resolved.Add($item.FullName) }
        }
    }

    return ,$resolved
}

try {
    if (-not $Paths -or $Paths.Count -eq 0) {
        $defaultInput = Join-Path $rootDir "input"
        if (-not (Test-Path -LiteralPath $defaultInput)) {
            [void](New-Item -ItemType Directory -Path $defaultInput -Force)
        }
        $Paths = @($defaultInput)
        if ([string]::IsNullOrWhiteSpace($OutputDir) -and [string]::IsNullOrWhiteSpace($OutputPath)) {
            $OutputDir = Join-Path $rootDir "output"
        }
        Write-Host "No files specified. Converting CSV files from: $defaultInput" -ForegroundColor Cyan
    }

    $csvFiles = Resolve-InputCsvFiles -RawPaths $Paths -IncludeSubdirs $Recurse.IsPresent

    if ($csvFiles.Count -eq 0) {
        Write-Host "No .csv files found to convert." -ForegroundColor Yellow
        if ($PauseOnExit) {
            Write-Host ""
            Read-Host "Press Enter to close"
        }
        exit 0
    }

    Write-Host "=== Local Offline CSV-to-Excel Converter ===" -ForegroundColor Cyan
    Write-Host "Files found : $($csvFiles.Count)"
    Write-Host "Privacy     : 100% local processing (zero uploads, zero network)"
    Write-Host ""

    $formatHeader = -not $NoHeaderStyle.IsPresent
    $freezeHeader = -not $NoFreezeHeader.IsPresent
    $autoFilter = -not $NoAutoFilter.IsPresent
    $autoFit = -not $NoAutoFit.IsPresent
    $autoDetectNumbers = -not $KeepAllAsText.IsPresent
    $preserveLeadingZeros = -not $NoPreserveLeadingZeros.IsPresent
    $overwrite = -not $NoOverwrite.IsPresent

    $queryOpts = $null
    if (($FilterOp -ne "None" -and -not [string]::IsNullOrWhiteSpace($FilterColumn)) -or
        (-not [string]::IsNullOrWhiteSpace($Where)) -or
        (-not [string]::IsNullOrWhiteSpace($Sql)) -or
        (-not [string]::IsNullOrWhiteSpace($SortColumn)) -or
        ($Top -gt 0)) {
        $queryOpts = [PSCustomObject]@{
            HasHeader      = (-not $NoHeader.IsPresent)
            FilterColumn   = $FilterColumn
            FilterOperator = $FilterOp
            FilterValue    = $FilterValue
            FilterValue2   = $FilterValue2
            CustomQuery    = $Where
            SqlQuery       = $Sql
            CaseSensitive  = $CaseSensitive.IsPresent
            SortColumn     = $SortColumn
            SortDirection  = $SortDirection
            SortType       = $SortType
            TopN           = $Top
        }
        $qSummary = @()
        if (-not [string]::IsNullOrWhiteSpace($Sql)) {
            $qSummary += "SQL [$Sql]"
        }
        if ($FilterOp -ne "None" -and -not [string]::IsNullOrWhiteSpace($FilterColumn)) {
            $vPart = if ($FilterOp -eq "Between") { "$FilterValue .. $FilterValue2" } elseif ($FilterOp -in @("IsEmpty", "NotEmpty")) { "" } else { "'$FilterValue'" }
            $qSummary += "WHERE [$FilterColumn] $FilterOp $vPart".Trim()
        }
        if (-not [string]::IsNullOrWhiteSpace($Where)) {
            $qSummary += "RULE [$Where]"
        }
        if (-not [string]::IsNullOrWhiteSpace($SortColumn)) {
            $qSummary += "ORDER BY [$SortColumn] $SortDirection ($SortType)"
        }
        if ($Top -gt 0) {
            $qSummary += "TOP $Top"
        }
        Write-Host "Query       : $($qSummary -join ' | ')" -ForegroundColor Cyan
    }

    $cleanOpts = $null
    if ($UnwrapExcelText.IsPresent -or -not [string]::IsNullOrWhiteSpace($CleanMode) -or -not [string]::IsNullOrWhiteSpace($CleanPattern)) {
        $resolvedCleanMode = if (-not [string]::IsNullOrWhiteSpace($CleanMode)) {
            $CleanMode
        } elseif ($UnwrapExcelText.IsPresent) {
            "UnwrapExcelText"
        } else {
            "RegexReplace"
        }
        $cleanOpts = [PSCustomObject]@{
            Column        = if ([string]::IsNullOrWhiteSpace($CleanColumn)) { "*" } else { $CleanColumn }
            Mode          = $resolvedCleanMode
            Pattern       = $CleanPattern
            Replacement   = $CleanReplace
            CaseSensitive = $CaseSensitive.IsPresent
            HasHeader     = (-not $NoHeader.IsPresent)
        }
        Write-Host "Clean       : [$($cleanOpts.Column)] $resolvedCleanMode $(if ($CleanPattern) { "pattern='$CleanPattern' -> '$CleanReplace'" })" -ForegroundColor Cyan
    }

    $okCount = 0
    $failCount = 0

    if ($Combine.IsPresent) {
        $targetPath = $OutputPath
        if ([string]::IsNullOrWhiteSpace($targetPath)) {
            $dir = if (-not [string]::IsNullOrWhiteSpace($OutputDir)) { $OutputDir } else { Split-Path -Path $csvFiles[0] -Parent }
            $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
            $targetPath = Join-Path $dir "Combined_$stamp.xlsx"
        }
        if (-not $overwrite) {
            $targetPath = Get-UniqueFilePath -DesiredPath $targetPath
        }

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $res = Convert-CsvFilesToXlsx -CsvPaths $csvFiles.ToArray() -OutputXlsxPath $targetPath `
            -Delimiter $Delimiter -Encoding $Encoding `
            -FormatHeader $formatHeader -FreezeHeader $freezeHeader -AutoFilter $autoFilter `
            -AutoFitColumns $autoFit -AutoDetectNumbers $autoDetectNumbers `
            -PreserveLeadingZeros $preserveLeadingZeros -Overwrite $overwrite -QueryOptions $queryOpts -CleanOptions $cleanOpts
        $sw.Stop()

        Write-Host "[OK] Combined $($res.SheetCount) sheet(s), $($res.TotalRows) row(s) -> $($res.OutputPath) ($($sw.ElapsedMilliseconds) ms)" -ForegroundColor Green
        foreach ($s in $res.Sheets) {
            $qInfo = if ($s.QueryApplied) { ", filtered $($s.OriginalDataRows)->$($s.MatchedDataRows) data rows" } else { "" }
            Write-Host "     - Sheet '$($s.SheetName)': $($s.Rows) rows x $($s.Columns) cols [delim='$($s.Delimiter)', enc=$($s.Encoding)$qInfo]" -ForegroundColor Gray
        }
        Write-ConverterLog -LogFilePath $logFile -Level "OK" -Message "Combined $($res.SheetCount) CSV(s) ($($res.TotalRows) rows) -> $($res.OutputPath)"
        $okCount = $res.SheetCount
    } else {
        foreach ($csvFile in $csvFiles) {
            try {
                $baseName = [System.IO.Path]::GetFileNameWithoutExtension($csvFile)
                $targetDir = if (-not [string]::IsNullOrWhiteSpace($OutputDir)) { $OutputDir } else { Split-Path -Path $csvFile -Parent }
                if (-not (Test-Path -LiteralPath $targetDir)) {
                    [void](New-Item -ItemType Directory -Path $targetDir -Force)
                }

                $targetPath = if ($csvFiles.Count -eq 1 -and -not [string]::IsNullOrWhiteSpace($OutputPath)) {
                    $OutputPath
                } else {
                    Join-Path $targetDir "$baseName.xlsx"
                }

                if (-not $overwrite) {
                    $targetPath = Get-UniqueFilePath -DesiredPath $targetPath
                }

                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                $res = Convert-CsvFilesToXlsx -CsvPaths @($csvFile) -OutputXlsxPath $targetPath `
                    -Delimiter $Delimiter -Encoding $Encoding `
                    -FormatHeader $formatHeader -FreezeHeader $freezeHeader -AutoFilter $autoFilter `
                    -AutoFitColumns $autoFit -AutoDetectNumbers $autoDetectNumbers `
                    -PreserveLeadingZeros $preserveLeadingZeros -Overwrite $overwrite -QueryOptions $queryOpts -CleanOptions $cleanOpts
                $sw.Stop()

                $s = $res.Sheets[0]
                $qInfo = if ($s.QueryApplied) { ", filtered $($s.OriginalDataRows)->$($s.MatchedDataRows) data rows" } else { "" }
                Write-Host "[OK] $(Split-Path -Path $csvFile -Leaf) -> $($res.OutputPath) ($($s.Rows) rows x $($s.Columns) cols, delim='$($s.Delimiter)'$qInfo, $($sw.ElapsedMilliseconds) ms)" -ForegroundColor Green
                Write-ConverterLog -LogFilePath $logFile -Level "OK" -Message "$csvFile -> $($res.OutputPath) ($($s.Rows) rows x $($s.Columns) cols$qInfo)"
                $okCount++
            } catch {
                $errMsg = $_.Exception.Message
                Write-Host "[FAIL] $csvFile : $errMsg" -ForegroundColor Red
                Write-ConverterLog -LogFilePath $logFile -Level "ERROR" -Message "$csvFile : $errMsg"
                $failCount++
            }
        }
    }

    Write-Host ""
    Write-Host "Done: $okCount succeeded, $failCount failed." -ForegroundColor Cyan

    if ($PauseOnExit) {
        Write-Host ""
        Read-Host "Press Enter to close"
    }

    if ($failCount -gt 0) { exit 1 }
    exit 0
} catch {
    Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
    Write-ConverterLog -LogFilePath $logFile -Level "ERROR" -Message $_.Exception.Message
    if ($PauseOnExit) {
        Write-Host ""
        Read-Host "Press Enter to close"
    }
    exit 1
}
