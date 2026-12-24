<#
.SYNOPSIS
    Offline, zero-dependency CSV to XLSX (OpenXML) conversion engine for Windows PowerShell 5.1+.
    Makes zero network calls and does not require Excel, Python, or Node.js.
#>

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:CoreScriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$script:SqlEnginePath = Join-Path $script:CoreScriptDir "CsvSql.Engine.ps1"
if (Test-Path -LiteralPath $script:SqlEnginePath) {
    . $script:SqlEnginePath
}

$script:MaxExcelRows = 1048576
$script:MaxExcelCols = 16384

function ConvertTo-ExcelColumnName {
    param([Parameter(Mandatory = $true)][int]$ColumnIndex)
    $name = ""
    $n = $ColumnIndex
    while ($n -gt 0) {
        $n--
        $name = [char](65 + ($n % 26)) + $name
        $n = [Math]::Floor($n / 26)
    }
    return $name
}

function ConvertTo-SafeSheetName {
    param(
        [Parameter(Mandatory = $true)][string]$RawName,
        [System.Collections.Generic.HashSet[string]]$UsedNames
    )

    $cleaned = $RawName -replace '[:\\/\?\*\[\]]', '_'
    $cleaned = $cleaned.Trim()
    $cleaned = $cleaned.Trim("'")
    if ([string]::IsNullOrWhiteSpace($cleaned)) {
        $cleaned = "Sheet1"
    }
    if ($cleaned.Length -gt 31) {
        $cleaned = $cleaned.Substring(0, 31).Trim().Trim("'")
    }
    if ([string]::IsNullOrWhiteSpace($cleaned)) {
        $cleaned = "Sheet1"
    }

    if ($null -eq $UsedNames) {
        return $cleaned
    }

    $candidate = $cleaned
    $counter = 2
    while ($UsedNames.Contains($candidate)) {
        $suffix = "_$counter"
        $maxBase = 31 - $suffix.Length
        $base = if ($cleaned.Length -gt $maxBase) { $cleaned.Substring(0, $maxBase).TrimEnd("'") } else { $cleaned }
        if ([string]::IsNullOrWhiteSpace($base)) { $base = "Sheet" }
        $candidate = "$base$suffix"
        $counter++
    }
    [void]$UsedNames.Add($candidate)
    return $candidate
}

function Remove-InvalidXmlChars {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    # Remove XML 1.0 illegal control characters (0x00-0x08, 0x0B, 0x0C, 0x0E-0x1F)
    return [System.Text.RegularExpressions.Regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
}

function ConvertTo-XmlEscaped {
    param([AllowEmptyString()][string]$Text)
    $clean = Remove-InvalidXmlChars $Text
    if ([string]::IsNullOrEmpty($clean)) { return "" }
    $clean = $clean.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;').Replace("'", '&apos;')
    return $clean
}

function Get-TextEncodingFromFile {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [ValidateSet("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")][string]$EncodingMode = "Auto"
    )

    if ($EncodingMode -eq "UTF8") { return (New-Object System.Text.UTF8Encoding($false)) }
    if ($EncodingMode -eq "UTF8BOM") { return (New-Object System.Text.UTF8Encoding($true)) }
    if ($EncodingMode -eq "Windows1252") { return [System.Text.Encoding]::GetEncoding(1252) }
    if ($EncodingMode -eq "Unicode") { return [System.Text.Encoding]::Unicode }

    # Auto-detect BOM first
    $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $bom = New-Object byte[] 4
        $read = $fs.Read($bom, 0, 4)
    } finally {
        $fs.Dispose()
    }

    if ($read -ge 3 -and $bom[0] -eq 0xEF -and $bom[1] -eq 0xBB -and $bom[2] -eq 0xBF) {
        return (New-Object System.Text.UTF8Encoding($true))
    }
    if ($read -ge 2 -and $bom[0] -eq 0xFF -and $bom[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode
    }
    if ($read -ge 2 -and $bom[0] -eq 0xFE -and $bom[1] -eq 0xFF) {
        return [System.Text.Encoding]::BigEndianUnicode
    }

    # Test strict UTF-8 decoding on up to first 1 MB
    $sampleLen = [int][Math]::Min((New-Object System.IO.FileInfo($FilePath)).Length, 1048576)
    if ($sampleLen -eq 0) {
        return (New-Object System.Text.UTF8Encoding($false))
    }

    $bytes = New-Object byte[] $sampleLen
    $fs2 = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $bytesRead = $fs2.Read($bytes, 0, $sampleLen)
    } finally {
        $fs2.Dispose()
    }

    # If the sample cuts off inside a multi-byte UTF-8 sequence, trim up to 3 trailing continuation/lead bytes
    $checkLen = $bytesRead
    if ($sampleLen -eq 1048576) {
        $trim = 0
        while ($trim -lt 3 -and $checkLen -gt 0 -and (($bytes[$checkLen - 1] -band 0x80) -ne 0)) {
            $b = $bytes[$checkLen - 1]
            $checkLen--
            $trim++
            if (($b -band 0xC0) -eq 0xC0) { break }
        }
    }

    $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
    try {
        [void]$strictUtf8.GetString($bytes, 0, $checkLen)
        return (New-Object System.Text.UTF8Encoding($false))
    } catch {
        return [System.Text.Encoding]::GetEncoding(1252)
    }
}

function Resolve-CsvDelimiter {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][System.Text.Encoding]$Encoding,
        [ValidateSet("Auto", "Comma", "Semicolon", "Tab", "Pipe")][string]$DelimiterMode = "Auto"
    )

    switch ($DelimiterMode) {
        "Comma"     { return [char]',' }
        "Semicolon" { return [char]';' }
        "Tab"       { return [char]"`t" }
        "Pipe"      { return [char]'|' }
    }

    $candidates = @([char]',', [char]';', [char]"`t", [char]'|')
    $sampleLines = New-Object System.Collections.Generic.List[string]

    $sr = New-Object System.IO.StreamReader($FilePath, $Encoding, $true)
    try {
        while (-not $sr.EndOfStream -and $sampleLines.Count -lt 25) {
            $line = $sr.ReadLine()
            if (-not [string]::IsNullOrWhiteSpace($line)) {
                $sampleLines.Add($line)
            }
        }
    } finally {
        $sr.Dispose()
    }

    if ($sampleLines.Count -eq 0) {
        return [char]','
    }

    $bestDelim = [char]','
    $bestScore = -1.0

    foreach ($delim in $candidates) {
        $counts = New-Object System.Collections.Generic.List[int]
        foreach ($line in $sampleLines) {
            $inQuotes = $false
            $count = 0
            for ($i = 0; $i -lt $line.Length; $i++) {
                $ch = $line[$i]
                if ($ch -eq '"') {
                    if ($inQuotes -and ($i + 1 -lt $line.Length) -and ($line[$i + 1] -eq '"')) {
                        $i++
                    } else {
                        $inQuotes = -not $inQuotes
                    }
                } elseif (-not $inQuotes -and $ch -eq $delim) {
                    $count++
                }
            }
            $counts.Add($count)
        }

        $nonZero = 0
        $sum = 0.0
        foreach ($c in $counts) {
            if ($c -gt 0) { $nonZero++ }
            $sum += $c
        }
        if ($nonZero -eq 0) { continue }

        $mean = $sum / $counts.Count
        $varSum = 0.0
        foreach ($c in $counts) {
            $diff = $c - $mean
            $varSum += ($diff * $diff)
        }
        $stdDev = [Math]::Sqrt($varSum / $counts.Count)

        # Favor delimiters present on almost every line with low variance
        $consistency = $nonZero / [double]$counts.Count
        $score = ($mean * $consistency * 10.0) / (1.0 + $stdDev)
        if ($score -gt $bestScore) {
            $bestScore = $score
            $bestDelim = $delim
        }
    }

    return $bestDelim
}

function Read-CsvRows {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][System.Text.Encoding]$Encoding,
        [Parameter(Mandatory = $true)][char]$Delimiter
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $maxCols = 0

    $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $sr = New-Object System.IO.StreamReader($fs, $Encoding, $true)
    try {
        $currentRow = New-Object System.Collections.Generic.List[string]
        $field = New-Object System.Text.StringBuilder
        $inQuotes = $false
        $hasContentInRow = $false
        $buffer = New-Object char[] 16384

        while ($true) {
            $charsRead = $sr.Read($buffer, 0, $buffer.Length)
            if ($charsRead -eq 0) { break }

            for ($i = 0; $i -lt $charsRead; $i++) {
                $ch = $buffer[$i]

                if ($inQuotes) {
                    if ($ch -eq '"') {
                        # Peek next char to check for escaped quote ""
                        if ($i + 1 -lt $charsRead) {
                            $next = $buffer[$i + 1]
                        } else {
                            $peekInt = $sr.Peek()
                            $next = if ($peekInt -ge 0) { [char]$peekInt } else { [char]0 }
                        }

                        if ($next -eq '"') {
                            [void]$field.Append('"')
                            if ($i + 1 -lt $charsRead) {
                                $i++
                            } else {
                                [void]$sr.Read()
                            }
                        } else {
                            $inQuotes = $false
                        }
                    } else {
                        # Normalize CRLF inside quoted fields to LF
                        if ($ch -eq "`r") {
                            if ($i + 1 -lt $charsRead) {
                                if ($buffer[$i + 1] -eq "`n") { continue }
                            } else {
                                if ($sr.Peek() -eq 10) { continue }
                            }
                            [void]$field.Append("`n")
                        } else {
                            [void]$field.Append($ch)
                        }
                    }
                    continue
                }

                # Not inside quotes
                if ($ch -eq '"' -and $field.Length -eq 0) {
                    $inQuotes = $true
                    $hasContentInRow = $true
                } elseif ($ch -eq $Delimiter) {
                    $currentRow.Add($field.ToString())
                    [void]$field.Clear()
                    $hasContentInRow = $true
                } elseif ($ch -eq "`r" -or $ch -eq "`n") {
                    if ($ch -eq "`r") {
                        if ($i + 1 -lt $charsRead) {
                            if ($buffer[$i + 1] -eq "`n") { $i++ }
                        } else {
                            if ($sr.Peek() -eq 10) { [void]$sr.Read() }
                        }
                    }

                    if ($hasContentInRow -or $field.Length -gt 0 -or $currentRow.Count -gt 0) {
                        $currentRow.Add($field.ToString())
                        [void]$field.Clear()
                        $arr = $currentRow.ToArray()
                        $rows.Add($arr)
                        if ($arr.Length -gt $maxCols) { $maxCols = $arr.Length }
                        if ($rows.Count -gt $script:MaxExcelRows) {
                            throw "CSV exceeds Excel's maximum of $($script:MaxExcelRows) rows per worksheet."
                        }
                        if ($maxCols -gt $script:MaxExcelCols) {
                            throw "CSV exceeds Excel's maximum of $($script:MaxExcelCols) columns per worksheet."
                        }
                        $currentRow.Clear()
                        $hasContentInRow = $false
                    }
                } else {
                    [void]$field.Append($ch)
                    $hasContentInRow = $true
                }
            }
        }

        # Flush last row if file didn't end with newline
        if ($hasContentInRow -or $field.Length -gt 0 -or $currentRow.Count -gt 0) {
            $currentRow.Add($field.ToString())
            $arr = $currentRow.ToArray()
            $rows.Add($arr)
            if ($arr.Length -gt $maxCols) { $maxCols = $arr.Length }
            if ($rows.Count -gt $script:MaxExcelRows) {
                throw "CSV exceeds Excel's maximum of $($script:MaxExcelRows) rows per worksheet."
            }
            if ($maxCols -gt $script:MaxExcelCols) {
                throw "CSV exceeds Excel's maximum of $($script:MaxExcelCols) columns per worksheet."
            }
        }
    } finally {
        $sr.Dispose()
        $fs.Dispose()
    }

    return [PSCustomObject]@{
        Rows     = $rows
        RowCount = $rows.Count
        ColCount = $maxCols
    }
}

function Test-NumericValue {
    param(
        [Parameter(Mandatory = $true)][string]$Value,
        [bool]$PreserveLeadingZeros = $true,
        [ref]$NumericOutput
    )

    if ([string]::IsNullOrEmpty($Value)) { return $false }

    # Reject leading or trailing whitespace so Excel preserves exact formatting
    if ($Value -ne $Value.Trim()) { return $false }

    # Preserve leading zeros (e.g., 00123, 0987654321, 00.5) when requested
    if ($PreserveLeadingZeros) {
        if ($Value -match '^-?0[0-9]') { return $false }
    }

    # Match plain integer or decimal only (avoids silently mangling codes like "1E5" or phone numbers)
    if ($Value -notmatch '^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?$') {
        return $false
    }

    # Excel IEEE 754 doubles only hold 15 significant digits; longer IDs (IMEI, cards, tracking) MUST stay text
    $digitsOnly = $Value -replace '[^0-9]', ''
    $digitsTrimmed = $digitsOnly.TrimStart('0')
    if ($digitsTrimmed.Length -gt 15) {
        return $false
    }

    $parsed = 0.0
    if ([double]::TryParse($Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) {
        if (-not [double]::IsNaN($parsed) -and -not [double]::IsInfinity($parsed)) {
            $NumericOutput.Value = $parsed.ToString("R", [System.Globalization.CultureInfo]::InvariantCulture)
            return $true
        }
    }

    return $false
}

function Write-ZipEntryText {
    param(
        [Parameter(Mandatory = $true)][System.IO.Compression.ZipArchive]$Archive,
        [Parameter(Mandatory = $true)][string]$EntryPath,
        [Parameter(Mandatory = $true)][string]$Content
    )

    $entry = $Archive.CreateEntry($EntryPath, [System.IO.Compression.CompressionLevel]::Optimal)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, $utf8NoBom)
    try {
        $writer.Write($Content)
    } finally {
        $writer.Dispose()
        $stream.Dispose()
    }
}

function Build-StylesXml {
    # Style index map:
    # 0 = General default
    # 1 = Header (bold white text on #1F4E79 fill, thin bottom border, vertical center)
    # 2 = Text (@ format, prevents Excel auto-converting IDs/phones on edit)
    # 3 = Wrapped text (@ format, wrapText=1, vertical top)
    # 4 = General wrapped (not currently needed)
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font>
      <sz val="11"/>
      <color rgb="FF1F2937"/>
      <name val="Calibri"/>
      <family val="2"/>
    </font>
    <font>
      <b/>
      <sz val="11"/>
      <color rgb="FFFFFFFF"/>
      <name val="Calibri"/>
      <family val="2"/>
    </font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FF1F4E79"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left/><right/><top/>
      <bottom style="thin"><color rgb="FF163A59"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="49" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment vertical="center" wrapText="0"/>
    </xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1">
      <alignment vertical="top" wrapText="1"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
'@
}

function Write-WorksheetEntry {
    param(
        [Parameter(Mandatory = $true)][System.IO.Compression.ZipArchive]$Archive,
        [Parameter(Mandatory = $true)][string]$EntryPath,
        [Parameter(Mandatory = $true)]$TableData,
        [bool]$FormatHeader = $true,
        [bool]$FreezeHeader = $true,
        [bool]$AutoFilter = $true,
        [bool]$AutoFitColumns = $true,
        [bool]$AutoDetectNumbers = $true,
        [bool]$PreserveLeadingZeros = $true
    )

    $rows = $TableData.Rows
    $rowCount = [int]$TableData.RowCount
    $colCount = [int]$TableData.ColCount

    # Pre-compute column names and auto-fit widths
    $colNames = New-Object string[] $colCount
    $colWidths = New-Object double[] $colCount
    for ($c = 0; $c -lt $colCount; $c++) {
        $colNames[$c] = ConvertTo-ExcelColumnName ($c + 1)
        $colWidths[$c] = 10.0
    }

    if ($AutoFitColumns -and $colCount -gt 0 -and $rowCount -gt 0) {
        $sampleRows = [Math]::Min($rowCount, 1000)
        for ($r = 0; $r -lt $sampleRows; $r++) {
            $rowArr = $rows[$r]
            for ($c = 0; $c -lt $rowArr.Length; $c++) {
                $val = $rowArr[$c]
                if ([string]::IsNullOrEmpty($val)) { continue }
                $maxLineLen = 0
                if ($val.Contains("`n")) {
                    foreach ($part in $val.Split("`n")) {
                        if ($part.Length -gt $maxLineLen) { $maxLineLen = $part.Length }
                    }
                } else {
                    $maxLineLen = $val.Length
                }
                $extra = if ($r -eq 0 -and $FormatHeader) { 4.5 } else { 2.5 }
                $estWidth = $maxLineLen * 1.12 + $extra
                if ($estWidth -gt $colWidths[$c]) {
                    $colWidths[$c] = $estWidth
                }
            }
        }
        for ($c = 0; $c -lt $colCount; $c++) {
            if ($colWidths[$c] -gt 65.0) { $colWidths[$c] = 65.0 }
            if ($colWidths[$c] -lt 8.0) { $colWidths[$c] = 8.0 }
        }
    }

    $entry = $Archive.CreateEntry($EntryPath, [System.IO.Compression.CompressionLevel]::Optimal)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, $utf8NoBom)
    try {
        $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        $writer.Write('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')

        # 1. sheetViews
        if ($FreezeHeader -and $rowCount -gt 0 -and $colCount -gt 0) {
            $writer.Write('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
        } else {
            $writer.Write('<sheetViews><sheetView workbookViewId="0"/></sheetViews>')
        }

        # 2. sheetFormatPr
        $writer.Write('<sheetFormatPr defaultRowHeight="15"/>')

        # 3. cols (MUST appear before sheetData per ECMA-376)
        if ($colCount -gt 0) {
            $writer.Write('<cols>')
            for ($c = 0; $c -lt $colCount; $c++) {
                $idx = $c + 1
                $w = [Math]::Round($colWidths[$c], 2).ToString([System.Globalization.CultureInfo]::InvariantCulture)
                $writer.Write("<col min=`"$idx`" max=`"$idx`" width=`"$w`" customWidth=`"1`"/>")
            }
            $writer.Write('</cols>')
        }

        # 4. sheetData
        $writer.Write('<sheetData>')
        $numRef = ""
        for ($r = 0; $r -lt $rowCount; $r++) {
            $rowNum = $r + 1
            $rowArr = $rows[$r]
            if ($r -eq 0 -and $FormatHeader) {
                $writer.Write("<row r=`"$rowNum`" ht=`"20`" customHeight=`"1`">")
            } else {
                $writer.Write("<row r=`"$rowNum`">")
            }

            $isHeader = ($r -eq 0 -and $FormatHeader)
            for ($c = 0; $c -lt $rowArr.Length; $c++) {
                $val = $rowArr[$c]
                $cellRef = $colNames[$c] + $rowNum

                if ([string]::IsNullOrEmpty($val)) {
                    if ($isHeader) {
                        $writer.Write("<c r=`"$cellRef`" s=`"1`" t=`"inlineStr`"><is><t/></is></c>")
                    }
                    continue
                }

                if ($isHeader) {
                    $esc = ConvertTo-XmlEscaped $val
                    $writer.Write("<c r=`"$cellRef`" s=`"1`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$esc</t></is></c>")
                    continue
                }

                if ($AutoDetectNumbers -and (Test-NumericValue -Value $val -PreserveLeadingZeros $PreserveLeadingZeros -NumericOutput ([ref]$numRef))) {
                    $writer.Write("<c r=`"$cellRef`" s=`"0`"><v>$numRef</v></c>")
                } else {
                    $styleIdx = if ($val.Contains("`n")) { 3 } else { 2 }
                    $esc = ConvertTo-XmlEscaped $val
                    $writer.Write("<c r=`"$cellRef`" s=`"$styleIdx`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$esc</t></is></c>")
                }
            }

            $writer.Write('</row>')
        }
        $writer.Write('</sheetData>')

        # 5. autoFilter (MUST appear after sheetData)
        if ($AutoFilter -and $rowCount -gt 0 -and $colCount -gt 0) {
            $lastCol = $colNames[$colCount - 1]
            $writer.Write("<autoFilter ref=`"A1:$lastCol$rowCount`"/>")
        }

        # 6. pageMargins
        $writer.Write('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
        $writer.Write('</worksheet>')
    } finally {
        $writer.Dispose()
        $stream.Dispose()
    }
}

function ConvertTo-ComparableNumber {
    param([AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $s = $Value.Trim()
    # Handle accounting parentheses e.g. (1,234.50) -> -1234.50
    $isNegParen = $false
    if ($s.StartsWith("(") -and $s.EndsWith(")")) {
        $isNegParen = $true
        $s = $s.Substring(1, $s.Length - 2).Trim()
    }
    # Strip common currency symbols ($, EUR, GBP, INR, JPY), thousands commas, and spaces
    $s = $s -replace '[\$,\s\u20B9\u20AC\u00A3\u00A5]', ''
    if ([string]::IsNullOrEmpty($s)) { return $null }
    $isPercent = $false
    if ($s.EndsWith("%")) {
        $isPercent = $true
        $s = $s.Substring(0, $s.Length - 1)
    }
    $parsed = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) {
        if (-not [double]::IsNaN($parsed) -and -not [double]::IsInfinity($parsed)) {
            if ($isNegParen) { $parsed = -$parsed }
            if ($isPercent) { $parsed = $parsed / 100.0 }
            return $parsed
        }
    }
    return $null
}

function ConvertTo-ComparableDate {
    param([AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $s = $Value.Trim()
    $dt = [datetime]::MinValue
    # Reject pure numbers so "2026" isn't mistakenly treated as a date
    if ($s -match '^-?[0-9]+(?:\.[0-9]+)?$') { return $null }
    if ([datetime]::TryParse($s, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
        return $dt
    }
    if ([datetime]::TryParse($s, [System.Globalization.CultureInfo]::CurrentCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
        return $dt
    }
    return $null
}

function ConvertFrom-ExcelColumnLetters {
    param([Parameter(Mandatory = $true)][string]$Letters)
    $upper = $Letters.ToUpperInvariant()
    $sum = 0
    for ($i = 0; $i -lt $upper.Length; $i++) {
        $code = [int][char]$upper[$i]
        if ($code -lt 65 -or $code -gt 90) { return -1 }
        $sum = ($sum * 26) + ($code - 64)
    }
    return $sum - 1
}

function Resolve-TableColumnIndex {
    param(
        [Parameter(Mandatory = $true)][string]$ColumnSpec,
        [AllowEmptyCollection()][string[]]$Headers,
        [int]$ColCount,
        [bool]$AllowAny = $false
    )

    $spec = $ColumnSpec.Trim()
    if ([string]::IsNullOrEmpty($spec)) { return -1 }
    if ($AllowAny -and ($spec -eq "*" -or $spec -eq "(Any column)")) { return -2 }

    # 1. Match exact header name (case-insensitive)
    if ($Headers -and $Headers.Length -gt 0) {
        for ($i = 0; $i -lt $Headers.Length; $i++) {
            $h = if ($null -ne $Headers[$i]) { $Headers[$i].Trim() } else { "" }
            if ($h.Equals($spec, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $i
            }
        }
    }

    # 2. Match 1-based column number (e.g. "3")
    $numIdx = 0
    if ([int]::TryParse($spec, [ref]$numIdx)) {
        if ($numIdx -ge 1 -and $numIdx -le $ColCount) {
            return ($numIdx - 1)
        }
    }

    # 3. Match Excel column letters (e.g. "A", "C", "AA") only if no header matched
    if ($spec -match '^[A-Za-z]{1,3}$') {
        $letterIdx = ConvertFrom-ExcelColumnLetters -Letters $spec
        if ($letterIdx -ge 0 -and $letterIdx -lt $ColCount) {
            return $letterIdx
        }
    }

    throw "Column '$ColumnSpec' was not found. Available columns: $(($Headers | ForEach-Object { "'$_'" }) -join ', ')"
}

function Test-CellCondition {
    param(
        [AllowEmptyString()][string]$CellValue,
        [Parameter(Mandatory = $true)][string]$Operator,
        [AllowEmptyString()][string]$FilterValue,
        [AllowEmptyString()][string]$FilterValue2 = "",
        [bool]$CaseSensitive = $false,
        $FilterNum1 = $null,
        $FilterNum2 = $null,
        $FilterDate1 = $null,
        $FilterDate2 = $null
    )

    $raw = if ($null -eq $CellValue) { "" } else { $CellValue }
    $cmp = if ($CaseSensitive) { [System.StringComparison]::Ordinal } else { [System.StringComparison]::OrdinalIgnoreCase }

    switch ($Operator) {
        "None"     { return $true }
        "IsEmpty"  { return [string]::IsNullOrWhiteSpace($raw) }
        "NotEmpty" { return (-not [string]::IsNullOrWhiteSpace($raw)) }
        "Contains" { return ($raw.IndexOf($FilterValue, $cmp) -ge 0) }
        "NotContains" { return ($raw.IndexOf($FilterValue, $cmp) -lt 0) }
        "StartsWith"  { return $raw.StartsWith($FilterValue, $cmp) }
        "EndsWith"    { return $raw.EndsWith($FilterValue, $cmp) }
        "Regex" {
            $rxOpts = if ($CaseSensitive) { [System.Text.RegularExpressions.RegexOptions]::None } else { [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
            return [System.Text.RegularExpressions.Regex]::IsMatch($raw, $FilterValue, $rxOpts, [TimeSpan]::FromMilliseconds(250))
        }
        "NotRegex" {
            $rxOpts = if ($CaseSensitive) { [System.Text.RegularExpressions.RegexOptions]::None } else { [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
            return (-not [System.Text.RegularExpressions.Regex]::IsMatch($raw, $FilterValue, $rxOpts, [TimeSpan]::FromMilliseconds(250)))
        }
        "Equals" {
            if ($null -ne $FilterNum1) {
                $cellNum = ConvertTo-ComparableNumber $raw
                if ($null -ne $cellNum) { return ($cellNum -eq $FilterNum1) }
            }
            return $raw.Trim().Equals($FilterValue.Trim(), $cmp)
        }
        "NotEquals" {
            if ($null -ne $FilterNum1) {
                $cellNum = ConvertTo-ComparableNumber $raw
                if ($null -ne $cellNum) { return ($cellNum -ne $FilterNum1) }
            }
            return (-not $raw.Trim().Equals($FilterValue.Trim(), $cmp))
        }
        "GreaterThan" {
            if ($null -ne $FilterNum1) {
                $cn = ConvertTo-ComparableNumber $raw
                if ($null -eq $cn) { return $false }
                return ($cn -gt $FilterNum1)
            }
            if ($null -ne $FilterDate1) {
                $cd = ConvertTo-ComparableDate $raw
                if ($null -eq $cd) { return $false }
                return ($cd -gt $FilterDate1)
            }
            return ([string]::Compare($raw, $FilterValue, $cmp) -gt 0)
        }
        "GreaterOrEqual" {
            if ($null -ne $FilterNum1) {
                $cn = ConvertTo-ComparableNumber $raw
                if ($null -eq $cn) { return $false }
                return ($cn -ge $FilterNum1)
            }
            if ($null -ne $FilterDate1) {
                $cd = ConvertTo-ComparableDate $raw
                if ($null -eq $cd) { return $false }
                return ($cd -ge $FilterDate1)
            }
            return ([string]::Compare($raw, $FilterValue, $cmp) -ge 0)
        }
        "LessThan" {
            if ($null -ne $FilterNum1) {
                $cn = ConvertTo-ComparableNumber $raw
                if ($null -eq $cn) { return $false }
                return ($cn -lt $FilterNum1)
            }
            if ($null -ne $FilterDate1) {
                $cd = ConvertTo-ComparableDate $raw
                if ($null -eq $cd) { return $false }
                return ($cd -lt $FilterDate1)
            }
            return ([string]::Compare($raw, $FilterValue, $cmp) -lt 0)
        }
        "LessOrEqual" {
            if ($null -ne $FilterNum1) {
                $cn = ConvertTo-ComparableNumber $raw
                if ($null -eq $cn) { return $false }
                return ($cn -le $FilterNum1)
            }
            if ($null -ne $FilterDate1) {
                $cd = ConvertTo-ComparableDate $raw
                if ($null -eq $cd) { return $false }
                return ($cd -le $FilterDate1)
            }
            return ([string]::Compare($raw, $FilterValue, $cmp) -le 0)
        }
        "Between" {
            if ($null -ne $FilterNum1 -and $null -ne $FilterNum2) {
                $cn = ConvertTo-ComparableNumber $raw
                if ($null -eq $cn) { return $false }
                $lo = [Math]::Min($FilterNum1, $FilterNum2)
                $hi = [Math]::Max($FilterNum1, $FilterNum2)
                return ($cn -ge $lo -and $cn -le $hi)
            }
            if ($null -ne $FilterDate1 -and $null -ne $FilterDate2) {
                $cd = ConvertTo-ComparableDate $raw
                if ($null -eq $cd) { return $false }
                $loD = if ($FilterDate1 -le $FilterDate2) { $FilterDate1 } else { $FilterDate2 }
                $hiD = if ($FilterDate1 -le $FilterDate2) { $FilterDate2 } else { $FilterDate1 }
                return ($cd -ge $loD -and $cd -le $hiD)
            }
            return (([string]::Compare($raw, $FilterValue, $cmp) -ge 0) -and ([string]::Compare($raw, $FilterValue2, $cmp) -le 0))
        }
    }
    return $true
}

function ConvertFrom-CustomQueryString {
    <#
    .SYNOPSIS
        Safely parses a plain-English / SQL-like WHERE string (e.g. Salary > 1000 AND Department contains Eng)
        into structured OR-of-AND condition groups. Never uses Invoke-Expression.
    #>
    param([Parameter(Mandatory = $true)][string]$QueryText)

    $text = $QueryText.Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return @() }

    # Split on top-level OR / AND keywords outside quotes and square brackets
    $tokens = New-Object System.Collections.Generic.List[object]
    $sb = New-Object System.Text.StringBuilder
    $inSingle = $false
    $inDouble = $false
    $inBracket = $false

    for ($i = 0; $i -lt $text.Length; $i++) {
        $ch = $text[$i]
        if ($ch -eq "'" -and -not $inDouble -and -not $inBracket) {
            $inSingle = -not $inSingle
            [void]$sb.Append($ch)
            continue
        }
        if ($ch -eq '"' -and -not $inSingle -and -not $inBracket) {
            $inDouble = -not $inDouble
            [void]$sb.Append($ch)
            continue
        }
        if ($ch -eq '[' -and -not $inSingle -and -not $inDouble) {
            $inBracket = $true
            [void]$sb.Append($ch)
            continue
        }
        if ($ch -eq ']' -and $inBracket) {
            $inBracket = $false
            [void]$sb.Append($ch)
            continue
        }

        if (-not $inSingle -and -not $inDouble -and -not $inBracket) {
            $rem = $text.Substring($i)
            $mAnd = [System.Text.RegularExpressions.Regex]::Match($rem, '^\s+(?i:AND)\s+')
            if ($mAnd.Success -and $sb.ToString().Trim().Length -gt 0) {
                $tokens.Add([PSCustomObject]@{ Type = "CLAUSE"; Text = $sb.ToString().Trim() })
                $tokens.Add([PSCustomObject]@{ Type = "OP"; Text = "AND" })
                [void]$sb.Clear()
                $i += $mAnd.Length - 1
                continue
            }
            $mOr = [System.Text.RegularExpressions.Regex]::Match($rem, '^\s+(?i:OR)\s+')
            if ($mOr.Success -and $sb.ToString().Trim().Length -gt 0) {
                $tokens.Add([PSCustomObject]@{ Type = "CLAUSE"; Text = $sb.ToString().Trim() })
                $tokens.Add([PSCustomObject]@{ Type = "OP"; Text = "OR" })
                [void]$sb.Clear()
                $i += $mOr.Length - 1
                continue
            }
        }

        [void]$sb.Append($ch)
    }

    if ($sb.ToString().Trim().Length -gt 0) {
        $tokens.Add([PSCustomObject]@{ Type = "CLAUSE"; Text = $sb.ToString().Trim() })
    }

    if ($tokens.Count -eq 0) { return @() }

    # Helper: strip surrounding quotes or [brackets]
    $unquote = {
        param([string]$s)
        $t = $s.Trim()
        if ($t.Length -ge 2) {
            if (($t.StartsWith('"') -and $t.EndsWith('"')) -or
                ($t.StartsWith("'") -and $t.EndsWith("'")) -or
                ($t.StartsWith('[') -and $t.EndsWith(']'))) {
                return $t.Substring(1, $t.Length - 2)
            }
        }
        return $t
    }

    # Build OR-groups of AND-clauses (standard SQL precedence: AND binds tighter than OR)
    $orGroups = New-Object System.Collections.Generic.List[object]
    $currentGroup = New-Object System.Collections.Generic.List[object]

    $opPattern = '^(?<col>\[[^\]]+\]|"[^"]+"|''[^'']+''|.+?)\s*(?<op>is\s+not\s+empty|not\s+empty|is\s+empty|not\s+contains|does\s+not\s+contain|not\s+matches|not\s+regex|matches|regex|starts\s+with|ends\s+with|contains|>=|<=|!=|<>|==|=|>|<)\s*(?<val>.*)$'

    foreach ($tok in $tokens) {
        if ($tok.Type -eq "OP") {
            if ($tok.Text -eq "OR" -and $currentGroup.Count -gt 0) {
                $orGroups.Add($currentGroup.ToArray())
                $currentGroup = New-Object System.Collections.Generic.List[object]
            }
            continue
        }

        $clause = $tok.Text.Trim()
        $m = [System.Text.RegularExpressions.Regex]::Match($clause, $opPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if (-not $m.Success) {
            throw "Could not understand filter rule: '$clause'. Example: Salary > 1000 AND Department contains Sales"
        }

        $colSpec = (& $unquote $m.Groups["col"].Value)
        $rawOp = ($m.Groups["op"].Value.ToLowerInvariant() -replace '\s+', ' ').Trim()
        $rawVal = $m.Groups["val"].Value.Trim()

        $mappedOp = switch ($rawOp) {
            ">="                   { "GreaterOrEqual" }
            "<="                   { "LessOrEqual" }
            "!="                   { "NotEquals" }
            "<>"                   { "NotEquals" }
            "=="                   { "Equals" }
            "="                    { "Equals" }
            ">"                    { "GreaterThan" }
            "<"                    { "LessThan" }
            "contains"             { "Contains" }
            "not contains"         { "NotContains" }
            "does not contain"     { "NotContains" }
            "starts with"          { "StartsWith" }
            "ends with"            { "EndsWith" }
            "regex"                { "Regex" }
            "matches"              { "Regex" }
            "not regex"            { "NotRegex" }
            "not matches"          { "NotRegex" }
            "is empty"             { "IsEmpty" }
            "is not empty"         { "NotEmpty" }
            "not empty"            { "NotEmpty" }
            default                { throw "Unsupported operator '$rawOp' in rule '$clause'." }
        }

        $val = (& $unquote $rawVal)
        if ($mappedOp -notin @("IsEmpty", "NotEmpty") -and $rawVal.Length -eq 0) {
            throw "Missing value in rule: '$clause'."
        }

        $currentGroup.Add([PSCustomObject]@{
            Column   = $colSpec
            Operator = $mappedOp
            Value    = $val
        })
    }

    if ($currentGroup.Count -gt 0) {
        $orGroups.Add($currentGroup.ToArray())
    }

    return ,$orGroups
}

function Test-IsFullSqlQuery {
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    $t = $Text.Trim()
    # Route to full SQL engine if it starts with SELECT/WHERE or uses SQL clauses/operators
    if ($t -match '^(?is)(SELECT|WHERE)\s+') { return $true }
    if ($t -match '(?i)\b(GROUP\s+BY|ORDER\s+BY|HAVING|LIMIT|OFFSET|DISTINCT|BETWEEN|ILIKE|LIKE|REGEXP|RLIKE)\b') { return $true }
    if ($t -match '(?i)\b(NOT\s+)?IN\s*\(') { return $true }
    if ($t -match '(?i)\bIS\s+(NOT\s+)?NULL\b') { return $true }
    if ($t.Contains('(') -and $t.Contains(')')) { return $true }
    return $false
}

function Invoke-TableFilterAndSort {
    <#
    .SYNOPSIS
        SQL-like local filtering, full SQL query execution, custom WHERE query, sorting, and Top N row slicing.
        Header row (index 0) is preserved at the top when HasHeader is true.
    #>
    param(
        [Parameter(Mandatory = $true)]$TableData,
        [bool]$HasHeader = $true,
        [string]$FilterColumn = "",
        [ValidateSet("None", "Equals", "NotEquals", "GreaterThan", "GreaterOrEqual", "LessThan", "LessOrEqual", "Contains", "NotContains", "StartsWith", "EndsWith", "Regex", "NotRegex", "Between", "IsEmpty", "NotEmpty")][string]$FilterOperator = "None",
        [AllowEmptyString()][string]$FilterValue = "",
        [AllowEmptyString()][string]$FilterValue2 = "",
        [string]$CustomQuery = "",
        [string]$SqlQuery = "",
        [bool]$CaseSensitive = $false,
        [string]$SortColumn = "",
        [ValidateSet("Ascending", "Descending")][string]$SortDirection = "Descending",
        [ValidateSet("Auto", "Number", "Text", "Date")][string]$SortType = "Auto",
        [int]$TopN = 0
    )

    # Full SQL mode: explicit -SqlQuery OR auto-detected full SQL inside -CustomQuery
    $activeSql = ""
    if (-not [string]::IsNullOrWhiteSpace($SqlQuery)) {
        $activeSql = $SqlQuery
    } elseif (Test-IsFullSqlQuery $CustomQuery) {
        $activeSql = $CustomQuery
    }

    if (-not [string]::IsNullOrWhiteSpace($activeSql)) {
        if (-not (Get-Command Invoke-SqlQueryOnTable -ErrorAction SilentlyContinue)) {
            throw "SQL engine (CsvSql.Engine.ps1) is not loaded."
        }
        $sqlRes = Invoke-SqlQueryOnTable -TableData $TableData -SqlQuery $activeSql -HasHeader $HasHeader -CaseSensitive $CaseSensitive
        $workingAfterSql = $sqlRes

        # If user ALSO used the top Filter/Sort/TopN bar on top of a SQL query, apply those cleanly too!
        $extraFilter = ($FilterOperator -ne "None") -and (-not [string]::IsNullOrWhiteSpace($FilterColumn))
        $extraSort = -not [string]::IsNullOrWhiteSpace($SortColumn)
        $extraTop = ($TopN -gt 0)
        if ($extraFilter -or $extraSort -or $extraTop) {
            $post = Invoke-TableFilterAndSort -TableData $workingAfterSql -HasHeader $true `
                -FilterColumn $FilterColumn -FilterOperator $FilterOperator -FilterValue $FilterValue -FilterValue2 $FilterValue2 `
                -CaseSensitive $CaseSensitive -SortColumn $SortColumn -SortDirection $SortDirection -SortType $SortType -TopN $TopN
            return [PSCustomObject]@{
                Rows              = $post.Rows
                RowCount          = $post.RowCount
                ColCount          = $post.ColCount
                OriginalDataRows  = $sqlRes.OriginalDataRows
                MatchedDataRows   = $post.MatchedDataRows
                OutputDataRows    = $post.OutputDataRows
                Applied           = $true
                EffectiveSortType = "SQL"
            }
        }
        return $sqlRes
    }

    $allRows = $TableData.Rows
    $rowCount = [int]$TableData.RowCount
    $colCount = [int]$TableData.ColCount

    $hasActiveFilter = ($FilterOperator -ne "None") -and (-not [string]::IsNullOrWhiteSpace($FilterColumn))
    $hasCustomQuery = -not [string]::IsNullOrWhiteSpace($CustomQuery)
    $hasActiveSort = -not [string]::IsNullOrWhiteSpace($SortColumn)
    $hasActiveTop = ($TopN -gt 0)

    if (-not $hasActiveFilter -and -not $hasCustomQuery -and -not $hasActiveSort -and -not $hasActiveTop) {
        return [PSCustomObject]@{
            Rows              = $allRows
            RowCount          = $rowCount
            ColCount          = $colCount
            OriginalDataRows  = if ($HasHeader -and $rowCount -gt 0) { $rowCount - 1 } else { $rowCount }
            MatchedDataRows   = if ($HasHeader -and $rowCount -gt 0) { $rowCount - 1 } else { $rowCount }
            OutputDataRows    = if ($HasHeader -and $rowCount -gt 0) { $rowCount - 1 } else { $rowCount }
            Applied           = $false
            EffectiveSortType = ""
        }
    }

    if ($rowCount -eq 0) {
        return [PSCustomObject]@{
            Rows              = $allRows
            RowCount          = 0
            ColCount          = 0
            OriginalDataRows  = 0
            MatchedDataRows   = 0
            OutputDataRows    = 0
            Applied           = $true
            EffectiveSortType = ""
        }
    }

    $headerRow = $null
    $dataStart = 0
    $headers = @()
    if ($HasHeader) {
        $headerRow = $allRows[0]
        $headers = $headerRow
        $dataStart = 1
    } else {
        $headers = @(for ($c = 1; $c -le $colCount; $c++) { "Column$c" })
    }

    $originalDataRows = [Math]::Max(0, $rowCount - $dataStart)

    # Resolve column indices upfront (throws clear error if invalid column)
    $filterColIdx = -1
    if ($hasActiveFilter) {
        $filterColIdx = Resolve-TableColumnIndex -ColumnSpec $FilterColumn -Headers $headers -ColCount $colCount -AllowAny $true
    }
    $sortColIdx = -1
    if ($hasActiveSort) {
        $sortColIdx = Resolve-TableColumnIndex -ColumnSpec $SortColumn -Headers $headers -ColCount $colCount -AllowAny $false
    }

    # Pre-parse custom query OR-of-AND groups
    $compiledGroups = $null
    if ($hasCustomQuery) {
        $parsedGroups = ConvertFrom-CustomQueryString -QueryText $CustomQuery
        $compiledGroups = New-Object System.Collections.Generic.List[object]
        foreach ($grp in $parsedGroups) {
            $compiledClauses = New-Object System.Collections.Generic.List[object]
            foreach ($cl in $grp) {
                $ci = Resolve-TableColumnIndex -ColumnSpec $cl.Column -Headers $headers -ColCount $colCount -AllowAny $true
                $cn1 = $null; $cd1 = $null
                if ($cl.Operator -in @("Equals", "NotEquals", "GreaterThan", "GreaterOrEqual", "LessThan", "LessOrEqual")) {
                    $cn1 = ConvertTo-ComparableNumber $cl.Value
                    if ($null -eq $cn1) { $cd1 = ConvertTo-ComparableDate $cl.Value }
                }
                $compiledClauses.Add([PSCustomObject]@{
                    ColIdx   = $ci
                    Operator = $cl.Operator
                    Value    = $cl.Value
                    Num1     = $cn1
                    Date1    = $cd1
                })
            }
            $compiledGroups.Add($compiledClauses.ToArray())
        }
    }

    # Pre-parse filter comparands once for speed
    $fNum1 = $null; $fNum2 = $null; $fDate1 = $null; $fDate2 = $null
    $needsTypedCompare = $FilterOperator -in @("Equals", "NotEquals", "GreaterThan", "GreaterOrEqual", "LessThan", "LessOrEqual", "Between")
    if ($hasActiveFilter -and $needsTypedCompare) {
        $fNum1 = ConvertTo-ComparableNumber $FilterValue
        if ($FilterOperator -eq "Between") {
            $fNum2 = ConvertTo-ComparableNumber $FilterValue2
            if ($null -eq $fNum1 -or $null -eq $fNum2) {
                $fDate1 = ConvertTo-ComparableDate $FilterValue
                $fDate2 = ConvertTo-ComparableDate $FilterValue2
            }
        } elseif ($null -eq $fNum1) {
            $fDate1 = ConvertTo-ComparableDate $FilterValue
        }
    }

    # 1. Filter (both simple Filter bar AND optional CustomQuery must match if both provided)
    $workingRows = New-Object System.Collections.Generic.List[object]
    for ($r = $dataStart; $r -lt $rowCount; $r++) {
        $rowArr = $allRows[$r]
        $rowMatches = $true

        if ($hasActiveFilter) {
            if ($filterColIdx -eq -2) {
                if ($FilterOperator -in @("NotContains", "NotEquals")) {
                    $rowMatches = $true
                    for ($c = 0; $c -lt $colCount; $c++) {
                        $cellVal = if ($c -lt $rowArr.Length) { $rowArr[$c] } else { "" }
                        if (-not (Test-CellCondition -CellValue $cellVal -Operator $FilterOperator -FilterValue $FilterValue -FilterValue2 $FilterValue2 -CaseSensitive $CaseSensitive -FilterNum1 $fNum1 -FilterNum2 $fNum2 -FilterDate1 $fDate1 -FilterDate2 $fDate2)) {
                            $rowMatches = $false
                            break
                        }
                    }
                } else {
                    $rowMatches = $false
                    for ($c = 0; $c -lt $colCount; $c++) {
                        $cellVal = if ($c -lt $rowArr.Length) { $rowArr[$c] } else { "" }
                        if (Test-CellCondition -CellValue $cellVal -Operator $FilterOperator -FilterValue $FilterValue -FilterValue2 $FilterValue2 -CaseSensitive $CaseSensitive -FilterNum1 $fNum1 -FilterNum2 $fNum2 -FilterDate1 $fDate1 -FilterDate2 $fDate2) {
                            $rowMatches = $true
                            break
                        }
                    }
                }
            } else {
                $cellVal = if ($filterColIdx -lt $rowArr.Length) { $rowArr[$filterColIdx] } else { "" }
                $rowMatches = Test-CellCondition -CellValue $cellVal -Operator $FilterOperator -FilterValue $FilterValue -FilterValue2 $FilterValue2 -CaseSensitive $CaseSensitive -FilterNum1 $fNum1 -FilterNum2 $fNum2 -FilterDate1 $fDate1 -FilterDate2 $fDate2
            }
        }

        if ($rowMatches -and $hasCustomQuery -and $null -ne $compiledGroups -and $compiledGroups.Count -gt 0) {
            $anyGroupMatched = $false
            foreach ($grp in $compiledGroups) {
                $allInGroupMatched = $true
                foreach ($cl in $grp) {
                    if ($cl.ColIdx -eq -2) {
                        $hitAny = $false
                        for ($c = 0; $c -lt $colCount; $c++) {
                            $cv = if ($c -lt $rowArr.Length) { $rowArr[$c] } else { "" }
                            if (Test-CellCondition -CellValue $cv -Operator $cl.Operator -FilterValue $cl.Value -CaseSensitive $CaseSensitive -FilterNum1 $cl.Num1 -FilterDate1 $cl.Date1) {
                                $hitAny = $true
                                break
                            }
                        }
                        if (-not $hitAny) { $allInGroupMatched = $false; break }
                    } else {
                        $cv = if ($cl.ColIdx -lt $rowArr.Length) { $rowArr[$cl.ColIdx] } else { "" }
                        if (-not (Test-CellCondition -CellValue $cv -Operator $cl.Operator -FilterValue $cl.Value -CaseSensitive $CaseSensitive -FilterNum1 $cl.Num1 -FilterDate1 $cl.Date1)) {
                            $allInGroupMatched = $false
                            break
                        }
                    }
                }
                if ($allInGroupMatched) {
                    $anyGroupMatched = $true
                    break
                }
            }
            $rowMatches = $anyGroupMatched
        }

        if ($rowMatches) { $workingRows.Add($rowArr) }
    }

    $matchedDataRows = $workingRows.Count

    # 2. Sort (keeps empty/non-matching values at the bottom for both Ascending and Descending)
    $effectiveSortType = ""
    if ($hasActiveSort -and $workingRows.Count -gt 1) {
        $effectiveSortType = $SortType
        if ($SortType -eq "Auto") {
            $sampleLimit = [Math]::Min($workingRows.Count, 200)
            $nonEmpty = 0; $numHits = 0; $dateHits = 0
            for ($i = 0; $i -lt $sampleLimit; $i++) {
                $rowArr = $workingRows[$i]
                $v = if ($sortColIdx -lt $rowArr.Length) { $rowArr[$sortColIdx] } else { "" }
                if ([string]::IsNullOrWhiteSpace($v)) { continue }
                $nonEmpty++
                if ($null -ne (ConvertTo-ComparableNumber $v)) { $numHits++ }
                elseif ($null -ne (ConvertTo-ComparableDate $v)) { $dateHits++ }
            }
            if ($nonEmpty -gt 0 -and ($numHits / [double]$nonEmpty) -ge 0.8) {
                $effectiveSortType = "Number"
            } elseif ($nonEmpty -gt 0 -and ($dateHits / [double]$nonEmpty) -ge 0.8) {
                $effectiveSortType = "Date"
            } else {
                $effectiveSortType = "Text"
            }
        }

        $isDesc = ($SortDirection -eq "Descending")
        $keyed = New-Object System.Collections.Generic.List[object] ($workingRows.Count)

        for ($i = 0; $i -lt $workingRows.Count; $i++) {
            $rowArr = $workingRows[$i]
            $raw = if ($sortColIdx -lt $rowArr.Length) { $rowArr[$sortColIdx] } else { "" }
            $hasKey = $false
            $sortKey = $null

            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                if ($effectiveSortType -eq "Number") {
                    $numKey = ConvertTo-ComparableNumber $raw
                    if ($null -ne $numKey) {
                        $hasKey = $true
                        $sortKey = [double]$numKey
                    }
                } elseif ($effectiveSortType -eq "Date") {
                    $dateKey = ConvertTo-ComparableDate $raw
                    if ($null -ne $dateKey) {
                        $hasKey = $true
                        $sortKey = [long]$dateKey.Ticks
                    }
                } else {
                    $hasKey = $true
                    $sortKey = $raw
                }
            }

            $keyed.Add([PSCustomObject]@{
                HasKey = $hasKey
                Key    = $sortKey
                OrigIx = $i
                Row    = $rowArr
            })
        }

        $sortItems = $keyed.ToArray()
        # Sort valid keys first, blanks/invalid last, then tie-break by original index (stable sort)
        $validItems = New-Object System.Collections.Generic.List[object]
        $emptyItems = New-Object System.Collections.Generic.List[object]
        foreach ($item in $sortItems) {
            if ($item.HasKey) { $validItems.Add($item) } else { $emptyItems.Add($item) }
        }

        if ($effectiveSortType -eq "Text") {
            $orderedValid = if ($isDesc) {
                $validItems | Sort-Object -Property @{ Expression = { $_.Key }; Descending = $true }, @{ Expression = { $_.OrigIx }; Ascending = $true }
            } else {
                $validItems | Sort-Object -Property @{ Expression = { $_.Key }; Ascending = $true }, @{ Expression = { $_.OrigIx }; Ascending = $true }
            }
        } else {
            $orderedValid = if ($isDesc) {
                $validItems | Sort-Object -Property @{ Expression = { $_.Key }; Descending = $true }, @{ Expression = { $_.OrigIx }; Ascending = $true }
            } else {
                $validItems | Sort-Object -Property @{ Expression = { $_.Key }; Ascending = $true }, @{ Expression = { $_.OrigIx }; Ascending = $true }
            }
        }

        $workingRows = New-Object System.Collections.Generic.List[object]
        foreach ($it in $orderedValid) { $workingRows.Add($it.Row) }
        foreach ($it in $emptyItems)   { $workingRows.Add($it.Row) }
    }

    # 3. Top N slice
    $finalRows = New-Object System.Collections.Generic.List[object]
    if ($HasHeader -and $null -ne $headerRow) {
        $finalRows.Add($headerRow)
    }

    $take = if ($hasActiveTop) { [Math]::Min($TopN, $workingRows.Count) } else { $workingRows.Count }
    for ($i = 0; $i -lt $take; $i++) {
        $finalRows.Add($workingRows[$i])
    }

    return [PSCustomObject]@{
        Rows              = $finalRows
        RowCount          = $finalRows.Count
        ColCount          = $colCount
        OriginalDataRows  = $originalDataRows
        MatchedDataRows   = $matchedDataRows
        OutputDataRows    = $take
        Applied           = $true
        EffectiveSortType = $effectiveSortType
    }
}

function Get-CsvHeaders {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [ValidateSet("Auto", "Comma", "Semicolon", "Tab", "Pipe")][string]$Delimiter = "Auto",
        [ValidateSet("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")][string]$Encoding = "Auto"
    )

    $enc = Get-TextEncodingFromFile -FilePath $FilePath -EncodingMode $Encoding
    $delim = Resolve-CsvDelimiter -FilePath $FilePath -Encoding $enc -DelimiterMode $Delimiter
    $table = Read-CsvRows -FilePath $FilePath -Encoding $enc -Delimiter $delim
    $headers = @()
    if ($table.RowCount -gt 0) {
        $headers = @($table.Rows[0])
    }
    return [PSCustomObject]@{
        Headers   = $headers
        RowCount  = $table.RowCount
        ColCount  = $table.ColCount
        Encoding  = $enc.WebName
        Delimiter = if ($delim -eq "`t") { "Tab" } else { [string]$delim }
        Table     = $table
    }
}

function Copy-TableData {
    param([Parameter(Mandatory = $true)]$TableData)
    $newRows = New-Object System.Collections.Generic.List[object] ($TableData.RowCount)
    for ($r = 0; $r -lt $TableData.RowCount; $r++) {
        $src = $TableData.Rows[$r]
        $clone = New-Object string[] $src.Length
        [Array]::Copy($src, $clone, $src.Length)
        $newRows.Add($clone)
    }
    return [PSCustomObject]@{
        Rows     = $newRows
        RowCount = $newRows.Count
        ColCount = [int]$TableData.ColCount
    }
}

function Invoke-CellTransform {
    param(
        [AllowEmptyString()][string]$Value,
        [Parameter(Mandatory = $true)][string]$Mode,
        [AllowEmptyString()][string]$Pattern = "",
        [AllowEmptyString()][string]$Replacement = "",
        [bool]$CaseSensitive = $false,
        [object]$CompiledRegex = $null
    )
    if ($null -eq $Value) { return "" }
    switch ($Mode) {
        "UnwrapExcelText" {
            # Turns ="05255072" or ="ABC" into 05255072 or ABC (preserves leading zeros)
            return [System.Text.RegularExpressions.Regex]::Replace($Value, '^\s*="(.*)"\s*$', '$1', [System.Text.RegularExpressions.RegexOptions]::Singleline)
        }
        "RegexReplace" {
            if ([string]::IsNullOrEmpty($Pattern)) { return $Value }
            if ($null -ne $CompiledRegex) {
                return $CompiledRegex.Replace($Value, $Replacement)
            }
            $opts = if ($CaseSensitive) { [System.Text.RegularExpressions.RegexOptions]::None } else { [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
            return [System.Text.RegularExpressions.Regex]::Replace($Value, $Pattern, $Replacement, $opts, [TimeSpan]::FromMilliseconds(250))
        }
        "PlainReplace" {
            if ([string]::IsNullOrEmpty($Pattern)) { return $Value }
            if ($CaseSensitive) {
                return $Value.Replace($Pattern, $Replacement)
            }
            return [System.Text.RegularExpressions.Regex]::Replace($Value, [System.Text.RegularExpressions.Regex]::Escape($Pattern), $Replacement.Replace('$', '$$'), [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        }
        "KeepDigitsOnly" {
            return [System.Text.RegularExpressions.Regex]::Replace($Value, '[^0-9]', '')
        }
        "KeepLettersOnly" {
            return [System.Text.RegularExpressions.Regex]::Replace($Value, '[^A-Za-z\s]', '')
        }
        "TrimWhitespace" {
            return (($Value.Trim()) -replace '\s{2,}', ' ')
        }
        "UpperCase" {
            return $Value.ToUpperInvariant()
        }
        "LowerCase" {
            return $Value.ToLowerInvariant()
        }
        "TitleCase" {
            return [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ToTitleCase($Value.ToLower())
        }
        default {
            throw "Unsupported clean mode: $Mode"
        }
    }
}

function Invoke-TableColumnClean {
    <#
    .SYNOPSIS
        Cleans/transforms cell content in one column (or all columns '*') using Regex,
        plain find/replace, Excel ="..." unwrapping, digit extraction, trim, or case change.
        Returns a new TableData plus change count and sample before/after pairs.
    #>
    param(
        [Parameter(Mandatory = $true)]$TableData,
        [string]$Column = "*",
        [ValidateSet("UnwrapExcelText", "RegexReplace", "PlainReplace", "KeepDigitsOnly", "KeepLettersOnly", "TrimWhitespace", "UpperCase", "LowerCase", "TitleCase")][string]$Mode = "RegexReplace",
        [AllowEmptyString()][string]$Pattern = "",
        [AllowEmptyString()][string]$Replacement = "",
        [bool]$CaseSensitive = $false,
        [bool]$HasHeader = $true,
        [int]$MaxSamples = 10,
        [bool]$PreviewOnly = $false
    )

    $rowCount = [int]$TableData.RowCount
    $colCount = [int]$TableData.ColCount
    $dataStart = if ($HasHeader -and $rowCount -gt 0) { 1 } else { 0 }
    $headers = if ($HasHeader -and $rowCount -gt 0) { $TableData.Rows[0] } else { @(for ($c = 1; $c -le $colCount; $c++) { "Column$c" }) }

    $colIdx = Resolve-TableColumnIndex -ColumnSpec $Column -Headers $headers -ColCount $colCount -AllowAny $true

    # Pre-compile regex once for speed and immediate syntax error reporting
    $compiledRx = $null
    if ($Mode -eq "RegexReplace" -and -not [string]::IsNullOrEmpty($Pattern)) {
        $rxOpts = if ($CaseSensitive) { [System.Text.RegularExpressions.RegexOptions]::None } else { [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
        $compiledRx = New-Object System.Text.RegularExpressions.Regex($Pattern, $rxOpts, [TimeSpan]::FromMilliseconds(250))
    }

    $targetTable = if ($PreviewOnly) { $TableData } else { Copy-TableData -TableData $TableData }
    $changedCount = 0
    $samples = New-Object System.Collections.Generic.List[object]

    for ($r = $dataStart; $r -lt $rowCount; $r++) {
        $rowArr = $targetTable.Rows[$r]
        $startC = if ($colIdx -eq -2) { 0 } else { $colIdx }
        $endC = if ($colIdx -eq -2) { $rowArr.Length - 1 } else { [Math]::Min($colIdx, $rowArr.Length - 1) }

        for ($c = $startC; $c -le $endC; $c++) {
            $oldVal = if ($null -ne $rowArr[$c]) { [string]$rowArr[$c] } else { "" }
            $newVal = Invoke-CellTransform -Value $oldVal -Mode $Mode -Pattern $Pattern -Replacement $Replacement -CaseSensitive $CaseSensitive -CompiledRegex $compiledRx
            if ($newVal -cne $oldVal) {
                $changedCount++
                if ($samples.Count -lt $MaxSamples) {
                    $colLabel = if ($c -lt $headers.Length -and -not [string]::IsNullOrWhiteSpace($headers[$c])) { $headers[$c] } else { "Col$($c + 1)" }
                    $samples.Add([PSCustomObject]@{
                        Row    = ($r + 1 - $dataStart)
                        Column = $colLabel
                        Before = $oldVal
                        After  = $newVal
                    })
                }
                if (-not $PreviewOnly) {
                    $rowArr[$c] = $newVal
                }
            }
        }
    }

    return [PSCustomObject]@{
        Table        = $targetTable
        ChangedCount = $changedCount
        Samples      = $samples
    }
}

function Write-XlsxFromSheets {
    <#
    .SYNOPSIS
        Writes one or more already-parsed/cleaned Sheet objects directly to a standards-compliant .xlsx file.
    #>
    param(
        [Parameter(Mandatory = $true)][object[]]$Sheets,
        [Parameter(Mandatory = $true)][string]$OutputXlsxPath,
        [bool]$FormatHeader = $true,
        [bool]$FreezeHeader = $true,
        [bool]$AutoFilter = $true,
        [bool]$AutoFitColumns = $true,
        [bool]$AutoDetectNumbers = $true,
        [bool]$PreserveLeadingZeros = $true,
        [bool]$Overwrite = $true
    )

    if ($Sheets.Count -eq 0) { throw "No sheets supplied." }

    $outDir = Split-Path -Path $OutputXlsxPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
        [void](New-Item -ItemType Directory -Path $outDir -Force)
    }
    if ((Test-Path -LiteralPath $OutputXlsxPath) -and -not $Overwrite) {
        throw "Output file already exists: $OutputXlsxPath"
    }

    $tempPath = "$OutputXlsxPath.$([Guid]::NewGuid().ToString('N')).tmp"
    try {
        $zip = [System.IO.Compression.ZipFile]::Open($tempPath, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $ctBuilder = New-Object System.Text.StringBuilder
            [void]$ctBuilder.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            [void]$ctBuilder.Append('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
            [void]$ctBuilder.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
            [void]$ctBuilder.Append('<Default Extension="xml" ContentType="application/xml"/>')
            [void]$ctBuilder.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
            [void]$ctBuilder.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
            [void]$ctBuilder.Append('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
            [void]$ctBuilder.Append('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-package.extended-properties+xml"/>')
            for ($i = 1; $i -le $Sheets.Count; $i++) {
                [void]$ctBuilder.Append("<Override PartName=`"/xl/worksheets/sheet$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>")
            }
            [void]$ctBuilder.Append('</Types>')
            Write-ZipEntryText -Archive $zip -EntryPath '[Content_Types].xml' -Content $ctBuilder.ToString()

            $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
                '</Relationships>'
            Write-ZipEntryText -Archive $zip -EntryPath '_rels/.rels' -Content $rootRels

            $utcNow = [DateTime]::UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ")
            $coreXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
                'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
                'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
                '<dc:creator>Local CSV-to-Excel Converter</dc:creator>' +
                "<dcterms:created xsi:type=`"dcterms:W3CDTF`">$utcNow</dcterms:created>" +
                "<dcterms:modified xsi:type=`"dcterms:W3CDTF`">$utcNow</dcterms:modified>" +
                '</cp:coreProperties>'
            Write-ZipEntryText -Archive $zip -EntryPath 'docProps/core.xml' -Content $coreXml

            $appXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
                '<Application>Local CSV-to-Excel Converter</Application>' +
                '</Properties>'
            Write-ZipEntryText -Archive $zip -EntryPath 'docProps/app.xml' -Content $appXml

            $wbBuilder = New-Object System.Text.StringBuilder
            [void]$wbBuilder.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            [void]$wbBuilder.Append('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
            [void]$wbBuilder.Append('<sheets>')
            for ($i = 1; $i -le $Sheets.Count; $i++) {
                $escapedName = ConvertTo-XmlEscaped $Sheets[$i - 1].SheetName
                [void]$wbBuilder.Append("<sheet name=`"$escapedName`" sheetId=`"$i`" r:id=`"rId$i`"/>")
            }
            [void]$wbBuilder.Append('</sheets></workbook>')
            Write-ZipEntryText -Archive $zip -EntryPath 'xl/workbook.xml' -Content $wbBuilder.ToString()

            $wbRelsBuilder = New-Object System.Text.StringBuilder
            [void]$wbRelsBuilder.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            [void]$wbRelsBuilder.Append('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            for ($i = 1; $i -le $Sheets.Count; $i++) {
                [void]$wbRelsBuilder.Append("<Relationship Id=`"rId$i`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$i.xml`"/>")
            }
            $styleRid = $Sheets.Count + 1
            [void]$wbRelsBuilder.Append("<Relationship Id=`"rId$styleRid`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/>")
            [void]$wbRelsBuilder.Append('</Relationships>')
            Write-ZipEntryText -Archive $zip -EntryPath 'xl/_rels/workbook.xml.rels' -Content $wbRelsBuilder.ToString()

            Write-ZipEntryText -Archive $zip -EntryPath 'xl/styles.xml' -Content (Build-StylesXml)

            for ($i = 1; $i -le $Sheets.Count; $i++) {
                $sh = $Sheets[$i - 1]
                Write-WorksheetEntry -Archive $zip -EntryPath "xl/worksheets/sheet$i.xml" -TableData $sh.Table `
                    -FormatHeader $FormatHeader -FreezeHeader $FreezeHeader -AutoFilter $AutoFilter `
                    -AutoFitColumns $AutoFitColumns -AutoDetectNumbers $AutoDetectNumbers `
                    -PreserveLeadingZeros $PreserveLeadingZeros
            }
        } finally {
            $zip.Dispose()
        }

        if (Test-Path -LiteralPath $OutputXlsxPath) {
            try {
                Remove-Item -LiteralPath $OutputXlsxPath -Force -ErrorAction Stop
            } catch {
                throw "Cannot overwrite '$OutputXlsxPath'. Please close it if it is open in Excel."
            }
        }
        Move-Item -LiteralPath $tempPath -Destination $OutputXlsxPath -Force
    } catch {
        if (Test-Path -LiteralPath $tempPath) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
        throw
    }

    $totalRows = 0
    $sheetSummary = @()
    foreach ($sh in $Sheets) {
        $totalRows += $sh.Table.RowCount
        $sheetSummary += [PSCustomObject]@{
            SourcePath       = $sh.SourcePath
            SheetName        = $sh.SheetName
            Rows             = $sh.Table.RowCount
            Columns          = $sh.Table.ColCount
            Encoding         = $sh.Encoding
            Delimiter        = $sh.Delimiter
            OriginalDataRows = $sh.OriginalDataRows
            MatchedDataRows  = $sh.MatchedDataRows
            QueryApplied     = $sh.QueryApplied
        }
    }

    return [PSCustomObject]@{
        OutputPath = $OutputXlsxPath
        SheetCount = $Sheets.Count
        TotalRows  = $totalRows
        Sheets     = $sheetSummary
    }
}

function Convert-CsvFilesToXlsx {
    <#
    .SYNOPSIS
        Converts one or more CSV files into a single multi-sheet .xlsx workbook (or 1-to-1 when passed a single file).
        Supports optional SQL-like filtering, sorting, and Top N row slicing via QueryOptions.
    #>
    param(
        [Parameter(Mandatory = $true)][string[]]$CsvPaths,
        [Parameter(Mandatory = $true)][string]$OutputXlsxPath,
        [ValidateSet("Auto", "Comma", "Semicolon", "Tab", "Pipe")][string]$Delimiter = "Auto",
        [ValidateSet("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")][string]$Encoding = "Auto",
        [bool]$FormatHeader = $true,
        [bool]$FreezeHeader = $true,
        [bool]$AutoFilter = $true,
        [bool]$AutoFitColumns = $true,
        [bool]$AutoDetectNumbers = $true,
        [bool]$PreserveLeadingZeros = $true,
        [bool]$Overwrite = $true,
        $QueryOptions = $null,
        $CleanOptions = $null
    )

    if ($CsvPaths.Count -eq 0) {
        throw "No CSV files supplied."
    }

    foreach ($p in $CsvPaths) {
        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) {
            throw "CSV file not found: $p"
        }
    }

    $outDir = Split-Path -Path $OutputXlsxPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
        [void](New-Item -ItemType Directory -Path $outDir -Force)
    }

    if ((Test-Path -LiteralPath $OutputXlsxPath) -and -not $Overwrite) {
        throw "Output file already exists: $OutputXlsxPath"
    }

    # Parse all CSV inputs into sheets first so we never leave a broken partial workbook
    $usedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $sheets = New-Object System.Collections.Generic.List[object]
    $totalRows = 0

    foreach ($csvPath in $CsvPaths) {
        $enc = Get-TextEncodingFromFile -FilePath $csvPath -EncodingMode $Encoding
        $delim = Resolve-CsvDelimiter -FilePath $csvPath -Encoding $enc -DelimiterMode $Delimiter
        $table = Read-CsvRows -FilePath $csvPath -Encoding $enc -Delimiter $delim

        if ($null -ne $CleanOptions) {
            $cProp = $CleanOptions.PSObject.Properties.Name
            $cCol  = if ($cProp -contains "Column" -and -not [string]::IsNullOrWhiteSpace([string]$CleanOptions.Column)) { [string]$CleanOptions.Column } else { "*" }
            $cMode = if ($cProp -contains "Mode" -and -not [string]::IsNullOrWhiteSpace([string]$CleanOptions.Mode)) { [string]$CleanOptions.Mode } else { "UnwrapExcelText" }
            $cPat  = if ($cProp -contains "Pattern" -and $null -ne $CleanOptions.Pattern) { [string]$CleanOptions.Pattern } else { "" }
            $cRep  = if ($cProp -contains "Replacement" -and $null -ne $CleanOptions.Replacement) { [string]$CleanOptions.Replacement } else { "" }
            $cCase = if ($cProp -contains "CaseSensitive" -and $null -ne $CleanOptions.CaseSensitive) { [bool]$CleanOptions.CaseSensitive } else { $false }
            $cHdr  = if ($cProp -contains "HasHeader" -and $null -ne $CleanOptions.HasHeader) { [bool]$CleanOptions.HasHeader } else { $true }
            $cleanRes = Invoke-TableColumnClean -TableData $table -Column $cCol -Mode $cMode -Pattern $cPat -Replacement $cRep -CaseSensitive $cCase -HasHeader $cHdr
            $table = $cleanRes.Table
        }

        $origDataRows = if ($table.RowCount -gt 0) { $table.RowCount - 1 } else { 0 }
        $matchedDataRows = $origDataRows
        $queryApplied = $false

        if ($null -ne $QueryOptions) {
            $propNames = $QueryOptions.PSObject.Properties.Name
            $hasHdr = if ($propNames -contains "HasHeader" -and $null -ne $QueryOptions.HasHeader) { [bool]$QueryOptions.HasHeader } else { $true }
            $fCol   = if ($propNames -contains "FilterColumn" -and $null -ne $QueryOptions.FilterColumn) { [string]$QueryOptions.FilterColumn } else { "" }
            $fOp    = if ($propNames -contains "FilterOperator" -and -not [string]::IsNullOrWhiteSpace([string]$QueryOptions.FilterOperator)) { [string]$QueryOptions.FilterOperator } else { "None" }
            $fVal   = if ($propNames -contains "FilterValue" -and $null -ne $QueryOptions.FilterValue) { [string]$QueryOptions.FilterValue } else { "" }
            $fVal2  = if ($propNames -contains "FilterValue2" -and $null -ne $QueryOptions.FilterValue2) { [string]$QueryOptions.FilterValue2 } else { "" }
            $cQuery = if ($propNames -contains "CustomQuery" -and $null -ne $QueryOptions.CustomQuery) { [string]$QueryOptions.CustomQuery } else { "" }
            $sqlQ   = if ($propNames -contains "SqlQuery" -and $null -ne $QueryOptions.SqlQuery) { [string]$QueryOptions.SqlQuery } else { "" }
            $fCase  = if ($propNames -contains "CaseSensitive" -and $null -ne $QueryOptions.CaseSensitive) { [bool]$QueryOptions.CaseSensitive } else { $false }
            $sCol   = if ($propNames -contains "SortColumn" -and $null -ne $QueryOptions.SortColumn) { [string]$QueryOptions.SortColumn } else { "" }
            $sDir   = if ($propNames -contains "SortDirection" -and -not [string]::IsNullOrWhiteSpace([string]$QueryOptions.SortDirection)) { [string]$QueryOptions.SortDirection } else { "Descending" }
            $sType  = if ($propNames -contains "SortType" -and -not [string]::IsNullOrWhiteSpace([string]$QueryOptions.SortType)) { [string]$QueryOptions.SortType } else { "Auto" }
            $topN   = if ($propNames -contains "TopN" -and $null -ne $QueryOptions.TopN) { [int]$QueryOptions.TopN } else { 0 }

            $qRes = Invoke-TableFilterAndSort -TableData $table -HasHeader $hasHdr `
                -FilterColumn $fCol -FilterOperator $fOp -FilterValue $fVal -FilterValue2 $fVal2 -CustomQuery $cQuery -SqlQuery $sqlQ -CaseSensitive $fCase `
                -SortColumn $sCol -SortDirection $sDir -SortType $sType -TopN $topN

            $table = $qRes
            $origDataRows = $qRes.OriginalDataRows
            $matchedDataRows = $qRes.MatchedDataRows
            $queryApplied = $qRes.Applied
        }

        $rawSheetName = [System.IO.Path]::GetFileNameWithoutExtension($csvPath)
        $sheetName = ConvertTo-SafeSheetName -RawName $rawSheetName -UsedNames $usedNames
        $delimLabel = if ($delim -eq "`t") { "Tab" } else { [string]$delim }
        $sheets.Add([PSCustomObject]@{
            SourcePath       = $csvPath
            SheetName        = $sheetName
            Encoding         = $enc.WebName
            Delimiter        = $delimLabel
            Table            = $table
            OriginalDataRows = $origDataRows
            MatchedDataRows  = $matchedDataRows
            QueryApplied     = $queryApplied
        })
    }

    return Write-XlsxFromSheets -Sheets $sheets.ToArray() -OutputXlsxPath $OutputXlsxPath `
        -FormatHeader $FormatHeader -FreezeHeader $FreezeHeader -AutoFilter $AutoFilter `
        -AutoFitColumns $AutoFitColumns -AutoDetectNumbers $AutoDetectNumbers `
        -PreserveLeadingZeros $PreserveLeadingZeros -Overwrite $Overwrite
}

function Get-UniqueFilePath {
    param([Parameter(Mandatory = $true)][string]$DesiredPath)
    if (-not (Test-Path -LiteralPath $DesiredPath)) { return $DesiredPath }
    $dir = Split-Path -Path $DesiredPath -Parent
    $base = [System.IO.Path]::GetFileNameWithoutExtension($DesiredPath)
    $ext = [System.IO.Path]::GetExtension($DesiredPath)
    $counter = 1
    while ($true) {
        $candidate = Join-Path $dir "$base ($counter)$ext"
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
        $counter++
    }
}

function Write-ConverterLog {
    param(
        [Parameter(Mandatory = $true)][string]$LogFilePath,
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet("INFO", "OK", "WARN", "ERROR")][string]$Level = "INFO"
    )
    try {
        $logDir = Split-Path -Path $LogFilePath -Parent
        if (-not [string]::IsNullOrWhiteSpace($logDir) -and -not (Test-Path -LiteralPath $logDir)) {
            [void](New-Item -ItemType Directory -Path $logDir -Force)
        }
        $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        $line = "[$ts] [$Level] $Message"
        Add-Content -LiteralPath $LogFilePath -Value $line -Encoding UTF8
    } catch {
        # Never crash conversion just because logging failed
    }
}
