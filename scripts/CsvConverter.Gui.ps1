<#
.SYNOPSIS
    Offline Excel-style CSV Studio (Native Windows Forms).
    View, filter, search, run custom rules, sort, slice Top N, inspect live stats,
    and export real .xlsx files without formulas, uploads, or Python/Node.js.
#>

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
$rootDir = Split-Path -Path $scriptDir -Parent

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

. (Join-Path $scriptDir "CsvToXlsx.Core.ps1")

[System.Windows.Forms.Application]::EnableVisualStyles()

$defaultInputDir     = Join-Path $rootDir "input"
$defaultOutputDir    = Join-Path $rootDir "output"
$defaultProcessedDir = Join-Path $rootDir "processed"
$defaultFailedDir    = Join-Path $rootDir "failed"
$logFile             = Join-Path (Join-Path $rootDir "logs") "converter.log"

foreach ($d in @($defaultInputDir, $defaultOutputDir, $defaultProcessedDir, $defaultFailedDir, (Split-Path -Path $logFile -Parent))) {
    if (-not (Test-Path -LiteralPath $d)) {
        [void](New-Item -ItemType Directory -Path $d -Force)
    }
}

# Excel Theme Palette
$colExcel      = [System.Drawing.Color]::FromArgb(16, 124, 65)    # #107C41
$colExcelDark  = [System.Drawing.Color]::FromArgb(11, 90, 47)     # #0B5A2F
$colExcelSoft  = [System.Drawing.Color]::FromArgb(230, 244, 234)  # #E6F4EA
$colRuleBg     = [System.Drawing.Color]::FromArgb(240, 253, 244)  # #F0FDF4
$colRibbon     = [System.Drawing.Color]::FromArgb(243, 244, 246)  # #F3F4F6
$colTabBar     = [System.Drawing.Color]::FromArgb(229, 231, 235)  # #E5E7EB
$colBorder     = [System.Drawing.Color]::FromArgb(209, 213, 219)  # #D1D5DB
$colGridLine   = [System.Drawing.Color]::FromArgb(212, 212, 212)  # #D4D4D4
$colZebra      = [System.Drawing.Color]::FromArgb(248, 250, 252)  # #F8FAFC
$colSelBg      = [System.Drawing.Color]::FromArgb(209, 250, 229)  # #D1FAE5
$colSelFg      = [System.Drawing.Color]::FromArgb(6, 78, 59)      # #064E3B
$colText       = [System.Drawing.Color]::FromArgb(31, 41, 55)     # #1F2937
$colMuted      = [System.Drawing.Color]::FromArgb(100, 116, 139)  # #64748B
$colDanger     = [System.Drawing.Color]::FromArgb(185, 28, 28)    # #B91C1C
$colWhite      = [System.Drawing.Color]::White

# Unicode glyphs (kept ASCII-safe for PowerShell 5.1)
$glyphUp     = [string][char]0x25B2
$glyphDown   = [string][char]0x25BC
$glyphArrowU = [string][char]0x2191
$glyphArrowD = [string][char]0x2193
$glyphBullet = [string][char]0x2022
$glyphArrowR = [string][char]0x2192

# Fonts
$fontUi       = New-Object System.Drawing.Font("Segoe UI", 9)
$fontUiBold   = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$fontUiSmall  = New-Object System.Drawing.Font("Segoe UI", 8.25)
$fontTitle    = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$fontGrid     = New-Object System.Drawing.Font("Calibri", 10)
$fontGridHdr  = New-Object System.Drawing.Font("Calibri", 10, [System.Drawing.FontStyle]::Bold)
$fontMono     = New-Object System.Drawing.Font("Consolas", 8.5)
$fontEmpty    = New-Object System.Drawing.Font("Segoe UI", 12)

# App State
$script:Sheets = New-Object System.Collections.Generic.List[object]
$script:ActiveSheetIndex = -1
$script:SortDirection = "Descending"
$script:IsWatching = $false
$script:WatchBusy = $false
$script:SuppressAutoApply = $false
$script:GridDisplayCap = 50000
$script:CurrentDataTable = $null
$script:CurrentHeaders = @()
$script:LastQueryResult = $null
$script:CurrentFilterColMap = @() # maps displayed column index -> actual column index

# Export / Parsing Options (configurable via Options... dialog)
$script:Opt = [PSCustomObject]@{
    OutputDir            = $defaultOutputDir
    SaveNextToSource     = $false
    Delimiter            = "Auto"
    Encoding             = "Auto"
    AutoDetectNumbers    = $true
    PreserveLeadingZeros = $true
    StyleHeader          = $true
    FreezeHeader         = $true
    AutoFilter           = $true
    AutoFitColumns       = $true
}

$filterOpMap = @(
    @{ Label = "Contains";          Value = "Contains" },
    @{ Label = "Greater Than (>)";  Value = "GreaterThan" },
    @{ Label = "Greater / Eq (>=)"; Value = "GreaterOrEqual" },
    @{ Label = "Less Than (<)";     Value = "LessThan" },
    @{ Label = "Less / Eq (<=)";    Value = "LessOrEqual" },
    @{ Label = "Equals (=)";        Value = "Equals" },
    @{ Label = "Not Equals (!=)";   Value = "NotEquals" },
    @{ Label = "Between";           Value = "Between" },
    @{ Label = "Starts With";       Value = "StartsWith" },
    @{ Label = "Ends With";         Value = "EndsWith" },
    @{ Label = "Not Contains";      Value = "NotContains" },
    @{ Label = "Matches Regex";     Value = "Regex" },
    @{ Label = "Not Regex";         Value = "NotRegex" },
    @{ Label = "Is Empty";          Value = "IsEmpty" },
    @{ Label = "Not Empty";         Value = "NotEmpty" },
    @{ Label = "None (off)";        Value = "None" }
)

# ==================== MAIN WINDOW ====================
$form = New-Object System.Windows.Forms.Form
$form.Text = "Local CSV $glyphArrowR Excel Studio (100% Offline)"
$form.Size = New-Object System.Drawing.Size(1160, 720)
$form.MinimumSize = New-Object System.Drawing.Size(960, 580)
$form.StartPosition = "CenterScreen"
$form.BackColor = $colWhite
$form.Font = $fontUi
$form.AllowDrop = $true
$form.KeyPreview = $true

# --- 1. TOP EXCEL TITLE BAR ---
$pnlTitle = New-Object System.Windows.Forms.Panel
$pnlTitle.Width = 1144
$pnlTitle.Dock = "Top"
$pnlTitle.Height = 40
$pnlTitle.BackColor = $colExcel

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = "Local CSV $glyphArrowR Excel Studio"
$lblTitle.Font = $fontTitle
$lblTitle.ForeColor = $colWhite
$lblTitle.Location = New-Object System.Drawing.Point(14, 9)
$lblTitle.AutoSize = $true
$pnlTitle.Controls.Add($lblTitle)

$lblActiveFile = New-Object System.Windows.Forms.Label
$lblActiveFile.Text = ""
$lblActiveFile.Font = $fontUi
$lblActiveFile.ForeColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
$lblActiveFile.Location = New-Object System.Drawing.Point(230, 12)
$lblActiveFile.AutoSize = $true
$pnlTitle.Controls.Add($lblActiveFile)

$lblPrivacy = New-Object System.Windows.Forms.Label
$lblPrivacy.Text = "  100% OFFLINE  $glyphBullet  ZERO UPLOADS  "
$lblPrivacy.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Bold)
$lblPrivacy.ForeColor = $colExcelDark
$lblPrivacy.BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
$lblPrivacy.Size = New-Object System.Drawing.Size(230, 22)
$lblPrivacy.Location = New-Object System.Drawing.Point(910, 9)
$lblPrivacy.Anchor = "Top,Right"
$lblPrivacy.TextAlign = "MiddleCenter"
$pnlTitle.Controls.Add($lblPrivacy)

# --- 2. RIBBON TOOLBAR ---
$pnlRibbon = New-Object System.Windows.Forms.Panel
$pnlRibbon.Dock = "Top"
$pnlRibbon.Height = 42
$pnlRibbon.BackColor = $colRibbon
$pnlRibbon.Add_Paint({
    $pen = New-Object System.Drawing.Pen($colBorder, 1)
    $_.Graphics.DrawLine($pen, 0, ($pnlRibbon.Height - 1), $pnlRibbon.Width, ($pnlRibbon.Height - 1))
    $pen.Dispose()
})

function New-RibbonButton {
    param([string]$Text, [int]$X, [int]$W, [bool]$Primary = $false)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, 6)
    $b.Size = New-Object System.Drawing.Size($W, 29)
    $b.FlatStyle = "Flat"
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    if ($Primary) {
        $b.BackColor = $colExcel
        $b.ForeColor = $colWhite
        $b.Font = $fontUiBold
        $b.FlatAppearance.BorderSize = 0
    } else {
        $b.BackColor = $colWhite
        $b.ForeColor = $colText
        $b.Font = $fontUi
        $b.FlatAppearance.BorderColor = $colBorder
    }
    return $b
}

$btnOpenCsv    = New-RibbonButton -Text "Open CSV..." -X 10 -W 98
$btnAddFolder  = New-RibbonButton -Text "Add Folder..." -X 114 -W 96
$btnExportView = New-RibbonButton -Text "Export View (.xlsx)" -X 220 -W 148 -Primary $true
$btnExportAll  = New-RibbonButton -Text "Export All Sheets" -X 374 -W 122
$btnClean      = New-RibbonButton -Text "Clean / Regex..." -X 506 -W 126
$btnWatch      = New-RibbonButton -Text "Auto-Watch: OFF" -X 642 -W 124
$btnOptions    = New-RibbonButton -Text "Options..." -X 772 -W 84
$btnOpenOut    = New-RibbonButton -Text "Open Output" -X 862 -W 96
$btnToggleLog  = New-RibbonButton -Text "Activity Log" -X 964 -W 94

$btnClean.BackColor = $colExcelSoft
$btnClean.ForeColor = $colExcelDark
$btnClean.Font = $fontUiBold
$btnClean.FlatAppearance.BorderColor = $colExcel

foreach ($b in @($btnOpenCsv, $btnAddFolder, $btnExportView, $btnExportAll, $btnClean, $btnWatch, $btnOptions, $btnOpenOut, $btnToggleLog)) {
    $pnlRibbon.Controls.Add($b)
}

# --- 3. FILTER, SEARCH, SORT & TOP N BAR ---
$pnlFilter = New-Object System.Windows.Forms.Panel
$pnlFilter.Dock = "Top"
$pnlFilter.Height = 40
$pnlFilter.BackColor = $colWhite
$pnlFilter.Add_Paint({
    $pen = New-Object System.Drawing.Pen($colBorder, 1)
    $_.Graphics.DrawLine($pen, 0, ($pnlFilter.Height - 1), $pnlFilter.Width, ($pnlFilter.Height - 1))
    $pen.Dispose()
})

$lblF = New-Object System.Windows.Forms.Label
$lblF.Text = "Filter:"
$lblF.Font = $fontUiBold
$lblF.ForeColor = $colText
$lblF.Location = New-Object System.Drawing.Point(8, 11)
$lblF.AutoSize = $true
$pnlFilter.Controls.Add($lblF)

$cmbFilterCol = New-Object System.Windows.Forms.ComboBox
$cmbFilterCol.DropDownStyle = "DropDown"
$cmbFilterCol.Font = $fontUi
$cmbFilterCol.Location = New-Object System.Drawing.Point(48, 8)
$cmbFilterCol.Size = New-Object System.Drawing.Size(126, 24)
[void]$cmbFilterCol.Items.Add("(Any column)")
$cmbFilterCol.SelectedIndex = 0
$pnlFilter.Controls.Add($cmbFilterCol)

$cmbFilterOp = New-Object System.Windows.Forms.ComboBox
$cmbFilterOp.DropDownStyle = "DropDownList"
$cmbFilterOp.Font = $fontUi
$cmbFilterOp.Location = New-Object System.Drawing.Point(179, 8)
$cmbFilterOp.Size = New-Object System.Drawing.Size(124, 24)
foreach ($op in $filterOpMap) { [void]$cmbFilterOp.Items.Add($op.Label) }
$cmbFilterOp.SelectedIndex = 0 # Contains by default (typing instantly searches!)
$pnlFilter.Controls.Add($cmbFilterOp)

$txtFilterVal = New-Object System.Windows.Forms.TextBox
$txtFilterVal.Font = $fontUi
$txtFilterVal.Location = New-Object System.Drawing.Point(308, 8)
$txtFilterVal.Size = New-Object System.Drawing.Size(192, 24)
$pnlFilter.Controls.Add($txtFilterVal)

$lblTo = New-Object System.Windows.Forms.Label
$lblTo.Text = "to"
$lblTo.Font = $fontUiSmall
$lblTo.Location = New-Object System.Drawing.Point(416, 12)
$lblTo.AutoSize = $true
$lblTo.Visible = $false
$pnlFilter.Controls.Add($lblTo)

$txtFilterVal2 = New-Object System.Windows.Forms.TextBox
$txtFilterVal2.Font = $fontUi
$txtFilterVal2.Location = New-Object System.Drawing.Point(432, 8)
$txtFilterVal2.Size = New-Object System.Drawing.Size(70, 24)
$txtFilterVal2.Visible = $false
$pnlFilter.Controls.Add($txtFilterVal2)

$lblS = New-Object System.Windows.Forms.Label
$lblS.Text = "Sort:"
$lblS.Font = $fontUiBold
$lblS.ForeColor = $colText
$lblS.Location = New-Object System.Drawing.Point(512, 11)
$lblS.AutoSize = $true
$pnlFilter.Controls.Add($lblS)

$cmbSortCol = New-Object System.Windows.Forms.ComboBox
$cmbSortCol.DropDownStyle = "DropDown"
$cmbSortCol.Font = $fontUi
$cmbSortCol.Location = New-Object System.Drawing.Point(546, 8)
$cmbSortCol.Size = New-Object System.Drawing.Size(124, 24)
[void]$cmbSortCol.Items.Add("(No sorting)")
$cmbSortCol.SelectedIndex = 0
$pnlFilter.Controls.Add($cmbSortCol)

$btnSortDir = New-Object System.Windows.Forms.Button
$btnSortDir.Text = "$glyphArrowD Desc"
$btnSortDir.Font = $fontUiSmall
$btnSortDir.Location = New-Object System.Drawing.Point(674, 7)
$btnSortDir.Size = New-Object System.Drawing.Size(60, 25)
$btnSortDir.FlatStyle = "Flat"
$btnSortDir.FlatAppearance.BorderColor = $colBorder
$btnSortDir.BackColor = $colRibbon
$pnlFilter.Controls.Add($btnSortDir)

$lblTop = New-Object System.Windows.Forms.Label
$lblTop.Text = "Top:"
$lblTop.Font = $fontUiBold
$lblTop.Location = New-Object System.Drawing.Point(742, 11)
$lblTop.AutoSize = $true
$pnlFilter.Controls.Add($lblTop)

$numTopN = New-Object System.Windows.Forms.NumericUpDown
$numTopN.Font = $fontUi
$numTopN.Location = New-Object System.Drawing.Point(774, 8)
$numTopN.Size = New-Object System.Drawing.Size(62, 24)
$numTopN.Minimum = 0
$numTopN.Maximum = 1048575
$numTopN.Value = 0
$pnlFilter.Controls.Add($numTopN)

$btnApply = New-RibbonButton -Text "Apply" -X 844 -W 64 -Primary $true
$btnApply.Location = New-Object System.Drawing.Point(844, 7)
$btnApply.Height = 25
$pnlFilter.Controls.Add($btnApply)

$btnReset = New-RibbonButton -Text "Reset" -X 913 -W 58
$btnReset.Location = New-Object System.Drawing.Point(913, 7)
$btnReset.Height = 25
$pnlFilter.Controls.Add($btnReset)

$btnToggleRule = New-RibbonButton -Text "Rule Bar $glyphDown" -X 976 -W 82
$btnToggleRule.Location = New-Object System.Drawing.Point(976, 7)
$btnToggleRule.Height = 25
$pnlFilter.Controls.Add($btnToggleRule)

# --- 4. CUSTOM RULE BAR (SQL-LIKE, NO FORMULAS) ---
$pnlRule = New-Object System.Windows.Forms.Panel
$pnlRule.Width = 1144
$pnlRule.Dock = "Top"
$pnlRule.Height = 36
$pnlRule.BackColor = $colRuleBg
$pnlRule.Add_Paint({
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(187, 247, 208), 1)
    $_.Graphics.DrawLine($pen, 0, ($pnlRule.Height - 1), $pnlRule.Width, ($pnlRule.Height - 1))
    $pen.Dispose()
})

$lblRule = New-Object System.Windows.Forms.Label
$lblRule.Text = "SQL / Rule:"
$lblRule.Font = $fontUiBold
$lblRule.ForeColor = $colExcelDark
$lblRule.Location = New-Object System.Drawing.Point(10, 9)
$lblRule.AutoSize = $true
$pnlRule.Controls.Add($lblRule)

$txtCustomRule = New-Object System.Windows.Forms.TextBox
$txtCustomRule.Font = $fontMono
$txtCustomRule.Location = New-Object System.Drawing.Point(98, 7)
$txtCustomRule.Size = New-Object System.Drawing.Size(622, 22)
$txtCustomRule.Anchor = "Top,Left,Right"
$pnlRule.Controls.Add($txtCustomRule)

$btnRunRule = New-RibbonButton -Text "Run Rule" -X 728 -W 84 -Primary $true
$btnRunRule.Location = New-Object System.Drawing.Point(728, 6)
$btnRunRule.Height = 24
$btnRunRule.Anchor = "Top,Right"
$pnlRule.Controls.Add($btnRunRule)

$btnExamples = New-RibbonButton -Text "Examples $glyphDown" -X 818 -W 96
$btnExamples.Location = New-Object System.Drawing.Point(818, 6)
$btnExamples.Height = 24
$btnExamples.Anchor = "Top,Right"
$pnlRule.Controls.Add($btnExamples)

$chkMatchCase = New-Object System.Windows.Forms.CheckBox
$chkMatchCase.Text = "Match case"
$chkMatchCase.Font = $fontUiSmall
$chkMatchCase.ForeColor = $colText
$chkMatchCase.Location = New-Object System.Drawing.Point(926, 9)
$chkMatchCase.AutoSize = $true
$chkMatchCase.Anchor = "Top,Right"
$pnlRule.Controls.Add($chkMatchCase)

$lblRuleHint = New-Object System.Windows.Forms.Label
$lblRuleHint.Text = "AND / OR ok"
$lblRuleHint.Font = $fontUiSmall
$lblRuleHint.ForeColor = $colExcelDark
$lblRuleHint.Location = New-Object System.Drawing.Point(1042, 10)
$lblRuleHint.AutoSize = $true
$lblRuleHint.Anchor = "Top,Right"
$pnlRule.Controls.Add($lblRuleHint)

# --- 5. EXCEL CELL INSPECTOR BAR (Name Box | Cell Value) ---
$pnlFormula = New-Object System.Windows.Forms.Panel
$pnlFormula.Width = 1144
$pnlFormula.Dock = "Top"
$pnlFormula.Height = 28
$pnlFormula.BackColor = $colWhite
$pnlFormula.Add_Paint({
    $pen = New-Object System.Drawing.Pen($colBorder, 1)
    $_.Graphics.DrawLine($pen, 0, ($pnlFormula.Height - 1), $pnlFormula.Width, ($pnlFormula.Height - 1))
    $_.Graphics.DrawLine($pen, 78, 3, 78, ($pnlFormula.Height - 4))
    $pen.Dispose()
})

$lblCellRef = New-Object System.Windows.Forms.Label
$lblCellRef.Text = "A1"
$lblCellRef.Font = $fontUiBold
$lblCellRef.ForeColor = $colText
$lblCellRef.Location = New-Object System.Drawing.Point(4, 3)
$lblCellRef.Size = New-Object System.Drawing.Size(70, 22)
$lblCellRef.TextAlign = "MiddleCenter"
$pnlFormula.Controls.Add($lblCellRef)

$lblCellTag = New-Object System.Windows.Forms.Label
$lblCellTag.Text = "cell"
$lblCellTag.Font = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Italic)
$lblCellTag.ForeColor = $colMuted
$lblCellTag.Location = New-Object System.Drawing.Point(86, 6)
$lblCellTag.AutoSize = $true
$pnlFormula.Controls.Add($lblCellTag)

$txtCellPreview = New-Object System.Windows.Forms.TextBox
$txtCellPreview.ReadOnly = $true
$txtCellPreview.BorderStyle = "None"
$txtCellPreview.BackColor = $colWhite
$txtCellPreview.ForeColor = $colText
$txtCellPreview.Font = $fontGrid
$txtCellPreview.Location = New-Object System.Drawing.Point(116, 6)
$txtCellPreview.Size = New-Object System.Drawing.Size(1012, 18)
$txtCellPreview.Anchor = "Top,Left,Right"
$pnlFormula.Controls.Add($txtCellPreview)

# --- BOTTOM 1: COLLAPSIBLE ACTIVITY LOG ---
$pnlLog = New-Object System.Windows.Forms.Panel
$pnlLog.Dock = "Bottom"
$pnlLog.Height = 112
$pnlLog.BackColor = [System.Drawing.Color]::FromArgb(24, 31, 42)
$pnlLog.Visible = $false

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true
$txtLog.ReadOnly = $true
$txtLog.ScrollBars = "Vertical"
$txtLog.Dock = "Fill"
$txtLog.BorderStyle = "None"
$txtLog.Font = $fontMono
$txtLog.BackColor = [System.Drawing.Color]::FromArgb(24, 31, 42)
$txtLog.ForeColor = [System.Drawing.Color]::FromArgb(229, 231, 235)
$pnlLog.Controls.Add($txtLog)

# --- BOTTOM 2: EXCEL STATUS BAR (Row Counts + Instant Auto-Stats!) ---
$pnlStatus = New-Object System.Windows.Forms.Panel
$pnlStatus.Width = 1144
$pnlStatus.Dock = "Bottom"
$pnlStatus.Height = 26
$pnlStatus.BackColor = $colExcel

$lblStatusLeft = New-Object System.Windows.Forms.Label
$lblStatusLeft.Text = "  Ready  $glyphBullet  Open or drag-and-drop any .csv file to view it like Excel"
$lblStatusLeft.Font = $fontUiSmall
$lblStatusLeft.ForeColor = $colWhite
$lblStatusLeft.Location = New-Object System.Drawing.Point(6, 5)
$lblStatusLeft.Size = New-Object System.Drawing.Size(580, 18)
$lblStatusLeft.Anchor = "Top,Left"
$pnlStatus.Controls.Add($lblStatusLeft)

$lblStatusRight = New-Object System.Windows.Forms.Label
$lblStatusRight.Text = ""
$lblStatusRight.Font = New-Object System.Drawing.Font("Segoe UI", 8.25, [System.Drawing.FontStyle]::Bold)
$lblStatusRight.ForeColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
$lblStatusRight.Location = New-Object System.Drawing.Point(590, 5)
$lblStatusRight.Size = New-Object System.Drawing.Size(540, 18)
$lblStatusRight.Anchor = "Top,Left,Right"
$lblStatusRight.TextAlign = "MiddleRight"
$pnlStatus.Controls.Add($lblStatusRight)

# --- BOTTOM 3: EXCEL SHEET TABS BAR ---
$pnlTabs = New-Object System.Windows.Forms.Panel
$pnlTabs.Width = 1144
$pnlTabs.Dock = "Bottom"
$pnlTabs.Height = 30
$pnlTabs.BackColor = $colTabBar
$pnlTabs.Add_Paint({
    $pen = New-Object System.Drawing.Pen($colBorder, 1)
    $_.Graphics.DrawLine($pen, 0, 0, $pnlTabs.Width, 0)
    $pen.Dispose()
})

$btnAddTab = New-Object System.Windows.Forms.Button
$btnAddTab.Text = "+"
$btnAddTab.Font = $fontUiBold
$btnAddTab.Location = New-Object System.Drawing.Point(6, 3)
$btnAddTab.Size = New-Object System.Drawing.Size(26, 24)
$btnAddTab.FlatStyle = "Flat"
$btnAddTab.FlatAppearance.BorderColor = $colBorder
$btnAddTab.BackColor = $colRibbon
$btnAddTab.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlTabs.Controls.Add($btnAddTab)

$flowTabs = New-Object System.Windows.Forms.FlowLayoutPanel
$flowTabs.Location = New-Object System.Drawing.Point(38, 1)
$flowTabs.Size = New-Object System.Drawing.Size(1098, 28)
$flowTabs.Anchor = "Top,Left,Right"
$flowTabs.WrapContents = $false
$flowTabs.AutoScroll = $true
$flowTabs.BackColor = $colTabBar
$pnlTabs.Controls.Add($flowTabs)

# --- CENTER: EXCEL SPREADSHEET GRID ---
$pnlGridHost = New-Object System.Windows.Forms.Panel
$pnlGridHost.Dock = "Fill"
$pnlGridHost.BackColor = $colWhite

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = "Fill"
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.AllowUserToResizeRows = $false
$grid.AllowDrop = $true
$grid.BackgroundColor = $colWhite
$grid.BorderStyle = "None"
$grid.CellBorderStyle = "Single"
$grid.GridColor = $colGridLine
$grid.ColumnHeadersBorderStyle = "Single"
$grid.RowHeadersBorderStyle = "Single"
$grid.RowHeadersWidth = 54
$grid.RowTemplate.Height = 22
$grid.ColumnHeadersHeight = 30
$grid.ColumnHeadersHeightSizeMode = "DisableResizing"
$grid.EnableHeadersVisualStyles = $false
$grid.SelectionMode = "CellSelect"
$grid.MultiSelect = $true
$grid.ClipboardCopyMode = "EnableAlwaysIncludeHeaderText"
$grid.AutoSizeColumnsMode = "None"
$grid.Font = $fontGrid
$grid.DefaultCellStyle.SelectionBackColor = $colSelBg
$grid.DefaultCellStyle.SelectionForeColor = $colSelFg
$grid.DefaultCellStyle.ForeColor = $colText
$grid.DefaultCellStyle.BackColor = $colWhite
$grid.DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(3, 0, 3, 0)
$grid.AlternatingRowsDefaultCellStyle.BackColor = $colZebra
$grid.ColumnHeadersDefaultCellStyle.BackColor = $colRibbon
$grid.ColumnHeadersDefaultCellStyle.ForeColor = $colText
$grid.ColumnHeadersDefaultCellStyle.Font = $fontGridHdr
$grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = $colExcelSoft
$grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = $colExcelDark
$grid.RowHeadersDefaultCellStyle.BackColor = $colRibbon
$grid.RowHeadersDefaultCellStyle.ForeColor = $colMuted
$grid.RowHeadersDefaultCellStyle.Font = $fontUiSmall
$grid.RowHeadersDefaultCellStyle.SelectionBackColor = $colExcelSoft
$grid.RowHeadersDefaultCellStyle.SelectionForeColor = $colExcelDark
$grid.RowHeadersDefaultCellStyle.Alignment = "MiddleCenter"

# Enable DoubleBuffered on DataGridView for silky smooth scrolling
try {
    $pi = $grid.GetType().GetProperty("DoubleBuffered", [System.Reflection.BindingFlags]"Instance,NonPublic")
    if ($pi) { $pi.SetValue($grid, $true, $null) }
} catch {}

# Empty State Overlay
$pnlEmpty = New-Object System.Windows.Forms.Panel
$pnlEmpty.Dock = "Fill"
$pnlEmpty.BackColor = [System.Drawing.Color]::FromArgb(250, 251, 252)
$pnlEmpty.AllowDrop = $true

$lblEmptyTitle = New-Object System.Windows.Forms.Label
$lblEmptyTitle.Text = "Drop any CSV file here to open it in Excel-style view"
$lblEmptyTitle.Font = $fontEmpty
$lblEmptyTitle.ForeColor = $colText
$lblEmptyTitle.AutoSize = $false
$lblEmptyTitle.TextAlign = "MiddleCenter"
$lblEmptyTitle.Size = New-Object System.Drawing.Size(700, 36)
$pnlEmpty.Controls.Add($lblEmptyTitle)

$lblEmptySub = New-Object System.Windows.Forms.Label
$lblEmptySub.Text = "Click 'Open CSV...' above or drag files onto this window.  100% offline  $glyphBullet  Filter, Search, Sort, Top N  $glyphBullet  No formulas needed"
$lblEmptySub.Font = $fontUi
$lblEmptySub.ForeColor = $colMuted
$lblEmptySub.AutoSize = $false
$lblEmptySub.TextAlign = "MiddleCenter"
$lblEmptySub.Size = New-Object System.Drawing.Size(760, 26)
$pnlEmpty.Controls.Add($lblEmptySub)

$pnlEmpty.Add_Resize({
    $cx = [int](($pnlEmpty.Width - $lblEmptyTitle.Width) / 2)
    $cy = [int](($pnlEmpty.Height - 70) / 2)
    $lblEmptyTitle.Location = New-Object System.Drawing.Point([Math]::Max(10, $cx), [Math]::Max(20, $cy))
    $cx2 = [int](($pnlEmpty.Width - $lblEmptySub.Width) / 2)
    $lblEmptySub.Location = New-Object System.Drawing.Point([Math]::Max(10, $cx2), ([Math]::Max(20, $cy) + 38))
})

$pnlGridHost.Controls.Add($grid)
$pnlGridHost.Controls.Add($pnlEmpty)
$pnlEmpty.BringToFront()

# Add docked panels to form in exact outer -> inner order
$form.Controls.Add($pnlGridHost)
$form.Controls.Add($pnlFormula)
$form.Controls.Add($pnlRule)
$form.Controls.Add($pnlFilter)
$form.Controls.Add($pnlRibbon)
$form.Controls.Add($pnlTitle)
$form.Controls.Add($pnlTabs)
$form.Controls.Add($pnlStatus)
$form.Controls.Add($pnlLog)

# Draw Excel-style 1-based row numbers cleanly on row headers
$grid.Add_RowPostPaint({
    $rowNum = ($_.RowIndex + 1).ToString()
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = "Center"
    $sf.LineAlignment = "Center"
    $rect = New-Object System.Drawing.RectangleF(
        $_.RowBounds.Left, $_.RowBounds.Top,
        ($grid.RowHeadersWidth - 2), $_.RowBounds.Height
    )
    $brush = New-Object System.Drawing.SolidBrush($colMuted)
    $_.Graphics.DrawString($rowNum, $fontUiSmall, $brush, $rect, $sf)
    $brush.Dispose()
    $sf.Dispose()
})

# ==================== RIGHT-CLICK CONTEXT MENU ====================
$ctxCell = New-Object System.Windows.Forms.ContextMenuStrip
$miFilterEq       = $ctxCell.Items.Add("Filter column = cell value")
$miFilterNeq      = $ctxCell.Items.Add("Filter column != cell value")
$miFilterContains = $ctxCell.Items.Add("Filter column contains cell value")
$miFilterGt       = $ctxCell.Items.Add("Filter column > cell value")
$miFilterLt       = $ctxCell.Items.Add("Filter column < cell value")
[void]$ctxCell.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$miSortDesc       = $ctxCell.Items.Add("Sort column High $glyphArrowR Low")
$miSortAsc        = $ctxCell.Items.Add("Sort column Low $glyphArrowR High")
[void]$ctxCell.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$miUnwrapCol      = $ctxCell.Items.Add('Unwrap ="..." in column')
$miCleanCol       = $ctxCell.Items.Add("Clean / Regex Replace column...")
[void]$ctxCell.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$miCopyCell       = $ctxCell.Items.Add("Copy Cell")
$miCopyRow        = $ctxCell.Items.Add("Copy Row")
[void]$ctxCell.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$miClearFilters   = $ctxCell.Items.Add("Clear Filter && Sort")
$grid.ContextMenuStrip = $ctxCell

$script:CtxColIdx = -1
$script:CtxCellVal = ""

# ==================== HELPERS ====================
function Add-GuiLog {
    param([string]$Message, [string]$Level = "INFO")
    $ts = Get-Date -Format "HH:mm:ss"
    $txtLog.AppendText("[$ts] [$Level] $Message`r`n")
    $txtLog.SelectionStart = $txtLog.TextLength
    $txtLog.ScrollToCaret()
    Write-ConverterLog -LogFilePath $logFile -Level $Level -Message $Message
}

function Set-FilterOperatorByValue {
    param([string]$OpValue)
    for ($i = 0; $i -lt $filterOpMap.Count; $i++) {
        if ($filterOpMap[$i].Value -eq $OpValue) {
            $cmbFilterOp.SelectedIndex = $i
            return
        }
    }
}

function Get-CurrentQueryOptions {
    $opIdx = $cmbFilterOp.SelectedIndex
    $opVal = if ($opIdx -ge 0 -and $opIdx -lt $filterOpMap.Count) { $filterOpMap[$opIdx].Value } else { "None" }
    $fVal = $txtFilterVal.Text
    $fVal2 = $txtFilterVal2.Text

    # Treat empty value box as no simple filter (except IsEmpty / NotEmpty)
    $effectiveOp = $opVal
    if ($opVal -notin @("None", "IsEmpty", "NotEmpty", "Between") -and [string]::IsNullOrEmpty($fVal)) {
        $effectiveOp = "None"
    }
    if ($opVal -eq "Between" -and ([string]::IsNullOrEmpty($fVal) -or [string]::IsNullOrEmpty($fVal2))) {
        $effectiveOp = "None"
    }

    $fColRaw = $cmbFilterCol.Text.Trim()
    $fCol = if ($fColRaw -eq "(Any column)" -or [string]::IsNullOrWhiteSpace($fColRaw)) { "*" } else { $fColRaw }

    $cQuery = $txtCustomRule.Text.Trim()

    $sColRaw = $cmbSortCol.Text.Trim()
    $sCol = if ($sColRaw -eq "(No sorting)" -or [string]::IsNullOrWhiteSpace($sColRaw)) { "" } else { $sColRaw }

    $topN = [int]$numTopN.Value

    if (($effectiveOp -eq "None") -and [string]::IsNullOrWhiteSpace($cQuery) -and [string]::IsNullOrWhiteSpace($sCol) -and ($topN -le 0)) {
        return $null
    }

    return [PSCustomObject]@{
        HasHeader      = $true
        FilterColumn   = $fCol
        FilterOperator = $effectiveOp
        FilterValue    = $fVal
        FilterValue2   = $fVal2
        CustomQuery    = $cQuery
        CaseSensitive  = $chkMatchCase.Checked
        SortColumn     = $sCol
        SortDirection  = $script:SortDirection
        SortType       = "Auto"
        TopN           = $topN
    }
}

function Update-SelectionStats {
    if ($null -eq $grid.DataSource -or $grid.SelectedCells.Count -eq 0) {
        $lblStatusRight.Text = ""
        $lblCellRef.Text = ""
        $txtCellPreview.Text = ""
        return
    }

    # Update active cell inspector bar
    if ($null -ne $grid.CurrentCell) {
        $cIdx = $grid.CurrentCell.ColumnIndex
        $rIdx = $grid.CurrentCell.RowIndex
        if ($cIdx -ge 0 -and $rIdx -ge 0) {
            $colLetter = ConvertTo-ExcelColumnName ($cIdx + 1)
            $lblCellRef.Text = "$colLetter$($rIdx + 1)"
            $v = $grid.CurrentCell.Value
            $txtCellPreview.Text = if ($null -ne $v -and $v -ne [DBNull]::Value) { ([string]$v) -replace "`r?`n", "  |  " } else { "" }
        }
    }

    # Compute Excel-like Count / Sum / Avg / Min / Max for selected cells (capped at 15000 cells for instant feel)
    $selCount = $grid.SelectedCells.Count
    $sampleMax = 15000
    $checkCount = [Math]::Min($selCount, $sampleMax)
    $nonEmpty = 0
    $numCount = 0
    $sum = 0.0
    $min = [double]::PositiveInfinity
    $max = [double]::NegativeInfinity

    for ($i = 0; $i -lt $checkCount; $i++) {
        $cell = $grid.SelectedCells[$i]
        $val = $cell.Value
        if ($null -eq $val -or $val -eq [DBNull]::Value) { continue }
        $s = [string]$val
        if ([string]::IsNullOrWhiteSpace($s)) { continue }
        $nonEmpty++
        $num = ConvertTo-ComparableNumber $s
        if ($null -ne $num) {
            $numCount++
            $sum += $num
            if ($num -lt $min) { $min = $num }
            if ($num -gt $max) { $max = $num }
        }
    }

    $parts = @()
    if ($nonEmpty -gt 0) { $parts += "Count: $nonEmpty" }
    if ($numCount -gt 1) {
        $avg = $sum / $numCount
        $parts += "Sum: $($sum.ToString('#,##0.##'))"
        $parts += "Avg: $($avg.ToString('#,##0.##'))"
        $parts += "Min: $($min.ToString('#,##0.##'))"
        $parts += "Max: $($max.ToString('#,##0.##'))"
    } elseif ($numCount -eq 1 -and $selCount -eq 1) {
        $parts += "Num: $($sum.ToString('#,##0.##'))"
    }
    $lblStatusRight.Text = ($parts -join "    ") + "  "
}

function Rebuild-SheetTabs {
    $flowTabs.SuspendLayout()
    $flowTabs.Controls.Clear()

    for ($i = 0; $i -lt $script:Sheets.Count; $i++) {
        $sh = $script:Sheets[$i]
        $isActive = ($i -eq $script:ActiveSheetIndex)
        $tabName = [System.IO.Path]::GetFileName($sh.Path)
        $btn = New-Object System.Windows.Forms.Button
        $btn.Text = "  $tabName  "
        $btn.AutoSize = $true
        $btn.Height = 25
        $btn.Margin = New-Object System.Windows.Forms.Padding(1, 2, 1, 0)
        $btn.FlatStyle = "Flat"
        $btn.Tag = $i
        $btn.Cursor = [System.Windows.Forms.Cursors]::Hand

        if ($isActive) {
            $btn.BackColor = $colWhite
            $btn.ForeColor = $colExcelDark
            $btn.Font = $fontUiBold
            $btn.FlatAppearance.BorderColor = $colExcel
            $btn.FlatAppearance.BorderSize = 1
        } else {
            $btn.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
            $btn.ForeColor = $colMuted
            $btn.Font = $fontUiSmall
            $btn.FlatAppearance.BorderColor = $colBorder
            $btn.FlatAppearance.BorderSize = 1
        }

        $btn.Add_Click({
            $idx = [int]$this.Tag
            Select-SheetTab -Index $idx
        })

        $tabCtx = New-Object System.Windows.Forms.ContextMenuStrip
        $miCloseTab = $tabCtx.Items.Add("Close Tab")
        $miCloseTab.Tag = $i
        $miCloseTab.Add_Click({
            Remove-SheetTab -Index ([int]$this.Tag)
        })
        $btn.ContextMenuStrip = $tabCtx

        $flowTabs.Controls.Add($btn)
    }

    $flowTabs.ResumeLayout()
}

function Populate-ColumnDropdowns {
    param([string[]]$Headers)
    $script:SuppressAutoApply = $true
    try {
        $prevF = $cmbFilterCol.Text
        $prevS = $cmbSortCol.Text

        $cmbFilterCol.Items.Clear()
        [void]$cmbFilterCol.Items.Add("(Any column)")
        $cmbSortCol.Items.Clear()
        [void]$cmbSortCol.Items.Add("(No sorting)")

        foreach ($h in $Headers) {
            if (-not [string]::IsNullOrWhiteSpace($h)) {
                [void]$cmbFilterCol.Items.Add($h)
                [void]$cmbSortCol.Items.Add($h)
            }
        }

        if ($cmbFilterCol.Items.Contains($prevF)) { $cmbFilterCol.SelectedItem = $prevF } else { $cmbFilterCol.SelectedIndex = 0 }
        if ($cmbSortCol.Items.Contains($prevS))   { $cmbSortCol.SelectedItem = $prevS }   else { $cmbSortCol.SelectedIndex = 0 }
    } finally {
        $script:SuppressAutoApply = $false
    }
}

function Render-ActiveSheet {
    if ($script:ActiveSheetIndex -lt 0 -or $script:ActiveSheetIndex -ge $script:Sheets.Count) {
        $grid.DataSource = $null
        $pnlEmpty.Visible = $true
        $pnlEmpty.BringToFront()
        $lblActiveFile.Text = ""
        $lblStatusLeft.Text = "  Ready  $glyphBullet  Open or drag-and-drop any .csv file to view it like Excel"
        $lblStatusRight.Text = ""
        $lblCellRef.Text = ""
        $txtCellPreview.Text = ""
        return
    }

    $sh = $script:Sheets[$script:ActiveSheetIndex]
    $lblActiveFile.Text = "$glyphBullet  $([System.IO.Path]::GetFileName($sh.Path))"
    $pnlEmpty.Visible = $false

    $table = $sh.Info.Table
    $qOpts = Get-CurrentQueryOptions
    $sortColActive = ""
    $sortDirActive = $script:SortDirection

    try {
        if ($null -ne $qOpts) {
            $qRes = Invoke-TableFilterAndSort -TableData $table -HasHeader $qOpts.HasHeader `
                -FilterColumn $qOpts.FilterColumn -FilterOperator $qOpts.FilterOperator `
                -FilterValue $qOpts.FilterValue -FilterValue2 $qOpts.FilterValue2 `
                -CustomQuery $qOpts.CustomQuery -CaseSensitive $qOpts.CaseSensitive `
                -SortColumn $qOpts.SortColumn -SortDirection $qOpts.SortDirection `
                -SortType $qOpts.SortType -TopN $qOpts.TopN
            $rows = $qRes.Rows
            $rowCount = $qRes.RowCount
            $colCount = $qRes.ColCount
            $origData = $qRes.OriginalDataRows
            $matchedData = $qRes.MatchedDataRows
            $outData = $qRes.OutputDataRows
            $sortColActive = $qOpts.SortColumn
            $script:LastQueryResult = $qRes
        } else {
            $rows = $table.Rows
            $rowCount = $table.RowCount
            $colCount = $table.ColCount
            $origData = [Math]::Max(0, $rowCount - 1)
            $matchedData = $origData
            $outData = $origData
            $script:LastQueryResult = $null
        }
        $txtCustomRule.BackColor = $colWhite
    } catch {
        $txtCustomRule.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
        $lblStatusLeft.Text = "  Rule Error: $($_.Exception.Message)"
        Add-GuiLog "Filter/Rule error: $($_.Exception.Message)" "WARN"
        return
    }

    $showCount = [Math]::Min($outData, $script:GridDisplayCap)
    $headerArr = if ($rowCount -gt 0) { $rows[0] } else { @() }
    $script:CurrentHeaders = @(for ($c = 0; $c -lt $colCount; $c++) {
        if ($c -lt $headerArr.Length -and -not [string]::IsNullOrWhiteSpace($headerArr[$c])) { $headerArr[$c] } else { "Column$($c + 1)" }
    })

    $dt = New-Object System.Data.DataTable
    $usedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    for ($c = 0; $c -lt $colCount; $c++) {
        $baseH = $script:CurrentHeaders[$c]
        $colName = $baseH
        $dup = 2
        while (-not $usedNames.Add($colName)) {
            $colName = "$baseH ($dup)"
            $dup++
        }
        [void]$dt.Columns.Add($colName, [string])
    }

    $dt.BeginLoadData()
    for ($r = 1; $r -le $showCount; $r++) {
        $srcRow = $rows[$r]
        $dr = $dt.NewRow()
        for ($c = 0; $c -lt $colCount; $c++) {
            $dr[$c] = if ($c -lt $srcRow.Length) { $srcRow[$c] } else { "" }
        }
        [void]$dt.Rows.Add($dr)
    }
    $dt.EndLoadData()

    $oldDt = $script:CurrentDataTable
    $script:CurrentDataTable = $dt
    $grid.SuspendLayout()
    $grid.DataSource = $dt
    if ($null -ne $oldDt) { $oldDt.Dispose() }

    # Configure Excel-style column headers (Programmatic sort + crisp Excel letter prefix + sort arrow!)
    for ($c = 0; $c -lt $grid.Columns.Count; $c++) {
        $col = $grid.Columns[$c]
        $col.SortMode = "Programmatic"
        $rawH = $script:CurrentHeaders[$c]
        $arrow = ""
        if (-not [string]::IsNullOrWhiteSpace($sortColActive)) {
            $matchesName = $rawH.Equals($sortColActive, [System.StringComparison]::OrdinalIgnoreCase)
            $matchesIdx = ($sortColActive -eq ($c + 1).ToString())
            $matchesLetter = ($sortColActive.Equals((ConvertTo-ExcelColumnName ($c + 1)), [System.StringComparison]::OrdinalIgnoreCase))
            if ($matchesName -or $matchesIdx -or $matchesLetter) {
                $arrow = if ($sortDirActive -eq "Descending") { "  $glyphDown" } else { "  $glyphUp" }
            }
        }
        $col.HeaderText = "$rawH$arrow"
        $col.Tag = $rawH

        # Fast smart width estimate (sample first 100 rows)
        $maxLen = $rawH.Length + 3
        $wSample = [Math]::Min($showCount, 100)
        for ($r = 0; $r -lt $wSample; $r++) {
            $v = [string]$dt.Rows[$r][$c]
            if ($v.Length -gt $maxLen) { $maxLen = $v.Length }
        }
        $px = [int][Math]::Min(320, [Math]::Max(86, ($maxLen * 7.6 + 24)))
        $col.Width = $px
    }
    $grid.ResumeLayout()

    $capNote = if ($outData -gt $script:GridDisplayCap) { " (grid capped at $($script:GridDisplayCap); full export keeps all $outData)" } else { "" }
    $filterBadge = ""
    if ($null -ne $qOpts) {
        $parts = @()
        if ($qOpts.FilterOperator -ne "None") { $parts += "$($qOpts.FilterColumn) $($qOpts.FilterOperator)" }
        if (-not [string]::IsNullOrWhiteSpace($qOpts.CustomQuery)) { $parts += "Rule active" }
        if (-not [string]::IsNullOrWhiteSpace($qOpts.SortColumn)) { $parts += "Sort: $($qOpts.SortColumn)" }
        if ($qOpts.TopN -gt 0) { $parts += "Top $($qOpts.TopN)" }
        $filterBadge = "  |  " + ($parts -join " $glyphBullet ")
    }
    $lblStatusLeft.Text = "  Showing $showCount of $origData rows  |  Matched: $matchedData  |  $colCount columns$filterBadge$capNote"
    Update-SelectionStats
}

function Select-SheetTab {
    param([int]$Index)
    if ($Index -lt 0 -or $Index -ge $script:Sheets.Count) { return }
    $script:ActiveSheetIndex = $Index
    $sh = $script:Sheets[$Index]
    Populate-ColumnDropdowns -Headers $sh.Info.Headers
    Rebuild-SheetTabs
    Render-ActiveSheet
}

function Remove-SheetTab {
    param([int]$Index)
    if ($Index -lt 0 -or $Index -ge $script:Sheets.Count) { return }
    $script:Sheets.RemoveAt($Index)
    if ($script:Sheets.Count -eq 0) {
        $script:ActiveSheetIndex = -1
    } elseif ($script:ActiveSheetIndex -ge $script:Sheets.Count) {
        $script:ActiveSheetIndex = $script:Sheets.Count - 1
    }
    Rebuild-SheetTabs
    if ($script:ActiveSheetIndex -ge 0) {
        Populate-ColumnDropdowns -Headers $script:Sheets[$script:ActiveSheetIndex].Info.Headers
    } else {
        Populate-ColumnDropdowns -Headers @()
    }
    Render-ActiveSheet
}

function Add-CsvFilesAsTabs {
    param([string[]]$CandidatePaths)
    $added = 0
    $firstNewIdx = -1
    foreach ($p in $CandidatePaths) {
        if (-not (Test-Path -LiteralPath $p)) { continue }
        $it = Get-Item -LiteralPath $p
        $filesToLoad = @()
        if ($it.PSIsContainer) {
            $filesToLoad = @(Get-ChildItem -LiteralPath $it.FullName -File -Filter "*.csv" | ForEach-Object { $_.FullName })
        } elseif ([System.IO.Path]::GetExtension($it.FullName).Equals(".csv", [System.StringComparison]::OrdinalIgnoreCase)) {
            $filesToLoad = @($it.FullName)
        }

        foreach ($csvPath in $filesToLoad) {
            # If already open, just activate it
            $existingIdx = -1
            for ($i = 0; $i -lt $script:Sheets.Count; $i++) {
                if ($script:Sheets[$i].Path.Equals($csvPath, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $existingIdx = $i
                    break
                }
            }
            if ($existingIdx -ge 0) {
                if ($firstNewIdx -lt 0) { $firstNewIdx = $existingIdx }
                continue
            }

            try {
                $info = Get-CsvHeaders -FilePath $csvPath -Delimiter $script:Opt.Delimiter -Encoding $script:Opt.Encoding
                $script:Sheets.Add([PSCustomObject]@{
                    Path          = $csvPath
                    Info          = $info
                    OriginalTable = Copy-TableData -TableData $info.Table
                    IsCleaned     = $false
                })
                $idx = $script:Sheets.Count - 1
                if ($firstNewIdx -lt 0) { $firstNewIdx = $idx }
                $added++
                $dataRows = [Math]::Max(0, $info.RowCount - 1)
                Add-GuiLog "Opened '$(Split-Path $csvPath -Leaf)' ($dataRows rows x $($info.ColCount) cols, delim='$($info.Delimiter)', enc=$($info.Encoding))" "INFO"
            } catch {
                Add-GuiLog "Failed to open '$(Split-Path $csvPath -Leaf)': $($_.Exception.Message)" "ERROR"
                [System.Windows.Forms.MessageBox]::Show("Could not open '$csvPath':`n$($_.Exception.Message)", "Open Error", "OK", "Error") | Out-Null
            }
        }
    }

    if ($firstNewIdx -ge 0) {
        Select-SheetTab -Index $firstNewIdx
    }
}

function Show-CleanDialog {
    param([string]$DefaultColumn = "*")

    if ($script:ActiveSheetIndex -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("Please open a CSV file first.", "No Data Open", "OK", "Information") | Out-Null
        return
    }

    $sh = $script:Sheets[$script:ActiveSheetIndex]

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Clean / Regex Find & Replace - $([System.IO.Path]::GetFileName($sh.Path))"
    $dlg.Size = New-Object System.Drawing.Size(760, 560)
    $dlg.MinimumSize = New-Object System.Drawing.Size(720, 520)
    $dlg.StartPosition = "CenterParent"
    $dlg.Font = $fontUi
    $dlg.BackColor = $colWhite

    $hdrBar = New-Object System.Windows.Forms.Panel
    $hdrBar.Dock = "Top"
    $hdrBar.Height = 42
    $hdrBar.BackColor = $colExcel
    $dlg.Controls.Add($hdrBar)

    $hdrLbl = New-Object System.Windows.Forms.Label
    $hdrLbl.Text = "Clean, Unwrap =`"...`", or Remove Text with Regex (Live Preview)"
    $hdrLbl.Font = New-Object System.Drawing.Font("Segoe UI", 10.5, [System.Drawing.FontStyle]::Bold)
    $hdrLbl.ForeColor = $colWhite
    $hdrLbl.Location = New-Object System.Drawing.Point(14, 11)
    $hdrLbl.AutoSize = $true
    $hdrBar.Controls.Add($hdrLbl)

    # Target Column & Mode
    $lblCol = New-Object System.Windows.Forms.Label
    $lblCol.Text = "Target Column:"
    $lblCol.Font = $fontUiBold
    $lblCol.Location = New-Object System.Drawing.Point(16, 56)
    $lblCol.AutoSize = $true
    $dlg.Controls.Add($lblCol)

    $cmbCol = New-Object System.Windows.Forms.ComboBox
    $cmbCol.DropDownStyle = "DropDownList"
    $cmbCol.Location = New-Object System.Drawing.Point(124, 53)
    $cmbCol.Size = New-Object System.Drawing.Size(230, 24)
    [void]$cmbCol.Items.Add("(All columns)")
    foreach ($h in $sh.Info.Headers) {
        if (-not [string]::IsNullOrWhiteSpace($h)) { [void]$cmbCol.Items.Add($h) }
    }
    if (-not [string]::IsNullOrWhiteSpace($DefaultColumn) -and $DefaultColumn -ne "*" -and $cmbCol.Items.Contains($DefaultColumn)) {
        $cmbCol.SelectedItem = $DefaultColumn
    } else {
        $cmbCol.SelectedIndex = 0
    }
    $dlg.Controls.Add($cmbCol)

    $lblMode = New-Object System.Windows.Forms.Label
    $lblMode.Text = "Action Mode:"
    $lblMode.Font = $fontUiBold
    $lblMode.Location = New-Object System.Drawing.Point(374, 56)
    $lblMode.AutoSize = $true
    $dlg.Controls.Add($lblMode)

    $cleanModes = @(
        @{ Label = 'Unwrap ="value" -> value';    Value = "UnwrapExcelText" },
        @{ Label = "Regex Replace / Remove";      Value = "RegexReplace" },
        @{ Label = "Plain Text Find & Replace";   Value = "PlainReplace" },
        @{ Label = "Keep Digits Only (0-9)";      Value = "KeepDigitsOnly" },
        @{ Label = "Keep Letters Only (A-Z)";     Value = "KeepLettersOnly" },
        @{ Label = "Trim Extra Spaces";           Value = "TrimWhitespace" },
        @{ Label = "UPPERCASE";                   Value = "UpperCase" },
        @{ Label = "lowercase";                   Value = "LowerCase" },
        @{ Label = "Title Case";                  Value = "TitleCase" }
    )

    $cmbMode = New-Object System.Windows.Forms.ComboBox
    $cmbMode.DropDownStyle = "DropDownList"
    $cmbMode.Location = New-Object System.Drawing.Point(466, 53)
    $cmbMode.Size = New-Object System.Drawing.Size(262, 24)
    foreach ($m in $cleanModes) { [void]$cmbMode.Items.Add($m.Label) }
    $cmbMode.SelectedIndex = 0
    $dlg.Controls.Add($cmbMode)

    # Quick Presets Row
    $lblPre = New-Object System.Windows.Forms.Label
    $lblPre.Text = "Quick Presets:"
    $lblPre.Font = $fontUiSmall
    $lblPre.ForeColor = $colMuted
    $lblPre.Location = New-Object System.Drawing.Point(16, 91)
    $lblPre.AutoSize = $true
    $dlg.Controls.Add($lblPre)

    $pUnwrap = New-RibbonButton -Text 'Unwrap ="..."' -X 104 -W 106
    $pUnwrap.Location = New-Object System.Drawing.Point(104, 86); $pUnwrap.Height = 24; $pUnwrap.Font = $fontUiSmall
    $pUnwrap.BackColor = $colExcelSoft; $pUnwrap.ForeColor = $colExcelDark; $pUnwrap.FlatAppearance.BorderColor = $colExcel
    $pDigits = New-RibbonButton -Text "Digits Only" -X 216 -W 84
    $pDigits.Location = New-Object System.Drawing.Point(216, 86); $pDigits.Height = 24; $pDigits.Font = $fontUiSmall
    $pRmEqQ = New-RibbonButton -Text 'Remove = and "' -X 306 -W 112
    $pRmEqQ.Location = New-Object System.Drawing.Point(306, 86); $pRmEqQ.Height = 24; $pRmEqQ.Font = $fontUiSmall
    $pTrim = New-RibbonButton -Text "Trim Spaces" -X 424 -W 88
    $pTrim.Location = New-Object System.Drawing.Point(424, 86); $pTrim.Height = 24; $pTrim.Font = $fontUiSmall
    $pUpper = New-RibbonButton -Text "UPPER" -X 518 -W 64
    $pUpper.Location = New-Object System.Drawing.Point(518, 86); $pUpper.Height = 24; $pUpper.Font = $fontUiSmall
    $pLower = New-RibbonButton -Text "lower" -X 588 -W 62
    $pLower.Location = New-Object System.Drawing.Point(588, 86); $pLower.Height = 24; $pLower.Font = $fontUiSmall
    $pTitle = New-RibbonButton -Text "Title" -X 656 -W 56
    $pTitle.Location = New-Object System.Drawing.Point(656, 86); $pTitle.Height = 24; $pTitle.Font = $fontUiSmall
    foreach ($pb in @($pUnwrap, $pDigits, $pRmEqQ, $pTrim, $pUpper, $pLower, $pTitle)) { $dlg.Controls.Add($pb) }

    # Pattern & Replacement
    $lblPat = New-Object System.Windows.Forms.Label
    $lblPat.Text = "Find / Regex:"
    $lblPat.Font = $fontUiBold
    $lblPat.Location = New-Object System.Drawing.Point(16, 126)
    $lblPat.AutoSize = $true
    $dlg.Controls.Add($lblPat)

    $txtPat = New-Object System.Windows.Forms.TextBox
    $txtPat.Font = $fontMono
    $txtPat.Location = New-Object System.Drawing.Point(124, 123)
    $txtPat.Size = New-Object System.Drawing.Size(478, 23)
    $dlg.Controls.Add($txtPat)

    $chkCaseC = New-Object System.Windows.Forms.CheckBox
    $chkCaseC.Text = "Match case"
    $chkCaseC.Font = $fontUiSmall
    $chkCaseC.Location = New-Object System.Drawing.Point(616, 125)
    $chkCaseC.AutoSize = $true
    $dlg.Controls.Add($chkCaseC)

    $lblRep = New-Object System.Windows.Forms.Label
    $lblRep.Text = "Replace With:"
    $lblRep.Font = $fontUiBold
    $lblRep.Location = New-Object System.Drawing.Point(16, 158)
    $lblRep.AutoSize = $true
    $dlg.Controls.Add($lblRep)

    $txtRep = New-Object System.Windows.Forms.TextBox
    $txtRep.Font = $fontMono
    $txtRep.Location = New-Object System.Drawing.Point(124, 155)
    $txtRep.Size = New-Object System.Drawing.Size(360, 23)
    $dlg.Controls.Add($txtRep)

    $lblRepHint = New-Object System.Windows.Forms.Label
    $lblRepHint.Text = "(leave empty to remove; use `$1 for regex group)"
    $lblRepHint.Font = $fontUiSmall
    $lblRepHint.ForeColor = $colMuted
    $lblRepHint.Location = New-Object System.Drawing.Point(492, 159)
    $lblRepHint.AutoSize = $true
    $dlg.Controls.Add($lblRepHint)

    $lblStatusC = New-Object System.Windows.Forms.Label
    $lblStatusC.Text = "Live preview of changes:"
    $lblStatusC.Font = $fontUiBold
    $lblStatusC.ForeColor = $colExcelDark
    $lblStatusC.Location = New-Object System.Drawing.Point(16, 192)
    $lblStatusC.Size = New-Object System.Drawing.Size(700, 20)
    $dlg.Controls.Add($lblStatusC)

    # Live Before -> After Preview Grid
    $pvGrid = New-Object System.Windows.Forms.DataGridView
    $pvGrid.Location = New-Object System.Drawing.Point(16, 214)
    $pvGrid.Size = New-Object System.Drawing.Size(712, 240)
    $pvGrid.Anchor = "Top,Bottom,Left,Right"
    $pvGrid.ReadOnly = $true
    $pvGrid.AllowUserToAddRows = $false
    $pvGrid.AllowUserToDeleteRows = $false
    $pvGrid.RowHeadersVisible = $false
    $pvGrid.BackgroundColor = $colWhite
    $pvGrid.GridColor = $colGridLine
    $pvGrid.AutoSizeColumnsMode = "Fill"
    $pvGrid.EnableHeadersVisualStyles = $false
    $pvGrid.ColumnHeadersDefaultCellStyle.BackColor = $colRibbon
    $pvGrid.ColumnHeadersDefaultCellStyle.Font = $fontUiBold
    $pvGrid.Font = $fontMono
    [void]$pvGrid.Columns.Add("Row", "Row")
    [void]$pvGrid.Columns.Add("Column", "Column")
    [void]$pvGrid.Columns.Add("Before", "Before (Current)")
    [void]$pvGrid.Columns.Add("After", "After (Cleaned)")
    $pvGrid.Columns[0].FillWeight = 45
    $pvGrid.Columns[1].FillWeight = 110
    $pvGrid.Columns[2].FillWeight = 180
    $pvGrid.Columns[3].FillWeight = 180
    $pvGrid.Columns[3].DefaultCellStyle.BackColor = $colRuleBg
    $pvGrid.Columns[3].DefaultCellStyle.ForeColor = $colExcelDark
    $dlg.Controls.Add($pvGrid)

    # Footer buttons
    $btnApplyC = New-RibbonButton -Text "Apply to Table" -X 486 -W 144 -Primary $true
    $btnApplyC.Location = New-Object System.Drawing.Point(486, 470)
    $btnApplyC.Height = 32
    $btnApplyC.Anchor = "Bottom,Right"
    $dlg.Controls.Add($btnApplyC)

    $btnRestoreC = New-RibbonButton -Text "Restore Original" -X 16 -W 140
    $btnRestoreC.Location = New-Object System.Drawing.Point(16, 470)
    $btnRestoreC.Height = 32
    $btnRestoreC.Anchor = "Bottom,Left"
    $btnRestoreC.Enabled = $sh.IsCleaned
    $dlg.Controls.Add($btnRestoreC)

    $btnCloseC = New-RibbonButton -Text "Close" -X 638 -W 90
    $btnCloseC.Location = New-Object System.Drawing.Point(638, 470)
    $btnCloseC.Height = 32
    $btnCloseC.Anchor = "Bottom,Right"
    $dlg.Controls.Add($btnCloseC)

    $updateCleanPreview = {
        $mIdx = $cmbMode.SelectedIndex
        $mVal = $cleanModes[$mIdx].Value
        $usesPattern = ($mVal -in @("RegexReplace", "PlainReplace"))
        $txtPat.Enabled = $usesPattern
        $txtRep.Enabled = $usesPattern
        $chkCaseC.Enabled = $usesPattern

        $colSpec = if ($cmbCol.SelectedIndex -le 0) { "*" } else { [string]$cmbCol.SelectedItem }
        $pvGrid.Rows.Clear()
        try {
            $res = Invoke-TableColumnClean -TableData $sh.Info.Table -Column $colSpec -Mode $mVal `
                -Pattern $txtPat.Text -Replacement $txtRep.Text -CaseSensitive $chkCaseC.Checked `
                -HasHeader $true -MaxSamples 12 -PreviewOnly $true
            $lblStatusC.ForeColor = $colExcelDark
            $lblStatusC.Text = "Live preview: $($res.ChangedCount) cell(s) will be updated$(if ($res.ChangedCount -gt 12) { ' (showing first 12)' } else { '' })"
            foreach ($s in $res.Samples) {
                [void]$pvGrid.Rows.Add($s.Row, $s.Column, $s.Before, $s.After)
            }
            $btnApplyC.Enabled = ($res.ChangedCount -gt 0)
        } catch {
            $lblStatusC.ForeColor = $colDanger
            $lblStatusC.Text = "Regex error: $($_.Exception.Message)"
            $btnApplyC.Enabled = $false
        }
    }

    $cmbCol.Add_SelectedIndexChanged($updateCleanPreview)
    $cmbMode.Add_SelectedIndexChanged($updateCleanPreview)
    $txtPat.Add_TextChanged($updateCleanPreview)
    $txtRep.Add_TextChanged($updateCleanPreview)
    $chkCaseC.Add_CheckedChanged($updateCleanPreview)

    $pUnwrap.Add_Click({ $cmbMode.SelectedIndex = 0; $txtPat.Text = ""; $txtRep.Text = "" })
    $pDigits.Add_Click({ $cmbMode.SelectedIndex = 3 })
    $pRmEqQ.Add_Click({ $cmbMode.SelectedIndex = 1; $txtPat.Text = '[="]'; $txtRep.Text = "" })
    $pTrim.Add_Click({ $cmbMode.SelectedIndex = 5 })
    $pUpper.Add_Click({ $cmbMode.SelectedIndex = 6 })
    $pLower.Add_Click({ $cmbMode.SelectedIndex = 7 })
    $pTitle.Add_Click({ $cmbMode.SelectedIndex = 8 })

    $btnApplyC.Add_Click({
        $mVal = $cleanModes[$cmbMode.SelectedIndex].Value
        $colSpec = if ($cmbCol.SelectedIndex -le 0) { "*" } else { [string]$cmbCol.SelectedItem }
        try {
            $res = Invoke-TableColumnClean -TableData $sh.Info.Table -Column $colSpec -Mode $mVal `
                -Pattern $txtPat.Text -Replacement $txtRep.Text -CaseSensitive $chkCaseC.Checked `
                -HasHeader $true -MaxSamples 5 -PreviewOnly $false
            $sh.Info.Table = $res.Table
            $sh.IsCleaned = $true
            $btnRestoreC.Enabled = $true
            Add-GuiLog "Cleaned $($res.ChangedCount) cell(s) in '$colSpec' using $mVal" "OK"
            Render-ActiveSheet
            & $updateCleanPreview
        } catch {
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Clean Error", "OK", "Error") | Out-Null
        }
    })

    $btnRestoreC.Add_Click({
        $sh.Info.Table = Copy-TableData -TableData $sh.OriginalTable
        $sh.IsCleaned = $false
        $btnRestoreC.Enabled = $false
        Add-GuiLog "Restored original uncleaned values for '$([System.IO.Path]::GetFileName($sh.Path))'." "INFO"
        Render-ActiveSheet
        & $updateCleanPreview
    })

    $btnCloseC.Add_Click({ $dlg.Close() })

    & $updateCleanPreview
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose()
}

function Show-OptionsDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Conversion & Parsing Options"
    $dlg.Size = New-Object System.Drawing.Size(520, 340)
    $dlg.StartPosition = "CenterParent"
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.Font = $fontUi
    $dlg.BackColor = $colWhite

    $lblO = New-Object System.Windows.Forms.Label
    $lblO.Text = "Default Output Folder:"
    $lblO.Location = New-Object System.Drawing.Point(16, 18)
    $lblO.AutoSize = $true
    $dlg.Controls.Add($lblO)

    $txtO = New-Object System.Windows.Forms.TextBox
    $txtO.Text = $script:Opt.OutputDir
    $txtO.Location = New-Object System.Drawing.Point(16, 40)
    $txtO.Size = New-Object System.Drawing.Size(390, 24)
    $dlg.Controls.Add($txtO)

    $btnBr = New-Object System.Windows.Forms.Button
    $btnBr.Text = "Browse..."
    $btnBr.Location = New-Object System.Drawing.Point(412, 39)
    $btnBr.Size = New-Object System.Drawing.Size(80, 25)
    $btnBr.Add_Click({
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        $fb.SelectedPath = $txtO.Text
        if ($fb.ShowDialog($dlg) -eq "OK") { $txtO.Text = $fb.SelectedPath }
    })
    $dlg.Controls.Add($btnBr)

    $chkSame = New-Object System.Windows.Forms.CheckBox
    $chkSame.Text = "Save .xlsx next to each source CSV file"
    $chkSame.Checked = $script:Opt.SaveNextToSource
    $chkSame.Location = New-Object System.Drawing.Point(16, 72)
    $chkSame.AutoSize = $true
    $dlg.Controls.Add($chkSame)

    $lblD = New-Object System.Windows.Forms.Label
    $lblD.Text = "CSV Delimiter:"
    $lblD.Location = New-Object System.Drawing.Point(16, 108)
    $lblD.AutoSize = $true
    $dlg.Controls.Add($lblD)

    $cmbD = New-Object System.Windows.Forms.ComboBox
    $cmbD.DropDownStyle = "DropDownList"
    $cmbD.Location = New-Object System.Drawing.Point(110, 105)
    $cmbD.Size = New-Object System.Drawing.Size(130, 24)
    foreach ($it in @("Auto", "Comma", "Semicolon", "Tab", "Pipe")) { [void]$cmbD.Items.Add($it) }
    $cmbD.SelectedItem = $script:Opt.Delimiter
    $dlg.Controls.Add($cmbD)

    $lblE = New-Object System.Windows.Forms.Label
    $lblE.Text = "Encoding:"
    $lblE.Location = New-Object System.Drawing.Point(260, 108)
    $lblE.AutoSize = $true
    $dlg.Controls.Add($lblE)

    $cmbE = New-Object System.Windows.Forms.ComboBox
    $cmbE.DropDownStyle = "DropDownList"
    $cmbE.Location = New-Object System.Drawing.Point(328, 105)
    $cmbE.Size = New-Object System.Drawing.Size(164, 24)
    foreach ($it in @("Auto", "UTF8", "UTF8BOM", "Windows1252", "Unicode")) { [void]$cmbE.Items.Add($it) }
    $cmbE.SelectedItem = $script:Opt.Encoding
    $dlg.Controls.Add($cmbE)

    $cNum = New-Object System.Windows.Forms.CheckBox
    $cNum.Text = "Auto-detect numbers in Excel"
    $cNum.Checked = $script:Opt.AutoDetectNumbers
    $cNum.Location = New-Object System.Drawing.Point(16, 146)
    $cNum.AutoSize = $true
    $dlg.Controls.Add($cNum)

    $cZero = New-Object System.Windows.Forms.CheckBox
    $cZero.Text = "Keep leading zeros (phones / ZIP / IDs)"
    $cZero.Checked = $script:Opt.PreserveLeadingZeros
    $cZero.Location = New-Object System.Drawing.Point(244, 146)
    $cZero.AutoSize = $true
    $dlg.Controls.Add($cZero)

    $cHdr = New-Object System.Windows.Forms.CheckBox
    $cHdr.Text = "Style header row"
    $cHdr.Checked = $script:Opt.StyleHeader
    $cHdr.Location = New-Object System.Drawing.Point(16, 176)
    $cHdr.AutoSize = $true
    $dlg.Controls.Add($cHdr)

    $cFrz = New-Object System.Windows.Forms.CheckBox
    $cFrz.Text = "Freeze top row"
    $cFrz.Checked = $script:Opt.FreezeHeader
    $cFrz.Location = New-Object System.Drawing.Point(164, 176)
    $cFrz.AutoSize = $true
    $dlg.Controls.Add($cFrz)

    $cFlt = New-Object System.Windows.Forms.CheckBox
    $cFlt.Text = "Excel AutoFilter"
    $cFlt.Checked = $script:Opt.AutoFilter
    $cFlt.Location = New-Object System.Drawing.Point(296, 176)
    $cFlt.AutoSize = $true
    $dlg.Controls.Add($cFlt)

    $cFit = New-Object System.Windows.Forms.CheckBox
    $cFit.Text = "Auto-fit columns"
    $cFit.Checked = $script:Opt.AutoFitColumns
    $cFit.Location = New-Object System.Drawing.Point(16, 206)
    $cFit.AutoSize = $true
    $dlg.Controls.Add($cFit)

    $btnSave = New-RibbonButton -Text "Save Options" -X 290 -W 110 -Primary $true
    $btnSave.Location = New-Object System.Drawing.Point(290, 254)
    $btnSave.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnSave)

    $btnCancel = New-RibbonButton -Text "Cancel" -X 408 -W 84
    $btnCancel.Location = New-Object System.Drawing.Point(408, 254)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCancel)

    $dlg.AcceptButton = $btnSave
    $dlg.CancelButton = $btnCancel

    if ($dlg.ShowDialog($form) -eq "OK") {
        $script:Opt.OutputDir            = $txtO.Text.Trim()
        $script:Opt.SaveNextToSource     = $chkSame.Checked
        $script:Opt.Delimiter            = [string]$cmbD.SelectedItem
        $script:Opt.Encoding             = [string]$cmbE.SelectedItem
        $script:Opt.AutoDetectNumbers    = $cNum.Checked
        $script:Opt.PreserveLeadingZeros = $cZero.Checked
        $script:Opt.StyleHeader          = $cHdr.Checked
        $script:Opt.FreezeHeader         = $cFrz.Checked
        $script:Opt.AutoFilter           = $cFlt.Checked
        $script:Opt.AutoFitColumns       = $cFit.Checked
        Add-GuiLog "Updated options (delim=$($script:Opt.Delimiter), enc=$($script:Opt.Encoding))." "INFO"
    }
    $dlg.Dispose()
}

# ==================== EVENT WIRING ====================

# Drag & drop anywhere
$dragEnterHandler = {
    if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    } else {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::None
    }
}
$dragDropHandler = {
    $dropped = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    if ($dropped) { Add-CsvFilesAsTabs -CandidatePaths $dropped }
}
foreach ($ctrl in @($form, $grid, $pnlEmpty, $pnlGridHost)) {
    $ctrl.Add_DragEnter($dragEnterHandler)
    $ctrl.Add_DragDrop($dragDropHandler)
}

# Ribbon Buttons
$openCsvAction = {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
    $dlg.Multiselect = $true
    $dlg.Title = "Open CSV file(s) in Excel-style view"
    if ($dlg.ShowDialog($form) -eq "OK") {
        Add-CsvFilesAsTabs -CandidatePaths $dlg.FileNames
    }
}
$btnOpenCsv.Add_Click($openCsvAction)
$btnAddTab.Add_Click($openCsvAction)

$btnAddFolder.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Select a folder containing CSV files"
    if ($dlg.ShowDialog($form) -eq "OK") {
        Add-CsvFilesAsTabs -CandidatePaths @($dlg.SelectedPath)
    }
})

$btnOptions.Add_Click({ Show-OptionsDialog })
$btnClean.Add_Click({ Show-CleanDialog -DefaultColumn "*" })

$btnOpenOut.Add_Click({
    $dir = if ($script:Opt.SaveNextToSource -and $script:ActiveSheetIndex -ge 0) {
        Split-Path -Path $script:Sheets[$script:ActiveSheetIndex].Path -Parent
    } else {
        $script:Opt.OutputDir
    }
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    Start-Process explorer.exe -ArgumentList "`"$dir`""
})

$btnToggleLog.Add_Click({
    $pnlLog.Visible = -not $pnlLog.Visible
    $btnToggleLog.BackColor = if ($pnlLog.Visible) { $colExcelSoft } else { $colWhite }
})

$btnToggleRule.Add_Click({
    $pnlRule.Visible = -not $pnlRule.Visible
    $btnToggleRule.Text = if ($pnlRule.Visible) { "Rule Bar $glyphDown" } else { "Rule Bar $glyphUp" }
})

# Export Active Filtered/Sorted View to .xlsx
$btnExportView.Add_Click({
    if ($script:ActiveSheetIndex -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("Please open a CSV file first.", "No Data Open", "OK", "Information") | Out-Null
        return
    }
    $sh = $script:Sheets[$script:ActiveSheetIndex]
    $base = [System.IO.Path]::GetFileNameWithoutExtension($sh.Path)
    $qOpts = Get-CurrentQueryOptions
    $suggested = if ($null -ne $qOpts) { "${base}_filtered.xlsx" } else { "$base.xlsx" }

    $saveDlg = New-Object System.Windows.Forms.SaveFileDialog
    $saveDlg.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
    $saveDlg.Title = "Export visible table to Excel (.xlsx)"
    $saveDlg.InitialDirectory = if ($script:Opt.SaveNextToSource) { Split-Path -Path $sh.Path -Parent } else { $script:Opt.OutputDir }
    $saveDlg.FileName = $suggested

    if ($saveDlg.ShowDialog($form) -ne "OK") { return }
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $workTable = $sh.Info.Table
        $origData = if ($workTable.RowCount -gt 0) { $workTable.RowCount - 1 } else { 0 }
        $matchedData = $origData
        $qApplied = $false
        if ($null -ne $qOpts) {
            $qRes = Invoke-TableFilterAndSort -TableData $workTable -HasHeader $qOpts.HasHeader `
                -FilterColumn $qOpts.FilterColumn -FilterOperator $qOpts.FilterOperator `
                -FilterValue $qOpts.FilterValue -FilterValue2 $qOpts.FilterValue2 `
                -CustomQuery $qOpts.CustomQuery -CaseSensitive $qOpts.CaseSensitive `
                -SortColumn $qOpts.SortColumn -SortDirection $qOpts.SortDirection `
                -SortType $qOpts.SortType -TopN $qOpts.TopN
            $workTable = $qRes
            $origData = $qRes.OriginalDataRows
            $matchedData = $qRes.MatchedDataRows
            $qApplied = $qRes.Applied
        }
        $sheetObj = [PSCustomObject]@{
            SourcePath       = $sh.Path
            SheetName        = ConvertTo-SafeSheetName -RawName $base
            Encoding         = $sh.Info.Encoding
            Delimiter        = $sh.Info.Delimiter
            Table            = $workTable
            OriginalDataRows = $origData
            MatchedDataRows  = $matchedData
            QueryApplied     = $qApplied
        }
        $res = Write-XlsxFromSheets -Sheets @($sheetObj) -OutputXlsxPath $saveDlg.FileName `
            -FormatHeader $script:Opt.StyleHeader -FreezeHeader $script:Opt.FreezeHeader `
            -AutoFilter $script:Opt.AutoFilter -AutoFitColumns $script:Opt.AutoFitColumns `
            -AutoDetectNumbers $script:Opt.AutoDetectNumbers -PreserveLeadingZeros $script:Opt.PreserveLeadingZeros `
            -Overwrite $true
        $sw.Stop()
        $s = $res.Sheets[0]
        $cleanNote = if ($sh.IsCleaned) { " (cleaned)" } else { "" }
        $msg = "Exported $($s.Rows - 1) data rows$cleanNote -> '$($res.OutputPath)' ($($sw.ElapsedMilliseconds) ms)"
        Add-GuiLog $msg "OK"
        $lblStatusLeft.Text = "  Exported!  $msg"
        $openAsk = [System.Windows.Forms.MessageBox]::Show(
            "$msg`n`nOpen the Excel file now?",
            "Export Complete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        if ($openAsk -eq "Yes") {
            Start-Process -FilePath $res.OutputPath
        }
    } catch {
        Add-GuiLog "Export failed: $($_.Exception.Message)" "ERROR"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Export Error", "OK", "Error") | Out-Null
    }
})

# Export ALL Open Sheet Tabs into One Multi-Sheet .xlsx
$btnExportAll.Add_Click({
    if ($script:Sheets.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Please open one or more CSV files first.", "No Tabs Open", "OK", "Information") | Out-Null
        return
    }
    $saveDlg = New-Object System.Windows.Forms.SaveFileDialog
    $saveDlg.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
    $saveDlg.Title = "Combine all open CSV tabs into one Excel workbook"
    $saveDlg.InitialDirectory = $script:Opt.OutputDir
    $saveDlg.FileName = "Combined_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".xlsx"
    if ($saveDlg.ShowDialog($form) -ne "OK") { return }

    try {
        $qOpts = Get-CurrentQueryOptions
        $usedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $exportSheets = New-Object System.Collections.Generic.List[object]
        foreach ($sh in $script:Sheets) {
            $workTable = $sh.Info.Table
            $origData = if ($workTable.RowCount -gt 0) { $workTable.RowCount - 1 } else { 0 }
            $matchedData = $origData
            $qApplied = $false
            if ($null -ne $qOpts) {
                $qRes = Invoke-TableFilterAndSort -TableData $workTable -HasHeader $qOpts.HasHeader `
                    -FilterColumn $qOpts.FilterColumn -FilterOperator $qOpts.FilterOperator `
                    -FilterValue $qOpts.FilterValue -FilterValue2 $qOpts.FilterValue2 `
                    -CustomQuery $qOpts.CustomQuery -CaseSensitive $qOpts.CaseSensitive `
                    -SortColumn $qOpts.SortColumn -SortDirection $qOpts.SortDirection `
                    -SortType $qOpts.SortType -TopN $qOpts.TopN
                $workTable = $qRes
                $origData = $qRes.OriginalDataRows
                $matchedData = $qRes.MatchedDataRows
                $qApplied = $qRes.Applied
            }
            $sName = ConvertTo-SafeSheetName -RawName ([System.IO.Path]::GetFileNameWithoutExtension($sh.Path)) -UsedNames $usedNames
            $exportSheets.Add([PSCustomObject]@{
                SourcePath       = $sh.Path
                SheetName        = $sName
                Encoding         = $sh.Info.Encoding
                Delimiter        = $sh.Info.Delimiter
                Table            = $workTable
                OriginalDataRows = $origData
                MatchedDataRows  = $matchedData
                QueryApplied     = $qApplied
            })
        }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $res = Write-XlsxFromSheets -Sheets $exportSheets.ToArray() -OutputXlsxPath $saveDlg.FileName `
            -FormatHeader $script:Opt.StyleHeader -FreezeHeader $script:Opt.FreezeHeader `
            -AutoFilter $script:Opt.AutoFilter -AutoFitColumns $script:Opt.AutoFitColumns `
            -AutoDetectNumbers $script:Opt.AutoDetectNumbers -PreserveLeadingZeros $script:Opt.PreserveLeadingZeros `
            -Overwrite $true
        $sw.Stop()
        $msg = "Combined $($res.SheetCount) sheet(s), $($res.TotalRows) row(s) -> '$($res.OutputPath)' ($($sw.ElapsedMilliseconds) ms)"
        Add-GuiLog $msg "OK"
        $lblStatusLeft.Text = "  Exported!  $msg"
        $openAsk = [System.Windows.Forms.MessageBox]::Show(
            "$msg`n`nOpen the Excel file now?",
            "Export Complete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        if ($openAsk -eq "Yes") { Start-Process -FilePath $res.OutputPath }
    } catch {
        Add-GuiLog "Combined export failed: $($_.Exception.Message)" "ERROR"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Export Error", "OK", "Error") | Out-Null
    }
})

# Filter / Sort / Custom Rule Events
$cmbFilterOp.Add_SelectedIndexChanged({
    $opIdx = $cmbFilterOp.SelectedIndex
    $opVal = if ($opIdx -ge 0 -and $opIdx -lt $filterOpMap.Count) { $filterOpMap[$opIdx].Value } else { "None" }
    $needsVal = $opVal -notin @("None", "IsEmpty", "NotEmpty")
    $isBetween = ($opVal -eq "Between")
    $txtFilterVal.Enabled = $needsVal
    $txtFilterVal.Width = if ($isBetween) { 104 } else { 192 }
    $lblTo.Visible = $isBetween
    $txtFilterVal2.Visible = $isBetween
    if (-not $script:SuppressAutoApply -and $script:ActiveSheetIndex -ge 0 -and $opVal -in @("None", "IsEmpty", "NotEmpty")) {
        Render-ActiveSheet
    }
})

$btnSortDir.Add_Click({
    if ($script:SortDirection -eq "Descending") {
        $script:SortDirection = "Ascending"
        $btnSortDir.Text = "$glyphArrowU Asc"
    } else {
        $script:SortDirection = "Descending"
        $btnSortDir.Text = "$glyphArrowD Desc"
    }
    if ($script:ActiveSheetIndex -ge 0) { Render-ActiveSheet }
})

$cmbSortCol.Add_SelectedIndexChanged({
    if (-not $script:SuppressAutoApply -and $script:ActiveSheetIndex -ge 0) {
        Render-ActiveSheet
    }
})

$btnApply.Add_Click({ Render-ActiveSheet })
$btnRunRule.Add_Click({ Render-ActiveSheet })
$chkMatchCase.Add_CheckedChanged({ if ($script:ActiveSheetIndex -ge 0) { Render-ActiveSheet } })

$txtFilterVal.Add_KeyDown({ if ($_.KeyCode -eq "Enter") { $_.SuppressKeyPress = $true; Render-ActiveSheet } })
$txtFilterVal2.Add_KeyDown({ if ($_.KeyCode -eq "Enter") { $_.SuppressKeyPress = $true; Render-ActiveSheet } })
$txtCustomRule.Add_KeyDown({ if ($_.KeyCode -eq "Enter") { $_.SuppressKeyPress = $true; Render-ActiveSheet } })
$numTopN.Add_KeyDown({ if ($_.KeyCode -eq "Enter") { $_.SuppressKeyPress = $true; Render-ActiveSheet } })
$numTopN.Add_ValueChanged({
    if (-not $script:SuppressAutoApply -and $script:ActiveSheetIndex -ge 0) { Render-ActiveSheet }
})

$resetQueryAction = {
    $script:SuppressAutoApply = $true
    try {
        $cmbFilterCol.SelectedIndex = 0
        $cmbFilterOp.SelectedIndex = 0
        $txtFilterVal.Text = ""
        $txtFilterVal2.Text = ""
        $txtCustomRule.Text = ""
        $txtCustomRule.BackColor = $colWhite
        $chkMatchCase.Checked = $false
        $cmbSortCol.SelectedIndex = 0
        $script:SortDirection = "Descending"
        $btnSortDir.Text = "$glyphArrowD Desc"
        $numTopN.Value = 0
    } finally {
        $script:SuppressAutoApply = $false
    }
    Render-ActiveSheet
}
$btnReset.Add_Click($resetQueryAction)

# Clickable Custom Rule Examples Menu (dynamically uses active CSV column names!)
$btnExamples.Add_Click({
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $c1 = if ($script:CurrentHeaders.Count -ge 1) { $script:CurrentHeaders[0] } else { "Salary" }
    $c2 = if ($script:CurrentHeaders.Count -ge 2) { $script:CurrentHeaders[1] } else { "Department" }
    $examples = @(
        "SELECT * FROM data WHERE Salary > 1000 ORDER BY Salary DESC LIMIT 100",
        "SELECT TOP 10 [$c1], [$c2] FROM data WHERE [$c2] LIKE 'A%'",
        "SELECT [$c2], COUNT(*) AS total FROM data GROUP BY [$c2] HAVING COUNT(*) > 1 ORDER BY total DESC",
        "SELECT DISTINCT [$c2] FROM data ORDER BY [$c2]",
        "SELECT * FROM data WHERE Salary BETWEEN 1000 AND 5000 AND (City = 'London' OR City = 'Paris')",
        "SELECT * FROM data WHERE [$c1] IS NULL OR [$c2] IN ('A','B')",
        "Salary > 1000 AND Department contains Sales",
        "[$c2] regex ^=`"0",
        "[$c1] is not empty"
    )
    foreach ($ex in $examples) {
        $mi = $menu.Items.Add($ex)
        $mi.Tag = $ex
        $mi.Add_Click({
            $txtCustomRule.Text = [string]$this.Tag
            $txtCustomRule.Focus()
        })
    }
    $menu.Show($btnExamples, (New-Object System.Drawing.Point(0, $btnExamples.Height)))
})

# Excel-style Column Header Click = Full-Data Sort!
$grid.Add_ColumnHeaderMouseClick({
    if ($script:ActiveSheetIndex -lt 0) { return }
    $col = $grid.Columns[$_.ColumnIndex]
    $rawHeader = [string]$col.Tag
    if ([string]::IsNullOrWhiteSpace($rawHeader)) { return }

    if ($cmbSortCol.Text.Equals($rawHeader, [System.StringComparison]::OrdinalIgnoreCase)) {
        if ($script:SortDirection -eq "Descending") {
            $script:SortDirection = "Ascending"
            $btnSortDir.Text = "$glyphArrowU Asc"
        } else {
            $script:SortDirection = "Descending"
            $btnSortDir.Text = "$glyphArrowD Desc"
        }
    } else {
        $script:SuppressAutoApply = $true
        try {
            if ($cmbSortCol.Items.Contains($rawHeader)) {
                $cmbSortCol.SelectedItem = $rawHeader
            } else {
                $cmbSortCol.Text = $rawHeader
            }
            $script:SortDirection = "Descending"
            $btnSortDir.Text = "$glyphArrowD Desc"
        } finally {
            $script:SuppressAutoApply = $false
        }
    }
    Render-ActiveSheet
})

# Selection & Cell Inspector live stats
$grid.Add_SelectionChanged({ Update-SelectionStats })

# Right-click context menu tracking
$grid.Add_CellMouseDown({
    if ($_.Button -eq "Right" -and $_.RowIndex -ge 0 -and $_.ColumnIndex -ge 0) {
        $grid.ClearSelection()
        $grid.Rows[$_.RowIndex].Cells[$_.ColumnIndex].Selected = $true
        $grid.CurrentCell = $grid.Rows[$_.RowIndex].Cells[$_.ColumnIndex]
        $script:CtxColIdx = $_.ColumnIndex
        $raw = $grid.Rows[$_.RowIndex].Cells[$_.ColumnIndex].Value
        $script:CtxCellVal = if ($null -ne $raw -and $raw -ne [DBNull]::Value) { [string]$raw } else { "" }
        $hdr = [string]$grid.Columns[$_.ColumnIndex].Tag
        $shortVal = if ($script:CtxCellVal.Length -gt 24) { $script:CtxCellVal.Substring(0, 24) + "..." } else { $script:CtxCellVal }
        $miFilterEq.Text       = "Filter '$hdr' = '$shortVal'"
        $miFilterNeq.Text      = "Filter '$hdr' != '$shortVal'"
        $miFilterContains.Text = "Filter '$hdr' contains '$shortVal'"
        $miFilterGt.Text       = "Filter '$hdr' > $shortVal"
        $miFilterLt.Text       = "Filter '$hdr' < $shortVal"
        $isNum = ($null -ne (ConvertTo-ComparableNumber $script:CtxCellVal))
        $miFilterGt.Enabled = $isNum
        $miFilterLt.Enabled = $isNum
        $miSortDesc.Text       = "Sort '$hdr' High $glyphArrowR Low"
        $miSortAsc.Text        = "Sort '$hdr' Low $glyphArrowR High"
        $miUnwrapCol.Text      = "Unwrap =`"...`" in '$hdr' (1-click)"
        $miCleanCol.Text       = "Clean / Regex Replace '$hdr'..."
    }
})

$applyCtxFilter = {
    param([string]$OpVal)
    if ($script:CtxColIdx -lt 0 -or $script:CtxColIdx -ge $grid.Columns.Count) { return }
    $hdr = [string]$grid.Columns[$script:CtxColIdx].Tag
    $script:SuppressAutoApply = $true
    try {
        if ($cmbFilterCol.Items.Contains($hdr)) { $cmbFilterCol.SelectedItem = $hdr } else { $cmbFilterCol.Text = $hdr }
        Set-FilterOperatorByValue -OpValue $OpVal
        $txtFilterVal.Text = $script:CtxCellVal
    } finally {
        $script:SuppressAutoApply = $false
    }
    Render-ActiveSheet
}
$miFilterEq.Add_Click({ & $applyCtxFilter "Equals" })
$miFilterNeq.Add_Click({ & $applyCtxFilter "NotEquals" })
$miFilterContains.Add_Click({ & $applyCtxFilter "Contains" })
$miFilterGt.Add_Click({ & $applyCtxFilter "GreaterThan" })
$miFilterLt.Add_Click({ & $applyCtxFilter "LessThan" })

$miSortDesc.Add_Click({
    if ($script:CtxColIdx -lt 0) { return }
    $hdr = [string]$grid.Columns[$script:CtxColIdx].Tag
    $script:SuppressAutoApply = $true
    try {
        if ($cmbSortCol.Items.Contains($hdr)) { $cmbSortCol.SelectedItem = $hdr } else { $cmbSortCol.Text = $hdr }
        $script:SortDirection = "Descending"
        $btnSortDir.Text = "$glyphArrowD Desc"
    } finally { $script:SuppressAutoApply = $false }
    Render-ActiveSheet
})
$miSortAsc.Add_Click({
    if ($script:CtxColIdx -lt 0) { return }
    $hdr = [string]$grid.Columns[$script:CtxColIdx].Tag
    $script:SuppressAutoApply = $true
    try {
        if ($cmbSortCol.Items.Contains($hdr)) { $cmbSortCol.SelectedItem = $hdr } else { $cmbSortCol.Text = $hdr }
        $script:SortDirection = "Ascending"
        $btnSortDir.Text = "$glyphArrowU Asc"
    } finally { $script:SuppressAutoApply = $false }
    Render-ActiveSheet
})

$miUnwrapCol.Add_Click({
    if ($script:CtxColIdx -lt 0 -or $script:ActiveSheetIndex -lt 0) { return }
    $hdr = [string]$grid.Columns[$script:CtxColIdx].Tag
    $sh = $script:Sheets[$script:ActiveSheetIndex]
    $res = Invoke-TableColumnClean -TableData $sh.Info.Table -Column $hdr -Mode "UnwrapExcelText" -HasHeader $true
    $sh.Info.Table = $res.Table
    if ($res.ChangedCount -gt 0) { $sh.IsCleaned = $true }
    Add-GuiLog "Unwrapped =`"...`" in '$hdr': $($res.ChangedCount) cell(s) updated." "OK"
    Render-ActiveSheet
})

$miCleanCol.Add_Click({
    if ($script:CtxColIdx -lt 0 -or $script:ActiveSheetIndex -lt 0) { return }
    $hdr = [string]$grid.Columns[$script:CtxColIdx].Tag
    Show-CleanDialog -DefaultColumn $hdr
})

$miCopyCell.Add_Click({
    if (-not [string]::IsNullOrEmpty($script:CtxCellVal)) {
        [System.Windows.Forms.Clipboard]::SetText($script:CtxCellVal)
    }
})
$miCopyRow.Add_Click({
    if ($null -ne $grid.CurrentRow) {
        $vals = @()
        foreach ($cell in $grid.CurrentRow.Cells) {
            $vals += if ($null -ne $cell.Value -and $cell.Value -ne [DBNull]::Value) { [string]$cell.Value } else { "" }
        }
        [System.Windows.Forms.Clipboard]::SetText(($vals -join "`t"))
    }
})
$miClearFilters.Add_Click($resetQueryAction)

# Auto-Watch Timer (monitors input/ -> output/)
$watchTimer = New-Object System.Windows.Forms.Timer
$watchTimer.Interval = 2000
$watchTimer.Add_Tick({
    if ($script:WatchBusy) { return }
    $script:WatchBusy = $true
    try {
        $pending = @(Get-ChildItem -LiteralPath $defaultInputDir -File -Filter "*.csv" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
        foreach ($file in $pending) {
            try {
                $fs = [System.IO.File]::Open($file.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
                $fs.Dispose()
            } catch { continue }

            $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
            $targetDir = if ([string]::IsNullOrWhiteSpace($script:Opt.OutputDir)) { $defaultOutputDir } else { $script:Opt.OutputDir }
            if (-not (Test-Path -LiteralPath $targetDir)) { [void](New-Item -ItemType Directory -Path $targetDir -Force) }
            $targetPath = Get-UniqueFilePath -DesiredPath (Join-Path $targetDir "$baseName.xlsx")

            try {
                $qOpts = Get-CurrentQueryOptions
                $res = Convert-CsvFilesToXlsx -CsvPaths @($file.FullName) -OutputXlsxPath $targetPath `
                    -Delimiter $script:Opt.Delimiter -Encoding $script:Opt.Encoding `
                    -FormatHeader $script:Opt.StyleHeader -FreezeHeader $script:Opt.FreezeHeader `
                    -AutoFilter $script:Opt.AutoFilter -AutoFitColumns $script:Opt.AutoFitColumns `
                    -AutoDetectNumbers $script:Opt.AutoDetectNumbers -PreserveLeadingZeros $script:Opt.PreserveLeadingZeros `
                    -Overwrite $true -QueryOptions $qOpts
                Add-GuiLog "[AUTO] $($file.Name) -> $($res.OutputPath)" "OK"
                $lblStatusLeft.Text = "  [AUTO] Converted $($file.Name) $glyphArrowR $(Split-Path $res.OutputPath -Leaf)"
                $archivePath = Get-UniqueFilePath -DesiredPath (Join-Path $defaultProcessedDir $file.Name)
                Move-Item -LiteralPath $file.FullName -Destination $archivePath -Force
            } catch {
                $errMsg = $_.Exception.Message
                Add-GuiLog "[AUTO FAIL] $($file.Name) - $errMsg" "ERROR"
                try {
                    $failPath = Get-UniqueFilePath -DesiredPath (Join-Path $defaultFailedDir $file.Name)
                    Move-Item -LiteralPath $file.FullName -Destination $failPath -Force
                    Set-Content -LiteralPath "$failPath.error.txt" -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $errMsg" -Encoding UTF8
                } catch {}
            }
        }
    } finally {
        $script:WatchBusy = $false
    }
})

$btnWatch.Add_Click({
    if (-not $script:IsWatching) {
        $script:IsWatching = $true
        $watchTimer.Start()
        $btnWatch.Text = "Auto-Watch: ON"
        $btnWatch.BackColor = $colDanger
        $btnWatch.ForeColor = $colWhite
        $btnWatch.FlatAppearance.BorderSize = 0
        Add-GuiLog "Auto-Watch STARTED on: $defaultInputDir" "INFO"
        $lblStatusLeft.Text = "  Auto-Watch ON  $glyphBullet  Drop CSVs into '$defaultInputDir'"
    } else {
        $script:IsWatching = $false
        $watchTimer.Stop()
        $btnWatch.Text = "Auto-Watch: OFF"
        $btnWatch.BackColor = $colWhite
        $btnWatch.ForeColor = $colText
        $btnWatch.FlatAppearance.BorderColor = $colBorder
        $btnWatch.FlatAppearance.BorderSize = 1
        Add-GuiLog "Auto-Watch STOPPED." "INFO"
        $lblStatusLeft.Text = "  Auto-Watch stopped."
    }
})

# Keyboard shortcut: Ctrl+O to open CSV
$form.Add_KeyDown({
    if ($_.Control -and $_.KeyCode -eq "O") {
        $_.SuppressKeyPress = $true
        & $openCsvAction
    }
})

$form.Add_FormClosing({
    $watchTimer.Stop()
    $watchTimer.Dispose()
    if ($null -ne $script:CurrentDataTable) { $script:CurrentDataTable.Dispose() }
})

Add-GuiLog "Excel-style CSV Studio ready (100% offline)." "INFO"

# Initial centering of empty state overlay
$lblEmptyTitle.Location = New-Object System.Drawing.Point(250, 210)
$lblEmptySub.Location   = New-Object System.Drawing.Point(220, 248)

[void]$form.ShowDialog()
