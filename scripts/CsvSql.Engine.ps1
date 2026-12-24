<#
.SYNOPSIS
    Offline, zero-dependency SQL-over-CSV query engine for Windows PowerShell 5.1+.
    Supports SELECT (columns, aliases, DISTINCT, TOP N, COUNT/SUM/AVG/MIN/MAX),
    FROM, WHERE (AND, OR, NOT, parentheses, =, !=, <>, >, >=, <, <=, LIKE, ILIKE,
    REGEXP, BETWEEN, IN, IS NULL, IS NOT NULL, CONTAINS, STARTS WITH, ENDS WITH),
    GROUP BY, HAVING, ORDER BY (multi-column, ASC/DESC), LIMIT, and OFFSET.
    Never uses Invoke-Expression or arbitrary code execution.
#>

Set-StrictMode -Version Latest

function Remove-SqlComments {
    param([string]$Sql)
    if ([string]::IsNullOrEmpty($Sql)) { return "" }
    $sb = New-Object System.Text.StringBuilder
    $inS = $false; $inD = $false; $inB = $false; $inBT = $false
    $len = $Sql.Length
    for ($i = 0; $i -lt $len; $i++) {
        $ch = $Sql[$i]
        $next = if ($i + 1 -lt $len) { $Sql[$i + 1] } else { [char]0 }

        if (-not $inS -and -not $inD -and -not $inB -and -not $inBT) {
            if ($ch -eq '-' -and $next -eq '-') {
                while ($i -lt $len -and $Sql[$i] -ne "`n") { $i++ }
                [void]$sb.Append(' ')
                continue
            }
            if ($ch -eq '/' -and $next -eq '*') {
                $i += 2
                while ($i + 1 -lt $len -and -not ($Sql[$i] -eq '*' -and $Sql[$i + 1] -eq '/')) { $i++ }
                $i++
                [void]$sb.Append(' ')
                continue
            }
        }

        if ($ch -eq "'" -and -not $inD -and -not $inB -and -not $inBT) {
            if ($inS -and $next -eq "'") { [void]$sb.Append("''"); $i++; continue }
            $inS = -not $inS
        } elseif ($ch -eq '"' -and -not $inS -and -not $inB -and -not $inBT) {
            $inD = -not $inD
        } elseif ($ch -eq '[' -and -not $inS -and -not $inD -and -not $inBT) {
            $inB = $true
        } elseif ($ch -eq ']' -and $inB) {
            $inB = $false
        } elseif ($ch -eq '`' -and -not $inS -and -not $inD -and -not $inB) {
            $inBT = -not $inBT
        }
        [void]$sb.Append($ch)
    }
    return $sb.ToString().Trim().TrimEnd(';').Trim()
}

function ConvertFrom-SqlLikeToRegex {
    param([Parameter(Mandatory = $true)][string]$LikePattern)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('^')
    for ($i = 0; $i -lt $LikePattern.Length; $i++) {
        $ch = $LikePattern[$i]
        switch ($ch) {
            '%' { [void]$sb.Append('[\s\S]*') }
            '_' { [void]$sb.Append('[\s\S]') }
            default { [void]$sb.Append([System.Text.RegularExpressions.Regex]::Escape([string]$ch)) }
        }
    }
    [void]$sb.Append('$')
    return $sb.ToString()
}

function Split-SqlTopLevelList {
    param([AllowEmptyString()][string]$Text, [char]$Separator = ',')
    $parts = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Text)) { return ,$parts }

    $sb = New-Object System.Text.StringBuilder
    $depth = 0; $inS = $false; $inD = $false; $inB = $false; $inBT = $false

    for ($i = 0; $i -lt $Text.Length; $i++) {
        $ch = $Text[$i]
        $next = if ($i + 1 -lt $Text.Length) { $Text[$i + 1] } else { [char]0 }

        if ($ch -eq "'" -and -not $inD -and -not $inB -and -not $inBT) {
            if ($inS -and $next -eq "'") { [void]$sb.Append("''"); $i++; continue }
            $inS = -not $inS
        } elseif ($ch -eq '"' -and -not $inS -and -not $inB -and -not $inBT) {
            $inD = -not $inD
        } elseif ($ch -eq '[' -and -not $inS -and -not $inD -and -not $inBT) {
            $inB = $true
        } elseif ($ch -eq ']' -and $inB) {
            $inB = $false
        } elseif ($ch -eq '`' -and -not $inS -and -not $inD -and -not $inB) {
            $inBT = -not $inBT
        } elseif (-not $inS -and -not $inD -and -not $inB -and -not $inBT) {
            if ($ch -eq '(') { $depth++ }
            elseif ($ch -eq ')' -and $depth -gt 0) { $depth-- }
            elseif ($ch -eq $Separator -and $depth -eq 0) {
                $parts.Add($sb.ToString().Trim())
                [void]$sb.Clear()
                continue
            }
        }
        [void]$sb.Append($ch)
    }
    if ($sb.Length -gt 0) {
        $parts.Add($sb.ToString().Trim())
    }
    return ,$parts
}

function ConvertFrom-SqlIdentifier {
    param([AllowEmptyString()][string]$Raw)
    if ($null -eq $Raw) { return "" }
    $t = $Raw.Trim()
    if ($t.Length -ge 2) {
        if (($t.StartsWith('[') -and $t.EndsWith(']')) -or
            ($t.StartsWith('"') -and $t.EndsWith('"')) -or
            ($t.StartsWith('`') -and $t.EndsWith('`')) -or
            ($t.StartsWith("'") -and $t.EndsWith("'"))) {
            return $t.Substring(1, $t.Length - 2).Replace("''", "'")
        }
    }
    return $t
}

function Split-SqlClauses {
    param([Parameter(Mandatory = $true)][string]$Sql)

    $keywords = @("SELECT", "FROM", "WHERE", "GROUP BY", "HAVING", "ORDER BY", "LIMIT", "OFFSET")
    $found = New-Object System.Collections.Generic.List[object]

    $depth = 0; $inS = $false; $inD = $false; $inB = $false; $inBT = $false
    $len = $Sql.Length

    for ($i = 0; $i -lt $len; $i++) {
        $ch = $Sql[$i]
        $next = if ($i + 1 -lt $len) { $Sql[$i + 1] } else { [char]0 }

        if ($ch -eq "'" -and -not $inD -and -not $inB -and -not $inBT) {
            if ($inS -and $next -eq "'") { $i++; continue }
            $inS = -not $inS; continue
        }
        if ($ch -eq '"' -and -not $inS -and -not $inB -and -not $inBT) { $inD = -not $inD; continue }
        if ($ch -eq '[' -and -not $inS -and -not $inD -and -not $inBT) { $inB = $true; continue }
        if ($ch -eq ']' -and $inB) { $inB = $false; continue }
        if ($ch -eq '`' -and -not $inS -and -not $inD -and -not $inB) { $inBT = -not $inBT; continue }

        if ($inS -or $inD -or $inB -or $inBT) { continue }
        if ($ch -eq '(') { $depth++; continue }
        if ($ch -eq ')') { if ($depth -gt 0) { $depth-- }; continue }
        if ($depth -ne 0) { continue }

        # Must be at start of string or preceded by whitespace
        if ($i -gt 0 -and -not [char]::IsWhiteSpace($Sql[$i - 1])) { continue }

        $matchedKw = $null
        $matchedLen = 0
        foreach ($kw in $keywords) {
            $kwRegex = '^' + ($kw -replace ' ', '\s+') + '(?=\s|$|\()'
            $subLen = [Math]::Min($kw.Length + 8, $len - $i)
            $slice = $Sql.Substring($i, $subLen)
            $m = [System.Text.RegularExpressions.Regex]::Match($slice, $kwRegex, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($m.Success -and $m.Length -gt $matchedLen) {
                $matchedKw = $kw
                $matchedLen = $m.Length
            }
        }

        if ($null -ne $matchedKw) {
            $found.Add([PSCustomObject]@{
                Keyword  = $matchedKw
                Start    = $i
                BodyStart = $i + $matchedLen
            })
            $i += $matchedLen - 1
        }
    }

    $result = @{
        "SELECT"   = ""
        "FROM"     = ""
        "WHERE"    = ""
        "GROUP BY" = ""
        "HAVING"   = ""
        "ORDER BY" = ""
        "LIMIT"    = ""
        "OFFSET"   = ""
    }

    if ($found.Count -eq 0) {
        # Treat bare expression without SELECT/WHERE as a WHERE clause!
        $result["WHERE"] = $Sql
        return $result
    }

    for ($k = 0; $k -lt $found.Count; $k++) {
        $cur = $found[$k]
        $bodyEnd = if ($k + 1 -lt $found.Count) { $found[$k + 1].Start } else { $len }
        $body = $Sql.Substring($cur.BodyStart, $bodyEnd - $cur.BodyStart).Trim()
        $result[$cur.Keyword] = $body
    }

    return $result
}

function Get-SqlWhereTokens {
    param([Parameter(Mandatory = $true)][string]$Text)

    $tokens = New-Object System.Collections.Generic.List[object]
    $i = 0; $len = $Text.Length

    while ($i -lt $len) {
        $ch = $Text[$i]
        if ([char]::IsWhiteSpace($ch)) { $i++; continue }

        if ($ch -eq '(') { $tokens.Add([PSCustomObject]@{ Type = "LPAREN"; Value = "(" }); $i++; continue }
        if ($ch -eq ')') { $tokens.Add([PSCustomObject]@{ Type = "RPAREN"; Value = ")" }); $i++; continue }
        if ($ch -eq ',') { $tokens.Add([PSCustomObject]@{ Type = "COMMA";  Value = "," }); $i++; continue }

        # Single-quoted string literal ('...')
        if ($ch -eq "'") {
            $i++
            $sb = New-Object System.Text.StringBuilder
            $closed = $false
            while ($i -lt $len) {
                if ($Text[$i] -eq "'") {
                    if ($i + 1 -lt $len -and $Text[$i + 1] -eq "'") {
                        [void]$sb.Append("'")
                        $i += 2
                        continue
                    }
                    $closed = $true
                    $i++
                    break
                }
                [void]$sb.Append($Text[$i])
                $i++
            }
            if (-not $closed) { throw "Unclosed single quote in SQL WHERE clause." }
            $tokens.Add([PSCustomObject]@{ Type = "STR"; Value = $sb.ToString() })
            continue
        }

        # Bracketed identifier ([Col Name])
        if ($ch -eq '[') {
            $endIdx = $Text.IndexOf(']', $i + 1)
            if ($endIdx -lt 0) { throw "Unclosed '[' bracket in SQL WHERE clause." }
            $val = $Text.Substring($i + 1, $endIdx - $i - 1)
            $tokens.Add([PSCustomObject]@{ Type = "IDENT"; Value = $val })
            $i = $endIdx + 1
            continue
        }

        # Backtick identifier (`Col Name`)
        if ($ch -eq '`') {
            $endIdx = $Text.IndexOf('`', $i + 1)
            if ($endIdx -lt 0) { throw "Unclosed backtick identifier in SQL WHERE clause." }
            $val = $Text.Substring($i + 1, $endIdx - $i - 1)
            $tokens.Add([PSCustomObject]@{ Type = "IDENT"; Value = $val })
            $i = $endIdx + 1
            continue
        }

        # Double-quoted string/identifier ("...")
        if ($ch -eq '"') {
            $i++
            $sb = New-Object System.Text.StringBuilder
            $closed = $false
            while ($i -lt $len) {
                if ($Text[$i] -eq '"') {
                    if ($i + 1 -lt $len -and $Text[$i + 1] -eq '"') {
                        [void]$sb.Append('"')
                        $i += 2
                        continue
                    }
                    $closed = $true
                    $i++
                    break
                }
                [void]$sb.Append($Text[$i])
                $i++
            }
            if (-not $closed) { throw "Unclosed double quote in SQL WHERE clause." }
            $tokens.Add([PSCustomObject]@{ Type = "DQUOTE"; Value = $sb.ToString() })
            continue
        }

        # Two-char comparison operators
        if ($i + 1 -lt $len) {
            $two = $Text.Substring($i, 2)
            if ($two -in @(">=", "<=", "!=", "<>", "==")) {
                $tokens.Add([PSCustomObject]@{ Type = "OP"; Value = $two })
                $i += 2
                continue
            }
        }

        # Single-char comparison operators
        if ($ch -in @('=', '>', '<')) {
            $tokens.Add([PSCustomObject]@{ Type = "OP"; Value = [string]$ch })
            $i++
            continue
        }

        # Bare word or number
        $start = $i
        while ($i -lt $len -and -not [char]::IsWhiteSpace($Text[$i]) -and $Text[$i] -notin @('(', ')', ',', '=', '>', '<', '!', "'", '"', '[', ']', '`')) {
            $i++
        }
        $word = $Text.Substring($start, $i - $start)
        if ($word.Length -eq 0) {
            throw "Unexpected character '$($Text[$i])' in SQL WHERE clause."
        }
        $tokens.Add([PSCustomObject]@{ Type = "WORD"; Value = $word })
    }

    return ,$tokens
}

function ConvertFrom-SqlWhereTokensToAst {
    param([Parameter(Mandatory = $true)][object[]]$Tokens)

    $state = [PSCustomObject]@{ Tokens = $Tokens; Pos = 0 }

    $peek = {
        if ($state.Pos -lt $state.Tokens.Count) { return $state.Tokens[$state.Pos] }
        return $null
    }
    $peekUpper = {
        param([int]$Offset = 0)
        $idx = $state.Pos + $Offset
        if ($idx -lt $state.Tokens.Count -and $state.Tokens[$idx].Type -eq "WORD") {
            return $state.Tokens[$idx].Value.ToUpperInvariant()
        }
        return ""
    }
    $next = {
        $t = $state.Tokens[$state.Pos]
        $state.Pos++
        return $t
    }

    $parseOr = $null
    $parseAnd = $null
    $parseNot = $null
    $parsePrimary = $null

    $readValueText = {
        $tok = & $peek
        if ($null -eq $tok) { throw "Expected a value in SQL WHERE clause." }
        if ($tok.Type -in @("STR", "DQUOTE", "WORD", "IDENT")) {
            return (& $next).Value
        }
        throw "Unexpected token '$($tok.Value)' where a value was expected."
    }

    $parseCondition = {
        $leftTok = & $next
        if ($leftTok.Type -notin @("IDENT", "DQUOTE", "WORD")) {
            throw "Expected column name in SQL WHERE clause, got '$($leftTok.Value)'."
        }
        $colName = $leftTok.Value

        # Handle aggregate function call in HAVING e.g. COUNT(*) > 2 or SUM(Salary) > 5000
        $nextTok = & $peek
        if ($null -ne $nextTok -and $nextTok.Type -eq "LPAREN") {
            [void](& $next)
            $innerParts = New-Object System.Collections.Generic.List[string]
            while ($true) {
                $p = & $peek
                if ($null -eq $p) { throw "Unclosed '(' in function call '$colName('." }
                if ($p.Type -eq "RPAREN") { [void](& $next); break }
                $innerParts.Add((& $next).Value)
            }
            $colName = "$colName($($innerParts -join ''))"
        }

        $opTok = & $peek
        if ($null -eq $opTok) { throw "Missing operator after column '$colName'." }

        # Check multi-word / keyword operators
        $u0 = & $peekUpper 0
        $u1 = & $peekUpper 1
        $u2 = & $peekUpper 2

        if ($u0 -eq "IS") {
            [void](& $next)
            if ($u1 -eq "NOT" -and $u2 -eq "NULL") {
                [void](& $next); [void](& $next)
                return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "NotEmpty"; Value = "" }
            } elseif ($u1 -eq "NULL") {
                [void](& $next)
                return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "IsEmpty"; Value = "" }
            } elseif ($u1 -eq "NOT" -and $u2 -eq "EMPTY") {
                [void](& $next); [void](& $next)
                return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "NotEmpty"; Value = "" }
            } elseif ($u1 -eq "EMPTY") {
                [void](& $next)
                return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "IsEmpty"; Value = "" }
            }
            throw "Expected NULL or NOT NULL after IS."
        }

        $negate = $false
        if ($u0 -eq "NOT" -and $u1 -in @("IN", "LIKE", "ILIKE", "BETWEEN", "REGEXP", "RLIKE", "REGEX", "MATCHES", "CONTAINS")) {
            $negate = $true
            [void](& $next)
            $u0 = & $peekUpper 0
        }

        if ($u0 -eq "BETWEEN") {
            [void](& $next)
            $v1 = & $readValueText
            $andKw = & $peekUpper 0
            if ($andKw -ne "AND") { throw "Expected AND in BETWEEN clause for '$colName'." }
            [void](& $next)
            $v2 = & $readValueText
            $node = [PSCustomObject]@{ Kind = "BETWEEN"; Column = $colName; Val1 = $v1; Val2 = $v2 }
            if ($negate) { return [PSCustomObject]@{ Kind = "NOT"; Inner = $node } }
            return $node
        }

        if ($u0 -eq "IN") {
            [void](& $next)
            $lp = & $peek
            if ($null -eq $lp -or $lp.Type -ne "LPAREN") { throw "Expected '(' after IN for column '$colName'." }
            [void](& $next)
            $vals = New-Object System.Collections.Generic.List[string]
            while ($true) {
                $t = & $peek
                if ($null -eq $t) { throw "Unclosed '(' in IN list for '$colName'." }
                if ($t.Type -eq "RPAREN") { [void](& $next); break }
                if ($t.Type -eq "COMMA") { [void](& $next); continue }
                $vals.Add((& $readValueText))
            }
            $node = [PSCustomObject]@{ Kind = "IN"; Column = $colName; Values = $vals.ToArray() }
            if ($negate) { return [PSCustomObject]@{ Kind = "NOT"; Inner = $node } }
            return $node
        }

        if ($u0 -in @("LIKE", "ILIKE")) {
            [void](& $next)
            $pat = & $readValueText
            $rx = ConvertFrom-SqlLikeToRegex -LikePattern $pat
            $op = if ($negate) { "NotRegex" } else { "Regex" }
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = $op; Value = $rx; ForceCI = ($u0 -eq "ILIKE") }
        }

        if ($u0 -in @("REGEXP", "RLIKE", "REGEX", "MATCHES")) {
            [void](& $next)
            $pat = & $readValueText
            $op = if ($negate) { "NotRegex" } else { "Regex" }
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = $op; Value = $pat }
        }

        if ($u0 -eq "CONTAINS") {
            [void](& $next)
            $val = & $readValueText
            $op = if ($negate) { "NotContains" } else { "Contains" }
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = $op; Value = $val }
        }

        if ($u0 -eq "STARTS" -and $u1 -eq "WITH") {
            [void](& $next); [void](& $next)
            $val = & $readValueText
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "StartsWith"; Value = $val }
        }

        if ($u0 -eq "ENDS" -and $u1 -eq "WITH") {
            [void](& $next); [void](& $next)
            $val = & $readValueText
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "EndsWith"; Value = $val }
        }

        if ($u0 -eq "DOES" -and $u1 -eq "NOT" -and $u2 -eq "CONTAIN") {
            [void](& $next); [void](& $next); [void](& $next)
            $val = & $readValueText
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = "NotContains"; Value = $val }
        }

        if ($opTok.Type -eq "OP") {
            $opSym = (& $next).Value
            $val = & $readValueText
            $mappedOp = switch ($opSym) {
                "="  { "Equals" }
                "==" { "Equals" }
                "!=" { "NotEquals" }
                "<>" { "NotEquals" }
                ">"  { "GreaterThan" }
                ">=" { "GreaterOrEqual" }
                "<"  { "LessThan" }
                "<=" { "LessOrEqual" }
            }
            return [PSCustomObject]@{ Kind = "CMP"; Column = $colName; Op = $mappedOp; Value = $val }
        }

        throw "Unsupported operator '$($opTok.Value)' after column '$colName'."
    }

    $parsePrimary = {
        $tok = & $peek
        if ($null -eq $tok) { throw "Unexpected end of SQL WHERE clause." }
        if ($tok.Type -eq "LPAREN") {
            [void](& $next)
            $inner = & $parseOr
            $rp = & $peek
            if ($null -eq $rp -or $rp.Type -ne "RPAREN") {
                throw "Missing closing ')' in SQL WHERE clause."
            }
            [void](& $next)
            return $inner
        }
        return (& $parseCondition)
    }

    $parseNot = {
        if ((& $peekUpper 0) -eq "NOT") {
            [void](& $next)
            return [PSCustomObject]@{ Kind = "NOT"; Inner = (& $parseNot) }
        }
        return (& $parsePrimary)
    }

    $parseAnd = {
        $left = & $parseNot
        while ((& $peekUpper 0) -eq "AND") {
            [void](& $next)
            $right = & $parseNot
            $left = [PSCustomObject]@{ Kind = "AND"; Left = $left; Right = $right }
        }
        return $left
    }

    $parseOr = {
        $left = & $parseAnd
        while ((& $peekUpper 0) -eq "OR") {
            [void](& $next)
            $right = & $parseAnd
            $left = [PSCustomObject]@{ Kind = "OR"; Left = $left; Right = $right }
        }
        return $left
    }

    $root = & $parseOr
    if ($state.Pos -lt $state.Tokens.Count) {
        throw "Unexpected token '$($state.Tokens[$state.Pos].Value)' in SQL WHERE clause."
    }
    return $root
}

function Compile-SqlAst {
    param(
        [Parameter(Mandatory = $true)]$Node,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$Headers,
        [int]$ColCount
    )
    switch ($Node.Kind) {
        "AND" {
            return [PSCustomObject]@{ Kind = "AND"; Left = (Compile-SqlAst $Node.Left $Headers $ColCount); Right = (Compile-SqlAst $Node.Right $Headers $ColCount) }
        }
        "OR" {
            return [PSCustomObject]@{ Kind = "OR"; Left = (Compile-SqlAst $Node.Left $Headers $ColCount); Right = (Compile-SqlAst $Node.Right $Headers $ColCount) }
        }
        "NOT" {
            return [PSCustomObject]@{ Kind = "NOT"; Inner = (Compile-SqlAst $Node.Inner $Headers $ColCount) }
        }
        "CMP" {
            $ci = Resolve-TableColumnIndex -ColumnSpec $Node.Column -Headers $Headers -ColCount $ColCount -AllowAny $true
            $n1 = $null; $d1 = $null
            if ($Node.Op -in @("Equals", "NotEquals", "GreaterThan", "GreaterOrEqual", "LessThan", "LessOrEqual")) {
                $n1 = ConvertTo-ComparableNumber $Node.Value
                if ($null -eq $n1) { $d1 = ConvertTo-ComparableDate $Node.Value }
            }
            $forceCI = ($Node.PSObject.Properties.Name -contains "ForceCI" -and $Node.ForceCI)
            return [PSCustomObject]@{ Kind = "CMP"; ColIdx = $ci; Op = $Node.Op; Value = $Node.Value; Num1 = $n1; Date1 = $d1; ForceCI = $forceCI }
        }
        "BETWEEN" {
            $ci = Resolve-TableColumnIndex -ColumnSpec $Node.Column -Headers $Headers -ColCount $ColCount -AllowAny $false
            $n1 = ConvertTo-ComparableNumber $Node.Val1
            $n2 = ConvertTo-ComparableNumber $Node.Val2
            $d1 = $null; $d2 = $null
            if ($null -eq $n1 -or $null -eq $n2) {
                $d1 = ConvertTo-ComparableDate $Node.Val1
                $d2 = ConvertTo-ComparableDate $Node.Val2
            }
            return [PSCustomObject]@{ Kind = "BETWEEN"; ColIdx = $ci; Val1 = $Node.Val1; Val2 = $Node.Val2; Num1 = $n1; Num2 = $n2; Date1 = $d1; Date2 = $d2 }
        }
        "IN" {
            $ci = Resolve-TableColumnIndex -ColumnSpec $Node.Column -Headers $Headers -ColCount $ColCount -AllowAny $false
            $nums = @($Node.Values | ForEach-Object { ConvertTo-ComparableNumber $_ })
            return [PSCustomObject]@{ Kind = "IN"; ColIdx = $ci; Values = $Node.Values; Nums = $nums }
        }
    }
}

function Invoke-SqlAstNode {
    param(
        [Parameter(Mandatory = $true)]$Node,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$Row,
        [int]$ColCount,
        [bool]$CaseSensitive = $false
    )
    switch ($Node.Kind) {
        "AND" {
            if (-not (Invoke-SqlAstNode $Node.Left $Row $ColCount $CaseSensitive)) { return $false }
            return (Invoke-SqlAstNode $Node.Right $Row $ColCount $CaseSensitive)
        }
        "OR" {
            if (Invoke-SqlAstNode $Node.Left $Row $ColCount $CaseSensitive) { return $true }
            return (Invoke-SqlAstNode $Node.Right $Row $ColCount $CaseSensitive)
        }
        "NOT" {
            return (-not (Invoke-SqlAstNode $Node.Inner $Row $ColCount $CaseSensitive))
        }
        "CMP" {
            $cs = if ($Node.ForceCI) { $false } else { $CaseSensitive }
            if ($Node.ColIdx -eq -2) {
                for ($c = 0; $c -lt $ColCount; $c++) {
                    $cv = if ($c -lt $Row.Length) { $Row[$c] } else { "" }
                    if (Test-CellCondition -CellValue $cv -Operator $Node.Op -FilterValue $Node.Value -CaseSensitive $cs -FilterNum1 $Node.Num1 -FilterDate1 $Node.Date1) {
                        return $true
                    }
                }
                return $false
            }
            $cv = if ($Node.ColIdx -lt $Row.Length) { $Row[$Node.ColIdx] } else { "" }
            return (Test-CellCondition -CellValue $cv -Operator $Node.Op -FilterValue $Node.Value -CaseSensitive $cs -FilterNum1 $Node.Num1 -FilterDate1 $Node.Date1)
        }
        "BETWEEN" {
            $cv = if ($Node.ColIdx -lt $Row.Length) { $Row[$Node.ColIdx] } else { "" }
            return (Test-CellCondition -CellValue $cv -Operator "Between" -FilterValue $Node.Val1 -FilterValue2 $Node.Val2 -CaseSensitive $CaseSensitive -FilterNum1 $Node.Num1 -FilterNum2 $Node.Num2 -FilterDate1 $Node.Date1 -FilterDate2 $Node.Date2)
        }
        "IN" {
            $cv = if ($Node.ColIdx -lt $Row.Length) { $Row[$Node.ColIdx] } else { "" }
            $trimmed = if ($null -ne $cv) { $cv.Trim() } else { "" }
            $cmp = if ($CaseSensitive) { [System.StringComparison]::Ordinal } else { [System.StringComparison]::OrdinalIgnoreCase }
            $cellNum = ConvertTo-ComparableNumber $trimmed
            for ($i = 0; $i -lt $Node.Values.Count; $i++) {
                $target = $Node.Values[$i]
                $targetNum = $Node.Nums[$i]
                if ($null -ne $cellNum -and $null -ne $targetNum -and $cellNum -eq $targetNum) { return $true }
                if ($trimmed.Equals($target.Trim(), $cmp)) { return $true }
            }
            return $false
        }
    }
    return $false
}

function Invoke-SqlAggregate {
    param(
        [Parameter(Mandatory = $true)][string]$FuncName,
        [int]$ColIdx,
        [Parameter(Mandatory = $true)][System.Collections.Generic.List[object]]$GroupRows
    )
    $fn = $FuncName.ToUpperInvariant()
    if ($fn -eq "COUNT") {
        if ($ColIdx -eq -2) { return [string]$GroupRows.Count }
        $cnt = 0
        foreach ($r in $GroupRows) {
            if ($ColIdx -lt $r.Length -and -not [string]::IsNullOrWhiteSpace($r[$ColIdx])) { $cnt++ }
        }
        return [string]$cnt
    }

    $nums = New-Object System.Collections.Generic.List[double]
    foreach ($r in $GroupRows) {
        if ($ColIdx -lt $r.Length) {
            $n = ConvertTo-ComparableNumber $r[$ColIdx]
            if ($null -ne $n) { $nums.Add([double]$n) }
        }
    }
    if ($nums.Count -eq 0) { return "" }

    $sum = 0.0; $min = [double]::PositiveInfinity; $max = [double]::NegativeInfinity
    foreach ($n in $nums) {
        $sum += $n
        if ($n -lt $min) { $min = $n }
        if ($n -gt $max) { $max = $n }
    }

    switch ($fn) {
        "SUM" { return $sum.ToString("0.######", [System.Globalization.CultureInfo]::InvariantCulture) }
        "AVG" { return ($sum / $nums.Count).ToString("0.######", [System.Globalization.CultureInfo]::InvariantCulture) }
        "MIN" { return $min.ToString("0.######", [System.Globalization.CultureInfo]::InvariantCulture) }
        "MAX" { return $max.ToString("0.######", [System.Globalization.CultureInfo]::InvariantCulture) }
    }
    return ""
}

function Get-SqlAggOutputName {
    # Finds (or adds as a hidden helper column) the aggregate FN(arg); returns its output column name.
    param(
        [Parameter(Mandatory = $true)]$SelectSpecs,
        [Parameter(Mandatory = $true)][string]$Fn,
        [Parameter(Mandatory = $true)][string]$ArgRaw,
        [AllowEmptyString()][string[]]$SrcHeaders,
        [int]$ColCount
    )
    $fnU = $Fn.ToUpperInvariant()
    $arg = $ArgRaw.Trim()
    if ($arg -eq "*") {
        if ($fnU -ne "COUNT") { throw "Aggregate '$fnU(*)' requires a column name." }
        $ci = -2
    } else {
        $ci = Resolve-TableColumnIndex -ColumnSpec (ConvertFrom-SqlIdentifier $arg) -Headers $SrcHeaders -ColCount $ColCount -AllowAny $false
    }
    foreach ($sp in $SelectSpecs) {
        if ($sp.Kind -eq "AGG" -and $sp.Func -eq $fnU -and $sp.ColIdx -eq $ci) { return $sp.OutputName }
    }
    $name = "__h$($SelectSpecs.Count)"
    $SelectSpecs.Add([PSCustomObject]@{ Kind = "AGG"; Func = $fnU; ColIdx = $ci; OutputName = $name })
    return $name
}

function Get-SqlColOutputName {
    # Finds (or adds as a hidden helper column) a source column; returns its output column name.
    param(
        [Parameter(Mandatory = $true)]$SelectSpecs,
        [Parameter(Mandatory = $true)][string]$ColSpec,
        [AllowEmptyString()][string[]]$SrcHeaders,
        [int]$ColCount
    )
    $ci = Resolve-TableColumnIndex -ColumnSpec $ColSpec -Headers $SrcHeaders -ColCount $ColCount -AllowAny $false
    foreach ($sp in $SelectSpecs) {
        if ($sp.Kind -eq "COL" -and $sp.ColIdx -eq $ci) { return $sp.OutputName }
    }
    $name = "__h$($SelectSpecs.Count)"
    $SelectSpecs.Add([PSCustomObject]@{ Kind = "COL"; ColIdx = $ci; OutputName = $name })
    return $name
}

function Get-SqlScalarValue {
    param($Spec, $Row)
    $v = if ($Spec.ColIdx -ge 0 -and $Spec.ColIdx -lt $Row.Length) { [string]$Row[$Spec.ColIdx] } else { "" }
    if ($Spec.Kind -eq "FUNC") {
        switch ($Spec.Func) {
            "UPPER"  { return $v.ToUpperInvariant() }
            "LOWER"  { return $v.ToLowerInvariant() }
            "TRIM"   { return $v.Trim() }
            "LENGTH" { return [string]$v.Length }
        }
    }
    return $v
}

function Invoke-SqlQueryOnTable {
    <#
    .SYNOPSIS
        Executes a SQL SELECT / WHERE / GROUP BY / HAVING / ORDER BY / LIMIT / OFFSET query
        directly against an in-memory CSV TableData object.
    #>
    param(
        [Parameter(Mandatory = $true)]$TableData,
        [Parameter(Mandatory = $true)][string]$SqlQuery,
        [bool]$HasHeader = $true,
        [bool]$CaseSensitive = $false
    )

    $cleanedSql = Remove-SqlComments $SqlQuery
    if ([string]::IsNullOrWhiteSpace($cleanedSql)) {
        throw "SQL query is empty."
    }

    $rowCount = [int]$TableData.RowCount
    $colCount = [int]$TableData.ColCount
    $dataStart = if ($HasHeader -and $rowCount -gt 0) { 1 } else { 0 }
    $srcHeaders = if ($HasHeader -and $rowCount -gt 0) { $TableData.Rows[0] } else { @(for ($c = 1; $c -le $colCount; $c++) { "Column$c" }) }
    $originalDataRows = [Math]::Max(0, $rowCount - $dataStart)

    $clauses = Split-SqlClauses -Sql $cleanedSql

    # Parse SELECT list (DISTINCT, TOP N, expressions)
    $selectBody = $clauses["SELECT"]
    $isDistinct = $false
    $topFromSelect = 0

    if ([string]::IsNullOrWhiteSpace($selectBody)) {
        $selectBody = "*"
    } else {
        if ($selectBody -match '^(?i)DISTINCT\s+(.+)$') {
            $isDistinct = $true
            $selectBody = $Matches[1].Trim()
        }
        if ($selectBody -match '^(?i)TOP\s+(\d+)\s+(.+)$') {
            $topFromSelect = [int]$Matches[1]
            $selectBody = $Matches[2].Trim()
        }
    }

    $rawSelectItems = Split-SqlTopLevelList -Text $selectBody -Separator ','
    $selectSpecs = New-Object System.Collections.Generic.List[object]
    $hasAggregates = $false

    foreach ($item in $rawSelectItems) {
        if ($item -eq "*") {
            for ($c = 0; $c -lt $colCount; $c++) {
                $hName = if ($c -lt $srcHeaders.Length -and -not [string]::IsNullOrWhiteSpace($srcHeaders[$c])) { $srcHeaders[$c] } else { "Column$($c + 1)" }
                $selectSpecs.Add([PSCustomObject]@{ Kind = "COL"; ColIdx = $c; OutputName = $hName })
            }
            continue
        }

        $expr = $item
        $alias = ""
        $mAs = [System.Text.RegularExpressions.Regex]::Match($item, '^(?<expr>.+?)\s+(?i:AS)\s+(?<alias>\[[^\]]+\]|"[^"]+"|`[^`]+`|\S+)\s*$')
        if ($mAs.Success) {
            $expr = $mAs.Groups["expr"].Value.Trim()
            $alias = ConvertFrom-SqlIdentifier $mAs.Groups["alias"].Value
        }

        $mAgg = [System.Text.RegularExpressions.Regex]::Match($expr, '^(?<fn>COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(?<arg>.+?)\s*\)$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($mAgg.Success) {
            $hasAggregates = $true
            $fnName = $mAgg.Groups["fn"].Value.ToUpperInvariant()
            $argRaw = $mAgg.Groups["arg"].Value.Trim()
            if ($argRaw -eq "*") {
                if ($fnName -ne "COUNT") { throw "Aggregate '$fnName(*)' requires a column name." }
                $ci = -2
                $outName = if ($alias) { $alias } else { "$fnName(*)" }
            } else {
                $argClean = ConvertFrom-SqlIdentifier $argRaw
                $ci = Resolve-TableColumnIndex -ColumnSpec $argClean -Headers $srcHeaders -ColCount $colCount -AllowAny $false
                $outName = if ($alias) { $alias } else { "$fnName($argClean)" }
            }
            $selectSpecs.Add([PSCustomObject]@{ Kind = "AGG"; Func = $fnName; ColIdx = $ci; OutputName = $outName })
        } elseif ($expr -match '^(?i)(?<fn>UPPER|LOWER|TRIM|LENGTH|LEN)\s*\(\s*(?<arg>.+?)\s*\)$') {
            $fnName = $Matches["fn"].ToUpperInvariant()
            if ($fnName -eq "LEN") { $fnName = "LENGTH" }
            $argClean = ConvertFrom-SqlIdentifier $Matches["arg"]
            $ci = Resolve-TableColumnIndex -ColumnSpec $argClean -Headers $srcHeaders -ColCount $colCount -AllowAny $false
            $outName = if ($alias) { $alias } else { "$fnName($argClean)" }
            $selectSpecs.Add([PSCustomObject]@{ Kind = "FUNC"; Func = $fnName; ColIdx = $ci; OutputName = $outName })
        } else {
            $colClean = ConvertFrom-SqlIdentifier $expr
            $ci = Resolve-TableColumnIndex -ColumnSpec $colClean -Headers $srcHeaders -ColCount $colCount -AllowAny $false
            $outName = if ($alias) { $alias } elseif ($ci -lt $srcHeaders.Length -and -not [string]::IsNullOrWhiteSpace($srcHeaders[$ci])) { $srcHeaders[$ci] } else { $colClean }
            $selectSpecs.Add([PSCustomObject]@{ Kind = "COL"; ColIdx = $ci; OutputName = $outName })
        }
    }

    # 1. WHERE filter
    $filteredRows = New-Object System.Collections.Generic.List[object]
    $whereText = $clauses["WHERE"]
    if (-not [string]::IsNullOrWhiteSpace($whereText)) {
        $wTokens = Get-SqlWhereTokens -Text $whereText
        $wAst = ConvertFrom-SqlWhereTokensToAst -Tokens $wTokens
        $wCompiled = Compile-SqlAst -Node $wAst -Headers $srcHeaders -ColCount $colCount
        for ($r = $dataStart; $r -lt $rowCount; $r++) {
            $rowArr = $TableData.Rows[$r]
            if (Invoke-SqlAstNode -Node $wCompiled -Row $rowArr -ColCount $colCount -CaseSensitive $CaseSensitive) {
                $filteredRows.Add($rowArr)
            }
        }
    } else {
        for ($r = $dataStart; $r -lt $rowCount; $r++) {
            $filteredRows.Add($TableData.Rows[$r])
        }
    }

    $matchedDataRows = $filteredRows.Count

    # 1b. Hidden helper columns so ORDER BY / HAVING may use columns or aggregates that are not in the SELECT list
    $visCount = $selectSpecs.Count
    $orderPlan = New-Object System.Collections.Generic.List[object]
    $orderText = $clauses["ORDER BY"]
    if (-not [string]::IsNullOrWhiteSpace($orderText)) {
        foreach ($oRaw in (Split-SqlTopLevelList -Text $orderText -Separator ',')) {
            $oItem = $oRaw.Trim()
            $dir = "Ascending"
            $mDir = [System.Text.RegularExpressions.Regex]::Match($oItem, '^(?<col>.+?)\s+(?<dir>ASC|DESC)\s*$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            if ($mDir.Success) {
                $colClean = ConvertFrom-SqlIdentifier $mDir.Groups["col"].Value
                if ($mDir.Groups["dir"].Value.ToUpperInvariant() -eq "DESC") { $dir = "Descending" }
            } else {
                $colClean = ConvertFrom-SqlIdentifier $oItem
            }
            $outName = $null
            foreach ($sp in $selectSpecs) {
                if ([string]::Equals($sp.OutputName, $colClean, [System.StringComparison]::OrdinalIgnoreCase)) { $outName = $sp.OutputName; break }
            }
            if ($null -eq $outName) {
                if ($colClean -match '^\d+$') {
                    $pos = [int]$colClean
                    if ($pos -lt 1 -or $pos -gt $visCount) { throw "ORDER BY position $pos is out of range (1..$visCount)." }
                    $outName = $selectSpecs[$pos - 1].OutputName
                } elseif ($colClean -match '^(?i)(?<fn>COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(?<arg>.+?)\s*\)$') {
                    $outName = Get-SqlAggOutputName -SelectSpecs $selectSpecs -Fn $Matches["fn"] -ArgRaw $Matches["arg"] -SrcHeaders $srcHeaders -ColCount $colCount
                } else {
                    $outName = Get-SqlColOutputName -SelectSpecs $selectSpecs -ColSpec $colClean -SrcHeaders $srcHeaders -ColCount $colCount
                }
            }
            $orderPlan.Add([PSCustomObject]@{ Col = $outName; Dir = $dir })
        }
    }

    $havingText = $clauses["HAVING"]
    if (-not [string]::IsNullOrWhiteSpace($havingText)) {
        # Replace aggregate calls such as COUNT(*) / AVG(Salary) with references to (hidden) result columns
        $aggMatches = @([System.Text.RegularExpressions.Regex]::Matches($havingText, '(?i)\b(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*([^()]*?)\s*\)'))
        for ($mi = $aggMatches.Count - 1; $mi -ge 0; $mi--) {
            $am = $aggMatches[$mi]
            $nm = Get-SqlAggOutputName -SelectSpecs $selectSpecs -Fn $am.Groups[1].Value -ArgRaw $am.Groups[2].Value -SrcHeaders $srcHeaders -ColCount $colCount
            $havingText = $havingText.Substring(0, $am.Index) + "[" + $nm + "]" + $havingText.Substring($am.Index + $am.Length)
        }
    }
    for ($hi = $visCount; $hi -lt $selectSpecs.Count; $hi++) {
        if ($selectSpecs[$hi].Kind -eq "AGG") { $hasAggregates = $true }
    }

    # 2. GROUP BY & SELECT projection
    $groupByText = $clauses["GROUP BY"]
    $outHeaders = @($selectSpecs | ForEach-Object { $_.OutputName })
    $outColCount = $outHeaders.Length
    $projectedRows = New-Object System.Collections.Generic.List[object]

    if (-not [string]::IsNullOrWhiteSpace($groupByText) -or $hasAggregates) {
        $groupMap = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
        $groupOrder = New-Object System.Collections.Generic.List[string]

        if (-not [string]::IsNullOrWhiteSpace($groupByText)) {
            $grpCols = Split-SqlTopLevelList -Text $groupByText -Separator ','
            $grpIdxs = @($grpCols | ForEach-Object { Resolve-TableColumnIndex -ColumnSpec (ConvertFrom-SqlIdentifier $_) -Headers $srcHeaders -ColCount $colCount -AllowAny $false })

            foreach ($r in $filteredRows) {
                $keyParts = @($grpIdxs | ForEach-Object { if ($_ -lt $r.Length) { [string]$r[$_] } else { "" } })
                $key = $keyParts -join "`0"
                if (-not $groupMap.ContainsKey($key)) {
                    $groupMap[$key] = New-Object System.Collections.Generic.List[object]
                    $groupOrder.Add($key)
                }
                $groupMap[$key].Add($r)
            }
        } else {
            # Single global aggregate group
            $groupMap["__ALL__"] = $filteredRows
            $groupOrder.Add("__ALL__")
        }

        foreach ($gKey in $groupOrder) {
            $gRows = $groupMap[$gKey]
            $sampleRow = if ($gRows.Count -gt 0) { $gRows[0] } else { @() }
            $outArr = New-Object string[] $outColCount
            for ($c = 0; $c -lt $outColCount; $c++) {
                $sp = $selectSpecs[$c]
                if ($sp.Kind -eq "AGG") {
                    $outArr[$c] = Invoke-SqlAggregate -FuncName $sp.Func -ColIdx $sp.ColIdx -GroupRows $gRows
                } else {
                    $outArr[$c] = Get-SqlScalarValue -Spec $sp -Row $sampleRow
                }
            }
            $projectedRows.Add($outArr)
        }
    } else {
        $seenDistinct = New-Object 'System.Collections.Generic.HashSet[string]' ($(if ($CaseSensitive) { [System.StringComparer]::Ordinal } else { [System.StringComparer]::OrdinalIgnoreCase }))
        foreach ($r in $filteredRows) {
            $outArr = New-Object string[] $outColCount
            for ($c = 0; $c -lt $outColCount; $c++) {
                $sp = $selectSpecs[$c]
                $outArr[$c] = Get-SqlScalarValue -Spec $sp -Row $r
            }
            if ($isDistinct) {
                $sig = @($outArr[0..($visCount - 1)]) -join "`0"
                if (-not $seenDistinct.Add($sig)) { continue }
            }
            $projectedRows.Add($outArr)
        }
    }

    # 3. HAVING (applied on projected/grouped rows)
    if (-not [string]::IsNullOrWhiteSpace($havingText)) {
        $hTokens = Get-SqlWhereTokens -Text $havingText
        $hAst = ConvertFrom-SqlWhereTokensToAst -Tokens $hTokens
        $hCompiled = Compile-SqlAst -Node $hAst -Headers $outHeaders -ColCount $outColCount
        $kept = New-Object System.Collections.Generic.List[object]
        foreach ($r in $projectedRows) {
            if (Invoke-SqlAstNode -Node $hCompiled -Row $r -ColCount $outColCount -CaseSensitive $CaseSensitive) {
                $kept.Add($r)
            }
        }
        $projectedRows = $kept
    }

    # 4. ORDER BY (multi-column, auto-detects numeric/date/text per column, blanks last!)
    if ($orderPlan.Count -gt 0 -and $projectedRows.Count -gt 1) {
        # Apply from least-significant sort key to most-significant (stable sort preserves tie order!)
        for ($sIdx = $orderPlan.Count - 1; $sIdx -ge 0; $sIdx--) {
            $plan = $orderPlan[$sIdx]
            $sortIdx = 0
            for ($k = 0; $k -lt $outHeaders.Length; $k++) {
                if ([string]::Equals($outHeaders[$k], $plan.Col, [System.StringComparison]::OrdinalIgnoreCase)) { $sortIdx = $k; break }
            }
            $tempTable = New-Object System.Collections.Generic.List[object]
            $tempTable.Add($outHeaders)
            foreach ($r in $projectedRows) { $tempTable.Add($r) }
            $sortRes = Invoke-TableFilterAndSort -TableData ([PSCustomObject]@{ Rows = $tempTable; RowCount = $tempTable.Count; ColCount = $outColCount }) `
                -HasHeader $true -SortColumn ([string]($sortIdx + 1)) -SortDirection $plan.Dir -SortType "Auto"
            $projectedRows = New-Object System.Collections.Generic.List[object]
            for ($i = 1; $i -lt $sortRes.RowCount; $i++) { $projectedRows.Add($sortRes.Rows[$i]) }
        }
    }

    # 5. OFFSET & LIMIT / TOP N
    $offset = 0
    $limit = $topFromSelect

    if (-not [string]::IsNullOrWhiteSpace($clauses["OFFSET"])) {
        if ($clauses["OFFSET"] -match '^\s*(\d+)') { $offset = [int]$Matches[1] }
    }
    if (-not [string]::IsNullOrWhiteSpace($clauses["LIMIT"])) {
        $limText = $clauses["LIMIT"]
        if ($limText -match '^\s*(\d+)\s*,\s*(\d+)\s*$') {
            $offset = [int]$Matches[1]
            $limit = [int]$Matches[2]
        } elseif ($limText -match '^\s*(\d+)\s+(?i:OFFSET)\s+(\d+)\s*$') {
            $limit = [int]$Matches[1]
            $offset = [int]$Matches[2]
        } elseif ($limText -match '^\s*(\d+)\s*$') {
            $limit = [int]$Matches[1]
        } else {
            throw "Invalid LIMIT clause: '$limText'."
        }
    }

    $finalRows = New-Object System.Collections.Generic.List[object]
    $visHeaders = @($outHeaders[0..($visCount - 1)])
    $finalRows.Add($visHeaders)

    $startIdx = [Math]::Min($offset, $projectedRows.Count)
    $endIdx = if ($limit -gt 0) { [Math]::Min($startIdx + $limit, $projectedRows.Count) } else { $projectedRows.Count }
    for ($i = $startIdx; $i -lt $endIdx; $i++) {
        $finalRows.Add($(if ($visCount -lt $outColCount) { [string[]]@($projectedRows[$i][0..($visCount - 1)]) } else { $projectedRows[$i] }))
    }

    return [PSCustomObject]@{
        Rows              = $finalRows
        RowCount          = $finalRows.Count
        ColCount          = $visCount
        OriginalDataRows  = $originalDataRows
        MatchedDataRows   = $matchedDataRows
        OutputDataRows    = ($finalRows.Count - 1)
        Applied           = $true
        EffectiveSortType = "SQL"
    }
}
