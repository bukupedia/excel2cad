<#
    ExcelText-Read.ps1  -  helper for ExcelText.lsp (AutoCAD 2022)

    Reads a cell range from an .xlsx / .xlsm / .csv file and writes a small
    plain-text result file that ExcelText.lsp reads back.

    Pure .NET: no Excel, no COM, no Office installation and no build step.
    .xlsx files are read straight out of the ZIP package, so a workbook that is
    currently open in Excel can still be read.

    Result file layout (one LF-terminated line per record):

        OK
        <cell count>
        <numeric flag><TAB><value>      one line per cell, row by row

        ERR
        <message>

    Numeric flag is "1" when the cell holds a number, "0" for text.

    Examples:
        powershell -NoProfile -ExecutionPolicy Bypass -File ExcelText-Read.ps1 `
            -Path "C:\data\prices.xlsx" -Sheet "Sheet1" -Range "D133:D143" -Out "%TEMP%\out.txt"
        powershell -NoProfile -ExecutionPolicy Bypass -File ExcelText-Read.ps1 `
            -Path "C:\data\prices.xlsx" -ListSheets -Out "%TEMP%\sheets.txt"
#>

[CmdletBinding()]
param(
    [string]$Path,
    [string]$Sheet,
    [string]$Range,
    [string]$Out,
    [switch]$ListSheets
)

$ErrorActionPreference = 'Stop'

$NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$NS_REL  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# ---------------------------------------------------------------- output -----

$script:OutEncoding = $null

function Get-OutEncoding {
    if ($script:OutEncoding) { return $script:OutEncoding }
    # The ANSI code page keeps the file byte-compatible with AutoLISP's read-line.
    $enc = [System.Text.Encoding]::Default
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        try {
            $cp = [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage
            if ($cp -gt 0) { $enc = [System.Text.Encoding]::GetEncoding($cp) }
        } catch { }
    }
    $script:OutEncoding = $enc
    return $enc
}

function Write-Result {
    param([string[]]$Lines)
    if ([string]::IsNullOrEmpty($Out)) { return }
    $text = ($Lines -join "`n") + "`n"
    [System.IO.File]::WriteAllText($Out, $text, (Get-OutEncoding))
}

function Fail {
    param([string]$Message)
    Write-Result @('ERR', $Message)
    exit 1
}

function Clean-Value {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return ($Text -replace "[`t`r`n]", ' ')
}

# Characters the ANSI code page cannot represent are written as \uXXXX escapes,
# which ExcelText.lsp turns back into characters with (chr).
$script:EscapeCache = @{}

function ConvertTo-LispSafe {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $hasHigh = $false
    foreach ($ch in $Text.ToCharArray()) { if ([int][char]$ch -gt 127) { $hasHigh = $true; break } }
    if (-not $hasHigh) { return $Text }

    $enc = Get-OutEncoding
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int][char]$ch
        if ($code -lt 128) { [void]$sb.Append($ch); continue }
        $safe = $script:EscapeCache[$code]
        if ($null -eq $safe) {
            $safe = $false
            try {
                $bytes = $enc.GetBytes([string]$ch)
                if ($enc.GetString($bytes) -eq [string]$ch) { $safe = $true }
            } catch { }
            $script:EscapeCache[$code] = $safe
        }
        if ($safe) { [void]$sb.Append($ch) } else { [void]$sb.Append(('\u{0:x4}' -f $code)) }
    }
    return $sb.ToString()
}

function ConvertTo-PlainNumber {
    param([string]$Text)
    $value = 0.0
    if (-not [double]::TryParse($Text, [System.Globalization.NumberStyles]::Float,
                                 [System.Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        return $Text
    }
    if ([double]::IsNaN($value) -or [double]::IsInfinity($value)) { return $Text }
    # plain decimal notation: AutoLISP's atof does not understand 1E-07
    return $value.ToString('0.#########################', [System.Globalization.CultureInfo]::InvariantCulture)
}

# ------------------------------------------------------------ file access ----

function Get-ReadableCopy {
    param([string]$Source)
    $ext = [System.IO.Path]::GetExtension($Source)
    $temp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(),
                                      'ExcelText_' + [Guid]::NewGuid().ToString('N') + $ext)
    $lastError = $null
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try {
            $in = New-Object System.IO.FileStream -ArgumentList @($Source, [System.IO.FileMode]::Open,
                                                  [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                $out = New-Object System.IO.FileStream -ArgumentList @($temp, [System.IO.FileMode]::Create,
                                                       [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
                try { $in.CopyTo($out) } finally { $out.Dispose() }
            } finally { $in.Dispose() }
            return $temp
        } catch {
            $lastError = $_
            Start-Sleep -Milliseconds 250
        }
    }
    throw ("The file could not be read. It may be locked by another program. " +
           "Close it in Excel (or press Ctrl+S and retry). Details: " + $lastError.Exception.Message)
}

function Get-FileText {
    param([string]$File)
    $bytes = [System.IO.File]::ReadAllBytes($File)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    return (Get-OutEncoding).GetString($bytes)
}

# ---------------------------------------------------------------- range ------

function Convert-ColToIndex {
    param([string]$Letters)
    $n = 0
    foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) {
        $code = [int][char]$ch
        if ($code -lt 65 -or $code -gt 90) { throw "Column '$Letters' is not a valid column." }
        $n = $n * 26 + ($code - 64)
    }
    return $n
}

function Parse-RangeText {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { throw 'No cell range was given.' }

    $t = $Text -replace '\s', ''
    $t = $t -replace '\$', ''
    $t = $t -replace [char]0x2013, '-'
    $t = $t -replace [char]0x2014, '-'
    $t = $t -replace '\.\.', ':'

    $c1 = 0; $c2 = 0; $r1 = 0; $r2 = 0
    if ($t -match '^([A-Za-z]{1,3})(\d{1,7})$') {
        $c1 = Convert-ColToIndex $Matches[1]; $c2 = $c1
        $r1 = [int]$Matches[2];              $r2 = $r1
    }
    elseif ($t -match '^([A-Za-z]{1,3})(\d{1,7})[:\-]([A-Za-z]{1,3})(\d{1,7})$') {
        $c1 = Convert-ColToIndex $Matches[1]; $r1 = [int]$Matches[2]
        $c2 = Convert-ColToIndex $Matches[3]; $r2 = [int]$Matches[4]
    }
    elseif ($t -match '^([A-Za-z]{1,3})(\d{1,7})[:\-](\d{1,7})$') {
        $c1 = Convert-ColToIndex $Matches[1]; $c2 = $c1
        $r1 = [int]$Matches[2];               $r2 = [int]$Matches[3]
    }
    elseif ($t -match '^([A-Za-z]{1,3})[:\-]([A-Za-z]{1,3})$') {
        $c1 = Convert-ColToIndex $Matches[1]; $c2 = Convert-ColToIndex $Matches[2]
        $r1 = 1; $r2 = 0                       # 0 = "down to the last used row"
    }
    else {
        throw ("Cell range '" + $Text + "' is not valid. Use for example D133:D143, " +
               "D133-D143, D133, A1:B10 or D:D")
    }

    if ($r1 -lt 1) { throw ("Cell range '" + $Text + "' is not valid: row numbers start at 1.") }

    $lowRow  = $r1
    $highRow = $r2
    if ($r2 -eq 0) { $highRow = 0 } else { $highRow = [Math]::Max($r1, $r2); $lowRow = [Math]::Min($r1, $r2) }

    return [pscustomobject]@{
        C1 = [Math]::Min($c1, $c2)
        C2 = [Math]::Max($c1, $c2)
        R1 = $lowRow
        R2 = $highRow
    }
}

# -------------------------------------------------------------- xlsx --------

function Resolve-PartPath {
    param([string]$Target)
    if ([string]::IsNullOrEmpty($Target)) { return $null }
    if ($Target.StartsWith('/')) { return $Target.TrimStart('/') }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($seg in ('xl/' + $Target).Split('/')) {
        if ($seg -eq '' -or $seg -eq '.') { continue }
        if ($seg -eq '..') {
            if ($parts.Count -gt 0) { $parts.RemoveAt($parts.Count - 1) }
            continue
        }
        $parts.Add($seg)
    }
    return ($parts -join '/')
}

function Get-ZipEntryText {
    param([System.IO.Compression.ZipArchive]$Zip, [string]$Name)
    $entry = $null
    foreach ($e in $Zip.Entries) { if ($e.FullName -ceq $Name) { $entry = $e; break } }
    if (-not $entry) {
        foreach ($e in $Zip.Entries) {
            if ($e.FullName.ToLowerInvariant() -eq $Name.ToLowerInvariant()) { $entry = $e; break }
        }
    }
    if (-not $entry) { return $null }
    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader -ArgumentList @($stream, [System.Text.Encoding]::UTF8, $true)
        return $reader.ReadToEnd()
    } finally {
        $stream.Dispose()
    }
}

function Get-XlsxSheetList {
    param([System.IO.Compression.ZipArchive]$Zip)
    $wbText = Get-ZipEntryText $Zip 'xl/workbook.xml'
    if (-not $wbText) { throw 'This file is not a valid .xlsx workbook (xl/workbook.xml is missing).' }
    $wb = [xml]$wbText
    $ns = New-Object System.Xml.XmlNamespaceManager -ArgumentList $wb.NameTable
    $ns.AddNamespace('m', $NS_MAIN)
    $ns.AddNamespace('r', $NS_REL)

    $targets = @{}
    $relText = Get-ZipEntryText $Zip 'xl/_rels/workbook.xml.rels'
    if ($relText) {
        $rels = [xml]$relText
        foreach ($rel in $rels.DocumentElement.ChildNodes) {
            if ($rel.NodeType -eq 'Element') {
                $targets[[string]$rel.GetAttribute('Id')] = [string]$rel.GetAttribute('Target')
            }
        }
    }

    $list = New-Object System.Collections.Generic.List[object]
    $idx = 0
    foreach ($node in $wb.SelectNodes('//m:sheets/m:sheet', $ns)) {
        $idx++
        $name = [string]$node.GetAttribute('name')
        $rid = [string]$node.GetAttribute('id', $NS_REL)
        $part = $null
        if ($rid -and $targets.ContainsKey($rid)) { $part = Resolve-PartPath $targets[$rid] }
        if (-not $part) { $part = 'xl/worksheets/sheet' + $idx + '.xml' }
        $list.Add([pscustomobject]@{ Index = $idx; Name = $name; Part = $part })
    }
    if ($list.Count -eq 0) { throw 'The workbook contains no worksheets.' }
    return $list
}

function Select-XlsxSheet {
    param($Sheets, [string]$Wanted)
    if ([string]::IsNullOrWhiteSpace($Wanted)) { return $Sheets[0] }
    $w = $Wanted.Trim()

    foreach ($s in $Sheets) { if ($s.Name -eq $w) { return $s } }
    foreach ($s in $Sheets) { if ($s.Name -ieq $w) { return $s } }

    $asNumber = 0
    if ([int]::TryParse($w, [ref]$asNumber)) {
        if ($asNumber -ge 1 -and $asNumber -le $Sheets.Count) { return $Sheets[$asNumber - 1] }
    }

    $names = ($Sheets | ForEach-Object { $_.Name }) -join ' | '
    throw ("Worksheet '" + $Wanted + "' was not found. Available worksheets: " + $names)
}

function Get-SharedStrings {
    param([System.IO.Compression.ZipArchive]$Zip)
    $result = New-Object System.Collections.Generic.List[string]
    $text = Get-ZipEntryText $Zip 'xl/sharedStrings.xml'
    if (-not $text) { return $result }
    $doc = [xml]$text
    $ns = New-Object System.Xml.XmlNamespaceManager -ArgumentList $doc.NameTable
    $ns.AddNamespace('m', $NS_MAIN)
    $ns.AddNamespace('r', $NS_REL)
    foreach ($si in $doc.SelectNodes('//m:si', $ns)) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($t in $si.SelectNodes('.//m:t[not(ancestor::m:rPh)]', $ns)) { [void]$sb.Append($t.InnerText) }
        $result.Add($sb.ToString())
    }
    return $result
}

function Test-DateFormatCode {
    param([string]$Code)
    if ([string]::IsNullOrEmpty($Code)) { return $false }
    $c = $Code
    $c = [regex]::Replace($c, '"[^"]*"', '')      # quoted literals
    $c = [regex]::Replace($c, '\[[^\]]*\]', '')   # [$-409], [Red], [h] ...
    $c = [regex]::Replace($c, '\\.', '')          # escaped characters
    return ($c -match 'yy|dd|mmm|hh|ss|mm:')
}

function Get-DateStyles {
    param([System.IO.Compression.ZipArchive]$Zip)
    $dateIds = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach ($i in 14..22) { [void]$dateIds.Add($i) }
    foreach ($i in 45..47) { [void]$dateIds.Add($i) }

    $xfFmt = @()
    $text = Get-ZipEntryText $Zip 'xl/styles.xml'
    if ($text) {
        $doc = [xml]$text
        $ns = New-Object System.Xml.XmlNamespaceManager -ArgumentList $doc.NameTable
    $ns.AddNamespace('m', $NS_MAIN)
    $ns.AddNamespace('r', $NS_REL)
        $custom = @{}
        foreach ($nf in $doc.SelectNodes('//m:numFmts/m:numFmt', $ns)) {
            $custom[[int]$nf.GetAttribute('numFmtId')] = [string]$nf.GetAttribute('formatCode')
        }
        $xfList = New-Object System.Collections.Generic.List[int]
        foreach ($xf in $doc.SelectNodes('//m:cellXfs/m:xf', $ns)) {
            $id = 0
            [void][int]::TryParse([string]$xf.GetAttribute('numFmtId'), [ref]$id)
            $xfList.Add($id)
        }
        $xfFmt = $xfList.ToArray()
        foreach ($key in $custom.Keys) {
            if (Test-DateFormatCode $custom[$key]) { [void]$dateIds.Add([int]$key) }
        }
    }
    return [pscustomobject]@{ XfFmt = $xfFmt; DateIds = $dateIds }
}

function Format-ExcelDate {
    param([string]$Serial, $DateStyles, [int]$StyleIndex)
    $fmtId = 0
    if ($StyleIndex -ge 0 -and $StyleIndex -lt $DateStyles.XfFmt.Length) {
        $fmtId = $DateStyles.XfFmt[$StyleIndex]
    }
    if (-not $DateStyles.DateIds.Contains($fmtId)) { return $null }

    $value = 0.0
    if (-not [double]::TryParse($Serial, [System.Globalization.NumberStyles]::Float,
                                [System.Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        return $null
    }
    try {
        $dt = [DateTime]::FromOADate($value)
    } catch {
        return $null
    }
    if ($dt.TimeOfDay.TotalSeconds -eq 0) {
        return $dt.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return $dt.ToString('yyyy-MM-dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Read-XlsxCells {
    param($Zip, $SheetInfo, $Rng)
    $shared = @(Get-SharedStrings $Zip)
    $dateStyles = Get-DateStyles $Zip

    $text = Get-ZipEntryText $Zip $SheetInfo.Part
    if (-not $text) { throw ("Worksheet '" + $SheetInfo.Name + "' could not be read from the file.") }
    $doc = [xml]$text
    $ns = New-Object System.Xml.XmlNamespaceManager -ArgumentList $doc.NameTable
    $ns.AddNamespace('m', $NS_MAIN)
    $ns.AddNamespace('r', $NS_REL)

    $cells = @{}
    $maxRow = 0
    $rowIndex = 0

    foreach ($row in $doc.SelectNodes('//m:sheetData/m:row', $ns)) {
        $rowIndex++
        $rowAttr = [string]$row.GetAttribute('r')
        if ($rowAttr -match '^\d+$') { $rowIndex = [int]$rowAttr }
        if ($rowIndex -gt $maxRow) { $maxRow = $rowIndex }
        if ($rowIndex -lt $Rng.R1) { continue }
        if ($Rng.R2 -gt 0 -and $rowIndex -gt $Rng.R2) { continue }

        $colIndex = 0
        foreach ($cell in $row.SelectNodes('m:c', $ns)) {
            $colIndex++
            $ref = [string]$cell.GetAttribute('r')
            if ($ref -match '^([A-Za-z]{1,3})\d+$') { $colIndex = Convert-ColToIndex $Matches[1] }
            if ($colIndex -lt $Rng.C1 -or $colIndex -gt $Rng.C2) { continue }

            $type = [string]$cell.GetAttribute('t')
            $styleIndex = -1
            $styleAttr = [string]$cell.GetAttribute('s')
            if ($styleAttr -match '^\d+$') { $styleIndex = [int]$styleAttr }

            $vNode = $cell.SelectSingleNode('m:v', $ns)
            $raw = ''
            if ($vNode) { $raw = $vNode.InnerText }
            $isNumeric = $false
            $value = ''

            switch ($type) {
                's' {
                    $idx = -1
                    if ([int]::TryParse($raw.Trim(), [ref]$idx) -and $idx -ge 0 -and $idx -lt $shared.Count) {
                        $value = $shared[$idx]
                    }
                }
                'inlineStr' {
                    $isNode = $cell.SelectSingleNode('m:is', $ns)
                    if ($isNode) {
                        $sb = New-Object System.Text.StringBuilder
                        foreach ($t in $isNode.SelectNodes('.//m:t', $ns)) { [void]$sb.Append($t.InnerText) }
                        $value = $sb.ToString()
                    }
                }
                'b' { if ($raw.Trim() -eq '1') { $value = 'TRUE' } else { $value = 'FALSE' } }
                'e' { $value = $raw }
                'str' { $value = $raw }
                'd' { $value = $raw }
                default {
                    if ($raw -ne '') {
                        $dateText = Format-ExcelDate $raw $dateStyles $styleIndex
                        if ($null -ne $dateText) {
                            $value = $dateText
                        } else {
                            $value = ConvertTo-PlainNumber $raw
                            $isNumeric = $true
                        }
                    }
                }
            }

            if ($null -eq $value) { $value = '' }
            $cells["$colIndex,$rowIndex"] = [pscustomobject]@{
                V = (ConvertTo-LispSafe (Clean-Value $value))
                N = $isNumeric
            }
        }
    }

    return [pscustomobject]@{ Cells = $cells; MaxRow = $maxRow }
}

# --------------------------------------------------------------- csv --------

function Get-Delimiter {
    param([string]$Text)
    $line = $Text
    $nl = $line.IndexOf("`n")
    if ($nl -ge 0) { $line = $line.Substring(0, $nl) }

    $inQuotes = $false
    $semi = 0; $comma = 0; $tab = 0
    foreach ($ch in $line.ToCharArray()) {
        if ($ch -eq '"') { $inQuotes = -not $inQuotes; continue }
        if ($inQuotes) { continue }
        if ($ch -eq ';') { $semi++ }
        elseif ($ch -eq ',') { $comma++ }
        elseif ($ch -eq "`t") { $tab++ }
    }
    if ($tab -gt 0 -and $tab -ge $semi -and $tab -ge $comma) { return "`t" }
    if ($semi -gt $comma) { return ';' }
    return ','
}

function Read-CsvGrid {
    param([string]$Text, [string]$Delimiter)
    $rows = New-Object System.Collections.Generic.List[object]
    $fields = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQuotes = $false
    $i = 0
    $len = $Text.Length

    while ($i -lt $len) {
        $ch = $Text[$i]
        if ($inQuotes) {
            if ($ch -eq '"') {
                if (($i + 1) -lt $len -and $Text[$i + 1] -eq '"') {
                    [void]$sb.Append('"'); $i += 2; continue
                }
                $inQuotes = $false; $i++; continue
            }
            [void]$sb.Append($ch); $i++; continue
        }
        if ($ch -eq '"') { $inQuotes = $true; $i++; continue }
        if ($ch -eq $Delimiter) {
            $fields.Add($sb.ToString()); [void]$sb.Clear(); $i++; continue
        }
        if ($ch -eq "`r") { $i++; continue }
        if ($ch -eq "`n") {
            $fields.Add($sb.ToString()); [void]$sb.Clear()
            $rows.Add($fields.ToArray())
            $fields = New-Object System.Collections.Generic.List[string]
            $i++; continue
        }
        [void]$sb.Append($ch); $i++
    }
    if ($sb.Length -gt 0 -or $fields.Count -gt 0) {
        $fields.Add($sb.ToString())
        $rows.Add($fields.ToArray())
    }
    return $rows
}

function Read-CsvCells {
    param([string]$Text, $Rng)
    $delimiter = Get-Delimiter $Text
    $rows = Read-CsvGrid -Text $Text -Delimiter $delimiter

    $cells = @{}
    $rowIndex = 0
    foreach ($row in $rows) {
        $rowIndex++
        if ($rowIndex -lt $Rng.R1) { continue }
        if ($Rng.R2 -gt 0 -and $rowIndex -gt $Rng.R2) { continue }
        for ($c = $Rng.C1; $c -le $Rng.C2; $c++) {
            if (($c - 1) -lt $row.Length) {
                $raw = [string]$row[$c - 1]
                $isNumeric = $false
                $value = $raw
                $trimmed = $raw.Trim()
                if ($trimmed -match '^[+-]?(\d+(\.\d*)?|\.\d+)$' -and
                    $trimmed -notmatch '^[+-]?0\d') {
                    $isNumeric = $true
                }
                elseif ($delimiter -eq ';' -and $trimmed -match '^[+-]?\d+,\d+$') {
                    $isNumeric = $true
                    $value = $trimmed.Replace(',', '.')
                }
                $cells["$c,$rowIndex"] = [pscustomobject]@{ V = (ConvertTo-LispSafe (Clean-Value $value)); N = $isNumeric }
            }
        }
    }
    return [pscustomobject]@{ Cells = $cells; MaxRow = $rowIndex }
}

# --------------------------------------------------------------- main -------

try {
    if ([string]::IsNullOrWhiteSpace($Path)) { Fail 'No input file was given.' }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { Fail ("File not found: " + $Path) }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()

    if ($extension -in @('.xlsx', '.xlsm', '.xltx', '.xltm')) {
        try {
            Add-Type -AssemblyName System.IO.Compression | Out-Null
            Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
        } catch { }

        $copy = Get-ReadableCopy $Path
        try {
            try {
                $zip = [System.IO.Compression.ZipFile]::OpenRead($copy)
            } catch {
                throw ('This file could not be opened as an .xlsx workbook. ' +
                       'It may be damaged, password protected, or a different file type renamed to .xlsx.')
            }
            try {
                $sheets = @(Get-XlsxSheetList $zip)

                if ($ListSheets) {
                    $lines = New-Object System.Collections.Generic.List[string]
                    $lines.Add('OK')
                    $lines.Add([string]$sheets.Count)
                    foreach ($s in $sheets) { $lines.Add((Clean-Value $s.Name)) }
                    Write-Result $lines.ToArray()
                    exit 0
                }

                $chosen = Select-XlsxSheet $sheets $Sheet
                $rng = Parse-RangeText $Range
                $data = Read-XlsxCells $zip $chosen $rng
            } finally {
                $zip.Dispose()
            }
        } finally {
            if ($copy -and (Test-Path -LiteralPath $copy)) { Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue }
        }
    }
    elseif ($extension -in @('.csv', '.txt', '.tsv')) {
        $copy = Get-ReadableCopy $Path
        try {
            if ($ListSheets) {
                Write-Result @('OK', '0')
                exit 0
            }
            $text = Get-FileText $copy
            $rng = Parse-RangeText $Range
            $data = Read-CsvCells -Text $text -Rng $rng
        } finally {
            if ($copy -and (Test-Path -LiteralPath $copy)) { Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue }
        }
    }
    elseif ($extension -eq '.xls') {
        Fail 'The old .xls format is not supported. Save the workbook as .xlsx or .csv and try again.'
    }
    else {
        Fail ("Unsupported file type '" + $extension + "'. Use .xlsx, .xlsm, .csv or .txt.")
    }

    $lastRow = $rng.R2
    if ($lastRow -le 0) { $lastRow = [Math]::Max($data.MaxRow, $rng.R1) }
    if ($lastRow -lt $rng.R1) { $lastRow = $rng.R1 }

    $lines = New-Object System.Collections.Generic.List[string]
    $count = 0
    for ($r = $rng.R1; $r -le $lastRow; $r++) {
        for ($c = $rng.C1; $c -le $rng.C2; $c++) {
            $count++
            $cell = $data.Cells["$c,$r"]
            if ($null -eq $cell) {
                $lines.Add("0`t")
            } else {
                $flag = '0'
                if ($cell.N) { $flag = '1' }
                $lines.Add($flag + "`t" + (ConvertTo-LispSafe $cell.V))
            }
        }
    }

    $result = New-Object System.Collections.Generic.List[string]
    $result.Add('OK')
    $result.Add([string]$count)
    $result.AddRange($lines)
    Write-Result $result.ToArray()
    exit 0
}
catch {
    Fail $_.Exception.Message
}
