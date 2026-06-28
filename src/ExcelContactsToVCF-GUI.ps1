param(
    [switch]$TestConvert,
    [switch]$TestTemplate,
    [string]$InputFile = "",
    [string]$OutputFile = "",
    [string]$TemplateFile = "",
    [string]$ForceLanguage = ""
)

$ErrorActionPreference = "Stop"

function T {
    param([int[]]$CodePoints)
    return (($CodePoints | ForEach-Object { [char]$_ }) -join "")
}

function Get-InitialLanguage {
    if ($ForceLanguage -eq "zh-CN" -or $ForceLanguage -eq "en-US") {
        return $ForceLanguage
    }

    $uiLanguage = [System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName
    if ($uiLanguage -eq "zh") {
        return "zh-CN"
    }

    return "en-US"
}

$script:CurrentLanguage = Get-InitialLanguage

function L {
    param([string]$Key)

    $en = ($script:CurrentLanguage -eq "en-US")
    switch ($Key) {
        "app_title" { if ($en) { return "Excel Contacts to iPhone VCF" } else { return T @(0x0045,0x0078,0x0063,0x0065,0x006C,0x0020,0x901A,0x8BAF,0x5F55,0x8F6C,0x0020,0x0069,0x0050,0x0068,0x006F,0x006E,0x0065,0x0020,0x0056,0x0043,0x0046) } }
        "language_label" { if ($en) { return "Language" } else { return T @(0x8BED,0x8A00) } }
        "privacy" { if ($en) { return "Runs locally only. Does not upload contacts or show names, phone numbers, or company details." } else { return T @(0x672C,0x5DE5,0x5177,0x53EA,0x5728,0x672C,0x673A,0x8FD0,0x884C,0xFF0C,0x4E0D,0x4E0A,0x4F20,0x901A,0x8BAF,0x5F55,0xFF0C,0x4E0D,0x663E,0x793A,0x59D3,0x540D,0x3001,0x7535,0x8BDD,0x6216,0x516C,0x53F8,0x660E,0x7EC6,0x3002) } }
        "input_label" { if ($en) { return "Excel file" } else { return T @(0x0045,0x0078,0x0063,0x0065,0x006C,0x0020,0x6587,0x4EF6) } }
        "browse_button" { if ($en) { return "Choose Excel" } else { return T @(0x9009,0x62E9,0x0020,0x0045,0x0078,0x0063,0x0065,0x006C,0x0020,0x6587,0x4EF6) } }
        "output_label" { if ($en) { return "Output VCF file" } else { return T @(0x8F93,0x51FA,0x0020,0x0056,0x0043,0x0046,0x0020,0x6587,0x4EF6) } }
        "save_button" { if ($en) { return "Save as" } else { return T @(0x9009,0x62E9,0x4FDD,0x5B58,0x4F4D,0x7F6E) } }
        "convert_button" { if ($en) { return "Convert" } else { return T @(0x5F00,0x59CB,0x8F6C,0x6362) } }
        "open_folder_button" { if ($en) { return "Open folder" } else { return T @(0x6253,0x5F00,0x6240,0x5728,0x6587,0x4EF6,0x5939) } }
        "template_button" { if ($en) { return "Download template" } else { return T @(0x4E0B,0x8F7D,0x6A21,0x677F,0x8868) } }
        "initial_status" { if ($en) { return "Drag in or choose a .xlsx / .xls file." } else { return T @(0x53EF,0x4EE5,0x62D6,0x5165,0x6216,0x9009,0x62E9,0x0020,0x002E,0x0078,0x006C,0x0073,0x0078,0x0020,0x002F,0x0020,0x002E,0x0078,0x006C,0x0073,0x0020,0x6587,0x4EF6,0x3002) } }
        "selected_status" { if ($en) { return "File selected. Click Convert to continue." } else { return T @(0x5DF2,0x9009,0x62E9,0x6587,0x4EF6,0xFF0C,0x70B9,0x51FB,0x201C,0x5F00,0x59CB,0x8F6C,0x6362,0x201D,0x5373,0x53EF,0x3002) } }
        "browse_title" { if ($en) { return "Choose an Excel contacts file" } else { return T @(0x9009,0x62E9,0x0020,0x0045,0x0078,0x0063,0x0065,0x006C,0x0020,0x901A,0x8BAF,0x5F55,0x6587,0x4EF6) } }
        "save_title" { if ($en) { return "Choose VCF save location" } else { return T @(0x9009,0x62E9,0x0020,0x0056,0x0043,0x0046,0x0020,0x4FDD,0x5B58,0x4F4D,0x7F6E) } }
        "template_title" { if ($en) { return "Save contacts template" } else { return T @(0x4FDD,0x5B58,0x901A,0x8BAF,0x5F55,0x6A21,0x677F,0x8868) } }
        "template_filename" { if ($en) { return "contacts-template.xlsx" } else { return (T @(0x901A,0x8BAF,0x5F55,0x5BFC,0x5165,0x6A21,0x677F)) + ".xlsx" } }
        "template_done_status" { if ($en) { return "Template created: " } else { return T @(0x6A21,0x677F,0x8868,0x5DF2,0x751F,0x6210,0xFF1A) } }
        "template_done_message" { if ($en) { return "Template created. Fill contacts in the first worksheet. Do not rename the headers: Name, Mobile Phone, Company are represented by the Chinese headers in the template." } else { return T @(0x6A21,0x677F,0x8868,0x5DF2,0x751F,0x6210,0x3002,0x8BF7,0x5728,0x7B2C,0x4E00,0x4E2A,0x5DE5,0x4F5C,0x8868,0x586B,0x5199,0x901A,0x8BAF,0x5F55,0x3002) } }
        "template_failed" { if ($en) { return "Template creation failed" } else { return T @(0x6A21,0x677F,0x751F,0x6210,0x5931,0x8D25) } }
        "converting" { if ($en) { return "Converting, please wait..." } else { return T @(0x6B63,0x5728,0x8F6C,0x6362,0xFF0C,0x8BF7,0x7A0D,0x5019,0x002E,0x002E,0x002E) } }
        "convert_failed" { if ($en) { return "Conversion failed" } else { return T @(0x8F6C,0x6362,0x5931,0x8D25) } }
        "output_prefix" { if ($en) { return "Output: " } else { return T @(0x8F93,0x51FA,0xFF1A) } }
        "choose_template" { if ($en) { return "Choose where to save the template first." } else { return T @(0x8BF7,0x5148,0x9009,0x62E9,0x6A21,0x677F,0x4FDD,0x5B58,0x4F4D,0x7F6E,0x3002) } }
        "choose_excel" { if ($en) { return "Choose an Excel file first." } else { return T @(0x8BF7,0x5148,0x9009,0x62E9,0x0020,0x0045,0x0078,0x0063,0x0065,0x006C,0x0020,0x6587,0x4EF6,0x3002) } }
        "file_missing" { if ($en) { return "The file does not exist." } else { return T @(0x6587,0x4EF6,0x4E0D,0x5B58,0x5728,0x3002) } }
        "unsupported_file" { if ($en) { return "Choose a .xlsx or .xls file." } else { return T @(0x8BF7,0x9009,0x62E9,0x0020,0x002E,0x0078,0x006C,0x0073,0x0078,0x0020,0x6216,0x0020,0x002E,0x0078,0x006C,0x0073,0x0020,0x6587,0x4EF6,0x3002) } }
        "no_rows" { if ($en) { return "The workbook has no contact rows." } else { return T @(0x8868,0x683C,0x6CA1,0x6709,0x53EF,0x8F6C,0x6362,0x7684,0x8054,0x7CFB,0x4EBA,0x884C,0x3002) } }
        "no_header" { if ($en) { return "Cannot find header row 1." } else { return T @(0x627E,0x4E0D,0x5230,0x7B2C,0x4E00,0x884C,0x8868,0x5934,0x3002) } }
        "missing_headers_prefix" { if ($en) { return "Missing required header(s): " } else { return T @(0x7F3A,0x5C11,0x5FC5,0x9700,0x8868,0x5934,0xFF1A) } }
        "missing_headers_suffix" { if ($en) { return ". Row 1 must contain the template headers: Name, Mobile Phone, Company (Chinese headers: xing ming, yi dong dian hua, gong si)." } else { return T @(0x3002,0x8BF7,0x786E,0x8BA4,0x7B2C,0x4E00,0x884C,0x5305,0x542B,0xFF1A,0x59D3,0x540D,0x3001,0x79FB,0x52A8,0x7535,0x8BDD,0x3001,0x516C,0x53F8,0x3002) } }
        "xlsx_no_sheet" { if ($en) { return "The .xlsx file does not contain a worksheet." } else { return T @(0x8BE5,0x0020,0x002E,0x0078,0x006C,0x0073,0x0078,0x0020,0x6587,0x4EF6,0x4E2D,0x6CA1,0x6709,0x5DE5,0x4F5C,0x8868,0x3002) } }
        "xlsx_cannot_locate" { if ($en) { return "Cannot locate the first worksheet." } else { return T @(0x65E0,0x6CD5,0x5B9A,0x4F4D,0x7B2C,0x4E00,0x4E2A,0x5DE5,0x4F5C,0x8868,0x3002) } }
        "xlsx_cannot_read" { if ($en) { return "Cannot read the first worksheet." } else { return T @(0x65E0,0x6CD5,0x8BFB,0x53D6,0x7B2C,0x4E00,0x4E2A,0x5DE5,0x4F5C,0x8868,0x3002) } }
        "xls_failed" { if ($en) { return "Failed to read the .xls file. Make sure Microsoft Excel is installed, or save the file as .xlsx and try again." } else { return T @(0x8BFB,0x53D6,0x0020,0x002E,0x0078,0x006C,0x0073,0x0020,0x5931,0x8D25,0x3002,0x8BF7,0x786E,0x8BA4,0x672C,0x673A,0x5DF2,0x5B89,0x88C5,0x0020,0x0045,0x0078,0x0063,0x0065,0x006C,0x002C,0x0020,0x6216,0x628A,0x6587,0x4EF6,0x53E6,0x5B58,0x4E3A,0x0020,0x002E,0x0078,0x006C,0x0073,0x0078,0x0020,0x540E,0x518D,0x8BD5,0x3002) } }
        default { return $Key }
    }
}

function Format-SuccessMessage {
    param([int]$ReadCount, [int]$ConvertedCount)

    if ($script:CurrentLanguage -eq "en-US") {
        return "Read $ReadCount contact(s), converted $ConvertedCount successfully."
    }

    return (T @(0x8BFB,0x53D6,0x5230)) + " " + $ReadCount + " " + (T @(0x6761,0x8054,0x7CFB,0x4EBA,0xFF0C,0x8F6C,0x6362,0x6210,0x529F)) + " " + $ConvertedCount + " " + (T @(0x6761,0x3002))
}

function Escape-VCardText {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) { return "" }

    $text = ([string]$Value).Trim()
    $text = $text.Replace("\", "\\")
    $text = $text.Replace("`r`n", "\n").Replace("`n", "\n").Replace("`r", "\n")
    $text = $text.Replace(";", "\;")
    $text = $text.Replace(",", "\,")
    return $text
}

function Normalize-PhoneText {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) { return "" }

    $text = ([string]$Value).Trim()
    if ($text -eq "") { return "" }

    $numericText = $text
    if ($numericText -match "^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$") {
        $styles = [System.Globalization.NumberStyles]::Float
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        $doubleValue = 0.0
        if ([double]::TryParse($numericText, $styles, $culture, [ref]$doubleValue)) {
            $converted = $doubleValue.ToString("0.################", $culture)
            $converted = $converted -replace "\.0+$", ""
            return $converted
        }
    }

    return $text
}

function Escape-XmlText {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$Value)
}

function Convert-ColumnLettersToNumber {
    param([string]$Letters)

    $number = 0
    foreach ($char in $Letters.ToUpperInvariant().ToCharArray()) {
        $number = ($number * 26) + ([int][char]$char - [int][char]'A' + 1)
    }
    return $number
}

function Get-ZipEntryText {
    param($Zip, [string]$EntryName)

    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) { return $null }

    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
        try {
            return $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

function Get-SharedStrings {
    param($Zip)

    $xmlText = Get-ZipEntryText $Zip "xl/sharedStrings.xml"
    if ($null -eq $xmlText) { return @() }

    [xml]$xml = $xmlText
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

    $values = New-Object System.Collections.Generic.List[string]
    foreach ($si in $xml.SelectNodes("//x:si", $ns)) {
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($textNode in $si.SelectNodes(".//x:t", $ns)) {
            $parts.Add($textNode.InnerText)
        }
        $values.Add(($parts.ToArray() -join ""))
    }

    return $values.ToArray()
}

function Get-FirstSheetEntryName {
    param($Zip)

    [xml]$workbookXml = Get-ZipEntryText $Zip "xl/workbook.xml"
    [xml]$relsXml = Get-ZipEntryText $Zip "xl/_rels/workbook.xml.rels"

    $workbookNs = New-Object System.Xml.XmlNamespaceManager($workbookXml.NameTable)
    $workbookNs.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $workbookNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

    $relsNs = New-Object System.Xml.XmlNamespaceManager($relsXml.NameTable)
    $relsNs.AddNamespace("pr", "http://schemas.openxmlformats.org/package/2006/relationships")

    $sheetNode = $workbookXml.SelectSingleNode("//x:sheets/x:sheet[1]", $workbookNs)
    if ($null -eq $sheetNode) {
        throw (L "xlsx_no_sheet")
    }

    $relationshipId = $sheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $relationshipNode = $relsXml.SelectSingleNode("//pr:Relationship[@Id='$relationshipId']", $relsNs)
    if ($null -eq $relationshipNode) {
        throw (L "xlsx_cannot_locate")
    }

    $target = $relationshipNode.Target
    if ($target.StartsWith("/")) {
        return $target.TrimStart("/")
    }

    return ("xl/" + $target)
}

function Read-XlsxRows {
    param([string]$Path)

    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $sharedStrings = Get-SharedStrings $zip
        $sheetEntryName = Get-FirstSheetEntryName $zip
        $sheetXmlText = Get-ZipEntryText $zip $sheetEntryName
        if ($null -eq $sheetXmlText) {
            throw (L "xlsx_cannot_read")
        }

        [xml]$sheetXml = $sheetXmlText
        $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
        $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($rowNode in $sheetXml.SelectNodes("//x:sheetData/x:row", $ns)) {
            $rowNumber = [int]$rowNode.r
            $cells = @{}

            foreach ($cellNode in $rowNode.SelectNodes("x:c", $ns)) {
                $ref = [string]$cellNode.r
                if ($ref -notmatch "^([A-Z]+)") { continue }

                $colNumber = Convert-ColumnLettersToNumber $Matches[1]
                $type = [string]$cellNode.t
                $value = ""

                if ($type -eq "inlineStr") {
                    $textParts = New-Object System.Collections.Generic.List[string]
                    foreach ($textNode in $cellNode.SelectNodes(".//x:t", $ns)) {
                        $textParts.Add($textNode.InnerText)
                    }
                    $value = ($textParts.ToArray() -join "")
                }
                else {
                    $valueNode = $cellNode.SelectSingleNode("x:v", $ns)
                    if ($null -ne $valueNode) {
                        $raw = $valueNode.InnerText
                        if ($type -eq "s") {
                            $index = [int]$raw
                            if ($index -ge 0 -and $index -lt $sharedStrings.Count) {
                                $value = $sharedStrings[$index]
                            }
                        }
                        else {
                            $value = $raw
                        }
                    }
                }

                $cells[$colNumber] = ([string]$value).Trim()
            }

            $rows.Add([pscustomobject]@{
                Number = $rowNumber
                Cells = $cells
            })
        }

        return $rows.ToArray()
    }
    finally {
        $zip.Dispose()
    }
}

function Get-ComCellText {
    param($Cell)

    if ($null -eq $Cell) { return "" }

    $displayText = [string]$Cell.Text
    $value = $Cell.Value2

    if ($null -eq $value) { return "" }

    $displayText = $displayText.Trim()
    if ($displayText -ne "" -and $displayText -notmatch "^#+$") {
        return $displayText
    }

    if ($value -is [double] -or $value -is [single] -or $value -is [decimal] -or $value -is [int] -or $value -is [long]) {
        return ([double]$value).ToString("0.################", [System.Globalization.CultureInfo]::InvariantCulture)
    }

    return ([string]$value).Trim()
}

function Release-ComObject {
    param($Object)

    if ($null -ne $Object -and [System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object)
    }
}

function Read-XlsRowsWithExcel {
    param([string]$Path)

    $excel = $null
    $workbook = $null
    $worksheet = $null
    $usedRange = $null

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $workbook = $excel.Workbooks.Open($Path, 0, $true)
        $worksheet = $workbook.Worksheets.Item(1)
        $usedRange = $worksheet.UsedRange

        $rowCount = [int]$usedRange.Rows.Count
        $colCount = [int]$usedRange.Columns.Count
        $rows = New-Object System.Collections.Generic.List[object]

        for ($row = 1; $row -le $rowCount; $row++) {
            $cells = @{}
            for ($col = 1; $col -le $colCount; $col++) {
                $cells[$col] = Get-ComCellText $worksheet.Cells.Item($row, $col)
            }
            $rows.Add([pscustomobject]@{
                Number = $row
                Cells = $cells
            })
        }

        return $rows.ToArray()
    }
    catch {
        throw (L "xls_failed")
    }
    finally {
        if ($null -ne $workbook) { $workbook.Close($false) }
        if ($null -ne $excel) { $excel.Quit() }

        Release-ComObject $usedRange
        Release-ComObject $worksheet
        Release-ComObject $workbook
        Release-ComObject $excel

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

function Add-ZipTextEntry {
    param(
        $Archive,
        [string]$EntryName,
        [string]$Content
    )

    $entry = $Archive.CreateEntry($EntryName)
    $stream = $entry.Open()
    try {
        $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
        try {
            $writer.Write($Content)
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

function New-InlineStringCell {
    param(
        [string]$CellRef,
        [string]$Value,
        [int]$Style = 0
    )

    $styleAttr = ""
    if ($Style -gt 0) {
        $styleAttr = " s=`"$Style`""
    }

    return "<c r=`"$CellRef`" t=`"inlineStr`"$styleAttr><is><t>" + (Escape-XmlText $Value) + "</t></is></c>"
}

function New-TemplateSheetXml {
    param(
        [switch]$IncludeExamples
    )

    $headerName = T @(0x59D3, 0x540D)
    $headerMobile = T @(0x79FB, 0x52A8, 0x7535, 0x8BDD)
    $headerCompany = T @(0x516C, 0x53F8)
    $sampleName1 = T @(0x5F20, 0x4E09)
    $sampleCompany1 = T @(0x793A, 0x4F8B, 0x79D1, 0x6280, 0x6709, 0x9650, 0x516C, 0x53F8)
    $sampleName2 = T @(0x674E, 0x56DB)
    $sampleCompany2 = T @(0x793A, 0x4F8B, 0x8D38, 0x6613, 0x516C, 0x53F8)

    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add("<row r=`"1`">" + (New-InlineStringCell "A1" $headerName 1) + (New-InlineStringCell "B1" $headerMobile 1) + (New-InlineStringCell "C1" $headerCompany 1) + "</row>")

    if ($IncludeExamples) {
        $rows.Add("<row r=`"2`">" + (New-InlineStringCell "A2" $sampleName1 0) + (New-InlineStringCell "B2" "13800138000" 2) + (New-InlineStringCell "C2" $sampleCompany1 0) + "</row>")
        $rows.Add("<row r=`"3`">" + (New-InlineStringCell "A3" $sampleName2 0) + (New-InlineStringCell "B3" "+86 139-0013-9000" 2) + (New-InlineStringCell "C3" $sampleCompany2 0) + "</row>")
    }

    return @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="A2" sqref="A2"/>
    </sheetView>
  </sheetViews>
  <cols>
    <col min="1" max="1" width="18" customWidth="1"/>
    <col min="2" max="2" width="24" style="2" customWidth="1"/>
    <col min="3" max="3" width="28" customWidth="1"/>
  </cols>
  <sheetData>
    $($rows.ToArray() -join "`n    ")
  </sheetData>
</worksheet>
"@
}

function Create-TemplateXlsx {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        throw (L "choose_template")
    }

    $outputDir = [System.IO.Path]::GetDirectoryName($Path)
    if (-not [string]::IsNullOrWhiteSpace($outputDir)) {
        [System.IO.Directory]::CreateDirectory($outputDir) | Out-Null
    }

    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        Remove-Item -LiteralPath $Path -Force
    }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $archive = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        Add-ZipTextEntry $archive "[Content_Types].xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"@

        Add-ZipTextEntry $archive "_rels/.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@

        $sheetContacts = T @(0x901A,0x8BAF,0x5F55)
        $sheetExample = T @(0x793A,0x4F8B)
        Add-ZipTextEntry $archive "xl/workbook.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="$sheetContacts" sheetId="1" r:id="rId1"/>
    <sheet name="$sheetExample" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>
"@

        Add-ZipTextEntry $archive "xl/_rels/workbook.xml.rels" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"@

        Add-ZipTextEntry $archive "xl/styles.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Microsoft YaHei UI"/></font>
    <font><b/><sz val="11"/><name val="Microsoft YaHei UI"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"@

        Add-ZipTextEntry $archive "xl/worksheets/sheet1.xml" (New-TemplateSheetXml)
        Add-ZipTextEntry $archive "xl/worksheets/sheet2.xml" (New-TemplateSheetXml -IncludeExamples)

        $now = [DateTime]::UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", [System.Globalization.CultureInfo]::InvariantCulture)
        Add-ZipTextEntry $archive "docProps/core.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>ExcelContactsToVCF</dc:creator>
  <cp:lastModifiedBy>ExcelContactsToVCF</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$now</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$now</dcterms:modified>
</cp:coreProperties>
"@

        Add-ZipTextEntry $archive "docProps/app.xml" @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>ExcelContactsToVCF</Application>
</Properties>
"@
    }
    finally {
        $archive.Dispose()
    }
}

function Convert-ExcelContactsToVcf {
    param(
        [string]$ExcelPath,
        [string]$VcfPath
    )

    $headerName = T @(0x59D3, 0x540D)
    $headerMobile = T @(0x79FB, 0x52A8, 0x7535, 0x8BDD)
    $headerCompany = T @(0x516C, 0x53F8)

    if ([string]::IsNullOrWhiteSpace($ExcelPath)) {
        throw (L "choose_excel")
    }

    if (-not (Test-Path -LiteralPath $ExcelPath -PathType Leaf)) {
        throw (L "file_missing")
    }

    $extension = [System.IO.Path]::GetExtension($ExcelPath).ToLowerInvariant()
    if ($extension -ne ".xlsx" -and $extension -ne ".xls") {
        throw (L "unsupported_file")
    }

    if ([string]::IsNullOrWhiteSpace($VcfPath)) {
        $VcfPath = Join-Path ([System.IO.Path]::GetDirectoryName($ExcelPath)) "contacts.vcf"
    }

    if ($extension -eq ".xlsx") {
        $rows = Read-XlsxRows $ExcelPath
    }
    else {
        $rows = Read-XlsRowsWithExcel $ExcelPath
    }

    if ($rows.Count -lt 2) {
        throw (L "no_rows")
    }

    $headerRow = $rows | Where-Object { $_.Number -eq 1 } | Select-Object -First 1
    if ($null -eq $headerRow) {
        throw (L "no_header")
    }

    $columns = @{}
    foreach ($key in $headerRow.Cells.Keys) {
        $header = ([string]$headerRow.Cells[$key]).Trim()
        if ($header -ne "" -and -not $columns.ContainsKey($header)) {
            $columns[$header] = [int]$key
        }
    }

    $missingHeaders = @()
    foreach ($header in @($headerName, $headerMobile, $headerCompany)) {
        if (-not $columns.ContainsKey($header)) {
            $missingHeaders += $header
        }
    }

    if ($missingHeaders.Count -gt 0) {
        $message = (L "missing_headers_prefix") + ($missingHeaders -join (T @(0x3001))) + (L "missing_headers_suffix")
        throw $message
    }

    $nameCol = [int]$columns[$headerName]
    $phoneCol = [int]$columns[$headerMobile]
    $companyCol = [int]$columns[$headerCompany]
    $cards = New-Object System.Collections.Generic.List[string]
    $readCount = 0

    foreach ($row in ($rows | Where-Object { $_.Number -gt 1 } | Sort-Object Number)) {
        $nameRaw = ""
        $phoneRaw = ""
        $companyRaw = ""

        if ($row.Cells.ContainsKey($nameCol)) { $nameRaw = ([string]$row.Cells[$nameCol]).Trim() }
        if ($row.Cells.ContainsKey($phoneCol)) { $phoneRaw = Normalize-PhoneText $row.Cells[$phoneCol] }
        if ($row.Cells.ContainsKey($companyCol)) { $companyRaw = ([string]$row.Cells[$companyCol]).Trim() }

        if ($nameRaw -eq "" -and $phoneRaw -eq "") {
            continue
        }

        $readCount++

        $displayNameRaw = $nameRaw
        if ($displayNameRaw -eq "") {
            $displayNameRaw = $phoneRaw
        }

        $displayName = Escape-VCardText $displayNameRaw
        $phone = Escape-VCardText $phoneRaw
        $company = Escape-VCardText $companyRaw

        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("BEGIN:VCARD")
        $lines.Add("VERSION:3.0")
        $lines.Add("FN;CHARSET=UTF-8:$displayName")
        $lines.Add("N;CHARSET=UTF-8:;$displayName;;;")

        if ($company -ne "") {
            $lines.Add("ORG;CHARSET=UTF-8:$company")
        }

        if ($phone -ne "") {
            $lines.Add("TEL;TYPE=CELL:$phone")
        }

        $lines.Add("END:VCARD")
        $cards.Add(($lines -join "`r`n"))
    }

    $outputDir = [System.IO.Path]::GetDirectoryName($VcfPath)
    if (-not [string]::IsNullOrWhiteSpace($outputDir)) {
        [System.IO.Directory]::CreateDirectory($outputDir) | Out-Null
    }

    $utf8WithBom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($VcfPath, (($cards.ToArray()) -join "`r`n"), $utf8WithBom)

    return [pscustomobject]@{
        ReadCount = $readCount
        ConvertedCount = $cards.Count
        Count = $cards.Count
        OutputFile = $VcfPath
    }
}

if ($TestConvert) {
    $result = Convert-ExcelContactsToVcf -ExcelPath $InputFile -VcfPath $OutputFile
    Write-Host ("Count=" + $result.Count)
    Write-Host ("ReadCount=" + $result.ReadCount)
    Write-Host ("ConvertedCount=" + $result.ConvertedCount)
    Write-Host ("SuccessMessage=" + (Format-SuccessMessage $result.ReadCount $result.ConvertedCount))
    Write-Host ("Output=" + $result.OutputFile)
    exit 0
}

if ($TestTemplate) {
    Create-TemplateXlsx -Path $TemplateFile
    Write-Host ("Template=" + $TemplateFile)
    exit 0
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$form = New-Object System.Windows.Forms.Form
$form.Text = L "app_title"
$form.StartPosition = "CenterScreen"
$form.Size = New-Object System.Drawing.Size(680, 360)
$form.MinimumSize = New-Object System.Drawing.Size(680, 360)
$form.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 9)
$form.AllowDrop = $true

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = L "app_title"
$titleLabel.AutoSize = $true
$titleLabel.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 16, [System.Drawing.FontStyle]::Bold)
$titleLabel.Location = New-Object System.Drawing.Point(24, 20)
$form.Controls.Add($titleLabel)

$languageLabel = New-Object System.Windows.Forms.Label
$languageLabel.Text = L "language_label"
$languageLabel.AutoSize = $true
$languageLabel.Location = New-Object System.Drawing.Point(462, 26)
$form.Controls.Add($languageLabel)

$languageBox = New-Object System.Windows.Forms.ComboBox
$languageBox.DropDownStyle = "DropDownList"
$languageBox.Location = New-Object System.Drawing.Point(532, 22)
$languageBox.Size = New-Object System.Drawing.Size(118, 26)
[void]$languageBox.Items.Add((T @(0x4E2D,0x6587)))
[void]$languageBox.Items.Add("English")
if ($script:CurrentLanguage -eq "zh-CN") {
    $languageBox.SelectedIndex = 0
}
else {
    $languageBox.SelectedIndex = 1
}
$form.Controls.Add($languageBox)

$privacyLabel = New-Object System.Windows.Forms.Label
$privacyLabel.Text = L "privacy"
$privacyLabel.AutoSize = $true
$privacyLabel.Location = New-Object System.Drawing.Point(28, 58)
$form.Controls.Add($privacyLabel)

$inputLabel = New-Object System.Windows.Forms.Label
$inputLabel.Text = L "input_label"
$inputLabel.AutoSize = $true
$inputLabel.Location = New-Object System.Drawing.Point(28, 100)
$form.Controls.Add($inputLabel)

$inputBox = New-Object System.Windows.Forms.TextBox
$inputBox.Location = New-Object System.Drawing.Point(28, 124)
$inputBox.Size = New-Object System.Drawing.Size(500, 26)
$inputBox.AllowDrop = $true
$form.Controls.Add($inputBox)

$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = L "browse_button"
$browseButton.Location = New-Object System.Drawing.Point(540, 122)
$browseButton.Size = New-Object System.Drawing.Size(110, 30)
$form.Controls.Add($browseButton)

$outputLabel = New-Object System.Windows.Forms.Label
$outputLabel.Text = L "output_label"
$outputLabel.AutoSize = $true
$outputLabel.Location = New-Object System.Drawing.Point(28, 166)
$form.Controls.Add($outputLabel)

$outputBox = New-Object System.Windows.Forms.TextBox
$outputBox.Location = New-Object System.Drawing.Point(28, 190)
$outputBox.Size = New-Object System.Drawing.Size(500, 26)
$form.Controls.Add($outputBox)

$saveButton = New-Object System.Windows.Forms.Button
$saveButton.Text = L "save_button"
$saveButton.Location = New-Object System.Drawing.Point(540, 188)
$saveButton.Size = New-Object System.Drawing.Size(110, 30)
$form.Controls.Add($saveButton)

$convertButton = New-Object System.Windows.Forms.Button
$convertButton.Text = L "convert_button"
$convertButton.Location = New-Object System.Drawing.Point(28, 238)
$convertButton.Size = New-Object System.Drawing.Size(130, 36)
$convertButton.BackColor = [System.Drawing.Color]::FromArgb(42, 117, 214)
$convertButton.ForeColor = [System.Drawing.Color]::White
$convertButton.FlatStyle = "Flat"
$form.Controls.Add($convertButton)

$openFolderButton = New-Object System.Windows.Forms.Button
$openFolderButton.Text = L "open_folder_button"
$openFolderButton.Location = New-Object System.Drawing.Point(172, 238)
$openFolderButton.Size = New-Object System.Drawing.Size(130, 36)
$openFolderButton.Enabled = $false
$form.Controls.Add($openFolderButton)

$templateButton = New-Object System.Windows.Forms.Button
$templateButton.Text = L "template_button"
$templateButton.Location = New-Object System.Drawing.Point(316, 238)
$templateButton.Size = New-Object System.Drawing.Size(130, 36)
$form.Controls.Add($templateButton)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = L "initial_status"
$statusLabel.Location = New-Object System.Drawing.Point(28, 286)
$statusLabel.Size = New-Object System.Drawing.Size(620, 40)
$form.Controls.Add($statusLabel)

$lastOutputFile = ""
$script:StatusState = "initial"

function Apply-Language {
    $form.Text = L "app_title"
    $titleLabel.Text = L "app_title"
    $languageLabel.Text = L "language_label"
    $privacyLabel.Text = L "privacy"
    $inputLabel.Text = L "input_label"
    $browseButton.Text = L "browse_button"
    $outputLabel.Text = L "output_label"
    $saveButton.Text = L "save_button"
    $convertButton.Text = L "convert_button"
    $openFolderButton.Text = L "open_folder_button"
    $templateButton.Text = L "template_button"

    if ($script:StatusState -eq "initial") {
        $statusLabel.Text = L "initial_status"
    }
    elseif ($script:StatusState -eq "selected") {
        $statusLabel.Text = L "selected_status"
    }
}

$languageBox.Add_SelectedIndexChanged({
    if ($languageBox.SelectedIndex -eq 0) {
        $script:CurrentLanguage = "zh-CN"
    }
    else {
        $script:CurrentLanguage = "en-US"
    }

    Apply-Language
})

function Set-DefaultOutputPath {
    param([string]$Path)

    if (-not [string]::IsNullOrWhiteSpace($Path)) {
        $dir = [System.IO.Path]::GetDirectoryName($Path)
        if (-not [string]::IsNullOrWhiteSpace($dir)) {
            $outputBox.Text = Join-Path $dir "contacts.vcf"
        }
    }
}

$setFile = {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    $inputBox.Text = $Path
    Set-DefaultOutputPath $Path
    $script:StatusState = "selected"
    $statusLabel.Text = L "selected_status"
}

$browseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = L "browse_title"
    $dialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls"
    $dialog.Multiselect = $false
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        & $setFile $dialog.FileName
    }
})

$saveButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Title = L "save_title"
    $dialog.Filter = "vCard Files (*.vcf)|*.vcf"
    $dialog.FileName = "contacts.vcf"
    if (-not [string]::IsNullOrWhiteSpace($outputBox.Text)) {
        $dialog.InitialDirectory = [System.IO.Path]::GetDirectoryName($outputBox.Text)
        $dialog.FileName = [System.IO.Path]::GetFileName($outputBox.Text)
    }
    elseif (-not [string]::IsNullOrWhiteSpace($inputBox.Text)) {
        $dialog.InitialDirectory = [System.IO.Path]::GetDirectoryName($inputBox.Text)
    }
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $outputBox.Text = $dialog.FileName
    }
})

$templateButton.Add_Click({
    try {
        $dialog = New-Object System.Windows.Forms.SaveFileDialog
        $dialog.Title = L "template_title"
        $dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
        $dialog.FileName = L "template_filename"
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            Create-TemplateXlsx -Path $dialog.FileName
            $script:StatusState = "template_done"
            $statusLabel.Text = (L "template_done_status") + $dialog.FileName
            [System.Windows.Forms.MessageBox]::Show((L "template_done_message"), (L "app_title"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
    }
    catch {
        $script:StatusState = "template_failed"
        $statusLabel.Text = (L "template_failed") + ": " + $_.Exception.Message
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, (L "template_failed"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
})

$dragEnter = {
    if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
    }
}

$dragDrop = {
    $files = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    if ($files -and $files.Count -gt 0) {
        & $setFile $files[0]
    }
}

$form.Add_DragEnter($dragEnter)
$form.Add_DragDrop($dragDrop)
$inputBox.Add_DragEnter($dragEnter)
$inputBox.Add_DragDrop($dragDrop)

$convertButton.Add_Click({
    try {
        $convertButton.Enabled = $false
        $openFolderButton.Enabled = $false
        $script:StatusState = "converting"
        $statusLabel.Text = L "converting"
        [System.Windows.Forms.Application]::DoEvents()

        $result = Convert-ExcelContactsToVcf -ExcelPath $inputBox.Text -VcfPath $outputBox.Text
        $lastOutputFile = $result.OutputFile
        $openFolderButton.Enabled = $true
        $script:StatusState = "converted"
        $successMessage = Format-SuccessMessage $result.ReadCount $result.ConvertedCount
        $statusLabel.Text = $successMessage + " " + (L "output_prefix") + $result.OutputFile
        [System.Windows.Forms.MessageBox]::Show($successMessage, (L "app_title"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
    catch {
        $script:StatusState = "convert_failed"
        $statusLabel.Text = (L "convert_failed") + ": " + $_.Exception.Message
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, (L "convert_failed"), [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally {
        $convertButton.Enabled = $true
    }
})

$openFolderButton.Add_Click({
    if (-not [string]::IsNullOrWhiteSpace($lastOutputFile) -and (Test-Path -LiteralPath $lastOutputFile -PathType Leaf)) {
        Start-Process explorer.exe -ArgumentList ("/select,`"$lastOutputFile`"")
    }
})

[void]$form.ShowDialog()
