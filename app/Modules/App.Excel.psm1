Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-ExcelColumnName {
    param(
        [Parameter(Mandatory)]
        [int]$ColumnIndex
    )

    $name = ''
    $index = $ColumnIndex
    while ($index -gt 0) {
        $index--
        $name = [char](65 + ($index % 26)) + $name
        $index = [math]::Floor($index / 26)
    }
    return $name
}

function Get-WorkbookNamespaceManager {
    param(
        [Parameter(Mandatory)]
        [xml]$Xml
    )

    $ns = New-Object System.Xml.XmlNamespaceManager($Xml.NameTable)
    $ns.AddNamespace('d', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    return $ns
}

function Set-CellNumberValue {
    param(
        [Parameter(Mandatory)]
        [xml]$WorksheetXml,
        [Parameter(Mandatory)]
        [string]$CellReference,
        [Parameter(Mandatory)]
        [double]$Value
    )

    $cell = $null
    foreach ($node in $WorksheetXml.GetElementsByTagName('c')) {
        if ($node.GetAttribute('r') -eq $CellReference) {
            $cell = $node
            break
        }
    }
    if (-not $cell) {
        $rowNumber = [int]([regex]::Match($CellReference, '\d+').Value)
        $rowNode = $null
        foreach ($candidate in $WorksheetXml.GetElementsByTagName('row')) {
            if ($candidate.GetAttribute('r') -eq [string]$rowNumber) {
                $rowNode = $candidate
                break
            }
        }
        if (-not $rowNode) {
            throw "Missing row for cell $CellReference"
        }
        $cell = $WorksheetXml.CreateElement('c', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $cell.SetAttribute('r', $CellReference)
        $rowNode.AppendChild($cell) | Out-Null
    }

    if ($cell.Attributes['t']) {
        $cell.Attributes.RemoveNamedItem('t') | Out-Null
    }

    $valueNode = $null
    foreach ($child in $cell.ChildNodes) {
        if ($child.LocalName -eq 'v') {
            $valueNode = $child
            break
        }
    }
    if (-not $valueNode) {
        $valueNode = $WorksheetXml.CreateElement('v', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $cell.AppendChild($valueNode) | Out-Null
    }

    $text = [string]([math]::Round($Value, 2))
    $valueNode.InnerText = $text.TrimEnd('0').TrimEnd('.')
}

function Set-SharedStringValue {
    param(
        [Parameter(Mandatory)]
        [xml]$SharedStringsXml,
        [Parameter(Mandatory)]
        [int]$Index,
        [Parameter(Mandatory)]
        [string]$Value
    )

    $nodes = @($SharedStringsXml.GetElementsByTagName('si'))
    if ($Index -ge $nodes.Count) {
        throw "Shared string index out of range: $Index"
    }

    $textNodes = @()
    foreach ($node in $nodes[$Index].ChildNodes) {
        if ($node.LocalName -eq 't') {
            $textNodes += $node
        } elseif ($node.LocalName -eq 'r') {
            foreach ($runChild in $node.ChildNodes) {
                if ($runChild.LocalName -eq 't') {
                    $textNodes += $runChild
                }
            }
        }
    }
    if (-not $textNodes) {
        throw "Missing text nodes in shared string index $Index"
    }

    $textNodes[0].InnerText = $Value
    for ($i = 1; $i -lt $textNodes.Count; $i++) {
        $textNodes[$i].InnerText = ''
    }
}

function Save-XmlUtf8 {
    param(
        [Parameter(Mandatory)]
        [xml]$Xml,
        [Parameter(Mandatory)]
        [string]$Path
    )

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $false
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    $Xml.Save($writer)
    $writer.Dispose()
}

function Export-MonthWorkbook {
    param(
        [Parameter(Mandatory)]
        [string]$TemplatePath,
        [Parameter(Mandatory)]
        [string]$OutputPath,
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$Readings,
        [Parameter(Mandatory)]
        [string]$Month,
        [Parameter(Mandatory)]
        [hashtable]$Statistics,
        [Parameter(Mandatory)]
        [string]$TempPath
    )

    $workFolder = Join-Path $TempPath ("xlsx_{0}" -f [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $workFolder | Out-Null
    [System.IO.Compression.ZipFile]::ExtractToDirectory($TemplatePath, $workFolder)

    $sharedStringsPath = Join-Path $workFolder 'xl\sharedStrings.xml'
    $sheet1Path = Join-Path $workFolder 'xl\worksheets\sheet1.xml'
    $sheet2Path = Join-Path $workFolder 'xl\worksheets\sheet2.xml'
    $sheet3Path = Join-Path $workFolder 'xl\worksheets\sheet3.xml'
    $sheet4Path = Join-Path $workFolder 'xl\worksheets\sheet4.xml'

    [xml]$sharedStrings = Get-Content -Path $sharedStringsPath -Raw -Encoding UTF8
    [xml]$sheet1 = Get-Content -Path $sheet1Path -Raw -Encoding UTF8
    [xml]$sheet2 = Get-Content -Path $sheet2Path -Raw -Encoding UTF8
    [xml]$sheet3 = Get-Content -Path $sheet3Path -Raw -Encoding UTF8
    [xml]$sheet4 = Get-Content -Path $sheet4Path -Raw -Encoding UTF8

    $date = [datetime]::ParseExact("$Month-01", 'yyyy-MM-dd', $null)
    Set-SharedStringValue -SharedStringsXml $sharedStrings -Index 49 -Value ("{0}年{1}月份电费汇总表" -f $date.Year, $date.ToString('MM'))
    Set-SharedStringValue -SharedStringsXml $sharedStrings -Index 53 -Value ("{0}年{1}月份用电量汇总表" -f $date.Year, $date.ToString('MM'))

    $readingIndex = @{}
    foreach ($reading in $Readings) {
        $readingIndex['{0}|{1}' -f $reading.month, $reading.meterId] = $reading
    }

    foreach ($meter in $Config.meters) {
        for ($monthNumber = 1; $monthNumber -le 12; $monthNumber++) {
            $monthKey = '{0}-{1}' -f $date.Year, $monthNumber.ToString('00')
            $key = '{0}|{1}' -f $monthKey, $meter.id
            if ($readingIndex.ContainsKey($key)) {
                $cellRef = '{0}{1}' -f (Get-ExcelColumnName -ColumnIndex ($monthNumber + 3)), $meter.sheetRow
                Set-CellNumberValue -WorksheetXml $sheet1 -CellReference $cellRef -Value ([double]$readingIndex[$key].reading)
            }
        }
    }

    $buildingOrder = @($Config.buildingAllocations | Select-Object -ExpandProperty building)
    $buildingRowTopMap = @{}
    for ($i = 0; $i -lt $buildingOrder.Count; $i++) {
        $buildingRowTopMap[$buildingOrder[$i]] = 3 + ($i * 4)
    }
    foreach ($item in $Statistics.HistoricalBuildingUsage | Where-Object { $_.Month -like "$($date.Year)-*" }) {
        if ($buildingRowTopMap.ContainsKey($item.Building)) {
            $monthNumber = [int]$item.Month.Split('-')[1]
            $columnName = Get-ExcelColumnName -ColumnIndex ($monthNumber + 5)
            $cellRef = '{0}{1}' -f $columnName, $buildingRowTopMap[$item.Building]
            Set-CellNumberValue -WorksheetXml $sheet2 -CellReference $cellRef -Value ([double]$item.Usage)
        }
    }

    $divisionOrder = @(
        $Config.buildingAllocations |
            ForEach-Object { $_.rows } |
            Select-Object -ExpandProperty division -Unique
    )
    $columnMap = @{}
    $sheetColumns = @('F', 'G', 'H', 'I')
    for ($i = 0; $i -lt $divisionOrder.Count; $i++) {
        $columnMap[$divisionOrder[$i]] = $sheetColumns[$i]
    }
    $columnMap['合计'] = 'J'

    $rowMap = @{}
    for ($i = 0; $i -lt $buildingOrder.Count; $i++) {
        $rowMap[$buildingOrder[$i]] = 5 + $i
    }
    $rowMap['合计'] = 9

    foreach ($row in $Statistics.FeeMatrix) {
        $targetRow = $rowMap[$row.Building]
        foreach ($key in $columnMap.Keys) {
            Set-CellNumberValue -WorksheetXml $sheet3 -CellReference ("{0}{1}" -f $columnMap[$key], $targetRow) -Value ([double]$row.$key)
        }
    }
    foreach ($row in $Statistics.UsageMatrix) {
        $targetRow = $rowMap[$row.Building]
        foreach ($key in $columnMap.Keys) {
            Set-CellNumberValue -WorksheetXml $sheet4 -CellReference ("{0}{1}" -f $columnMap[$key], $targetRow) -Value ([double]$row.$key)
        }
    }

    Save-XmlUtf8 -Xml $sharedStrings -Path $sharedStringsPath
    Save-XmlUtf8 -Xml $sheet1 -Path $sheet1Path
    Save-XmlUtf8 -Xml $sheet2 -Path $sheet2Path
    Save-XmlUtf8 -Xml $sheet3 -Path $sheet3Path
    Save-XmlUtf8 -Xml $sheet4 -Path $sheet4Path

    if (Test-Path $OutputPath) {
        Remove-Item -Path $OutputPath -Force
    }
    $outputDirectory = Split-Path -Parent $OutputPath
    if (-not (Test-Path $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory | Out-Null
    }
    [System.IO.Compression.ZipFile]::CreateFromDirectory($workFolder, $OutputPath)
    Remove-Item -Path $workFolder -Recurse -Force
}

Export-ModuleMember -Function *-*
