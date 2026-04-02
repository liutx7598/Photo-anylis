Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms.DataVisualization
[System.Windows.Forms.Application]::EnableVisualStyles()

$rootPath = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $PSScriptRoot 'Modules\App.Data.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\App.Analytics.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\App.Ocr.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Modules\App.Excel.psm1') -Force

$script:App = @{
    Paths = Get-AppPaths -RootPath $rootPath
}

Initialize-AppStorage -Paths $script:App.Paths
$loaded = Load-AppState -Paths $script:App.Paths
$script:App.Config = $loaded.Config
$script:App.Readings = @($loaded.Readings)
$script:App.ImportSession = $loaded.ImportSession
$script:App.CurrentStats = $null
$script:App.Controls = @{}

function Show-Info {
    param(
        [Parameter(Mandatory)]
        [string]$Text,
        [string]$Title = '楼宇电表统计系统'
    )

    [void][System.Windows.Forms.MessageBox]::Show($Text, $Title)
}

function Get-MonthOptions {
    $items = @()
    foreach ($month in ($script:App.Readings.month | Sort-Object -Unique)) {
        if ($items -notcontains $month) {
            $items += $month
        }
    }
    for ($offset = -2; $offset -le 12; $offset++) {
        $month = (Get-Date).AddMonths($offset).ToString('yyyy-MM')
        if ($items -notcontains $month) {
            $items += $month
        }
    }
    return $items | Sort-Object -Unique
}

function Get-SelectedMonth {
    return [string]$script:App.Controls.MonthCombo.SelectedItem
}

function Get-ImportRecords {
    if ($null -eq $script:App.ImportSession -or $null -eq $script:App.ImportSession.records) {
        return @()
    }
    return @($script:App.ImportSession.records)
}

function Save-SessionState {
    $session = @{
        month = Get-SelectedMonth
        records = @(Get-ImportRecords)
    }
    $script:App.ImportSession = $session
    Save-ImportSession -Paths $script:App.Paths -Session $session
}

function Get-MeterById {
    param([string]$MeterId)
    return $script:App.Config.meters | Where-Object { $_.id -eq $MeterId } | Select-Object -First 1
}

function Get-PreviousReadingForMeter {
    param(
        [string]$MeterId,
        [string]$Month
    )

    $previousMonth = Get-PreviousMonth -Month $Month
    $item = $script:App.Readings | Where-Object {
        $_.month -eq $previousMonth -and $_.meterId -eq $MeterId
    } | Select-Object -First 1

    if ($item) {
        return [double]$item.reading
    }
    return $null
}

function Set-GridData {
    param(
        [System.Windows.Forms.DataGridView]$Grid,
        [object[]]$Rows,
        [string[]]$Columns,
        [hashtable]$Headers = @{},
        [string[]]$HiddenColumns = @()
    )

    $table = New-Object System.Data.DataTable
    foreach ($column in $Columns) {
        [void]$table.Columns.Add($column)
    }

    foreach ($row in $Rows) {
        $dataRow = $table.NewRow()
        foreach ($column in $Columns) {
            $value = ''
            if ($row.PSObject.Properties.Name -contains $column) {
                $propertyValue = $row.$column
                if ($null -ne $propertyValue) {
                    $value = [string]$propertyValue
                }
            }
            $dataRow[$column] = $value
        }
        [void]$table.Rows.Add($dataRow)
    }

    $Grid.DataSource = $table
    foreach ($column in $Columns) {
        if ($Headers.ContainsKey($column)) {
            $Grid.Columns[$column].HeaderText = $Headers[$column]
        }
    }
    foreach ($column in $HiddenColumns) {
        if ($Grid.Columns.Contains($column)) {
            $Grid.Columns[$column].Visible = $false
        }
    }
    $Grid.AutoResizeColumns()
}

function Update-ImportGrid {
    $rows = @()
    $index = 0
    foreach ($record in (Get-ImportRecords)) {
        $rows += [pscustomobject]@{
            Index = $index
            FileName = $record.FileName
            Building = $record.Building
            Meter = $record.MeterLabel
            OcrText = $record.RawText
            Reading = $record.Reading
            Confidence = if ($record.Confidence) { '{0:P0}' -f [double]$record.Confidence } else { '' }
            Status = $record.Status
        }
        $index++
    }

    Set-GridData -Grid $script:App.Controls.ImportGrid `
        -Rows $rows `
        -Columns @('Index', 'FileName', 'Building', 'Meter', 'OcrText', 'Reading', 'Confidence', 'Status') `
        -Headers @{
            FileName = '文件'
            Building = '楼宇'
            Meter = '电表'
            OcrText = '识别原文'
            Reading = '读数'
            Confidence = '置信度'
            Status = '状态'
        } `
        -HiddenColumns @('Index')
}

function Update-DetailsPanel {
    $grid = $script:App.Controls.ImportGrid
    if ($grid.SelectedRows.Count -eq 0) {
        return
    }

    $index = [int]$grid.SelectedRows[0].Cells['Index'].Value
    $records = Get-ImportRecords
    if ($index -lt 0 -or $index -ge $records.Count) {
        return
    }

    $record = $records[$index]
    $script:App.Controls.DetailFileLabel.Text = "文件：$($record.FileName)"
    $script:App.Controls.DetailRawBox.Text = [string]$record.RawText
    $script:App.Controls.DetailReadingBox.Text = if ($null -eq $record.Reading) { '' } else { [string][int64]$record.Reading }
    $script:App.Controls.DetailConfidenceLabel.Text = "识别置信度：$(if ($record.Confidence) { '{0:P0}' -f [double]$record.Confidence } else { '0%' })"

    $script:App.Controls.MeterCombo.SelectedIndex = -1
    if ($record.MeterId) {
        for ($i = 0; $i -lt $script:App.Controls.MeterCombo.Items.Count; $i++) {
            if ($script:App.Controls.MeterCombo.Items[$i].Value -eq $record.MeterId) {
                $script:App.Controls.MeterCombo.SelectedIndex = $i
                break
            }
        }
    }

    if ($script:App.Controls.PictureBox.Image) {
        $script:App.Controls.PictureBox.Image.Dispose()
        $script:App.Controls.PictureBox.Image = $null
    }

    if ($record.ImagePath -and (Test-Path $record.ImagePath)) {
        $script:App.Controls.PictureBox.Image = [System.Drawing.Image]::FromFile($record.ImagePath)
    }
}

function Run-OcrForRecord {
    param([int]$Index)

    $records = Get-ImportRecords
    if ($Index -lt 0 -or $Index -ge $records.Count) {
        return
    }

    $record = $records[$Index]
    $previousReading = $null
    if ($record.MeterId) {
        $previousReading = Get-PreviousReadingForMeter -MeterId $record.MeterId -Month (Get-SelectedMonth)
    }
    $ocr = Get-MeterReadingFromImage -ImagePath $record.ImagePath -TempPath $script:App.Paths.TempPath -PreviousReading $previousReading -MaxIncrease ([int]$script:App.Config.reasonableMonthlyIncreaseLimit)
    $record.RawText = $ocr.RawText
    $record.Reading = $ocr.Reading
    $record.Confidence = $ocr.Confidence
    if ($ocr.Reading) {
        if ($ocr.Confidence -lt 0.65) {
            $record.Status = '需复核'
        } else {
            $record.Status = '已识别'
        }
    } else {
        $record.Status = '识别失败'
    }
    Save-SessionState
}

function Import-Images {
    param([string[]]$Files)

    $records = @()
    foreach ($file in $Files) {
        $records += [pscustomobject]@{
            FileName = [System.IO.Path]::GetFileName($file)
            ImagePath = $file
            MeterId = ''
            MeterLabel = ''
            Building = ''
            RawText = ''
            Reading = $null
            Confidence = 0.0
            Status = "待识别 ($(Get-SelectedMonth))"
        }
    }
    $script:App.ImportSession = @{
        month = Get-SelectedMonth
        records = $records
    }
    Save-SessionState
    Update-ImportGrid
}

function Auto-MapByOrder {
    $records = Get-ImportRecords
    $meters = @($script:App.Config.meters)
    for ($i = 0; $i -lt $records.Count; $i++) {
        if ($i -ge $meters.Count) {
            break
        }
        $records[$i].MeterId = $meters[$i].id
        $records[$i].MeterLabel = $meters[$i].label
        $records[$i].Building = $meters[$i].building
        Run-OcrForRecord -Index $i
    }
    Save-SessionState
    Update-ImportGrid
}

function Save-CurrentMonthReadings {
    $month = Get-SelectedMonth
    $records = Get-ImportRecords
    if (-not $records) {
        Show-Info -Text '请先导入图片。'
        return
    }

    foreach ($record in $records) {
        if (-not $record.MeterId -or $null -eq $record.Reading) {
            Show-Info -Text '仍有记录未绑定电表或未填写读数，请先修正。'
            return
        }
    }

    $selectedMeterIds = @($records | Select-Object -ExpandProperty MeterId)
    $remaining = @(
        $script:App.Readings |
            Where-Object { $_.month -ne $month -or ($selectedMeterIds -notcontains $_.meterId) }
    )

    $newRows = @()
    foreach ($record in $records) {
        $newRows += [pscustomobject]@{
            month = $month
            meterId = $record.MeterId
            reading = [int64][math]::Floor([double]$record.Reading)
            source = if ($record.Status -eq '手工修正') { 'manual' } else { 'ocr' }
            imagePath = $record.ImagePath
        }
    }

    $script:App.Readings = @($remaining + $newRows | Sort-Object month, meterId)
    Save-Readings -Paths $script:App.Paths -Readings $script:App.Readings
    Show-Info -Text "已保存 $month 的电表读数。"
}

function Reset-Chart {
    param(
        [System.Windows.Forms.DataVisualization.Charting.Chart]$Chart,
        [string]$Title
    )

    $Chart.Series.Clear()
    $Chart.ChartAreas.Clear()
    $Chart.Titles.Clear()
    [void]$Chart.ChartAreas.Add('Main')
    [void]$Chart.Titles.Add($Title)
    $Chart.ChartAreas['Main'].AxisX.Interval = 1
}

function Update-StatisticsViews {
    $month = Get-SelectedMonth
    $stats = Get-MonthlyStatistics -Config $script:App.Config -Readings $script:App.Readings -Month $month
    $script:App.CurrentStats = $stats

    Set-GridData -Grid $script:App.Controls.BuildingGrid -Rows $stats.BuildingSummary -Columns @('Building', 'Usage') -Headers @{ Building = '楼宇'; Usage = '用电量（度）' }
    Set-GridData -Grid $script:App.Controls.AllocationGrid -Rows $stats.AllocationRows -Columns @('Building', 'Division', 'Name', 'Area', 'Ratio', 'Usage', 'Fee') -Headers @{ Building = '楼宇'; Division = '部门'; Name = '名称'; Area = '面积'; Ratio = '占比'; Usage = '用电量（度）'; Fee = '电费（元）' }
    Set-GridData -Grid $script:App.Controls.AnomalyGrid -Rows $stats.Anomalies -Columns @('Type', 'Building', 'MeterLabel', 'Detail') -Headers @{ Type = '异常类型'; Building = '楼宇'; MeterLabel = '电表'; Detail = '说明' }
    $script:App.Controls.PredictionBox.Text = $stats.PredictionReport
}

function Update-QueryTab {
    $month = [string]$script:App.Controls.QueryMonthCombo.SelectedItem
    if (-not $month) {
        $month = Get-SelectedMonth
    }

    $building = [string]$script:App.Controls.QueryBuildingCombo.SelectedItem
    $division = [string]$script:App.Controls.QueryDivisionCombo.SelectedItem
    $stats = Get-MonthlyStatistics -Config $script:App.Config -Readings $script:App.Readings -Month $month

    $rows = @($stats.AllocationRows)
    if ($building -and $building -ne '全部') {
        $rows = @($rows | Where-Object { $_.Building -eq $building })
    }
    if ($division -and $division -ne '全部') {
        $rows = @($rows | Where-Object { $_.Division -eq $division })
    }

    Set-GridData -Grid $script:App.Controls.QueryGrid -Rows $rows -Columns @('Building', 'Division', 'Name', 'Ratio', 'Usage', 'Fee') -Headers @{ Building = '楼宇'; Division = '部门'; Name = '名称'; Ratio = '占比'; Usage = '用电量（度）'; Fee = '电费（元）' }

    Reset-Chart -Chart $script:App.Controls.QueryChart -Title '年度用电趋势'
    $series = New-Object System.Windows.Forms.DataVisualization.Charting.Series '用电量'
    $series.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Line

    $history = @($stats.HistoricalBuildingUsage | Where-Object { $_.Month -like "$($month.Split('-')[0])-*" })
    if ($building -and $building -ne '全部') {
        $history = @($history | Where-Object { $_.Building -eq $building })
    } else {
        $history = @(
            $history |
                Group-Object Month |
                ForEach-Object {
                    [pscustomobject]@{
                        Month = $_.Name
                        Usage = [math]::Round((($_.Group | Measure-Object -Property Usage -Sum).Sum), 2)
                    }
                } |
                Sort-Object Month
        )
    }
    foreach ($item in $history) {
        $point = New-Object System.Windows.Forms.DataVisualization.Charting.DataPoint
        $point.SetValueY([double]$item.Usage)
        $point.AxisLabel = [string]$item.Month
        [void]$series.Points.Add($point)
    }
    [void]$script:App.Controls.QueryChart.Series.Add($series)
}

function Update-Dashboard {
    $month = Get-SelectedMonth
    $stats = $script:App.CurrentStats
    if (-not $stats -or ($stats.MeterUsage.Count -gt 0 -and $stats.MeterUsage[0].Month -ne $month)) {
        $stats = Get-MonthlyStatistics -Config $script:App.Config -Readings $script:App.Readings -Month $month
        $script:App.CurrentStats = $stats
    }

    $totalUsage = [math]::Round((($stats.BuildingSummary | Measure-Object -Property Usage -Sum).Sum), 2)
    $totalFee = [math]::Round((($stats.AllocationRows | Measure-Object -Property Fee -Sum).Sum), 2)
    $topPrediction = $stats.Predictions | Sort-Object PredictedUsage -Descending | Select-Object -First 1

    $script:App.Controls.CardUsage.Text = "$totalUsage 度"
    $script:App.Controls.CardFee.Text = "$totalFee 元"
    $script:App.Controls.CardAnomaly.Text = "$($stats.Anomalies.Count) 条"
    $script:App.Controls.CardForecast.Text = if ($topPrediction) { "$($topPrediction.Building) $($topPrediction.PredictedUsage) 度" } else { '-' }

    Reset-Chart -Chart $script:App.Controls.DashboardTrendChart -Title '年度总用电趋势'
    $trendSeries = New-Object System.Windows.Forms.DataVisualization.Charting.Series '总用电量'
    $trendSeries.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Column
    $monthlyTotals = $stats.HistoricalBuildingUsage | Where-Object { $_.Month -like "$($month.Split('-')[0])-*" } | Group-Object Month | ForEach-Object {
        [pscustomobject]@{
            Month = $_.Name
            Usage = [math]::Round((($_.Group | Measure-Object -Property Usage -Sum).Sum), 2)
        }
    } | Sort-Object Month
    foreach ($item in $monthlyTotals) {
        $point = New-Object System.Windows.Forms.DataVisualization.Charting.DataPoint
        $point.SetValueY([double]$item.Usage)
        $point.AxisLabel = [string]$item.Month
        [void]$trendSeries.Points.Add($point)
    }
    [void]$script:App.Controls.DashboardTrendChart.Series.Add($trendSeries)

    Reset-Chart -Chart $script:App.Controls.DashboardRankChart -Title '本月楼宇排行'
    $rankSeries = New-Object System.Windows.Forms.DataVisualization.Charting.Series '楼宇用电量'
    $rankSeries.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Bar
    foreach ($item in ($stats.BuildingSummary | Sort-Object Usage -Descending)) {
        $point = New-Object System.Windows.Forms.DataVisualization.Charting.DataPoint
        $point.SetValueY([double]$item.Usage)
        $point.AxisLabel = [string]$item.Building
        [void]$rankSeries.Points.Add($point)
    }
    [void]$script:App.Controls.DashboardRankChart.Series.Add($rankSeries)

    Set-GridData -Grid $script:App.Controls.DashboardAnomalyGrid -Rows $stats.Anomalies -Columns @('Type', 'Building', 'MeterLabel', 'Detail') -Headers @{ Type = '异常类型'; Building = '楼宇'; MeterLabel = '电表'; Detail = '说明' }
    $script:App.Controls.DashboardMemo.Text = @(
        "当前月份：$month"
        "预测摘要："
        $stats.PredictionReport
    ) -join [Environment]::NewLine
}

function Refresh-AllViews {
    Update-ImportGrid
    Update-StatisticsViews
    Update-QueryTab
    Update-Dashboard
}

function Export-WorkbookForMonth {
    $month = Get-SelectedMonth
    $stats = Get-MonthlyStatistics -Config $script:App.Config -Readings $script:App.Readings -Month $month
    $outputPath = Join-Path $script:App.Paths.ExportsPath ("电表统计_{0}.xlsx" -f $month)
    Export-MonthWorkbook -TemplatePath (Get-TemplatePath -Paths $script:App.Paths) -OutputPath $outputPath -Config $script:App.Config -Readings $script:App.Readings -Month $month -Statistics $stats -TempPath $script:App.Paths.TempPath
    $script:App.Controls.ExportLog.Text = "表格已导出：$outputPath"
    Show-Info -Text "表格已导出：`n$outputPath"
}

function Export-PredictionReport {
    $month = Get-SelectedMonth
    $stats = Get-MonthlyStatistics -Config $script:App.Config -Readings $script:App.Readings -Month $month
    $reportPath = Join-Path $script:App.Paths.ReportsPath ("预测分析_{0}.txt" -f $month)
    Set-Content -Path $reportPath -Value $stats.PredictionReport -Encoding UTF8
    $script:App.Controls.ExportLog.Text = "预测报告已导出：$reportPath"
    Show-Info -Text "预测报告已导出：`n$reportPath"
}

$form = New-Object System.Windows.Forms.Form
$form.Text = '楼宇电表统计系统'
$form.Width = 1480
$form.Height = 940
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$form.Controls.Add($tabs)

$tabImport = New-Object System.Windows.Forms.TabPage
$tabImport.Text = '录入识别'
$tabStats = New-Object System.Windows.Forms.TabPage
$tabStats.Text = '统计分析'
$tabQuery = New-Object System.Windows.Forms.TabPage
$tabQuery.Text = '查询图表'
$tabDashboard = New-Object System.Windows.Forms.TabPage
$tabDashboard.Text = '数据看板'
$tabExport = New-Object System.Windows.Forms.TabPage
$tabExport.Text = '导出报表'
$tabs.TabPages.AddRange(@($tabImport, $tabStats, $tabQuery, $tabDashboard, $tabExport))

$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Dock = 'Top'
$topPanel.Height = 48
$tabImport.Controls.Add($topPanel)

$monthLabel = New-Object System.Windows.Forms.Label
$monthLabel.Text = '统计月份'
$monthLabel.Location = New-Object System.Drawing.Point(16, 16)
$monthLabel.AutoSize = $true
$topPanel.Controls.Add($monthLabel)

$monthCombo = New-Object System.Windows.Forms.ComboBox
$monthCombo.DropDownStyle = 'DropDownList'
$monthCombo.Location = New-Object System.Drawing.Point(72, 12)
$monthCombo.Width = 120
$monthCombo.Items.AddRange((Get-MonthOptions))
$latestMonth = ($script:App.Readings.month | Sort-Object -Unique | Select-Object -Last 1)
if (-not $latestMonth) {
    $latestMonth = (Get-Date).ToString('yyyy-MM')
}
$monthCombo.SelectedItem = $latestMonth
$topPanel.Controls.Add($monthCombo)
$script:App.Controls.MonthCombo = $monthCombo

$buttonSpecs = @(
    @{ Text = '导入图片'; X = 220; Name = 'ImportButton' },
    @{ Text = '按顺序匹配电表'; X = 340; Name = 'MapButton' },
    @{ Text = '批量识别'; X = 480; Name = 'OcrAllButton' },
    @{ Text = '保存本月读数'; X = 600; Name = 'SaveButton' }
)
foreach ($item in $buttonSpecs) {
    $button = New-Object System.Windows.Forms.Button
    $button.Text = $item.Text
    $button.Location = New-Object System.Drawing.Point($item.X, 10)
    $button.Size = New-Object System.Drawing.Size(120, 28)
    $topPanel.Controls.Add($button)
    $script:App.Controls[$item.Name] = $button
}

$split = New-Object System.Windows.Forms.SplitContainer
$split.Dock = 'Fill'
$split.SplitterDistance = 920
$tabImport.Controls.Add($split)

$importGrid = New-Object System.Windows.Forms.DataGridView
$importGrid.Dock = 'Fill'
$importGrid.SelectionMode = 'FullRowSelect'
$importGrid.MultiSelect = $false
$importGrid.ReadOnly = $true
$importGrid.AllowUserToAddRows = $false
$split.Panel1.Controls.Add($importGrid)
$script:App.Controls.ImportGrid = $importGrid

$rightPanel = New-Object System.Windows.Forms.Panel
$rightPanel.Dock = 'Fill'
$split.Panel2.Controls.Add($rightPanel)

$pictureBox = New-Object System.Windows.Forms.PictureBox
$pictureBox.Location = New-Object System.Drawing.Point(12, 12)
$pictureBox.Size = New-Object System.Drawing.Size(500, 360)
$pictureBox.BorderStyle = 'FixedSingle'
$pictureBox.SizeMode = 'Zoom'
$rightPanel.Controls.Add($pictureBox)
$script:App.Controls.PictureBox = $pictureBox

$detailFileLabel = New-Object System.Windows.Forms.Label
$detailFileLabel.Location = New-Object System.Drawing.Point(12, 386)
$detailFileLabel.Size = New-Object System.Drawing.Size(500, 24)
$rightPanel.Controls.Add($detailFileLabel)
$script:App.Controls.DetailFileLabel = $detailFileLabel

$meterCombo = New-Object System.Windows.Forms.ComboBox
$meterCombo.DropDownStyle = 'DropDownList'
$meterCombo.Location = New-Object System.Drawing.Point(12, 420)
$meterCombo.Width = 500
$meterCombo.DisplayMember = 'Text'
$meterCombo.ValueMember = 'Value'
foreach ($meter in $script:App.Config.meters) {
    [void]$meterCombo.Items.Add([pscustomobject]@{
        Text = "$($meter.building) | $($meter.label)"
        Value = $meter.id
    })
}
$rightPanel.Controls.Add($meterCombo)
$script:App.Controls.MeterCombo = $meterCombo

$detailRawBox = New-Object System.Windows.Forms.TextBox
$detailRawBox.Location = New-Object System.Drawing.Point(12, 462)
$detailRawBox.Size = New-Object System.Drawing.Size(500, 24)
$rightPanel.Controls.Add($detailRawBox)
$script:App.Controls.DetailRawBox = $detailRawBox

$detailReadingBox = New-Object System.Windows.Forms.TextBox
$detailReadingBox.Location = New-Object System.Drawing.Point(12, 502)
$detailReadingBox.Size = New-Object System.Drawing.Size(180, 24)
$rightPanel.Controls.Add($detailReadingBox)
$script:App.Controls.DetailReadingBox = $detailReadingBox

$detailConfidenceLabel = New-Object System.Windows.Forms.Label
$detailConfidenceLabel.Location = New-Object System.Drawing.Point(210, 505)
$detailConfidenceLabel.Size = New-Object System.Drawing.Size(260, 24)
$rightPanel.Controls.Add($detailConfidenceLabel)
$script:App.Controls.DetailConfidenceLabel = $detailConfidenceLabel

$reOcrButton = New-Object System.Windows.Forms.Button
$reOcrButton.Text = '重新识别当前图片'
$reOcrButton.Location = New-Object System.Drawing.Point(12, 544)
$reOcrButton.Size = New-Object System.Drawing.Size(120, 28)
$rightPanel.Controls.Add($reOcrButton)

$applyButton = New-Object System.Windows.Forms.Button
$applyButton.Text = '应用修正'
$applyButton.Location = New-Object System.Drawing.Point(148, 544)
$applyButton.Size = New-Object System.Drawing.Size(120, 28)
$rightPanel.Controls.Add($applyButton)

$statsSplit = New-Object System.Windows.Forms.SplitContainer
$statsSplit.Dock = 'Fill'
$statsSplit.Orientation = 'Horizontal'
$statsSplit.SplitterDistance = 260
$tabStats.Controls.Add($statsSplit)

$buildingGrid = New-Object System.Windows.Forms.DataGridView
$buildingGrid.Dock = 'Fill'
$buildingGrid.ReadOnly = $true
$buildingGrid.AllowUserToAddRows = $false
$statsSplit.Panel1.Controls.Add($buildingGrid)
$script:App.Controls.BuildingGrid = $buildingGrid

$statsBottom = New-Object System.Windows.Forms.SplitContainer
$statsBottom.Dock = 'Fill'
$statsBottom.SplitterDistance = 760
$statsSplit.Panel2.Controls.Add($statsBottom)

$allocationGrid = New-Object System.Windows.Forms.DataGridView
$allocationGrid.Dock = 'Fill'
$allocationGrid.ReadOnly = $true
$allocationGrid.AllowUserToAddRows = $false
$statsBottom.Panel1.Controls.Add($allocationGrid)
$script:App.Controls.AllocationGrid = $allocationGrid

$statsRight = New-Object System.Windows.Forms.SplitContainer
$statsRight.Dock = 'Fill'
$statsRight.Orientation = 'Horizontal'
$statsRight.SplitterDistance = 250
$statsBottom.Panel2.Controls.Add($statsRight)

$anomalyGrid = New-Object System.Windows.Forms.DataGridView
$anomalyGrid.Dock = 'Fill'
$anomalyGrid.ReadOnly = $true
$anomalyGrid.AllowUserToAddRows = $false
$statsRight.Panel1.Controls.Add($anomalyGrid)
$script:App.Controls.AnomalyGrid = $anomalyGrid

$predictionBox = New-Object System.Windows.Forms.TextBox
$predictionBox.Dock = 'Fill'
$predictionBox.Multiline = $true
$predictionBox.ScrollBars = 'Vertical'
$statsRight.Panel2.Controls.Add($predictionBox)
$script:App.Controls.PredictionBox = $predictionBox

$queryTop = New-Object System.Windows.Forms.Panel
$queryTop.Dock = 'Top'
$queryTop.Height = 48
$tabQuery.Controls.Add($queryTop)

$queryMonthCombo = New-Object System.Windows.Forms.ComboBox
$queryMonthCombo.DropDownStyle = 'DropDownList'
$queryMonthCombo.Location = New-Object System.Drawing.Point(16, 10)
$queryMonthCombo.Width = 120
$queryMonthCombo.Items.AddRange((Get-MonthOptions))
$queryMonthCombo.SelectedItem = $latestMonth
$queryTop.Controls.Add($queryMonthCombo)
$script:App.Controls.QueryMonthCombo = $queryMonthCombo

$queryBuildingCombo = New-Object System.Windows.Forms.ComboBox
$queryBuildingCombo.DropDownStyle = 'DropDownList'
$queryBuildingCombo.Location = New-Object System.Drawing.Point(160, 10)
$queryBuildingCombo.Width = 160
$buildingFilterItems = @('全部') + @($script:App.Config.buildingAllocations | Select-Object -ExpandProperty building)
$queryBuildingCombo.Items.AddRange($buildingFilterItems)
$queryBuildingCombo.SelectedItem = '全部'
$queryTop.Controls.Add($queryBuildingCombo)
$script:App.Controls.QueryBuildingCombo = $queryBuildingCombo

$queryDivisionCombo = New-Object System.Windows.Forms.ComboBox
$queryDivisionCombo.DropDownStyle = 'DropDownList'
$queryDivisionCombo.Location = New-Object System.Drawing.Point(340, 10)
$queryDivisionCombo.Width = 120
$divisionFilterItems = @('全部') + @(
    $script:App.Config.buildingAllocations |
        ForEach-Object { $_.rows } |
        Select-Object -ExpandProperty division -Unique
)
$queryDivisionCombo.Items.AddRange($divisionFilterItems)
$queryDivisionCombo.SelectedItem = '全部'
$queryTop.Controls.Add($queryDivisionCombo)
$script:App.Controls.QueryDivisionCombo = $queryDivisionCombo

$queryRefreshButton = New-Object System.Windows.Forms.Button
$queryRefreshButton.Text = '刷新查询'
$queryRefreshButton.Location = New-Object System.Drawing.Point(480, 8)
$queryRefreshButton.Size = New-Object System.Drawing.Size(90, 28)
$queryTop.Controls.Add($queryRefreshButton)

$querySplit = New-Object System.Windows.Forms.SplitContainer
$querySplit.Dock = 'Fill'
$querySplit.SplitterDistance = 760
$tabQuery.Controls.Add($querySplit)

$queryGrid = New-Object System.Windows.Forms.DataGridView
$queryGrid.Dock = 'Fill'
$queryGrid.ReadOnly = $true
$queryGrid.AllowUserToAddRows = $false
$querySplit.Panel1.Controls.Add($queryGrid)
$script:App.Controls.QueryGrid = $queryGrid

$queryChart = New-Object System.Windows.Forms.DataVisualization.Charting.Chart
$queryChart.Dock = 'Fill'
$querySplit.Panel2.Controls.Add($queryChart)
$script:App.Controls.QueryChart = $queryChart

$dashboardTop = New-Object System.Windows.Forms.Panel
$dashboardTop.Dock = 'Top'
$dashboardTop.Height = 110
$tabDashboard.Controls.Add($dashboardTop)

$cardItems = @(
    @{ Label = '本月总用电'; Name = 'CardUsage'; X = 18 },
    @{ Label = '本月总电费'; Name = 'CardFee'; X = 280 },
    @{ Label = '异常数量'; Name = 'CardAnomaly'; X = 542 },
    @{ Label = '下月预测重点'; Name = 'CardForecast'; X = 804 }
)
foreach ($card in $cardItems) {
    $panel = New-Object System.Windows.Forms.Panel
    $panel.Location = New-Object System.Drawing.Point($card.X, 14)
    $panel.Size = New-Object System.Drawing.Size(230, 78)
    $panel.BorderStyle = 'FixedSingle'
    $dashboardTop.Controls.Add($panel)

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $card.Label
    $label.Location = New-Object System.Drawing.Point(12, 10)
    $label.AutoSize = $true
    $panel.Controls.Add($label)

    $value = New-Object System.Windows.Forms.Label
    $value.Text = '-'
    $value.Location = New-Object System.Drawing.Point(12, 36)
    $value.Size = New-Object System.Drawing.Size(200, 26)
    $value.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 11, [System.Drawing.FontStyle]::Bold)
    $panel.Controls.Add($value)
    $script:App.Controls[$card.Name] = $value
}

$dashboardSplit = New-Object System.Windows.Forms.SplitContainer
$dashboardSplit.Dock = 'Fill'
$dashboardSplit.Orientation = 'Horizontal'
$dashboardSplit.SplitterDistance = 320
$tabDashboard.Controls.Add($dashboardSplit)

$dashboardChartSplit = New-Object System.Windows.Forms.SplitContainer
$dashboardChartSplit.Dock = 'Fill'
$dashboardChartSplit.SplitterDistance = 700
$dashboardSplit.Panel1.Controls.Add($dashboardChartSplit)

$dashboardTrendChart = New-Object System.Windows.Forms.DataVisualization.Charting.Chart
$dashboardTrendChart.Dock = 'Fill'
$dashboardChartSplit.Panel1.Controls.Add($dashboardTrendChart)
$script:App.Controls.DashboardTrendChart = $dashboardTrendChart

$dashboardRankChart = New-Object System.Windows.Forms.DataVisualization.Charting.Chart
$dashboardRankChart.Dock = 'Fill'
$dashboardChartSplit.Panel2.Controls.Add($dashboardRankChart)
$script:App.Controls.DashboardRankChart = $dashboardRankChart

$dashboardBottom = New-Object System.Windows.Forms.SplitContainer
$dashboardBottom.Dock = 'Fill'
$dashboardBottom.SplitterDistance = 860
$dashboardSplit.Panel2.Controls.Add($dashboardBottom)

$dashboardAnomalyGrid = New-Object System.Windows.Forms.DataGridView
$dashboardAnomalyGrid.Dock = 'Fill'
$dashboardAnomalyGrid.ReadOnly = $true
$dashboardAnomalyGrid.AllowUserToAddRows = $false
$dashboardBottom.Panel1.Controls.Add($dashboardAnomalyGrid)
$script:App.Controls.DashboardAnomalyGrid = $dashboardAnomalyGrid

$dashboardMemo = New-Object System.Windows.Forms.TextBox
$dashboardMemo.Dock = 'Fill'
$dashboardMemo.Multiline = $true
$dashboardMemo.ScrollBars = 'Vertical'
$dashboardBottom.Panel2.Controls.Add($dashboardMemo)
$script:App.Controls.DashboardMemo = $dashboardMemo

$exportPanel = New-Object System.Windows.Forms.Panel
$exportPanel.Dock = 'Top'
$exportPanel.Height = 90
$tabExport.Controls.Add($exportPanel)

$exportWorkbookButton = New-Object System.Windows.Forms.Button
$exportWorkbookButton.Text = '生成整套表格'
$exportWorkbookButton.Location = New-Object System.Drawing.Point(18, 18)
$exportWorkbookButton.Size = New-Object System.Drawing.Size(140, 32)
$exportPanel.Controls.Add($exportWorkbookButton)

$exportReportButton = New-Object System.Windows.Forms.Button
$exportReportButton.Text = '生成预测报告'
$exportReportButton.Location = New-Object System.Drawing.Point(176, 18)
$exportReportButton.Size = New-Object System.Drawing.Size(140, 32)
$exportPanel.Controls.Add($exportReportButton)

$exportLabel = New-Object System.Windows.Forms.Label
$exportLabel.Text = "导出目录：$($script:App.Paths.ExportsPath)"
$exportLabel.Location = New-Object System.Drawing.Point(18, 58)
$exportLabel.Size = New-Object System.Drawing.Size(1200, 22)
$exportPanel.Controls.Add($exportLabel)

$exportLog = New-Object System.Windows.Forms.TextBox
$exportLog.Dock = 'Fill'
$exportLog.Multiline = $true
$exportLog.ScrollBars = 'Vertical'
$tabExport.Controls.Add($exportLog)
$script:App.Controls.ExportLog = $exportLog

$script:App.Controls.ImportButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Multiselect = $true
    $dialog.Filter = '图片文件|*.jpg;*.jpeg;*.png;*.bmp'
    if ($dialog.ShowDialog() -eq 'OK') {
        Import-Images -Files $dialog.FileNames
        if ($script:App.Controls.ImportGrid.Rows.Count -gt 0) {
            $script:App.Controls.ImportGrid.Rows[0].Selected = $true
            Update-DetailsPanel
        }
    }
})

$script:App.Controls.MapButton.Add_Click({
    Auto-MapByOrder
    Refresh-AllViews
    Update-DetailsPanel
})

$script:App.Controls.OcrAllButton.Add_Click({
    $records = Get-ImportRecords
    for ($i = 0; $i -lt $records.Count; $i++) {
        Run-OcrForRecord -Index $i
    }
    Save-SessionState
    Update-ImportGrid
    Update-DetailsPanel
})

$script:App.Controls.SaveButton.Add_Click({
    Save-CurrentMonthReadings
    Refresh-AllViews
})

$importGrid.Add_SelectionChanged({ Update-DetailsPanel })

$monthCombo.Add_SelectedIndexChanged({
    Save-SessionState
    Refresh-AllViews
})

$reOcrButton.Add_Click({
    if ($importGrid.SelectedRows.Count -eq 0) {
        return
    }
    $index = [int]$importGrid.SelectedRows[0].Cells['Index'].Value
    $selectedMeter = $meterCombo.SelectedItem
    if ($selectedMeter) {
        $meter = Get-MeterById -MeterId $selectedMeter.Value
        $records = Get-ImportRecords
        $records[$index].MeterId = $meter.id
        $records[$index].MeterLabel = $meter.label
        $records[$index].Building = $meter.building
    }
    Run-OcrForRecord -Index $index
    Update-ImportGrid
    Update-DetailsPanel
})

$applyButton.Add_Click({
    if ($importGrid.SelectedRows.Count -eq 0) {
        return
    }
    $index = [int]$importGrid.SelectedRows[0].Cells['Index'].Value
    $records = Get-ImportRecords
    $record = $records[$index]
    $selectedMeter = $meterCombo.SelectedItem
    if ($selectedMeter) {
        $meter = Get-MeterById -MeterId $selectedMeter.Value
        $record.MeterId = $meter.id
        $record.MeterLabel = $meter.label
        $record.Building = $meter.building
    }
    if (-not [string]::IsNullOrWhiteSpace($detailReadingBox.Text)) {
        $record.Reading = [double]$detailReadingBox.Text
    }
    $record.RawText = $detailRawBox.Text
    $record.Status = '手工修正'
    Save-SessionState
    Update-ImportGrid
    Update-DetailsPanel
})

$queryRefreshButton.Add_Click({ Update-QueryTab })
$queryMonthCombo.Add_SelectedIndexChanged({ Update-QueryTab })
$queryBuildingCombo.Add_SelectedIndexChanged({ Update-QueryTab })
$queryDivisionCombo.Add_SelectedIndexChanged({ Update-QueryTab })
$exportWorkbookButton.Add_Click({ Export-WorkbookForMonth })
$exportReportButton.Add_Click({ Export-PredictionReport })

$tabs.Add_SelectedIndexChanged({
    switch ($tabs.SelectedTab.Text) {
        '统计分析' { Update-StatisticsViews }
        '查询图表' { Update-QueryTab }
        '数据看板' { Update-Dashboard }
        '导出报表' {
            if ([string]::IsNullOrWhiteSpace($script:App.Controls.ExportLog.Text)) {
                $script:App.Controls.ExportLog.Text = "模板文件：$(Get-TemplatePath -Paths $script:App.Paths)"
            }
        }
    }
})

Refresh-AllViews
if ($script:App.Controls.ImportGrid.Rows.Count -gt 0) {
    $script:App.Controls.ImportGrid.Rows[0].Selected = $true
    Update-DetailsPanel
}
if ($env:LABEL_MAKER_HEADLESS -eq '1') {
    return
}
[void]$form.ShowDialog()
