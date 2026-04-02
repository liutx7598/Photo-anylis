Set-StrictMode -Version Latest

function Get-PreviousMonth {
    param(
        [Parameter(Mandatory)]
        [string]$Month
    )

    $date = [datetime]::ParseExact("$Month-01", 'yyyy-MM-dd', $null)
    return $date.AddMonths(-1).ToString('yyyy-MM')
}

function Get-MonthUsageRecords {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$Readings,
        [Parameter(Mandatory)]
        [string]$Month
    )

    $meterMap = @{}
    foreach ($meter in $Config.meters) {
        $meterMap[$meter.id] = $meter
    }

    $currentMonth = @($Readings | Where-Object { $_.month -eq $Month })
    $previousMonth = Get-PreviousMonth -Month $Month
    $previousIndex = @{}
    foreach ($item in ($Readings | Where-Object { $_.month -eq $previousMonth })) {
        $previousIndex[$item.meterId] = $item
    }

    $records = @()
    foreach ($reading in $currentMonth) {
        if (-not $meterMap.ContainsKey($reading.meterId)) {
            continue
        }

        $meter = $meterMap[$reading.meterId]
        $previous = $null
        $usage = $null
        if ($previousIndex.ContainsKey($reading.meterId)) {
            $previous = [double]$previousIndex[$reading.meterId].reading
            $usage = [double]$reading.reading - $previous
        }

        $records += [pscustomobject]@{
            Month = $Month
            MeterId = $reading.meterId
            MeterLabel = $meter.label
            Building = $meter.building
            CurrentReading = [double]$reading.reading
            PreviousReading = $previous
            Usage = $usage
            Source = $reading.source
            ImagePath = $reading.imagePath
        }
    }

    return $records | Sort-Object Building, MeterLabel
}

function Get-BuildingUsageSummary {
    param(
        [Parameter(Mandatory)]
        [object[]]$UsageRecords
    )

    return @(
        $UsageRecords |
            Group-Object Building |
            ForEach-Object {
                [pscustomobject]@{
                    Building = $_.Name
                    Usage = [math]::Round((($_.Group | Measure-Object -Property Usage -Sum).Sum), 2)
                }
            } |
            Sort-Object Building
    )
}

function Get-AllocationRows {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$BuildingSummaries
    )

    $summaryMap = @{}
    foreach ($item in $BuildingSummaries) {
        $summaryMap[$item.Building] = [double]$item.Usage
    }

    $rows = @()
    foreach ($building in $Config.buildingAllocations) {
        $buildingUsage = 0.0
        if ($summaryMap.ContainsKey($building.building)) {
            $buildingUsage = $summaryMap[$building.building]
        }
        $totalArea = ($building.rows | Measure-Object -Property area -Sum).Sum
        foreach ($row in $building.rows) {
            $ratio = if ($totalArea -gt 0) { [double]$row.area / [double]$totalArea } else { 0 }
            $usage = [math]::Round($buildingUsage * $ratio, 2)
            $rows += [pscustomobject]@{
                Building = $building.building
                Division = $row.division
                Name = $row.name
                Area = [double]$row.area
                Ratio = [math]::Round($ratio, 4)
                Usage = $usage
                Fee = [math]::Round($usage * [double]$Config.electricityPrice, 2)
            }
        }
    }

    return $rows
}

function Get-BuildingDivisionMatrix {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$AllocationRows,
        [Parameter(Mandatory)]
        [string]$Metric
    )

    $buildingOrder = @($Config.buildingAllocations | Select-Object -ExpandProperty building)
    $divisionOrder = @(
        $Config.buildingAllocations |
            ForEach-Object { $_.rows } |
            Select-Object -ExpandProperty division -Unique
    )

    $matrix = @()
    foreach ($building in $buildingOrder) {
        $row = [ordered]@{ Building = $building }
        $total = 0.0
        foreach ($division in $divisionOrder) {
            $measure = $AllocationRows | Where-Object {
                $_.Building -eq $building -and $_.Division -eq $division
            } | Measure-Object -Property $Metric -Sum
            $value = 0.0
            if ($measure -and ($measure.PSObject.Properties.Name -contains 'Sum') -and $null -ne $measure.Sum) {
                $value = [double]$measure.Sum
            }
            $rounded = [math]::Round($value, 2)
            $row[$division] = $rounded
            $total += $rounded
        }
        $row['合计'] = [math]::Round($total, 2)
        $matrix += [pscustomobject]$row
    }

    $totalRow = [ordered]@{ Building = '合计' }
    foreach ($division in $divisionOrder) {
        $totalRow[$division] = [math]::Round((($matrix | Measure-Object -Property $division -Sum).Sum), 2)
    }
    $totalRow['合计'] = [math]::Round((($matrix | Measure-Object -Property 合计 -Sum).Sum), 2)
    $matrix += [pscustomobject]$totalRow

    return $matrix
}

function Get-AnomalyRows {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$UsageRecords
    )

    $rows = @()
    foreach ($item in $UsageRecords) {
        if ($null -eq $item.Usage) {
            $rows += [pscustomobject]@{
                Type = '缺少上月读数'
                MeterLabel = $item.MeterLabel
                Building = $item.Building
                Detail = '缺少上月读数，无法计算本月用电量。'
            }
            continue
        }

        if ($item.Usage -lt 0) {
            $rows += [pscustomobject]@{
                Type = '读数回退'
                MeterLabel = $item.MeterLabel
                Building = $item.Building
                Detail = "当前读数小于上月读数，差值 $([math]::Round($item.Usage, 2))。"
            }
        } elseif ([math]::Abs($item.Usage) -le 1) {
            $rows += [pscustomobject]@{
                Type = '与上月几乎相同'
                MeterLabel = $item.MeterLabel
                Building = $item.Building
                Detail = "本月用电量仅 $([math]::Round($item.Usage, 2))。"
            }
        } elseif ($item.Usage -ge [double]$Config.reasonableMonthlyIncreaseLimit) {
            $rows += [pscustomobject]@{
                Type = '增幅过大'
                MeterLabel = $item.MeterLabel
                Building = $item.Building
                Detail = "单表月增量达到 $([math]::Round($item.Usage, 2))。"
            }
        }
    }

    return $rows
}

function Get-HistoricalBuildingUsage {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$Readings
    )

    $rows = @()
    foreach ($month in ($Readings.month | Sort-Object -Unique)) {
        $usageRecords = Get-MonthUsageRecords -Config $Config -Readings $Readings -Month $month
        foreach ($item in (Get-BuildingUsageSummary -UsageRecords $usageRecords)) {
            $rows += [pscustomobject]@{
                Month = $month
                Building = $item.Building
                Usage = $item.Usage
            }
        }
    }
    return $rows
}

function Get-NextMonthPrediction {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$Readings,
        [Parameter(Mandatory)]
        [string]$Month
    )

    $history = Get-HistoricalBuildingUsage -Config $Config -Readings $Readings
    $nextMonth = ([datetime]::ParseExact("$Month-01", 'yyyy-MM-dd', $null)).AddMonths(1).ToString('yyyy-MM')
    $items = @()
    foreach ($building in ($Config.buildingAllocations.building | Sort-Object -Unique)) {
        $values = @(
            $history |
                Where-Object { $_.Building -eq $building -and $_.Month -le $Month } |
                Sort-Object Month |
                Select-Object -ExpandProperty Usage
        )
        $prediction = 0.0
        if ($values.Count -ge 3) {
            $prediction = ([double]$values[-1] * 0.5) + ([double]$values[-2] * 0.3) + ([double]$values[-3] * 0.2)
        } elseif ($values.Count -eq 2) {
            $prediction = ([double]$values[-1] + [double]$values[-2]) / 2
        } elseif ($values.Count -eq 1) {
            $prediction = [double]$values[0]
        }

        $items += [pscustomobject]@{
            Month = $nextMonth
            Building = $building
            PredictedUsage = [math]::Round($prediction, 2)
            PredictedFee = [math]::Round($prediction * [double]$Config.electricityPrice, 2)
        }
    }
    return $items
}

function Get-PredictionReportText {
    param(
        [Parameter(Mandatory)]
        [object[]]$Predictions
    )

    $lines = @()
    $lines += "下月预测总用电量：$([math]::Round((($Predictions | Measure-Object -Property PredictedUsage -Sum).Sum), 2)) 度"
    $lines += "下月预测总电费：$([math]::Round((($Predictions | Measure-Object -Property PredictedFee -Sum).Sum), 2)) 元"
    $maxItem = $Predictions | Sort-Object PredictedUsage -Descending | Select-Object -First 1
    if ($maxItem) {
        $lines += "预计用电最高楼宇：$($maxItem.Building)，约 $($maxItem.PredictedUsage) 度。"
    }
    $lines += ''
    $lines += '分楼宇预测：'
    foreach ($item in $Predictions) {
        $lines += "- $($item.Building)：$($item.PredictedUsage) 度，$($item.PredictedFee) 元"
    }
    return ($lines -join [Environment]::NewLine)
}

function Get-MonthlyStatistics {
    param(
        [Parameter(Mandatory)]
        [object]$Config,
        [Parameter(Mandatory)]
        [object[]]$Readings,
        [Parameter(Mandatory)]
        [string]$Month
    )

    $usageRecords = Get-MonthUsageRecords -Config $Config -Readings $Readings -Month $Month
    $buildingSummary = Get-BuildingUsageSummary -UsageRecords $usageRecords
    $allocationRows = Get-AllocationRows -Config $Config -BuildingSummaries $buildingSummary
    $predictions = Get-NextMonthPrediction -Config $Config -Readings $Readings -Month $Month

    return @{
        MeterUsage = $usageRecords
        BuildingSummary = $buildingSummary
        AllocationRows = $allocationRows
        FeeMatrix = Get-BuildingDivisionMatrix -Config $Config -AllocationRows $allocationRows -Metric 'Fee'
        UsageMatrix = Get-BuildingDivisionMatrix -Config $Config -AllocationRows $allocationRows -Metric 'Usage'
        Anomalies = Get-AnomalyRows -Config $Config -UsageRecords $usageRecords
        Predictions = $predictions
        PredictionReport = Get-PredictionReportText -Predictions $predictions
        HistoricalBuildingUsage = Get-HistoricalBuildingUsage -Config $Config -Readings $Readings
    }
}

Export-ModuleMember -Function *-*
