Set-StrictMode -Version Latest

function Get-AppPaths {
    param(
        [Parameter(Mandatory)]
        [string]$RootPath
    )

    return @{
        RootPath = $RootPath
        ConfigPath = Join-Path $RootPath 'config'
        DataPath = Join-Path $RootPath 'data'
        ExportsPath = Join-Path $RootPath 'exports'
        ReportsPath = Join-Path $RootPath 'reports'
        TempPath = Join-Path $RootPath 'temp'
        DefaultConfigFile = Join-Path $RootPath 'config\default-config.json'
        ReadingsFile = Join-Path $RootPath 'data\readings.json'
        ImportSessionFile = Join-Path $RootPath 'data\import-session.json'
        TemplateFile = Join-Path $RootPath '2026年楼宇电费均摊统计-例.xlsx'
    }
}

function Initialize-AppStorage {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Paths
    )

    foreach ($folder in @($Paths.ConfigPath, $Paths.DataPath, $Paths.ExportsPath, $Paths.ReportsPath, $Paths.TempPath)) {
        if (-not (Test-Path $folder)) {
            New-Item -ItemType Directory -Path $folder | Out-Null
        }
    }

    foreach ($file in @($Paths.DefaultConfigFile, $Paths.ReadingsFile, $Paths.ImportSessionFile)) {
        if (-not (Test-Path $file)) {
            throw "缺少基础数据文件: $file"
        }
    }
}

function Read-JsonFile {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $text = Get-Content -Path $Path -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }
    return $text | ConvertFrom-Json
}

function Write-JsonFile {
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [Parameter(Mandatory)]
        [object]$Data
    )

    $json = $Data | ConvertTo-Json -Depth 20
    Set-Content -Path $Path -Value $json -Encoding UTF8
}

function Load-AppState {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Paths
    )

    $config = Read-JsonFile -Path $Paths.DefaultConfigFile
    $readings = Read-JsonFile -Path $Paths.ReadingsFile
    $session = Read-JsonFile -Path $Paths.ImportSessionFile

    return @{
        Config = $config
        Readings = @($readings.readings)
        ImportSession = $session
    }
}

function Save-Readings {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Paths,
        [Parameter(Mandatory)]
        [object[]]$Readings
    )

    Write-JsonFile -Path $Paths.ReadingsFile -Data @{
        readings = @($Readings)
    }
}

function Save-ImportSession {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Paths,
        [Parameter(Mandatory)]
        [object]$Session
    )

    Write-JsonFile -Path $Paths.ImportSessionFile -Data $Session
}

function Get-TemplatePath {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Paths
    )

    if (Test-Path $Paths.TemplateFile) {
        return $Paths.TemplateFile
    }

    $fallback = Get-ChildItem -Path $Paths.RootPath -Filter *.xlsx | Select-Object -First 1
    if ($fallback) {
        return $fallback.FullName
    }

    throw "Template file not found under $($Paths.RootPath)"
}

Export-ModuleMember -Function *-*
