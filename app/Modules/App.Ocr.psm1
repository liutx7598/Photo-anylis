Set-StrictMode -Version Latest

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.WindowsRuntime

function Get-OcrMethodCache {
    $existing = Get-Variable -Scope Script -Name OcrCache -ErrorAction SilentlyContinue
    if (-not $existing -or $null -eq $existing.Value) {
        $script:OcrCache = @{
            AsTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
                $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1
            })[0]
            StorageType = [Type]::GetType('Windows.Storage.StorageFile, Windows, ContentType=WindowsRuntime')
            FileAccessModeType = [Type]::GetType('Windows.Storage.FileAccessMode, Windows, ContentType=WindowsRuntime')
            BitmapDecoderType = [Type]::GetType('Windows.Graphics.Imaging.BitmapDecoder, Windows, ContentType=WindowsRuntime')
            BitmapPixelFormatType = [Type]::GetType('Windows.Graphics.Imaging.BitmapPixelFormat, Windows, ContentType=WindowsRuntime')
            BitmapAlphaModeType = [Type]::GetType('Windows.Graphics.Imaging.BitmapAlphaMode, Windows, ContentType=WindowsRuntime')
            SoftwareBitmapType = [Type]::GetType('Windows.Graphics.Imaging.SoftwareBitmap, Windows, ContentType=WindowsRuntime')
            OcrType = [Type]::GetType('Windows.Media.Ocr.OcrEngine, Windows, ContentType=WindowsRuntime')
            LanguageType = [Type]::GetType('Windows.Globalization.Language, Windows, ContentType=WindowsRuntime')
        }
    }

    return $script:OcrCache
}

function Get-OcrMethodByName {
    param(
        [Parameter(Mandatory)]
        [Type]$Type,
        [Parameter(Mandatory)]
        [string]$Name,
        [Parameter(Mandatory)]
        [int]$ParameterCount
    )

    return $Type.GetMethods() | Where-Object {
        $_.Name -eq $Name -and $_.GetParameters().Count -eq $ParameterCount
    } | Select-Object -First 1
}

function Await-WinRt {
    param(
        [Parameter(Mandatory)]
        [object]$Operation,
        [Parameter(Mandatory)]
        [string]$TypeName
    )

    $cache = Get-OcrMethodCache
    $type = [Type]::GetType($TypeName)
    $method = $cache.AsTask.MakeGenericMethod($type)
    $task = $method.Invoke($null, @($Operation))
    $task.Wait(-1) | Out-Null
    return $task.Result
}

function Invoke-WindowsOcr {
    param(
        [Parameter(Mandatory)]
        [string]$ImagePath,
        [string]$LanguageTag = 'en-US'
    )

    $cache = Get-OcrMethodCache
    $storageMethod = Get-OcrMethodByName -Type $cache.StorageType -Name 'GetFileFromPathAsync' -ParameterCount 1
    $file = Await-WinRt -Operation ($storageMethod.Invoke($null, @([string]$ImagePath))) -TypeName 'Windows.Storage.StorageFile, Windows, ContentType=WindowsRuntime'
    $readMode = [Enum]::Parse($cache.FileAccessModeType, 'Read')
    $openMethod = Get-OcrMethodByName -Type $file.GetType() -Name 'OpenAsync' -ParameterCount 1
    $stream = Await-WinRt -Operation ($openMethod.Invoke($file, @($readMode))) -TypeName 'Windows.Storage.Streams.IRandomAccessStream, Windows, ContentType=WindowsRuntime'
    $createMethod = Get-OcrMethodByName -Type $cache.BitmapDecoderType -Name 'CreateAsync' -ParameterCount 1
    $decoder = Await-WinRt -Operation ($createMethod.Invoke($null, @($stream))) -TypeName 'Windows.Graphics.Imaging.BitmapDecoder, Windows, ContentType=WindowsRuntime'
    $bitmapMethod = Get-OcrMethodByName -Type $decoder.GetType() -Name 'GetSoftwareBitmapAsync' -ParameterCount 0
    $bitmap = Await-WinRt -Operation ($bitmapMethod.Invoke($decoder, @())) -TypeName 'Windows.Graphics.Imaging.SoftwareBitmap, Windows, ContentType=WindowsRuntime'
    $bgra8 = [Enum]::Parse($cache.BitmapPixelFormatType, 'Bgra8')
    $premultiplied = [Enum]::Parse($cache.BitmapAlphaModeType, 'Premultiplied')
    $convertMethod = $cache.SoftwareBitmapType.GetMethods() | Where-Object {
        $_.Name -eq 'Convert' -and $_.GetParameters().Count -eq 3
    } | Select-Object -First 1
    $converted = $convertMethod.Invoke($null, @($bitmap, $bgra8, $premultiplied))
    $language = [Activator]::CreateInstance($cache.LanguageType, @($LanguageTag))
    $ocrFactory = Get-OcrMethodByName -Type $cache.OcrType -Name 'TryCreateFromLanguage' -ParameterCount 1
    $ocr = $ocrFactory.Invoke($null, @($language))
    $recognizeMethod = Get-OcrMethodByName -Type $ocr.GetType() -Name 'RecognizeAsync' -ParameterCount 1
    $result = Await-WinRt -Operation ($recognizeMethod.Invoke($ocr, @($converted))) -TypeName 'Windows.Media.Ocr.OcrResult, Windows, ContentType=WindowsRuntime'
    return [string]$result.Text
}

function New-ScaledBitmap {
    param(
        [Parameter(Mandatory)]
        [System.Drawing.Bitmap]$Bitmap,
        [Parameter(Mandatory)]
        [double]$Scale
    )

    $target = New-Object System.Drawing.Bitmap ([int]($Bitmap.Width * $Scale)), ([int]($Bitmap.Height * $Scale))
    $graphics = [System.Drawing.Graphics]::FromImage($target)
    $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $graphics.DrawImage($Bitmap, 0, 0, $target.Width, $target.Height)
    $graphics.Dispose()
    return $target
}

function New-BlackWhiteBitmap {
    param(
        [Parameter(Mandatory)]
        [System.Drawing.Bitmap]$Bitmap,
        [int]$Threshold = 165
    )

    $target = New-Object System.Drawing.Bitmap $Bitmap.Width, $Bitmap.Height
    for ($x = 0; $x -lt $Bitmap.Width; $x++) {
        for ($y = 0; $y -lt $Bitmap.Height; $y++) {
            $color = $Bitmap.GetPixel($x, $y)
            $gray = [int](0.3 * $color.R + 0.59 * $color.G + 0.11 * $color.B)
            if ($gray -lt $Threshold) {
                $target.SetPixel($x, $y, [System.Drawing.Color]::Black)
            } else {
                $target.SetPixel($x, $y, [System.Drawing.Color]::White)
            }
        }
    }
    return $target
}

function Get-OcrNumericCandidates {
    param(
        [Parameter(Mandatory)]
        [string]$Text
    )

    $items = @()
    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $items
    }
    foreach ($match in [regex]::Matches($Text, '[0-9]+(?:\.[0-9]+)?')) {
        $digits = ($match.Value -replace '[^0-9]', '')
        if ([string]::IsNullOrWhiteSpace($digits)) {
            continue
        }
        $items += [pscustomobject]@{
            Raw = $match.Value
            Digits = $digits
            IntegerPart = [int64]($match.Value.Split('.')[0])
            Length = $digits.Length
        }
    }
    return $items
}

function Repair-ReadingWithHistory {
    param(
        [Parameter(Mandatory)]
        [string]$Digits,
        [Nullable[double]]$PreviousReading,
        [int]$MaxIncrease = 50000
    )

    if ($PreviousReading -eq $null) {
        return $null
    }

    $previousInt = [int64][math]::Floor([double]$PreviousReading)
    $targetLength = $previousInt.ToString().Length
    $digitsOnly = $Digits -replace '[^0-9]', ''
    if ([string]::IsNullOrWhiteSpace($digitsOnly)) {
        return $null
    }

    $candidates = New-Object System.Collections.Generic.List[long]
    if ($digitsOnly.Length -eq $targetLength) {
        $candidates.Add([int64]$digitsOnly)
    } elseif ($digitsOnly.Length -lt $targetLength) {
        $missing = $targetLength - $digitsOnly.Length
        $limit = [math]::Pow(10, $missing)
        for ($i = 0; $i -lt $limit; $i++) {
            $candidates.Add([int64]("$digitsOnly$($i.ToString(("D{0}" -f $missing)))"))
        }
    } else {
        $candidates.Add([int64]($digitsOnly.Substring(0, $targetLength)))
    }

    $best = $null
    $bestDelta = [double]::PositiveInfinity
    foreach ($candidate in $candidates) {
        $delta = $candidate - $previousInt
        if ($delta -lt 0 -or $delta -gt $MaxIncrease) {
            continue
        }
        if ($delta -lt $bestDelta) {
            $best = $candidate
            $bestDelta = $delta
        }
    }
    return $best
}

function Get-MeterReadingFromImage {
    param(
        [Parameter(Mandatory)]
        [string]$ImagePath,
        [Parameter(Mandatory)]
        [string]$TempPath,
        [Nullable[double]]$PreviousReading = $null,
        [int]$MaxIncrease = 50000
    )

    $bitmap = [System.Drawing.Bitmap]::FromFile($ImagePath)
    try {
        $profiles = @(
            @{ Name = 'wide'; X = 0.27; Y = 0.57; W = 0.40; H = 0.08; Scale = 1.0; Mode = 'normal' },
            @{ Name = 'tight'; X = 0.30; Y = 0.595; W = 0.30; H = 0.05; Scale = 1.0; Mode = 'normal' },
            @{ Name = 'wide-2x'; X = 0.27; Y = 0.57; W = 0.40; H = 0.08; Scale = 2.0; Mode = 'normal' },
            @{ Name = 'tight-bw'; X = 0.30; Y = 0.595; W = 0.30; H = 0.05; Scale = 2.0; Mode = 'bw' }
        )

        $results = @()
        foreach ($profile in $profiles) {
            $rect = New-Object System.Drawing.Rectangle(
                [int]($bitmap.Width * $profile.X),
                [int]($bitmap.Height * $profile.Y),
                [int]($bitmap.Width * $profile.W),
                [int]($bitmap.Height * $profile.H)
            )
            if ($rect.Right -gt $bitmap.Width -or $rect.Bottom -gt $bitmap.Height) {
                continue
            }

            $crop = $bitmap.Clone($rect, $bitmap.PixelFormat)
            $working = $crop
            if ($profile.Scale -ne 1.0) {
                $working = New-ScaledBitmap -Bitmap $working -Scale $profile.Scale
                $crop.Dispose()
            }
            if ($profile.Mode -eq 'bw') {
                $bw = New-BlackWhiteBitmap -Bitmap $working
                if ($working -ne $crop) {
                    $working.Dispose()
                }
                $working = $bw
            }

            $tempFile = Join-Path $TempPath ("ocr_{0}.jpg" -f [guid]::NewGuid().ToString('N'))
            $working.Save($tempFile, [System.Drawing.Imaging.ImageFormat]::Jpeg)
            $working.Dispose()

            $ocrText = ''
            try {
                $ocrText = Invoke-WindowsOcr -ImagePath $tempFile -LanguageTag 'en-US'
            } catch {
                $ocrText = ''
            }

            if ([string]::IsNullOrWhiteSpace($ocrText)) {
                continue
            }

            foreach ($candidate in (Get-OcrNumericCandidates -Text $ocrText)) {
                $repaired = Repair-ReadingWithHistory -Digits $candidate.Digits -PreviousReading $PreviousReading -MaxIncrease $MaxIncrease
                $value = if ($repaired -ne $null) { [double]$repaired } else { [double]$candidate.IntegerPart }
                $confidence = if ($repaired -ne $null) { 0.72 } else { [math]::Min(0.55, 0.08 * $candidate.Length) }
                $results += [pscustomobject]@{
                    Profile = $profile.Name
                    RawText = $ocrText
                    Digits = $candidate.Digits
                    Reading = $value
                    Confidence = $confidence
                }
            }
        }

        if (-not $results) {
            return [pscustomobject]@{
                Reading = $null
                RawText = ''
                Confidence = 0.0
                Profile = ''
            }
        }

        return $results |
            Sort-Object @{ Expression = 'Confidence'; Descending = $true }, @{ Expression = { $_.Digits.Length }; Descending = $true } |
            Select-Object -First 1
    } finally {
        $bitmap.Dispose()
    }
}

Export-ModuleMember -Function *-*
