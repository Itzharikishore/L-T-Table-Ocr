param(
    [Parameter(Mandatory = $true)]
    [string]$InputDir,

    [Parameter(Mandatory = $true)]
    [string]$OutputJson
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Foundation.Metadata.ApiInformation, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.FileAccessMode, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Foundation, ContentType = WindowsRuntime]

function Get-AsTaskMethod {
    param(
        [int]$GenericArgumentCount,
        [int]$ParameterCount
    )

    return [System.WindowsRuntimeSystemExtensions].GetMethods() |
        Where-Object {
            $_.Name -eq "AsTask" -and
            $_.IsGenericMethod -and
            $_.GetGenericArguments().Count -eq $GenericArgumentCount -and
            $_.GetParameters().Count -eq $ParameterCount
        } |
        Select-Object -First 1
}

$script:AsTaskOfT = Get-AsTaskMethod -GenericArgumentCount 1 -ParameterCount 1

function Await-AsyncOperation {
    param(
        [Parameter(Mandatory = $true)]
        $Operation,

        [Parameter(Mandatory = $true)]
        [Type]$ResultType
    )

    if ($null -eq $script:AsTaskOfT) {
        $script:AsTaskOfT = Get-AsTaskMethod -GenericArgumentCount 1 -ParameterCount 1
    }

    $taskMethod = $script:AsTaskOfT.MakeGenericMethod($ResultType)
    $task = $taskMethod.Invoke($null, @($Operation))
    $task.GetAwaiter().GetResult()
}

function Get-OcrEngine {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if ($null -ne $engine) {
        return $engine
    }

    $language = [Windows.Globalization.Language]::new("en-US")
    return [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
}

function Get-OcrText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ImagePath,

        [Parameter(Mandatory = $true)]
        $Engine
    )

    $storageFile = Await-AsyncOperation `
        -Operation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($ImagePath)) `
        -ResultType ([Windows.Storage.StorageFile])

    $stream = Await-AsyncOperation `
        -Operation ($storageFile.OpenReadAsync()) `
        -ResultType ([Windows.Storage.Streams.IRandomAccessStreamWithContentType])

    $decoder = Await-AsyncOperation `
        -Operation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) `
        -ResultType ([Windows.Graphics.Imaging.BitmapDecoder])

    $bitmap = Await-AsyncOperation `
        -Operation ($decoder.GetSoftwareBitmapAsync()) `
        -ResultType ([Windows.Graphics.Imaging.SoftwareBitmap])

    $ocrResult = Await-AsyncOperation `
        -Operation ($Engine.RecognizeAsync($bitmap)) `
        -ResultType ([Windows.Media.Ocr.OcrResult])

    return ($ocrResult.Text -replace "`r`n", "`n").Trim()
}

$engine = Get-OcrEngine
if ($null -eq $engine) {
    throw "Windows OCR engine is not available."
}

$inputPath = (Resolve-Path -LiteralPath $InputDir).Path
$files = Get-ChildItem -LiteralPath $inputPath -File | Sort-Object Name
$results = [ordered]@{}

foreach ($file in $files) {
    $results[$file.Name] = Get-OcrText -ImagePath $file.FullName -Engine $engine
}

$outputPath = [System.IO.Path]::GetFullPath($OutputJson)
$outputDir = Split-Path -Parent $outputPath
if (-not (Test-Path -LiteralPath $outputDir)) {
    New-Item -ItemType Directory -Path $outputDir | Out-Null
}

$results | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath $outputPath -Encoding UTF8
