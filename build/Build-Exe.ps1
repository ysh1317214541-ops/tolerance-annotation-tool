param(
    [string]$Version = '1.0.0.0'
)

$ErrorActionPreference = 'Stop'
$workspaceRoot = Split-Path $PSScriptRoot -Parent
$sourcePath = Join-Path $workspaceRoot '尺寸标注工具.ps1'
$configTemplatePath = Join-Path $workspaceRoot '尺寸标注工具_config.example.json'
$readmePath = Join-Path $PSScriptRoot '使用说明.txt'
$assetDirectory = Join-Path $PSScriptRoot 'assets'
$iconPath = Join-Path $assetDirectory '尺寸标注工具.ico'
$outputDirectory = Join-Path $workspaceRoot 'dist\尺寸标注工具-v1.0.0-win-x64'
$outputPath = Join-Path $outputDirectory '尺寸标注工具.exe'
$archivePath = Join-Path $workspaceRoot 'dist\尺寸标注工具-v1.0.0-win-x64.zip'

foreach ($requiredPath in @($sourcePath, $configTemplatePath, $readmePath)) {
    if (-not (Test-Path -LiteralPath $requiredPath -PathType Leaf)) {
        throw "缺少构建文件：$requiredPath"
    }
}

$installedModule = Get-Module -ListAvailable -Name ps2exe |
    Where-Object { $_.Version -eq [version]'1.0.18' } |
    Select-Object -First 1
if ($installedModule) {
    Import-Module ps2exe -RequiredVersion 1.0.18 -Force
} else {
    $moduleManifest = Get-ChildItem -LiteralPath (Join-Path $workspaceRoot '.tools') `
        -Filter 'ps2exe.psd1' -File -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match 'ps2exe-1\.0\.18' } |
        Select-Object -First 1
    if (-not $moduleManifest) {
        throw '未找到 PS2EXE 1.0.18。请先运行：Install-Module ps2exe -RequiredVersion 1.0.18 -Scope CurrentUser'
    }
    Import-Module $moduleManifest.FullName -Force
}

New-Item -ItemType Directory -Path $assetDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
foreach ($staleName in @(
    '尺寸标注工具.exe', '尺寸标注工具.exe.config', '尺寸标注工具_config.json',
    '尺寸标注工具_log.txt', '使用说明.txt', 'SHA256.txt'
)) {
    $stalePath = Join-Path $outputDirectory $staleName
    if (Test-Path -LiteralPath $stalePath -PathType Leaf) {
        Remove-Item -LiteralPath $stalePath -Force
    }
}

Add-Type -AssemblyName System.Drawing
if (-not ('NativeIconMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class NativeIconMethods {
    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    public static extern bool DestroyIcon(IntPtr handle);
}
'@
}

$bitmap = New-Object System.Drawing.Bitmap 256, 256, ([System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
$iconHandle = [IntPtr]::Zero
try {
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $graphics.Clear([System.Drawing.Color]::Transparent)

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $radius = 56
    $diameter = $radius * 2
    $path.AddArc(8, 8, $diameter, $diameter, 180, 90)
    $path.AddArc(248 - $diameter, 8, $diameter, $diameter, 270, 90)
    $path.AddArc(248 - $diameter, 248 - $diameter, $diameter, $diameter, 0, 90)
    $path.AddArc(8, 248 - $diameter, $diameter, $diameter, 90, 90)
    $path.CloseFigure()

    $background = New-Object System.Drawing.SolidBrush ([System.Drawing.ColorTranslator]::FromHtml('#74B7E8'))
    $foreground = New-Object System.Drawing.SolidBrush ([System.Drawing.ColorTranslator]::FromHtml('#172027'))
    $font = New-Object System.Drawing.Font 'Microsoft YaHei UI', 126, ([System.Drawing.FontStyle]::Bold), ([System.Drawing.GraphicsUnit]::Pixel)
    $format = New-Object System.Drawing.StringFormat
    $format.Alignment = [System.Drawing.StringAlignment]::Center
    $format.LineAlignment = [System.Drawing.StringAlignment]::Center
    try {
        $graphics.FillPath($background, $path)
        $graphics.DrawString('公', $font, $foreground, (New-Object System.Drawing.RectangleF 0, -2, 256, 256), $format)
    } finally {
        $format.Dispose(); $font.Dispose(); $foreground.Dispose(); $background.Dispose(); $path.Dispose()
    }

    $iconHandle = $bitmap.GetHicon()
    $icon = [System.Drawing.Icon]::FromHandle($iconHandle)
    $stream = [System.IO.File]::Create($iconPath)
    try { $icon.Save($stream) } finally { $stream.Dispose(); $icon.Dispose() }
} finally {
    if ($iconHandle -ne [IntPtr]::Zero) { [void][NativeIconMethods]::DestroyIcon($iconHandle) }
    $graphics.Dispose(); $bitmap.Dispose()
}

$compileParameters = @{
    inputFile = $sourcePath
    outputFile = $outputPath
    x64 = $true
    STA = $true
    noConsole = $true
    DPIAware = $true
    supportOS = $true
    longPaths = $true
    iconFile = $iconPath
    title = '尺寸标注工具'
    description = '工程尺寸与公差快速录入工具'
    product = '尺寸标注工具'
    version = $Version
    copyright = 'Copyright © 2026'
}
Invoke-ps2exe @compileParameters

if (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
    throw 'PS2EXE 未生成目标可执行文件。'
}

Copy-Item -LiteralPath $configTemplatePath -Destination (Join-Path $outputDirectory '尺寸标注工具_config.json') -Force
Copy-Item -LiteralPath $readmePath -Destination (Join-Path $outputDirectory '使用说明.txt') -Force

$hash = Get-FileHash -LiteralPath $outputPath -Algorithm SHA256
$checksumPath = Join-Path $outputDirectory 'SHA256.txt'
$checksumLine = "$($hash.Hash)`r`n"
[System.IO.File]::WriteAllText($checksumPath, $checksumLine, [System.Text.Encoding]::ASCII)
if (Test-Path -LiteralPath $archivePath -PathType Leaf) {
    Remove-Item -LiteralPath $archivePath -Force
}
Compress-Archive -Path (Join-Path $outputDirectory '*') -DestinationPath $archivePath -CompressionLevel Optimal
[pscustomobject]@{
    Output = $outputPath
    Archive = $archivePath
    Bytes = (Get-Item -LiteralPath $outputPath).Length
    Version = $Version
    SHA256 = $hash.Hash
}
