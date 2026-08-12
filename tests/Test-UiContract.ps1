param(
    [ValidateSet('Syntax','Chrome','Navigation','Prefixes','Feedback','Layout','PreviewFormat','PrefixSafety','TitleIcons','Packaging','All')]
    [string]$Check = 'All'
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$scriptFiles = @(Get-ChildItem -LiteralPath $root -Filter '*.ps1' -File)
if ($scriptFiles.Count -ne 1) {
    throw "Expected exactly one production .ps1 file, found $($scriptFiles.Count)"
}
$scriptPath = $scriptFiles[0].FullName
$source = Get-Content -Raw -LiteralPath $scriptPath
$failures = New-Object System.Collections.Generic.List[string]

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { [void]$failures.Add($Message) }
}

function Has([string]$Text) { return $source.Contains($Text) }

if ($Check -in @('Syntax','All')) {
    $tokens = $null
    $errors = $null
    [Management.Automation.Language.Parser]::ParseFile(
        $scriptPath, [ref]$tokens, [ref]$errors
    ) | Out-Null
    Assert-True ($errors.Count -eq 0) "PowerShell syntax errors: $($errors.Count)"
    $match = [regex]::Match(
        $source,
        '(?s)\[xml\]\$xaml\s*=\s*@"\r?\n(.*?)\r?\n"@'
    )
    Assert-True $match.Success 'XAML here-string not found'
    if ($match.Success) {
        try { [xml]$null = $match.Groups[1].Value }
        catch { [void]$failures.Add("XAML parse failed: $($_.Exception.Message)") }
    }
}

if ($Check -in @('Chrome','All')) {
    foreach ($required in @(
        'WindowStyle="None"', 'ResizeMode="CanResize"',
        'Width="580"', 'Height="680"', 'MinWidth="520"', 'MinHeight="600"',
        'WindowChrome.WindowChrome', 'Name="TitleBar"', 'Name="BtnPin"',
        'Name="BtnMinimize"', 'Name="BtnMaximize"', 'Name="BtnClose"'
    )) { Assert-True (Has $required) "Missing chrome contract: $required" }
    foreach ($handler in @(
        '$window.DragMove()', '$window.WindowState = "Minimized"',
        'Set-TopmostState', 'Toggle-MaximizeWindow', '$window.Close()'
    )) { Assert-True (Has $handler) "Missing chrome handler: $handler" }
    $dialogStart = $source.IndexOf('function Show-PrefixInputBox')
    $dialogEnd = $source.IndexOf('# ====== UI XAML ======', $dialogStart)
    $dialogBlock = if ($dialogStart -ge 0 -and $dialogEnd -gt $dialogStart) {
        $source.Substring($dialogStart, $dialogEnd - $dialogStart)
    } else { '' }
    Assert-True ($dialogBlock -match '\$wasTopmost') 'Prefix dialog does not preserve pin state'
    Assert-True ($dialogBlock -match '\$win\.Topmost\s*=\s*\$wasTopmost') 'Prefix dialog forces topmost after closing'
}

if ($Check -in @('Navigation','All')) {
    foreach ($name in @(
        'NavUpDown','NavSym','NavIT14','NavAngle','NavGDT','NavSettings',
        'PanelUpDown','PanelSym','PanelIT14','PanelAngle','PanelGDT','PanelSettings'
    )) { Assert-True (Has ('Name="' + $name + '"')) "Missing navigation control: $name" }
    Assert-True (Has 'function Switch-ToleranceMode') 'Switch-ToleranceMode missing'
    Assert-True (Has 'Style-NavigationButtons') 'Style-NavigationButtons missing'
}

if ($Check -in @('Prefixes','All')) {
    foreach ($name in @(
        'CommonPrefixPanel','PrefixManagementPanel','BtnAddPrefix',
        'BtnSavePrefixes','PrefixSaveStatus'
    )) { Assert-True (Has ('Name="' + $name + '"')) "Missing prefix control: $name" }
    Assert-True (Has 'function Refresh-CommonPrefixes') 'Refresh-CommonPrefixes missing'
    Assert-True (Has 'function Refresh-PrefixManagement') 'Refresh-PrefixManagement missing'
    $configFiles = @(Get-ChildItem -LiteralPath $root -Filter '*_config.json' -File)
    if ($configFiles.Count -eq 0) {
        $configFiles = @(Get-ChildItem -LiteralPath $root -Filter '*_config.example.json' -File)
    }
    Assert-True ($configFiles.Count -eq 1) "Expected one config or example config file, found $($configFiles.Count)"
    $config = if ($configFiles.Count -eq 1) {
        [System.IO.File]::ReadAllText(
            $configFiles[0].FullName,
            [System.Text.UTF8Encoding]::new($false, $true)
        ) | ConvertFrom-Json
    } else { $null }
    Assert-True ($null -ne $config) 'Existing config is no longer readable'
}

if ($Check -in @('Feedback','All')) {
    $errorStart = $source.IndexOf('function Show-WriteError')
    $errorEnd = $source.IndexOf('function Set-CellSuperSub', $errorStart)
    $errorBlock = if ($errorStart -ge 0 -and $errorEnd -gt $errorStart) {
        $source.Substring($errorStart, $errorEnd - $errorStart)
    } else { '' }
    Assert-True ($errorBlock -notmatch 'MessageBox') 'Show-WriteError remains blocking'
    Assert-True (Has 'Ctrl+Enter') 'Shortcut documentation marker missing'
    Assert-True (Has '$BtnWrite.RaiseEvent') 'Ctrl+Enter write handler missing'
    Assert-True (Has '$BtnClear.RaiseEvent') 'Escape clear handler missing'
}

if ($Check -in @('Layout','All')) {
    Assert-True (-not (Has 'ColumnDefinition Width="*" MinWidth="350"')) 'Right workspace still forces overflow'
    $panelStart = $source.IndexOf('<Grid Name="PanelUpDown">')
    $panelEnd = $source.IndexOf('<Grid Name="PanelSym"', $panelStart)
    $panelBlock = if ($panelStart -ge 0 -and $panelEnd -gt $panelStart) {
        $source.Substring($panelStart, $panelEnd - $panelStart)
    } else { '' }
    Assert-True ($panelBlock -match '<RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>') 'Up/down fields are not stacked responsively'
    Assert-True ($panelBlock -notmatch '<Grid.ColumnDefinitions><ColumnDefinition Width="\*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="\*"/>') 'Up/down fields still use overflowing side-by-side layout'
    Assert-True (Has 'Name="PreviewText"') 'PreviewText missing from visible preview surface'
}

if ($Check -in @('PreviewFormat','All')) {
    Assert-True (Has 'function Set-PlainPreview') 'Plain preview renderer missing'
    Assert-True (Has 'function Set-UpDownPreview') 'Up/down preview renderer missing'
    Assert-True (Has '[System.Windows.Documents.Run]') 'Preview does not render separate text runs'
    Assert-True (Has '[System.Windows.BaselineAlignment]::Superscript') 'Upper tolerance is not rendered as superscript'
    Assert-True (Has '[System.Windows.BaselineAlignment]::Subscript') 'Lower tolerance is not rendered as subscript'
    Assert-True (Has 'Set-UpDownPreview $base $upperText $lowerText') 'Up/down preview does not share Excel text segmentation'
}

if ($Check -in @('PrefixSafety','All')) {
    $highlightStart = $source.IndexOf('function Update-PrefixHighlight')
    $highlightEnd = $source.IndexOf('function Refresh-CommonPrefixes', $highlightStart)
    $highlightBlock = if ($highlightStart -ge 0 -and $highlightEnd -gt $highlightStart) {
        $source.Substring($highlightStart, $highlightEnd - $highlightStart)
    } else { '' }
    Assert-True ($highlightBlock -match '\$_\s+-is\s+\[System\.Windows\.Controls\.Button\]') 'Prefix highlighting still writes button-only properties to non-button children'
}

if ($Check -in @('TitleIcons','All')) {
    foreach ($required in @(
        '<Setter Property="Width" Value="44"/>',
        '<Setter Property="Height" Value="44"/>',
        '<Setter Property="Focusable" Value="False"/>',
        '<Setter Property="FocusVisualStyle" Value="{x:Null}"/>',
        'x:Key="TitleCloseButtonStyle"',
        'Name="PinIcon"', 'Name="MinimizeIcon"',
        'Name="MaximizeIcon"', 'Name="CloseIcon"',
        'Width="16" Height="16"', '#C42B1C'
    )) { Assert-True (Has $required) "Missing title icon contract: $required" }
    Assert-True (Has 'M5.25,2 L10.75,2') 'Pin icon is not the approved needle shape'
    Assert-True (Has '$PinIcon.Fill =') 'Pin fill does not reflect topmost state'
    Assert-True (Has '$PinIcon.Stroke =') 'Pin outline does not reflect topmost state'
    Assert-True (Has '$MaximizeIcon.Data = [System.Windows.Media.Geometry]::Parse') 'Maximize icon does not switch to restore geometry'
    Assert-True (-not (Has '$BtnMaximize.Content =')) 'Maximize state still uses inconsistent font glyphs'
}

if ($Check -in @('Packaging','All')) {
    Assert-True (Has '$script:appRoot =') 'Application root abstraction missing'
    Assert-True (Has 'Get-Variable -Name ScriptRoot') 'Compiled EXE root is not detected'
    Assert-True ($source -match '\$script:logPath\s*=\s*Join-Path \$script:appRoot') 'EXE log path is not based on its directory'
    Assert-True ($source -match '\$script:configPath\s*=\s*Join-Path \$script:appRoot') 'EXE config path is not based on its directory'
    Assert-True ($source -notmatch '\$script:logPath\s*=\s*Join-Path \$PSScriptRoot') 'Log path still depends directly on PSScriptRoot'
    Assert-True ($source -notmatch '\$script:configPath\s*=\s*Join-Path \$PSScriptRoot') 'Config path still depends directly on PSScriptRoot'
    Assert-True ($source -match 'ReadAllText\(\$script:configPath') 'Config loading is not explicitly UTF-8 safe on Windows PowerShell 5.1'
    Assert-True ($source -notmatch '\$loaded\s*=\s*Get-Content\s+\$script:configPath') 'Config loading still uses the Windows PowerShell default code page'
    Assert-True ($source -notmatch '(?m)^\$MainValue\.Focus\(\)\s*$') 'Bare startup output would trigger a PS2EXE GUI message box'
    $buildScriptPath = Join-Path $root 'build\Build-Exe.ps1'
    Assert-True (Test-Path -LiteralPath $buildScriptPath) 'EXE build script missing'
    if (Test-Path -LiteralPath $buildScriptPath) {
        $buildSource = Get-Content -Raw -LiteralPath $buildScriptPath -Encoding UTF8
        Assert-True ($buildSource -match 'Get-Module\s+-ListAvailable\s+-Name\s+ps2exe') 'Public build does not support an installed PS2EXE module'
        Assert-True ($buildSource -match 'RequiredVersion\s+1\.0\.18') 'Public build does not document the required PS2EXE version'
        Assert-True ($buildSource.Contains("`$configTemplatePath = Join-Path `$workspaceRoot '尺寸标注工具_config.example.json'")) 'Release build does not use the blank configuration template'
        Assert-True (-not $buildSource.Contains("`$configPath = Join-Path `$workspaceRoot '尺寸标注工具_config.json'")) 'Release build still packages local user configuration'
    }
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Error $_ }
    exit 1
}
Write-Output "PASS: $Check"
