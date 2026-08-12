Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, Microsoft.VisualBasic

# 脚本模式使用 $PSScriptRoot；PS2EXE 模式使用编译器提供的 $ScriptRoot。
# 两种模式都把配置与日志放在程序所在目录，便于直接复制整个文件夹使用。
$compiledRoot = Get-Variable -Name ScriptRoot -ValueOnly -ErrorAction SilentlyContinue
$script:appRoot = if (-not [string]::IsNullOrWhiteSpace($compiledRoot)) {
    $compiledRoot
} elseif (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    $PSScriptRoot
} else {
    [AppDomain]::CurrentDomain.BaseDirectory
}

# ====== 稳健的 Excel/WPS COM 获取（跨 PS 5.1 / PS 7 通用） ======
# 背景：
#   1) [Runtime.InteropServices.Marshal]::GetActiveObject 在 PS 7 上会抛
#      PlatformNotSupportedException；在 PS 5.1 上也常因 ROT 未注册而失败。
#   2) 用户可能使用 WPS 表格（ProgID 为 Ket.Application / Kwps.Application），
#      不是微软 Excel。
#   3) 因此这里通过 P/Invoke 调 ole32/oleaut32 自行查询运行中的 COM 对象，
#      并按顺序尝试多个 ProgID。
$comHelperSource = @"
using System;
using System.Runtime.InteropServices;

public static class ActiveComObject {
    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progID, out Guid clsid);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    [return: MarshalAs(UnmanagedType.IUnknown)]
    private static extern object GetActiveObject(ref Guid rclsid, IntPtr pvReserved);

    public static object TryGet(string progId) {
        Guid clsid;
        int hr = CLSIDFromProgID(progId, out clsid);
        if (hr != 0) return null;
        try {
            return GetActiveObject(ref clsid, IntPtr.Zero);
        } catch {
            return null;
        }
    }
}
"@
if (-not ([System.Management.Automation.PSTypeName]'ActiveComObject').Type) {
    try { Add-Type -TypeDefinition $comHelperSource -ErrorAction Stop } catch { }
}

# ====== 日志（追加写入，便于事后排查） ======
$script:logPath = Join-Path $script:appRoot "尺寸标注工具_log.txt"
function Write-ToolLog {
    param([string]$Message)
    try {
        $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Message
        Add-Content -Path $script:logPath -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch { }
}
Write-ToolLog "==== 启动 尺寸标注工具  PS版本=$($PSVersionTable.PSVersion) ===="

# ====== 按顺序尝试获取正在运行的 Excel / WPS ======
function Get-SpreadsheetApp {
    $progIds = @("Excel.Application", "Ket.Application", "KET.Application", "Kwps.Application", "WPS.Application")
    foreach ($prog in $progIds) {
        # 方法 A：自定义 P/Invoke 帮助器（PS 5.1 与 PS 7 都可用）
        try {
            $obj = [ActiveComObject]::TryGet($prog)
            if ($obj) {
                Write-ToolLog "ActiveComObject.TryGet 成功: $prog"
                return @{ App = $obj; ProgId = $prog }
            }
        } catch {
            Write-ToolLog "ActiveComObject.TryGet($prog) 异常: $($_.Exception.Message)"
        }
        # 方法 B：传统 Marshal.GetActiveObject（仅 PS 5.1）
        try {
            $obj = [Runtime.InteropServices.Marshal]::GetActiveObject($prog)
            if ($obj) {
                Write-ToolLog "Marshal.GetActiveObject 成功: $prog"
                return @{ App = $obj; ProgId = $prog }
            }
        } catch {
            # PS 7 上首次会抛 PlatformNotSupported，忽略
        }
    }
    Write-ToolLog "所有 ProgID 均获取失败"
    return $null
}

# ====== 公差数据表 ======
$script:it14Table = @(
    @{Max=3;IT=250}, @{Max=6;IT=300}, @{Max=10;IT=360},
    @{Max=18;IT=430}, @{Max=30;IT=520}, @{Max=50;IT=620},
    @{Max=80;IT=740}, @{Max=120;IT=870}, @{Max=180;IT=1000},
    @{Max=250;IT=1150}, @{Max=315;IT=1300}, @{Max=400;IT=1400},
    @{Max=500;IT=1550}, @{Max=630;IT=1750}, @{Max=800;IT=2000},
    @{Max=1000;IT=2300}, @{Max=1250;IT=2600}, @{Max=1600;IT=3100},
    @{Max=2000;IT=3700}, @{Max=2500;IT=4400}, @{Max=3150;IT=5400}
)

$script:angleTable = @(
    @{Max=10;Tol="1°30''"},
    @{Max=50;Tol="1°"},
    @{Max=120;Tol="0°30''"},
    @{Max=400;Tol="0°15''"},
    @{Max=1e9;Tol="0°10''"}
)

function Get-IT14Half($sizeMM) {
    $s = [double]$sizeMM
    foreach ($row in $script:it14Table) {
        if ($s -le $row.Max) { return [math]::Round($row.IT / 2.0, 0) / 1000.0 }
    }
    $last = $script:it14Table[-1]
    return [math]::Round($last.IT / 2.0, 0) / 1000.0
}

function Get-AngleTol($sideMM) {
    $s = [double]$sideMM
    foreach ($row in $script:angleTable) {
        if ($s -le $row.Max) { return $row.Tol }
    }
    return $script:angleTable[-1].Tol
}

# ====== 状态变量 ======
$script:selectedPrefix = "Φ"
$script:upperSign = "+"
$script:lowerSign = "−"
$script:tolMode = "UpDown"
$script:configPath = Join-Path $script:appRoot "尺寸标注工具_config.json"

# 加载自定义前缀
$script:customPrefixes = @()
$script:prefixesDirty = $false
if (Test-Path $script:configPath) {
    try {
        $configJson = [System.IO.File]::ReadAllText(
            $script:configPath,
            [System.Text.UTF8Encoding]::new($false, $true)
        )
        $loaded = $configJson | ConvertFrom-Json -ErrorAction Stop
        if ($null -eq $loaded) {
            $script:customPrefixes = @()
        } elseif ($loaded -is [array]) {
            $script:customPrefixes = @($loaded | ForEach-Object { $_.ToString() })
        } else {
            $script:customPrefixes = @($loaded.ToString())
        }
    } catch {
        $script:customPrefixes = @()
    }
}

function Show-PrefixInputBox {
    param(
        [string]$Prompt,
        [string]$Title,
        [string]$Default = ""
    )
    $win = $script:mainWindow
    $wasTopmost = if ($win) { $win.Topmost } else { $false }
    if ($win) { $win.Topmost = $false }
    try {
        return [Microsoft.VisualBasic.Interaction]::InputBox($Prompt, $Title, $Default)
    } finally {
        if ($win) {
            $win.Topmost = $wasTopmost
            $win.Activate() | Out-Null
        }
    }
}

# ====== UI XAML ======
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:shell="clr-namespace:System.Windows.Shell;assembly=PresentationFramework"
        Title="尺寸标注工具" Width="580" Height="680"
        MinWidth="520" MinHeight="600"
        WindowStyle="None" ResizeMode="CanResize"
        ShowInTaskbar="True" Background="#22282D" Foreground="#F2F4F6"
        FontFamily="Microsoft YaHei UI" Topmost="True">
  <shell:WindowChrome.WindowChrome>
    <shell:WindowChrome CaptionHeight="44" ResizeBorderThickness="7"
                        CornerRadius="12" GlassFrameThickness="0"
                        UseAeroCaptionButtons="False"/>
  </shell:WindowChrome.WindowChrome>

  <Window.Resources>
    <SolidColorBrush x:Key="TitleBrush" Color="#1B2025"/>
    <SolidColorBrush x:Key="BaseBrush" Color="#22282D"/>
    <SolidColorBrush x:Key="RailBrush" Color="#192026"/>
    <SolidColorBrush x:Key="DisplayBrush" Color="#172027"/>
    <SolidColorBrush x:Key="SurfaceBrush" Color="#2D363E"/>
    <SolidColorBrush x:Key="SurfaceHoverBrush" Color="#36424B"/>
    <SolidColorBrush x:Key="LineBrush" Color="#3E4A54"/>
    <SolidColorBrush x:Key="AccentBrush" Color="#74B7E8"/>
    <SolidColorBrush x:Key="TextBrush" Color="#F2F4F6"/>
    <SolidColorBrush x:Key="MutedBrush" Color="#9199A1"/>

    <Style x:Key="LabelStyle" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{StaticResource MutedBrush}"/>
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="Margin" Value="0,0,0,5"/>
    </Style>
    <Style x:Key="InputStyle" TargetType="TextBox">
      <Setter Property="Height" Value="38"/>
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="Padding" Value="10,6"/>
      <Setter Property="Foreground" Value="{StaticResource TextBrush}"/>
      <Setter Property="Background" Value="{StaticResource SurfaceBrush}"/>
      <Setter Property="BorderBrush" Value="{StaticResource LineBrush}"/>
      <Setter Property="CaretBrush" Value="{StaticResource AccentBrush}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
    </Style>
    <Style x:Key="SurfaceButtonStyle" TargetType="Button">
      <Setter Property="Height" Value="38"/>
      <Setter Property="Padding" Value="10,5"/>
      <Setter Property="Foreground" Value="#DCE1E5"/>
      <Setter Property="Background" Value="{StaticResource SurfaceBrush}"/>
      <Setter Property="BorderBrush" Value="{StaticResource LineBrush}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="ButtonBorder" Background="{TemplateBinding Background}"
                    BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="ButtonBorder" Property="Background" Value="{StaticResource SurfaceHoverBrush}"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="ButtonBorder" Property="Opacity" Value="0.78"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="ButtonBorder" Property="BorderBrush" Value="{StaticResource AccentBrush}"/>
                <Setter TargetName="ButtonBorder" Property="BorderThickness" Value="2"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="NavButtonStyle" TargetType="Button" BasedOn="{StaticResource SurfaceButtonStyle}">
      <Setter Property="Height" Value="44"/>
      <Setter Property="Margin" Value="0,0,0,6"/>
      <Setter Property="HorizontalContentAlignment" Value="Left"/>
      <Setter Property="Padding" Value="14,0"/>
      <Setter Property="Background" Value="{StaticResource RailBrush}"/>
      <Setter Property="BorderThickness" Value="0"/>
    </Style>
    <Style x:Key="TitleButtonStyle" TargetType="Button">
      <Setter Property="Width" Value="44"/>
      <Setter Property="Height" Value="44"/>
      <Setter Property="Padding" Value="0"/>
      <Setter Property="Foreground" Value="#C7D0D7"/>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border Background="{TemplateBinding Background}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"
                                SnapsToDevicePixels="True"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Background" Value="#293A46"/>
        </Trigger>
        <Trigger Property="IsPressed" Value="True">
          <Setter Property="Background" Value="#355266"/>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="TitleCloseButtonStyle" TargetType="Button" BasedOn="{StaticResource TitleButtonStyle}">
      <Style.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter Property="Background" Value="#C42B1C"/>
          <Setter Property="Foreground" Value="#FFFFFF"/>
        </Trigger>
        <Trigger Property="IsPressed" Value="True">
          <Setter Property="Background" Value="#9F2118"/>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="PrimaryButtonStyle" TargetType="Button" BasedOn="{StaticResource SurfaceButtonStyle}">
      <Setter Property="Background" Value="{StaticResource AccentBrush}"/>
      <Setter Property="BorderBrush" Value="{StaticResource AccentBrush}"/>
      <Setter Property="Foreground" Value="#172027"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
  </Window.Resources>

  <Border Name="WindowFrame" Background="{StaticResource BaseBrush}"
          BorderBrush="{StaticResource LineBrush}" BorderThickness="1" CornerRadius="12">
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="44"/>
        <RowDefinition Height="*"/>
      </Grid.RowDefinitions>

      <Grid Name="TitleBar" Grid.Row="0" Background="{StaticResource TitleBrush}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="44"/>
          <ColumnDefinition Width="44"/>
          <ColumnDefinition Width="44"/>
          <ColumnDefinition Width="44"/>
        </Grid.ColumnDefinitions>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="14,0,0,0">
          <Border Width="22" Height="22" CornerRadius="5" Background="{StaticResource AccentBrush}">
            <TextBlock Text="公" Foreground="#172027" FontWeight="Bold" FontSize="11"
                       HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <TextBlock Text="尺寸标注工具" FontSize="13" FontWeight="SemiBold"
                     Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <Button Grid.Column="1" Name="BtnPin" ToolTip="取消置顶"
                Style="{StaticResource TitleButtonStyle}"
                shell:WindowChrome.IsHitTestVisibleInChrome="True">
          <Viewbox Width="16" Height="16" Stretch="Uniform">
            <Grid Width="16" Height="16">
              <Path Name="PinIcon"
                    Data="M5.25,2 L10.75,2 L10.75,3.25 L9.75,4.25 L9.75,8 L12.5,10.5 L12.5,11.5 L8.75,11.5 L8.75,15 L7.25,15 L7.25,11.5 L3.5,11.5 L3.5,10.5 L6.25,8 L6.25,4.25 L5.25,3.25 Z"
                    Fill="Transparent" Stroke="#9199A1" StrokeThickness="1.15"
                    StrokeLineJoin="Round" SnapsToDevicePixels="True"/>
            </Grid>
          </Viewbox>
        </Button>
        <Button Grid.Column="2" Name="BtnMinimize" ToolTip="最小化"
                Style="{StaticResource TitleButtonStyle}"
                shell:WindowChrome.IsHitTestVisibleInChrome="True">
          <Viewbox Width="16" Height="16" Stretch="Uniform">
            <Grid Width="16" Height="16">
              <Path Name="MinimizeIcon" Data="M3,8 L13,8" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"
                    StrokeThickness="1.25" StrokeStartLineCap="Square" StrokeEndLineCap="Square"/>
            </Grid>
          </Viewbox>
        </Button>
        <Button Grid.Column="3" Name="BtnMaximize" ToolTip="最大化"
                Style="{StaticResource TitleButtonStyle}"
                shell:WindowChrome.IsHitTestVisibleInChrome="True">
          <Viewbox Width="16" Height="16" Stretch="Uniform">
            <Grid Width="16" Height="16">
              <Path Name="MaximizeIcon" Data="M3.5,3.5 L12.5,3.5 L12.5,12.5 L3.5,12.5 Z"
                    Fill="Transparent" Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"
                    StrokeThickness="1.15" StrokeLineJoin="Miter"/>
            </Grid>
          </Viewbox>
        </Button>
        <Button Grid.Column="4" Name="BtnClose" ToolTip="关闭"
                Style="{StaticResource TitleCloseButtonStyle}"
                shell:WindowChrome.IsHitTestVisibleInChrome="True">
          <Viewbox Width="16" Height="16" Stretch="Uniform">
            <Grid Width="16" Height="16">
              <Path Name="CloseIcon" Data="M4,4 L12,12 M12,4 L4,12"
                    Stroke="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"
                    StrokeThickness="1.25" StrokeStartLineCap="Square" StrokeEndLineCap="Square"/>
            </Grid>
          </Viewbox>
        </Button>
      </Grid>

      <Grid Grid.Row="1" Margin="12">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="112"/>
          <ColumnDefinition Width="12"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <Border Grid.Column="0" Background="{StaticResource RailBrush}" CornerRadius="9" Padding="7">
          <Grid>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="*"/>
              <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <StackPanel Grid.Row="0" Margin="7,8,7,14">
              <TextBlock Text="精密录入台" FontWeight="SemiBold" FontSize="14"/>
              <TextBlock Text="TOLERANCE DESK" Foreground="{StaticResource MutedBrush}"
                         FontFamily="Segoe UI" FontSize="8" Margin="0,3,0,0"/>
            </StackPanel>
            <StackPanel Grid.Row="1" Name="NavigationPanel">
              <Button Name="NavUpDown" Tag="UpDown" Content="上下差" Style="{StaticResource NavButtonStyle}"/>
              <Button Name="NavSym" Tag="Sym" Content="± 对称" Style="{StaticResource NavButtonStyle}"/>
              <Button Name="NavIT14" Tag="IT14" Content="IT14" Style="{StaticResource NavButtonStyle}"/>
              <Button Name="NavAngle" Tag="Angle" Content="角度" Style="{StaticResource NavButtonStyle}"/>
              <Button Name="NavGDT" Tag="GDT" Content="形位" Style="{StaticResource NavButtonStyle}"/>
            </StackPanel>
            <Button Grid.Row="2" Name="NavSettings" Tag="Settings" Content="设置"
                    Style="{StaticResource NavButtonStyle}" Margin="0"/>
          </Grid>
        </Border>

        <Grid Grid.Column="2">
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>

          <Grid Grid.Row="0">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel>
              <TextBlock Name="PageTitle" Text="上下差" FontSize="20" FontWeight="SemiBold"/>
              <TextBlock Name="PageSubtitle" Text="输入公称尺寸及上下偏差"
                         Foreground="{StaticResource MutedBrush}" FontSize="11" Margin="0,3,0,0"/>
            </StackPanel>
            <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
              <Ellipse Width="7" Height="7" Fill="#7FD1AE" Margin="0,0,6,0"/>
              <TextBlock Text="已就绪" Foreground="#7FD1AE" FontSize="11"/>
            </StackPanel>
          </Grid>

          <Border Grid.Row="1" Name="PreviewSurface" Background="{StaticResource DisplayBrush}"
                  BorderBrush="#DDE4E9" BorderThickness="2" CornerRadius="7"
                  MinHeight="92" Margin="0,12,0,12" Padding="14">
            <Grid>
              <TextBlock Text="实时预览" Foreground="{StaticResource MutedBrush}" FontSize="10"
                         HorizontalAlignment="Right" VerticalAlignment="Top"/>
              <TextBlock Name="PreviewText" Text="输入数值后在此预览" FontSize="27"
                         Foreground="#68737C" TextWrapping="Wrap"
                         HorizontalAlignment="Right" VerticalAlignment="Center"/>
            </Grid>
          </Border>

          <ScrollViewer Grid.Row="2" VerticalScrollBarVisibility="Auto"
                        HorizontalScrollBarVisibility="Disabled" Padding="0,0,6,0">
            <StackPanel>
              <StackPanel Name="InputSection">
                <TextBlock Name="MainValueLabel" Text="公称尺寸" Style="{StaticResource LabelStyle}"/>
                <TextBox Name="MainValue" Style="{StaticResource InputStyle}" FontSize="18" Height="44"
                         Margin="0,0,0,12"/>
              </StackPanel>

              <Grid Name="PanelUpDown">
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                  <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <TextBlock Grid.Row="0" Text="上公差（上标）" Style="{StaticResource LabelStyle}"/>
                <Grid Grid.Row="1" Margin="0,0,0,10">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                  <StackPanel Name="UpperSignPanel" Orientation="Horizontal" Margin="0,0,5,0"/>
                  <TextBox Grid.Column="1" Name="UpperVal" Style="{StaticResource InputStyle}"/>
                </Grid>
                <TextBlock Grid.Row="2" Text="下公差（下标）" Style="{StaticResource LabelStyle}"/>
                <Grid Grid.Row="3">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                  <StackPanel Name="LowerSignPanel" Orientation="Horizontal" Margin="0,0,5,0"/>
                  <TextBox Grid.Column="1" Name="LowerVal" Style="{StaticResource InputStyle}"/>
                </Grid>
              </Grid>

              <Grid Name="PanelSym" Visibility="Collapsed">
                <Grid.ColumnDefinitions><ColumnDefinition Width="48"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <Border Background="{StaticResource RailBrush}" CornerRadius="6" Margin="0,0,8,0">
                  <TextBlock Text="±" FontSize="20" Foreground="{StaticResource AccentBrush}"
                             HorizontalAlignment="Center" VerticalAlignment="Center"/>
                </Border>
                <TextBox Grid.Column="1" Name="SymVal" Style="{StaticResource InputStyle}"/>
              </Grid>

              <Border Name="PanelIT14" Visibility="Collapsed" Background="{StaticResource RailBrush}"
                      CornerRadius="7" Padding="12">
                <StackPanel>
                  <TextBlock Text="GB/T 1800.1-2009 · IT14级 · ±1/2△"
                             Foreground="{StaticResource MutedBrush}" FontSize="11"/>
                  <TextBlock Name="IT14Result" Text="——" FontSize="22" Foreground="#7FD1AE"
                             FontWeight="SemiBold" Margin="0,8,0,0"/>
                </StackPanel>
              </Border>

              <Grid Name="PanelAngle" Visibility="Collapsed">
                <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                <TextBlock Text="短边长度（mm）" Style="{StaticResource LabelStyle}"/>
                <Grid Grid.Row="1">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="12"/><ColumnDefinition Width="1.15*"/></Grid.ColumnDefinitions>
                  <TextBox Name="AngleSide" Style="{StaticResource InputStyle}"/>
                  <Border Grid.Column="2" Background="{StaticResource RailBrush}" CornerRadius="6" Padding="10,5">
                    <StackPanel>
                      <TextBlock Text="GB/T 1804-2000 · C级" Foreground="{StaticResource MutedBrush}" FontSize="9"/>
                      <TextBlock Name="AngleResult" Text="——" FontSize="17" Foreground="#7FD1AE" FontWeight="SemiBold"/>
                    </StackPanel>
                  </Border>
                </Grid>
              </Grid>

              <Grid Name="PanelGDT" Visibility="Collapsed">
                <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                <TextBlock Text="基准 / 后缀" Style="{StaticResource LabelStyle}"/>
                <TextBox Grid.Row="1" Name="SuffixVal" Style="{StaticResource InputStyle}"/>
              </Grid>

              <Grid Name="PanelSettings" Visibility="Collapsed">
                <Grid.RowDefinitions>
                  <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                  <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <TextBlock Text="自定义前缀" FontSize="14" FontWeight="SemiBold" Margin="0,0,0,4"/>
                <TextBlock Grid.Row="1" Text="右键自定义符号可修改或删除；保存后下次启动继续使用。"
                           Foreground="{StaticResource MutedBrush}" FontSize="10" Margin="0,0,0,10" TextWrapping="Wrap"/>
                <WrapPanel Grid.Row="2" Name="PrefixManagementPanel" Margin="0,0,0,6"/>
                <Grid Grid.Row="3">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                  <Button Name="BtnAddPrefix" Content="新增前缀" MinWidth="90" Style="{StaticResource SurfaceButtonStyle}" Margin="0,0,8,0"/>
                  <Button Grid.Column="1" Name="BtnSavePrefixes" Content="保存设置" MinWidth="90" Style="{StaticResource PrimaryButtonStyle}"/>
                  <TextBlock Grid.Column="2" Name="PrefixSaveStatus" Text="" Foreground="{StaticResource MutedBrush}"
                             FontSize="10" Margin="10,0,0,0" VerticalAlignment="Center" TextWrapping="Wrap"/>
                </Grid>
              </Grid>

              <StackPanel Name="CommonPrefixSection" Margin="0,16,0,0">
                <TextBlock Text="常用前缀" Style="{StaticResource LabelStyle}"/>
                <WrapPanel Name="CommonPrefixPanel"/>
              </StackPanel>
            </StackPanel>
          </ScrollViewer>

          <TextBlock Grid.Row="3" Name="StatusText" Text="已就绪" FontSize="11"
                     Margin="0,8" Foreground="{StaticResource MutedBrush}" TextTrimming="CharacterEllipsis"/>

          <Grid Grid.Row="4" Name="ActionBar">
            <Grid.ColumnDefinitions><ColumnDefinition Width="1.6*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="0.72*"/></Grid.ColumnDefinitions>
            <Button Name="BtnWrite" Content="写入 Excel" Height="44" Style="{StaticResource PrimaryButtonStyle}" Margin="0,0,6,0"/>
            <Button Grid.Column="1" Name="BtnCopy" Content="复制" Height="44" Style="{StaticResource SurfaceButtonStyle}" Margin="0,0,6,0"/>
            <Button Grid.Column="2" Name="BtnClear" Content="清空" Height="44" Style="{StaticResource SurfaceButtonStyle}"/>
          </Grid>
        </Grid>
      </Grid>
    </Grid>
  </Border>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
$script:mainWindow = $window

# ====== 控件绑定 ======
$TitleBar       = $window.FindName("TitleBar")
$WindowFrame    = $window.FindName("WindowFrame")
$BtnPin         = $window.FindName("BtnPin")
$PinIcon        = $window.FindName("PinIcon")
$BtnMinimize    = $window.FindName("BtnMinimize")
$BtnMaximize    = $window.FindName("BtnMaximize")
$MaximizeIcon   = $window.FindName("MaximizeIcon")
$BtnClose       = $window.FindName("BtnClose")
$NavigationPanel = $window.FindName("NavigationPanel")
$NavUpDown      = $window.FindName("NavUpDown")
$NavSym         = $window.FindName("NavSym")
$NavIT14        = $window.FindName("NavIT14")
$NavAngle       = $window.FindName("NavAngle")
$NavGDT         = $window.FindName("NavGDT")
$NavSettings    = $window.FindName("NavSettings")
$PageTitle      = $window.FindName("PageTitle")
$PageSubtitle   = $window.FindName("PageSubtitle")
$PreviewSurface = $window.FindName("PreviewSurface")
$InputSection   = $window.FindName("InputSection")
$MainValueLabel = $window.FindName("MainValueLabel")
$MainValue      = $window.FindName("MainValue")
$UpperVal       = $window.FindName("UpperVal")
$LowerVal       = $window.FindName("LowerVal")
$SymVal         = $window.FindName("SymVal")
$SuffixVal      = $window.FindName("SuffixVal")
$UpperSignPanel = $window.FindName("UpperSignPanel")
$LowerSignPanel = $window.FindName("LowerSignPanel")
$PreviewText    = $window.FindName("PreviewText")
$StatusText     = $window.FindName("StatusText")
$CommonPrefixSection = $window.FindName("CommonPrefixSection")
$CommonPrefixPanel = $window.FindName("CommonPrefixPanel")
$PrefixManagementPanel = $window.FindName("PrefixManagementPanel")
$BtnAddPrefix   = $window.FindName("BtnAddPrefix")
$BtnSavePrefixes = $window.FindName("BtnSavePrefixes")
$PrefixSaveStatus = $window.FindName("PrefixSaveStatus")
$BtnWrite       = $window.FindName("BtnWrite")
$BtnCopy        = $window.FindName("BtnCopy")
$BtnClear       = $window.FindName("BtnClear")
$PanelUpDown    = $window.FindName("PanelUpDown")
$PanelSym       = $window.FindName("PanelSym")
$PanelIT14      = $window.FindName("PanelIT14")
$PanelAngle     = $window.FindName("PanelAngle")
$PanelGDT       = $window.FindName("PanelGDT")
$PanelSettings  = $window.FindName("PanelSettings")
$IT14Result     = $window.FindName("IT14Result")
$AngleSide      = $window.FindName("AngleSide")
$AngleResult    = $window.FindName("AngleResult")
$ActionBar      = $window.FindName("ActionBar")

# ====== 公共工具函数 ======
function Highlight-OneInPanel($panel, $activeBtn) {
    foreach ($child in $panel.Children) {
        $child.Background = "#2D363E"
        $child.BorderBrush = "#3E4A54"
    }
    $activeBtn.Background = "#36566D"
    $activeBtn.BorderBrush = "#74B7E8"
}

function Set-ModePanelVisibility($mode) {
    $PanelUpDown.Visibility = if ($mode -eq "UpDown") { "Visible" } else { "Collapsed" }
    $PanelSym.Visibility    = if ($mode -eq "Sym")    { "Visible" } else { "Collapsed" }
    $PanelIT14.Visibility   = if ($mode -eq "IT14")   { "Visible" } else { "Collapsed" }
    $PanelAngle.Visibility  = if ($mode -eq "Angle")  { "Visible" } else { "Collapsed" }
    $PanelGDT.Visibility    = if ($mode -eq "GDT")    { "Visible" } else { "Collapsed" }
    $PanelSettings.Visibility = if ($mode -eq "Settings") { "Visible" } else { "Collapsed" }
}

function Style-NavigationButtons($tag) {
    foreach ($btn in @($NavUpDown, $NavSym, $NavIT14, $NavAngle, $NavGDT, $NavSettings)) {
        if ($btn.Tag -eq $tag) {
            $btn.Background = "#74B7E8"
            $btn.BorderBrush = "#74B7E8"
            $btn.Foreground = "#172027"
            $btn.FontWeight = "SemiBold"
        } else {
            $btn.Background = "#192026"
            $btn.BorderBrush = "#192026"
            $btn.Foreground = "#B7BEC5"
            $btn.FontWeight = "Normal"
        }
    }
}

# ====== 自定义标题栏 ======
function Set-TopmostState([bool]$Enabled) {
    $window.Topmost = $Enabled
    $PinIcon.Fill = if ($Enabled) { "#74B7E8" } else { "Transparent" }
    $PinIcon.Stroke = if ($Enabled) { "#B8DDF5" } else { "#9199A1" }
    $BtnPin.ToolTip = if ($Enabled) { "取消置顶" } else { "置顶窗口" }
}

function Toggle-MaximizeWindow {
    if ($window.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $window.WindowState = [System.Windows.WindowState]::Normal
    } else {
        $window.WindowState = [System.Windows.WindowState]::Maximized
    }
}

$TitleBar.Add_MouseLeftButtonDown({
    if ($_.ClickCount -eq 2) {
        Toggle-MaximizeWindow
        return
    }
    if ($window.WindowState -eq [System.Windows.WindowState]::Normal) {
        $window.DragMove()
    }
})
$BtnPin.Add_Click({ Set-TopmostState (-not $window.Topmost) })
$BtnMinimize.Add_Click({ $window.WindowState = "Minimized" })
$BtnMaximize.Add_Click({ Toggle-MaximizeWindow })
$BtnClose.Add_Click({ $window.Close() })
$window.Add_StateChanged({
    $isMaximized = $window.WindowState -eq [System.Windows.WindowState]::Maximized
    $geometry = if ($isMaximized) {
        "M5,3.5 L12.5,3.5 L12.5,11 L10.5,11 M3.5,5 L11,5 L11,12.5 L3.5,12.5 Z"
    } else {
        "M3.5,3.5 L12.5,3.5 L12.5,12.5 L3.5,12.5 Z"
    }
    $MaximizeIcon.Data = [System.Windows.Media.Geometry]::Parse($geometry)
    $BtnMaximize.ToolTip = if ($isMaximized) { "还原" } else { "最大化" }
    $WindowFrame.CornerRadius = New-Object System.Windows.CornerRadius($(if ($isMaximized) { 0 } else { 12 }))
})
Set-TopmostState $true

function Get-CustomPrefixesJson {
    param([string[]]$Items)
    if ($Items.Count -eq 0) { return "[]" }
    if ($Items.Count -eq 1) {
        return "[" + (ConvertTo-Json -InputObject $Items[0] -Compress) + "]"
    }
    return (ConvertTo-Json -InputObject $Items -Compress)
}

function Sync-CustomPrefixesFromUI {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($child in $PrefixManagementPanel.Children) {
        if ($child.Tag -eq "CustomPrefix") {
            $sym = $child.Content.ToString().Trim()
            if ($sym -and -not $list.Contains($sym)) {
                [void]$list.Add($sym)
            }
        }
    }
    $script:customPrefixes = @($list)
}

function Update-SavePrefixesButton {
    if ($null -eq $BtnSavePrefixes) { return }
    if ($script:prefixesDirty) {
        $BtnSavePrefixes.Content = "保存设置 *"
        $BtnSavePrefixes.Foreground = "#172027"
        $BtnSavePrefixes.Background = "#E0AD58"
        $BtnSavePrefixes.BorderBrush = "#E0AD58"
    } else {
        $BtnSavePrefixes.Content = "保存设置"
        $BtnSavePrefixes.Foreground = "#172027"
        $BtnSavePrefixes.Background = "#74B7E8"
        $BtnSavePrefixes.BorderBrush = "#74B7E8"
    }
}

function Mark-PrefixesDirty {
    $script:prefixesDirty = $true
    Update-SavePrefixesButton
    if ($PrefixSaveStatus) {
        $PrefixSaveStatus.Text = "有未保存的修改"
        $PrefixSaveStatus.Foreground = "#E0AD58"
    }
    if ($script:tolMode -eq "Settings") {
        $StatusText.Text = "自定义前缀有未保存的修改"
        $StatusText.Foreground = "#E0AD58"
    }
}

function Save-CustomPrefixes {
    Sync-CustomPrefixesFromUI
    try {
        $dir = Split-Path $script:configPath -Parent
        if ($dir -and -not (Test-Path $dir)) {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        }
        $json = Get-CustomPrefixesJson $script:customPrefixes
        $tmpPath = "$script:configPath.tmp"
        [System.IO.File]::WriteAllText($tmpPath, $json, [System.Text.UTF8Encoding]::new($false))
        Move-Item -Path $tmpPath -Destination $script:configPath -Force

        $verifyRaw = [System.IO.File]::ReadAllText($script:configPath)
        if ($verifyRaw -ne $json) {
            throw "写入校验失败"
        }

        $script:prefixesDirty = $false
        Update-SavePrefixesButton

        if ($script:customPrefixes.Count -gt 0) {
            $names = $script:customPrefixes -join "、"
            $msg = "已保存 $($script:customPrefixes.Count) 个自定义前缀：$names"
        } else {
            $msg = "已保存（当前无自定义前缀）"
        }
        if ($PrefixSaveStatus) {
            $PrefixSaveStatus.Text = $msg
            $PrefixSaveStatus.Foreground = "#7FD1AE"
        }
        $StatusText.Text = "设置已保存"
        $StatusText.Foreground = "#7FD1AE"
        return $true
    } catch {
        if ($PrefixSaveStatus) {
            $PrefixSaveStatus.Text = "保存失败：$($_.Exception.Message)"
            $PrefixSaveStatus.Foreground = "#E47F86"
        }
        $StatusText.Text = "设置保存失败，请检查配置文件权限"
        $StatusText.Foreground = "#E47F86"
        return $false
    }
}

$script:dimensionPrefixes = @("无", "Φ", "M", "□", "R", "SR", "C", "SΦ")
$script:gdtPrefixes = @("//", "⟂", "⌭", "◎", "⌖", "∠")
$script:maxCommonCustomPrefixes = 4

function Test-PrefixExists([string]$Symbol, [string]$Except = "") {
    if ($Symbol -eq $Except) { return $false }
    if ($script:dimensionPrefixes -contains $Symbol) { return $true }
    if ($script:gdtPrefixes -contains $Symbol) { return $true }
    return @($script:customPrefixes | Where-Object { $_ -eq $Symbol -and $_ -ne $Except }).Count -gt 0
}

function Add-PrefixContextMenu($btn, $sym) {
    $menu = New-Object System.Windows.Controls.ContextMenu

    $editItem = New-Object System.Windows.Controls.MenuItem
    $editItem.Header = "修改"
    $editItem.Tag = $btn
    $editItem.Add_Click({
        param($sender, $e)
        $targetBtn = [System.Windows.Controls.Button]$sender.Tag
        if ($null -eq $targetBtn) { return }
        $oldSym = $targetBtn.Content.ToString()
        $newSym = Show-PrefixInputBox "修改前缀符号" "修改" $oldSym
        if ([string]::IsNullOrWhiteSpace($newSym)) { return }
        $newSym = $newSym.Trim()
        if ($newSym -eq $oldSym) { return }
        if (Test-PrefixExists $newSym $oldSym) {
            $PrefixSaveStatus.Text = "该前缀已存在"
            $PrefixSaveStatus.Foreground = "#E47F86"
            return
        }
        $idx = [array]::IndexOf([string[]]$script:customPrefixes, $oldSym)
        if ($idx -ge 0) { $script:customPrefixes[$idx] = $newSym }
        if ($script:selectedPrefix -eq $oldSym) {
            $script:selectedPrefix = $newSym
        }
        Refresh-PrefixManagement
        Refresh-CommonPrefixes
        Update-PrefixHighlight $newSym
        Update-Preview
        Mark-PrefixesDirty
    })
    $menu.Items.Add($editItem) | Out-Null

    $delItem = New-Object System.Windows.Controls.MenuItem
    $delItem.Header = "删除"
    $delItem.Tag = $btn
    $delItem.Add_Click({
        param($sender, $e)
        $targetBtn = [System.Windows.Controls.Button]$sender.Tag
        if ($null -eq $targetBtn) { return }
        $symToRemove = $targetBtn.Content.ToString()
        $script:customPrefixes = @($script:customPrefixes | Where-Object { $_ -ne $symToRemove })
        if ($script:selectedPrefix -eq $symToRemove) {
            $script:selectedPrefix = "Φ"
        }
        Refresh-PrefixManagement
        Refresh-CommonPrefixes
        Update-PrefixHighlight ($script:selectedPrefix -replace '\|Φ$', '')
        Update-Preview
        Mark-PrefixesDirty
    })
    $menu.Items.Add($delItem) | Out-Null

    $btn.ContextMenu = $menu
}

function New-PrefixButton([string]$Symbol, [bool]$ForManagement, [bool]$IsCustom) {
    $button = New-Object System.Windows.Controls.Button
    $button.Tag = if ($IsCustom) { "CustomPrefix" } else { "BuiltInPrefix" }
    $button.Content = $Symbol
    $button.ToolTip = $Symbol
    $button.MinWidth = 42
    $button.Height = 34
    $button.FontSize = if ($Symbol -eq "无") { 11 } else { 14 }
    $button.FontWeight = "Medium"
    $button.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
    $button.Padding = New-Object System.Windows.Thickness(8, 0, 8, 0)
    $button.BorderThickness = New-Object System.Windows.Thickness(1)
    $button.Cursor = "Hand"
    $button.Background = "#2D363E"
    $button.BorderBrush = "#3E4A54"
    $button.Foreground = "#DCE1E5"
    $button.Add_Click({
        $raw = $this.ToolTip.ToString()
        if ($raw -eq "无") {
            $script:selectedPrefix = ""
        } elseif ($script:gdtPrefixes -contains $raw) {
            $script:selectedPrefix = "$raw|Φ"
        } else {
            $script:selectedPrefix = $raw
        }
        Update-PrefixHighlight $raw
        Update-Preview
    })
    if ($ForManagement -and $IsCustom) {
        Add-PrefixContextMenu $button $Symbol
    }
    return $button
}

function Update-PrefixHighlight($targetToolTip) {
    foreach ($panel in @($CommonPrefixPanel, $PrefixManagementPanel)) {
        $buttons = @($panel.Children | Where-Object {
            $_ -is [System.Windows.Controls.Button]
        })
        foreach ($child in $buttons) {
            $child.Background = "#2D363E"
            $child.BorderBrush = "#3E4A54"
            $child.Foreground = "#DCE1E5"
        }
        $found = $buttons | Where-Object { $_.ToolTip -eq $targetToolTip }
        foreach ($button in @($found)) {
            $button.Background = "#36566D"
            $button.BorderBrush = "#74B7E8"
            $button.Foreground = "#F2F4F6"
        }
    }
}

function Refresh-CommonPrefixes {
    $CommonPrefixPanel.Children.Clear()
    $baseItems = if ($script:tolMode -eq "GDT") { $script:gdtPrefixes } else { $script:dimensionPrefixes }
    $items = @($baseItems) + @($script:customPrefixes | Select-Object -First $script:maxCommonCustomPrefixes)
    foreach ($symbol in $items) {
        $isCustom = $script:customPrefixes -contains $symbol
        [void]$CommonPrefixPanel.Children.Add((New-PrefixButton $symbol $false $isCustom))
    }
    $selectedTip = if (-not $script:selectedPrefix) { "无" } else { $script:selectedPrefix -replace '\|Φ$', '' }
    Update-PrefixHighlight $selectedTip
}

function Refresh-PrefixManagement {
    $PrefixManagementPanel.Children.Clear()
    if ($script:customPrefixes.Count -eq 0) {
        $empty = New-Object System.Windows.Controls.TextBlock
        $empty.Text = "暂无自定义前缀"
        $empty.Foreground = "#9199A1"
        $empty.FontSize = 11
        $empty.Margin = New-Object System.Windows.Thickness(0, 6, 0, 8)
        [void]$PrefixManagementPanel.Children.Add($empty)
        return
    }
    foreach ($symbol in $script:customPrefixes) {
        [void]$PrefixManagementPanel.Children.Add((New-PrefixButton $symbol $true $true))
    }
}

$BtnAddPrefix.Add_Click({
    $sym = Show-PrefixInputBox "输入自定义前缀符号" "自定义" ""
    if ([string]::IsNullOrWhiteSpace($sym)) { return }
    $sym = $sym.Trim()
    if (Test-PrefixExists $sym) {
        $PrefixSaveStatus.Text = "该前缀已存在"
        $PrefixSaveStatus.Foreground = "#E47F86"
        return
    }
    $script:customPrefixes += $sym
    Refresh-PrefixManagement
    Refresh-CommonPrefixes
    Mark-PrefixesDirty
})

$BtnSavePrefixes.Add_Click({
    [void](Save-CustomPrefixes)
})
Refresh-CommonPrefixes
Refresh-PrefixManagement
Update-SavePrefixesButton

# ====== 上下公差符号按钮（互斥） ======
function New-SignButton($text, $panel, $handler, $isActive, $fgColor) {
    $btn = New-Object System.Windows.Controls.Button
    $btn.Content = $text
    $btn.Width = 34
    $btn.Height = 32
    $btn.FontSize = if ($text -eq "无") { 11 } else { 15 }
    $btn.FontWeight = "Medium"
    $btn.Cursor = "Hand"
    $btn.Foreground = $fgColor
    $btn.Margin = New-Object System.Windows.Thickness(0, 0, 3, 0)
    $btn.BorderThickness = New-Object System.Windows.Thickness(1)
    if ($isActive) {
        $btn.Background = "#3b4b6b"
        $btn.BorderBrush = "#5b7fcc"
    } else {
        $btn.Background = "#2a2d35"
        $btn.BorderBrush = "#353840"
    }
    $btn.Add_Click($handler)
    $panel.Children.Add($btn) | Out-Null
    return $btn
}

# 上公差：+  −  无
$btnUpPlus  = New-SignButton "+"  $UpperSignPanel { $script:upperSign = "+";  Highlight-OneInPanel $UpperSignPanel $btnUpPlus;  Update-Preview } $true  "#7FD1AE"
$btnUpMinus = New-SignButton "−"  $UpperSignPanel { $script:upperSign = "−";  Highlight-OneInPanel $UpperSignPanel $btnUpMinus; Update-Preview } $false "#7FD1AE"
$btnUpNone  = New-SignButton "无" $UpperSignPanel { $script:upperSign = "无"; Highlight-OneInPanel $UpperSignPanel $btnUpNone;  Update-Preview } $false "#7e818a"

# 下公差：−  +  无
$btnLoMinus = New-SignButton "−"  $LowerSignPanel { $script:lowerSign = "−";  Highlight-OneInPanel $LowerSignPanel $btnLoMinus; Update-Preview } $true  "#E47F86"
$btnLoPlus  = New-SignButton "+"  $LowerSignPanel { $script:lowerSign = "+";  Highlight-OneInPanel $LowerSignPanel $btnLoPlus;  Update-Preview } $false "#E47F86"
$btnLoNone  = New-SignButton "无" $LowerSignPanel { $script:lowerSign = "无"; Highlight-OneInPanel $LowerSignPanel $btnLoNone;  Update-Preview } $false "#7e818a"

# ====== 左侧模式导航 ======
function Switch-ToleranceMode([string]$mode) {
    $script:tolMode = $mode
    Style-NavigationButtons $mode
    Set-ModePanelVisibility $mode

    $isSettings = $mode -eq "Settings"
    $InputSection.Visibility = if ($isSettings) { "Collapsed" } else { "Visible" }
    $PreviewSurface.Visibility = if ($isSettings) { "Collapsed" } else { "Visible" }
    $CommonPrefixSection.Visibility = if ($isSettings) { "Collapsed" } else { "Visible" }
    $ActionBar.Visibility = if ($isSettings) { "Collapsed" } else { "Visible" }

    $titles = @{
        UpDown   = @("上下差", "输入公称尺寸及上下偏差")
        Sym      = @("± 对称", "输入公称尺寸及对称公差")
        IT14     = @("IT14 查询", "GB/T 1800.1-2009 · IT14级")
        Angle    = @("角度公差", "GB/T 1804-2000 · C级")
        GDT      = @("形位公差", "组合形位符号、公差值和基准")
        Settings = @("前缀设置", "新增、修改、删除并保存自定义前缀")
    }
    $PageTitle.Text = $titles[$mode][0]
    $PageSubtitle.Text = $titles[$mode][1]
    $MainValueLabel.Text = if ($mode -eq "Angle") { "角度值" } elseif ($mode -eq "GDT") { "公差值" } else { "公称尺寸" }

    if ($mode -eq "GDT" -and $script:selectedPrefix -notmatch '\|Φ$') {
        $script:selectedPrefix = "//|Φ"
    } elseif ($mode -ne "GDT" -and $script:selectedPrefix -match '\|Φ$') {
        $script:selectedPrefix = "Φ"
    }

    if (Get-Command Refresh-CommonPrefixes -ErrorAction SilentlyContinue) {
        Refresh-CommonPrefixes
    }
    if (Get-Command Refresh-PrefixManagement -ErrorAction SilentlyContinue) {
        Refresh-PrefixManagement
    }
    if (-not $isSettings) {
        Update-PrefixHighlight ($script:selectedPrefix -replace '\|Φ$', '')
        Update-AngleResult
        Update-Preview
        $StatusText.Text = "已就绪"
        $StatusText.Foreground = "#9199A1"
    } else {
        $StatusText.Text = if ($script:prefixesDirty) { "自定义前缀有未保存的修改" } else { "可在此管理自定义前缀" }
        $StatusText.Foreground = if ($script:prefixesDirty) { "#E0AD58" } else { "#9199A1" }
    }
}

$NavUpDown.Add_Click({ Switch-ToleranceMode "UpDown" })
$NavSym.Add_Click({ Switch-ToleranceMode "Sym" })
$NavIT14.Add_Click({ Switch-ToleranceMode "IT14" })
$NavAngle.Add_Click({ Switch-ToleranceMode "Angle" })
$NavGDT.Add_Click({ Switch-ToleranceMode "GDT" })
$NavSettings.Add_Click({ Switch-ToleranceMode "Settings" })

# ====== IT14 实时查询 ======
$MainValue.Add_TextChanged({
    if ($script:tolMode -eq "IT14") {
        $v = $MainValue.Text.Trim()
        if ($v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $IT14Result.Text = "± $($half.ToString("0.###")) mm"
            $IT14Result.Foreground = "#7FD1AE"
            $IT14Result.FontSize = 20
        } else {
            $IT14Result.Text = "输入有效数值后自动查询"
            $IT14Result.Foreground = "#68737C"
            $IT14Result.FontSize = 14
        }
    }
    Update-Preview
})

# ====== 角度实时查询 ======
function Update-AngleResult {
    $v = $MainValue.Text.Trim()
    $as = $AngleSide.Text.Trim()
    if (-not $v) {
        $AngleResult.Text = "——"
        return
    }
    if ($v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
        $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
        $tol = Get-AngleTol ([double]$as)
        $AngleResult.Text = "± $tol"
        $AngleResult.Foreground = "#7FD1AE"
        $AngleResult.FontSize = 18
    } elseif (-not $as) {
        $AngleResult.Text = "请输入短边长度"
        $AngleResult.Foreground = "#68737C"
        $AngleResult.FontSize = 14
    } else {
        $AngleResult.Text = "请输入有效数值"
        $AngleResult.Foreground = "#68737C"
        $AngleResult.FontSize = 14
    }
}

$AngleSide.Add_TextChanged({
    Update-AngleResult
    Update-Preview
})

# ====== 预览 ======
function Set-PlainPreview {
    param(
        [string]$Text,
        [bool]$IsPlaceholder = $false
    )

    $PreviewText.Inlines.Clear()
    $run = [System.Windows.Documents.Run]::new($Text)
    $run.BaselineAlignment = [System.Windows.BaselineAlignment]::Baseline
    [void]$PreviewText.Inlines.Add($run)
    $PreviewText.Foreground = if ($IsPlaceholder) { "#68737C" } else { "#f0f1f2" }
}

function Set-UpDownPreview {
    param(
        [string]$BaseText,
        [string]$UpperText,
        [string]$LowerText
    )

    $PreviewText.Inlines.Clear()

    if ($BaseText) {
        $baseRun = [System.Windows.Documents.Run]::new($BaseText)
        $baseRun.BaselineAlignment = [System.Windows.BaselineAlignment]::Baseline
        [void]$PreviewText.Inlines.Add($baseRun)
    }
    if ($UpperText) {
        $upperRun = [System.Windows.Documents.Run]::new($UpperText)
        $upperRun.FontSize = 16
        $upperRun.BaselineAlignment = [System.Windows.BaselineAlignment]::Superscript
        [void]$PreviewText.Inlines.Add($upperRun)
    }
    if ($LowerText) {
        $lowerRun = [System.Windows.Documents.Run]::new($LowerText)
        $lowerRun.FontSize = 16
        $lowerRun.BaselineAlignment = [System.Windows.BaselineAlignment]::Subscript
        [void]$PreviewText.Inlines.Add($lowerRun)
    }

    $PreviewText.Foreground = "#f0f1f2"
}

function Update-Preview {
    $v = $MainValue.Text.Trim()
    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()

    if ($script:tolMode -eq "GDT") {
        if (-not $v) {
            Set-PlainPreview "输入公差值后在此预览" $true
            return
        }
        $t = $base
        if ($sf) { $t += "|$sf" }
        Set-PlainPreview $t
        return
    }

    if ($script:tolMode -eq "Angle") {
        $as = $AngleSide.Text.Trim()
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
            $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
            $tol = Get-AngleTol ([double]$as)
            $t = "$v°±$tol"
        } elseif (-not $v) {
            $t = "输入数值和短边长度后在此预览"
        } else {
            $t = "请完善数值和短边长度"
        }
        Set-PlainPreview $t
        return
    }

    if ($script:tolMode -eq "IT14") {
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $t = "$base±$($half.ToString("0.###"))"
        } elseif (-not $v) {
            $t = "输入数值后自动查询公差"
        } else {
            $t = "请输入有效数值"
        }
        Set-PlainPreview $t
        return
    }

    if ($script:tolMode -eq "Sym") {
        $st = $SymVal.Text.Trim()
        if (-not $v -and -not $st) {
            Set-PlainPreview "输入数值后在此预览" $true
        } else {
            $t = if ($st) { "$base±$st" } else { $base }
            Set-PlainPreview $t
        }
        return
    }

    # 上下标模式
    $ut = $UpperVal.Text.Trim()
    $lt = $LowerVal.Text.Trim()
    if (-not $v -and -not $ut -and -not $lt) {
        Set-PlainPreview "输入数值后在此预览" $true
        return
    }
    $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
    $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }
    if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
        $t = "$base±$ut"
        Set-PlainPreview $t
    } else {
        $upperText = if ($ut) { "$us$ut" } else { "" }
        $lowerText = if ($lt) { "$ls$lt" } else { "" }
        Set-UpDownPreview $base $upperText $lowerText
    }
}

$UpperVal.Add_TextChanged({ Update-Preview })
$LowerVal.Add_TextChanged({ Update-Preview })
$SymVal.Add_TextChanged({ Update-Preview })
$SuffixVal.Add_TextChanged({ Update-Preview })

# ====== 写入 Excel ======

# 在底部状态区显示错误，不打断连续录入流程
function Show-WriteError {
    param([string]$Message, [string]$Detail = "")
    $StatusText.Text = $Message
    $StatusText.Foreground = "#E47F86"
    Write-ToolLog "写入失败: $Message  $Detail"
}

# 安全设置上下标（WPS 与 Excel API 均支持 Characters()，但少数情况可能异常，捕获后忽略）
function Set-CellSuperSub {
    param($Cell, [int]$Start, [int]$Length, [bool]$IsSuper)
    if ($Length -le 0) { return }
    try {
        if ($IsSuper) {
            $Cell.Characters($Start, $Length).Font.Superscript = $true
        } else {
            $Cell.Characters($Start, $Length).Font.Subscript = $true
        }
    } catch {
        Write-ToolLog "Characters 格式设置失败(忽略): $($_.Exception.Message)"
    }
}

# 获取单元格的完整位置描述：工作簿名!工作表名!地址（用于日志与成功提示）
function Get-CellFullLocation {
    param($Cell)
    try {
        $wb = $Cell.Worksheet.Parent.Name
        $ws = $Cell.Worksheet.Name
        $addr = $Cell.Address($false, $false)  # 相对地址，如 I5
        return "$wb!$ws!$addr"
    } catch {
        try { return $Cell.Address() } catch { return "<未知>" }
    }
}

# 统一的单元格写入入口：负责设置文本 + 清除已有上下标 + 记录日志
function Write-CellText {
    param($Cell, [string]$Text)
    # 优先用 Value（WPS 与 Excel 都支持，比 Value2 更通用）
    try { $Cell.Value = $Text } catch { $Cell.Value2 = $Text }
    try {
        $Cell.Characters().Font.Superscript = $false
        $Cell.Characters().Font.Subscript = $false
    } catch { }
    Write-ToolLog "已写入 $(Get-CellFullLocation $Cell): $Text"
}

$BtnWrite.Add_Click({
    $v = $MainValue.Text.Trim()
    if (-not $v) {
        $StatusText.Text = "请先输入尺寸数值"
        $StatusText.Foreground = "#E47F86"
        return
    }
    $StatusText.Text = "正在写入..."
    $StatusText.Foreground = "#74B7E8"

    # ---- 1. 拿到运行中的 Excel 或 WPS ----
    $spreadsheet = $null
    try {
        $spreadsheet = Get-SpreadsheetApp
    } catch {
        Write-ToolLog "Get-SpreadsheetApp 异常: $($_.Exception.Message)"
    }
    if ($null -eq $spreadsheet) {
        Show-WriteError "未检测到已打开的 Excel 或 WPS 表格" `
            "请确认：`n1) 已打开 Excel / WPS 表格并至少有一个工作簿`n2) Excel 与本工具以相同用户权限运行（例：都不是管理员，或都是管理员）`n3) 未使用 Microsoft Store 版 Office（该版本 COM 自动化受限）"
        return
    }
    $excel = $spreadsheet.App
    $appKind = $spreadsheet.ProgId

    # ---- 2. 关键：检查连接到的实例是否可见（防止写到"隐形"后台进程） ----
    $isVisible = $true
    $wbNames = @()
    $wbCount = 0
    try {
        $isVisible = [bool]$excel.Visible
        $wbCount = $excel.Workbooks.Count
        for ($i = 1; $i -le $wbCount; $i++) { $wbNames += $excel.Workbooks.Item($i).Name }
        Write-ToolLog "连接到的实例: ProgId=$appKind  Visible=$isVisible  工作簿数=$wbCount"
        Write-ToolLog "工作簿列表: $($wbNames -join ' | ')"
        Write-ToolLog "ActiveWorkbook: $($excel.ActiveWorkbook.Name)  ActiveSheet: $($excel.ActiveSheet.Name)"
    } catch {
        Write-ToolLog "枚举工作簿异常: $($_.Exception.Message)"
    }

    # 如果连接到了隐藏实例，强制显示出来（让用户看到"鬼进程"是啥）
    if (-not $isVisible) {
        Write-ToolLog "警告：连接到的 $appKind 实例不可见！尝试强制显示…"
        try {
            $excel.Visible = $true
            $excel.WindowState = -4137  # xlMaximized
        } catch {
            Write-ToolLog "强制显示失败: $($_.Exception.Message)"
        }
        Show-WriteError "检测到隐藏的 $appKind 后台进程" `
            "本工具连接到的不是你当前看到的窗口，而是一个后台隐藏的 $appKind 进程（这就是为什么写入'成功'但你看不到数据的原因）。`n`n已尝试把它显示出来。请：`n1) 关闭那个多出来的窗口`n2) 或者：打开任务管理器(Ctrl+Shift+Esc) 结束所有 EXCEL.EXE 与 wps.exe 进程后重试`n3) 然后重新打开你的目标工作簿再点写入"
        return
    }

    $cell = $null
    try {
        $cell = $excel.ActiveCell
    } catch {
        Write-ToolLog "读取 ActiveCell 异常: $($_.Exception.Message)"
    }
    if ($null -eq $cell) {
        Show-WriteError "未选中单元格" "请先在 $appKind 中点击一个单元格，再回到本工具点击【写入】按钮。"
        return
    }
    $cellLoc = Get-CellFullLocation $cell

    # ---- 3. 组装文本 ----
    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()

    try {
        # --- 形位公差 ---
        if ($script:tolMode -eq "GDT") {
            $t = $base
            if ($sf) { $t += "|$sf" }
            Write-CellText $cell $t
            $StatusText.Text = "已写入 $cellLoc : $t"
            $StatusText.Foreground = "#7FD1AE"
            return
        }

        # --- 角度公差 ---
        if ($script:tolMode -eq "Angle") {
            $as = $AngleSide.Text.Trim()
            if (-not $as -or -not ($as -match '^[\d.]+$') -or -not [double]::TryParse($as, [ref]$null) -or [double]$as -le 0) {
                $StatusText.Text = "请输入有效短边长度"
                $StatusText.Foreground = "#E47F86"
                return
            }
            $tol = Get-AngleTol ([double]$as)
            $t = "$v°±$tol"
            Write-CellText $cell $t
            $StatusText.Text = "已写入 $cellLoc : $t"
            $StatusText.Foreground = "#7FD1AE"
            return
        }

        # --- IT14 ---
        if ($script:tolMode -eq "IT14") {
            if (-not ($v -match '^[\d.]+$') -or [double]$v -le 0) {
                $StatusText.Text = "请输入有效数值"
                $StatusText.Foreground = "#E47F86"
                return
            }
            $half = Get-IT14Half ([double]$v)
            $t = "$base±$($half.ToString("0.###"))"
            Write-CellText $cell $t
            $StatusText.Text = "已写入 $cellLoc : $t"
            $StatusText.Foreground = "#7FD1AE"
            return
        }

        # --- ± 输入 ---
        if ($script:tolMode -eq "Sym") {
            $st = $SymVal.Text.Trim()
            $t = if ($st) { "$base±$st" } else { $base }
            Write-CellText $cell $t
            $StatusText.Text = "已写入 $cellLoc : $t"
            $StatusText.Foreground = "#7FD1AE"
            return
        }

        # --- 上下标 ---
        $ut = $UpperVal.Text.Trim()
        $lt = $LowerVal.Text.Trim()
        $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
        $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }

        # 对称公差自动合并为 ±
        if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
            $t = "$base±$ut"
            Write-CellText $cell $t
            $StatusText.Text = "已写入 $cellLoc : $t"
            $StatusText.Foreground = "#7FD1AE"
            return
        }

        $upperText = if ($ut) { "$us$ut" } else { "" }
        $lowerText = if ($lt) { "$ls$lt" } else { "" }
        $t = $base + $upperText + $lowerText
        Write-CellText $cell $t
        Set-CellSuperSub $cell ($base.Length + 1) $upperText.Length $true
        Set-CellSuperSub $cell ($base.Length + $upperText.Length + 1) $lowerText.Length $false
        $StatusText.Text = "已写入 $cellLoc : $t"
        $StatusText.Foreground = "#7FD1AE"
    } catch {
        # 写入过程中的所有异常都在这里兜底：例如单元格处于编辑态、工作表被保护、公式冲突等
        $msg = $_.Exception.Message
        $detail = "COM 目标：$appKind`n异常类型：$($_.Exception.GetType().FullName)`n可能原因：`n • 单元格正处于编辑状态（Excel 中按 Esc 退出编辑再试）`n • 当前工作表被保护`n • 目标单元格是合并区域的非左上格"
        Show-WriteError "写入单元格失败：$msg" $detail
    }
})

# ====== 复制 ======
$BtnCopy.Add_Click({
    $v = $MainValue.Text.Trim()
    if (-not $v) {
        $StatusText.Text = "请先输入尺寸数值"
        $StatusText.Foreground = "#E47F86"
        return
    }
    $pfx = if ($script:selectedPrefix -eq "无") { "" } else { $script:selectedPrefix }
    $base = $pfx + $v
    $sf = $SuffixVal.Text.Trim()
    $text = ""

    if ($script:tolMode -eq "GDT") {
        $text = $base
        if ($sf) { $text += "|$sf" }
    } elseif ($script:tolMode -eq "Angle") {
        $as = $AngleSide.Text.Trim()
        if ($v -and $v -match '^[\d.]+$' -and [double]::TryParse($v, [ref]$null) -and
            $as -match '^[\d.]+$' -and [double]::TryParse($as, [ref]$null) -and [double]$as -gt 0) {
            $tol = Get-AngleTol ([double]$as)
            $text = "$v°±$tol"
        } else {
            $text = "$v°"
        }
    } elseif ($script:tolMode -eq "IT14") {
        if ($v -match '^[\d.]+$' -and [double]$v -gt 0) {
            $half = Get-IT14Half ([double]$v)
            $text = "$base±$($half.ToString("0.###"))"
        } else {
            $text = $base
        }
    } elseif ($script:tolMode -eq "Sym") {
        $st = $SymVal.Text.Trim()
        $text = if ($st) { "$base±$st" } else { $base }
    } else {
        $ut = $UpperVal.Text.Trim()
        $lt = $LowerVal.Text.Trim()
        $us = if ($script:upperSign -eq "无") { "" } else { $script:upperSign }
        $ls = if ($script:lowerSign -eq "无") { "" } else { $script:lowerSign }
        if ($ut -and $lt -and $us -eq "+" -and $ls -eq "−" -and $ut -eq $lt) {
            $text = "$base±$ut"
        } else {
            $text = $base
            if ($ut) { $text += "$us$ut" }
            if ($lt) { $text += "$ls$lt" }
        }
    }
    [System.Windows.Forms.Clipboard]::SetText($text)
    $StatusText.Text = "已复制到剪贴板"
    $StatusText.Foreground = "#7FD1AE"
})

# ====== 清空 ======
$BtnClear.Add_Click({
    $MainValue.Text = ""
    $UpperVal.Text = ""
    $LowerVal.Text = ""
    $SymVal.Text = ""
    $SuffixVal.Text = ""
    $AngleSide.Text = ""
    $IT14Result.Text = "——"
    $IT14Result.FontSize = 20
    $IT14Result.Foreground = "#7FD1AE"
    $AngleResult.Text = "——"
    $AngleResult.FontSize = 18
    $AngleResult.Foreground = "#7FD1AE"
    $script:upperSign = "+"
    $script:lowerSign = "−"
    Highlight-OneInPanel $UpperSignPanel $btnUpPlus
    Highlight-OneInPanel $LowerSignPanel $btnLoMinus
    $script:tolMode = "UpDown"
    $script:selectedPrefix = "Φ"
    Switch-ToleranceMode "UpDown"
    Set-PlainPreview "输入数值后在此预览" $true
    $StatusText.Text = ""
    $MainValue.Focus()
})

# ====== 快捷键 ======
# Ctrl+Enter: 写入当前标注
# Esc: 清空并恢复默认上下差模式
$window.Add_KeyDown({
    if ($_.Key -eq "Enter" -and [System.Windows.Input.Keyboard]::Modifiers -eq "Control") {
        $BtnWrite.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
    }
    if ($_.Key -eq "Escape") {
        $BtnClear.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Button]::ClickEvent)))
    }
})

$window.Add_ContentRendered({
    Switch-ToleranceMode "UpDown"
    $MainValue.Focus() | Out-Null
})

$MainValue.Focus() | Out-Null
if (-not [System.Windows.Application]::Current) {
    $app = New-Object System.Windows.Application
} else {
    $app = [System.Windows.Application]::Current
}
$null = $app.Run($window)
