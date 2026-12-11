<#
  Office Custom Installer v2.1 - window (WPF). Start with "Office Custom Installer.exe".
  Installs Microsoft Office with only the apps you pick, using Microsoft's Office Deployment Tool
  (setup.exe /configure <configuration.xml>), or removes Office (Uninstall tab, engine office-remove.ps1).
  setup.exe is NOT included: on first use it is downloaded from Microsoft (Microsoft's licence terms
  are shown), checked for Microsoft's signature and kept in C:\ProgramData\OfficeCustomInstaller\odt.
  Source: an Office ISO / IMG (mounted for you), a folder or drive, or a download from Microsoft.
  The last settings are kept in C:\ProgramData\OfficeCustomInstaller\configuration.xml (loaded on start).
  Testing only: -WorkDir folder (instead of ProgramData)  -NoInstall (shows the command, runs nothing)
                -AutoTestLog file  -SelfTestShot file.png  -Theme Light|Dark  -ShowAbout  -Demo
                -StartPage Uninstall  -TestUninstall  -FakeOffice folder  -OdtTest  -OdtPageUrl url
#>
param([string]$WorkDir = '', [switch]$NoInstall, [string]$AutoTestLog = '', [string]$SelfTestShot = '', [string]$Theme = '', [switch]$ShowAbout, [switch]$ShowDropdown, [string]$StartPage = '', [switch]$TestUninstall, [string]$FakeOffice = '', [switch]$Demo, [switch]$OdtTest, [string]$OdtPageUrl = '')
$ErrorActionPreference = 'Stop'
$AppVersion = '2.1'
$testing = $NoInstall -or $AutoTestLog -or $SelfTestShot

if (-not $testing) {
  $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  if (-not $isAdmin) {
    try { Start-Process powershell.exe -Verb RunAs -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"") } catch { }
    return
  }
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
if (-not ('OfficeCustomInstaller.WinTheme' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'native.cs') }   # built into the .exe already

# ---------------------------------------------------------------- files
$OdtExe = ''     # found / downloaded on first use (Get-Odt)
if (-not $WorkDir) { $WorkDir = Join-Path $env:ProgramData 'OfficeCustomInstaller' }
$PcName = $(if ($Demo) { 'OFFICE-PC' } else { $env:COMPUTERNAME })
$ConfigFile = Join-Path $WorkDir 'configuration.xml'
$LogDir = Join-Path $WorkDir 'logs'
$IsoFile = Join-Path $WorkDir 'last-disk-image.txt'
$settingsFile = Join-Path $env:APPDATA 'OfficeCustomInstaller\settings.json'

$sysDark = $false
try { $sysDark = ((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction Stop).AppsUseLightTheme -eq 0) } catch { }
$cfg = [pscustomobject]@{ Theme = $(if ($sysDark) { 'Dark' } else { 'Light' }) }
try { if (-not $testing -and (Test-Path $settingsFile)) { $j = Get-Content $settingsFile -Raw | ConvertFrom-Json; if ($j.Theme) { $cfg.Theme = $j.Theme } } } catch { }
if ($Theme) { $cfg.Theme = $Theme }
function Save-Settings { if ($testing) { return }; try { New-Item -ItemType Directory -Force (Split-Path $settingsFile) | Out-Null; $cfg | ConvertTo-Json | Out-File $settingsFile -Encoding utf8 } catch { } }

# ---------------------------------------------------------------- choices
$Sources = @(
  [pscustomobject]@{ Id = 'Iso'; Icon = [char]0xE958; Title = 'Disk image'; Desc = 'An Office .iso or .img file. Mounted for you.' }
  [pscustomobject]@{ Id = 'Folder'; Icon = [char]0xE8B7; Title = 'Folder or drive'; Desc = 'An extracted copy, DVD or mounted drive.' }
  [pscustomobject]@{ Id = 'Online'; Icon = [char]0xE753; Title = 'Download'; Desc = 'Straight from Microsoft. Needs internet.' }
)
$Products = @(
  [pscustomobject]@{ Id = 'O365ProPlusRetail'; Name = 'Microsoft 365 Apps for enterprise'; Note = 'Subscription. Sign in to activate.' }
  [pscustomobject]@{ Id = 'O365BusinessRetail'; Name = 'Microsoft 365 Apps for business'; Note = 'Subscription. Sign in to activate.' }
  [pscustomobject]@{ Id = 'ProPlus2024Retail'; Name = 'Office Pro Plus 2024 (retail)'; Note = 'One-time licence, product key.' }
  [pscustomobject]@{ Id = 'ProPlus2024Volume'; Name = 'Office LTSC Pro Plus 2024 (volume)'; Note = 'Volume licence (KMS / MAK).' }
  [pscustomobject]@{ Id = 'ProPlus2021Retail'; Name = 'Office Pro Plus 2021 (retail)'; Note = 'One-time licence, product key.' }
  [pscustomobject]@{ Id = 'ProPlus2021Volume'; Name = 'Office LTSC Pro Plus 2021 (volume)'; Note = 'Volume licence (KMS / MAK).' }
)
$Channels = @(
  [pscustomobject]@{ Id = 'Current'; Name = 'Current'; Note = 'New features every month' }
  [pscustomobject]@{ Id = 'MonthlyEnterprise'; Name = 'Monthly Enterprise'; Note = 'Features once a month, on a fixed day' }
  [pscustomobject]@{ Id = 'SemiAnnual'; Name = 'Semi-Annual'; Note = 'Features twice a year' }
  [pscustomobject]@{ Id = 'SemiAnnualPreview'; Name = 'Semi-Annual Preview'; Note = 'Preview of the next Semi-Annual' }
  [pscustomobject]@{ Id = 'PerpetualVL2024'; Name = 'LTSC 2024'; Note = 'Only for LTSC 2024 volume' }
  [pscustomobject]@{ Id = 'PerpetualVL2021'; Name = 'LTSC 2021'; Note = 'Only for LTSC 2021 volume' }
)
$Languages = @(
  [pscustomobject]@{ Id = 'en-us'; Name = 'English (US)' }
  [pscustomobject]@{ Id = 'en-gb'; Name = 'English (UK)' }
  [pscustomobject]@{ Id = 'MatchOS'; Name = 'Same as Windows' }
)
$Bits = @([pscustomobject]@{ Id = '64'; Name = '64-bit' }, [pscustomobject]@{ Id = '32'; Name = '32-bit' })
$Apps = @(
  [pscustomobject]@{ Id = 'Word'; Name = 'Word'; Default = $true }
  [pscustomobject]@{ Id = 'Excel'; Name = 'Excel'; Default = $true }
  [pscustomobject]@{ Id = 'PowerPoint'; Name = 'PowerPoint'; Default = $true }
  [pscustomobject]@{ Id = 'Access'; Name = 'Access'; Default = $true }
  [pscustomobject]@{ Id = 'Outlook'; Name = 'Outlook (classic)'; Default = $false }
  [pscustomobject]@{ Id = 'OneNote'; Name = 'OneNote'; Default = $false }
  [pscustomobject]@{ Id = 'Publisher'; Name = 'Publisher'; Default = $false }
  [pscustomobject]@{ Id = 'Groove'; Name = 'OneDrive (Groove)'; Default = $false }
  [pscustomobject]@{ Id = 'OneDrive'; Name = 'OneDrive'; Default = $false }
  [pscustomobject]@{ Id = 'Lync'; Name = 'Skype for Business'; Default = $false }
  [pscustomobject]@{ Id = 'Teams'; Name = 'Teams'; Default = $false }
  [pscustomobject]@{ Id = 'Bing'; Name = 'Bing search in Office'; Default = $false }
)

# ---------------------------------------------------------------- themes 
$Themes = @{
  Light = @{
    AppBg = '#F3F5F8'; PanelBg = '#FFFFFF'; SideBg = '#F8F9FB'; CardBg = '#FFFFFF'; CardHover = '#F7F9FC'; Line = '#E3E7ED'; Input = '#D0D5DD'
    Text = '#1B1F24'; Sub = '#5B6270'; Faint = '#98A2B3'; Accent = '#0F6CBD'; AccentHover = '#115EA3'; AccentPress = '#0C3B5E'; AccentOff = '#B7C9DC'
    SelBg = '#F0F6FD'; StripBg = '#EEF4FB'; StripFg = '#1F4B7A'; OkBg = '#E6F4EA'; OkFg = '#1E7B34'; InfoBg = '#E1ECF9'; InfoFg = '#0F5BA7'
    WarnBg = '#FFF1E0'; WarnFg = '#B35C00'; NoBg = '#EEF0F3'; NoFg = '#5B6270'; ErrFg = '#C0362C'; BtnBg = '#FFFFFF'; BtnHover = '#F2F4F7'; BtnPress = '#E4E7EC'
    Track = '#C4CAD3'; Scroll = '#C9CED6'; Backdrop = '#66101828'; White = '#FFFFFF'; CodeBg = '#F6F8FA'; Danger = '#C0362C'; DangerHover = '#A12D24'; DangerOff = '#E8B4AF'
  }
  Dark = @{
    AppBg = '#0F1115'; PanelBg = '#171A21'; SideBg = '#13161C'; CardBg = '#1C2029'; CardHover = '#222734'; Line = '#2A303C'; Input = '#384050'
    Text = '#E6E9EF'; Sub = '#A3ABB9'; Faint = '#6B7485'; Accent = '#3B8EEA'; AccentHover = '#5AA2F0'; AccentPress = '#2D74C4'; AccentOff = '#2B3B52'
    SelBg = '#1B2B42'; StripBg = '#172338'; StripFg = '#A9C8EE'; OkBg = '#12301E'; OkFg = '#5FD08A'; InfoBg = '#16294A'; InfoFg = '#8DB8F5'
    WarnBg = '#3A2610'; WarnFg = '#F2A65A'; NoBg = '#262B36'; NoFg = '#A3ABB9'; ErrFg = '#FF7B72'; BtnBg = '#222734'; BtnHover = '#2A3040'; BtnPress = '#323A4C'
    Track = '#3A4252'; Scroll = '#3A4252'; Backdrop = '#B3000000'; White = '#FFFFFF'; CodeBg = '#13161C'; Danger = '#D9463E'; DangerHover = '#E8635C'; DangerOff = '#4A2624'
  }
}

# ---------------------------------------------------------------- layout
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Office Custom Installer" Width="1080" Height="790" MinWidth="980" MinHeight="600" WindowStartupLocation="CenterScreen"
        Background="{DynamicResource AppBg}" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <FontFamily x:Key="Icons">Segoe Fluent Icons, Segoe MDL2 Assets</FontFamily>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="10"/>
      <Setter Property="MinWidth" Value="10"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ScrollBar">
          <Track x:Name="PART_Track" IsDirectionReversed="True">
            <Track.Thumb><Thumb><Thumb.Template><ControlTemplate TargetType="Thumb">
              <Border CornerRadius="4" Margin="2,2,2,2" Background="{DynamicResource Scroll}"/>
            </ControlTemplate></Thumb.Template></Thumb></Track.Thumb>
          </Track>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="Tick" TargetType="CheckBox">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Margin" Value="0,0,12,8"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="CheckBox">
          <Grid Background="Transparent">
            <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
            <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" BorderThickness="1.5" BorderBrush="{DynamicResource Input}" Background="{DynamicResource CardBg}" VerticalAlignment="Top" Margin="0,1,0,0">
              <TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{StaticResource Icons}" FontSize="11" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Hidden"/>
            </Border>
            <ContentPresenter Grid.Column="1" Margin="8,0,0,0" VerticalAlignment="Center"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Faint}"/></Trigger>
            <Trigger Property="IsChecked" Value="True">
              <Setter TargetName="Box" Property="Background" Value="{DynamicResource Accent}"/>
              <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/>
              <Setter TargetName="Mark" Property="Visibility" Value="Visible"/>
            </Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="ComboToggle" TargetType="ToggleButton">
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border x:Name="Bd" CornerRadius="6" Background="{DynamicResource CardBg}" BorderBrush="{DynamicResource Input}" BorderThickness="1">
            <TextBlock Text="&#xE70D;" FontFamily="{StaticResource Icons}" FontSize="10" Foreground="{DynamicResource Sub}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,10,0"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Faint}"/></Trigger>
            <Trigger Property="IsChecked" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Height" Value="32"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ComboBox">
          <Grid>
            <ToggleButton Style="{StaticResource ComboToggle}" Focusable="False" ClickMode="Press"
                          IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
            <ContentPresenter IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" Margin="10,0,30,0" VerticalAlignment="Center" HorizontalAlignment="Left"/>
            <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
              <Border Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="6" Margin="0,4,0,0" Padding="4"
                      MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="340">
                <ScrollViewer VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
              </Border>
            </Popup>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ComboBoxItem">
          <Border x:Name="Bd" CornerRadius="4" Background="Transparent" Padding="8,6">
            <ContentPresenter/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsSelected" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource SelBg}"/></Trigger>
            <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnHover}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Padding" Value="14,7"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="Bd" CornerRadius="6" Background="{DynamicResource BtnBg}" BorderBrush="{DynamicResource Input}" BorderThickness="1" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnHover}"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnPress}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="IconBtn" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Padding" Value="0"/>
      <Setter Property="Width" Value="36"/>
      <Setter Property="Height" Value="34"/>
      <Setter Property="FontFamily" Value="{StaticResource Icons}"/>
      <Setter Property="FontSize" Value="15"/>
    </Style>
    <Style x:Key="BtnPrimary" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="18,7"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="Bd" CornerRadius="8" Background="{DynamicResource Accent}" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource AccentHover}"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource AccentPress}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource AccentOff}"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="Tab" TargetType="RadioButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Foreground" Value="{DynamicResource Sub}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="RadioButton">
          <Border x:Name="Bd" CornerRadius="5" Background="Transparent" Padding="16,5">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnHover}"/></Trigger>
            <Trigger Property="IsChecked" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource CardBg}"/>
              <Setter Property="Foreground" Value="{DynamicResource Text}"/>
              <Setter Property="FontWeight" Value="SemiBold"/>
            </Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="BtnDanger" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="Bd" CornerRadius="8" Background="{DynamicResource Danger}" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource DangerHover}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource DangerOff}"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="Section" TargetType="Border">
      <Setter Property="Background" Value="{DynamicResource CardBg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="16,12,16,12"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="H" TargetType="TextBlock">
      <Setter Property="FontSize" Value="14"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Margin" Value="0,0,0,10"/>
    </Style>
    <Style x:Key="FieldLabel" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource Sub}"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="Note" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource Faint}"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Margin" Value="12,0,0,0"/>
      <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{DynamicResource Faint}"/>
      <Setter Property="Margin" Value="2,4,0,7"/>
    </Style>
  </Window.Resources>

  <Grid>
  <DockPanel>
    <!-- header -->
    <Border DockPanel.Dock="Top" Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource Line}" BorderThickness="0,0,0,1" Padding="24,12">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <Image x:Name="Logo" Width="38" Height="38" Margin="0,0,14,0" VerticalAlignment="Center"/>
        <StackPanel Grid.Column="1" VerticalAlignment="Center">
          <TextBlock Text="Office Custom Installer" FontSize="19" FontWeight="SemiBold" Foreground="{DynamicResource Text}"/>
          <TextBlock x:Name="SubTitle" Foreground="{DynamicResource Sub}" Margin="0,1,0,0" TextTrimming="CharacterEllipsis"/>
        </StackPanel>
        <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
          <Border Background="{DynamicResource NoBg}" CornerRadius="7" Padding="3" Margin="0,0,16,0">
            <StackPanel Orientation="Horizontal">
              <RadioButton x:Name="TabInstall" Style="{StaticResource Tab}" GroupName="Page" Content="Install" IsChecked="True"/>
              <RadioButton x:Name="TabUninstall" Style="{StaticResource Tab}" GroupName="Page" Content="Uninstall"/>
            </StackPanel>
          </Border>
          <Button x:Name="BtnLoad" Style="{StaticResource Btn}" Content="Open settings file..." Margin="0,0,6,0" ToolTip="Load a configuration.xml (for example one made earlier)"/>
          <Button x:Name="BtnReset" Style="{StaticResource Btn}" Content="Defaults" Margin="0,0,12,0" ToolTip="Start again with the default choices"/>
          <Button x:Name="BtnTheme" Style="{StaticResource IconBtn}" Content="&#xE708;" ToolTip="Dark mode" Margin="0,0,6,0"/>
          <Button x:Name="BtnAbout" Style="{StaticResource IconBtn}" Content="&#xE946;" ToolTip="About / info"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- activity log -->
    <Border DockPanel.Dock="Bottom" Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource Line}" BorderThickness="0,1,0,0" Height="96">
      <DockPanel>
        <Grid DockPanel.Dock="Top" Margin="24,8,24,2">
          <TextBlock Text="ACTIVITY" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource Faint}" VerticalAlignment="Center"/>
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="BtnLogs" Content="Office setup logs" Style="{StaticResource Btn}" Padding="10,2" FontSize="12" Margin="0,0,6,0"/>
            <Button x:Name="BtnClearLog" Content="Clear" Style="{StaticResource Btn}" Padding="10,2" FontSize="12"/>
          </StackPanel>
        </Grid>
        <ScrollViewer x:Name="LogScroll" VerticalScrollBarVisibility="Auto" Focusable="False" FocusVisualStyle="{x:Null}" Padding="24,0,24,6">
          <StackPanel x:Name="Log"/>
        </ScrollViewer>
      </DockPanel>
    </Border>

    <Grid>
    <!-- ============ INSTALL PAGE ============ -->
    <DockPanel x:Name="InstallPage">
    <!-- right: summary, install button, XML -->
    <Border DockPanel.Dock="Right" Width="350" Background="{DynamicResource SideBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1,0,0,0">
      <DockPanel Margin="20,18,20,16">
        <Border DockPanel.Dock="Top" Background="{DynamicResource CardBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="10" Padding="18,16">
          <StackPanel>
            <TextBlock Text="READY TO INSTALL" Style="{StaticResource Label}" Margin="0,0,0,6"/>
            <TextBlock x:Name="SumProduct" FontSize="16" FontWeight="SemiBold" Foreground="{DynamicResource Text}" TextWrapping="Wrap"/>
            <TextBlock x:Name="SumEdition" Foreground="{DynamicResource Sub}" Margin="0,2,0,10" TextWrapping="Wrap"/>
            <WrapPanel x:Name="SumApps" Margin="0,0,0,8"/>
            <TextBlock x:Name="SumSource" Foreground="{DynamicResource Sub}" FontSize="12" TextWrapping="Wrap" Margin="0,0,0,4"/>
            <Border x:Name="WarnBox" Background="{DynamicResource WarnBg}" CornerRadius="6" Padding="10,7" Margin="0,6,0,0" Visibility="Collapsed">
              <TextBlock x:Name="WarnText" Foreground="{DynamicResource WarnFg}" FontSize="12" TextWrapping="Wrap"/>
            </Border>
            <Button x:Name="BtnInstall" Style="{StaticResource BtnPrimary}" Padding="18,10" FontSize="14" Margin="0,12,0,0">
              <TextBlock x:Name="InstallText" Text="Install Office"/>
            </Button>
            <ProgressBar x:Name="Busy" Height="4" Margin="0,8,0,0" IsIndeterminate="True" Visibility="Collapsed" Foreground="{DynamicResource Accent}" Background="{DynamicResource Line}" BorderThickness="0"/>
            <TextBlock x:Name="BusyText" Foreground="{DynamicResource Sub}" FontSize="12" Margin="0,6,0,0" HorizontalAlignment="Center" TextWrapping="Wrap" TextAlignment="Center"/>
            <Button x:Name="BtnSave" Style="{StaticResource Btn}" Content="Save settings file only..." Margin="0,8,0,0"/>
          </StackPanel>
        </Border>
        <Grid DockPanel.Dock="Top" Margin="2,16,0,6">
          <TextBlock Text="CONFIGURATION.XML" Style="{StaticResource Label}" Margin="0" VerticalAlignment="Center"/>
          <Button x:Name="BtnCopy" Content="Copy" Style="{StaticResource Btn}" Padding="10,2" FontSize="12" HorizontalAlignment="Right"/>
        </Grid>
        <Border Background="{DynamicResource CodeBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="8">
          <TextBox x:Name="Xml" IsReadOnly="True" Background="Transparent" BorderThickness="0" Padding="10,8" FontFamily="Consolas" FontSize="11.5"
                   Foreground="{DynamicResource Sub}" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" TextWrapping="Wrap"/>
        </Border>
      </DockPanel>
    </Border>

    <!-- left: choices (compact form) -->
    <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False" FocusVisualStyle="{x:Null}">
      <StackPanel Margin="22,16,18,4">
        <Border Style="{StaticResource Section}">
          <StackPanel>
            <TextBlock Text="1.  Office source" Style="{StaticResource H}"/>
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="170"/><ColumnDefinition Width="8"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <ComboBox x:Name="SourceBox"/>
              <Grid x:Name="PathRow" Grid.Column="2" Grid.ColumnSpan="2">
                <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <Border CornerRadius="6" Background="{DynamicResource CardBg}" BorderBrush="{DynamicResource Input}" BorderThickness="1"/>
                <TextBox x:Name="PathBox" Background="Transparent" BorderThickness="0" Padding="8,0" Height="32" VerticalContentAlignment="Center"
                         Foreground="{DynamicResource Text}" CaretBrush="{DynamicResource Text}"/>
                <TextBlock x:Name="PathHint" Foreground="{DynamicResource Faint}" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
                <Button x:Name="BtnBrowse" Grid.Column="1" Style="{StaticResource Btn}" Content="Browse..." Padding="12,0" Height="32" Margin="8,0,0,0"/>
              </Grid>
            </Grid>
            <TextBlock x:Name="PathInfo" Foreground="{DynamicResource Sub}" FontSize="12" Margin="2,8,0,0" TextWrapping="Wrap"/>
          </StackPanel>
        </Border>

        <Border Style="{StaticResource Section}">
          <StackPanel>
            <TextBlock Text="2.  Office version" Style="{StaticResource H}"/>
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="110"/><ColumnDefinition Width="290"/><ColumnDefinition/></Grid.ColumnDefinitions>
              <Grid.RowDefinitions><RowDefinition/><RowDefinition Height="8"/><RowDefinition/><RowDefinition Height="8"/><RowDefinition/></Grid.RowDefinitions>
              <TextBlock Text="Product" Style="{StaticResource FieldLabel}"/>
              <ComboBox x:Name="ProductBox" Grid.Column="1"/>
              <TextBlock x:Name="ProductNote" Grid.Column="2" Style="{StaticResource Note}"/>
              <TextBlock Grid.Row="2" Text="Update channel" Style="{StaticResource FieldLabel}"/>
              <ComboBox x:Name="ChannelBox" Grid.Row="2" Grid.Column="1"/>
              <TextBlock x:Name="ChannelNote" Grid.Row="2" Grid.Column="2" Style="{StaticResource Note}"/>
              <TextBlock Grid.Row="4" Text="Version" Style="{StaticResource FieldLabel}"/>
              <StackPanel Grid.Row="4" Grid.Column="1" Grid.ColumnSpan="2" Orientation="Horizontal">
                <ComboBox x:Name="BitBox" Width="110"/>
                <TextBlock Text="Language" Style="{StaticResource FieldLabel}" Margin="22,0,12,0"/>
                <ComboBox x:Name="LangBox" Width="158"/>
              </StackPanel>
            </Grid>
          </StackPanel>
        </Border>

        <Border Style="{StaticResource Section}">
          <StackPanel>
            <Grid Margin="0,0,0,10">
              <TextBlock Text="3.  Apps to install" Style="{StaticResource H}" Margin="0" VerticalAlignment="Center"/>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="BtnAppsMain" Style="{StaticResource Btn}" Content="Usual 4" Padding="10,2" FontSize="12" Margin="0,0,6,0" ToolTip="Word, Excel, PowerPoint, Access"/>
                <Button x:Name="BtnAppsAll" Style="{StaticResource Btn}" Content="All" Padding="10,2" FontSize="12" Margin="0,0,6,0"/>
                <Button x:Name="BtnAppsNone" Style="{StaticResource Btn}" Content="None" Padding="10,2" FontSize="12"/>
              </StackPanel>
            </Grid>
            <UniformGrid x:Name="AppTiles" Columns="4" Margin="0,0,0,-8"/>
          </StackPanel>
        </Border>

        <Border Style="{StaticResource Section}">
          <StackPanel>
            <TextBlock Text="4.  Options" Style="{StaticResource H}"/>
            <CheckBox x:Name="OptRemoveMsi" Style="{StaticResource Tick}" ToolTip="Uninstalls Office 2016 / 2013 / 2010 installed the old (MSI) way. Your files stay.">
              <TextBlock><Run Text="Remove older Office first"/><Run Text="   old MSI installs of 2016 / 2013 / 2010" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
            </CheckBox>
            <CheckBox x:Name="OptSilent" Style="{StaticResource Tick}" ToolTip="No Office progress window. This window shows when it is done.">
              <TextBlock><Run Text="Install quietly"/><Run Text="   no Office progress window" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
            </CheckBox>
            <CheckBox x:Name="OptCloseApps" Style="{StaticResource Tick}" Margin="0" ToolTip="Closes Word, Excel and the rest if they are open. Unsaved work is lost.">
              <TextBlock><Run Text="Close open Office apps"/><Run Text="   unsaved work is lost" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
            </CheckBox>
          </StackPanel>
        </Border>
      </StackPanel>
    </ScrollViewer>
    </DockPanel>

    <!-- ============ UNINSTALL PAGE ============ -->
    <DockPanel x:Name="UninstallPage" Visibility="Collapsed">
      <Border DockPanel.Dock="Right" Width="350" Background="{DynamicResource SideBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1,0,0,0">
        <DockPanel Margin="20,18,20,16">
          <Border DockPanel.Dock="Top" Background="{DynamicResource CardBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="10" Padding="18,16">
            <StackPanel>
              <TextBlock Text="REMOVE OFFICE" Style="{StaticResource Label}" Margin="0,0,0,6"/>
              <TextBlock x:Name="UnSummary" FontSize="15" FontWeight="SemiBold" Foreground="{DynamicResource Text}" TextWrapping="Wrap"/>
              <TextBlock x:Name="UnSummarySub" Foreground="{DynamicResource Sub}" FontSize="12" Margin="0,2,0,0" TextWrapping="Wrap"/>
              <Button x:Name="BtnPreview" Style="{StaticResource Btn}" Content="Preview what will be removed" Margin="0,12,0,0"/>
              <Button x:Name="BtnUninstall" Style="{StaticResource BtnDanger}" Padding="18,10" FontSize="14" Margin="0,8,0,0">
                <TextBlock x:Name="UninstallText" Text="Uninstall Office"/>
              </Button>
              <ProgressBar x:Name="UnBusy" Height="4" Margin="0,8,0,0" IsIndeterminate="True" Visibility="Collapsed" Foreground="{DynamicResource Danger}" Background="{DynamicResource Line}" BorderThickness="0"/>
              <TextBlock x:Name="UnBusyText" Foreground="{DynamicResource Sub}" FontSize="12" Margin="0,6,0,0" HorizontalAlignment="Center" TextWrapping="Wrap" TextAlignment="Center"/>
            </StackPanel>
          </Border>
          <TextBlock x:Name="PreviewHead" DockPanel.Dock="Top" Text="WHAT WILL BE REMOVED" Style="{StaticResource Label}" Margin="2,16,0,6"/>
          <Border Background="{DynamicResource CodeBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="8">
            <ScrollViewer x:Name="PreviewScroll" VerticalScrollBarVisibility="Auto" Focusable="False" Padding="12,8">
              <StackPanel x:Name="PreviewList"/>
            </ScrollViewer>
          </Border>
        </DockPanel>
      </Border>

      <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False" FocusVisualStyle="{x:Null}">
        <StackPanel Margin="22,16,18,4">
          <Border Style="{StaticResource Section}">
            <StackPanel>
              <Grid Margin="0,0,0,10">
                <TextBlock Text="Office on this PC" Style="{StaticResource H}" Margin="0" VerticalAlignment="Center"/>
                <Button x:Name="BtnRescan" Style="{StaticResource Btn}" Content="Check again" Padding="10,2" FontSize="12" HorizontalAlignment="Right"/>
              </Grid>
              <StackPanel x:Name="FoundList"/>
            </StackPanel>
          </Border>

          <Border Style="{StaticResource Section}">
            <StackPanel>
              <TextBlock Text="What to remove" Style="{StaticResource H}"/>
              <CheckBox x:Name="UnNormal" Style="{StaticResource Tick}" IsChecked="True" ToolTip="Runs Microsoft's own setup.exe with 'Remove All' - the normal, clean way.">
                <TextBlock><Run Text="Uninstall Office normally"/><Run Text="   Microsoft's own setup (Microsoft 365, 2019 - 2024)" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
              </CheckBox>
              <CheckBox x:Name="UnMsi" Style="{StaticResource Tick}" IsChecked="True" ToolTip="Office 2016 / 2013 / 2010 that was installed the old (MSI) way, removed with msiexec.">
                <TextBlock><Run Text="Remove older MSI Office"/><Run Text="   2016 / 2013 / 2010 installed the old way" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
              </CheckBox>
              <CheckBox x:Name="UnForce" Style="{StaticResource Tick}" IsChecked="True" ToolTip="Like Microsoft's OffScrub: closes Office, removes its service, scheduled tasks, program folders, registry keys, uninstall entries and shortcuts. Use when a normal uninstall fails or leaves Office half-installed.">
                <TextBlock><Run Text="Force clean-up of what is left"/><Run Text="   service, tasks, folders, registry, shortcuts" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
              </CheckBox>
              <CheckBox x:Name="UnLic" Style="{StaticResource Tick}" ToolTip="Removes Office product keys and licences from Windows, Office KMS server settings, and the Microsoft 365 sign-in licences of every user. Office has to be activated again after this.">
                <TextBlock><Run Text="Remove Office licences and product keys"/><Run Text="   also clears KMS server settings" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
              </CheckBox>
              <CheckBox x:Name="UnAct" Style="{StaticResource Tick}" Margin="0" ToolTip="Deletes scheduled tasks left behind by KMS activators (KMSAuto, AAct, KMSpico and similar). Only the tasks are removed.">
                <TextBlock><Run Text="Remove activator leftovers"/><Run Text="   scheduled tasks of KMS activators" Foreground="{DynamicResource Faint}" FontSize="12"/></TextBlock>
              </CheckBox>
            </StackPanel>
          </Border>

          <Border Background="{DynamicResource StripBg}" CornerRadius="8" Padding="14,9" Margin="0,0,0,12">
            <TextBlock TextWrapping="Wrap" Foreground="{DynamicResource StripFg}" FontSize="12">Documents, Excel files, templates (Normal.dotm), Outlook data files (.pst / .ost) and personal Office settings are never touched. Restart Windows afterwards, then install again from the Install tab.</TextBlock>
          </Border>
        </StackPanel>
      </ScrollViewer>
    </DockPanel>
    </Grid>
  </DockPanel>

  <!-- about / info page -->
  <Grid x:Name="AboutLayer" Visibility="Collapsed">
    <Border x:Name="AboutBackdrop" Background="{DynamicResource Backdrop}"/>
    <Border Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource Line}" BorderThickness="1" CornerRadius="12" Width="620" MaxHeight="680"
            HorizontalAlignment="Center" VerticalAlignment="Center">
      <Border.Effect><DropShadowEffect BlurRadius="30" ShadowDepth="6" Opacity="0.3"/></Border.Effect>
      <DockPanel>
        <Grid DockPanel.Dock="Top" Margin="26,22,18,0">
          <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <Image x:Name="AboutLogo" Width="56" Height="56" Margin="0,0,16,0" VerticalAlignment="Center"/>
          <StackPanel Grid.Column="1" VerticalAlignment="Center">
            <TextBlock Text="Office Custom Installer" FontSize="21" FontWeight="SemiBold" Foreground="{DynamicResource Text}"/>
            <TextBlock x:Name="AboutVersion" Foreground="{DynamicResource Sub}" Margin="0,2,0,0"/>
          </StackPanel>
          <Button x:Name="BtnAboutClose" Grid.Column="2" Style="{StaticResource IconBtn}" Content="&#xE711;" ToolTip="Close (Esc)" VerticalAlignment="Top"/>
        </Grid>
        <Border DockPanel.Dock="Bottom" BorderBrush="{DynamicResource Line}" BorderThickness="0,1,0,0" Padding="26,14">
          <Grid>
            <TextBlock VerticalAlignment="Center" FontSize="14">
              <Hyperlink x:Name="SiteLink" NavigateUri="https://www.microsoft.com/en-us/download/details.aspx?id=49117" Foreground="{DynamicResource Accent}" TextDecorations="None">Microsoft Office Deployment Tool</Hyperlink>
            </TextBlock>
            <Button x:Name="BtnAboutOk" Content="Close" Style="{StaticResource Btn}" HorizontalAlignment="Right"/>
          </Grid>
        </Border>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False" FocusVisualStyle="{x:Null}">
          <StackPanel x:Name="AboutBody" Margin="26,16,26,18"/>
        </ScrollViewer>
      </DockPanel>
    </Border>
  </Grid>
  </Grid>
</Window>
'@
$win = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xaml))
$ui = @{}
foreach ($n in 'Logo', 'SubTitle', 'BtnLoad', 'BtnReset', 'BtnTheme', 'BtnAbout', 'BtnLogs', 'BtnClearLog', 'LogScroll', 'Log',
               'SumProduct', 'SumEdition', 'SumApps', 'SumSource', 'WarnBox', 'WarnText', 'BtnInstall', 'InstallText', 'Busy', 'BusyText', 'BtnSave', 'BtnCopy', 'Xml',
               'SourceBox', 'PathRow', 'PathBox', 'PathHint', 'BtnBrowse', 'PathInfo', 'ProductBox', 'ProductNote', 'ChannelBox', 'ChannelNote', 'BitBox', 'LangBox',
               'BtnAppsMain', 'BtnAppsAll', 'BtnAppsNone', 'AppTiles', 'OptRemoveMsi', 'OptSilent', 'OptCloseApps',
               'AboutLayer', 'AboutBackdrop', 'AboutLogo', 'AboutVersion', 'BtnAboutClose', 'BtnAboutOk', 'SiteLink', 'AboutBody') { $ui[$n] = $win.FindName($n) }
if ($testing) { $win.Title = 'Office Custom Installer  [TEST MODE - nothing is installed]' }

try {
  $icoPath = Join-Path $PSScriptRoot 'app.ico'
  if (Test-Path $icoPath) {
    $dec = New-Object Windows.Media.Imaging.IconBitmapDecoder((New-Object Uri $icoPath), 'None', 'OnLoad')
    $win.Icon = $dec.Frames | Sort-Object { $_.PixelWidth } | Where-Object { $_.PixelWidth -ge 32 } | Select-Object -First 1
    $big = $dec.Frames | Sort-Object { $_.PixelWidth } -Descending | Select-Object -First 1
    $ui.Logo.Source = $big; $ui.AboutLogo.Source = $big
  }
} catch { }

# ---------------------------------------------------------------- theme + small helpers
function Set-Theme($name) {
  if (-not $Themes.ContainsKey($name)) { $name = 'Light' }
  $cfg.Theme = $name
  foreach ($k in $Themes[$name].Keys) {
    $win.Resources[$k] = [Windows.Media.SolidColorBrush]::new([Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($Themes[$name][$k]))
  }
  $dark = ($name -eq 'Dark')
  $ui.BtnTheme.Content = $(if ($dark) { [string][char]0xE706 } else { [string][char]0xE708 })
  $ui.BtnTheme.ToolTip = $(if ($dark) { 'Light mode' } else { 'Dark mode' })
  try { $h = (New-Object Windows.Interop.WindowInteropHelper $win).Handle; if ($h -ne [IntPtr]::Zero) { [OfficeCustomInstaller.WinTheme]::SetDarkTitleBar($h, $dark) } } catch { }
}
function Res($el, $prop, $key) { $el.SetResourceReference($prop, $key) }
$FG = [Windows.Controls.TextBlock]::ForegroundProperty
$BG = [Windows.Controls.Border]::BackgroundProperty
function New-Text($text, $size, $key, $weight = 'Normal') {
  $t = New-Object Windows.Controls.TextBlock; $t.Text = $text; $t.FontSize = $size; $t.FontWeight = $weight; $t.TextTrimming = 'CharacterEllipsis'
  if ($key) { Res $t $FG $key }
  $t
}
function New-Chip($text, $bgKey, $fgKey, $size = 11.5) {
  $b = New-Object Windows.Controls.Border; $b.CornerRadius = 10; $b.Padding = New-Object Windows.Thickness(8, 1, 8, 2); $b.Margin = New-Object Windows.Thickness(0, 0, 5, 5)
  Res $b $BG $bgKey; $b.Child = (New-Text $text $size $fgKey 'SemiBold'); $b
}
Set-Theme $cfg.Theme

function Log($msg, $kind = 'info') {
  $row = New-Object Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'; $row.Margin = New-Object Windows.Thickness(0, 1, 0, 1)
  $t1 = New-Text (Get-Date -Format 'HH:mm:ss') 12 'Faint'; $t1.Width = 64; $t1.FontFamily = New-Object Windows.Media.FontFamily 'Consolas'
  $key = switch ($kind) { 'ok' { 'OkFg' } 'warn' { 'WarnFg' } 'error' { 'ErrFg' } default { 'Sub' } }
  $t2 = New-Text $msg 12.5 $key; $t2.TextTrimming = 'None'; $t2.TextWrapping = 'Wrap'
  [void]$row.Children.Add($t1); [void]$row.Children.Add($t2)
  [void]$ui.Log.Children.Add($row)
  while ($ui.Log.Children.Count -gt 300) { $ui.Log.Children.RemoveAt(0) }
  $ui.LogScroll.ScrollToEnd()
  if ($AutoTestLog) { Add-Content $AutoTestLog "LOG[$kind] $msg" }
}
function Show-Msg($text, $title = 'Office Custom Installer', $icon = 'Information', $buttons = 'OK') {
  if ($AutoTestLog) { Add-Content $AutoTestLog "MSG[$title] $text"; return 'Yes' }
  [Windows.MessageBox]::Show($win, $text, $title, $buttons, $icon)
}

# ---------------------------------------------------------------- dropdowns + tick boxes
$script:Loading = $false
function Fill-Box($box, $items, $onChange) {
  foreach ($it in $items) {
    $ci = New-Object Windows.Controls.ComboBoxItem
    $ci.Content = $(if ($it.Title) { $it.Title } else { $it.Name }); $ci.Tag = $it.Id
    if ($it.Note) { $ci.ToolTip = $it.Note } elseif ($it.Desc) { $ci.ToolTip = $it.Desc }
    [void]$box.Items.Add($ci)
  }
  $box.Add_SelectionChanged($onChange)
}
function Get-Choice($box) { "$($box.SelectedItem.Tag)" }
function Set-Choice($box, $id) {
  $hit = $box.Items | Where-Object { "$($_.Tag)" -eq "$id" -and $_.IsEnabled } | Select-Object -First 1
  if ($hit) { $box.SelectedItem = $hit; return $true }
  return $false
}

$onAny = { if (-not $script:Loading) { Update-View } }
Fill-Box $ui.SourceBox $Sources { if (-not $script:Loading) { $ui.PathBox.Text = ''; Update-View } }
Fill-Box $ui.ProductBox $Products { if (-not $script:Loading) { Fix-Channel; Update-View } }
Fill-Box $ui.ChannelBox $Channels $onAny
Fill-Box $ui.BitBox $Bits $onAny
Fill-Box $ui.LangBox $Languages $onAny
foreach ($a in $Apps) {
  $cb = New-Object Windows.Controls.CheckBox
  $cb.Style = $win.FindResource('Tick'); $cb.Tag = $a.Id
  $cb.Content = (New-Text $a.Name 13 'Text'); $cb.ToolTip = $a.Name
  $cb.Add_Click($onAny)
  [void]$ui.AppTiles.Children.Add($cb)
}
foreach ($o in 'OptRemoveMsi', 'OptSilent', 'OptCloseApps') { $ui[$o].Add_Click($onAny) }

# volume products need their own LTSC channel; the others must not use one
function Fix-Channel {
  $prod = Get-Choice $ui.ProductBox
  $need = switch -Wildcard ($prod) { 'ProPlus2024Volume' { 'PerpetualVL2024' } 'ProPlus2021Volume' { 'PerpetualVL2021' } default { '' } }
  foreach ($ci in $ui.ChannelBox.Items) {
    $isVL = "$($ci.Tag)" -like 'PerpetualVL*'
    $ci.IsEnabled = $(if ($need) { $ci.Tag -eq $need } else { -not $isVL })
  }
  $cur = Get-Choice $ui.ChannelBox
  if ($need -and $cur -ne $need) { [void](Set-Choice $ui.ChannelBox $need) }
  elseif (-not $need -and ("$cur" -like 'PerpetualVL*' -or -not $cur)) { [void](Set-Choice $ui.ChannelBox 'Current') }
}

# ---------------------------------------------------------------- state <-> configuration.xml
function Get-State {
  [pscustomobject]@{
    Source = Get-Choice $ui.SourceBox; Path = $ui.PathBox.Text.Trim()
    Product = Get-Choice $ui.ProductBox; Channel = Get-Choice $ui.ChannelBox; Bit = Get-Choice $ui.BitBox; Lang = Get-Choice $ui.LangBox
    Apps = @($ui.AppTiles.Children | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
    RemoveMsi = [bool]$ui.OptRemoveMsi.IsChecked; Silent = [bool]$ui.OptSilent.IsChecked; CloseApps = [bool]$ui.OptCloseApps.IsChecked
  }
}
function Set-State($st) {
  $script:Loading = $true
  try {
    [void](Set-Choice $ui.SourceBox $st.Source); $ui.PathBox.Text = "$($st.Path)"
    if (-not (Set-Choice $ui.ProductBox $st.Product)) { [void](Set-Choice $ui.ProductBox 'O365ProPlusRetail') }
    Fix-Channel
    [void](Set-Choice $ui.ChannelBox $st.Channel); Fix-Channel
    if (-not (Set-Choice $ui.BitBox $st.Bit)) { [void](Set-Choice $ui.BitBox '64') }
    if (-not (Set-Choice $ui.LangBox $st.Lang)) { [void](Set-Choice $ui.LangBox 'en-us') }
    foreach ($cb in $ui.AppTiles.Children) { $cb.IsChecked = ($st.Apps -contains $cb.Tag) }
    $ui.OptRemoveMsi.IsChecked = [bool]$st.RemoveMsi; $ui.OptSilent.IsChecked = [bool]$st.Silent; $ui.OptCloseApps.IsChecked = [bool]$st.CloseApps
  } finally { $script:Loading = $false }
  Update-View
}
function Get-DefaultState {
  [pscustomobject]@{ Source = 'Iso'; Path = ''; Product = 'O365ProPlusRetail'; Channel = 'Current'; Bit = '64'; Lang = 'en-us'
    Apps = @($Apps | Where-Object Default | ForEach-Object Id); RemoveMsi = $true; Silent = $false; CloseApps = $false }
}

function X($s) { [Security.SecurityElement]::Escape("$s") }
# $sourcePath: '' = download from Microsoft
function Build-Xml($st, $sourcePath) {
  $lines = New-Object System.Collections.Generic.List[string]
  $src = if ($sourcePath) { " SourcePath=`"$(X $sourcePath)`"" } else { '' }
  $lines.Add('<Configuration>')
  $lines.Add("  <Add OfficeClientEdition=`"$($st.Bit)`" Channel=`"$($st.Channel)`"$src>")
  $lines.Add("    <Product ID=`"$($st.Product)`">")
  $lines.Add("      <Language ID=`"$($st.Lang)`" />")
  foreach ($a in $Apps) { if ($st.Apps -notcontains $a.Id) { $lines.Add("      <ExcludeApp ID=`"$($a.Id)`" />") } }
  $lines.Add('    </Product>')
  $lines.Add('  </Add>')
  if ($st.RemoveMsi) { $lines.Add('  <RemoveMSI />') }
  if ($st.CloseApps) { $lines.Add('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />') }
  $lines.Add("  <Display Level=`"$(if ($st.Silent) { 'None' } else { 'Full' })`" AcceptEULA=`"TRUE`" />")
  $lines.Add("  <Logging Level=`"Standard`" Path=`"$(X $LogDir)`" />")
  $lines.Add('</Configuration>')
  $lines -join "`r`n"
}

function Read-ConfigFile($file) {
  [xml]$x = Get-Content -LiteralPath $file -Raw
  $add = $x.Configuration.Add
  if (-not $add) { throw 'This file has no <Add> section - it is not an Office settings file.' }
  $prod = @($add.Product)[0]
  $st = Get-DefaultState
  $sp = "$($add.SourcePath)"
  if (-not $sp) { $st.Source = 'Online'; $st.Path = '' }
  else { $st.Source = 'Folder'; $st.Path = $sp }
  # our own last run from a disk image: show the image again instead of its old drive letter
  if ($sp -and $file -eq $ConfigFile -and (Test-Path $IsoFile)) { $st.Source = 'Iso'; $st.Path = (Get-Content $IsoFile -Raw).Trim() }
  if ($prod.ID) { $st.Product = $prod.ID }
  if ($add.Channel) { $st.Channel = $add.Channel }
  if ($add.OfficeClientEdition) { $st.Bit = $add.OfficeClientEdition }
  $lang = @($prod.Language)[0]; if ($lang.ID) { $st.Lang = $lang.ID }
  $ex = @($prod.ExcludeApp | ForEach-Object { $_.ID })
  $st.Apps = @($Apps | Where-Object { $ex -notcontains $_.Id } | ForEach-Object Id)
  $st.RemoveMsi = ($null -ne $x.SelectSingleNode('/Configuration/RemoveMSI'))
  $st.Silent = ("$($x.Configuration.Display.Level)" -eq 'None')
  $st.CloseApps = [bool]($x.Configuration.Property | Where-Object { $_.Name -eq 'FORCEAPPSHUTDOWN' -and $_.Value -eq 'TRUE' })
  $st
}

# ---------------------------------------------------------------- view
function Update-View {
  if ($script:Loading) { return }
  $st = Get-State
  $online = ($st.Source -eq 'Online')
  $ui.PathRow.Visibility = $(if ($online) { 'Collapsed' } else { 'Visible' })
  $ui.PathHint.Text = $(if ($st.Source -eq 'Iso') { 'Pick the Office .iso / .img file' } else { 'Pick the folder or drive (for example E:\)' })
  $ui.PathHint.Visibility = $(if ($ui.PathBox.Text) { 'Collapsed' } else { 'Visible' })
  $ui.BtnBrowse.Content = $(if ($st.Source -eq 'Iso') { 'Choose file...' } else { 'Choose folder...' })

  $warn = @()
  $info = ''
  if ($online) { $info = 'Office is downloaded from Microsoft during setup (about 3 - 4 GB for the usual apps).' }
  elseif (-not $st.Path) { $info = '' }
  elseif ($st.Source -eq 'Iso') {
    if (Test-Path -LiteralPath $st.Path -PathType Leaf) { $info = 'Found. It is mounted when you press Install and taken off again afterwards.' }
    else { $warn += 'The disk image file was not found.' }
  } else {
    if (Test-Path -LiteralPath (Join-Path $st.Path 'Office\Data')) { $info = 'Found an Office source here (Office\Data).' }
    elseif (Test-Path -LiteralPath $st.Path) { $warn += 'This folder has no Office\Data inside - it does not look like an Office source.' }
    else { $warn += 'The folder or drive was not found. If it is an ISO, plug it in or use "Disk image".' }
  }
  $ui.PathInfo.Text = $info; $ui.PathInfo.Visibility = $(if ($info) { 'Visible' } else { 'Collapsed' })
  if (-not $online -and -not $st.Path) { $warn += 'Choose where Office is (step 1).' }
  if (-not $st.Apps) { $warn += 'Pick at least one app (step 3).' }

  $p = $Products | Where-Object Id -eq $st.Product
  $c = $Channels | Where-Object Id -eq $st.Channel
  $ui.SumProduct.Text = $p.Name
  $ui.ProductNote.Text = $p.Note; $ui.ChannelNote.Text = $c.Note
  $ui.SumEdition.Text = "$($st.Bit)-bit  |  $($c.Name) channel  |  $(($Languages | Where-Object Id -eq $st.Lang).Name)"
  $ui.SumApps.Children.Clear()
  foreach ($a in $Apps) { if ($st.Apps -contains $a.Id) { [void]$ui.SumApps.Children.Add((New-Chip $a.Name 'InfoBg' 'InfoFg')) } }
  if ($st.RemoveMsi) { [void]$ui.SumApps.Children.Add((New-Chip 'Removes old MSI Office' 'WarnBg' 'WarnFg')) }
  if ($st.CloseApps) { [void]$ui.SumApps.Children.Add((New-Chip 'Closes open Office apps' 'WarnBg' 'WarnFg')) }
  $ui.SumSource.Text = switch ($st.Source) { 'Online' { 'From: Microsoft (download)' } default { "From: $(if ($st.Path) { $st.Path } else { '-' })" } }

  $ui.WarnBox.Visibility = $(if ($warn) { 'Visible' } else { 'Collapsed' })
  $ui.WarnText.Text = ($warn -join "`n")
  $running = [bool]$script:Proc
  $ui.BtnInstall.IsEnabled = (-not $warn) -and -not $running
  $ui.BtnSave.IsEnabled = -not $running
  $previewSrc = if ($online) { '' } elseif ($st.Source -eq 'Iso') { '(drive letter of the mounted image)' } else { $st.Path }
  $ui.Xml.Text = Build-Xml $st $previewSrc
}
$ui.PathBox.Add_TextChanged({ if (-not $script:Loading) { Update-View } })

# ---------------------------------------------------------------- browse / load / save
$ui.BtnBrowse.Add_Click({
  $st = Get-State
  if ($st.Source -eq 'Iso') {
    $d = New-Object Microsoft.Win32.OpenFileDialog; $d.Filter = 'Disk image (*.iso;*.img)|*.iso;*.img|All files (*.*)|*.*'; $d.Title = 'Choose the Office disk image'
    if ($d.ShowDialog($win)) { $ui.PathBox.Text = $d.FileName; Log "Disk image: $($d.FileName)" }
  } else {
    Add-Type -AssemblyName System.Windows.Forms
    $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = 'Choose the folder or drive that has the Office files (setup.exe and an Office folder)'
    if ($st.Path -and (Test-Path -LiteralPath $st.Path)) { $d.SelectedPath = $st.Path }
    if ($d.ShowDialog() -eq 'OK') { $ui.PathBox.Text = $d.SelectedPath; Log "Folder: $($d.SelectedPath)" }
  }
})

function Load-From($file, [switch]$Quiet) {
  try { Set-State (Read-ConfigFile $file); if (-not $Quiet) { Log "Loaded settings from $file" 'ok' }; return $true }
  catch { Log "Could not read $file : $($_.Exception.Message)" 'error'; return $false }
}
$ui.BtnLoad.Add_Click({
  $d = New-Object Microsoft.Win32.OpenFileDialog; $d.Filter = 'Office settings (*.xml)|*.xml|All files (*.*)|*.*'; $d.Title = 'Open an Office configuration.xml'
  if ($d.ShowDialog($win)) { [void](Load-From $d.FileName) }
})
$ui.BtnReset.Add_Click({ Set-State (Get-DefaultState); Log 'Back to the default choices.' })

$ui.BtnSave.Add_Click({
  $st = Get-State
  $src = if ($st.Source -eq 'Online') { '' } elseif ($st.Source -eq 'Iso') { '' } else { $st.Path }
  if ($st.Source -eq 'Iso') { Show-Msg 'A saved file cannot point to a disk image. Mount the image first and choose its drive under "Folder or drive", or save it as "Download".' 'Save settings file' 'Warning'; return }
  $d = New-Object Microsoft.Win32.SaveFileDialog; $d.Filter = 'Office settings (*.xml)|*.xml'; $d.FileName = 'configuration.xml'; $d.Title = 'Save configuration.xml'
  if ($d.ShowDialog($win)) {
    [IO.File]::WriteAllText($d.FileName, (Build-Xml $st $src), (New-Object Text.UTF8Encoding($false)))
    Log "Settings file saved: $($d.FileName)" 'ok'
  }
})
$ui.BtnCopy.Add_Click({ try { [Windows.Clipboard]::SetText($ui.Xml.Text); Log 'configuration.xml copied.' } catch { } })
$ui.BtnLogs.Add_Click({ New-Item -ItemType Directory -Force $LogDir | Out-Null; Start-Process explorer.exe $LogDir })
$ui.BtnClearLog.Add_Click({ $ui.Log.Children.Clear() })

# ---------------------------------------------------------------- install
$script:Proc = $null
$script:MountedIso = $null
$script:Started = $null
$script:LastCommand = ''

function Dismount-Ours {
  if ($script:MountedIso) {
    try { Dismount-DiskImage -ImagePath $script:MountedIso | Out-Null; Log 'Disk image taken off again.' } catch { Log "Could not take the disk image off: $($_.Exception.Message)" 'warn' }
    $script:MountedIso = $null
  }
}

function Resolve-Source($st) {
  if ($st.Source -eq 'Online') { return '' }
  if ($st.Source -eq 'Folder') {
    $p = (Resolve-Path -LiteralPath $st.Path).Path.TrimEnd('\') + '\'
    if (-not (Test-Path -LiteralPath (Join-Path $p 'Office\Data'))) { throw "No Office\Data folder in $p - this is not an Office source." }
    return $p
  }
  # disk image: use it if already mounted, otherwise mount it now
  $img = (Resolve-Path -LiteralPath $st.Path).Path
  $di = Get-DiskImage -ImagePath $img
  if (-not $di.Attached) {
    Log "Mounting $img ..."
    $di = Mount-DiskImage -ImagePath $img -PassThru
    $script:MountedIso = $img
  }
  $letter = $null
  for ($i = 0; $i -lt 20 -and -not $letter; $i++) { $letter = ($di | Get-Volume -ErrorAction SilentlyContinue).DriveLetter; if (-not $letter) { Start-Sleep -Milliseconds 250 } }
  if (-not $letter) { throw 'The disk image was mounted but got no drive letter.' }
  $p = "$($letter):\"
  Log "Disk image is drive $p"
  if (-not (Test-Path -LiteralPath (Join-Path $p 'Office\Data'))) { throw "No Office\Data folder on $p - this image is not an Office source." }
  return $p
}

# ---------------------------------------------------------------- Office Deployment Tool (not included: downloaded from Microsoft)
# setup.exe is Microsoft software. This program does not ship it. On first use it is downloaded from
# Microsoft (the official ODT package, whose extractor shows Microsoft's licence terms to accept),
# checked for Microsoft's digital signature and kept in <WorkDir>\odt for the next time.
$OdtDir = Join-Path $WorkDir 'odt'
$OdtPage = $(if ($OdtPageUrl) { $OdtPageUrl } else { 'https://www.microsoft.com/en-us/download/details.aspx?id=49117' })
$OdtCdn = 'https://officecdn.microsoft.com/pr/wsus/setup.exe'
$script:GettingOdt = $false

function Test-MsSigned($file) {
  try { $s = Get-AuthenticodeSignature -LiteralPath $file; return ($s.Status -eq 'Valid' -and $s.SignerCertificate.Subject -like 'CN=Microsoft Corporation,*') } catch { return $false }
}
function Invoke-Pump {
  # lets the window repaint while we wait (download / Microsoft's licence window)
  $f = New-Object Windows.Threading.DispatcherFrame
  [void]$win.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]({ $f.Continue = $false }.GetNewClosure()))
  [Windows.Threading.Dispatcher]::PushFrame($f)
}
function Wait-Task($task) {
  while (-not $task.IsCompleted) { Invoke-Pump; Start-Sleep -Milliseconds 80 }
  if ($task.IsFaulted) { throw $task.Exception.GetBaseException() }
  $task
}
function Find-Odt {
  foreach ($p in (Join-Path $PSScriptRoot 'setup.exe'), (Join-Path $OdtDir 'setup.exe')) { if ((Test-Path -LiteralPath $p) -and (Test-MsSigned $p)) { return $p } }
  $null
}
function Get-Odt {
  $have = Find-Odt; if ($have) { return $have }
  if ($script:GettingOdt) { return $null }
  $q = "This program uses Microsoft's free Office Deployment Tool (setup.exe). It is not included: it is downloaded from Microsoft, and you accept Microsoft's licence terms for it before it is used.`n`nYes  -  download it from Microsoft now (about 7 MB)`nNo  -  choose a setup.exe you already have`nCancel  -  stop"
  $a = Show-Msg $q 'Office Deployment Tool' 'Question' 'YesNoCancel'
  if ($a -eq 'No') { return Select-Odt }
  if ($a -ne 'Yes') { return $null }
  $script:GettingOdt = $true
  try { return Get-OdtDownload }
  catch {
    Log "Office Deployment Tool download failed: $($_.Exception.Message)" 'error'
    Show-Msg "The Office Deployment Tool could not be downloaded:`n$($_.Exception.Message)`n`nYou can download it yourself from`n$OdtPage`nrun it to extract setup.exe, then choose No here next time and pick that file." 'Office Deployment Tool' 'Warning' | Out-Null
    return $null
  }
  finally { $script:GettingOdt = $false }
}
function Select-Odt {
  $d = New-Object Microsoft.Win32.OpenFileDialog; $d.Filter = 'Office Deployment Tool (setup.exe)|setup.exe|Programs (*.exe)|*.exe'; $d.Title = 'Choose setup.exe from Microsoft''s Office Deployment Tool'
  if (-not $d.ShowDialog($win)) { return $null }
  if (-not (Test-MsSigned $d.FileName)) { Show-Msg 'That file is not signed by Microsoft, so it is not used.' 'Office Deployment Tool' 'Warning' | Out-Null; return $null }
  New-Item -ItemType Directory -Force $OdtDir | Out-Null; $dest = Join-Path $OdtDir 'setup.exe'
  if ($d.FileName -ne $dest) { Copy-Item -LiteralPath $d.FileName $dest -Force }
  Log "Office Deployment Tool $((Get-Item $dest).VersionInfo.FileVersion): using your setup.exe." 'ok'
  $dest
}
function Get-OdtDownload {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  New-Item -ItemType Directory -Force $OdtDir | Out-Null
  $wc = New-Object Net.WebClient; $wc.Headers['User-Agent'] = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
  $dest = Join-Path $OdtDir 'setup.exe'

  # 1. the official ODT package from Microsoft's download page - its extractor shows Microsoft's licence terms
  $pkgUrl = $null
  Log 'Looking up the Office Deployment Tool on microsoft.com ...'
  try {
    $html = (Wait-Task $wc.DownloadStringTaskAsync($OdtPage)).Result
    $m = [regex]::Match($html, 'https://download\.microsoft\.com/[^"''\s<>]+?/officedeploymenttool_[\w.\-]+\.exe')
    if ($m.Success) { $pkgUrl = $m.Value }
  } catch { Log "Microsoft's download page could not be read: $($_.Exception.Message)" 'warn' }
  if ($pkgUrl) {
    $pkg = Join-Path $OdtDir (Split-Path $pkgUrl -Leaf); $tmp = Join-Path $OdtDir 'extract'
    Log "Downloading $pkgUrl ..."
    [void](Wait-Task $wc.DownloadFileTaskAsync($pkgUrl, $pkg))
    if (-not (Test-MsSigned $pkg)) { Remove-Item $pkg -Force; throw 'the downloaded file is not signed by Microsoft' }
    Log 'Microsoft''s licence terms are shown now - accept them to continue.'
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    $p = Start-Process -FilePath $pkg -ArgumentList "/extract:`"$tmp`"" -PassThru
    while (-not $p.HasExited) { Invoke-Pump; Start-Sleep -Milliseconds 150 }
    $got = Join-Path $tmp 'setup.exe'
    $ok = (Test-Path $got) -and (Test-MsSigned $got)
    if ($ok) { Move-Item $got $dest -Force }
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue; Remove-Item $pkg -Force -ErrorAction SilentlyContinue
    if ($ok) { Log "Office Deployment Tool $((Get-Item $dest).VersionInfo.FileVersion) is ready." 'ok'; return $dest }
    Log 'Microsoft''s licence terms were not accepted, so the Office Deployment Tool was not set up.' 'warn'
    return $null
  }

  # 2. fallback: setup.exe straight from Microsoft's Office servers - we ask for the licence terms ourselves
  $q = "The Office Deployment Tool package was not found on Microsoft's download page, so setup.exe will be downloaded from Microsoft's Office servers:`n$OdtCdn`n`nIt is Microsoft software, used under Microsoft's licence terms for the Office Deployment Tool (see $OdtPage).`n`nDo you accept Microsoft's licence terms?"
  if ((Show-Msg $q 'Office Deployment Tool' 'Question' 'YesNo') -ne 'Yes') { return $null }
  $part = "$dest.part"
  Log "Downloading $OdtCdn ..."
  [void](Wait-Task $wc.DownloadFileTaskAsync($OdtCdn, $part))
  if (-not (Test-MsSigned $part)) { Remove-Item $part -Force; throw 'the downloaded file is not signed by Microsoft' }
  Move-Item $part $dest -Force
  Log "Office Deployment Tool $((Get-Item $dest).VersionInfo.FileVersion) is ready." 'ok'
  $dest
}

function Set-Busy([bool]$on, $text = '') {
  $ui.Busy.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' })
  $ui.BusyText.Text = $text
  $ui.InstallText.Text = $(if ($on) { 'Installing...' } else { 'Install Office' })
  foreach ($k in 'BtnLoad', 'BtnReset', 'SourceBox', 'PathRow', 'ProductBox', 'ChannelBox', 'BitBox', 'LangBox', 'AppTiles', 'OptRemoveMsi', 'OptSilent', 'OptCloseApps', 'BtnAppsMain', 'BtnAppsAll', 'BtnAppsNone') { $ui[$k].IsEnabled = -not $on }
  if (-not $on) { Fix-Channel }
  Update-View
}

function Start-Install {
  if ($script:Proc) { return }
  $st = Get-State
  $names = ($Apps | Where-Object { $st.Apps -contains $_.Id } | ForEach-Object Name) -join ', '
  $q = "Install $(($Products | Where-Object Id -eq $st.Product).Name) ($($st.Bit)-bit) with:`n`n$names" + $(if ($st.RemoveMsi) { "`n`nOlder MSI Office will be removed first." } else { '' }) + $(if ($st.CloseApps) { "`nOpen Office apps will be closed - save your work." } else { '' })
  if ((Show-Msg $q 'Install Office' 'Question' 'YesNo') -ne 'Yes') { return }
  if (-not $testing) { $script:OdtExe = Get-Odt; if (-not $script:OdtExe) { Log 'Install stopped: Office setup needs Microsoft''s Office Deployment Tool.' 'warn'; return } }
  try { $src = Resolve-Source $st } catch { Log $_.Exception.Message 'error'; Dismount-Ours; Show-Msg $_.Exception.Message 'Office source' 'Warning'; return }
  try {
    New-Item -ItemType Directory -Force $WorkDir, $LogDir | Out-Null
    $xmlText = Build-Xml $st $src
    [IO.File]::WriteAllText($ConfigFile, $xmlText, (New-Object Text.UTF8Encoding($false)))
    # remember the disk image (configuration.xml only knows the drive letter it got)
    if ($st.Source -eq 'Iso') { [IO.File]::WriteAllText($IsoFile, $st.Path) } elseif (Test-Path $IsoFile) { Remove-Item $IsoFile }
    $ui.Xml.Text = $xmlText
    Log "Settings written to $ConfigFile"
  } catch { Log "Could not write the settings file: $($_.Exception.Message)" 'error'; Dismount-Ours; return }
  $script:LastCommand = "setup.exe /configure `"$ConfigFile`""
  if ($testing) { Log "Test mode - would run: $script:LastCommand" 'ok'; Dismount-Ours; return }
  try {
    $script:Proc = Start-Process -FilePath $script:OdtExe -ArgumentList "/configure `"$ConfigFile`"" -WorkingDirectory (Split-Path $script:OdtExe) -WindowStyle Hidden -PassThru
    $null = $script:Proc.Handle      # keeps the exit code readable later
    $script:Started = Get-Date
    Log "Office setup started ($script:LastCommand). This takes a while - keep this window open." 'ok'
    Set-Busy $true $(if ($st.Silent) { 'Installing quietly... 0 min' } else { 'Office setup window is open... 0 min' })
    $watch.Start()
  } catch { $script:Proc = $null; Log "Could not start Office setup: $($_.Exception.Message)" 'error'; Dismount-Ours }
}

$watch = New-Object Windows.Threading.DispatcherTimer; $watch.Interval = [TimeSpan]::FromSeconds(2)
$watch.Add_Tick({
  if (-not $script:Proc) { $watch.Stop(); return }
  $mins = [int][Math]::Floor(((Get-Date) - $script:Started).TotalMinutes)
  if (-not $script:Proc.HasExited) { $ui.BusyText.Text = ($ui.BusyText.Text -replace '\d+ min$', "$mins min"); return }
  $watch.Stop()
  $code = $script:Proc.ExitCode; $script:Proc = $null
  Dismount-Ours
  Set-Busy $false
  if ($code -eq 0) {
    Log "Office installed (took $mins min)." 'ok'
    $ui.BusyText.Text = 'Done. Open Word or Excel and sign in / enter the key to activate.'
    Show-Msg 'Office is installed. Open any Office app and sign in (Microsoft 365) or enter the product key to activate.' 'Done'
  } else {
    Log "Office setup ended with code $code. See 'Office setup logs' for details." 'error'
    $ui.BusyText.Text = "Setup ended with code $code."
    Show-Msg "Office setup ended with code $code.`n`nOpen 'Office setup logs' (bottom right) to see why." 'Office setup' 'Warning'
  }
})

$ui.BtnInstall.Add_Click({ Start-Install })
$ui.BtnAppsMain.Add_Click({ foreach ($cb in $ui.AppTiles.Children) { $cb.IsChecked = @('Word', 'Excel', 'PowerPoint', 'Access') -contains $cb.Tag }; Update-View })
$ui.BtnAppsAll.Add_Click({ foreach ($cb in $ui.AppTiles.Children) { $cb.IsChecked = $true }; Update-View })
$ui.BtnAppsNone.Add_Click({ foreach ($cb in $ui.AppTiles.Children) { $cb.IsChecked = $false }; Update-View })

# ---------------------------------------------------------------- about
function Add-AboutHeading($text) { $h = New-Text $text 12 'Faint' 'SemiBold'; $h.Margin = New-Object Windows.Thickness(0, 14, 0, 6); [void]$ui.AboutBody.Children.Add($h) }
function Add-AboutPara($text, $key = 'Text') { $p = New-Text $text 13 $key; $p.TextTrimming = 'None'; $p.TextWrapping = 'Wrap'; $p.Margin = New-Object Windows.Thickness(0, 0, 0, 4); [void]$ui.AboutBody.Children.Add($p) }
function Add-AboutRow($label, $value) {
  $g = New-Object Windows.Controls.Grid; $g.Margin = New-Object Windows.Thickness(0, 0, 0, 3)
  $c1 = New-Object Windows.Controls.ColumnDefinition; $c1.Width = New-Object Windows.GridLength(150); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition))
  $a = New-Text $label 13 'Sub'; $b = New-Text $value 13 'Text'; $b.TextTrimming = 'None'; $b.TextWrapping = 'Wrap'
  [Windows.Controls.Grid]::SetColumn($b, 1); [void]$g.Children.Add($a); [void]$g.Children.Add($b)
  [void]$ui.AboutBody.Children.Add($g)
}
function Build-About {
  $ui.AboutBody.Children.Clear()
  $ui.AboutVersion.Text = "Version $AppVersion   |   free and open source (MIT licence)"
  Add-AboutPara 'Installs Microsoft Office with only the apps you choose. It uses Microsoft''s own Office Deployment Tool (setup.exe), which is not included: it is downloaded from Microsoft the first time (you accept Microsoft''s licence terms for it). You still need a valid Office licence or Microsoft 365 account. Not affiliated with or endorsed by Microsoft.' 'Sub'
  Add-AboutHeading 'HOW TO USE'
  Add-AboutPara '1.  Choose where Office is: an .iso / .img file, a folder or drive, or a download from Microsoft.'
  Add-AboutPara '2.  Pick the Office product, update channel, 64 / 32-bit and language.'
  Add-AboutPara '3.  Tick the apps you want. Everything not ticked is left out.'
  Add-AboutPara '4.  Press Install Office. Keep this window open until it says Done.'
  Add-AboutHeading 'UNINSTALL'
  Add-AboutPara 'The Uninstall tab removes Office with Microsoft''s own setup, removes older MSI Office, and can force-clean what is left (like Microsoft''s OffScrub): service, scheduled tasks, program folders, registry keys, uninstall entries and shortcuts.'
  Add-AboutPara 'It can also remove Office licences / product keys and KMS settings, and scheduled tasks left by KMS activators. Press Preview first to see exactly what will be removed. Documents, templates and Outlook data files are never touched.'
  Add-AboutHeading 'GOOD TO KNOW'
  Add-AboutPara '-  The last choices are kept and loaded the next time you open the program.'
  Add-AboutPara '-  "Open settings file" loads any configuration.xml (for example an older one). "Save settings file only" writes one without installing.'
  Add-AboutPara '-  Volume products (LTSC) only work with their own LTSC channel; the program picks it for you.'
  Add-AboutPara '-  Office setup writes its own log; "Office setup logs" opens that folder.'
  Add-AboutHeading 'THIS COMPUTER'
  $os = ''
  try { $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'; $os = "$($cv.ProductName)"; if ([int]$cv.CurrentBuild -ge 22000) { $os = $os -replace 'Windows 10', 'Windows 11' }; if ($cv.DisplayVersion) { $os += " ($($cv.DisplayVersion), build $($cv.CurrentBuild))" } } catch { }
  $o = Find-Odt; $odtVer = $(if ($o) { (Get-Item $o).VersionInfo.FileVersion } else { 'not downloaded yet (fetched from Microsoft on first use)' })
  Add-AboutRow 'Computer' $PcName
  Add-AboutRow 'Windows' $os
  Add-AboutRow 'Office already here' $(Get-InstalledOffice)
  Add-AboutRow 'Deployment Tool' $odtVer
  Add-AboutRow 'Last settings' $ConfigFile
  Add-AboutRow 'Setup logs' $LogDir
}
function Get-InstalledOffice {
  try {
    $c2r = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop
    "$($c2r.ProductReleaseIds)  $($c2r.VersionToReport)  ($($c2r.Platform))"
  } catch { 'none (Click-to-Run)' }
}
function Show-About { Build-About; $ui.AboutLayer.Visibility = 'Visible' }
function Hide-About { $ui.AboutLayer.Visibility = 'Collapsed' }
$ui.BtnAbout.Add_Click({ Show-About })
$ui.BtnAboutClose.Add_Click({ Hide-About })
$ui.BtnAboutOk.Add_Click({ Hide-About })
$ui.AboutBackdrop.Add_MouseLeftButtonUp({ Hide-About })
$ui.SiteLink.Add_RequestNavigate({ param($s, $e) try { Start-Process $e.Uri.AbsoluteUri } catch { }; $e.Handled = $true })

# ---------------------------------------------------------------- uninstall page (engine: office-remove.ps1, runs as a hidden child process)
foreach ($n in 'TabInstall', 'TabUninstall', 'InstallPage', 'UninstallPage', 'UnSummary', 'UnSummarySub', 'BtnPreview', 'BtnUninstall', 'UninstallText', 'UnBusy', 'UnBusyText',
               'PreviewHead', 'PreviewScroll', 'PreviewList', 'BtnRescan', 'FoundList', 'UnNormal', 'UnMsi', 'UnForce', 'UnLic', 'UnAct') { $ui[$n] = $win.FindName($n) }
$EngineFile = Join-Path $PSScriptRoot 'office-remove.ps1'
$UnTicks = @(@('UnNormal', '-Normal', 'Uninstall Office normally (Microsoft''s setup)'), @('UnMsi', '-Msi', 'Remove older MSI Office'), @('UnForce', '-Force', 'Force clean-up of what is left'),
             @('UnLic', '-Licenses', 'Remove Office licences and product keys'), @('UnAct', '-Activators', 'Remove activator leftovers'))
$SectionNames = @{ normal = 'MICROSOFT''S UNINSTALL'; msi = 'OLDER MSI OFFICE'; force = 'FORCE CLEAN-UP'; licence = 'LICENCES AND KEYS'; activator = 'ACTIVATOR LEFTOVERS' }
$script:Eng = $null; $script:EngMode = ''; $script:EngLog = ''; $script:EngPos = 0; $script:EngRest = ''; $script:EngDone = $false; $script:EngStart = $null
$script:Previewed = $false; $script:ItemCount = 0; $script:LastSection = ''; $script:OnDone = $null

function Set-Page($name) {
  $un = ($name -eq 'Uninstall')
  $ui.InstallPage.Visibility = $(if ($un) { 'Collapsed' } else { 'Visible' })
  $ui.UninstallPage.Visibility = $(if ($un) { 'Visible' } else { 'Collapsed' })
  foreach ($b in 'BtnLoad', 'BtnReset') { $ui[$b].Visibility = $(if ($un) { 'Collapsed' } else { 'Visible' }) }
  if ($un -and -not $script:Previewed -and -not $script:Eng) { Start-Engine 'Preview' }
}
$ui.TabInstall.Add_Checked({ Set-Page 'Install' })
$ui.TabUninstall.Add_Checked({ Set-Page 'Uninstall' })

function Add-Found($kind, $text) {
  $row = New-Object Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'; $row.Margin = New-Object Windows.Thickness(0, 0, 0, 6)
  if ($Demo) { $text = $text -replace 'key ends \w+', 'key ends *****' }
  $chip = switch ($kind) { 'c2r' { New-Chip 'Microsoft 365 / Click-to-Run' 'InfoBg' 'InfoFg' } 'msi' { New-Chip 'MSI Office' 'InfoBg' 'InfoFg' } 'licence' { New-Chip 'Licence' 'OkBg' 'OkFg' } 'activator' { New-Chip 'Activator task' 'WarnBg' 'WarnFg' } default { New-Chip $kind 'NoBg' 'NoFg' } }
  $chip.VerticalAlignment = 'Center'
  $t = New-Text $text 13 'Text'; $t.VerticalAlignment = 'Center'; $t.Margin = New-Object Windows.Thickness(4, 0, 0, 0)
  [void]$row.Children.Add($chip); [void]$row.Children.Add($t)
  [void]$ui.FoundList.Children.Add($row)
}
function Add-PreviewItem($section, $text) {
  if ($section -ne $script:LastSection) {
    $h = New-Text $(if ($SectionNames[$section]) { $SectionNames[$section] } else { $section }) 11 'Faint' 'SemiBold'
    $h.Margin = New-Object Windows.Thickness(0, $(if ($script:LastSection) { 10 } else { 0 }), 0, 4)
    [void]$ui.PreviewList.Children.Add($h); $script:LastSection = $section
  }
  $none = $text -match '^(Nothing|No )'
  $t = New-Text $text 12 $(if ($none) { 'Faint' } else { 'Sub' }); $t.TextTrimming = 'None'; $t.TextWrapping = 'Wrap'; $t.Margin = New-Object Windows.Thickness(0, 0, 0, 2)
  [void]$ui.PreviewList.Children.Add($t)
  if (-not $none) { $script:ItemCount++ }
}

function Set-UnBusy([bool]$on, $text = '') {
  $ui.UnBusy.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' })
  $ui.UnBusyText.Text = $text
  $running = $on -and $script:EngMode -eq 'Run'
  $ui.UninstallText.Text = $(if ($running) { 'Removing...' } else { 'Uninstall Office' })
  foreach ($k in 'BtnPreview', 'BtnRescan', 'UnNormal', 'UnMsi', 'UnForce', 'UnLic', 'UnAct') { $ui[$k].IsEnabled = -not $on }
  $ui.TabInstall.IsEnabled = -not $running
  Update-UnButtons
}
function Update-UnButtons {
  $any = [bool]($UnTicks | Where-Object { $ui[$_[0]].IsChecked })
  $ui.BtnUninstall.IsEnabled = $any -and -not $script:Eng
}

function Start-Engine($mode) {
  if ($script:Eng) { return }
  if ($script:Proc) { Log 'Office setup is running - wait until it finishes.' 'warn'; return }
  if ($mode -eq 'Run' -and $ui.UnNormal.IsChecked -and -not $FakeOffice) {
    $script:OdtExe = Get-Odt
    if (-not $script:OdtExe) { Log 'Uninstall stopped: the normal uninstall needs Microsoft''s Office Deployment Tool. Untick "Uninstall Office normally" to use only the force clean-up.' 'warn'; return }
  }
  try {
    New-Item -ItemType Directory -Force $WorkDir | Out-Null
    $script:EngLog = Join-Path $WorkDir ('remove-{0}-{1:yyyyMMdd-HHmmss}.log' -f $mode.ToLower(), (Get-Date))
    [IO.File]::WriteAllText($script:EngLog, '')
  } catch { Log "Could not write in $WorkDir : $($_.Exception.Message)" 'error'; return }
  $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$EngineFile`"", '-Mode', $mode, '-LogFile', "`"$script:EngLog`"", '-OdtExe', "`"$script:OdtExe`"", '-WorkDir', "`"$WorkDir`"")
  foreach ($t in $UnTicks) { if ($ui[$t[0]].IsChecked) { $a += $t[1] } }
  if ($FakeOffice) { $a += @('-FakeRoot', "`"$FakeOffice`"") }
  $script:EngMode = $mode; $script:EngPos = 0; $script:EngRest = ''; $script:EngDone = $false; $script:EngStart = Get-Date
  $ui.FoundList.Children.Clear(); $ui.PreviewList.Children.Clear(); $script:LastSection = ''; $script:ItemCount = 0
  if ($mode -eq 'Run') { $ui.PreviewHead.Text = 'WHAT WAS DONE' } else { $ui.PreviewHead.Text = 'WHAT WILL BE REMOVED' }
  try {
    $script:Eng = Start-Process powershell.exe -ArgumentList $a -WindowStyle Hidden -PassThru
    $null = $script:Eng.Handle
  } catch { $script:Eng = $null; Log "Could not start the removal engine: $($_.Exception.Message)" 'error'; return }
  if ($mode -eq 'Run') { Log 'Removing Office ... keep this window open.' 'ok'; Set-UnBusy $true 'Removing Office... 0 min' }
  else { Set-UnBusy $true 'Checking this PC...' }
  $engTimer.Start()
}

function Read-Engine {
  $txt = ''
  try {
    $fs = [IO.File]::Open($script:EngLog, 'Open', 'Read', 'ReadWrite')
    try { [void]$fs.Seek($script:EngPos, 'Begin'); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $txt = $sr.ReadToEnd(); $script:EngPos = $fs.Length } finally { $fs.Close() }
  } catch { return }
  if (-not $txt) { return }
  $parts = ($script:EngRest + $txt) -split "`r?`n"
  $script:EngRest = $parts[$parts.Count - 1]
  for ($i = 0; $i -lt $parts.Count - 1; $i++) { Use-EngineLine $parts[$i] }
}
function Use-EngineLine($line) {
  if (-not $line) { return }
  $p = $line -split "`t", 3
  switch ($p[0]) {
    'INFO' { if ($p[2]) { Add-Found $p[1] $p[2] } }
    'ITEM' { Add-PreviewItem $p[1] $p[2] }
    'LOG' {
      Log $p[2] $p[1]
      if ($script:EngMode -eq 'Run' -and $p[1] -ne 'info') { Add-PreviewItem 'done' $p[2] }
    }
    'DONE' { $script:EngDone = $true; Complete-Engine $p[1] $p[2] }
  }
}
function Complete-Engine($kind, $info) {
  $engTimer.Stop(); $script:Eng = $null
  Set-UnBusy $false
  if (-not $ui.FoundList.Children.Count) { $e = New-Text 'No Office found on this PC.' 13 'Faint'; [void]$ui.FoundList.Children.Add($e) }
  if ($kind -eq 'preview') {
    $script:Previewed = $true
    $ui.UnSummary.Text = $(if ($script:ItemCount) { "$($script:ItemCount) item(s) to remove" } else { 'Nothing to remove' })
    $ui.UnSummarySub.Text = 'with the ticks on the left. Change a tick, then press Preview to update the list.'
  } elseif ($kind -eq 'run') {
    $h = @{}; foreach ($kv in "$info" -split ' ') { $k, $v = $kv -split '=', 2; if ($k) { $h[$k] = $v } }
    $mins = [int][Math]::Floor(((Get-Date) - $script:EngStart).TotalMinutes)
    $msg = "Done in $mins min. Removed $($h.removed) item(s)" + $(if ([int]$h.failed) { ", $($h.failed) could not be removed." } else { '.' })
    Log $msg $(if ([int]$h.failed) { 'warn' } else { 'ok' })
    $ui.UnSummary.Text = 'Finished'; $ui.UnSummarySub.Text = $msg
    $ui.SubTitle.Text = "Install only the Office apps you need   |   $PcName   |   Office now: $(Get-InstalledOffice)"
    $restart = "$($h.restart)" -eq 'True' -or [int]$h.failed
    Show-Msg ($msg + $(if ($restart) { "`n`nRestart Windows, then run Uninstall again to clear what was in use." } else { "`n`nRestart Windows before installing Office again." })) 'Uninstall Office' $(if ([int]$h.failed) { 'Warning' } else { 'Information' }) | Out-Null
  } else {
    Log 'The removal engine stopped unexpectedly. See the activity log above.' 'error'
  }
  if ($script:OnDone) { & $script:OnDone $kind $info }
}
$engTimer = New-Object Windows.Threading.DispatcherTimer; $engTimer.Interval = [TimeSpan]::FromMilliseconds(400)
$engTimer.Add_Tick({
  if (-not $script:Eng) { $engTimer.Stop(); return }
  Read-Engine
  if ($script:Eng -and $script:EngMode -eq 'Run') { $ui.UnBusyText.Text = "Removing Office... $([int][Math]::Floor(((Get-Date) - $script:EngStart).TotalMinutes)) min" }
  $e = $script:Eng
  if ($e -and $e.HasExited) { Start-Sleep -Milliseconds 100; Read-Engine; if ($script:Eng -eq $e -and -not $script:EngDone) { Complete-Engine 'crashed' '' } }
})

function Start-Uninstall {
  $chosen = @($UnTicks | Where-Object { $ui[$_[0]].IsChecked } | ForEach-Object { "-  $($_[2])" })
  if (-not $chosen) { Log 'Tick at least one thing to remove.' 'warn'; return }
  $msg = "Remove Office from this PC?`n`n$($chosen -join "`n")`n`nOpen Word, Excel and other Office apps will be closed - unsaved work is lost. Documents, templates and Outlook data files are not touched."
  if ($ui.UnLic.IsChecked) { $msg += "`n`nOffice will have to be activated again afterwards." }
  if ((Show-Msg $msg 'Uninstall Office' 'Warning' 'YesNo') -ne 'Yes') { return }
  if ($testing -and -not $FakeOffice) { Log 'Test mode - Office would be removed now (nothing was changed).' 'ok'; return }
  Start-Engine 'Run'
}
$ui.BtnPreview.Add_Click({ Start-Engine 'Preview' })
$ui.BtnRescan.Add_Click({ Start-Engine 'Preview' })
$ui.BtnUninstall.Add_Click({ Start-Uninstall })
foreach ($t in $UnTicks) { $ui[$t[0]].Add_Click({ Update-UnButtons; if ($script:Previewed) { $ui.PreviewHead.Text = 'WHAT WILL BE REMOVED  (press Preview to update)' } }) }

# uninstall self-test: preview, then (with -FakeOffice) a run on the fake Office, then the preview again
if ($TestUninstall) {
  function TU($m) { if ($AutoTestLog) { Add-Content $AutoTestLog "TEST $m" } }
  $script:DoneCount = 0
  $script:OnDone = {
    param($kind, $info)
    $script:DoneCount++
    $items = @($ui.PreviewList.Children | Where-Object { $_.FontSize -eq 12 } | ForEach-Object { $_.Text })
    TU "done#$($script:DoneCount) $kind $info | found=$($ui.FoundList.Children.Count) items=$($script:ItemCount) summary='$($ui.UnSummary.Text)'"
    foreach ($i in $items) { TU "   $i" }
    if ($SelfTestShot) { $script:ShotTimer = New-Object Windows.Threading.DispatcherTimer; $script:ShotTimer.Interval = [TimeSpan]::FromMilliseconds(500); $script:ShotTimer.Add_Tick({ $script:ShotTimer.Stop(); Save-Shot $SelfTestShot; $win.Close() }); $script:ShotTimer.Start(); return }
    if ($script:DoneCount -eq 1) {
      $ui.UnLic.IsChecked = $true; $ui.UnAct.IsChecked = $true
      Start-Uninstall
      if (-not $FakeOffice) { $win.Close() }
      return
    }
    if ($kind -eq 'run') { Start-Engine 'Preview'; return }
    $win.Close()
  }
}

# ---------------------------------------------------------------- wiring
$ui.BtnTheme.Add_Click({ Set-Theme $(if ($cfg.Theme -eq 'Dark') { 'Light' } else { 'Dark' }); Save-Settings; Update-View; Log "Theme: $($cfg.Theme)." })
$win.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Escape') { Hide-About } })
$win.Add_SourceInitialized({ Set-Theme $cfg.Theme })
$win.Add_Closing({ param($s, $e)
  if (($script:Proc -and -not $script:Proc.HasExited) -or ($script:Eng -and $script:EngMode -eq 'Run' -and -not $script:Eng.HasExited)) {
    Show-Msg 'Office setup or the uninstall is still running. Wait until it finishes before closing this window.' 'Office Custom Installer' 'Warning' | Out-Null
    $e.Cancel = $true
  }
})
$win.Add_Closed({ $watch.Stop(); $engTimer.Stop(); if ($script:Eng -and -not $script:Eng.HasExited) { try { $script:Eng.Kill() } catch { } } })

# ---------------------------------------------------------------- testing hooks
function Invoke-Click($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Save-Shot($file) {
  Add-Type -AssemblyName System.Drawing
  $win.Topmost = $true; $win.Activate(); $win.UpdateLayout()
  $el = $win.Content
  $p0 = $el.PointToScreen((New-Object Windows.Point 0, 0)); $p1 = $el.PointToScreen((New-Object Windows.Point $el.ActualWidth, $el.ActualHeight))
  $w = [int]($p1.X - $p0.X); $h = [int]($p1.Y - $p0.Y)
  $bmp = New-Object Drawing.Bitmap $w, $h; $g = [Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen([int]$p0.X, [int]$p0.Y, 0, 0, (New-Object Drawing.Size $w, $h)); $g.Dispose()
  $bmp.Save($file, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
if (($AutoTestLog -or $SelfTestShot) -and -not $TestUninstall -and -not $OdtTest) {
  $win.Add_ContentRendered({
    $script:TestTimer = New-Object Windows.Threading.DispatcherTimer; $script:TestTimer.Interval = [TimeSpan]::FromMilliseconds(600)
    $script:TestTimer.Add_Tick({
      $script:TestTimer.Stop()
      try {
        if ($AutoTestLog) {
          function T($m) { Add-Content $AutoTestLog "TEST $m" }
          $s0 = Get-State
          T "start: source=$($s0.Source) product=$($s0.Product) channel=$($s0.Channel) apps=$($s0.Apps -join ',') installEnabled=$($ui.BtnInstall.IsEnabled) warn='$($ui.WarnText.Text)'"
          [void](Set-Choice $ui.ProductBox 'ProPlus2021Volume'); T "2021 volume -> channel=$(Get-Choice $ui.ChannelBox) enabled=$(($ui.ChannelBox.Items | Where-Object IsEnabled | ForEach-Object Tag) -join ',')"
          [void](Set-Choice $ui.ProductBox 'O365BusinessRetail'); T "business -> channel=$(Get-Choice $ui.ChannelBox)"
          [void](Set-Choice $ui.SourceBox 'Online'); T "online -> pathRow=$($ui.PathRow.Visibility) installEnabled=$($ui.BtnInstall.IsEnabled)"
          Invoke-Click $ui.BtnAppsNone; T "none -> installEnabled=$($ui.BtnInstall.IsEnabled) warn='$($ui.WarnText.Text)'"
          Invoke-Click $ui.BtnAppsMain; T "usual4 -> apps=$((Get-State).Apps -join ',')"
          $ui.OptCloseApps.IsChecked = $true; Update-View
          Invoke-Click $ui.BtnInstall
          T "installed config exists=$(Test-Path $ConfigFile)"
          $back = Read-ConfigFile $ConfigFile
          T "reload: source=$($back.Source) product=$($back.Product) channel=$($back.Channel) apps=$($back.Apps -join ',') msi=$($back.RemoveMsi) close=$($back.CloseApps)"
          [void](Set-Choice $ui.SourceBox 'Folder'); $ui.PathBox.Text = 'C:\Windows'; T "folder C:\Windows -> warn='$($ui.WarnText.Text)'"
          $before = $win.Resources['CardBg'].Color; Invoke-Click $ui.BtnTheme; T "theme: $before -> $($win.Resources['CardBg'].Color)"; Invoke-Click $ui.BtnTheme
          Invoke-Click $ui.BtnAbout; T "about visible=$($ui.AboutLayer.Visibility) rows=$($ui.AboutBody.Children.Count)"; Hide-About
          T "xml parses: $(try { [void]([xml]$ui.Xml.Text); 'yes' } catch { 'NO ' + $_ })"
        }
        if ($SelfTestShot) {
          if ($ShowAbout) { Show-About }; if ($ShowDropdown) { $ui.ProductBox.IsDropDownOpen = $true }
          $script:ShotTimer = New-Object Windows.Threading.DispatcherTimer; $script:ShotTimer.Interval = [TimeSpan]::FromMilliseconds(800)
          $script:ShotTimer.Add_Tick({ $script:ShotTimer.Stop(); Save-Shot $SelfTestShot; $win.Close() }); $script:ShotTimer.Start(); return
        }
      } catch { if ($AutoTestLog) { Add-Content $AutoTestLog "ERROR: $_ $($_.InvocationInfo.PositionMessage)" } }
      $win.Close()
    })
    $script:TestTimer.Start()
  })
}

if ($OdtTest) {
  $win.Add_ContentRendered({
    $r = Get-Odt
    if ($AutoTestLog) { Add-Content $AutoTestLog "TEST odt -> '$r' signed=$(if ($r) { Test-MsSigned $r } else { '-' })" }
    $win.Close()
  })
}

# ---------------------------------------------------------------- start
$ui.SubTitle.Text = "Install only the Office apps you need   |   $PcName   |   Office now: $(Get-InstalledOffice)"
Set-State (Get-DefaultState)
if (Test-Path $ConfigFile) { if (Load-From $ConfigFile -Quiet) { Log "Loaded your last choices ($ConfigFile)." } }
Log 'Ready. Choose the source and apps, then press Install Office.'
if ($StartPage -eq 'Uninstall' -or $TestUninstall) { $ui.TabUninstall.IsChecked = $true }
[void]$win.ShowDialog()
