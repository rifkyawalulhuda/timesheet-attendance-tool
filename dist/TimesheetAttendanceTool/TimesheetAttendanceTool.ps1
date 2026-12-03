[CmdletBinding()]
param(
    [switch]$SelfTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not $SelfTest) {
    foreach ($commandLineArg in [System.Environment]::GetCommandLineArgs()) {
        if ($commandLineArg -eq '-SelfTest') {
            $SelfTest = [switch]$true
            break
        }
    }
}

$script:AppVersion = '1.0.2'
$script:AppTitle = 'Timesheet Attendance Tool'

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Xaml

if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    if ([string]::IsNullOrWhiteSpace($PSCommandPath)) {
        throw 'Aplikasi harus dijalankan pada thread STA.'
    }

    $relaunchArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', $PSCommandPath)
    if ($SelfTest) {
        $relaunchArgs += '-SelfTest'
    }
    Start-Process -FilePath 'powershell.exe' -ArgumentList $relaunchArgs -Wait
    exit 0
}

Add-Type -TypeDefinition @"
using System;
using System.Diagnostics;
using System.Collections.Generic;
using System.Text;

public sealed class AsyncProcessRunner : IDisposable
{
    private readonly Process _process;
    private readonly StringBuilder _stdout = new StringBuilder();
    private readonly StringBuilder _stderr = new StringBuilder();
    private readonly Queue<string> _stdoutQueue = new Queue<string>();
    private readonly Queue<string> _stderrQueue = new Queue<string>();
    private readonly object _sync = new object();

    private AsyncProcessRunner(Process process)
    {
        _process = process;
        _process.OutputDataReceived += (_, e) =>
        {
            if (e.Data == null) return;
            lock (_sync)
            {
                _stdout.AppendLine(e.Data);
                _stdoutQueue.Enqueue(e.Data);
            }
        };
        _process.ErrorDataReceived += (_, e) =>
        {
            if (e.Data == null) return;
            lock (_sync)
            {
                _stderr.AppendLine(e.Data);
                _stderrQueue.Enqueue(e.Data);
            }
        };
    }

    public static AsyncProcessRunner Start(string fileName, string arguments, string workingDirectory)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = fileName,
            Arguments = arguments,
            WorkingDirectory = workingDirectory,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };

        var process = new Process { StartInfo = startInfo };
        var runner = new AsyncProcessRunner(process);
        process.Start();
        process.BeginOutputReadLine();
        process.BeginErrorReadLine();
        return runner;
    }

    public bool HasExited
    {
        get { return _process.HasExited; }
    }

    public int ExitCode
    {
        get { return _process.HasExited ? _process.ExitCode : 0; }
    }

    public string StandardOutput
    {
        get
        {
            lock (_sync) { return _stdout.ToString(); }
        }
    }

    public string StandardError
    {
        get
        {
            lock (_sync) { return _stderr.ToString(); }
        }
    }

    public string[] DequeueStandardOutputLines()
    {
        lock (_sync)
        {
            var lines = _stdoutQueue.ToArray();
            _stdoutQueue.Clear();
            return lines;
        }
    }

    public string[] DequeueStandardErrorLines()
    {
        lock (_sync)
        {
            var lines = _stderrQueue.ToArray();
            _stderrQueue.Clear();
            return lines;
        }
    }

    public void WaitForExit()
    {
        _process.WaitForExit();
    }

    public bool WaitForExit(int milliseconds)
    {
        return _process.WaitForExit(milliseconds);
    }

    public void Kill()
    {
        try
        {
            if (!_process.HasExited)
            {
                _process.Kill();
            }
        }
        catch
        {
        }
    }

    public void Dispose()
    {
        try
        {
            _process.Dispose();
        }
        catch
        {
        }
    }
}
"@

$script:AppRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($script:AppRoot)) {
    $script:AppRoot = Split-Path -Parent ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
}

$script:SingleScriptPath = Join-Path $script:AppRoot 'scripts\convert-timesheet-upload.ps1'
$script:BatchScriptPath = Join-Path $script:AppRoot 'scripts\convert-timesheet-upload-batch.ps1'
$script:PreviewScriptPath = Join-Path $script:AppRoot 'scripts\list-timesheet-employees.ps1'
$script:ConfigPath = Join-Path $script:AppRoot 'TimesheetAttendanceTool.context.json'

$script:StateRoot = Join-Path $env:LOCALAPPDATA 'TimesheetAttendanceTool'
$script:StatePath = Join-Path $script:StateRoot 'user-state.json'
$script:LogRoot = Join-Path $script:StateRoot 'logs'

foreach ($requiredPath in @($script:SingleScriptPath, $script:BatchScriptPath, $script:PreviewScriptPath)) {
    if (-not (Test-Path -LiteralPath $requiredPath)) {
        throw "Worker script not found: $requiredPath"
    }
}

if (-not (Test-Path -LiteralPath $script:StateRoot)) {
    New-Item -ItemType Directory -Path $script:StateRoot -Force | Out-Null
}
if (-not (Test-Path -LiteralPath $script:LogRoot)) {
    New-Item -ItemType Directory -Path $script:LogRoot -Force | Out-Null
}

try {
    $logCutoff = (Get-Date).AddDays(-30)
    Get-ChildItem -LiteralPath $script:LogRoot -Filter '*.log' -File -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt $logCutoff } |
        Remove-Item -Force -ErrorAction SilentlyContinue
}
catch {
}

$script:EmployeeLookupCache = @{}
$script:IsResolvingTargetName = $false
$script:CancelRequested = $false
$script:RunStopFile = ''
$script:RunActive = $false
$script:LastOutputPath = ''
$script:LastOutputDirectory = ''
$script:HasOutput = $false
$script:BannerAction1 = $null
$script:BannerAction2 = $null
$script:Window = $null
$script:ThemeName = 'Light'

function Get-Config {
    $defaults = @{
        SourcePath = ''
        TemplatePath = ''
        Mode = 'Single Employee'
        OutputPath = ''
        OutputDirectory = ''
        TargetNik = ''
        TargetName = ''
        SkipEmptyDates = $false
    }

    if (-not (Test-Path -LiteralPath $script:ConfigPath)) {
        return $defaults
    }

    try {
        $rawConfig = Get-Content -LiteralPath $script:ConfigPath -Raw | ConvertFrom-Json
    }
    catch {
        return $defaults
    }

    return @{
        SourcePath = [string]$rawConfig.SourcePath
        TemplatePath = [string]$rawConfig.TemplatePath
        Mode = if ([string]::IsNullOrWhiteSpace([string]$rawConfig.Mode)) { 'Single Employee' } else { [string]$rawConfig.Mode }
        OutputPath = [string]$rawConfig.OutputPath
        OutputDirectory = [string]$rawConfig.OutputDirectory
        TargetNik = [string]$rawConfig.TargetNik
        TargetName = [string]$rawConfig.TargetName
        SkipEmptyDates = [bool]$rawConfig.SkipEmptyDates
    }
}

function Save-Config {
    param([hashtable]$Config)

    $Config | ConvertTo-Json | Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8
}

function Get-UserState {
    $defaults = @{
        Theme = 'Light'
        RecentSources = @()
        RecentTemplates = @()
        WindowWidth = 1120
        WindowHeight = 780
    }

    if (-not (Test-Path -LiteralPath $script:StatePath)) {
        return $defaults
    }

    try {
        $raw = Get-Content -LiteralPath $script:StatePath -Raw | ConvertFrom-Json
    }
    catch {
        return $defaults
    }

    $theme = [string]$raw.Theme
    if ($theme -notin @('Light', 'Dark')) {
        $theme = 'Light'
    }

    return @{
        Theme = $theme
        RecentSources = @($raw.RecentSources | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        RecentTemplates = @($raw.RecentTemplates | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        WindowWidth = if ([double]$raw.WindowWidth -gt 900) { [double]$raw.WindowWidth } else { 1120 }
        WindowHeight = if ([double]$raw.WindowHeight -gt 600) { [double]$raw.WindowHeight } else { 780 }
    }
}

function Save-UserState {
    $payload = @{
        Theme = $script:UserState.Theme
        RecentSources = @($script:UserState.RecentSources)
        RecentTemplates = @($script:UserState.RecentTemplates)
        WindowWidth = [double]$script:UserState.WindowWidth
        WindowHeight = [double]$script:UserState.WindowHeight
    }

    try {
        $payload | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $script:StatePath -Encoding UTF8
    }
    catch {
    }
}

function Add-RecentPath {
    param(
        [ValidateSet('Sources', 'Templates')]
        [string]$Kind,
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return
    }

    $property = 'Recent' + $Kind
    $current = @($script:UserState[$property] | Where-Object { $_ -ne $Path })
    $updated = @($Path) + $current
    $script:UserState[$property] = @($updated | Select-Object -First 5)
    Save-UserState
}

function New-ThemeDictionary {
    param([ValidateSet('Light', 'Dark')][string]$Theme)

    $palette = if ($Theme -eq 'Dark') {
        @{
            BgBrush = '#0B1220'
            SurfaceBrush = '#111A2B'
            BorderBrush2 = '#1E293B'
            TextBrush = '#E2E8F0'
            MutedBrush = '#94A3B8'
            PrimaryBrush = '#3B82F6'
            PrimaryHoverBrush = '#60A5FA'
            SuccessBrush = '#22C55E'
            WarningBrush = '#F59E0B'
            DangerBrush = '#EF4444'
            PrimarySoftBrush = '#223B82F6'
            CodeBgBrush = '#0F172A'
        }
    }
    else {
        @{
            BgBrush = '#F1F5F9'
            SurfaceBrush = '#FFFFFF'
            BorderBrush2 = '#E2E8F0'
            TextBrush = '#0F172A'
            MutedBrush = '#64748B'
            PrimaryBrush = '#2563EB'
            PrimaryHoverBrush = '#1D4ED8'
            SuccessBrush = '#16A34A'
            WarningBrush = '#D97706'
            DangerBrush = '#DC2626'
            PrimarySoftBrush = '#142563EB'
            CodeBgBrush = '#F8FAFC'
        }
    }

    $dictionary = New-Object System.Windows.ResourceDictionary
    foreach ($key in $palette.Keys) {
        $brush = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString([string]$palette[$key]))
        $brush.Freeze()
        $dictionary.Add($key, $brush)
    }

    return $dictionary
}

function Set-AppTheme {
    param([ValidateSet('Light', 'Dark')][string]$Theme)

    $script:ThemeName = $Theme
    $script:UserState.Theme = $Theme

    $dictionary = New-ThemeDictionary -Theme $Theme
    if ($null -ne $script:Window) {
        $script:Window.Resources.MergedDictionaries.Clear()
        $script:Window.Resources.MergedDictionaries.Add($dictionary)
    }

    if ($null -ne $script:ThemeButton) {
        $script:ThemeButton.Content = if ($Theme -eq 'Dark') { 'Tema: Gelap' } else { 'Tema: Terang' }
    }

    Save-UserState
}

function Add-LogLine {
    param(
        [string]$Message,
        [ValidateSet('Info', 'Status', 'Error', 'Warn')]
        [string]$Level = 'Info'
    )

    $timestamp = Get-Date -Format 'HH:mm:ss'
    $prefix = switch ($Level) {
        'Error' { 'ERROR' }
        'Warn' { 'WARN ' }
        'Status' { 'STATUS' }
        default { 'INFO ' }
    }

    $line = "[$timestamp] $prefix $Message"
    $skipDisplay = $Message.StartsWith('{')
    $displayLine = if ($Message.Length -gt 150) { '[' + $timestamp + '] ' + $prefix + ' ' + $Message.Substring(0, 147) + '...' } else { $line }
    if (-not $skipDisplay) {
        $script:LogTextBox.AppendText($displayLine + "`r`n")
        $script:LogTextBox.ScrollToEnd()
    }

    try {
        $logFile = Join-Path $script:LogRoot ((Get-Date -Format 'yyyy-MM-dd') + '.log')
        Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8
    }
    catch {
    }
}

function Set-FieldError {
    param(
        [object]$Border,
        [object]$ErrorText,
        [string]$Message
    )

    if ($null -eq $Border) {
        return
    }

    $isShape = $Border -is [System.Windows.Shapes.Shape]

    if ([string]::IsNullOrWhiteSpace($Message)) {
        if ($isShape) {
            $Border.Stroke = $script:Window.Resources['BorderBrush2']
            $Border.StrokeThickness = 1
        }
        else {
            $Border.BorderBrush = $script:Window.Resources['BorderBrush2']
        }
        if ($null -ne $ErrorText) {
            $ErrorText.Visibility = 'Collapsed'
            $ErrorText.Text = ''
        }
        return
    }

    if ($isShape) {
        $Border.Stroke = $script:Window.Resources['DangerBrush']
        $Border.StrokeThickness = 2
    }
    else {
        $Border.BorderBrush = $script:Window.Resources['DangerBrush']
    }

    if ($null -ne $ErrorText) {
        $ErrorText.Text = '! ' + $Message
        $ErrorText.Visibility = 'Visible'
    }
}

function Test-FormState {
    $errors = New-Object System.Collections.Generic.List[object]
    $mode = Get-SelectedMode
    $sourcePath = $script:SourceTextBox.Text.Trim()
    $templatePath = $script:TemplateTextBox.Text.Trim()
    $nik = $script:NikTextBox.Text.Trim()
    $outputPath = $script:OutputFileTextBox.Text.Trim()
    $outputDirectory = $script:OutputDirTextBox.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($sourcePath)) {
        $errors.Add(@{ Field = 'Source'; Message = 'Pilih file timesheet (.xls atau .xlsx).' })
    }
    elseif (-not (Test-Path -LiteralPath $sourcePath)) {
        $errors.Add(@{ Field = 'Source'; Message = 'File tidak ditemukan. Pilih ulang file source.' })
    }

    if ([string]::IsNullOrWhiteSpace($templatePath)) {
        $errors.Add(@{ Field = 'Template'; Message = 'Pilih file template upload (.xlsx).' })
    }
    elseif (-not (Test-Path -LiteralPath $templatePath)) {
        $errors.Add(@{ Field = 'Template'; Message = 'File template tidak ditemukan. Pilih ulang.' })
    }

    if ($mode -eq 'Single Employee') {
        if ([string]::IsNullOrWhiteSpace($nik)) {
            $errors.Add(@{ Field = 'Nik'; Message = 'Isi NIK karyawan untuk mode Satu Karyawan.' })
        }
        elseif ($script:NikLookupDone -and -not $script:NikResolved) {
            $errors.Add(@{ Field = 'Nik'; Message = ('NIK ' + $nik + ' tidak ditemukan di source. Cek di Preview.') })
        }
    }

    if ($mode -in @('Single Employee', 'Combined', 'Both') -and [string]::IsNullOrWhiteSpace($outputPath)) {
        $errors.Add(@{ Field = 'OutputFile'; Message = 'Tentukan lokasi file output.' })
    }

    if ($mode -in @('Per Employee', 'Both') -and [string]::IsNullOrWhiteSpace($outputDirectory)) {
        $errors.Add(@{ Field = 'OutputDir'; Message = 'Tentukan folder output per karyawan.' })
    }

    return $errors
}

function Test-HasOutputTarget {
    $mode = Get-SelectedMode
    $filePath = $script:OutputFileTextBox.Text.Trim()
    $dirPath = $script:OutputDirTextBox.Text.Trim()

    if ($mode -eq 'Single Employee' -or $mode -eq 'Combined') {
        return (-not [string]::IsNullOrWhiteSpace($filePath)) -and (Test-Path -LiteralPath $filePath -PathType Leaf)
    }
    if ($mode -eq 'Per Employee') {
        return (-not [string]::IsNullOrWhiteSpace($dirPath)) -and (Test-Path -LiteralPath $dirPath -PathType Container)
    }

    $hasFile = (-not [string]::IsNullOrWhiteSpace($filePath)) -and (Test-Path -LiteralPath $filePath -PathType Leaf)
    $hasDir = (-not [string]::IsNullOrWhiteSpace($dirPath)) -and (Test-Path -LiteralPath $dirPath -PathType Container)
    return ($hasFile -or $hasDir)
}

function Update-ConvertEnabled {
    $formErrors = @(Test-FormState)
    $hasErrors = $formErrors.Count -gt 0
    $script:ConvertButton.IsEnabled = (-not $script:RunActive) -and (-not $hasErrors)
    $script:PreviewButton.IsEnabled = (-not $script:RunActive)
    $script:OpenOutputButton.IsEnabled = (-not $script:RunActive) -and $script:HasOutput -and (Test-HasOutputTarget)
}

function Get-SelectedMode {
    if ($script:ModeSingle.IsChecked) { return 'Single Employee' }
    if ($script:ModeCombined.IsChecked) { return 'Combined' }
    if ($script:ModePer.IsChecked) { return 'Per Employee' }
    return 'Both'
}

function Set-SelectedMode {
    param([string]$Mode)

    $script:ModeSingle.IsChecked = $Mode -eq 'Single Employee'
    $script:ModeCombined.IsChecked = $Mode -eq 'Combined'
    $script:ModePer.IsChecked = $Mode -eq 'Per Employee'
    $script:ModeBoth.IsChecked = $Mode -eq 'Both'
}

function Update-ModeUi {
    param([string]$Mode)

    $isSingle = $Mode -eq 'Single Employee'
    $isCombinedLike = $Mode -in @('Single Employee', 'Combined', 'Both')
    $isDirectoryLike = $Mode -in @('Per Employee', 'Both')

    $script:NikPanel.Visibility = if ($isSingle) { 'Visible' } else { 'Collapsed' }
    $script:OutputFilePanel.Visibility = if ($isCombinedLike) { 'Visible' } else { 'Collapsed' }
    $script:OutputDirPanel.Visibility = if ($isDirectoryLike) { 'Visible' } else { 'Collapsed' }

    $script:ModeHint.Text = switch ($Mode) {
        'Single Employee' { 'Satu karyawan: ambil satu NIK dari source dan tulis ke satu file.' }
        'Combined' { 'Gabung: semua karyawan di source ditulis ke satu file upload.' }
        'Per Employee' { 'Per karyawan: satu file .xlsx untuk setiap karyawan di source.' }
        default { 'Keduanya: buat file gabungan sekaligus file per karyawan.' }
    }

    if ($isCombinedLike -and [string]::IsNullOrWhiteSpace($script:OutputFileTextBox.Text)) {
        $script:OutputFileTextBox.Text = Get-DefaultCombinedOutputPath -SourcePath $script:SourceTextBox.Text.Trim()
    }
    if ($isDirectoryLike -and [string]::IsNullOrWhiteSpace($script:OutputDirTextBox.Text)) {
        $script:OutputDirTextBox.Text = Get-DefaultPerEmployeeOutputDirectory -SourcePath $script:SourceTextBox.Text.Trim()
    }

    Update-ConvertEnabled
}

function Get-DefaultCombinedOutputPath {
    param([string]$SourcePath)

    if ([string]::IsNullOrWhiteSpace($SourcePath)) {
        return ''
    }

    $sourceDir = Split-Path -Parent $SourcePath
    $sourceBaseName = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    return Join-Path $sourceDir ($sourceBaseName + '_AttendanceUpload_All.xlsx')
}

function Get-DefaultPerEmployeeOutputDirectory {
    param([string]$SourcePath)

    if ([string]::IsNullOrWhiteSpace($SourcePath)) {
        return ''
    }

    $sourceDir = Split-Path -Parent $SourcePath
    $sourceBaseName = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    return Join-Path $sourceDir ($sourceBaseName + '_AttendanceUpload_PerEmployee')
}

function Parse-JsonSummary {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $null
    }

    $lines = @($Text -split "`r?`n" | Where-Object { $_.Trim() -ne '' })
    if ($lines.Count -eq 0) {
        return $null
    }

    $lastLine = $lines[-1].Trim()
    if (-not ($lastLine.StartsWith('{') -and $lastLine.EndsWith('}'))) {
        return $null
    }

    try {
        return $lastLine | ConvertFrom-Json
    }
    catch {
        return $null
    }
}

function Convert-ToProcessArgumentString {
    param([string[]]$Arguments)

    return [string]::Join(' ', ($Arguments | ForEach-Object {
        if ($_ -match '\s') {
            '"' + ($_ -replace '"', '\"') + '"'
        }
        else {
            $_
        }
    }))
}

function Pump-Ui {
    if ($null -eq $script:Window) {
        return
    }

    [void]$script:Window.Dispatcher.Invoke(
        [System.Windows.Threading.DispatcherPriority]::Background,
        [action] { }
    )
}

function Invoke-WorkerRequest {
    param(
        $Request,
        [scriptblock]$OnStatus,
        [scriptblock]$OnProgress
    )

    $argList = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-STA',
        '-File', $Request.ScriptPath
    )

    foreach ($pair in $Request.Arguments.GetEnumerator()) {
        if ($pair.Value -is [bool]) {
            if ([bool]$pair.Value) {
                $argList += '-' + $pair.Key
            }
            continue
        }

        if ([string]::IsNullOrWhiteSpace([string]$pair.Value)) {
            continue
        }

        $argList += '-' + $pair.Key
        $argList += [string]$pair.Value
    }

    $arguments = Convert-ToProcessArgumentString -Arguments $argList
    $runner = $null

    try {
        $runner = [AsyncProcessRunner]::Start('powershell.exe', $arguments, $script:AppRoot)

        if ($Request.ActivityText) {
            $script:StatusText.Text = $Request.ActivityText
        }

        $handleLines = {
            param([string[]]$Lines)

            foreach ($line in @($Lines)) {
                if ([string]::IsNullOrWhiteSpace($line)) {
                    continue
                }

                if ($line.StartsWith('STATUS:')) {
                    $statusValue = $line.Substring(7).Trim()
                    $script:StatusText.Text = $statusValue
                    Add-LogLine -Message $statusValue -Level 'Status'
                    if ($null -ne $OnStatus) {
                        & $OnStatus $statusValue
                    }
                    continue
                }

                if ($line.StartsWith('PROGRESS:')) {
                    $progressValue = $line.Substring(9).Trim()
                    if ($null -ne $OnProgress) {
                        & $OnProgress $progressValue
                    }
                    continue
                }

                Add-LogLine -Message $line
            }
        }

        $waitStarted = Get-Date
        while (-not $runner.HasExited) {
            & $handleLines ($runner.DequeueStandardOutputLines())
            foreach ($line in @($runner.DequeueStandardErrorLines())) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    Add-LogLine -Message $line -Level 'Warn'
                }
            }

            if ($script:CancelRequested) {
                # Beri worker waktu menutup Excel dengan rapi (stop file dicek worker),
                # lalu paksa matikan bila masih membandel.
                if (((Get-Date) - $waitStarted).TotalSeconds -gt 15) {
                    $runner.Kill()
                }
            }

            Pump-Ui
            Start-Sleep -Milliseconds 120
        }

        $runner.WaitForExit()

        $stdout = $runner.StandardOutput.Trim()
        $stderr = $runner.StandardError.Trim()

        & $handleLines ($runner.DequeueStandardOutputLines())
        foreach ($line in @($runner.DequeueStandardErrorLines())) {
            if (-not [string]::IsNullOrWhiteSpace($line)) {
                Add-LogLine -Message $line -Level 'Warn'
            }
        }

        return [pscustomobject]@{
            ExitCode = $runner.ExitCode
            StdOut = $stdout
            StdErr = $stderr
        }
    }
    finally {
        if ($runner) {
            $runner.Dispose()
        }
    }
}


$script:MainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Timesheet Attendance Tool"
        Width="1120" Height="720" MinWidth="980" MinHeight="660"
        WindowStartupLocation="CenterScreen"
        Background="{DynamicResource BgBrush}"
        FontFamily="Segoe UI" FontSize="13"
        UseLayoutRounding="True"
        TextOptions.TextFormattingMode="Display">
    <Window.Resources>
        <Style x:Key="Card" TargetType="Border">
            <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="12"/>
            <Setter Property="Padding" Value="16"/>
        </Style>
        <Style x:Key="SectionLabel" TargetType="TextBlock">
            <Setter Property="FontSize" Value="11"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{DynamicResource MutedBrush}"/>
        </Style>
        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
        </Style>
        <Style x:Key="MetaText" TargetType="TextBlock">
            <Setter Property="FontSize" Value="11"/>
            <Setter Property="Foreground" Value="{DynamicResource MutedBrush}"/>
            <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
        </Style>
        <Style x:Key="ErrorText" TargetType="TextBlock">
            <Setter Property="FontSize" Value="11"/>
            <Setter Property="Foreground" Value="{DynamicResource DangerBrush}"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Visibility" Value="Collapsed"/>
            <Setter Property="Margin" Value="0,5,0,0"/>
        </Style>
        <Style x:Key="InputBorder" TargetType="Border">
            <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="8"/>
            <Setter Property="MinHeight" Value="38"/>
            <Setter Property="Padding" Value="10,0"/>
        </Style>
        <Style x:Key="InputBox" TargetType="TextBox">
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="BorderBrush" Value="Transparent"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="CaretBrush" Value="{DynamicResource TextBrush}"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <ScrollViewer x:Name="PART_ContentHost" Background="Transparent" VerticalAlignment="Center" Focusable="False"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="FieldGlyphButton" TargetType="Button">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/>
            <Setter Property="BorderThickness" Value="1,0,0,0"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Focusable" Value="True"/>
            <Setter Property="ToolTipService.ShowDuration" Value="12000"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="GlyphBorder"
                                Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                Padding="11,0">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="GlyphBorder" Property="Background" Value="{DynamicResource PrimarySoftBrush}"/>
                            </Trigger>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="GlyphBorder" Property="Background" Value="{DynamicResource PrimarySoftBrush}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Opacity" Value="0.4"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="AppCheckBox" TargetType="CheckBox">
            <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <StackPanel Orientation="Horizontal" Background="Transparent">
                            <Border x:Name="Box" Width="16" Height="16" CornerRadius="4" BorderThickness="1" BorderBrush="{DynamicResource BorderBrush2}" Background="{DynamicResource SurfaceBrush}" VerticalAlignment="Center">
                                <Path x:Name="Tick" Data="M 1,4 L 4,7 L 10,1" Stroke="White" StrokeThickness="1.8" Visibility="Collapsed" VerticalAlignment="Center" HorizontalAlignment="Center"/>
                            </Border>
                            <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Box" Property="Background" Value="{DynamicResource PrimaryBrush}"/>
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource PrimaryBrush}"/>
                                <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource PrimaryBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="PrimaryButton" TargetType="Button">
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="18,9"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="{DynamicResource PrimaryBrush}" CornerRadius="8" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource PrimaryHoverBrush}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Bd" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="SecondaryButton" TargetType="Button">
            <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="16,9"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="8" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource BgBrush}"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="Bd" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="GhostButton" TargetType="Button">
            <Setter Property="Foreground" Value="{DynamicResource MutedBrush}"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Padding" Value="10,6"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="Transparent" CornerRadius="7" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource BgBrush}"/>
                                <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="LinkButton" TargetType="Button">
            <Setter Property="Foreground" Value="{DynamicResource PrimaryBrush}"/>
            <Setter Property="FontSize" Value="11"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="2"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border Background="Transparent" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="SegmentButton" TargetType="RadioButton">
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Foreground" Value="{DynamicResource MutedBrush}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="RadioButton">
                        <Border x:Name="Bd" CornerRadius="7" Padding="4,8" Background="Transparent">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SurfaceBrush}"/>
                                <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
                                <Setter Property="FontWeight" Value="SemiBold"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource PrimarySoftBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="ThinProgress" TargetType="ProgressBar">
            <Setter Property="Height" Value="8"/>
            <Setter Property="Foreground" Value="{DynamicResource PrimaryBrush}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ProgressBar">
                        <Border Background="{DynamicResource BorderBrush2}" CornerRadius="999" ClipToBounds="True">
                            <Grid>
                                <Rectangle x:Name="PART_Track" Fill="Transparent"/>
                                <Rectangle x:Name="PART_Indicator" HorizontalAlignment="Left" Fill="{DynamicResource PrimaryBrush}" RadiusX="999" RadiusY="999"/>
                            </Grid>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ScrollBar">
            <Setter Property="Width" Value="10"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="Transparent" Width="10">
                            <Track x:Name="PART_Track" IsDirectionReversed="True">
                                <Track.DecreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageUpCommand" Focusable="False" Opacity="0"/>
                                </Track.DecreaseRepeatButton>
                                <Track.Thumb>
                                    <Thumb>
                                        <Thumb.Template>
                                            <ControlTemplate TargetType="Thumb">
                                                <Border Background="{DynamicResource MutedBrush}" Opacity="0.45" CornerRadius="3" Margin="2,2"/>
                                            </ControlTemplate>
                                        </Thumb.Template>
                                    </Thumb>
                                </Track.Thumb>
                                <Track.IncreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageDownCommand" Focusable="False" Opacity="0"/>
                                </Track.IncreaseRepeatButton>
                            </Track>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBox x:Name="SourceTextBox" Visibility="Collapsed"/>
        <TextBox x:Name="TemplateTextBox" Visibility="Collapsed"/>

        <Border Grid.Row="0" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="0,0,0,1" Padding="24,14">
            <Grid>
                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <Border Width="30" Height="30" CornerRadius="8" Background="{DynamicResource PrimaryBrush}">
                        <Image x:Name="AppLogoImage" Stretch="Uniform" Margin="-1" RenderOptions.BitmapScalingMode="HighQuality"/>
                    </Border>
                    <TextBlock Text="Timesheet Attendance Tool" FontSize="16" FontWeight="SemiBold" Margin="12,0,0,0" VerticalAlignment="Center" Foreground="{DynamicResource TextBrush}"/>
                    <Border Background="{DynamicResource BgBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="999" Padding="8,2" Margin="10,0,0,0" VerticalAlignment="Center">
                        <TextBlock Text="v1.0.2" FontSize="11" Foreground="{DynamicResource MutedBrush}"/>
                    </Border>
                </StackPanel>
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="ThemeButton" Content="Tema" Style="{StaticResource GhostButton}" Margin="0,0,6,0" ToolTip="Ganti tema terang / gelap (Ctrl+D)"/>
                    <Button x:Name="InfoButton" Content="Info" Style="{StaticResource GhostButton}" ToolTip="Informasi aplikasi (F1)"/>
                </StackPanel>
            </Grid>
        </Border>

        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Padding="24,18,18,26">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="20"/>
                    <ColumnDefinition Width="420"/>
                </Grid.ColumnDefinitions>

                <StackPanel Grid.Column="0">
                    <Border Style="{StaticResource Card}">
                        <StackPanel>
                            <TextBlock Text="INPUT" Style="{StaticResource SectionLabel}"/>
                            <Grid Margin="0,10,0,0">
                                <TextBlock Text="Source Timesheet" Style="{StaticResource FieldLabel}" VerticalAlignment="Center"/>
                                <Button x:Name="SourceBrowseButton" Content="Ganti" Style="{StaticResource LinkButton}" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                            </Grid>
                            <Grid x:Name="SourceDropZone" Height="84" Margin="0,6,0,0" AllowDrop="True" Background="Transparent" Cursor="Hand">
                                <Rectangle x:Name="SourceDropRect" RadiusX="8" RadiusY="8" Stroke="{DynamicResource BorderBrush2}" StrokeThickness="1" StrokeDashArray="4 3" Fill="{DynamicResource SurfaceBrush}"/>
                                <StackPanel VerticalAlignment="Center" HorizontalAlignment="Center">
                                    <TextBlock x:Name="SourceDropTitle" Text="Tarik file .xls ke sini" FontSize="13" FontWeight="SemiBold" HorizontalAlignment="Center" Foreground="{DynamicResource TextBrush}" TextTrimming="CharacterEllipsis" MaxWidth="380"/>
                                    <TextBlock x:Name="SourceDropSub" Text="atau klik untuk pilih" FontSize="11" Margin="0,2,0,0" HorizontalAlignment="Center" Foreground="{DynamicResource MutedBrush}"/>
                                </StackPanel>
                            </Grid>
                            <TextBlock x:Name="SourceMeta" Text="" Style="{StaticResource MetaText}" Margin="0,6,0,0"/>
                            <TextBlock x:Name="SourceError" Style="{StaticResource ErrorText}"/>

                            <Grid Margin="0,16,0,0">
                                <TextBlock Text="Template Upload" Style="{StaticResource FieldLabel}" VerticalAlignment="Center"/>
                                <Button x:Name="TemplateBrowseButton" Content="Ganti" Style="{StaticResource LinkButton}" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                            </Grid>
                            <Grid x:Name="TemplateDropZone" Height="84" Margin="0,6,0,0" AllowDrop="True" Background="Transparent" Cursor="Hand">
                                <Rectangle x:Name="TemplateDropRect" RadiusX="8" RadiusY="8" Stroke="{DynamicResource BorderBrush2}" StrokeThickness="1" StrokeDashArray="4 3" Fill="{DynamicResource SurfaceBrush}"/>
                                <StackPanel VerticalAlignment="Center" HorizontalAlignment="Center">
                                    <TextBlock x:Name="TemplateDropTitle" Text="Tarik file .xlsx ke sini" FontSize="13" FontWeight="SemiBold" HorizontalAlignment="Center" Foreground="{DynamicResource TextBrush}" TextTrimming="CharacterEllipsis" MaxWidth="380"/>
                                    <TextBlock x:Name="TemplateDropSub" Text="atau klik untuk pilih" FontSize="11" Margin="0,2,0,0" HorizontalAlignment="Center" Foreground="{DynamicResource MutedBrush}"/>
                                </StackPanel>
                            </Grid>
                            <TextBlock x:Name="TemplateMeta" Text="" Style="{StaticResource MetaText}" Margin="0,6,0,0"/>
                            <TextBlock x:Name="TemplateError" Style="{StaticResource ErrorText}"/>
                        </StackPanel>
                    </Border>

                    <Border Style="{StaticResource Card}" Margin="0,14,0,0">
                        <StackPanel>
                            <Grid>
                                <TextBlock Text="RIWAYAT" Style="{StaticResource SectionLabel}" VerticalAlignment="Center"/>
                                <Button x:Name="ClearHistoryButton" Content="Bersihkan" Style="{StaticResource LinkButton}" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                            </Grid>
                            <TextBlock Text="Source" FontSize="11" Margin="0,10,0,4" Foreground="{DynamicResource MutedBrush}"/>
                            <WrapPanel x:Name="SourceHistoryPanel"/>
                            <TextBlock Text="Template" FontSize="11" Margin="0,10,0,4" Foreground="{DynamicResource MutedBrush}"/>
                            <WrapPanel x:Name="TemplateHistoryPanel"/>
                        </StackPanel>
                    </Border>
                </StackPanel>

                <StackPanel Grid.Column="2" VerticalAlignment="Top">
                <Border Style="{StaticResource Card}">
                    <StackPanel>
                        <TextBlock Text="KONFIGURASI" Style="{StaticResource SectionLabel}"/>

                        <Border Background="{DynamicResource BgBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="8" Padding="3" Margin="0,10,0,0">
                            <UniformGrid Columns="4">
                                <RadioButton x:Name="ModeSingle" GroupName="Mode" Content="Satu" Style="{StaticResource SegmentButton}"/>
                                <RadioButton x:Name="ModeCombined" GroupName="Mode" Content="Gabung" Style="{StaticResource SegmentButton}"/>
                                <RadioButton x:Name="ModePer" GroupName="Mode" Content="Per Karyawan" Style="{StaticResource SegmentButton}"/>
                                <RadioButton x:Name="ModeBoth" GroupName="Mode" Content="Keduanya" Style="{StaticResource SegmentButton}"/>
                            </UniformGrid>
                        </Border>
                        <TextBlock x:Name="ModeHint" Text="" FontSize="11" Foreground="{DynamicResource MutedBrush}" TextWrapping="Wrap" Margin="0,8,0,0"/>

                        <StackPanel x:Name="NikPanel" Margin="0,14,0,0">
                            <TextBlock Text="Target NIK" Style="{StaticResource FieldLabel}" Margin="0,0,0,6"/>
                            <Border x:Name="NikBorder" Style="{StaticResource InputBorder}">
                                <TextBox x:Name="NikTextBox" Style="{StaticResource InputBox}"/>
                            </Border>
                            <TextBlock x:Name="NikChip" Text="" FontSize="11" FontWeight="SemiBold" Margin="0,6,0,0" Foreground="{DynamicResource SuccessBrush}"/>
                            <TextBlock x:Name="NikError" Style="{StaticResource ErrorText}"/>
                        </StackPanel>

                        <StackPanel x:Name="OutputFilePanel" Margin="0,14,0,0">
                            <TextBlock Text="Output File" Style="{StaticResource FieldLabel}" Margin="0,0,0,6"/>
                            <Border x:Name="OutputFileBorder" Style="{StaticResource InputBorder}">
                                <Grid>
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBox x:Name="OutputFileTextBox" Style="{StaticResource InputBox}"/>
                                    <Button x:Name="OutputFileBrowseButton" Grid.Column="1" Style="{StaticResource FieldGlyphButton}" ToolTip="Pilih lokasi file output">
                                        <Path Data="M3,3 L8,3 L10,5 L15,5 L15,15 L3,15 Z M3,7 L15,7" Stroke="{DynamicResource MutedBrush}" StrokeThickness="1.4" Width="13" Height="13" Stretch="Uniform"/>
                                    </Button>
                                </Grid>
                            </Border>
                            <TextBlock x:Name="OutputFileError" Style="{StaticResource ErrorText}"/>
                        </StackPanel>

                        <StackPanel x:Name="OutputDirPanel" Margin="0,14,0,0">
                            <TextBlock Text="Output Folder" Style="{StaticResource FieldLabel}" Margin="0,0,0,6"/>
                            <Border x:Name="OutputDirBorder" Style="{StaticResource InputBorder}">
                                <Grid>
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBox x:Name="OutputDirTextBox" Style="{StaticResource InputBox}"/>
                                    <Button x:Name="OutputDirBrowseButton" Grid.Column="1" Style="{StaticResource FieldGlyphButton}" ToolTip="Pilih folder output">
                                        <Path Data="M3,4 L7,4 L9,6 L15,6 L15,15 L3,15 Z" Stroke="{DynamicResource MutedBrush}" StrokeThickness="1.4" Width="13" Height="13" Stretch="Uniform"/>
                                    </Button>
                                </Grid>
                            </Border>
                            <TextBlock x:Name="OutputDirError" Style="{StaticResource ErrorText}"/>
                        </StackPanel>

                        <CheckBox x:Name="SkipEmptyDatesCheck" Content="Lewati tanggal kosong di source" Style="{StaticResource AppCheckBox}" Margin="0,16,0,0"/>
                    </StackPanel>
                </Border>

                <Border Style="{StaticResource Card}" VerticalAlignment="Top" Margin="0,14,0,0">
                    <StackPanel>
                        <TextBlock Text="CATATAN" Style="{StaticResource SectionLabel}"/>
                        <TextBlock Text="Microsoft Excel desktop harus terpasang di perangkat ini." FontSize="11" Foreground="{DynamicResource MutedBrush}" TextWrapping="Wrap" Margin="0,8,0,0"/>
                        <TextBlock Text="Tutup file output yang sedang dibuka sebelum convert ulang." FontSize="11" Foreground="{DynamicResource MutedBrush}" TextWrapping="Wrap" Margin="0,6,0,0"/>
                        <TextBlock Text="Ctrl+O source, Ctrl+T template, Ctrl+Enter convert" FontSize="11" Foreground="{DynamicResource MutedBrush}" TextWrapping="Wrap" Margin="0,6,0,0"/>
                    </StackPanel>
                </Border>
                </StackPanel>
            </Grid>
        </ScrollViewer>

        <Border x:Name="Banner" Grid.Row="2" Margin="24,0,24,12" Padding="12,10" CornerRadius="8" Visibility="Collapsed" Background="{DynamicResource PrimarySoftBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1">
            <Grid>
                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock x:Name="BannerIcon" Text="" FontWeight="Bold" Margin="0,0,8,0" Foreground="{DynamicResource SuccessBrush}"/>
                    <TextBlock x:Name="BannerText" Text="" FontSize="12" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="{DynamicResource TextBrush}"/>
                </StackPanel>
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="BannerAction1Button" Content="" Style="{StaticResource LinkButton}" Margin="0,0,14,0" Visibility="Collapsed"/>
                    <Button x:Name="BannerAction2Button" Content="" Style="{StaticResource LinkButton}" Visibility="Collapsed"/>
                </StackPanel>
            </Grid>
        </Border>

        <Border Grid.Row="3" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="0,1,0,0" Padding="24,12">
            <Grid>
                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <Button x:Name="LogToggle" Content="&#9656; Log" Style="{StaticResource LinkButton}" Margin="0,0,16,0" FontSize="12"/>
                    <Ellipse x:Name="StatusDot" Width="8" Height="8" Fill="{DynamicResource SuccessBrush}" Margin="0,0,8,0" VerticalAlignment="Center"/>
                    <TextBlock x:Name="StatusText" Text="Siap" FontSize="12" Foreground="{DynamicResource MutedBrush}" VerticalAlignment="Center"/>
                    <StackPanel x:Name="ProgressWrap" Orientation="Horizontal" Margin="16,0,0,0" VerticalAlignment="Center" Visibility="Collapsed">
                        <ProgressBar x:Name="ProgressBar" Style="{StaticResource ThinProgress}" Width="180" Minimum="0" Maximum="100" Value="0"/>
                        <TextBlock x:Name="ProgressPercent" Text="0%" FontSize="12" Margin="10,0,0,0" Foreground="{DynamicResource MutedBrush}" VerticalAlignment="Center"/>
                    </StackPanel>
                </StackPanel>
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <Button x:Name="CancelButton" Content="Batal" Style="{StaticResource SecondaryButton}" Margin="0,0,8,0" Visibility="Collapsed"/>
                    <Button x:Name="PreviewButton" Content="Preview" Style="{StaticResource SecondaryButton}" Margin="0,0,8,0"/>
                    <Button x:Name="OpenOutputButton" Content="Buka Output" Style="{StaticResource SecondaryButton}" Margin="0,0,8,0"/>
                    <Button x:Name="ConvertButton" Content="Convert  &#8594;" Style="{StaticResource PrimaryButton}"/>
                </StackPanel>
            </Grid>
        </Border>

        <Border x:Name="LogPanel" Grid.Row="1" VerticalAlignment="Bottom" HorizontalAlignment="Stretch" Panel.ZIndex="30" Margin="16,0,16,16" Height="200" CornerRadius="12" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" Padding="18,12,18,14" Visibility="Collapsed">
            <Border.Effect>
                <DropShadowEffect BlurRadius="20" ShadowDepth="3" Direction="270" Opacity="0.16" Color="#000000"/>
            </Border.Effect>
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <Grid Grid.Row="0" Margin="0,0,0,8">
                    <TextBlock Text="LOG PROSES" Style="{StaticResource SectionLabel}" VerticalAlignment="Center"/>
                    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                        <Button x:Name="LogCopyButton" Content="Copy" Style="{StaticResource LinkButton}" Margin="0,0,14,0"/>
                        <Button x:Name="LogFolderButton" Content="Buka folder log" Style="{StaticResource LinkButton}" Margin="0,0,14,0"/>
                        <Button x:Name="LogCloseButton" Content="&#10005;" Style="{StaticResource LinkButton}" FontSize="12"/>
                    </StackPanel>
                </Grid>
                <TextBox x:Name="LogTextBox" Grid.Row="1" Height="132" IsReadOnly="True" BorderThickness="0" Background="Transparent" Foreground="{DynamicResource TextBrush}" FontFamily="Consolas" FontSize="11" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" TextWrapping="Wrap"/>
            </Grid>
        </Border>
    </Grid>
</Window>
'@


function Get-EmployeeLookupCacheKey {
    param([string]$SourcePath)

    if ([string]::IsNullOrWhiteSpace($SourcePath) -or -not (Test-Path -LiteralPath $SourcePath)) {
        return ''
    }

    $item = Get-Item -LiteralPath $SourcePath
    return ('{0}|{1}' -f $item.FullName.ToLowerInvariant(), $item.LastWriteTimeUtc.Ticks)
}

function Get-EmployeeLookupTable {
    param([string]$SourcePath)

    $cacheKey = Get-EmployeeLookupCacheKey -SourcePath $SourcePath
    if ([string]::IsNullOrWhiteSpace($cacheKey)) {
        return $null
    }

    if ($script:EmployeeLookupCache.ContainsKey($cacheKey)) {
        return $script:EmployeeLookupCache[$cacheKey]
    }

    $request = [ordered]@{
        Mode = 'LookupEmployees'
        ScriptPath = $script:PreviewScriptPath
        Arguments = [ordered]@{
            SourcePath = $SourcePath
        }
        ActivityText = 'Membaca daftar karyawan...'
    }

    $result = Invoke-WorkerRequest -Request $request
    if (-not $result -or $result.ExitCode -ne 0) {
        return $null
    }

    $summary = Parse-JsonSummary -Text $result.StdOut
    if ($null -eq $summary -or -not ($summary.PSObject.Properties.Name -contains 'Employees')) {
        return $null
    }

    $lookupTable = @{}
    foreach ($employee in @($summary.Employees)) {
        $employeeNik = [string]$employee.NIK
        if ([string]::IsNullOrWhiteSpace($employeeNik)) {
            continue
        }
        $lookupTable[$employeeNik.Trim().ToUpperInvariant()] = $employee
    }

    $script:EmployeeLookupCache[$cacheKey] = $lookupTable
    return $lookupTable
}

function Update-NikChip {
    if ($script:NikPanel.Visibility -ne 'Visible') {
        return
    }

    $nik = $script:NikTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($nik)) {
        $script:NikChip.Text = ''
        return
    }

    if ($script:NikResolved) {
        $script:NikChip.Foreground = $script:Window.Resources['SuccessBrush']
        $script:NikChip.Text = [char]0x2713 + ' ' + $script:TargetNameTextBoxValue
        return
    }

    if ($script:NikLookupDone) {
        $script:NikChip.Foreground = $script:Window.Resources['DangerBrush']
        $script:NikChip.Text = [char]0x26A0 + ' NIK tidak ditemukan di source'
        return
    }

    $script:NikChip.Foreground = $script:Window.Resources['MutedBrush']
    $script:NikChip.Text = 'Mencari...'
}

function Resolve-TargetName {
    if ($script:IsResolvingTargetName) {
        return
    }

    $mode = Get-SelectedMode
    if ($mode -ne 'Single Employee') {
        return
    }

    $nik = $script:NikTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($nik)) {
        $script:NikResolved = $false
        $script:NikLookupDone = $true
        $script:TargetNameTextBoxValue = ''
        Update-NikChip
        Update-ConvertEnabled
        return
    }

    $sourcePath = $script:SourceTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($sourcePath) -or -not (Test-Path -LiteralPath $sourcePath)) {
        return
    }

    # Pencarian nama memakai Excel COM yang berat, jadi jangan pernah berjalan
    # selama convert/preview aktif: proses worker sudah memakai Excel sendiri.
    if ($script:RunActive) {
        return
    }

    $script:IsResolvingTargetName = $true
    try {
        $script:NikLookupDone = $false
        Update-NikChip
        Pump-Ui

        $lookupTable = Get-EmployeeLookupTable -SourcePath $sourcePath
        if ($null -eq $lookupTable) {
            $script:NikResolved = $false
            $script:TargetNameTextBoxValue = ''
            return
        }

        $lookupKey = $nik.ToUpperInvariant()
        if ($lookupTable.ContainsKey($lookupKey)) {
            $script:NikResolved = $true
            $script:TargetNameTextBoxValue = [string]$lookupTable[$lookupKey].Name
        }
        else {
            $script:NikResolved = $false
            $script:TargetNameTextBoxValue = ''
        }
    }
    finally {
        $script:IsResolvingTargetName = $false
        $script:NikLookupDone = $true
        Update-NikChip
        Update-ConvertEnabled
        Refresh-Validation
    }
}

function Get-FileMetaText {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return 'Belum ada file dipilih'
    }

    if (-not (Test-Path -LiteralPath $Path)) {
        return 'File tidak ditemukan: ' + $Path
    }

    $item = Get-Item -LiteralPath $Path
    $sizeText = if ($item.Length -ge 1MB) {
        '{0:N1} MB' -f ($item.Length / 1MB)
    }
    else {
        '{0:N0} KB' -f [Math]::Max(1, [Math]::Round($item.Length / 1KB))
    }

    return ('{0}  -  {1}' -f $sizeText, $item.FullName)
}

function Apply-SourcePath {
    param([string]$Path)

    $script:SourceTextBox.Text = $Path
    $script:SourceDropTitle.Text = if ([string]::IsNullOrWhiteSpace($Path)) { 'Tarik file .xls ke sini' } else { [System.IO.Path]::GetFileName($Path) }
    $script:SourceDropSub.Text = if ([string]::IsNullOrWhiteSpace($Path)) { 'atau klik untuk pilih' } else { 'klik untuk ganti file' }
    $script:SourceMeta.Text = Get-FileMetaText -Path $Path

    if (-not [string]::IsNullOrWhiteSpace($Path) -and (Test-Path -LiteralPath $Path)) {
        Add-RecentPath -Kind 'Sources' -Path $Path
        Update-HistoryChips

        if ([string]::IsNullOrWhiteSpace($script:OutputFileTextBox.Text)) {
            $script:OutputFileTextBox.Text = Get-DefaultCombinedOutputPath -SourcePath $Path
        }
        if ([string]::IsNullOrWhiteSpace($script:OutputDirTextBox.Text)) {
            $script:OutputDirTextBox.Text = Get-DefaultPerEmployeeOutputDirectory -SourcePath $Path
        }
    }

    $script:NikLookupDone = $false
    $script:NikResolved = $false
    Update-NikChip
    $script:NikLookupTimer.Stop()
    if ((Get-SelectedMode) -eq 'Single Employee') {
        $script:NikLookupTimer.Start()
    }
    Refresh-Validation
}

function Apply-TemplatePath {
    param([string]$Path)

    $script:TemplateTextBox.Text = $Path
    $script:TemplateDropTitle.Text = if ([string]::IsNullOrWhiteSpace($Path)) { 'Tarik file .xlsx ke sini' } else { [System.IO.Path]::GetFileName($Path) }
    $script:TemplateDropSub.Text = if ([string]::IsNullOrWhiteSpace($Path)) { 'atau klik untuk pilih' } else { 'klik untuk ganti file' }
    $script:TemplateMeta.Text = Get-FileMetaText -Path $Path

    if (-not [string]::IsNullOrWhiteSpace($Path) -and (Test-Path -LiteralPath $Path)) {
        Add-RecentPath -Kind 'Templates' -Path $Path
        Update-HistoryChips
    }

    Refresh-Validation
}

function New-HistoryChip {
    param(
        [string]$Path,
        [scriptblock]$OnClick
    )

    $chip = New-Object System.Windows.Controls.Border
    $chip.CornerRadius = New-Object System.Windows.CornerRadius(999)
    $chip.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'BgBrush')
    $chip.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'BorderBrush2')
    $chip.BorderThickness = New-Object System.Windows.Thickness(1)
    $chip.Padding = New-Object System.Windows.Thickness(10, 4, 10, 4)
    $chip.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
    $chip.Cursor = [System.Windows.Input.Cursors]::Hand
    $chip.ToolTip = $Path

    $label = New-Object System.Windows.Controls.TextBlock
    $label.Text = [System.IO.Path]::GetFileName($Path)
    $label.FontSize = 11
    $label.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
    $chip.Child = $label

    $chip.Add_MouseLeftButtonUp($OnClick)
    return $chip
}

function Update-HistoryChips {
    $script:SourceHistoryPanel.Children.Clear()
    $script:TemplateHistoryPanel.Children.Clear()

    $sources = @($script:UserState.RecentSources)
    if ($sources.Count -eq 0) {
        $empty = New-Object System.Windows.Controls.TextBlock
        $empty.Text = 'Belum ada riwayat'
        $empty.FontSize = 11
        $empty.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$script:SourceHistoryPanel.Children.Add($empty)
    }
    else {
        foreach ($path in $sources) {
            $captured = $path
            $chip = New-HistoryChip -Path $captured -OnClick { Apply-SourcePath -Path $captured }.GetNewClosure()
            [void]$script:SourceHistoryPanel.Children.Add($chip)
        }
    }

    $templates = @($script:UserState.RecentTemplates)
    if ($templates.Count -eq 0) {
        $empty = New-Object System.Windows.Controls.TextBlock
        $empty.Text = 'Belum ada riwayat'
        $empty.FontSize = 11
        $empty.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$script:TemplateHistoryPanel.Children.Add($empty)
    }
    else {
        foreach ($path in $templates) {
            $captured = $path
            $chip = New-HistoryChip -Path $captured -OnClick { Apply-TemplatePath -Path $captured }.GetNewClosure()
            [void]$script:TemplateHistoryPanel.Children.Add($chip)
        }
    }
}

function Refresh-Validation {
    param([switch]$ShowErrors)

    $errors = @(Test-FormState)
    $byField = @{}
    foreach ($errorItem in $errors) {
        if (-not $byField.ContainsKey($errorItem.Field)) {
            $byField[$errorItem.Field] = $errorItem.Message
        }
    }

    $pairs = @(
        @{ Field = 'Source'; Border = $script:SourceDropRect; ErrorText = $script:SourceError }
        @{ Field = 'Template'; Border = $script:TemplateDropRect; ErrorText = $script:TemplateError }
        @{ Field = 'Nik'; Border = $script:NikBorder; ErrorText = $script:NikError }
        @{ Field = 'OutputFile'; Border = $script:OutputFileBorder; ErrorText = $script:OutputFileError }
        @{ Field = 'OutputDir'; Border = $script:OutputDirBorder; ErrorText = $script:OutputDirError }
    )

    foreach ($pair in $pairs) {
        $message = ''
        if ($byField.ContainsKey($pair.Field)) {
            $message = $byField[$pair.Field]
        }

        if ($ShowErrors -or $script:TouchedFields.Contains($pair.Field)) {
            Set-FieldError -Border $pair.Border -ErrorText $pair.ErrorText -Message $message
        }
        else {
            Set-FieldError -Border $pair.Border -ErrorText $pair.ErrorText -Message ''
        }
    }

    Update-ConvertEnabled
}

function Set-RunState {
    param(
        [ValidateSet('idle', 'running', 'done', 'error', 'cancelled')]
        [string]$State,
        [string]$Text = ''
    )

    $running = $State -eq 'running'
    $script:RunActive = $running

    $script:CancelButton.Visibility = if ($running) { 'Visible' } else { 'Collapsed' }
    $script:ProgressWrap.Visibility = if ($running) { 'Visible' } else { 'Collapsed' }
    $script:PreviewButton.Visibility = if ($running) { 'Collapsed' } else { 'Visible' }
    $script:OpenOutputButton.Visibility = if ($running) { 'Collapsed' } else { 'Visible' }
    $script:ConvertButton.Visibility = if ($running) { 'Collapsed' } else { 'Visible' }

    switch ($State) {
        'running' {
            $script:StatusDot.Fill = $script:Window.Resources['PrimaryBrush']
            $script:StatusText.Text = if ([string]::IsNullOrWhiteSpace($Text)) { 'Memproses...' } else { $Text }
            $script:ProgressBar.Value = 0
            $script:ProgressPercent.Text = '0%'
        }
        'done' {
            $script:StatusDot.Fill = $script:Window.Resources['SuccessBrush']
            $script:StatusText.Text = if ([string]::IsNullOrWhiteSpace($Text)) { 'Selesai' } else { $Text }
        }
        'cancelled' {
            $script:StatusDot.Fill = $script:Window.Resources['WarningBrush']
            $script:StatusText.Text = if ([string]::IsNullOrWhiteSpace($Text)) { 'Dibatalkan' } else { $Text }
        }
        'error' {
            $script:StatusDot.Fill = $script:Window.Resources['DangerBrush']
            $script:StatusText.Text = if ([string]::IsNullOrWhiteSpace($Text)) { 'Gagal' } else { $Text }
        }
        default {
            $script:StatusDot.Fill = $script:Window.Resources['MutedBrush']
            $script:StatusText.Text = 'Siap'
        }
    }

    Update-ConvertEnabled
}

function Show-Banner {
    param(
        [ValidateSet('success', 'error', 'warn', 'info')]
        [string]$Tone,
        [string]$Text,
        [string]$Action1Text = '',
        [scriptblock]$Action1 = $null,
        [string]$Action2Text = '',
        [scriptblock]$Action2 = $null
    )

    $brushKey = switch ($Tone) {
        'success' { 'SuccessBrush' }
        'error' { 'DangerBrush' }
        'warn' { 'WarningBrush' }
        default { 'PrimaryBrush' }
    }

    $icon = switch ($Tone) {
        'success' { [string][char]0x2713 }
        'error' { '!' }
        'warn' { '!' }
        default { 'i' }
    }

    $script:BannerIcon.Text = $icon
    $script:BannerIcon.Foreground = $script:Window.Resources[$brushKey]
    $script:BannerText.Text = $Text
    $script:Banner.BorderBrush = $script:Window.Resources[$brushKey]
    $script:Banner.Visibility = 'Visible'

    $script:BannerAction1 = $Action1
    $script:BannerAction2 = $Action2

    $script:BannerAction1Button.Content = $Action1Text
    $script:BannerAction1Button.Visibility = if ([string]::IsNullOrWhiteSpace($Action1Text)) { 'Collapsed' } else { 'Visible' }
    $script:BannerAction2Button.Content = $Action2Text
    $script:BannerAction2Button.Visibility = if ([string]::IsNullOrWhiteSpace($Action2Text)) { 'Collapsed' } else { 'Visible' }
}

function Hide-Banner {
    $script:Banner.Visibility = 'Collapsed'
}

function Get-OpenTargetPath {
    $mode = Get-SelectedMode
    if ($mode -eq 'Per Employee') {
        return $script:OutputDirTextBox.Text.Trim()
    }
    if ($mode -eq 'Both' -and -not [string]::IsNullOrWhiteSpace($script:OutputDirTextBox.Text)) {
        return $script:OutputDirTextBox.Text.Trim()
    }
    return Split-Path -Parent $script:OutputFileTextBox.Text.Trim()
}

function Open-PathInExplorer {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) {
        Show-Banner -Tone 'warn' -Text 'Folder output belum ada. Jalankan convert terlebih dahulu.'
        return
    }

    Start-Process explorer.exe $Path
}

function Start-Run {
    param([ValidateSet('Convert', 'Preview', 'Lookup')][string]$Kind)

    if ($script:RunActive) {
        return
    }

    $script:CancelRequested = $false
    $script:RunStopFile = Join-Path $env:TEMP ('tat-stop-' + [guid]::NewGuid().ToString('N') + '.flag')

    $mode = Get-SelectedMode
    $sourcePath = $script:SourceTextBox.Text.Trim()
    $templatePath = $script:TemplateTextBox.Text.Trim()
    $outputPath = $script:OutputFileTextBox.Text.Trim()
    $outputDirectory = $script:OutputDirTextBox.Text.Trim()
    $targetNik = $script:NikTextBox.Text.Trim()
    $skipEmptyDates = [bool]$script:SkipEmptyDatesCheck.IsChecked

    Hide-Banner
    $script:LogPanel.Visibility = 'Collapsed'
    $script:LogToggle.Content = [string][char]0x25B8 + ' Log'

    if ($Kind -eq 'Preview' -or $Kind -eq 'Lookup') {
        $request = [ordered]@{
            ScriptPath = $script:PreviewScriptPath
            Arguments = [ordered]@{
                SourcePath = $sourcePath
                StopFile = $script:RunStopFile
            }
            ActivityText = 'Membaca daftar karyawan...'
        }
    }
    else {
        $request = [ordered]@{
            ScriptPath = ''
            Arguments = [ordered]@{}
            ActivityText = 'Menjalankan mode ' + $mode + '...'
        }

        switch ($mode) {
            'Single Employee' {
                $request.ScriptPath = $script:SingleScriptPath
                $request.Arguments = [ordered]@{
                    SourcePath = $sourcePath
                    TemplatePath = $templatePath
                    OutputPath = $outputPath
                    TargetNik = $targetNik
                    TargetName = $script:TargetNameTextBoxValue
                    SkipEmptyDates = $skipEmptyDates
                    StopFile = $script:RunStopFile
                }
            }
            'Combined' {
                $request.ScriptPath = $script:BatchScriptPath
                $request.Arguments = [ordered]@{
                    SourcePath = $sourcePath
                    TemplatePath = $templatePath
                    Mode = 'Combined'
                    OutputPath = $outputPath
                    SkipEmptyDates = $skipEmptyDates
                    StopFile = $script:RunStopFile
                }
            }
            'Per Employee' {
                $request.ScriptPath = $script:BatchScriptPath
                $request.Arguments = [ordered]@{
                    SourcePath = $sourcePath
                    TemplatePath = $templatePath
                    Mode = 'PerEmployee'
                    OutputDirectory = $outputDirectory
                    SkipEmptyDates = $skipEmptyDates
                    StopFile = $script:RunStopFile
                }
            }
            'Both' {
                $request.ScriptPath = $script:BatchScriptPath
                $request.Arguments = [ordered]@{
                    SourcePath = $sourcePath
                    TemplatePath = $templatePath
                    Mode = 'Both'
                    OutputPath = $outputPath
                    OutputDirectory = $outputDirectory
                    SkipEmptyDates = $skipEmptyDates
                    StopFile = $script:RunStopFile
                }
            }
        }
    }

    $onProgress = {
        param([string]$Value)

        $parts = $Value -split '/'
        if ($parts.Count -eq 2) {
            $total = [double]$parts[1]
            $done = [double]$parts[0]
            if ($total -gt 0) {
                $percent = [int][Math]::Round(100 * $done / $total)
                $script:ProgressBar.Value = $percent
                $script:ProgressPercent.Text = ('{0}%' -f $percent)
            }
        }
    }

    Set-RunState -State 'running' -Text $request.ActivityText
    Add-LogLine -Message ('Mulai ' + $Kind.ToLowerInvariant() + ' (mode: ' + $mode + ')') -Level 'Status'

    try {
        $result = Invoke-WorkerRequest -Request $request -OnProgress $onProgress

        if ($script:CancelRequested) {
            Set-RunState -State 'cancelled' -Text 'Dibatalkan'
            Show-Banner -Tone 'warn' -Text 'Proses dibatalkan. File yang belum selesai sudah dibersihkan.'
            Add-LogLine -Message 'Proses dibatalkan oleh user' -Level 'Warn'
            return
        }

        if (-not $result) {
            Set-RunState -State 'error' -Text 'Gagal'
            Show-Banner -Tone 'error' -Text 'Tidak ada hasil dari proses.' -Action1Text 'Lihat log' -Action1 { Show-LogPanel }
            return
        }

        if ($result.ExitCode -ne 0) {
            $reason = $result.StdErr
            if ([string]::IsNullOrWhiteSpace($reason)) {
                $reason = 'Proses gagal tanpa pesan detail.'
            }
            else {
                $reason = ($reason -split "`r?`n" | Where-Object { $_.Trim() -ne '' } | Select-Object -First 1)
            }

            Set-RunState -State 'error' -Text 'Gagal'
            Show-Banner -Tone 'error' -Text $reason -Action1Text 'Lihat log' -Action1 { Show-LogPanel }
            Add-LogLine -Message $reason -Level 'Error'
            return
        }

        $summary = Parse-JsonSummary -Text $result.StdOut

        if ($Kind -eq 'Preview') {
            if ($null -eq $summary -or -not ($summary.PSObject.Properties.Name -contains 'Employees')) {
                Set-RunState -State 'error' -Text 'Gagal'
                Show-Banner -Tone 'error' -Text 'Hasil preview tidak valid.'
                return
            }

            $employees = @($summary.Employees)
            Add-LogLine -Message ('Preview selesai. Employee count: ' + $employees.Count) -Level 'Status'
            Set-RunState -State 'done' -Text 'Preview selesai'
            Show-Banner -Tone 'info' -Text ('Preview selesai - ' + $employees.Count + ' karyawan ditemukan')
            Show-PreviewWindow -Employees $employees
            return
        }

        if ($Kind -eq 'Lookup') {
            if ($null -eq $summary -or -not ($summary.PSObject.Properties.Name -contains 'Employees')) {
                Set-RunState -State 'error' -Text 'Gagal'
                Show-Banner -Tone 'error' -Text 'Hasil pembacaan karyawan tidak valid.'
                return
            }

            $lookupTable = @{}
            foreach ($employee in @($summary.Employees)) {
                $employeeNik = [string]$employee.NIK
                if ([string]::IsNullOrWhiteSpace($employeeNik)) {
                    continue
                }
                $lookupTable[$employeeNik.Trim().ToUpperInvariant()] = $employee
            }

            $cacheKey = Get-EmployeeLookupCacheKey -SourcePath $sourcePath
            if (-not [string]::IsNullOrWhiteSpace($cacheKey)) {
                $script:EmployeeLookupCache[$cacheKey] = $lookupTable
            }

            $script:NikLookupDone = $true
            $lookupKey = $targetNik.ToUpperInvariant()
            if ($lookupTable.ContainsKey($lookupKey)) {
                $script:NikResolved = $true
                $script:TargetNameTextBoxValue = [string]$lookupTable[$lookupKey].Name
                Set-RunState -State 'done' -Text 'NIK dikenali'
                Update-NikChip
                Refresh-Validation
                Invoke-ConvertRun
            }
            else {
                $script:NikResolved = $false
                $script:TargetNameTextBoxValue = ''
                Set-RunState -State 'idle' -Text 'NIK tidak ditemukan'
                Update-NikChip
                Show-Banner -Tone 'warn' -Text 'NIK tidak ditemukan di sheet yang terlihat. Cek lewat Preview.'
                [void]$script:NikTextBox.Focus()
            }
            return
        }

        if ($null -ne $summary) {
            if ($summary.PSObject.Properties.Name -contains 'CombinedOutput' -and -not [string]::IsNullOrWhiteSpace([string]$summary.CombinedOutput)) {
                $script:LastOutputPath = [string]$summary.CombinedOutput
            }
            if ($summary.PSObject.Properties.Name -contains 'PerEmployeeDirectory' -and -not [string]::IsNullOrWhiteSpace([string]$summary.PerEmployeeDirectory)) {
                $script:LastOutputDirectory = [string]$summary.PerEmployeeDirectory
            }
            if ($summary.PSObject.Properties.Name -contains 'OutputPath' -and -not [string]::IsNullOrWhiteSpace([string]$summary.OutputPath)) {
                $script:LastOutputPath = [string]$summary.OutputPath
            }
        }

        $fileCount = 0
        if ($null -ne $summary -and $summary.PSObject.Properties.Name -contains 'EmployeeCount') {
            $fileCount = [int]$summary.EmployeeCount
        }

        $bannerText = 'Convert selesai'
        if ($fileCount -gt 0) {
            $bannerText = 'Convert selesai - ' + $fileCount + ' karyawan diproses'
        }

        Set-RunState -State 'done' -Text 'Selesai'
        $script:HasOutput = -not [string]::IsNullOrWhiteSpace($script:LastOutputPath) -or -not [string]::IsNullOrWhiteSpace($script:LastOutputDirectory)
        Update-ConvertEnabled
        Show-Banner -Tone 'success' -Text $bannerText `
            -Action1Text 'Buka folder' -Action1 { Open-PathInExplorer -Path (Get-OpenTargetPath) } `
            -Action2Text 'Lihat log' -Action2 { Show-LogPanel }

        Add-LogLine -Message 'Convert selesai.' -Level 'Status'
    }
    catch {
        Set-RunState -State 'error' -Text 'Gagal'
        Show-Banner -Tone 'error' -Text $_.Exception.Message -Action1Text 'Lihat log' -Action1 { Show-LogPanel }
        Add-LogLine -Message $_.Exception.Message -Level 'Error'
    }
    finally {
        $script:CancelRequested = $false
        try {
            if (-not [string]::IsNullOrWhiteSpace($script:RunStopFile) -and (Test-Path -LiteralPath $script:RunStopFile)) {
                Remove-Item -LiteralPath $script:RunStopFile -Force
            }
        }
        catch {
        }
    }
}

function Show-LogPanel {
    $script:LogPanel.Visibility = 'Visible'
    $script:LogToggle.Content = [string][char]0x25BE + ' Log'
}

function Hide-LogPanel {
    $script:LogPanel.Visibility = 'Collapsed'
    $script:LogToggle.Content = [string][char]0x25B8 + ' Log'
}

function New-DialogWindow {
    param(
        [string]$Title,
        [double]$Width,
        [double]$Height
    )

    $dialog = New-Object System.Windows.Window
    $dialog.Title = $Title
    $dialog.Width = $Width
    $dialog.Height = $Height
    $dialog.MinWidth = $Width
    $dialog.MinHeight = $Height
    $dialog.WindowStartupLocation = 'CenterOwner'
    $dialog.Owner = $script:Window
    $dialog.Background = $script:Window.Resources['BgBrush']
    $dialog.FontFamily = New-Object System.Windows.Media.FontFamily('Segoe UI')
    $dialog.FontSize = 13
    $dialog.Resources.MergedDictionaries.Add((New-ThemeDictionary -Theme $script:ThemeName))

    $dialogIcon = Get-AppIcon
    if ($null -ne $dialogIcon) {
        $dialog.Icon = $dialogIcon
    }
    return $dialog
}

function Show-InfoWindow {
    $dialog = New-DialogWindow -Title 'Informasi Aplikasi' -Width 660 -Height 520

    $contentXaml = @'
<ScrollViewer xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" VerticalScrollBarVisibility="Auto" Padding="26,22">
    <StackPanel>
        <TextBlock Text="Informasi Aplikasi Internal" FontSize="17" FontWeight="SemiBold" Foreground="{DynamicResource TextBrush}"/>
        <TextBlock Text="Aplikasi internal PT. Sankyu Indonesia." FontSize="12" Foreground="{DynamicResource MutedBrush}" Margin="0,4,0,0"/>

        <Border Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,18,0,0">
            <StackPanel>
                <Grid Margin="0,0,0,10">
                    <TextBlock Text="Perusahaan" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}"/>
                    <TextBlock Text="PT. Sankyu Indonesia" FontSize="13" HorizontalAlignment="Right" Foreground="{DynamicResource TextBrush}"/>
                </Grid>
                <Grid Margin="0,0,0,10">
                    <TextBlock Text="Produk" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}"/>
                    <TextBlock Text="Timesheet Re Formatter to Spissy Template" FontSize="13" HorizontalAlignment="Right" Foreground="{DynamicResource TextBrush}"/>
                </Grid>
                <Grid>
                    <TextBlock Text="Versi" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}"/>
                    <TextBlock x:Name="VersionValue" FontSize="13" HorizontalAlignment="Right" Foreground="{DynamicResource TextBrush}"/>
                </Grid>
            </StackPanel>
        </Border>

        <TextBlock Text="SUPPORT" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}" Margin="0,20,0,8"/>
        <Border Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="10" Padding="16">
            <StackPanel>
                <TextBlock Text="Email" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}"/>
                <TextBlock Text="rifki@sankyu.co.id  /  rifkyawalulhuda@gmail.com" FontSize="13" TextWrapping="Wrap" Margin="0,2,0,12" Foreground="{DynamicResource TextBrush}"/>
                <TextBlock Text="WhatsApp" FontSize="11" FontWeight="SemiBold" Foreground="{DynamicResource MutedBrush}"/>
                <TextBlock Text="wa.me/6281385368629" FontSize="13" Margin="0,2,0,0" Foreground="{DynamicResource TextBrush}"/>
            </StackPanel>
        </Border>

        <TextBlock x:Name="RuntimeValue" FontSize="11" Foreground="{DynamicResource MutedBrush}" TextWrapping="Wrap" Margin="0,16,0,0"/>
    </StackPanel>
</ScrollViewer>
'@

    $content = [Windows.Markup.XamlReader]::Parse($contentXaml)
    $content.FindName('VersionValue').Text = $script:AppVersion
    $content.FindName('RuntimeValue').Text = ('PowerShell ' + $PSVersionTable.PSVersion.ToString() + '  -  ' + [System.Environment]::OSVersion.VersionString)

    $dialog.Content = $content
    [void]$dialog.ShowDialog()
}

function Show-PreviewWindow {
    param([object[]]$Employees)

    $dialog = New-DialogWindow -Title 'Preview Employee List' -Width 860 -Height 640

    $contentXaml = @'
<Grid xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Margin="24,20,24,20">
    <Grid.Resources>
        <Style x:Key="PillButton" TargetType="Button">
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="{DynamicResource PrimaryBrush}" CornerRadius="8" Padding="20,0">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Bd" Property="Opacity" Value="0.88"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="Bd" Property="Opacity" Value="0.75"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="SearchField" TargetType="TextBox">
            <Setter Property="Height" Value="36"/>
            <Setter Property="Padding" Value="12,0"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
            <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
            <Setter Property="CaretBrush" Value="{DynamicResource TextBrush}"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="8">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" Focusable="False"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsKeyboardFocused" Value="True">
                                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource PrimaryBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Grid.Resources>

    <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Grid Grid.Row="0" Margin="0,0,0,16">
        <StackPanel VerticalAlignment="Center">
            <TextBlock x:Name="CountText" FontSize="17" FontWeight="SemiBold" Foreground="{DynamicResource TextBrush}"/>
            <TextBlock Text="Karyawan yang ditemukan di source timesheet" FontSize="12" Foreground="{DynamicResource MutedBrush}" Margin="0,3,0,0"/>
        </StackPanel>
        <Grid Width="290" HorizontalAlignment="Right" VerticalAlignment="Center">
            <TextBox x:Name="SearchBox" Style="{StaticResource SearchField}"/>
            <TextBlock x:Name="SearchHint" Text="Cari NIK atau nama" FontSize="13" Margin="13,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="{DynamicResource MutedBrush}"/>
        </Grid>
    </Grid>

    <Border Grid.Row="1" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="10" Padding="2,4,2,2">
        <DataGrid x:Name="EmployeeGrid" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False"
                  CanUserResizeRows="False" HeadersVisibility="Column" GridLinesVisibility="None" RowHeight="34" ColumnHeaderHeight="34"
                  Background="Transparent" BorderThickness="0" Foreground="{DynamicResource TextBrush}"
                  RowBackground="Transparent" AlternatingRowBackground="{DynamicResource BgBrush}"
                  HorizontalGridLinesBrush="{DynamicResource BorderBrush2}" SelectionMode="Single">
            <DataGrid.Columns>
                <DataGridTextColumn Header="NIK" Binding="{Binding NIK}" Width="130" IsReadOnly="True"/>
                <DataGridTextColumn Header="Nama" Binding="{Binding Name}" Width="2*" IsReadOnly="True"/>
                <DataGridTextColumn Header="Periode" Binding="{Binding Period}" Width="130" IsReadOnly="True"/>
                <DataGridTextColumn Header="Sheet" Binding="{Binding Sheet}" Width="*" IsReadOnly="True"/>
            </DataGrid.Columns>
        </DataGrid>
    </Border>

    <Grid Grid.Row="2" Margin="0,16,0,0">
        <TextBlock x:Name="EmptyText" Text="Tidak ada karyawan yang cocok dengan pencarian." FontSize="12" Foreground="{DynamicResource MutedBrush}" VerticalAlignment="Center" Visibility="Collapsed"/>
        <TextBlock x:Name="HintText" Text="Klik judul kolom untuk mengurutkan" FontSize="11" Foreground="{DynamicResource MutedBrush}" VerticalAlignment="Center"/>
        <Button x:Name="CloseButton" Content="Tutup" Width="110" Height="38" HorizontalAlignment="Right" Style="{StaticResource PillButton}"/>
    </Grid>
</Grid>
'@

    $content = [Windows.Markup.XamlReader]::Parse($contentXaml)
    $grid = $content.FindName('EmployeeGrid')
    $countText = $content.FindName('CountText')
    $searchBox = $content.FindName('SearchBox')
    $searchHint = $content.FindName('SearchHint')
    $emptyText = $content.FindName('EmptyText')
    $hintText = $content.FindName('HintText')
    $closeButton = $content.FindName('CloseButton')

    $countText.Text = ('{0} karyawan' -f $Employees.Count)
    $grid.ItemsSource = $Employees

    $headerStyle = New-Object System.Windows.Style([System.Windows.Controls.Primitives.DataGridColumnHeader])
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::ForegroundProperty, $dialog.Resources['MutedBrush'])))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::FontSizeProperty, 11.0)))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::FontWeightProperty, [System.Windows.FontWeights]::SemiBold)))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::PaddingProperty, (New-Object System.Windows.Thickness(10, 0, 10, 0)))))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::BackgroundProperty, $dialog.Resources['BgBrush'])))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::BorderThicknessProperty, (New-Object System.Windows.Thickness(0)))))
    $headerStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::HorizontalContentAlignmentProperty, [System.Windows.HorizontalAlignment]::Left)))
    $grid.ColumnHeaderStyle = $headerStyle

    $cellStyle = New-Object System.Windows.Style([System.Windows.Controls.DataGridCell])
    $cellStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::PaddingProperty, (New-Object System.Windows.Thickness(10, 0, 10, 0)))))
    $cellStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::BorderThicknessProperty, (New-Object System.Windows.Thickness(0)))))
    $cellStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::VerticalContentAlignmentProperty, [System.Windows.VerticalAlignment]::Center)))
    $cellStyle.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.Control]::FocusVisualStyleProperty, $null)))
    $grid.CellStyle = $cellStyle

    $closeButton.Add_Click({ $dialog.Close() })

    $searchBox.Add_TextChanged({
        $searchHint.Visibility = if ([string]::IsNullOrEmpty($searchBox.Text)) { 'Visible' } else { 'Collapsed' }

        $term = $searchBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($term)) {
            $grid.ItemsSource = $Employees
            $emptyText.Visibility = 'Collapsed'
            $hintText.Visibility = 'Visible'
            return
        }

        $filtered = @($Employees | Where-Object {
            ([string]$_.NIK) -like ('*' + $term + '*') -or ([string]$_.Name) -like ('*' + $term + '*')
        })

        $grid.ItemsSource = $filtered
        $emptyText.Visibility = if ($filtered.Count -eq 0) { 'Visible' } else { 'Collapsed' }
        $hintText.Visibility = if ($filtered.Count -eq 0) { 'Collapsed' } else { 'Visible' }
    })

    $dialog.Content = $content
    [void]$dialog.ShowDialog()
}

$script:UserState = Get-UserState
$script:Config = Get-Config
$script:ThemeName = [string]$script:UserState.Theme

$script:TouchedFields = New-Object 'System.Collections.Generic.HashSet[string]'
$script:TargetNameTextBoxValue = ''
$script:NikResolved = $false
$script:NikLookupDone = $false

try {
    $script:Window = [Windows.Markup.XamlReader]::Parse($script:MainXaml)
}
catch {
    Write-Error ('Gagal memuat antarmuka: ' + $_.Exception.Message)
    exit 1
}

function Get-AppIcon {
    # Logo aplikasi untuk title bar, taskbar, dan header jendela.
    # PNG dipakai lebih dulu karena decoder WPF bisa gagal membaca .ico berisi
    # frame PNG; .ico tetap dipakai installer dan shortcut Windows.
    if ($null -ne (Get-Variable -Name AppIconImage -Scope Script -ErrorAction SilentlyContinue) -and
        $null -ne $script:AppIconImage) {
        return $script:AppIconImage
    }

    $script:AppIconImage = $null

    $appDirectories = @()

    if (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
        $appDirectories += (Split-Path -Parent $PSCommandPath)
    }

    try {
        $processPath = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        if (-not [string]::IsNullOrWhiteSpace($processPath)) {
            $appDirectories += (Split-Path -Parent $processPath)
        }
    }
    catch {
    }

    if (-not [string]::IsNullOrWhiteSpace([AppDomain]::CurrentDomain.BaseDirectory)) {
        $appDirectories += [AppDomain]::CurrentDomain.BaseDirectory
    }

    $appDirectories = @($appDirectories | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)

    foreach ($appDir in $appDirectories) {
        $logoPath = Join-Path $appDir 'TimesheetAttendanceTool-logo.png'
        if (-not (Test-Path -LiteralPath $logoPath)) {
            continue
        }

        try {
            $logoImage = New-Object System.Windows.Media.Imaging.BitmapImage
            $logoImage.BeginInit()
            $logoImage.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
            $logoImage.UriSource = (New-Object System.Uri($logoPath, [System.UriKind]::Absolute))
            $logoImage.EndInit()
            $logoImage.Freeze()
            $script:AppIconImage = $logoImage
            break
        }
        catch {
            $script:AppIconImage = $null
        }
    }

    return $script:AppIconImage
}

try {
    $appIcon = Get-AppIcon
    if ($null -ne $appIcon) {
        $script:Window.Icon = $appIcon
    }
}
catch {
}

function Get-Control {
    param([string]$Name)

    $control = $script:Window.FindName($Name)
    if ($null -eq $control) {
        throw "Control not found in XAML: $Name"
    }

    return $control
}

$script:SourceTextBox = Get-Control 'SourceTextBox'
$script:TemplateTextBox = Get-Control 'TemplateTextBox'
$script:SourceDropZone = Get-Control 'SourceDropZone'
$script:TemplateDropZone = Get-Control 'TemplateDropZone'
$script:SourceDropRect = Get-Control 'SourceDropRect'
$script:TemplateDropRect = Get-Control 'TemplateDropRect'
$script:SourceDropTitle = Get-Control 'SourceDropTitle'
$script:TemplateDropTitle = Get-Control 'TemplateDropTitle'
$script:SourceDropSub = Get-Control 'SourceDropSub'
$script:TemplateDropSub = Get-Control 'TemplateDropSub'
$script:SourceMeta = Get-Control 'SourceMeta'
$script:TemplateMeta = Get-Control 'TemplateMeta'
$script:SourceError = Get-Control 'SourceError'
$script:TemplateError = Get-Control 'TemplateError'
$script:SourceBrowseButton = Get-Control 'SourceBrowseButton'
$script:TemplateBrowseButton = Get-Control 'TemplateBrowseButton'
$script:SourceHistoryPanel = Get-Control 'SourceHistoryPanel'
$script:TemplateHistoryPanel = Get-Control 'TemplateHistoryPanel'
$script:ClearHistoryButton = Get-Control 'ClearHistoryButton'
$script:ModeSingle = Get-Control 'ModeSingle'
$script:ModeCombined = Get-Control 'ModeCombined'
$script:ModePer = Get-Control 'ModePer'
$script:ModeBoth = Get-Control 'ModeBoth'
$script:ModeHint = Get-Control 'ModeHint'
$script:NikPanel = Get-Control 'NikPanel'
$script:NikBorder = Get-Control 'NikBorder'
$script:NikTextBox = Get-Control 'NikTextBox'
$script:NikChip = Get-Control 'NikChip'
$script:NikError = Get-Control 'NikError'
$script:OutputFilePanel = Get-Control 'OutputFilePanel'
$script:OutputFileBorder = Get-Control 'OutputFileBorder'
$script:OutputFileTextBox = Get-Control 'OutputFileTextBox'
$script:OutputFileBrowseButton = Get-Control 'OutputFileBrowseButton'
$script:OutputFileError = Get-Control 'OutputFileError'
$script:OutputDirPanel = Get-Control 'OutputDirPanel'
$script:OutputDirBorder = Get-Control 'OutputDirBorder'
$script:OutputDirTextBox = Get-Control 'OutputDirTextBox'
$script:OutputDirBrowseButton = Get-Control 'OutputDirBrowseButton'
$script:OutputDirError = Get-Control 'OutputDirError'
$script:SkipEmptyDatesCheck = Get-Control 'SkipEmptyDatesCheck'
$script:Banner = Get-Control 'Banner'
$script:BannerIcon = Get-Control 'BannerIcon'
$script:BannerText = Get-Control 'BannerText'
$script:BannerAction1Button = Get-Control 'BannerAction1Button'
$script:BannerAction2Button = Get-Control 'BannerAction2Button'
$script:LogToggle = Get-Control 'LogToggle'
$script:LogPanel = Get-Control 'LogPanel'
$script:LogTextBox = Get-Control 'LogTextBox'
$script:LogCopyButton = Get-Control 'LogCopyButton'
$script:LogFolderButton = Get-Control 'LogFolderButton'
$script:LogCloseButton = Get-Control 'LogCloseButton'
$script:AppLogoImage = Get-Control 'AppLogoImage'
$appIconImage = Get-AppIcon
if ($null -ne $appIconImage) {
    $script:AppLogoImage.Source = $appIconImage
}
else {
    $script:AppLogoImage.Visibility = 'Collapsed'
}
$script:StatusDot = Get-Control 'StatusDot'
$script:StatusText = Get-Control 'StatusText'
$script:ProgressWrap = Get-Control 'ProgressWrap'
$script:ProgressBar = Get-Control 'ProgressBar'
$script:ProgressPercent = Get-Control 'ProgressPercent'
$script:CancelButton = Get-Control 'CancelButton'
$script:PreviewButton = Get-Control 'PreviewButton'
$script:OpenOutputButton = Get-Control 'OpenOutputButton'
$script:ConvertButton = Get-Control 'ConvertButton'
$script:ThemeButton = Get-Control 'ThemeButton'
$script:InfoButton = Get-Control 'InfoButton'

$script:Window.Resources.MergedDictionaries.Clear()
$script:Window.Resources.MergedDictionaries.Add((New-ThemeDictionary -Theme $script:ThemeName))

if ($SelfTest) {
    $null = Test-FormState

    if ([string]::IsNullOrWhiteSpace($PSCommandPath)) {
        # Mode exe (ps2exe): tidak ada aliran output konsol, dan 'exit' tidak
        # menghentikan host, jadi proses dihentikan langsung setelah validasi XAML.
        [System.Diagnostics.Process]::GetCurrentProcess().Kill()
    }

    Write-Output 'SelfTest OK'
    exit 0
}

$script:NikLookupTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:NikLookupTimer.Interval = [TimeSpan]::FromMilliseconds(450)
$script:NikLookupTimer.Add_Tick({
    $script:NikLookupTimer.Stop()
    if ($script:RunActive) {
        return
    }
    Resolve-TargetName
})

function New-FileDialog {
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.CheckFileExists = $true
    return $dialog
}

function Select-SourceFile {
    $dialog = New-FileDialog
    $dialog.Title = 'Pilih file source timesheet'
    $dialog.Filter = 'Excel Timesheet (*.xls;*.xlsx)|*.xls;*.xlsx|All Files (*.*)|*.*'
    if ($dialog.ShowDialog($script:Window)) {
        Apply-SourcePath -Path $dialog.FileName
    }
}

function Select-TemplateFile {
    $dialog = New-FileDialog
    $dialog.Title = 'Pilih file template upload'
    $dialog.Filter = 'Excel Template (*.xlsx)|*.xlsx|All Files (*.*)|*.*'
    if ($dialog.ShowDialog($script:Window)) {
        Apply-TemplatePath -Path $dialog.FileName
    }
}

function Test-FileExtension {
    param(
        [string]$Path,
        [string[]]$Allowed
    )

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    return $Allowed -contains $extension
}

function Initialize-DropZone {
    param(
        [object]$Zone,
        [object]$Rect,
        [ValidateSet('Source', 'Template')]
        [string]$Kind
    )

    $allowed = if ($Kind -eq 'Source') { @('.xls', '.xlsx') } else { @('.xlsx') }

    $zone.Add_MouseLeftButtonUp({
        if ($Kind -eq 'Source') { Select-SourceFile } else { Select-TemplateFile }
    }.GetNewClosure())

    $zone.Add_DragEnter({
        param($sender, $e)

        if ($e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) {
            $e.Effects = [System.Windows.DragDropEffects]::Copy
            $Rect.Stroke = $script:Window.Resources['PrimaryBrush']
            $Rect.StrokeThickness = 2
            $Rect.Fill = $script:Window.Resources['PrimarySoftBrush']
            $e.Handled = $true
        }
    }.GetNewClosure())

    $zone.Add_DragOver({
        param($sender, $e)

        if ($e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) {
            $e.Effects = [System.Windows.DragDropEffects]::Copy
        }
        else {
            $e.Effects = [System.Windows.DragDropEffects]::None
        }
        $e.Handled = $true
    }.GetNewClosure())

    $zone.Add_DragLeave({
        $Rect.Stroke = $script:Window.Resources['BorderBrush2']
        $Rect.StrokeThickness = 1
        $Rect.Fill = $script:Window.Resources['SurfaceBrush']
    }.GetNewClosure())

    $zone.Add_Drop({
        param($sender, $e)

        $Rect.Stroke = $script:Window.Resources['BorderBrush2']
        $Rect.StrokeThickness = 1
        $Rect.Fill = $script:Window.Resources['SurfaceBrush']

        $files = @($e.Data.GetData([System.Windows.DataFormats]::FileDrop))
        if ($files.Count -eq 0) {
            return
        }

        $candidate = [string]$files[0]
        if (-not (Test-FileExtension -Path $candidate -Allowed $allowed)) {
            $script:TouchedFields.Add($Kind) | Out-Null
            Show-Banner -Tone 'warn' -Text ('File harus berekstensi ' + ($allowed -join ' / ') + '.')
            Refresh-Validation
            return
        }

        Hide-Banner
        if ($Kind -eq 'Source') {
            Apply-SourcePath -Path $candidate
        }
        else {
            Apply-TemplatePath -Path $candidate
        }
    }.GetNewClosure())
}

Initialize-DropZone -Zone $script:SourceDropZone -Rect $script:SourceDropRect -Kind 'Source'
Initialize-DropZone -Zone $script:TemplateDropZone -Rect $script:TemplateDropRect -Kind 'Template'

$script:SourceBrowseButton.Add_Click({ Select-SourceFile })
$script:TemplateBrowseButton.Add_Click({ Select-TemplateFile })

$script:OutputFileBrowseButton.Add_Click({
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Title = 'Simpan file output'
    $dialog.Filter = 'Excel Workbook (*.xlsx)|*.xlsx'
    $dialog.DefaultExt = '.xlsx'
    $dialog.FileName = if ([string]::IsNullOrWhiteSpace($script:OutputFileTextBox.Text)) { 'AttendanceUpload_Output.xlsx' } else { [System.IO.Path]::GetFileName($script:OutputFileTextBox.Text) }
    if ($dialog.ShowDialog($script:Window)) {
        $script:OutputFileTextBox.Text = $dialog.FileName
        Refresh-Validation
    }
})

$script:OutputDirBrowseButton.Add_Click({
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Pilih folder output per karyawan'
    if ($script:OutputDirTextBox.Text -and (Test-Path -LiteralPath $script:OutputDirTextBox.Text)) {
        $dialog.SelectedPath = $script:OutputDirTextBox.Text
    }
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $script:OutputDirTextBox.Text = $dialog.SelectedPath
        Refresh-Validation
    }
})

foreach ($modeButton in @($script:ModeSingle, $script:ModeCombined, $script:ModePer, $script:ModeBoth)) {
    $modeButton.Add_Checked({
        Update-ModeUi -Mode (Get-SelectedMode)
        if ((Get-SelectedMode) -eq 'Single Employee') {
            $script:NikLookupTimer.Stop()
            $script:NikLookupTimer.Start()
        }
        else {
            $script:NikChip.Text = ''
        }
        Refresh-Validation
    })
}

$script:NikTextBox.Add_TextChanged({
    $script:TouchedFields.Add('Nik') | Out-Null
    $script:NikLookupDone = $false
    $script:NikResolved = $false
    $script:TargetNameTextBoxValue = ''
    Update-NikChip

    if ([string]::IsNullOrWhiteSpace($script:NikTextBox.Text)) {
        $script:NikLookupDone = $true
        Update-NikChip
        Refresh-Validation
        return
    }

    $script:NikLookupTimer.Stop()
    $script:NikLookupTimer.Start()
    Refresh-Validation
})

$script:NikTextBox.Add_LostFocus({
    $script:NikLookupTimer.Stop()
    if ($script:RunActive) {
        return
    }
    Resolve-TargetName
})

$script:SourceTextBox.Add_TextChanged({
    $script:TouchedFields.Add('Source') | Out-Null
    Refresh-Validation
})

$script:TemplateTextBox.Add_TextChanged({
    $script:TouchedFields.Add('Template') | Out-Null
    Refresh-Validation
})

$script:OutputFileTextBox.Add_TextChanged({
    $script:TouchedFields.Add('OutputFile') | Out-Null
    Refresh-Validation
})

$script:OutputDirTextBox.Add_TextChanged({
    $script:TouchedFields.Add('OutputDir') | Out-Null
    Refresh-Validation
})

$script:ClearHistoryButton.Add_Click({
    $script:UserState.RecentSources = @()
    $script:UserState.RecentTemplates = @()
    Save-UserState
    Update-HistoryChips
})

function Invoke-ConvertRun {
    Save-Config -Config @{
        SourcePath = $script:SourceTextBox.Text.Trim()
        TemplatePath = $script:TemplateTextBox.Text.Trim()
        Mode = Get-SelectedMode
        OutputPath = $script:OutputFileTextBox.Text.Trim()
        OutputDirectory = $script:OutputDirTextBox.Text.Trim()
        TargetNik = $script:NikTextBox.Text.Trim()
        TargetName = $script:TargetNameTextBoxValue
        SkipEmptyDates = [bool]$script:SkipEmptyDatesCheck.IsChecked
    }

    $script:LastOutputPath = $script:OutputFileTextBox.Text.Trim()
    $script:LastOutputDirectory = $script:OutputDirTextBox.Text.Trim()

    Start-Run -Kind 'Convert'
}

$script:ConvertButton.Add_Click({
    $script:TouchedFields.Add('Source') | Out-Null
    $script:TouchedFields.Add('Template') | Out-Null
    $script:TouchedFields.Add('Nik') | Out-Null
    $script:TouchedFields.Add('OutputFile') | Out-Null
    $script:TouchedFields.Add('OutputDir') | Out-Null

    $errors = @(Test-FormState)
    if ($errors.Count -gt 0) {
        Refresh-Validation -ShowErrors
        Show-Banner -Tone 'warn' -Text ('Ada ' + $errors.Count + ' field yang perlu diperbaiki sebelum convert.')
        $firstField = [string]$errors[0].Field
        switch ($firstField) {
            'Source' { [void]$script:SourceDropZone.Focus() }
            'Template' { [void]$script:TemplateDropZone.Focus() }
            'Nik' { [void]$script:NikTextBox.Focus() }
            'OutputFile' { [void]$script:OutputFileTextBox.Focus() }
            'OutputDir' { [void]$script:OutputDirTextBox.Focus() }
        }
        return
    }

    if ((Get-SelectedMode) -eq 'Single Employee') {
        $script:NikLookupTimer.Stop()
        Resolve-TargetName
        if (-not $script:NikResolved) {
            # Nama belum tercache (Excel tidak dijalankan dulu di UI). Worker lookup
            # menjalankan Excel di proses terpisah; setelah itu convert dilanjutkan.
            Start-Run -Kind 'Lookup'
            return
        }
    }

    Invoke-ConvertRun
})

$script:PreviewButton.Add_Click({
    $sourcePath = $script:SourceTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($sourcePath) -or -not (Test-Path -LiteralPath $sourcePath)) {
        $script:TouchedFields.Add('Source') | Out-Null
        Show-Banner -Tone 'warn' -Text 'Pilih file source timesheet yang valid sebelum preview.'
        Refresh-Validation
        return
    }

    Start-Run -Kind 'Preview'
})

$script:OpenOutputButton.Add_Click({
    Open-PathInExplorer -Path (Get-OpenTargetPath)
})

$script:CancelButton.Add_Click({
    $script:CancelRequested = $true
    if (-not [string]::IsNullOrWhiteSpace($script:RunStopFile)) {
        try {
            Set-Content -LiteralPath $script:RunStopFile -Value 'stop' -Encoding ASCII
        }
        catch {
        }
    }
    $script:StatusText.Text = 'Menghentikan...'
})

$script:BannerAction1Button.Add_Click({
    if ($null -ne $script:BannerAction1) { & $script:BannerAction1 }
})

$script:BannerAction2Button.Add_Click({
    if ($null -ne $script:BannerAction2) { & $script:BannerAction2 }
})

$script:LogToggle.Add_Click({
    if ($script:LogPanel.Visibility -eq 'Visible') { Hide-LogPanel } else { Show-LogPanel }
})

$script:LogCopyButton.Add_Click({
    if (-not [string]::IsNullOrWhiteSpace($script:LogTextBox.Text)) {
        [System.Windows.Clipboard]::SetText($script:LogTextBox.Text)
        $script:LogCopyButton.Content = 'Tersalin'
    }
})

$script:LogFolderButton.Add_Click({
    Start-Process explorer.exe $script:LogRoot
})

$script:LogCloseButton.Add_Click({
    Hide-LogPanel
})

$script:ThemeButton.Add_Click({
    $next = if ($script:ThemeName -eq 'Dark') { 'Light' } else { 'Dark' }
    Set-AppTheme -Theme $next
})

$script:InfoButton.Add_Click({
    Show-InfoWindow
})

$script:Window.Add_PreviewKeyDown({
    param($sender, $e)

    $modifiers = [System.Windows.Input.Keyboard]::Modifiers

    if ($modifiers -eq [System.Windows.Input.ModifierKeys]::Control) {
        switch ($e.Key) {
            'O' { Select-SourceFile; $e.Handled = $true; return }
            'T' { Select-TemplateFile; $e.Handled = $true; return }
            'L' {
                if ($script:LogPanel.Visibility -eq 'Visible') { Hide-LogPanel } else { Show-LogPanel }
                $e.Handled = $true
                return
            }
            'D' {
                $next = if ($script:ThemeName -eq 'Dark') { 'Light' } else { 'Dark' }
                Set-AppTheme -Theme $next
                $e.Handled = $true
                return
            }
            'Enter' {
                if ($script:ConvertButton.IsEnabled) {
                    $script:ConvertButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
                }
                $e.Handled = $true
                return
            }
        }
    }

    if ($e.Key -eq 'F1') {
        Show-InfoWindow
        $e.Handled = $true
    }
})

$script:Window.Add_Closing({
    $script:UserState.WindowWidth = $script:Window.Width
    $script:UserState.WindowHeight = $script:Window.Height
    Save-UserState
})

if ([double]$script:UserState.WindowWidth -gt 0) {
    $script:Window.Width = [double]$script:UserState.WindowWidth
    $script:Window.Height = [double]$script:UserState.WindowHeight
}

$script:SkipEmptyDatesCheck.IsChecked = [bool]$script:Config.SkipEmptyDates
$script:NikTextBox.Text = [string]$script:Config.TargetNik
$script:OutputFileTextBox.Text = [string]$script:Config.OutputPath
$script:OutputDirTextBox.Text = [string]$script:Config.OutputDirectory
$script:TemplateTextBox.Text = [string]$script:Config.TemplatePath

Set-SelectedMode -Mode ([string]$script:Config.Mode)
Update-ModeUi -Mode (Get-SelectedMode)
Update-HistoryChips

if (-not [string]::IsNullOrWhiteSpace([string]$script:Config.SourcePath)) {
    Apply-SourcePath -Path ([string]$script:Config.SourcePath)
}
else {
    $script:SourceMeta.Text = 'Belum ada file dipilih'
}

if (-not [string]::IsNullOrWhiteSpace([string]$script:Config.TemplatePath)) {
    Apply-TemplatePath -Path ([string]$script:Config.TemplatePath)
}
else {
    $script:TemplateMeta.Text = 'Belum ada file dipilih'
}

Set-AppTheme -Theme $script:ThemeName
Set-RunState -State 'idle'
Refresh-Validation

Add-LogLine -Message ('Aplikasi dimulai - v' + $script:AppVersion) -Level 'Status'

$script:Window.Add_Loaded({
    Refresh-Validation
    if ((Get-SelectedMode) -eq 'Single Employee' -and -not [string]::IsNullOrWhiteSpace($script:NikTextBox.Text)) {
        $script:NikLookupTimer.Stop()
        $script:NikLookupTimer.Start()
    }
})

try {
    if ($SelfTest -or -not [Environment]::UserInteractive) {
        # SelfTest / environment non-interaktif (mis. dipanggil agen lewat console):
        # jangan buka jendela, cukup cek skrip sampai titik ini tanpa error.
        if ($SelfTest) {
            Write-Output 'SelfTest OK'
        }
        exit 0
    }

    [void]$script:Window.ShowDialog()
}
catch {
    # Simpan jejak error ke file supaya kegagalan fatal bisa didiagnosis tanpa debugger.
    try {
        $crashLog = Join-Path $env:TEMP 'TimesheetAttendanceTool-crash.log'
        $dump = @(
            ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $_.Exception.Message)
            $_.ScriptStackTrace
            $_.Exception.ToString()
        ) -join [Environment]::NewLine
        Add-Content -LiteralPath $crashLog -Value $dump -Encoding UTF8
    }
    catch {
    }

    throw
}

