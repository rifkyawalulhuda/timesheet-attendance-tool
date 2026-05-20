[CmdletBinding()]
param(
    [switch]$SelfTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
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
        get
        {
            return _process.HasExited;
        }
    }

    public int ExitCode
    {
        get
        {
            return _process.HasExited ? _process.ExitCode : 0;
        }
    }

    public string StandardOutput
    {
        get
        {
            lock (_sync)
            {
                return _stdout.ToString();
            }
        }
    }

    public string StandardError
    {
        get
        {
            lock (_sync)
            {
                return _stderr.ToString();
            }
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

    public void Dispose()
    {
        _process.Dispose();
    }
}
"@

$singleScriptPath = Join-Path $PSScriptRoot 'scripts\convert-timesheet-upload.ps1'
$batchScriptPath = Join-Path $PSScriptRoot 'scripts\convert-timesheet-upload-batch.ps1'
$previewScriptPath = Join-Path $PSScriptRoot 'scripts\list-timesheet-employees.ps1'
$configPath = Join-Path $PSScriptRoot 'TimesheetAttendanceTool.context.json'

if (-not (Test-Path -LiteralPath $singleScriptPath)) {
    throw "Single conversion script not found: $singleScriptPath"
}

if (-not (Test-Path -LiteralPath $batchScriptPath)) {
    throw "Batch conversion script not found: $batchScriptPath"
}

if (-not (Test-Path -LiteralPath $previewScriptPath)) {
    throw "Preview script not found: $previewScriptPath"
}

function Load-Config {
    if (-not (Test-Path -LiteralPath $configPath)) {
        return @{
            SourcePath = 'C:\Users\RifkyAwalulHuda\Downloads\Timesheet\Tsheet.xls'
            TemplatePath = 'C:\Users\RifkyAwalulHuda\Downloads\Timesheet\DODI_AttendanceUpload.xlsx'
            Mode = 'Single Employee'
            OutputPath = 'C:\Users\RifkyAwalulHuda\Downloads\Timesheet\DODI_AttendanceUpload_sample.xlsx'
            OutputDirectory = 'C:\Users\RifkyAwalulHuda\Downloads\Timesheet\AttendanceUpload_PerEmployee'
            TargetNik = 'CLC-001'
            TargetName = 'DODI SUPRAPTO'
            SkipEmptyDates = $false
        }
    }

    try {
        $rawConfig = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
        return @{
            SourcePath = [string]$rawConfig.SourcePath
            TemplatePath = [string]$rawConfig.TemplatePath
            Mode = [string]$rawConfig.Mode
            OutputPath = [string]$rawConfig.OutputPath
            OutputDirectory = [string]$rawConfig.OutputDirectory
            TargetNik = [string]$rawConfig.TargetNik
            TargetName = [string]$rawConfig.TargetName
            SkipEmptyDates = [bool]$rawConfig.SkipEmptyDates
        }
    }
    catch {
        return @{
            SourcePath = ''
            TemplatePath = ''
            Mode = 'Single Employee'
            OutputPath = ''
            OutputDirectory = ''
            TargetNik = ''
            TargetName = ''
            SkipEmptyDates = $false
        }
    }
}

function Save-Config {
    param(
        [hashtable]$Config
    )

    $Config | ConvertTo-Json | Set-Content -LiteralPath $configPath -Encoding UTF8
}

function New-Label {
    param(
        [string]$Text,
        [int]$X,
        [int]$Y,
        [int]$Width = 150
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Location = New-Object System.Drawing.Point($X, $Y)
    $label.Size = New-Object System.Drawing.Size($Width, 24)
    return $label
}

function New-TextBox {
    param(
        [int]$X,
        [int]$Y,
        [int]$Width = 500
    )

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Location = New-Object System.Drawing.Point($X, $Y)
    $textBox.Size = New-Object System.Drawing.Size($Width, 24)
    return $textBox
}

function Reset-ProgressIndicator {
    param(
        [System.Windows.Forms.Panel]$ProgressHost,
        [System.Windows.Forms.Panel]$ProgressIndicator
    )

    $indicatorWidth = [Math]::Max(120, [Math]::Min(220, [int]($ProgressHost.Width * 0.22)))
    $ProgressIndicator.Size = New-Object System.Drawing.Size($indicatorWidth, [Math]::Max(1, $ProgressHost.Height - 2))
    $ProgressIndicator.Location = New-Object System.Drawing.Point(-$indicatorWidth, 1)
}

function Add-LogLine {
    param(
        [System.Windows.Forms.TextBox]$LogTextBox,
        [string]$Message
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $LogTextBox.AppendText("[$timestamp] $Message`r`n")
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

function Get-EmployeeLookupCacheKey {
    param([string]$SourcePath)

    if ([string]::IsNullOrWhiteSpace($SourcePath) -or -not (Test-Path -LiteralPath $SourcePath)) {
        return ''
    }

    $item = Get-Item -LiteralPath $SourcePath
    return ('{0}|{1}' -f $item.FullName.ToLowerInvariant(), $item.LastWriteTimeUtc.Ticks)
}

function Get-EmployeeLookupTable {
    param(
        [string]$SourcePath,
        [System.Windows.Forms.Form]$Form,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.TextBox]$LogTextBox,
        [switch]$Quiet
    )

    $cacheKey = Get-EmployeeLookupCacheKey -SourcePath $SourcePath
    if ([string]::IsNullOrWhiteSpace($cacheKey)) {
        return $null
    }

    if ($script:EmployeeLookupCache.ContainsKey($cacheKey)) {
        return $script:EmployeeLookupCache[$cacheKey]
    }

    if (-not $Quiet) {
        Add-LogLine -LogTextBox $LogTextBox -Message 'Membaca daftar karyawan dari source timesheet'
    }

    $request = [ordered]@{
        Mode = 'LookupEmployees'
        ScriptPath = $previewScriptPath
        Arguments = [ordered]@{
            SourcePath = $SourcePath
        }
        OutputPath = ''
        OutputDirectory = ''
        ActivityText = 'Status: Membaca daftar karyawan dari source timesheet...'
    }

    $result = Invoke-ConversionRequest -Request $request -Form $Form -StatusLabel $StatusLabel -LogTextBox $LogTextBox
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

function Update-TargetNameFromNik {
    param(
        [string]$SourcePath,
        [string]$Mode,
        [System.Windows.Forms.TextBox]$NikTextBox,
        [System.Windows.Forms.TextBox]$NameTextBox,
        [System.Windows.Forms.Form]$Form,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.TextBox]$LogTextBox,
        [switch]$Quiet
    )

    if ($script:IsResolvingTargetName) {
        return
    }

    if ($Mode -ne 'Single Employee') {
        return
    }

    $nik = $NikTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($nik)) {
        $NameTextBox.Text = ''
        return
    }

    if ([string]::IsNullOrWhiteSpace($SourcePath) -or -not (Test-Path -LiteralPath $SourcePath)) {
        $NameTextBox.Text = ''
        return
    }

    $script:IsResolvingTargetName = $true
    try {
        $lookupTable = Get-EmployeeLookupTable -SourcePath $SourcePath -Form $Form -StatusLabel $StatusLabel -LogTextBox $LogTextBox -Quiet:$Quiet
        if ($null -eq $lookupTable) {
            return
        }

        $lookupKey = $nik.ToUpperInvariant()
        if ($lookupTable.ContainsKey($lookupKey)) {
            $employee = $lookupTable[$lookupKey]
            $resolvedName = [string]$employee.Name
            if ($NameTextBox.Text -ne $resolvedName) {
                $NameTextBox.Text = $resolvedName
            }
            return
        }

        $NameTextBox.Text = ''
    }
    finally {
        $script:IsResolvingTargetName = $false
    }
}

function Update-ModeUi {
    param(
        [string]$Mode,
        [System.Windows.Forms.Label]$NikLabel,
        [System.Windows.Forms.TextBox]$NikTextBox,
        [System.Windows.Forms.Label]$NameLabel,
        [System.Windows.Forms.TextBox]$NameTextBox,
        [System.Windows.Forms.Label]$OutputFileLabel,
        [System.Windows.Forms.TextBox]$OutputFileTextBox,
        [System.Windows.Forms.Button]$OutputFileBrowseButton,
        [System.Windows.Forms.Label]$OutputDirLabel,
        [System.Windows.Forms.TextBox]$OutputDirTextBox,
        [System.Windows.Forms.Button]$OutputDirBrowseButton
    )

    $isSingle = $Mode -eq 'Single Employee'
    $isCombinedLike = $Mode -in @('Single Employee', 'Combined', 'Both')
    $isDirectoryLike = $Mode -in @('Per Employee', 'Both')

    $NikLabel.Visible = $isSingle
    $NikTextBox.Visible = $isSingle
    $NameLabel.Visible = $isSingle
    $NameTextBox.Visible = $isSingle

    $OutputFileLabel.Visible = $isCombinedLike
    $OutputFileTextBox.Visible = $isCombinedLike
    $OutputFileBrowseButton.Visible = $isCombinedLike

    $OutputDirLabel.Visible = $isDirectoryLike
    $OutputDirTextBox.Visible = $isDirectoryLike
    $OutputDirBrowseButton.Visible = $isDirectoryLike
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

function Show-EmployeePreviewWindow {
    param(
        [object[]]$Employees
    )

    $previewForm = New-Object System.Windows.Forms.Form
    $previewForm.Text = 'Preview Employee List'
    $previewForm.StartPosition = 'CenterParent'
    $previewForm.Size = New-Object System.Drawing.Size(760, 560)
    $previewForm.MinimumSize = New-Object System.Drawing.Size(760, 560)
    $previewForm.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $infoLabel = New-Object System.Windows.Forms.Label
    $infoLabel.Text = 'Total employee: ' + $Employees.Count
    $infoLabel.Location = New-Object System.Drawing.Point(15, 15)
    $infoLabel.Size = New-Object System.Drawing.Size(240, 24)
    $previewForm.Controls.Add($infoLabel)

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = New-Object System.Drawing.Point(15, 45)
    $grid.Size = New-Object System.Drawing.Size(710, 430)
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AllowUserToResizeRows = $false
    $grid.SelectionMode = 'FullRowSelect'
    $grid.MultiSelect = $false
    $grid.AutoSizeColumnsMode = 'Fill'
    $grid.RowHeadersVisible = $false
    [void]$grid.Columns.Add('NIK', 'NIK')
    [void]$grid.Columns.Add('Name', 'Name')
    [void]$grid.Columns.Add('Period', 'Period')
    [void]$grid.Columns.Add('Sheet', 'Sheet')

    foreach ($employee in $Employees) {
        [void]$grid.Rows.Add(
            [string]$employee.NIK,
            [string]$employee.Name,
            [string]$employee.Period,
            [string]$employee.Sheet
        )
    }

    $previewForm.Controls.Add($grid)

    $closeButton = New-Object System.Windows.Forms.Button
    $closeButton.Text = 'Close'
    $closeButton.Location = New-Object System.Drawing.Point(615, 485)
    $closeButton.Size = New-Object System.Drawing.Size(110, 30)
    $closeButton.Add_Click({ $previewForm.Close() })
    $previewForm.Controls.Add($closeButton)

    [void]$previewForm.ShowDialog()
}

function Show-AppInfoWindow {
    $infoForm = New-Object System.Windows.Forms.Form
    $infoForm.Text = 'Application Info'
    $infoForm.StartPosition = 'CenterParent'
    $infoForm.Size = New-Object System.Drawing.Size(700, 390)
    $infoForm.MinimumSize = New-Object System.Drawing.Size(700, 390)
    $infoForm.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $headerLabel = New-Object System.Windows.Forms.Label
    $headerLabel.Text = 'Internal Application Information'
    $headerLabel.Location = New-Object System.Drawing.Point(18, 18)
    $headerLabel.Size = New-Object System.Drawing.Size(420, 24)
    $headerLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 11)
    $infoForm.Controls.Add($headerLabel)

    $detailsPanel = New-Object System.Windows.Forms.Panel
    $detailsPanel.Location = New-Object System.Drawing.Point(18, 55)
    $detailsPanel.Size = New-Object System.Drawing.Size(648, 255)
    $detailsPanel.BorderStyle = 'FixedSingle'
    $detailsPanel.BackColor = [System.Drawing.Color]::White
    $infoForm.Controls.Add($detailsPanel)

    $rows = @(
        @{ Label = 'Company'; Value = 'PT. Sankyu Indonesia'; Height = 30 }
        @{ Label = 'Product'; Value = 'Timesheet Re Formatter to Spissy Template'; Height = 50 }
        @{ Label = 'Description'; Value = 'Aplikasi ini hanya dipakai secara internal di PT. Sankyu Indonesia, untuk bantuan support hubungi:'; Height = 74 }
        @{ Label = 'Email'; Value = 'rifki@sankyu.co.id / rifkyawalulhuda@gmail.com'; Height = 50 }
        @{ Label = 'Whatsapp'; Value = 'wa.me/6281385368629'; Height = 38 }
    )

    $currentY = 18
    foreach ($row in $rows) {
        $label = New-Object System.Windows.Forms.Label
        $label.Text = $row.Label
        $label.Location = New-Object System.Drawing.Point(18, $currentY)
        $label.Size = New-Object System.Drawing.Size(110, 24)
        $label.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
        $detailsPanel.Controls.Add($label)

        $valueLabel = New-Object System.Windows.Forms.Label
        $valueLabel.Text = $row.Value
        $valueLabel.Location = New-Object System.Drawing.Point(135, $currentY)
        $valueLabel.Size = New-Object System.Drawing.Size(490, $row.Height)
        $valueLabel.Font = New-Object System.Drawing.Font('Segoe UI', 10)
        $valueLabel.AutoEllipsis = $false
        $detailsPanel.Controls.Add($valueLabel)

        $currentY += [int]$row.Height
    }

    $okButton = New-Object System.Windows.Forms.Button
    $okButton.Text = 'OK'
    $okButton.Location = New-Object System.Drawing.Point(556, 320)
    $okButton.Size = New-Object System.Drawing.Size(110, 30)
    $okButton.Add_Click({ $infoForm.Close() })
    $infoForm.Controls.Add($okButton)

    [void]$infoForm.ShowDialog()
}

function Set-UiBusyState {
    param(
        [bool]$IsBusy,
        [System.Windows.Forms.Button]$ConvertButton,
        [System.Windows.Forms.Button]$PreviewButton,
        [System.Windows.Forms.Button]$OpenFolderButton,
        [System.Windows.Forms.Panel]$ProgressHost,
        [System.Windows.Forms.Panel]$ProgressIndicator,
        [System.Windows.Forms.Timer]$ProgressTimer,
        [System.Windows.Forms.Label]$StatusLabel,
        [string]$BusyText = 'Status: Running...'
    )

    $ConvertButton.Enabled = -not $IsBusy
    $PreviewButton.Enabled = -not $IsBusy
    $OpenFolderButton.Enabled = -not $IsBusy

    if ($IsBusy) {
        Reset-ProgressIndicator -ProgressHost $ProgressHost -ProgressIndicator $ProgressIndicator
        $ProgressHost.Visible = $true
        $ProgressIndicator.Visible = $true
        $ProgressTimer.Start()
        $StatusLabel.Text = $BusyText
    }
    else {
        $ProgressTimer.Stop()
        Reset-ProgressIndicator -ProgressHost $ProgressHost -ProgressIndicator $ProgressIndicator
        $ProgressIndicator.Visible = $false
        $ProgressHost.Visible = $true
        $StatusLabel.Text = 'Status: Idle'
    }

    $ProgressHost.Refresh()
    $ProgressIndicator.Refresh()
    $StatusLabel.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
}

function Convert-ToProcessArgumentString {
    param(
        [string[]]$Arguments
    )

    return [string]::Join(' ', ($Arguments | ForEach-Object {
        if ($_ -match '\s') {
            '"' + ($_ -replace '"', '\"') + '"'
        }
        else {
            $_
        }
    }))
}

function Process-RunnerLines {
    param(
        [string[]]$Lines,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.TextBox]$LogTextBox
    )

    foreach ($line in @($Lines)) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }

        if ($line.StartsWith('STATUS:')) {
            $StatusLabel.Text = 'Status: ' + $line.Substring(7).Trim()
            $StatusLabel.Refresh()
            continue
        }

        Add-LogLine -LogTextBox $LogTextBox -Message $line
    }
}

function Invoke-ConversionRequest {
    param(
        $Request,
        [System.Windows.Forms.Form]$Form,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.TextBox]$LogTextBox
    )

    $argList = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', $Request.ScriptPath
    )

    foreach ($pair in $Request.Arguments.GetEnumerator()) {
        if ($pair.Value -is [bool]) {
            if ([bool]$pair.Value) {
                $argList += '-' + $pair.Key
            }
            continue
        }

        if ($pair.Value -is [string] -and [string]::IsNullOrWhiteSpace([string]$pair.Value)) {
            continue
        }

        $argList += '-' + $pair.Key
        $argList += [string]$pair.Value
    }

    $arguments = Convert-ToProcessArgumentString -Arguments $argList
    $runner = $null

    try {
        $runner = [AsyncProcessRunner]::Start(
            'powershell.exe',
            $arguments,
            $PSScriptRoot
        )

        if ($Request.ActivityText) {
            $StatusLabel.Text = $Request.ActivityText
            $StatusLabel.Refresh()
        }

        while (-not $runner.HasExited) {
            Process-RunnerLines -Lines ($runner.DequeueStandardOutputLines()) -StatusLabel $StatusLabel -LogTextBox $LogTextBox
            foreach ($line in @($runner.DequeueStandardErrorLines())) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    Add-LogLine -LogTextBox $LogTextBox -Message ('STDERR: ' + $line)
                }
            }

            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 150
        }

        $runner.WaitForExit()

        $stdout = $runner.StandardOutput.Trim()
        $stderr = $runner.StandardError.Trim()

        Process-RunnerLines -Lines ($runner.DequeueStandardOutputLines()) -StatusLabel $StatusLabel -LogTextBox $LogTextBox
        foreach ($line in @($runner.DequeueStandardErrorLines())) {
            if (-not [string]::IsNullOrWhiteSpace($line)) {
                Add-LogLine -LogTextBox $LogTextBox -Message ('STDERR: ' + $line)
            }
        }

        return [pscustomobject]@{
            ExitCode = $runner.ExitCode
            StdOut = $stdout
            StdErr = $stderr
            Mode = $Request.Mode
            OutputPath = $Request.OutputPath
            OutputDirectory = $Request.OutputDirectory
        }
    }
    finally {
        if ($runner) {
            $runner.Dispose()
        }
        $Form.Refresh()
    }
}

if ($SelfTest) {
    [void](Load-Config)
    Write-Output 'SelfTest OK'
    return
}

$config = Load-Config
$script:EmployeeLookupCache = @{}
$script:IsResolvingTargetName = $false

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Timesheet Attendance Upload Tool'
$form.StartPosition = 'CenterScreen'
$form.Size = New-Object System.Drawing.Size(860, 700)
$form.MinimumSize = New-Object System.Drawing.Size(860, 700)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

$titleLabel = New-Label -Text 'Convert Sankyu Timesheet ke Attendance Upload Spissy' -X 20 -Y 20 -Width 500
$titleLabel.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 13)
$form.Controls.Add($titleLabel)

$subtitleLabel = New-Label -Text 'Lokal dan offline. Kolom tanggal output disimpan sebagai text.' -X 20 -Y 50 -Width 520
$subtitleLabel.ForeColor = [System.Drawing.Color]::DimGray
$form.Controls.Add($subtitleLabel)

$infoButton = New-Object System.Windows.Forms.Button
$infoButton.Text = 'Info'
$infoButton.Location = New-Object System.Drawing.Point(740, 18)
$infoButton.Size = New-Object System.Drawing.Size(80, 48)
$infoButton.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
$form.Controls.Add($infoButton)

$sourceLabel = New-Label -Text 'Source Timesheet (.xls)' -X 20 -Y 95 -Width 180
$sourceTextBox = New-TextBox -X 200 -Y 92 -Width 520
$sourceTextBox.Text = [string]$config.SourcePath
$sourceBrowseButton = New-Object System.Windows.Forms.Button
$sourceBrowseButton.Text = 'Browse'
$sourceBrowseButton.Location = New-Object System.Drawing.Point(730, 90)
$sourceBrowseButton.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.AddRange(@($sourceLabel, $sourceTextBox, $sourceBrowseButton))

$templateLabel = New-Label -Text 'Template Upload (.xlsx)' -X 20 -Y 130 -Width 180
$templateTextBox = New-TextBox -X 200 -Y 127 -Width 520
$templateTextBox.Text = [string]$config.TemplatePath
$templateBrowseButton = New-Object System.Windows.Forms.Button
$templateBrowseButton.Text = 'Browse'
$templateBrowseButton.Location = New-Object System.Drawing.Point(730, 125)
$templateBrowseButton.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.AddRange(@($templateLabel, $templateTextBox, $templateBrowseButton))

$modeLabel = New-Label -Text 'Mode' -X 20 -Y 165 -Width 180
$modeComboBox = New-Object System.Windows.Forms.ComboBox
$modeComboBox.Location = New-Object System.Drawing.Point(200, 162)
$modeComboBox.Size = New-Object System.Drawing.Size(240, 26)
$modeComboBox.DropDownStyle = 'DropDownList'
[void]$modeComboBox.Items.AddRange(@('Single Employee', 'Combined', 'Per Employee', 'Both'))
$modeComboBox.SelectedItem = if ($modeComboBox.Items.Contains([string]$config.Mode)) { [string]$config.Mode } else { 'Single Employee' }
$form.Controls.AddRange(@($modeLabel, $modeComboBox))

$nikLabel = New-Label -Text 'Target NIK' -X 20 -Y 200 -Width 180
$nikTextBox = New-TextBox -X 200 -Y 197 -Width 240
$nikTextBox.Text = [string]$config.TargetNik
$form.Controls.AddRange(@($nikLabel, $nikTextBox))

$nameLabel = New-Label -Text 'Target Name (otomatis)' -X 20 -Y 235 -Width 180
$nameTextBox = New-TextBox -X 200 -Y 232 -Width 360
$nameTextBox.Text = [string]$config.TargetName
$nameTextBox.ReadOnly = $true
$nameTextBox.BackColor = [System.Drawing.Color]::WhiteSmoke
$form.Controls.AddRange(@($nameLabel, $nameTextBox))

$outputFileLabel = New-Label -Text 'Output File (.xlsx)' -X 20 -Y 270 -Width 180
$outputFileTextBox = New-TextBox -X 200 -Y 267 -Width 520
$outputFileTextBox.Text = [string]$config.OutputPath
$outputFileBrowseButton = New-Object System.Windows.Forms.Button
$outputFileBrowseButton.Text = 'Browse'
$outputFileBrowseButton.Location = New-Object System.Drawing.Point(730, 265)
$outputFileBrowseButton.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.AddRange(@($outputFileLabel, $outputFileTextBox, $outputFileBrowseButton))

$outputDirLabel = New-Label -Text 'Output Folder' -X 20 -Y 305 -Width 180
$outputDirTextBox = New-TextBox -X 200 -Y 302 -Width 520
$outputDirTextBox.Text = [string]$config.OutputDirectory
$outputDirBrowseButton = New-Object System.Windows.Forms.Button
$outputDirBrowseButton.Text = 'Browse'
$outputDirBrowseButton.Location = New-Object System.Drawing.Point(730, 300)
$outputDirBrowseButton.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.AddRange(@($outputDirLabel, $outputDirTextBox, $outputDirBrowseButton))

$skipEmptyDatesCheckBox = New-Object System.Windows.Forms.CheckBox
$skipEmptyDatesCheckBox.Text = 'Lewati tanggal kosong di source timesheet'
$skipEmptyDatesCheckBox.Location = New-Object System.Drawing.Point(200, 336)
$skipEmptyDatesCheckBox.Size = New-Object System.Drawing.Size(320, 24)
$skipEmptyDatesCheckBox.Checked = [bool]$config.SkipEmptyDates
$form.Controls.Add($skipEmptyDatesCheckBox)

$convertButton = New-Object System.Windows.Forms.Button
$convertButton.Text = 'Convert'
$convertButton.Location = New-Object System.Drawing.Point(20, 370)
$convertButton.Size = New-Object System.Drawing.Size(140, 34)
$convertButton.BackColor = [System.Drawing.Color]::FromArgb(33, 115, 70)
$convertButton.ForeColor = [System.Drawing.Color]::White
$convertButton.FlatStyle = 'Flat'
$form.Controls.Add($convertButton)

$previewButton = New-Object System.Windows.Forms.Button
$previewButton.Text = 'Preview Employee List'
$previewButton.Location = New-Object System.Drawing.Point(170, 370)
$previewButton.Size = New-Object System.Drawing.Size(170, 34)
$form.Controls.Add($previewButton)

$openFolderButton = New-Object System.Windows.Forms.Button
$openFolderButton.Text = 'Open Output'
$openFolderButton.Location = New-Object System.Drawing.Point(350, 370)
$openFolderButton.Size = New-Object System.Drawing.Size(140, 34)
$form.Controls.Add($openFolderButton)

$statusLabel = New-Label -Text 'Status: Idle' -X 500 -Y 377 -Width 320
$form.Controls.Add($statusLabel)

$progressHost = New-Object System.Windows.Forms.Panel
$progressHost.Location = New-Object System.Drawing.Point(20, 413)
$progressHost.Size = New-Object System.Drawing.Size(800, 20)
$progressHost.BorderStyle = 'FixedSingle'
$progressHost.BackColor = [System.Drawing.Color]::FromArgb(244, 244, 244)
$form.Controls.Add($progressHost)

$progressIndicator = New-Object System.Windows.Forms.Panel
$progressIndicator.BackColor = [System.Drawing.Color]::FromArgb(39, 174, 96)
$progressIndicator.Visible = $false
Reset-ProgressIndicator -ProgressHost $progressHost -ProgressIndicator $progressIndicator
$progressHost.Controls.Add($progressIndicator)

$progressTimer = New-Object System.Windows.Forms.Timer
$progressTimer.Interval = 28
$progressTimer.Add_Tick({
    if (-not $progressIndicator.Visible) {
        return
    }

    $nextX = $progressIndicator.Left + 14
    if ($nextX -ge $progressHost.Width) {
        $nextX = -$progressIndicator.Width
    }

    $progressIndicator.Left = $nextX
    $progressHost.Refresh()
})

$nikLookupTimer = New-Object System.Windows.Forms.Timer
$nikLookupTimer.Interval = 450
$nikLookupTimer.Add_Tick({
    $nikLookupTimer.Stop()
    Update-TargetNameFromNik `
        -SourcePath $sourceTextBox.Text.Trim() `
        -Mode ([string]$modeComboBox.SelectedItem) `
        -NikTextBox $nikTextBox `
        -NameTextBox $nameTextBox `
        -Form $form `
        -StatusLabel $statusLabel `
        -LogTextBox $logTextBox `
        -Quiet
})

$logLabel = New-Label -Text 'Log' -X 20 -Y 420 -Width 100
$logLabel.Location = New-Object System.Drawing.Point(20, 443)
$form.Controls.Add($logLabel)

$logTextBox = New-Object System.Windows.Forms.TextBox
$logTextBox.Location = New-Object System.Drawing.Point(20, 468)
$logTextBox.Size = New-Object System.Drawing.Size(800, 172)
$logTextBox.Multiline = $true
$logTextBox.ScrollBars = 'Vertical'
$logTextBox.ReadOnly = $true
$logTextBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$form.Controls.Add($logTextBox)

$openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
$saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
$folderBrowserDialog = New-Object System.Windows.Forms.FolderBrowserDialog

$script:LastOutputPath = [string]$config.OutputPath
$script:LastOutputDirectory = [string]$config.OutputDirectory

$sourceBrowseButton.Add_Click({
    $openFileDialog.Filter = 'Excel Timesheet (*.xls;*.xlsx)|*.xls;*.xlsx|All Files (*.*)|*.*'
    if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $sourceTextBox.Text = $openFileDialog.FileName
        if ([string]::IsNullOrWhiteSpace($outputFileTextBox.Text)) {
            $outputFileTextBox.Text = Get-DefaultCombinedOutputPath -SourcePath $sourceTextBox.Text
        }
        if ([string]::IsNullOrWhiteSpace($outputDirTextBox.Text)) {
            $outputDirTextBox.Text = Get-DefaultPerEmployeeOutputDirectory -SourcePath $sourceTextBox.Text
        }
        $nikLookupTimer.Stop()
        $nikLookupTimer.Start()
    }
})

$sourceTextBox.Add_Leave({
    $nikLookupTimer.Stop()
    $nikLookupTimer.Start()
})

$nikTextBox.Add_TextChanged({
    if ([string]::IsNullOrWhiteSpace($nikTextBox.Text)) {
        $nameTextBox.Text = ''
        $nikLookupTimer.Stop()
        return
    }

    if ([string]$modeComboBox.SelectedItem -ne 'Single Employee') {
        return
    }

    $nikLookupTimer.Stop()
    $nikLookupTimer.Start()
})

$nikTextBox.Add_Leave({
    $nikLookupTimer.Stop()
    $nikLookupTimer.Start()
})

$templateBrowseButton.Add_Click({
    $openFileDialog.Filter = 'Excel Template (*.xlsx)|*.xlsx|All Files (*.*)|*.*'
    if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $templateTextBox.Text = $openFileDialog.FileName
    }
})

$outputFileBrowseButton.Add_Click({
    $saveFileDialog.Filter = 'Excel Workbook (*.xlsx)|*.xlsx'
    $saveFileDialog.FileName = if ([string]::IsNullOrWhiteSpace($outputFileTextBox.Text)) { 'AttendanceUpload_Output.xlsx' } else { Split-Path -Leaf $outputFileTextBox.Text }
    if ($saveFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $outputFileTextBox.Text = $saveFileDialog.FileName
    }
})

$outputDirBrowseButton.Add_Click({
    if ($folderBrowserDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $outputDirTextBox.Text = $folderBrowserDialog.SelectedPath
    }
})

$modeComboBox.Add_SelectedIndexChanged({
    $mode = [string]$modeComboBox.SelectedItem
    if ($mode -in @('Combined', 'Both') -and [string]::IsNullOrWhiteSpace($outputFileTextBox.Text)) {
        $outputFileTextBox.Text = Get-DefaultCombinedOutputPath -SourcePath $sourceTextBox.Text
    }
    if ($mode -in @('Per Employee', 'Both') -and [string]::IsNullOrWhiteSpace($outputDirTextBox.Text)) {
        $outputDirTextBox.Text = Get-DefaultPerEmployeeOutputDirectory -SourcePath $sourceTextBox.Text
    }

    Update-ModeUi -Mode $mode `
        -NikLabel $nikLabel -NikTextBox $nikTextBox `
        -NameLabel $nameLabel -NameTextBox $nameTextBox `
        -OutputFileLabel $outputFileLabel -OutputFileTextBox $outputFileTextBox -OutputFileBrowseButton $outputFileBrowseButton `
        -OutputDirLabel $outputDirLabel -OutputDirTextBox $outputDirTextBox -OutputDirBrowseButton $outputDirBrowseButton

    if ($mode -eq 'Single Employee') {
        $nikLookupTimer.Stop()
        $nikLookupTimer.Start()
    }
})

$openFolderButton.Add_Click({
    $mode = [string]$modeComboBox.SelectedItem
    $pathToOpen = if ($mode -eq 'Per Employee') { $outputDirTextBox.Text } elseif ($mode -eq 'Both' -and -not [string]::IsNullOrWhiteSpace($outputDirTextBox.Text)) { $outputDirTextBox.Text } else { Split-Path -Parent $outputFileTextBox.Text }

    if ([string]::IsNullOrWhiteSpace($pathToOpen) -or -not (Test-Path -LiteralPath $pathToOpen)) {
        [System.Windows.Forms.MessageBox]::Show('Folder output belum ada.', 'Info', 'OK', 'Information') | Out-Null
        return
    }

    Start-Process explorer.exe $pathToOpen
})

$infoButton.Add_Click({
    Show-AppInfoWindow
})

$previewButton.Add_Click({
    $sourcePath = $sourceTextBox.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($sourcePath) -or -not (Test-Path -LiteralPath $sourcePath)) {
        [System.Windows.Forms.MessageBox]::Show('Pilih file source timesheet yang valid.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    $request = [ordered]@{
        Mode = 'Preview'
        ScriptPath = $previewScriptPath
        Arguments = [ordered]@{
            SourcePath = $sourcePath
        }
        OutputPath = ''
        OutputDirectory = ''
        ActivityText = 'Status: Previewing employee list...'
    }

    Set-UiBusyState -IsBusy $true -ConvertButton $convertButton -PreviewButton $previewButton -OpenFolderButton $openFolderButton -ProgressHost $progressHost -ProgressIndicator $progressIndicator -ProgressTimer $progressTimer -StatusLabel $statusLabel -BusyText $request.ActivityText
    Add-LogLine -LogTextBox $logTextBox -Message 'Mulai preview employee list'

    try {
        $result = Invoke-ConversionRequest -Request $request -Form $form -StatusLabel $statusLabel -LogTextBox $logTextBox

        if (-not $result) {
            Add-LogLine -LogTextBox $logTextBox -Message 'ERROR: Tidak ada hasil preview.'
            return
        }

        if ($result.ExitCode -ne 0) {
            [System.Windows.Forms.MessageBox]::Show('Preview gagal. Cek log untuk detail error.', 'Preview gagal', 'OK', 'Error') | Out-Null
            return
        }

        $summary = Parse-JsonSummary -Text $result.StdOut
        if ($null -eq $summary -or -not ($summary.PSObject.Properties.Name -contains 'Employees')) {
            Add-LogLine -LogTextBox $logTextBox -Message 'ERROR: Hasil preview tidak valid.'
            [System.Windows.Forms.MessageBox]::Show('Hasil preview tidak valid.', 'Preview gagal', 'OK', 'Error') | Out-Null
            return
        }

        $employees = @($summary.Employees)
        Add-LogLine -LogTextBox $logTextBox -Message ('Preview selesai. Employee count: ' + $employees.Count)
        Show-EmployeePreviewWindow -Employees $employees
    }
    catch {
        Add-LogLine -LogTextBox $logTextBox -Message ('ERROR: ' + $_.Exception.Message)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Preview gagal', 'OK', 'Error') | Out-Null
    }
    finally {
        Set-UiBusyState -IsBusy $false -ConvertButton $convertButton -PreviewButton $previewButton -OpenFolderButton $openFolderButton -ProgressHost $progressHost -ProgressIndicator $progressIndicator -ProgressTimer $progressTimer -StatusLabel $statusLabel
    }
})

$convertButton.Add_Click({
    $mode = [string]$modeComboBox.SelectedItem
    $sourcePath = $sourceTextBox.Text.Trim()
    $templatePath = $templateTextBox.Text.Trim()
    $outputPath = $outputFileTextBox.Text.Trim()
    $outputDirectory = $outputDirTextBox.Text.Trim()
    $targetNik = $nikTextBox.Text.Trim()
    $targetName = $nameTextBox.Text.Trim()
    $skipEmptyDates = $skipEmptyDatesCheckBox.Checked

    if ([string]::IsNullOrWhiteSpace($sourcePath) -or -not (Test-Path -LiteralPath $sourcePath)) {
        [System.Windows.Forms.MessageBox]::Show('Pilih file source timesheet yang valid.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    if ([string]::IsNullOrWhiteSpace($templatePath) -or -not (Test-Path -LiteralPath $templatePath)) {
        [System.Windows.Forms.MessageBox]::Show('Pilih file template upload yang valid.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    if ($mode -eq 'Single Employee' -and [string]::IsNullOrWhiteSpace($targetNik)) {
        [System.Windows.Forms.MessageBox]::Show('Isi Target NIK untuk mode Single Employee.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    if ($mode -in @('Single Employee', 'Combined', 'Both') -and [string]::IsNullOrWhiteSpace($outputPath)) {
        [System.Windows.Forms.MessageBox]::Show('Isi Output File.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    if ($mode -in @('Per Employee', 'Both') -and [string]::IsNullOrWhiteSpace($outputDirectory)) {
        [System.Windows.Forms.MessageBox]::Show('Isi Output Folder.', 'Validasi', 'OK', 'Warning') | Out-Null
        return
    }

    if ($mode -eq 'Single Employee') {
        Update-TargetNameFromNik `
            -SourcePath $sourcePath `
            -Mode $mode `
            -NikTextBox $nikTextBox `
            -NameTextBox $nameTextBox `
            -Form $form `
            -StatusLabel $statusLabel `
            -LogTextBox $logTextBox `
            -Quiet
        $targetName = $nameTextBox.Text.Trim()
    }

    $request = [ordered]@{
        Mode = $mode
        ScriptPath = ''
        Arguments = [ordered]@{}
        OutputPath = $outputPath
        OutputDirectory = $outputDirectory
        ActivityText = 'Status: Running...'
    }

    switch ($mode) {
        'Single Employee' {
            $request.ScriptPath = $singleScriptPath
            $request.Arguments = [ordered]@{
                SourcePath = $sourcePath
                TemplatePath = $templatePath
                OutputPath = $outputPath
                TargetNik = $targetNik
                TargetName = $targetName
                SkipEmptyDates = $skipEmptyDates
            }
        }
        'Combined' {
            $request.ScriptPath = $batchScriptPath
            $request.Arguments = [ordered]@{
                SourcePath = $sourcePath
                TemplatePath = $templatePath
                Mode = 'Combined'
                OutputPath = $outputPath
                SkipEmptyDates = $skipEmptyDates
            }
        }
        'Per Employee' {
            $request.ScriptPath = $batchScriptPath
            $request.Arguments = [ordered]@{
                SourcePath = $sourcePath
                TemplatePath = $templatePath
                Mode = 'PerEmployee'
                OutputDirectory = $outputDirectory
                SkipEmptyDates = $skipEmptyDates
            }
        }
        'Both' {
            $request.ScriptPath = $batchScriptPath
            $request.Arguments = [ordered]@{
                SourcePath = $sourcePath
                TemplatePath = $templatePath
                Mode = 'Both'
                OutputPath = $outputPath
                OutputDirectory = $outputDirectory
                SkipEmptyDates = $skipEmptyDates
            }
        }
    }

    Save-Config -Config @{
        SourcePath = $sourcePath
        TemplatePath = $templatePath
        Mode = $mode
        OutputPath = $outputPath
        OutputDirectory = $outputDirectory
        TargetNik = $targetNik
        TargetName = $targetName
        SkipEmptyDates = $skipEmptyDates
    }

    $script:LastOutputPath = $outputPath
    $script:LastOutputDirectory = $outputDirectory

    Set-UiBusyState -IsBusy $true -ConvertButton $convertButton -PreviewButton $previewButton -OpenFolderButton $openFolderButton -ProgressHost $progressHost -ProgressIndicator $progressIndicator -ProgressTimer $progressTimer -StatusLabel $statusLabel -BusyText ('Status: Running mode ' + $mode + '...')
    Add-LogLine -LogTextBox $logTextBox -Message ("Mulai convert mode: $mode")

    try {
        $result = Invoke-ConversionRequest -Request $request -Form $form -StatusLabel $statusLabel -LogTextBox $logTextBox

        if (-not $result) {
            Add-LogLine -LogTextBox $logTextBox -Message 'ERROR: Tidak ada hasil dari proses convert.'
            return
        }

        if ($result.ExitCode -ne 0) {
            [System.Windows.Forms.MessageBox]::Show('Convert gagal. Cek log untuk detail error.', 'Convert gagal', 'OK', 'Error') | Out-Null
            return
        }

        $summary = Parse-JsonSummary -Text $result.StdOut
        if ($summary) {
            if ($summary.PSObject.Properties.Name -contains 'OutputPath' -and -not [string]::IsNullOrWhiteSpace([string]$summary.OutputPath)) {
                $script:LastOutputPath = [string]$summary.OutputPath
            }
            if ($summary.PSObject.Properties.Name -contains 'CombinedOutput' -and -not [string]::IsNullOrWhiteSpace([string]$summary.CombinedOutput)) {
                $script:LastOutputPath = [string]$summary.CombinedOutput
            }
            if ($summary.PSObject.Properties.Name -contains 'PerEmployeeDirectory' -and -not [string]::IsNullOrWhiteSpace([string]$summary.PerEmployeeDirectory)) {
                $script:LastOutputDirectory = [string]$summary.PerEmployeeDirectory
            }
        }

        Add-LogLine -LogTextBox $logTextBox -Message 'Selesai.'
        [System.Windows.Forms.MessageBox]::Show('Convert selesai.', 'Berhasil', 'OK', 'Information') | Out-Null
    }
    catch {
        Add-LogLine -LogTextBox $logTextBox -Message ('ERROR: ' + $_.Exception.Message)
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Convert gagal', 'OK', 'Error') | Out-Null
    }
    finally {
        Set-UiBusyState -IsBusy $false -ConvertButton $convertButton -PreviewButton $previewButton -OpenFolderButton $openFolderButton -ProgressHost $progressHost -ProgressIndicator $progressIndicator -ProgressTimer $progressTimer -StatusLabel $statusLabel
    }
})

Update-ModeUi -Mode ([string]$modeComboBox.SelectedItem) `
    -NikLabel $nikLabel -NikTextBox $nikTextBox `
    -NameLabel $nameLabel -NameTextBox $nameTextBox `
    -OutputFileLabel $outputFileLabel -OutputFileTextBox $outputFileTextBox -OutputFileBrowseButton $outputFileBrowseButton `
    -OutputDirLabel $outputDirLabel -OutputDirTextBox $outputDirTextBox -OutputDirBrowseButton $outputDirBrowseButton

if ([string]$modeComboBox.SelectedItem -eq 'Single Employee') {
    $nikLookupTimer.Start()
}

[void]$form.ShowDialog()
