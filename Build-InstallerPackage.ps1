[CmdletBinding()]
param(
    [string]$AppDirectory = '',
    [string]$OutputPath = '',
    [string]$SourcePath = '',
    [string]$UninstallerSourcePath = '',
    [string]$IconPath = '',
    [switch]$SkipAppBuild
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($repoRoot)) {
    $repoRoot = (Get-Location).Path
}

if ([string]::IsNullOrWhiteSpace($IconPath)) {
    $defaultIconPath = Join-Path $repoRoot 'assets\TimesheetAttendanceTool.ico'
    if (Test-Path -LiteralPath $defaultIconPath) {
        $IconPath = $defaultIconPath
    }
}

if ([string]::IsNullOrWhiteSpace($AppDirectory)) {
    $AppDirectory = Join-Path $repoRoot 'dist\TimesheetAttendanceTool'
}
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $repoRoot 'release\TimesheetAttendanceTool-Setup-v1.0.2.exe'
}
if ([string]::IsNullOrWhiteSpace($SourcePath)) {
    $SourcePath = Join-Path $repoRoot 'InstallerPackageStub.cs'
}
if ([string]::IsNullOrWhiteSpace($UninstallerSourcePath)) {
    $UninstallerSourcePath = Join-Path $repoRoot 'UninstallerStub.cs'
}

$cscPath = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $cscPath)) {
    $cscPath = 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
}

if (-not (Test-Path -LiteralPath $cscPath)) {
    throw 'C# compiler not found.'
}

foreach ($path in @($SourcePath, $UninstallerSourcePath)) {
    if (-not (Test-Path -LiteralPath $path)) {
        throw "Source not found: $path"
    }
}

# Pastikan aset logo tersedia di folder aplikasi yang akan dipaketkan.
$assetDir = Join-Path $repoRoot 'assets'
foreach ($assetName in @('TimesheetAttendanceTool.ico', 'TimesheetAttendanceTool-logo.png')) {
    $assetSource = Join-Path $assetDir $assetName
    $assetTarget = Join-Path $AppDirectory $assetName
    if ((Test-Path -LiteralPath $assetSource) -and -not (Test-Path -LiteralPath $assetTarget)) {
        Copy-Item -LiteralPath $assetSource -Destination $assetTarget -Force
    }
}

$appExePath = Join-Path $AppDirectory 'TimesheetAttendanceTool.exe'
$toolScriptPath = Join-Path $AppDirectory 'TimesheetAttendanceTool.ps1'

if (-not $SkipAppBuild) {
    $ps2exe = Get-Module -ListAvailable -Name ps2exe | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $ps2exe) {
        throw 'Module ps2exe not found. Install it with: Install-Module ps2exe -Scope CurrentUser'
    }

    Import-Module $ps2exe.Path -Force

    Write-Host "Building application exe from $toolScriptPath"

    $ps2exeArgs = @{
        inputFile        = $toolScriptPath
        outputFile       = $appExePath
        noConsole        = $true
        sta              = $true
        title            = 'Timesheet Attendance Tool'
        description      = 'Timesheet Re Formatter to Spissy Template'
        company          = 'PT. Sankyu Indonesia'
        product          = 'Timesheet Re Formatter to Spissy Template'
        version          = '1.0.2.0'
        requireAdmin     = $false
        supportOS        = $true
    }

    if (-not [string]::IsNullOrWhiteSpace($IconPath) -and (Test-Path -LiteralPath $IconPath)) {
        $ps2exeArgs['iconFile'] = $IconPath
    }

    Invoke-ps2exe @ps2exeArgs
}

$contextPath = Join-Path $AppDirectory 'TimesheetAttendanceTool.context.json'
if (-not (Test-Path -LiteralPath $contextPath)) {
    @{
        SourcePath      = ''
        TemplatePath    = ''
        Mode            = 'Single Employee'
        OutputPath      = ''
        OutputDirectory = ''
        TargetNik       = ''
        TargetName      = ''
        SkipEmptyDates  = $false
    } | ConvertTo-Json | Set-Content -LiteralPath $contextPath -Encoding UTF8
}

$requiredFiles = @(
    'TimesheetAttendanceTool.exe',
    'TimesheetAttendanceTool.ps1',
    'TimesheetAttendanceTool.context.json',
    'TimesheetAttendanceTool-Guide.md',
    'TimesheetAttendanceTool.ico',
    'TimesheetAttendanceTool-logo.png',
    'scripts\convert-timesheet-upload.ps1',
    'scripts\convert-timesheet-upload-batch.ps1',
    'scripts\list-timesheet-employees.ps1'
)

foreach ($relativePath in $requiredFiles) {
    $fullPath = Join-Path $AppDirectory $relativePath
    if (-not (Test-Path -LiteralPath $fullPath)) {
        throw "Required installer file not found: $fullPath"
    }
}

$releaseDir = Split-Path -Parent $OutputPath
New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null
$buildDir = Join-Path $releaseDir '_build'
New-Item -ItemType Directory -Path $buildDir -Force | Out-Null
$tempIconPath = Join-Path $buildDir 'TimesheetAttendanceTool-installer.ico'
$tempUninstallerPath = Join-Path $buildDir 'TimesheetAttendanceToolUninstall.exe'
$tempUninstallerRspPath = Join-Path $buildDir 'uninstaller-build.rsp'
$tempInstallerRspPath = Join-Path $buildDir 'installer-build.rsp'
$tempOutputPath = Join-Path $buildDir 'TimesheetAttendanceTool-Setup.exe'

if (Test-Path -LiteralPath $tempOutputPath) {
    Remove-Item -LiteralPath $tempOutputPath -Force
}

if ([string]::IsNullOrWhiteSpace($IconPath)) {
    Add-Type -AssemblyName System.Drawing
    if (Test-Path -LiteralPath $appExePath) {
        $icon = [System.Drawing.Icon]::ExtractAssociatedIcon($appExePath)
        if ($null -ne $icon) {
            $stream = [System.IO.File]::Create($tempIconPath)
            try {
                $icon.Save($stream)
            }
            finally {
                $stream.Dispose()
                $icon.Dispose()
            }
        }
    }
}
else {
    Copy-Item -LiteralPath $IconPath -Destination $tempIconPath -Force
}

$wpfAssemblyDir = Join-Path (Split-Path -Parent $cscPath) 'WPF'
if (-not (Test-Path -LiteralPath (Join-Path $wpfAssemblyDir 'PresentationFramework.dll'))) {
    throw "WPF assemblies not found in $wpfAssemblyDir"
}

$wpfReferences = @(
    '/reference:System.dll',
    '/reference:System.Core.dll',
    '/reference:System.Xaml.dll',
    '/reference:System.Windows.Forms.dll',
    '/reference:System.Drawing.dll',
    ('/reference:"{0}"' -f (Join-Path $wpfAssemblyDir 'PresentationFramework.dll')),
    ('/reference:"{0}"' -f (Join-Path $wpfAssemblyDir 'PresentationCore.dll')),
    ('/reference:"{0}"' -f (Join-Path $wpfAssemblyDir 'WindowsBase.dll'))
)

$uninstallerArgs = New-Object 'System.Collections.Generic.List[string]'
[void]$uninstallerArgs.Add('/nologo')
[void]$uninstallerArgs.Add('/target:winexe')
[void]$uninstallerArgs.Add('/platform:anycpu')
[void]$uninstallerArgs.Add('/optimize+')
[void]$uninstallerArgs.Add(('/out:"{0}"' -f $tempUninstallerPath))
foreach ($reference in $wpfReferences) {
    [void]$uninstallerArgs.Add($reference)
}

if (Test-Path -LiteralPath $tempIconPath) {
    [void]$uninstallerArgs.Add(('/win32icon:"{0}"' -f $tempIconPath))
}

[void]$uninstallerArgs.Add(('"{0}"' -f $UninstallerSourcePath))
[System.IO.File]::WriteAllLines($tempUninstallerRspPath, @($uninstallerArgs), [System.Text.Encoding]::ASCII)
$uninstallerProcess = Start-Process -FilePath $cscPath -ArgumentList ('@"' + $tempUninstallerRspPath + '"') -NoNewWindow -Wait -PassThru
if ($uninstallerProcess.ExitCode -ne 0) {
    throw "Uninstaller compiler exited with code $($uninstallerProcess.ExitCode)"
}

$resourceArgs = New-Object 'System.Collections.Generic.List[string]'
[void]$resourceArgs.Add(('/resource:"{0}",PayloadToolExe' -f $appExePath))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadToolScript' -f $toolScriptPath))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadContext' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool.context.json')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadGuide' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool-Guide.md')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadAppIcon' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool.ico')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadAppLogo' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool-logo.png')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadSingleConvertScript' -f (Join-Path $AppDirectory 'scripts\convert-timesheet-upload.ps1')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadBatchConvertScript' -f (Join-Path $AppDirectory 'scripts\convert-timesheet-upload-batch.ps1')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadPreviewScript' -f (Join-Path $AppDirectory 'scripts\list-timesheet-employees.ps1')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadUninstallerExe' -f $tempUninstallerPath))

$compilerArgs = New-Object 'System.Collections.Generic.List[string]'
[void]$compilerArgs.Add('/nologo')
[void]$compilerArgs.Add('/target:winexe')
[void]$compilerArgs.Add('/platform:anycpu')
[void]$compilerArgs.Add('/optimize+')
[void]$compilerArgs.Add(('/out:"{0}"' -f $tempOutputPath))
foreach ($reference in $wpfReferences) {
    [void]$compilerArgs.Add($reference)
}

if (Test-Path -LiteralPath $tempIconPath) {
    [void]$compilerArgs.Add(('/win32icon:"{0}"' -f $tempIconPath))
}

foreach ($arg in $resourceArgs) {
    [void]$compilerArgs.Add($arg)
}
[void]$compilerArgs.Add(('"{0}"' -f $SourcePath))

[System.IO.File]::WriteAllLines($tempInstallerRspPath, @($compilerArgs), [System.Text.Encoding]::ASCII)
$process = Start-Process -FilePath $cscPath -ArgumentList ('@"' + $tempInstallerRspPath + '"') -NoNewWindow -Wait -PassThru
if ($process.ExitCode -ne 0) {
    throw "Compiler exited with code $($process.ExitCode)"
}

if (-not (Test-Path -LiteralPath $tempOutputPath)) {
    throw "Installer package was not created: $OutputPath"
}

Copy-Item -LiteralPath $tempOutputPath -Destination $OutputPath -Force

Get-Item -LiteralPath $OutputPath | Select-Object FullName, Length, LastWriteTime
