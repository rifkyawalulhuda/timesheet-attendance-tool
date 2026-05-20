[CmdletBinding()]
param(
    [string]$AppDirectory = 'C:\Users\RifkyAwalulHuda\Documents\Playground\dist\TimesheetAttendanceTool',
    [string]$OutputPath = 'C:\Users\RifkyAwalulHuda\Documents\Playground\release\TimesheetAttendanceTool-InstallerPackage.exe',
    [string]$SourcePath = 'C:\Users\RifkyAwalulHuda\Documents\Playground\InstallerPackageStub.cs',
    [string]$UninstallerSourcePath = 'C:\Users\RifkyAwalulHuda\Documents\Playground\UninstallerStub.cs'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$cscPath = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $cscPath)) {
    $cscPath = 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
}

if (-not (Test-Path -LiteralPath $cscPath)) {
    throw 'C# compiler not found.'
}

if (-not (Test-Path -LiteralPath $SourcePath)) {
    throw "Installer package source not found: $SourcePath"
}

if (-not (Test-Path -LiteralPath $UninstallerSourcePath)) {
    throw "Uninstaller source not found: $UninstallerSourcePath"
}

$requiredFiles = @(
    'TimesheetAttendanceTool.exe',
    'TimesheetAttendanceTool.ps1',
    'TimesheetAttendanceTool.context.json',
    'TimesheetAttendanceTool-Guide.md',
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
$tempOutputPath = Join-Path $buildDir 'TimesheetAttendanceTool-InstallerPackage.exe'

if (Test-Path -LiteralPath $tempOutputPath) {
    Remove-Item -LiteralPath $tempOutputPath -Force
}

Add-Type -AssemblyName System.Drawing
$appExePath = Join-Path $AppDirectory 'TimesheetAttendanceTool.exe'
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

$uninstallerArgs = New-Object 'System.Collections.Generic.List[string]'
[void]$uninstallerArgs.Add('/nologo')
[void]$uninstallerArgs.Add('/target:winexe')
[void]$uninstallerArgs.Add('/platform:anycpu')
[void]$uninstallerArgs.Add('/optimize+')
[void]$uninstallerArgs.Add(('/out:"{0}"' -f $tempUninstallerPath))
[void]$uninstallerArgs.Add('/reference:System.dll')
[void]$uninstallerArgs.Add('/reference:System.Core.dll')
[void]$uninstallerArgs.Add('/reference:System.Windows.Forms.dll')

if (Test-Path -LiteralPath $tempIconPath) {
    [void]$uninstallerArgs.Add(('/win32icon:"{0}"' -f $tempIconPath))
}

$uninstallerArgs.Add(('"{0}"' -f $UninstallerSourcePath))
[System.IO.File]::WriteAllLines($tempUninstallerRspPath, @($uninstallerArgs), [System.Text.Encoding]::ASCII)
$uninstallerProcess = Start-Process -FilePath $cscPath -ArgumentList ('@"' + $tempUninstallerRspPath + '"') -NoNewWindow -Wait -PassThru
if ($uninstallerProcess.ExitCode -ne 0) {
    throw "Uninstaller compiler exited with code $($uninstallerProcess.ExitCode)"
}

$resourceArgs = New-Object 'System.Collections.Generic.List[string]'
[void]$resourceArgs.Add(('/resource:"{0}",PayloadToolExe' -f $appExePath))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadToolScript' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool.ps1')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadContext' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool.context.json')))
[void]$resourceArgs.Add(('/resource:"{0}",PayloadGuide' -f (Join-Path $AppDirectory 'TimesheetAttendanceTool-Guide.md')))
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
[void]$compilerArgs.Add('/reference:System.dll')
[void]$compilerArgs.Add('/reference:System.Core.dll')
[void]$compilerArgs.Add('/reference:System.Windows.Forms.dll')
[void]$compilerArgs.Add('/reference:System.Drawing.dll')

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
