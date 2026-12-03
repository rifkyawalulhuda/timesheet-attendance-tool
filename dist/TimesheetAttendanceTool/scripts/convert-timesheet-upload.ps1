[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,

    [Parameter(Mandatory = $true)]
    [string]$TemplatePath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [string]$TargetNik,

    [string]$TargetName = '',

    [switch]$SkipEmptyDates,

    [string]$StopFile = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Release-ComObject {
    param([object]$ComObject)

    if ($null -ne $ComObject) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
    }
}

function New-ExcelApplication {
    # Excel COM memakai instance yang sudah jalan bila ada. Kalau user sudah membuka
    # Excel dan kita memakai instance itu, memanggil Quit() akan menutup Excel user.
    # Jadi kalau instance lama terdeteksi, buat proses Excel baru dan pakai itu.
    param([int]$Attempt = 0)

    $before = @(Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $after = @(Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $isNewProcess = @($after | Where-Object { $before -notcontains $_ }).Count -gt 0

    if ($isNewProcess -or $Attempt -ge 2) {
        return $excel
    }

    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    Start-Sleep -Milliseconds 400
    return (New-ExcelApplication -Attempt ($Attempt + 1))
}

function Convert-ExcelTimeToDateTime {
    param(
        [datetime]$BaseDate,
        $ExcelValue
    )

    if ($null -eq $ExcelValue -or [string]::IsNullOrWhiteSpace([string]$ExcelValue)) {
        return $BaseDate.Date
    }

    return $BaseDate.Date.AddDays([double]$ExcelValue)
}

function Get-PeriodDate {
    param([string]$PeriodText)

    return [datetime]::ParseExact(
        $PeriodText,
        'MMMM-yy',
        [System.Globalization.CultureInfo]::InvariantCulture
    )
}

function Get-HiddenSheetNames {
    param($Workbook)

    $hidden = New-Object System.Collections.Generic.List[string]

    foreach ($worksheet in @($Workbook.Worksheets)) {
        try {
            if ([int]$worksheet.Visible -ne -1) {
                $hidden.Add([string]$worksheet.Name)
            }
        }
        finally {
            Release-ComObject $worksheet
        }
    }

    return $hidden
}

function Report-HiddenSheets {
    param($Workbook)

    $hidden = @(Get-HiddenSheetNames -Workbook $Workbook)
    if ($hidden.Count -eq 0) {
        return
    }

    $shown = $hidden
    if ($shown.Count -gt 4) {
        $shown = @($hidden[0..3]) + ('+{0} lainnya' -f ($hidden.Count - 4))
    }

    Write-Output ("STATUS: {0} sheet tersembunyi dilewati - {1}" -f $hidden.Count, ($shown -join ', '))
}

if (-not (Test-Path -LiteralPath $SourcePath)) {
    throw "Source file not found: $SourcePath"
}

if (-not (Test-Path -LiteralPath $TemplatePath)) {
    throw "Template file not found: $TemplatePath"
}

$outputDir = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outputDir)) {
    New-Item -ItemType Directory -Path $outputDir | Out-Null
}

Copy-Item -LiteralPath $TemplatePath -Destination $OutputPath -Force
Write-Output 'STATUS: Menyiapkan file output dari template'
Write-Output 'PROGRESS: 20/100'

$excel = $null
$sourceWorkbook = $null
$outputWorkbook = $null
$targetWorksheet = $null
$attendanceWorksheet = $null
$attendanceRange = $null
$completed = $false

try {
    if (-not [string]::IsNullOrWhiteSpace($StopFile) -and (Test-Path -LiteralPath $StopFile)) {
        Write-Output 'STATUS: Dibatalkan sebelum workbook dibuka'
        return
    }

    Write-Output 'STATUS: Membuka workbook source dan template'
    $excel = New-ExcelApplication

    $sourceWorkbook = $excel.Workbooks.Open($SourcePath, 0, $true)
    $outputWorkbook = $excel.Workbooks.Open($OutputPath)
    Report-HiddenSheets -Workbook $sourceWorkbook
    Write-Output 'PROGRESS: 40/100'

    $targetBlock = $null
    Write-Output 'STATUS: Mencari blok karyawan target'

    foreach ($worksheet in @($sourceWorkbook.Worksheets)) {
        # Sheet tersembunyi (Hidden / VeryHidden) tidak ikut diproses.
        if ([int]$worksheet.Visible -ne -1) {
            continue
        }

        $usedRows = $worksheet.UsedRange.Rows.Count

        for ($row = 1; $row -le $usedRows; $row++) {
            $marker = [string]$worksheet.Cells.Item($row, 2).Text
            if ($marker -ne 'NAME') {
                continue
            }

            $name = ([string]$worksheet.Cells.Item($row, 3).Text).Trim()
            $nik = ([string]$worksheet.Cells.Item($row, 8).Text).Trim()
            $period = ([string]$worksheet.Cells.Item($row, 15).Text).Trim()

            if ($nik -ne $TargetNik) {
                continue
            }

            if (-not [string]::IsNullOrWhiteSpace($TargetName) -and $name -ne $TargetName) {
                continue
            }

            $targetBlock = [pscustomobject]@{
                Worksheet = $worksheet
                HeaderRow = $row
                Name = $name
                Nik = $nik
                Period = $period
            }
            break
        }

        if ($null -ne $targetBlock) {
            break
        }
    }

    if ($null -eq $targetBlock) {
        throw ("Karyawan dengan NIK {0} tidak ditemukan di sheet yang terlihat. Bila sheet karyawan tersebut di-hide, tampilkan dulu lewat Unhide di Excel." -f $TargetNik)
    }

    Write-Output ("STATUS: Karyawan ditemukan - {0} ({1})" -f $targetBlock.Name, $targetBlock.Nik)
    $periodDate = Get-PeriodDate -PeriodText $targetBlock.Period
    $daysInMonth = [datetime]::DaysInMonth($periodDate.Year, $periodDate.Month)
    $targetWorksheet = $targetBlock.Worksheet

    $rows = New-Object System.Collections.Generic.List[object]
    Write-Output ("STATUS: Menyusun {0} hari attendance untuk {1}" -f $daysInMonth, $targetBlock.Period)

    for ($offset = 0; $offset -lt $daysInMonth; $offset++) {
        $sourceRow = $targetBlock.HeaderRow + 4 + $offset
        $dayCellValue = $targetWorksheet.Cells.Item($sourceRow, 2).Value2
        $dayNumber = if ($dayCellValue) { [int]$dayCellValue } else { $offset + 1 }
        $baseDate = Get-Date -Year $periodDate.Year -Month $periodDate.Month -Day $dayNumber -Hour 0 -Minute 0 -Second 0

        $inValue = $targetWorksheet.Cells.Item($sourceRow, 3).Value2
        $outValue = $targetWorksheet.Cells.Item($sourceRow, 5).Value2

        if ($SkipEmptyDates -and $null -eq $inValue -and $null -eq $outValue) {
            continue
        }

        $rows.Add([pscustomobject]@{
            DateTime = Convert-ExcelTimeToDateTime -BaseDate $baseDate -ExcelValue $inValue
            Nik = $targetBlock.Nik
        })
        $rows.Add([pscustomobject]@{
            DateTime = Convert-ExcelTimeToDateTime -BaseDate $baseDate -ExcelValue $outValue
            Nik = $targetBlock.Nik
        })
    }

    $attendanceWorksheet = $outputWorkbook.Worksheets.Item('AttendanceUpload')
    if ($SkipEmptyDates) {
        Write-Output 'STATUS: Opsi lewati tanggal kosong aktif'
    }
    Write-Output 'PROGRESS: 70/100'
    Write-Output ("STATUS: Menulis {0} row ke sheet AttendanceUpload" -f $rows.Count)
    $existingLastRow = [Math]::Max(2, $attendanceWorksheet.UsedRange.Rows.Count)
    $neededLastRow = $rows.Count + 1
    $clearLastRow = [Math]::Max($existingLastRow, $neededLastRow)
    $attendanceRange = $attendanceWorksheet.Range("A2:B$clearLastRow")
    $attendanceRange.ClearContents()

    for ($index = 0; $index -lt $rows.Count; $index++) {
        $targetRow = $index + 2
        $dateCell = $attendanceWorksheet.Cells.Item($targetRow, 1)
        $nikCell = $attendanceWorksheet.Cells.Item($targetRow, 2)

        $dateCell.NumberFormat = '@'
        $dateCell.Value = $rows[$index].DateTime.ToString('dd/MM/yyyy HH:mm')
        $nikCell.NumberFormat = '@'
        $nikCell.Value = [string]$rows[$index].Nik

        Release-ComObject $dateCell
        Release-ComObject $nikCell
    }

    Write-Output 'STATUS: Menyimpan workbook output'
    Write-Output 'PROGRESS: 90/100'
    $outputWorkbook.Save()
    $completed = $true
    Write-Output 'PROGRESS: 100/100'
    Write-Output 'STATUS: Convert selesai'

    [pscustomobject]@{
        OutputPath = $OutputPath
        Employee = $targetBlock.Name
        Nik = $targetBlock.Nik
        Period = $targetBlock.Period
        DataRows = $rows.Count
    } | ConvertTo-Json -Compress
}
finally {
    if ($attendanceRange) { Release-ComObject $attendanceRange }
    if ($attendanceWorksheet) { Release-ComObject $attendanceWorksheet }
    if ($targetWorksheet) { Release-ComObject $targetWorksheet }
    if ($outputWorkbook) {
        $outputWorkbook.Close($false) | Out-Null
        Release-ComObject $outputWorkbook
    }
    if ($sourceWorkbook) {
        $sourceWorkbook.Close($false) | Out-Null
        Release-ComObject $sourceWorkbook
    }
    if ($excel) {
        $excel.Quit()
        Release-ComObject $excel
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    if (-not $completed) {
        try {
            if (Test-Path -LiteralPath $OutputPath) {
                Remove-Item -LiteralPath $OutputPath -Force
            }
        }
        catch {
        }
    }
}
