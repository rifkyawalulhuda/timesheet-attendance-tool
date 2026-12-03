[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,

    [Parameter(Mandatory = $true)]
    [string]$TemplatePath,

    [ValidateSet('Combined', 'PerEmployee', 'Both')]
    [string]$Mode = 'Combined',

    [string]$OutputPath = '',

    [string]$OutputDirectory = '',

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
    param($PeriodValue)

    if ($PeriodValue -is [datetime]) {
        return [datetime]$PeriodValue
    }

    if ($PeriodValue -is [double] -or $PeriodValue -is [int] -or $PeriodValue -is [decimal]) {
        return [datetime]::FromOADate([double]$PeriodValue)
    }

    return [datetime]::ParseExact(
        [string]$PeriodValue,
        'MMMM-yy',
        [System.Globalization.CultureInfo]::InvariantCulture
    )
}

function Get-SafeFileNamePart {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return 'unknown'
    }

    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $safe = $Text.Trim()
    foreach ($char in $invalid) {
        $safe = $safe.Replace([string]$char, '_')
    }

    $safe = [regex]::Replace($safe, '\s+', ' ')
    $safe = $safe.Replace(' ', '_')
    return $safe.Trim('_')
}

function Get-WorksheetCellValue {
    param(
        $SheetData,
        [int]$Row,
        [int]$Column
    )

    if ($Row -lt 1 -or $Column -lt 1 -or $Row -gt $SheetData.RowCount -or $Column -gt $SheetData.ColumnCount) {
        return $null
    }

    if (-not ($SheetData.Values -is [System.Array])) {
        return $SheetData.Values
    }

    $array = [System.Array]$SheetData.Values

    if ($array.Rank -eq 1) {
        $index = if ($SheetData.RowCount -eq 1) {
            ($Column - 1) + $array.GetLowerBound(0)
        }
        else {
            ($Row - 1) + $array.GetLowerBound(0)
        }

        return $array.GetValue($index)
    }

    $rowIndex = ($Row - 1) + $array.GetLowerBound(0)
    $columnIndex = ($Column - 1) + $array.GetLowerBound(1)
    return $array.GetValue($rowIndex, $columnIndex)
}

function Get-WorksheetDataMap {
    param($Workbook)

    $sheetMap = @{}

    foreach ($worksheet in @($Workbook.Worksheets)) {
        # Sheet tersembunyi (Hidden / VeryHidden) tidak ikut diproses.
        if ([int]$worksheet.Visible -ne -1) {
            Release-ComObject $worksheet
            continue
        }

        $usedRange = $worksheet.UsedRange

        try {
            $sheetMap[$worksheet.Name] = [pscustomobject]@{
                Name = $worksheet.Name
                RowCount = [int]$usedRange.Rows.Count
                ColumnCount = [int]$usedRange.Columns.Count
                Values = $usedRange.Value2
            }
        }
        finally {
            Release-ComObject $usedRange
            Release-ComObject $worksheet
        }
    }

    return $sheetMap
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

function Get-TimesheetBlocks {
    param($SheetMap)

    $blocks = New-Object System.Collections.Generic.List[object]

    foreach ($entry in $SheetMap.GetEnumerator()) {
        $sheetData = $entry.Value

        for ($row = 1; $row -le $sheetData.RowCount; $row++) {
            $marker = [string](Get-WorksheetCellValue -SheetData $sheetData -Row $row -Column 2)
            if ($marker -ne 'NAME') {
                continue
            }

            $name = ([string](Get-WorksheetCellValue -SheetData $sheetData -Row $row -Column 3)).Trim()
            $nik = ([string](Get-WorksheetCellValue -SheetData $sheetData -Row $row -Column 8)).Trim()
            $periodValue = Get-WorksheetCellValue -SheetData $sheetData -Row $row -Column 15

            if ([string]::IsNullOrWhiteSpace($nik) -or $null -eq $periodValue -or [string]::IsNullOrWhiteSpace([string]$periodValue)) {
                continue
            }

            try {
                $periodDate = Get-PeriodDate -PeriodValue $periodValue
            }
            catch {
                continue
            }

            $blocks.Add([pscustomobject]@{
                WorksheetName = $sheetData.Name
                HeaderRow = $row
                Name = $name
                Nik = $nik
                Period = $periodDate.ToString('MMMM-yy', [System.Globalization.CultureInfo]::InvariantCulture)
            })
        }
    }

    return $blocks
}

function Get-AttendanceRowsForBlock {
    param(
        $SheetMap,
        $Block,
        [bool]$SkipEmptyDates = $false
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $sheetData = $SheetMap[$Block.WorksheetName]
    $periodDate = Get-PeriodDate -PeriodValue $Block.Period
    $daysInMonth = [datetime]::DaysInMonth($periodDate.Year, $periodDate.Month)

    for ($offset = 0; $offset -lt $daysInMonth; $offset++) {
        $sourceRow = $Block.HeaderRow + 4 + $offset
        $dayCellValue = Get-WorksheetCellValue -SheetData $sheetData -Row $sourceRow -Column 2
        $dayNumber = if ($dayCellValue) { [int]$dayCellValue } else { $offset + 1 }
        $baseDate = Get-Date -Year $periodDate.Year -Month $periodDate.Month -Day $dayNumber -Hour 0 -Minute 0 -Second 0

        $inValue = Get-WorksheetCellValue -SheetData $sheetData -Row $sourceRow -Column 3
        $outValue = Get-WorksheetCellValue -SheetData $sheetData -Row $sourceRow -Column 5

        if ($SkipEmptyDates -and $null -eq $inValue -and $null -eq $outValue) {
            continue
        }

        $rows.Add([pscustomobject]@{
            DateTime = Convert-ExcelTimeToDateTime -BaseDate $baseDate -ExcelValue $inValue
            Nik = $Block.Nik
        })
        $rows.Add([pscustomobject]@{
            DateTime = Convert-ExcelTimeToDateTime -BaseDate $baseDate -ExcelValue $outValue
            Nik = $Block.Nik
        })
    }

    return $rows
}

function Write-AttendanceWorkbook {
    param(
        $ExcelApp,
        [string]$TemplateFile,
        [string]$DestinationFile,
        $Rows
    )

    $destinationDir = Split-Path -Parent $DestinationFile
    if (-not (Test-Path -LiteralPath $destinationDir)) {
        New-Item -ItemType Directory -Path $destinationDir | Out-Null
    }

    Copy-Item -LiteralPath $TemplateFile -Destination $DestinationFile -Force

    $workbook = $null
    $worksheet = $null
    $clearRange = $null
    $writeRange = $null

    try {
        $workbook = $ExcelApp.Workbooks.Open($DestinationFile)
        $worksheet = $workbook.Worksheets.Item('AttendanceUpload')

        $existingLastRow = [Math]::Max(2, $worksheet.UsedRange.Rows.Count)
        $neededLastRow = [Math]::Max(2, $Rows.Count + 1)
        $clearLastRow = [Math]::Max($existingLastRow, $neededLastRow)
        $clearRange = $worksheet.Range("A2:B$clearLastRow")
        $clearRange.ClearContents()

        if ($Rows.Count -gt 0) {
            $matrix = New-Object 'object[,]' $Rows.Count, 2
            for ($index = 0; $index -lt $Rows.Count; $index++) {
                $matrix[$index, 0] = $Rows[$index].DateTime.ToString('dd/MM/yyyy HH:mm')
                $matrix[$index, 1] = [string]$Rows[$index].Nik
            }

            $writeRange = $worksheet.Range("A2:B$($Rows.Count + 1)")
            $writeRange.NumberFormat = '@'
            $writeRange.Value2 = $matrix
        }

        $workbook.Save()
    }
    finally {
        if ($writeRange) { Release-ComObject $writeRange }
        if ($clearRange) { Release-ComObject $clearRange }
        if ($worksheet) { Release-ComObject $worksheet }
        if ($workbook) {
            $workbook.Close($true) | Out-Null
            Release-ComObject $workbook
        }
    }
}

if (-not (Test-Path -LiteralPath $SourcePath)) {
    throw "Source file not found: $SourcePath"
}

if (-not (Test-Path -LiteralPath $TemplatePath)) {
    throw "Template file not found: $TemplatePath"
}

Write-Output ("STATUS: Batch mode {0} dimulai" -f $Mode)
if ($SkipEmptyDates) {
    Write-Output 'STATUS: Opsi lewati tanggal kosong aktif'
}

$sourceDir = Split-Path -Parent $SourcePath
$sourceBaseName = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $sourceDir ($sourceBaseName + '_AttendanceUpload_All.xlsx')
}

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $sourceDir ($sourceBaseName + '_AttendanceUpload_PerEmployee')
}

$excel = $null
$sourceWorkbook = $null

try {
    Write-Output 'STATUS: Membuka workbook source'
    $excel = New-ExcelApplication

    $sourceWorkbook = $excel.Workbooks.Open($SourcePath, 0, $true)
    Write-Output 'STATUS: Membaca struktur sheet workbook'
    Report-HiddenSheets -Workbook $sourceWorkbook
    $sheetMap = Get-WorksheetDataMap -Workbook $sourceWorkbook
    Write-Output 'STATUS: Mencari seluruh blok karyawan'
    $blocks = @(Get-TimesheetBlocks -SheetMap $sheetMap)

    if ($blocks.Count -eq 0) {
        throw 'No employee blocks found in the source workbook.'
    }

    Write-Output ("STATUS: Ditemukan {0} karyawan untuk diproses" -f $blocks.Count)

    $combinedRows = New-Object System.Collections.Generic.List[object]
    $employeeSummaries = New-Object System.Collections.Generic.List[object]
    $createdFiles = New-Object System.Collections.Generic.List[string]
    $cancelled = $false

    $employeeIndex = 0
    foreach ($block in $blocks) {
        if (-not [string]::IsNullOrWhiteSpace($StopFile) -and (Test-Path -LiteralPath $StopFile)) {
            $cancelled = $true
            Write-Output ("STATUS: Dibatalkan pada karyawan {0} dari {1}" -f $employeeIndex, $blocks.Count)
            break
        }

        $employeeIndex++
        if (($employeeIndex -eq 1) -or ($employeeIndex % 5 -eq 0) -or ($employeeIndex -eq $blocks.Count)) {
            Write-Output ("STATUS: Memproses karyawan {0}/{1} - {2} ({3})" -f $employeeIndex, $blocks.Count, $block.Name, $block.Nik)
        }
        $employeeRows = @(Get-AttendanceRowsForBlock -SheetMap $sheetMap -Block $block -SkipEmptyDates:$SkipEmptyDates)

        $employeeSummaries.Add([pscustomobject]@{
            Nik = $block.Nik
            Name = $block.Name
            Period = $block.Period
            Rows = $employeeRows.Count
        })

        if ($Mode -in @('Combined', 'Both')) {
            foreach ($row in $employeeRows) {
                $combinedRows.Add($row)
            }
        }

        if ($Mode -in @('PerEmployee', 'Both')) {
            $safeNik = Get-SafeFileNamePart -Text $block.Nik
            $safeName = Get-SafeFileNamePart -Text $block.Name
            $destinationFile = Join-Path $OutputDirectory ($safeNik + '_' + $safeName + '_AttendanceUpload.xlsx')
            if (($employeeIndex -eq 1) -or ($employeeIndex % 10 -eq 0) -or ($employeeIndex -eq $blocks.Count)) {
                Write-Output ("STATUS: Menulis file per karyawan {0}" -f [System.IO.Path]::GetFileName($destinationFile))
            }
            Write-AttendanceWorkbook -ExcelApp $excel -TemplateFile $TemplatePath -DestinationFile $destinationFile -Rows $employeeRows
            $createdFiles.Add($destinationFile)
        }

        Write-Output ("PROGRESS: {0}/{1}" -f $employeeIndex, $blocks.Count)
    }

    if (-not $cancelled -and $Mode -in @('Combined', 'Both')) {
        Write-Output ("STATUS: Menulis workbook gabungan dengan {0} row" -f $combinedRows.Count)
        Write-AttendanceWorkbook -ExcelApp $excel -TemplateFile $TemplatePath -DestinationFile $OutputPath -Rows $combinedRows
        $createdFiles.Add($OutputPath)
    }

    if ($cancelled) {
        Write-Output 'PROGRESS: 0/0'
        [pscustomobject]@{
            Mode = $Mode
            SourcePath = $SourcePath
            EmployeeCount = $employeeSummaries.Count
            TotalEmployees = $blocks.Count
            Cancelled = $true
            CombinedOutput = ''
            PerEmployeeDirectory = ''
            TotalRows = 0
        } | ConvertTo-Json -Compress
        return
    }

    Write-Output 'PROGRESS: 100/100'
    Write-Output 'STATUS: Batch convert selesai'

    [pscustomobject]@{
        Mode = $Mode
        SourcePath = $SourcePath
        EmployeeCount = $employeeSummaries.Count
        TotalEmployees = $blocks.Count
        Cancelled = $false
        CombinedOutput = if ($Mode -in @('Combined', 'Both')) { $OutputPath } else { '' }
        PerEmployeeDirectory = if ($Mode -in @('PerEmployee', 'Both')) { $OutputDirectory } else { '' }
        TotalRows = if ($Mode -in @('Combined', 'Both')) { $combinedRows.Count } else { ($employeeSummaries | Measure-Object -Property Rows -Sum).Sum }
    } | ConvertTo-Json -Compress
}
finally {
    if ($cancelled) {
        foreach ($createdFile in $createdFiles) {
            try {
                if (Test-Path -LiteralPath $createdFile) {
                    Remove-Item -LiteralPath $createdFile -Force
                }
            }
            catch {
            }
        }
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
}
