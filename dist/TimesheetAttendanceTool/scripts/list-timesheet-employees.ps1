[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,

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

if (-not (Test-Path -LiteralPath $SourcePath)) {
    throw "Source file not found: $SourcePath"
}

Write-Output 'STATUS: Membuka workbook untuk preview employee list'

$excel = $null
$workbook = $null

try {
    $excel = New-ExcelApplication

    $workbook = $excel.Workbooks.Open($SourcePath, 0, $true)
    Write-Output 'STATUS: Membaca struktur workbook'
    Report-HiddenSheets -Workbook $workbook
    $sheetMap = Get-WorksheetDataMap -Workbook $workbook
    Write-Output 'PROGRESS: 50/100'
    $employees = New-Object System.Collections.Generic.List[object]
    Write-Output 'STATUS: Mengumpulkan daftar karyawan'

    foreach ($entry in $sheetMap.GetEnumerator()) {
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

            $employees.Add([pscustomobject]@{
                NIK = $nik
                Name = $name
                Period = $periodDate.ToString('MMMM-yy', [System.Globalization.CultureInfo]::InvariantCulture)
                Sheet = $sheetData.Name
                HeaderRow = $row
            })
        }
    }

    $sortedEmployees = @($employees | Sort-Object NIK, Name)
    Write-Output 'PROGRESS: 100/100'
    Write-Output ("STATUS: Preview selesai, ditemukan {0} karyawan" -f $sortedEmployees.Count)

    [pscustomobject]@{
        SourcePath = $SourcePath
        EmployeeCount = $sortedEmployees.Count
        Employees = $sortedEmployees
    } | ConvertTo-Json -Depth 4 -Compress
}
finally {
    if ($workbook) {
        $workbook.Close($false) | Out-Null
        Release-ComObject $workbook
    }
    if ($excel) {
        $excel.Quit()
        Release-ComObject $excel
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
