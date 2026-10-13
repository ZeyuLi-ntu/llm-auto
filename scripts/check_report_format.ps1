param(
    [Parameter(Mandatory=$true)][string]$Report,
    [string]$PreviewDirectory
)
# Optional native-engine regression. Opens only a new hidden Excel instance,
# changes cells in memory, and always closes without saving.
$ErrorActionPreference = 'Stop'
$rateReport = [IO.Path]::GetFullPath($Report)
$rateExcel = $null
$rateBook = $null
$rateChecks = 0
$ratePreviewCount = 0
if ($PreviewDirectory) {
    $PreviewDirectory = [IO.Path]::GetFullPath($PreviewDirectory)
    if (-not [IO.Directory]::Exists($PreviewDirectory)) {
        [IO.Directory]::CreateDirectory($PreviewDirectory) | Out-Null
    }
}
try {
    $rateExcel = New-Object -ComObject Excel.Application
    $rateExcel.Visible = $false
    $rateExcel.DisplayAlerts = $false
    $rateExcel.EnableEvents = $false
    $rateExcel.AutomationSecurity = 3
    $rateExcel.AskToUpdateLinks = $false
    $rateBook = $rateExcel.Workbooks.Open($rateReport, 0, $true)
    foreach ($entry in @(@('SGD促销',3),@('USD促销',4),@('CNY促销',3),@('其他外币促销利率',4),@('USD挂牌',4),@('CNY挂牌',3))) {
        $rateSheet = $rateBook.Worksheets.Item($entry[0])
        $rateLabel = if ($entry[0] -eq 'SGD促销') {'当日最高报价变动'} else {'当日增幅'}
        $rateHeader = $rateSheet.UsedRange.Find($rateLabel,[Type]::Missing,-4163,1)
        if ($null -eq $rateHeader) {throw "Missing comparison header: $($entry[0])"}
        $rateRow = $rateHeader.Row + 1
        $rateCol = [int]$entry[1]
        if ($PreviewDirectory) {
            # Capture the saved comparison view before changing test inputs.
            $ratePreviewCount++
            $rateLastCol = $rateHeader.Column + $(if ($rateCol -eq 3 -and $entry[0] -eq 'SGD促销') {2} else {1})
            $rateSheet.PageSetup.PrintArea = $rateSheet.Range($rateSheet.Cells.Item(1,$rateCol-2),$rateSheet.Cells.Item(15,$rateLastCol)).Address()
            $rateSheet.PageSetup.Zoom = $false
            $rateSheet.PageSetup.FitToPagesWide = 1
            $rateSheet.PageSetup.FitToPagesTall = 1
            $rateSheet.PageSetup.Orientation = 2
            $ratePreviewPath = Join-Path $PreviewDirectory ('history-'+$ratePreviewCount+'.pdf')
            if ([IO.File]::Exists($ratePreviewPath)) {throw ('Preview already exists: '+$ratePreviewPath)}
            $rateSheet.ExportAsFixedFormat(0,$ratePreviewPath,0,$true,$false)
        }
        $rateCell = $rateSheet.Cells.Item($rateRow,$rateHeader.Column)
        $rateRules = @($rateCell.FormatConditions | Where-Object {$_.Type -eq 6})
        if ($rateRules.Count -ne 1) {throw "Expected one arrow rule: $($entry[0])"}
        $rateRule = $rateRules[0]
        if ($rateRule.IconSet.ID -ne 1) {throw 'Expected the colored 3Arrows icon set'}
        if ($rateRule.IconCriteria.Item(2).Value -ne 0 -or $rateRule.IconCriteria.Item(2).Operator -ne 7) {throw 'Zero must enter the yellow middle icon'}
        if ($rateRule.IconCriteria.Item(3).Value -ne 0 -or $rateRule.IconCriteria.Item(3).Operator -ne 5) {throw 'Green up must require strictly greater than zero'}
        if ($rateRule.IconCriteria.Item(2).Icon -lt 0) {throw 'Zero icon is disabled'}
        $rateSheet.Cells.Item($rateRow,$rateCol+1).Value2 = 0.02
        foreach ($case in @(@(0.02,0.0),@(0.021,0.001),@(0.019,-0.001),@(0.020000000000000004,0.0))) {
            $rateSheet.Cells.Item($rateRow,$rateCol).Value2 = [double]$case[0]
            $rateExcel.CalculateFull()
            $rateActual = $rateCell.Value2
            if ($rateActual -isnot [double] -or [math]::Abs($rateActual-[double]$case[1]) -gt 1e-12) {throw "Comparison failed: $($entry[0]), $rateActual"}
            $rateChecks++
        }
        $rateSheet.Cells.Item($rateRow,$rateCol+1).ClearContents() | Out-Null
        $rateExcel.CalculateFull()
        if ($rateCell.Value2 -ne '-') {throw "Missing previous rate treated as zero: $($entry[0])"}
        $rateChecks++
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rateSheet) | Out-Null
    }
    Write-Output "Native Excel checks passed: $rateChecks; arrow thresholds checked on all six history sheets; no changes saved."
} finally {
    if ($null -ne $rateBook) {$rateBook.Close($false); [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rateBook) | Out-Null}
    if ($null -ne $rateExcel) {$rateExcel.Quit(); [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rateExcel) | Out-Null}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
