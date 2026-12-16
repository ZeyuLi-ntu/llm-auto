. (Join-Path $PSScriptRoot 'excel_busy_retry.ps1')

function Get-RateWorkbookState {
 param([Parameter(Mandatory=$true)]$Workbook,[Parameter(Mandatory=$true)]$Application,[int]$MaxAttempts=6,[int]$DelaySeconds=1)
 Invoke-ExcelBusyRetry -Step 'Read delivery workbook properties' -MaxAttempts $MaxAttempts -DelaySeconds $DelaySeconds -RequireResult -Action {
  $name=$Workbook.Name
  $fullName=$Workbook.FullName
  $readOnly=$Workbook.ReadOnly
  $calculation=$Application.Calculation
  $worksheets=$Workbook.Worksheets
  if($null -eq $worksheets){return $null}
  $count=$worksheets.Count
  if([string]::IsNullOrWhiteSpace([string]$name) -or [string]::IsNullOrWhiteSpace([string]$fullName) -or $null -eq $readOnly -or $null -eq $calculation -or $null -eq $count){return $null}
  [pscustomobject]@{Name=[string]$name;FullName=[string]$fullName;ReadOnly=[bool]$readOnly;Calculation=[int]$calculation;SheetCount=[int]$count}
 }
}
