$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/excel_workbook_state.ps1')
foreach($field in @('Name','FullName','ReadOnly','Calculation','Worksheets','Count')){
 $sheetCollection=[pscustomobject]@{Count=2}
 $book=[pscustomobject]@{Name='report.xlsx';FullName='C:\test\report.xlsx';ReadOnly=$true;Worksheets=$sheetCollection}
 $application=[pscustomobject]@{Calculation=-4135}
 $target=$book
 if($field -eq 'Calculation'){$target=$application}
 if($field -eq 'Count'){$target=$sheetCollection}
 $fallback=$target.$field
 $script:reads=0
 $getter={
  $script:reads++
  if($script:reads -lt 3){return $null}
  return $fallback
 }.GetNewClosure()
 $target|Add-Member -MemberType ScriptProperty -Name $field -Value $getter -Force
 $state=Get-RateWorkbookState -Workbook $book -Application $application -MaxAttempts 3 -DelaySeconds 0
 if($state.Name -ne 'report.xlsx' -or -not $state.ReadOnly -or $state.SheetCount -ne 2){throw ('Incomplete result accepted: '+$field)}
}
$neverReady=[pscustomobject]@{Name='';FullName='C:\test\report.xlsx';ReadOnly=$true;Worksheets=[pscustomobject]@{Count=1}}
$stopped=$false
try{Get-RateWorkbookState -Workbook $neverReady -Application ([pscustomobject]@{Calculation=-4135}) -MaxAttempts 2 -DelaySeconds 0|Out-Null}
catch{if($_.Exception.Message -notmatch '0x80010001'){throw};$stopped=$true}
if(-not $stopped){throw 'Permanently blank workbook name was accepted'}
$notReadOnly=[pscustomobject]@{Name='wrong.xlsx';FullName='C:\other\wrong.xlsx';ReadOnly=$false;Worksheets=[pscustomobject]@{Count=1}}
$state=Get-RateWorkbookState -Workbook $notReadOnly -Application ([pscustomobject]@{Calculation=-4135}) -DelaySeconds 0
if($state.ReadOnly -or $state.Name -ne 'wrong.xlsx'){throw 'Workbook identity or false ReadOnly was hidden'}
[RateExcel.CallFilter]::Restore()
Write-Output 'Transient empty properties retried; permanent empties rejected; identity and false ReadOnly preserved.'
