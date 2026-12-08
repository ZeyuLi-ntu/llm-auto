param([string]$TemplatePath,[Parameter(Mandatory=$true)][string]$OutPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/fx_summary_format.ps1')
$excel=$null;$books=@();$checks=[Collections.Generic.List[object]]::new()
function Check($name,$passed){$checks.Add(@{name=$name;passed=[bool]$passed});if(-not $passed){throw ('Failed: '+$name)}}
function Verify-Summary($sheet,$label){
 $before=@{};$merges=@{}
 foreach($row in 29..38){
  $before[$row]=[string]$sheet.Cells.Item($row,9).Value2
  $merges[$row]=[string]$sheet.Cells.Item($row,9).MergeArea.Address()
 }
 $formula=[string]$sheet.Range('C30').Formula
 Set-FxCellLayout $sheet.Range('I29:I38') $true
 Set-FxCellLayout $sheet.Range('O69:P75') $true
 Set-FxCellLayout $sheet.Range('B69:P75') $null -4108
 Format-FxSummary $sheet
 foreach($row in 29..38){
  Check ($label+' note '+$row) ([string]$sheet.Cells.Item($row,9).Value2 -ceq $before[$row])
  Check ($label+' merge '+$row) ([string]$sheet.Cells.Item($row,9).MergeArea.Address() -ceq $merges[$row])
  Check ($label+' wrap '+$row) ($sheet.Cells.Item($row,9).WrapText -eq $true)
 }
 Check ($label+' formula') ([string]$sheet.Range('C30').Formula -ceq $formula)
}
try{
 $excel=New-Object -ComObject Excel.Application;$excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
 foreach($merged in @($false,$true)){
  $book=$excel.Workbooks.Add();$books+=,$book;$sheet=$book.Worksheets.Item(1)
  foreach($row in 29..38){
   if($merged){$sheet.Range('I'+$row+':K'+$row).Merge()|Out-Null}
   $sheet.Cells.Item($row,9).Value2='distinct note '+$row
  }
  $sheet.Range('C30').Formula='=1+1';$sheet.Range('B27').Value2='Summary 2026-10-14'
  Verify-Summary $sheet ('synthetic merged='+$merged)
 }
 if($TemplatePath){
  $originalHash=(Get-FileHash -LiteralPath $TemplatePath).Hash
  $book=$excel.Workbooks.Open((Resolve-Path -LiteralPath $TemplatePath).Path,0,$true);$books+=,$book
  $sheet=$book.Worksheets.Item(1)
  Check 'template summary identity' ([string]$sheet.Range('B28').Value2 -ceq 'Bank')
  Verify-Summary $sheet 'actual formatted input'
  Check 'original file unchanged' ((Get-FileHash -LiteralPath $TemplatePath).Hash -eq $originalHash)
 }
 $checks|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $OutPath -Encoding UTF8
 Write-Output ('Native merged-summary checks passed: '+$checks.Count)
}finally{foreach($book in $books){try{$book.Close($false)}catch{}};if($excel){$excel.Quit();[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null};[GC]::Collect();[GC]::WaitForPendingFinalizers()}
