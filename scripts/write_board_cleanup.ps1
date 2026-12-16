param([Parameter(Mandatory=$true)][string]$PlanPath,[Parameter(Mandatory=$true)][string]$ReportOutput)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'excel_busy_retry.ps1')
. (Join-Path $PSScriptRoot 'rate_delta_columns.ps1')
. (Join-Path $PSScriptRoot 'bank_group_layout.ps1')
. (Join-Path $PSScriptRoot 'sgd_comparison.ps1')
. (Join-Path $PSScriptRoot 'delete_contiguous_rows.ps1')
$p=Get-Content -Raw -Encoding UTF8 -LiteralPath $PlanPath|ConvertFrom-Json
$ReportOutput=[IO.Path]::GetFullPath($ReportOutput)
$excel=$null;$w=$null;$step='启动 Excel'
function Assign($cell,$v){if($v -is [string] -and $v.StartsWith('=')){$cell.Formula=$v}elseif($v -is [double] -or $v -is [int]){$cell.Value2=[double]$v}else{$cell.Value2=[string]$v}}
function Set-CleanupUpdates($sheet,$updates,[switch]$FinalFormat){
 $rows=@{}
 foreach($u in $updates){
  $address=if($FinalFormat){[string]$u.final_address}else{[string]$u.address}
  if($address -notmatch '^([A-Z]+)([0-9]+)$'){throw ('Invalid cleanup address: '+$address)}
  $letters=$Matches[1];$row=[int]$Matches[2];$column=0
  foreach($ch in $letters.ToCharArray()){$column=$column*26+[int]$ch-64}
  if(-not $rows.ContainsKey($row)){$rows[$row]=@{}}
  $rows[$row][$column]=@{address=$address;value=$u.value}
 }
 foreach($row in @($rows.Keys|Sort-Object)){
  $columns=@($rows[$row].Keys|Sort-Object);$offset=0
  while($offset -lt $columns.Count){
   $last=$offset
   while($last+1 -lt $columns.Count -and $columns[$last+1] -eq $columns[$last]+1){$last++}
   $range=$sheet.Range($rows[$row][$columns[$offset]].address,$rows[$row][$columns[$last]].address)
   if($FinalFormat){$range.NumberFormat='0.0000%'}else{
    $values=[object[,]]::new(1,($last-$offset+1))
    for($i=$offset;$i -le $last;$i++){$values[0,($i-$offset)]=$rows[$row][$columns[$i]].value}
    $range.Formula=$values
   }
   $offset=$last+1
  }
  if($FinalFormat){$sheet.Rows.Item([int]$row).RowHeight=36}
 }
}
try{
 $excel=Invoke-ExcelBusyRetry -Step $step -RequireResult -MaxAttempts 6 -Action {New-Object -ComObject Excel.Application}
 $step='初始化合并金额行 Excel'
 Invoke-ExcelBusyRetry -Step $step -MaxAttempts 6 -Action {$excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false;$excel.ScreenUpdating=$false}
 $step='打开合并金额行来源'
 $w=Invoke-ExcelBusyRetry -Step $step -RequireResult -MaxAttempts 6 -Action {$books=$excel.Workbooks;if($null -eq $books){return $null};$books.Open($p.report,0,$true)}
 $step='设置手动计算'
 Invoke-ExcelBusyRetry -Step $step -MaxAttempts 6 -Action {$excel.Calculation=-4135}
 foreach($h in $p.sheets){
  $step='合并历史金额行 '+$h.sheet;Write-Host $step
  $s=$w.Worksheets.Item($h.sheet)
  foreach($m in $h.bank_merges){$s.Cells.Item([int]$m.original_start,[int]$h.bank_col).MergeArea.UnMerge()|Out-Null}
  Set-CleanupUpdates $s $h.updates
  Remove-ContiguousRows $s $h.delete_rows
  foreach($m in $h.bank_merges){if([int]$m.end -gt [int]$m.start){$s.Range($s.Cells.Item([int]$m.start,[int]$h.bank_col),$s.Cells.Item([int]$m.end,[int]$h.bank_col)).Merge()|Out-Null};$s.Cells.Item([int]$m.start,[int]$h.bank_col).Value2=[string]$m.label}
  Set-CleanupUpdates $s $h.updates -FinalFormat
 }
 if($null -ne $p.sgd_promo){
  $step='整理 SGD 促销';Write-Host $step
  $s=$w.Worksheets.Item('SGD促销');$pg=$p.sgd_promo
  foreach($u in $pg.updates){$s.Range([string]$u.address).MergeArea.UnMerge()|Out-Null}
  foreach($u in $pg.updates){Assign $s.Range([string]$u.address) $u.value;$s.Range([string]$u.address).NumberFormat='0.00%'}
  Remove-ContiguousRows $s $pg.delete_rows
 }
 $step='整理 CIMB SGD 挂牌';Write-Host $step
 $s=$w.Worksheets.Item('SGD挂牌');$c=$p.cimb_sgd;$s.Cells.Item([int]$c.start,1).MergeArea.UnMerge()|Out-Null
 foreach($u in $c.updates){Assign $s.Range([string]$u.address) $u.value}
 $s.Cells.Item([int]$c.start,2).Value2=[string]$c.label;$s.Cells.Item([int]$c.start,19).Value2=[string]$c.note
 Remove-ContiguousRows $s $c.delete_rows
 $s.Range('A'+$c.start+':A'+([int]$c.start+1)).Merge()|Out-Null;$s.Cells.Item([int]$c.start,1).Value2='CIMB';$s.Rows.Item([int]$c.start).RowHeight=60
 $step='恢复银行分组';Write-Host $step
 Restore-CleanupBankMerges $w $p
 Format-OrdinaryMaybankBoard $w
 $step='重建外币增幅公式';Write-Host $step
 $deltas=Restore-RateDeltas $w
 $step='重建 SGD 增幅公式';Write-Host $step
 $sgdDeltas=Restore-SGDTargetDeltas $w
 # Excel may split bank merges while rebuilding comparison formats. Restore
 # group labels after all formatting operations, immediately before saving.
 $step='最终恢复银行分组'
 Restore-CleanupBankMerges $w $p
 $step='重新计算'
 Invoke-ExcelBusyRetry -Step $step -MaxAttempts 6 -Action {$excel.Calculation=-4105;$excel.CalculateFull()}
 $step='保存完整合并金额行副本'
 Invoke-ExcelBusyRetry -Step $step -MaxAttempts 6 -Action {$w.SaveAs($ReportOutput,51)}
 $step='关闭合并金额行副本'
 Invoke-ExcelBusyRetry -Step $step -MaxAttempts 3 -Action {$w.Close($false)};$w=$null
 $deltas|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $p.output 'delta-rebuild.json') -Encoding UTF8
 $sgdDeltas|ConvertTo-Json|Set-Content -LiteralPath (Join-Path $p.output 'sgd-delta-rebuild.json') -Encoding UTF8
 Write-Output 'Board rows consolidated and daily formulas restored.'
}catch{
 $failure=$_
 Write-Host ('合并金额行失败步骤：'+$step+'；位置：'+$failure.InvocationInfo.PositionMessage)
 throw
}finally{
 if($null -ne $w){try{Invoke-ExcelBusyRetry -Step '清理合并金额行工作簿' -MaxAttempts 3 -Action {$w.Close($false)}}catch{Write-Warning ('清理工作簿失败：'+$_.Exception.Message)}}
 if($null -ne $excel){
  try{Invoke-ExcelBusyRetry -Step '退出合并金额行 Excel' -MaxAttempts 3 -Action {$excel.Quit()}}catch{Write-Warning ('退出 Excel 失败：'+$_.Exception.Message)}
  try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null}catch{Write-Warning $_.Exception.Message}
 }
 [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
