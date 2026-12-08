function Set-FxCellLayout($range,$wrap=$null,$alignment=$null){
 # Formatting a range that cuts through several merged areas can coalesce
 # those areas in Excel and discard every value except the first anchor.
 $seen=@{}
 foreach($cell in $range.Cells){
  $area=$cell.MergeArea;$key=$area.Address()
  if($seen.ContainsKey($key)){continue};$seen[$key]=$true
  if($null -ne $wrap){$area.WrapText=[bool]$wrap}
  if($null -ne $alignment){$area.VerticalAlignment=[int]$alignment}
 }
}
function Format-FxSummary($sheet){
 $lastColumn=9
 foreach($r in @(37,38)){$area=$sheet.Cells.Item($r,9).MergeArea;$lastColumn=[Math]::Max($lastColumn,$area.Column+$area.Columns.Count-1)}
 $sheet.Range($sheet.Cells.Item(37,2),$sheet.Cells.Item(37,$lastColumn)).Copy()|Out-Null
 $sheet.Range($sheet.Cells.Item(38,2),$sheet.Cells.Item(38,$lastColumn)).PasteSpecial(-4122)|Out-Null
 $sheet.Range('C29:G38').NumberFormat='0.00%'
 Set-FxCellLayout $sheet.Range('H29:I38') $true
 Set-FxCellLayout $sheet.Range('B29:I38') $null -4108
 $sheet.Rows.Item(38).RowHeight=84
 $title=[string]$sheet.Range('B27').Value2
 $sheet.Range('B27').Value2=($title -replace '\s*20\d{2}-\d{2}-\d{2}\s*$','')
}
