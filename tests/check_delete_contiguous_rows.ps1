$ErrorActionPreference='Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'scripts/delete_contiguous_rows.ps1')
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false;$excel.DisplayAlerts=$false
try {
    $book=$excel.Workbooks.Add()
    $old=$book.Worksheets.Item(1)
    for($r=1;$r -le 12;$r++){$old.Cells.Item($r,1).Value2=[double]$r;$old.Cells.Item($r,2).Formula=('=A'+$r+'*2')}
    $old.Copy([Type]::Missing,$old);$new=$book.Worksheets.Item(2)
    $rows=@(3,4,7,8,9,11)
    foreach($r in @($rows|Sort-Object -Descending)){$old.Rows.Item([int]$r).Delete()|Out-Null}
    Remove-ContiguousRows $new $rows
    for($r=1;$r -le 12;$r++){
        for($c=1;$c -le 2;$c++){
            if($old.Cells.Item($r,$c).Formula -cne $new.Cells.Item($r,$c).Formula){throw "Formula mismatch at $r,$c"}
            if($old.Cells.Item($r,$c).Value2 -cne $new.Cells.Item($r,$c).Value2){throw "Value mismatch at $r,$c"}
        }
    }
    $book.Close($false);Write-Output 'Contiguous row deletion matches descending single-row deletion.'
} finally {
    $excel.Quit();[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null
}
