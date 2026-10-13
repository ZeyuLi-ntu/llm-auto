param([Parameter(Mandatory=$true)][string]$Manifest,[Parameter(Mandatory=$true)][string]$Out)
$ErrorActionPreference='Stop'
$excel=$null;$book=$null;$bootstrap=$null
$results=[Collections.Generic.List[object]]::new()
function Assert-Value($actual,$expected,[string]$label){
    if($expected -is [double] -or $expected -is [decimal]){
        if($null -eq $actual -or $actual -is [string] -or [Math]::Abs([double]$actual-[double]$expected) -gt 0.000000001){throw "$label : expected $expected, got $actual"}
    }elseif([string]$actual -cne [string]$expected){throw "$label : expected $expected, got $actual"}
}
function Set-CellValue($cell,$value){
    if($null -eq $value){$cell.ClearContents()}
    elseif($value -is [double] -or $value -is [decimal] -or $value -is [int]){$cell.Value2=[double]$value}
    else{$cell.Value2=[string]$value}
}
try{
    $data=Get-Content -LiteralPath $Manifest -Raw -Encoding UTF8|ConvertFrom-Json
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
    $bootstrap=$excel.Workbooks.Add();$excel.Calculation=-4135
    foreach($item in $data.files){
        # Test only copies; never write an experimental interest rate to the delivery.
        $original=(Resolve-Path -LiteralPath $item.path).Path
        $before=(Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash
        $copy=Join-Path (Split-Path -Parent $Out) ($item.kind+'-editable-check.xlsx')
        if(Test-Path -LiteralPath $copy){throw "Use a fresh verification directory: $copy"}
        Copy-Item -LiteralPath $original -Destination $copy
        $book=$excel.Workbooks.Open($copy,0,$false)
        $premier=$book.Worksheets.Item('Premier Rates');$detail=$book.Worksheets.Item('本期专属明细')
        $excel.CalculateFullRebuild()
        foreach($case in $item.cells){
            $cell=$premier.Range([string]$case.address)
            if(-not $cell.HasFormula){throw "Formula missing: $($case.address)"}
            Assert-Value $cell.Value2 ([double]$case.value) ('Initial '+$case.address)
        }
        $first=$item.cells[0];$row=[int]$first.row;$target=$premier.Range([string]$first.address);$source=$detail.Cells.Item($row,10)
        $old=$source.Value2
        foreach($value in @(0.01234,0.0)){
            $source.Value2=[double]$value;$excel.CalculateFullRebuild()
            Assert-Value $target.Value2 ([double]$value) 'Edited source rate'
            foreach($case in $item.cells | Where-Object {$_.key -ne $first.key}){
                Assert-Value ($premier.Range([string]$case.address).Value2) ([double]$case.value) ('Unrelated customer '+$case.address)
            }
        }
        $source.ClearContents();$excel.CalculateFullRebuild();Assert-Value $target.Value2 '-' 'Blank is missing, not zero'
        $source.Value2=$old
        $second=$item.cells | Where-Object {$_.key -ne $first.key} | Select-Object -First 1
        $rangeA=$detail.Range("A${row}:M${row}");$rowB=[int]$second.row;$rangeB=$detail.Range("A${rowB}:M${rowB}")
        $valuesA=[object[]]::new(13);$valuesB=[object[]]::new(13)
        for($c=1;$c -le 13;$c++){$valuesA[$c-1]=$detail.Cells.Item($row,$c).Value2;$valuesB[$c-1]=$detail.Cells.Item($rowB,$c).Value2}
        for($c=1;$c -le 13;$c++){Set-CellValue ($detail.Cells.Item($row,$c)) $valuesB[$c-1];Set-CellValue ($detail.Cells.Item($rowB,$c)) $valuesA[$c-1]}
        $excel.CalculateFullRebuild()
        foreach($case in $item.cells){Assert-Value ($premier.Range([string]$case.address).Value2) ([double]$case.value) ('Sorted source '+$case.address)}
        for($c=1;$c -le 13;$c++){Set-CellValue ($detail.Cells.Item($row,$c)) $valuesA[$c-1];Set-CellValue ($detail.Cells.Item($rowB,$c)) $valuesB[$c-1]}
        $keyB=$detail.Cells.Item($rowB,1).Value2
        $detail.Cells.Item($rowB,1).Value2=[string]$first.key;$excel.CalculateFullRebuild()
        Assert-Value $target.Value2 '待核实' 'Duplicate record key'
        $detail.Cells.Item($rowB,1).Value2=[string]$keyB
        $detail.Cells.Item($row,1).ClearContents();$excel.CalculateFullRebuild()
        Assert-Value $target.Value2 '待核实' 'Missing record key'
        $detail.Cells.Item($row,1).Value2=[string]$first.key;$excel.CalculateFullRebuild()
        $book.Save();$book.Close($false);$book=$null
        $book=$excel.Workbooks.Open($copy,0,$true);$premier=$book.Worksheets.Item('Premier Rates')
        foreach($case in $item.cells){
            $cell=$premier.Range([string]$case.address)
            if(-not $cell.HasFormula){throw 'Formula lost on save'}
            Assert-Value $cell.Value2 ([double]$case.value) ('Saved '+$case.address)
        }
        if($item.kind -eq 'formatted_report'){
            foreach($preview in @(@('Premier Rates','A1:K18','premier-preview'),@('本期专属明细','A1:M8','premier-detail-preview'))){
                $sheet=$book.Worksheets.Item($preview[0]);$setup=$sheet.PageSetup
                $setup.PrintArea=$preview[1];$setup.Orientation=2;$setup.Zoom=$false;$setup.FitToPagesWide=1;$setup.FitToPagesTall=1
                $sheet.ExportAsFixedFormat(0,(Join-Path (Split-Path -Parent $Out) ($preview[2]+'.pdf')))
            }
        }
        $book.Close($false);$book=$null
        if((Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash -ne $before){throw 'Original delivery was changed'}
        $results.Add([ordered]@{kind=$item.kind;file=$original;formula_count=$item.cells.Count;rate_change=$true;zero=$true;blank=$true;sorting=$true;duplicate_key=$true;missing_key=$true;separate_customers=$true;saved_reopened=$true;original_unchanged=$true})
    }
    [ordered]@{passed=$true;checks=@($results.ToArray())}|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $Out -Encoding UTF8
    Write-Output ('Premier formula checks passed: '+$results.Count+' workbooks')
}catch{
    Write-Output $_.ScriptStackTrace
    throw
}finally{
    if($null -ne $book){$book.Close($false)}
    if($null -ne $bootstrap){$bootstrap.Close($false)}
    if($null -ne $excel){$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
