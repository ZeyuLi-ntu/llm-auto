param([Parameter(Mandatory=$true)][string]$PlanPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'excel_busy_retry.ps1')
$out=Split-Path -Parent ([IO.Path]::GetFullPath($PlanPath))
$p=Get-Content -LiteralPath $PlanPath -Raw -Encoding UTF8 | ConvertFrom-Json
$samples=Get-Content -LiteralPath (Join-Path $out 'style-samples.json') -Raw -Encoding UTF8 | ConvertFrom-Json
function Signature($cell) {
    $f=$cell.Font;$fill=$cell.Interior
    $values=@($f.Name,$f.Size,$f.Bold,$f.Italic,$f.Underline,$f.Strikethrough,$f.Color,
      $fill.Pattern,$fill.Color,$cell.NumberFormat,$cell.HorizontalAlignment,$cell.VerticalAlignment,
      $cell.WrapText,$cell.ShrinkToFit,$cell.IndentLevel,$cell.Orientation,$cell.Locked,$cell.FormulaHidden)
    foreach($i in @(7,8,9,10)) {
        $edge=$cell.Borders.Item($i);$values+=($edge.LineStyle)
        if ($edge.LineStyle -ne -4142) {$values+=($edge.Weight);$values+=($edge.Color)}
    }
    return (($values | ForEach-Object {if($null -eq $_ -or $_ -is [DBNull]){'<mixed>'} elseif($_.GetType().IsEnum){[int]$_} else {$_}}) | ConvertTo-Json -Compress)
}
$excel=$null;$a=$null;$b=$null;$results=New-Object System.Collections.Generic.List[object]
$started=Get-Date
try {
    $excel=Invoke-ExcelBusyRetry -Step '启动样式检查 Excel' -MaxAttempts 6 -Action {New-Object -ComObject Excel.Application}
    Invoke-ExcelBusyRetry -Step '样式检查初始化 Excel' -MaxAttempts 6 -Action {
        $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
    }
    foreach($kind in @('report','rainbow')) {
        $a=Invoke-ExcelBusyRetry -Step ($kind+' 样式模板') -MaxAttempts 6 -Action {$excel.Workbooks.Open($p.($kind+'_template'),0,$true)}
        $b=Invoke-ExcelBusyRetry -Step ($kind+' 样式输出') -MaxAttempts 6 -Action {$excel.Workbooks.Open($p.($kind+'_output'),0,$true)}
        foreach($s in @($samples | Where-Object {$_.kind -eq $kind})) {
            $left=Invoke-ExcelBusyRetry -Step ($kind+' 原始样式 '+$s.sheet+'/'+$s.source) -MaxAttempts 6 -Action {Signature $a.Worksheets.Item($s.sheet).Range($s.source)}
            $right=Invoke-ExcelBusyRetry -Step ($kind+' 输出样式 '+$s.sheet+'/'+$s.target) -MaxAttempts 6 -Action {Signature $b.Worksheets.Item($s.sheet).Range($s.target)}
            $results.Add(@{kind=$kind;sheet=$s.sheet;source=$s.source;target=$s.target;represented_cells=$s.represented_cells;passed=($left -eq $right);before=$left;after=$right})
        }
        Invoke-ExcelBusyRetry -Step ($kind+' 关闭样式模板') -MaxAttempts 6 -Action {$a.Close($false)}
        Invoke-ExcelBusyRetry -Step ($kind+' 关闭样式输出') -MaxAttempts 6 -Action {$b.Close($false)}
        $a=$null;$b=$null
    }
    ConvertTo-Json -InputObject @($results.ToArray()) -Depth 6 | Set-Content -LiteralPath (Join-Path $out 'native-style-checks.json') -Encoding UTF8
    @{report=(Get-FileHash -LiteralPath $p.report_output -Algorithm SHA256).Hash.ToLower();rainbow=(Get-FileHash -LiteralPath $p.rainbow_output -Algorithm SHA256).Hash.ToLower()} | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $out 'native-style-hashes.json') -Encoding UTF8
    $failed=@($results | Where-Object {-not $_.passed})
    Write-Output ('样式组合：'+$results.Count+'；实际显示属性不一致：'+$failed.Count)
    if ($failed.Count) {$failed | Select-Object -First 5 | ConvertTo-Json -Depth 5;throw 'Native style validation failed'}
} catch {
    $guardLog=$env:RATE_OFFICE_DIALOG_GUARD_LOG
    $comBusy=$_.Exception.ToString() -match '0x80010001|0x8001010A|rejected by callee|RPC_E_CALL_REJECTED|RPC_E_SERVERCALL_RETRYLATER'
    if($comBusy -and $guardLog -and (Test-Path -LiteralPath $guardLog) -and (Get-Item -LiteralPath $guardLog).LastWriteTime -ge $started){
        throw ('OFFICE_ACTIVATION_BLOCKED：本步骤出现 Office 未激活窗口，关闭后 Excel 仍拒绝自动化调用。请先用有效授权激活 Office，再续跑。原错误：'+$_.Exception.Message)
    }
    throw
} finally {
    foreach($book in @($a,$b)) {
        if($null -ne $book){try{Invoke-ExcelBusyRetry -Step '清理样式工作簿' -MaxAttempts 3 -Action {$book.Close($false)}}catch{Write-Warning ('无法关闭样式工作簿：'+$_.Exception.Message)}}
    }
    if($null -ne $excel){
        try{Invoke-ExcelBusyRetry -Step '退出样式检查 Excel' -MaxAttempts 3 -Action {$excel.Quit()}}catch{Write-Warning ('无法退出样式检查 Excel：'+$_.Exception.Message)}
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null}catch{Write-Warning ('无法释放样式检查 Excel：'+$_.Exception.Message)}
    }
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
