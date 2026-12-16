param([Parameter(Mandatory=$true)][string]$PlanPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'excel_busy_retry.ps1')
$p=Get-Content -LiteralPath $PlanPath -Raw -Encoding UTF8|ConvertFrom-Json
$out=Split-Path -Parent ([IO.Path]::GetFullPath($PlanPath))
$excel=$null;$book=$null;$started=Get-Date
try {
    $excel=Invoke-ExcelBusyRetry -Step '启动补充预览 Excel' -MaxAttempts 6 -RequireResult -Action {New-Object -ComObject Excel.Application}
    Invoke-ExcelBusyRetry -Step '补充预览初始化 Excel' -MaxAttempts 6 -Action {
        $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AskToUpdateLinks=$false;$excel.AutomationSecurity=3
    }
    $book=Invoke-ExcelBusyRetry -Step '打开彩虹表补充预览' -MaxAttempts 6 -RequireResult -Action {
        $books=$excel.Workbooks
        if($null -eq $books){return $null}
        $books.Open($p.rainbow_output,0,$true)
    }
    $s=Invoke-ExcelBusyRetry -Step '选择彩虹表' -MaxAttempts 6 -RequireResult -Action {
        $sheets=$book.Worksheets
        if($null -eq $sheets){return $null}
        $sheets.Item('SGD Promotional Rate')
    }
    foreach($tenor in @('1M','18M','24M')) {
        $g=@($p.rainbow_groups|Where-Object {$_.tenor -eq $tenor})[0]
        Invoke-ExcelBusyRetry -Step ('彩虹表预览 '+$tenor) -MaxAttempts 6 -Action {
            $range=$s.Range($s.Cells.Item(2,[int]$g.col),$s.Cells.Item([int]$g.last_row,[int]$g.col+2))
            $s.PageSetup.PrintArea=$range.Address();$s.PageSetup.Orientation=2;$s.PageSetup.Zoom=$false;$s.PageSetup.FitToPagesWide=1;$s.PageSetup.FitToPagesTall=1
            $s.PageSetup.PrintTitleRows='';$s.PageSetup.PrintTitleColumns='';$s.PageSetup.BlackAndWhite=$false
            $s.ExportAsFixedFormat(0,(Join-Path $out ('rainbow-'+$tenor.ToLower()+'.pdf')),0,$true,$false)
        }
    }
    Invoke-ExcelBusyRetry -Step '关闭彩虹表补充预览' -MaxAttempts 6 -Action {$book.Close($false)}
    $book=$null
    $book=Invoke-ExcelBusyRetry -Step '打开调研表补充预览' -MaxAttempts 6 -RequireResult -Action {
        $books=$excel.Workbooks
        if($null -eq $books){return $null}
        $books.Open($p.report_output,0,$true)
    }
    $s=Invoke-ExcelBusyRetry -Step '选择调研表' -MaxAttempts 6 -RequireResult -Action {
        $sheets=$book.Worksheets
        if($null -eq $sheets){return $null}
        $sheets.Item('SGD促销')
    }
    foreach($g in @($p.groups|Where-Object {$_.bank -eq 'Maybank'})) {
        $row=[int]$g.report_row
        $last=$row+@($g.input_rows).Count-1
        Invoke-ExcelBusyRetry -Step ('调研表预览 '+$g.display_tenor) -MaxAttempts 6 -Action {
            foreach($col in 1..5){$area=$s.Cells.Item($row,$col).MergeArea;$last=[Math]::Max($last,[int]$area.Row+[int]$area.Rows.Count-1)}
            $range=$s.Range($s.Cells.Item($row,1),$s.Cells.Item($last,5))
            $s.PageSetup.PrintArea=$range.Address();$s.PageSetup.Orientation=2;$s.PageSetup.Zoom=$false;$s.PageSetup.FitToPagesWide=1;$s.PageSetup.FitToPagesTall=1
            $s.PageSetup.PrintTitleRows='';$s.PageSetup.PrintTitleColumns='';$s.PageSetup.BlackAndWhite=$false
            $s.ExportAsFixedFormat(0,(Join-Path $out ('quote-maybank-'+$g.display_tenor.ToLower()+'.pdf')),0,$true,$false)
        }
    }
} catch {
    $guardLog=$env:RATE_OFFICE_DIALOG_GUARD_LOG
    $comBusy=$_.Exception.ToString() -match '0x80010001|0x8001010A|rejected by callee|RPC_E_CALL_REJECTED|RPC_E_SERVERCALL_RETRYLATER'
    if($comBusy -and $guardLog -and (Test-Path -LiteralPath $guardLog) -and (Get-Item -LiteralPath $guardLog).LastWriteTime -ge $started){
        throw ('OFFICE_ACTIVATION_BLOCKED：本步骤出现 Office 未激活窗口，关闭后 Excel 仍拒绝自动化调用。请先用有效授权激活 Office，再续跑。原错误：'+$_.Exception.Message)
    }
    throw
} finally {
    if($null -ne $book){try{Invoke-ExcelBusyRetry -Step '清理补充预览工作簿' -MaxAttempts 3 -Action {$book.Close($false)}}catch{Write-Warning ('无法关闭补充预览工作簿：'+$_.Exception.Message)}}
    if($null -ne $excel){
        try{Invoke-ExcelBusyRetry -Step '退出补充预览 Excel' -MaxAttempts 3 -Action {$excel.Quit()}}catch{Write-Warning ('无法退出补充预览 Excel：'+$_.Exception.Message)}
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null}catch{Write-Warning ('无法释放补充预览 Excel：'+$_.Exception.Message)}
    }
}
