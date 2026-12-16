param(
    [Parameter(Mandatory=$true)][string]$Manifest,
    [Parameter(Mandatory=$true)][string]$Out
)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'excel_busy_retry.ps1')
. (Join-Path $PSScriptRoot 'excel_workbook_state.ps1')
$excel=$null;$workbooks=$null;$book=$null;$bootstrap=$null;$sheets=$null
$failure=$null;$current=$null
$checks=[Collections.Generic.List[object]]::new()
$cleanupErrors=[Collections.Generic.List[string]]::new()
$result=[ordered]@{passed=$false;checks=@();file_count=0}

function Get-WorkbookSha256([string]$Path){
    # The standalone framework clears PSModulePath. Get-FileHash is supplied
    # by a module and cannot be assumed available in that child process.
    $stream=$null;$hasher=$null
    try{
        $stream=[IO.File]::OpenRead($Path)
        $hasher=[Security.Cryptography.SHA256]::Create()
        return [BitConverter]::ToString($hasher.ComputeHash($stream)).Replace('-','').ToLowerInvariant()
    }finally{
        if($null -ne $stream){$stream.Dispose()}
        if($null -ne $hasher){$hasher.Dispose()}
    }
}

try {
    $Out=[IO.Path]::GetFullPath($Out)
    $Manifest=(Resolve-Path -LiteralPath $Manifest).Path
    $document=Get-Content -LiteralPath $Manifest -Raw -Encoding UTF8|ConvertFrom-Json
    if($null -eq $document.files -or $document.files -isnot [pscustomobject]){
        throw 'Manifest must contain a files object mapping names to workbook paths.'
    }
    $entries=@($document.files.PSObject.Properties)
    if($entries.Count -eq 0){throw 'No workbooks supplied for native Excel validation.'}
    $result.file_count=$entries.Count
    $excel=Invoke-ExcelBusyRetry -Step '启动交付检查 Excel' -RequireResult -Action {New-Object -ComObject Excel.Application}
    Invoke-ExcelBusyRetry -Step 'Initialize delivery Excel' -Action {
        $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false
        $excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false;$excel.ScreenUpdating=$false
    }
    # PowerShell enumerates a COM collection written to its output pipeline.
    # Carry the collection inside a normal object, including when it is empty.
    $collection=Invoke-ExcelBusyRetry -Step 'Get delivery Workbooks collection' -RequireResult -Action {
        $value=$excel.Workbooks
        if($null -eq $value){return $null}
        [pscustomobject]@{Value=$value}
    }
    $workbooks=$collection.Value
    # Excel does not allow Calculation to be set before any workbook exists.
    # An unsaved blank workbook establishes manual mode before opening any
    # delivery file, so opening checks do not trigger automatic recalculation.
    $opened=Invoke-ExcelBusyRetry -Step 'Create delivery bootstrap workbook' -RequireResult -Action {
        $value=$workbooks.Add()
        if($null -eq $value){return $null}
        [pscustomobject]@{Value=$value}
    }
    $bootstrap=$opened.Value
    Invoke-ExcelBusyRetry -Step 'Set manual calculation for delivery' -Action {$excel.Calculation=-4135;$excel.CalculateBeforeSave=$false}
    foreach($entry in $entries){
        $current=[string]$entry.Name
        if($entry.Value -isnot [string] -or [string]::IsNullOrWhiteSpace($entry.Value)){
            throw ('Workbook path is missing: '+$current)
        }
        $path=[string]$entry.Value
        if(-not [IO.Path]::IsPathRooted($path)){$path=Join-Path (Split-Path -Parent $Manifest) $path}
        $path=(Resolve-Path -LiteralPath $path).Path
        $before=Get-WorkbookSha256 $path
        # Normal open only: UpdateLinks=0, ReadOnly=true. Never request repair.
        $opened=Invoke-ExcelBusyRetry -Step ('交付检查打开 '+$current) -RequireResult -Action {
            $value=$workbooks.Open($path,0,$true)
            if($null -eq $value){return $null}
            [pscustomobject]@{Value=$value}
        }
        $book=$opened.Value
        $info=Get-RateWorkbookState -Workbook $book -Application $excel
        $actualName=$info.Name
        if(-not [string]::Equals($actualName,[IO.Path]::GetFileName($path),[StringComparison]::OrdinalIgnoreCase)){
            throw ('Unexpected workbook opened: '+$actualName)
        }
        if(-not [string]::Equals([IO.Path]::GetFullPath($info.FullName),$path,[StringComparison]::OrdinalIgnoreCase)){throw ('Unexpected workbook path: '+$info.FullName+'; expected '+$path)}
        if(-not $info.ReadOnly){throw ('Workbook was not opened read-only: '+$current)}
        if($info.Calculation -ne -4135){throw ('Manual calculation mode changed while opening '+$current)}
        $count=$info.SheetCount
        if($count -lt 1){throw ('Workbook contains no worksheets: '+$current)}
        Invoke-ExcelBusyRetry -Step ('交付检查关闭 '+$current) -Action {$book.Close($false)}
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)|Out-Null
        $book=$null
        $after=Get-WorkbookSha256 $path
        if($before -cne $after){throw ('Read-only validation unexpectedly changed workbook bytes: '+$current)}
        $checks.Add([ordered]@{name=$current;path=$path;workbook_name=$actualName;sheet_count=$count;passed=$true;sha256=$after.ToLowerInvariant()})
    }
} catch {
    $failure=$_
    $result.error=[string]$_.Exception.Message
    if($current){$result.failed_file=$current}
} finally {
    if($null -ne $sheets){
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheets)|Out-Null}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
    if($null -ne $book){
        try{Invoke-ExcelBusyRetry -Step '清理交付工作簿' -MaxAttempts 3 -Action {$book.Close($false)}}catch{$cleanupErrors.Add($_.Exception.Message)}
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)|Out-Null}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
    if($null -ne $bootstrap){
        try{Invoke-ExcelBusyRetry -Step '清理交付空白工作簿' -MaxAttempts 3 -Action {$bootstrap.Close($false)}}catch{$cleanupErrors.Add($_.Exception.Message)}
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($bootstrap)|Out-Null}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
    if($null -ne $excel){
        try{Invoke-ExcelBusyRetry -Step '退出交付检查 Excel' -MaxAttempts 3 -Action {$excel.Quit()}}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
    if($null -ne $workbooks){
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbooks)|Out-Null}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
    if($null -ne $excel){
        try{[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null}catch{$cleanupErrors.Add($_.Exception.Message)}
    }
}

$result.checks=@($checks.ToArray())
if($cleanupErrors.Count -gt 0){$result.cleanup_errors=@($cleanupErrors.ToArray())}
$result.passed=($null -eq $failure -and $cleanupErrors.Count -eq 0 -and $checks.Count -eq $result.file_count)
try {
    $parent=Split-Path -Parent $Out
    if(-not (Test-Path -LiteralPath $parent -PathType Container)){New-Item -ItemType Directory -Path $parent -Force|Out-Null}
    $result|ConvertTo-Json -Depth 8|Set-Content -LiteralPath $Out -Encoding UTF8
} catch {
    if($null -eq $failure){throw}
    Write-Warning ('Could not write validation result: '+$_.Exception.Message)
}
# Preserve the original open/check failure even if cleanup also failed.
if($null -ne $failure){throw $failure}
if(-not $result.passed){throw ('Excel validation cleanup failed: '+($cleanupErrors -join '; '))}
Write-Output ('Excel opened and closed '+$checks.Count+' workbook(s); files unchanged.')
