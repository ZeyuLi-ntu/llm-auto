. (Join-Path $PSScriptRoot 'excel_com_call_filter.ps1')
function Invoke-ExcelBusyRetry {
    param([Parameter(Mandatory=$true)][scriptblock]$Action,[Parameter(Mandatory=$true)][string]$Step,[int]$MaxAttempts=5,[int]$DelaySeconds=1,[switch]$RequireResult)
    for($attempt=1;$attempt -le $MaxAttempts;$attempt++){
        try{
            $result=& $Action
            if($RequireResult -and $null -eq $result){throw [System.Runtime.InteropServices.COMException]::new(('Excel not ready (0x80010001) at '+$Step),-2147418111)}
            return $result
        }
        catch{
            $errorObject=$_.Exception
            while($null -ne $errorObject -and $errorObject.HResult -notin @(-2147418111,-2147417846,-2146777998)){
                $errorObject=$errorObject.InnerException
            }
            if($null -eq $errorObject -or $attempt -eq $MaxAttempts){throw}
            Write-Host ('Excel busy at '+$Step+'; retry '+$attempt+'/'+$MaxAttempts)
            Start-Sleep -Seconds ([Math]::Max(0,$DelaySeconds*$attempt))
        }
    }
}
