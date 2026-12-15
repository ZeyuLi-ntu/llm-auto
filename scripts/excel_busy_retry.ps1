function Invoke-ExcelBusyRetry {
    param([Parameter(Mandatory=$true)][scriptblock]$Action,[Parameter(Mandatory=$true)][string]$Step,[int]$MaxAttempts=5,[int]$DelaySeconds=1)
    for($attempt=1;$attempt -le $MaxAttempts;$attempt++){
        try{return (& $Action)}
        catch{
            $errorObject=$_.Exception
            while($null -ne $errorObject -and $errorObject.HResult -notin @(-2147418111,-2147417846)){
                $errorObject=$errorObject.InnerException
            }
            if($null -eq $errorObject -or $attempt -eq $MaxAttempts){throw}
            Write-Host ('Excel busy at '+$Step+'; retry '+$attempt+'/'+$MaxAttempts)
            Start-Sleep -Seconds ([Math]::Max(0,$DelaySeconds*$attempt))
        }
    }
}
