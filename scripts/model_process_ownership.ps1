function Convert-ModelTimeUtc($value){
    if($value -is [datetime]){return [DateTimeOffset]::new($value.ToUniversalTime())}
    return [DateTimeOffset]::Parse([string]$value).ToUniversalTime()
}

function Get-ProjectOrphanModelRunners($Registration,$Processes){
    if(-not $Registration.pid -or -not $Registration.binary -or -not $Registration.started_at){return}
    $registered=Convert-ModelTimeUtc $Registration.started_at
    $expected=[IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $Registration.binary) 'lib/ollama/llama-server.exe'))
    $parent=@($Processes | Where-Object {[int]$_.ProcessId -eq [int]$Registration.pid})
    foreach($process in $Processes){
        if([int]$process.ParentProcessId -ne [int]$Registration.pid -or -not $process.ExecutablePath -or -not $process.CreationDate){continue}
        if([IO.Path]::GetFullPath($process.ExecutablePath) -ine $expected){continue}
        $created=Convert-ModelTimeUtc $process.CreationDate
        # service.json is written only after the service becomes ready.
        if($created -lt $registered.AddSeconds(-90)){continue}
        if($parent.Count){
            if(-not $parent[0].CreationDate){continue}
            # A live parent, including one whose identity cannot be proved,
            # protects its children. A reused PID born later cannot be parent.
            if((Convert-ModelTimeUtc $parent[0].CreationDate) -le $created){continue}
        }
        $process
    }
}

function Clear-ProjectOrphanModelRunners([string]$RuntimeDir,[string]$ConfiguredBinary){
    $registrationPath=Join-Path $RuntimeDir 'service.json'
    if(-not (Test-Path -LiteralPath $registrationPath)){return}
    $registration=Get-Content -LiteralPath $registrationPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if(-not $registration.binary -or [IO.Path]::GetFullPath($registration.binary) -ine [IO.Path]::GetFullPath($ConfiguredBinary)){return}
    $filter="Name = 'llama-server.exe' OR ProcessId = $([int]$registration.pid)"
    try { $processes=@(Get-CimInstance Win32_Process -Filter $filter -ErrorAction Stop) }
    catch {
        Write-Warning 'Cannot inspect model processes; skipping orphan cleanup. No process was stopped.'
        return
    }
    foreach($candidate in @(Get-ProjectOrphanModelRunners $registration $processes)){
        # Recheck both the process birth and parent immediately before stopping.
        try { $current=@(Get-CimInstance Win32_Process -Filter ("ProcessId = $($candidate.ProcessId) OR ProcessId = $([int]$registration.pid)") -ErrorAction Stop) }
        catch {
            Write-Warning 'Cannot recheck model process identity; skipping orphan cleanup. No process was stopped.'
            continue
        }
        $safe=@(Get-ProjectOrphanModelRunners $registration $current | Where-Object {$_.ProcessId -eq $candidate.ProcessId -and $_.CreationDate -eq $candidate.CreationDate})
        if($safe.Count -ne 1){continue}
        Stop-Process -Id ([int]$candidate.ProcessId) -ErrorAction Stop
        $receipt=@{at=(Get-Date).ToUniversalTime().ToString('o');pid=[int]$candidate.ProcessId;old_service_pid=[int]$registration.pid;binary=$candidate.ExecutablePath;reason='registered service exited; orphan model runner'}
        $receipt | ConvertTo-Json -Compress | Add-Content -LiteralPath (Join-Path $RuntimeDir 'orphan-cleanup.jsonl') -Encoding UTF8
        Write-Output ('Released orphan project model runner: '+$candidate.ProcessId)
    }
}
