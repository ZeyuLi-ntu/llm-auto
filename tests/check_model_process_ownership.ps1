$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/model_process_ownership.ps1')
$registration=[pscustomobject]@{pid=42;binary='D:\automation\llm-auto\data\runtime\ollama.exe';started_at='2026-10-14T05:00:00Z'}
function Runner($id,$parent,$path,$at){[pscustomobject]@{ProcessId=$id;ParentProcessId=$parent;ExecutablePath=$path;CreationDate=$at}}
$path='D:\automation\llm-auto\data\runtime\lib\ollama\llama-server.exe'
$owned=Runner 43 42 $path '2026-10-14T05:00:10Z'
function Check($items,$expected){
    $ids=@(Get-ProjectOrphanModelRunners $registration $items | ForEach-Object {$_.ProcessId})
    if(($ids -join ',') -ne ($expected -join ',')){throw "Unexpected cleanup selection: $ids"}
}
Check @($owned) @(43)
Check @($owned,(Runner 42 1 $registration.binary '2026-10-14T04:59:59Z')) @()
Check @($owned,(Runner 42 1 'D:\unrelated.exe' '2026-10-14T05:10:00Z')) @(43)
Check @($owned,(Runner 42 1 'D:\unrelated.exe' '2026-10-14T04:59:59Z')) @()
Check @((Runner 44 99 $path '2026-10-14T05:00:10Z')) @()
Check @((Runner 44 42 'D:\other\llama-server.exe' '2026-10-14T05:00:10Z')) @()
Check @((Runner 44 42 $path '2026-10-14T04:00:00Z')) @()
Check @((Runner 44 42 $null '2026-10-14T05:00:10Z')) @()
Check @($owned,(Runner 42 1 $registration.binary $null)) @()
'Model process ownership: 9 scenarios passed; no process was stopped by this test.'
