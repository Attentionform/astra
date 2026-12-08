# Asks desktop Word what it makes of one document. Used by scripts/word-oracle.mjs.
#
# Writes into -Out: opened.flat.xml, accepted.flat.xml, rejected.flat.xml (Word's own XML) and report.json.
# Word runs hidden and never saves. word-pid.txt names the process this script started, so the caller can stop
# exactly that one if Word hangs; a Word the user has open is never touched.
param(
    [Parameter(Mandatory = $true)][string]$Document,
    [Parameter(Mandatory = $true)][string]$Out
)
$ErrorActionPreference = 'Stop'
$report = [ordered]@{ opened = $false; revisions = @(); accepted = $null; rejected = $null; error = $null }
function Save-Report { [System.IO.File]::WriteAllText((Join-Path $Out 'report.json'), ($report | ConvertTo-Json -Depth 5)) }
function Save-Xml($doc, $name) { [System.IO.File]::WriteAllText((Join-Path $Out $name), $doc.Content.WordOpenXML) }

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$mine = Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1
if ($mine) { Set-Content -Path (Join-Path $Out 'word-pid.txt') -Value $mine.Id }

function Open-Document { $word.Documents.Open($Document, $false, $true, $false) }

try {
    Save-Report
    $d = Open-Document
    $report.opened = $true
    $report.revisions = @($d.Revisions | ForEach-Object { [ordered]@{ type = [int]$_.Type; author = [string]$_.Author } })
    Save-Xml $d 'opened.flat.xml'
    Save-Report
    foreach ($step in 'accepted', 'rejected') {
        $d.Close($false)
        $d = Open-Document
        try {
            if ($step -eq 'accepted') { $d.Revisions.AcceptAll() } else { $d.Revisions.RejectAll() }
            $report[$step] = [ordered]@{ left = [int]$d.Revisions.Count }
            Save-Xml $d "$step.flat.xml"
        } catch {
            $report[$step] = [ordered]@{ error = $_.Exception.Message }
        }
        Save-Report
    }
    $d.Close($false)
} catch {
    $report.error = $_.Exception.Message
} finally {
    Save-Report
    $word.Quit()
}
