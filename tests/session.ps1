# Exercise the command-line workflow with synthetic input and a blocked viewer.
$ErrorActionPreference = 'Stop'
$fixture = Join-Path ([IO.Path]::GetTempPath()) ('hsu-run-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($fixture)
$entrypoint = Join-Path $PSScriptRoot '../hsu.ps1'
$answers = New-Object System.Collections.Queue
function Read-Host {
    if (!$answers.Count) { throw 'Unexpected prompt' }
    return $answers.Dequeue()
}
function Start-Process { throw 'No real application should run in these tests.' }
foreach ($leaf in 'a.txt','b.txt') { [IO.File]::WriteAllText((Join-Path $fixture $leaf),$leaf) }
$answers.Enqueue('v')
$answers.Enqueue('q')
& $entrypoint -Path $fixture -NoPreview -Categories keep,pass
$progress = Join-Path $fixture '_hsu_state.json'
$s = [IO.File]::ReadAllText($progress) | ConvertFrom-Json
if ($s.Current -ne 2 -or $s.Items[0].Verdict -ne '待复审' -or $s.Items[1].Verdict) { throw 'pause/resume' }
foreach ($answer in '1','87','private free text') { $answers.Enqueue($answer) }
& $entrypoint -Path $fixture -Anonymous -Recheck -Review -Categories keep,pass
if (![IO.File]::Exists((Join-Path $fixture 'keep/a.txt')) -or ![IO.File]::Exists((Join-Path $fixture 'b.txt'))) {
    throw 'recheck processed the wrong item'
}
$answers.Enqueue('2')
& $entrypoint -Path $fixture -NoPreview -Categories keep,pass
if (![IO.File]::Exists((Join-Path $fixture 'pass/b.txt'))) { throw 'resume skipped unreviewed file' }
& $entrypoint -Path $fixture -ExportReview -Anonymous
$xmlFile = Get-ChildItem -LiteralPath $fixture -File -Filter '_hsu_*.xml'
$report = [IO.File]::ReadAllText($xmlFile.FullName)
if ($report -match 'private free text|a\.txt|b\.txt' -or $report -notmatch '>87<') { throw 'anonymous review output' }
$answers.Enqueue('y')
& $entrypoint -Path $fixture -UndoLast
if (![IO.File]::Exists((Join-Path $fixture 'b.txt'))) { throw 'command undo' }
$answers.Enqueue('y')
& $entrypoint -Path $fixture -RedoLast
if (![IO.File]::Exists((Join-Path $fixture 'pass/b.txt'))) { throw 'command redo' }
if ($answers.Count -ne 0) { throw 'not all prompts were exercised' }
'PASS full session'
