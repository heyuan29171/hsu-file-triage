$ErrorActionPreference='Stop'
$testRoot=Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testRoot)
function Read-Host { 'y' }
. (Join-Path $PSScriptRoot '../hsu.ps1') -Path $testRoot -Undo
function Classify($name) {
    $file=Join-Path $testRoot $name
    [IO.File]::WriteAllText($file,'original')
    $item=[pscustomobject]@{Kind='file'; Name=$name; File=$file}
    $result=Move-ToCategory $item 'keep'
    if ($result -notlike 'moved*') { throw "$result" }
}
Classify 'older.txt'
$batch=[guid]::NewGuid().ToString('N')
[IO.File]::WriteAllText("$testRoot/keep/a.txt",'preexisting')
Classify 'a.txt'
Classify 'b.txt'
$UndoLast=$true
Invoke-Undo
if (!(Test-Path "$testRoot/b.txt") -or (Test-Path "$testRoot/a.txt")) { throw 'undo last' }
$UndoLast=$false
[IO.File]::WriteAllText("$testRoot/a.txt",'collision')
Invoke-Undo
if ([IO.File]::ReadAllText("$testRoot/a.txt") -ne 'collision') { throw 'overwritten' }
[IO.File]::Move("$testRoot/a.txt","$testRoot/conflict.txt")
Invoke-Undo
if ([IO.File]::ReadAllText("$testRoot/a.txt") -ne 'original' -or !(Test-Path "$testRoot/keep/older.txt")) { throw 'batch' }
if (@(Get-ActiveMoves).Count -ne 1) { throw 'history' }
Export-Review
[xml]$report=Get-Content "$testRoot/_hsu_*.xml" -Raw
if ($report.Workbook.Worksheet.Table.Row.Count -ne 2) { throw 'report' }

# The original path must never be used after moving/copying the working folder.
$oldFolder = [IO.Directory]::CreateDirectory((Join-Path $testRoot '_old')).FullName
$oldFile = Join-Path $oldFolder 'PrivateName.txt'
$localFile = Join-Path $testRoot 'PrivateName.txt'
[IO.File]::WriteAllText($oldFile,'outside')
[IO.File]::WriteAllText($localFile,'inside')
$stale = [pscustomobject]@{Kind='file';Name='PrivateName.txt';File=$oldFile;Verdict='待复审';Time=$null}
Save-State ([pscustomobject]@{Current=2;Items=@($stale)})
$state = Sync-State
$live = $state.Items[0]
if ($live.File -ne $localFile -or $live.Verdict -ne '待复审') {throw 'state not rebound'}
if ((Move-ToCategory $stale 'keep') -like 'moved*') {throw 'stale source accepted'}
$batch=[guid]::NewGuid().ToString('N')
$score=95
$memo='test'
$Anonymous=$true
function Open-Item([string]$file) { return $file }
$preview = Open-Review $localFile
if ($preview.StartsWith($testRoot) -or $preview -match 'PrivateName' -or
    [IO.File]::ReadAllText($preview) -ne 'inside') {throw 'anonymous preview'}
if ((Move-ToCategory $live 'keep') -notlike 'moved*') {throw 'valid recheck failed'}
if ([IO.File]::ReadAllText($oldFile) -ne 'outside') {throw 'outside touched'}
Export-Review
[xml]$report=Get-Content -LiteralPath (Join-Path $testRoot "_hsu_$batch.xml") -Raw
$cell = $report.Workbook.Worksheet.Table.Row[-1].Cell[2].Data
if ($cell.Type -ne 'Number' -or $cell.InnerText -ne '95' -or $report.OuterXml -match 'PrivateName') {throw 'numeric or anonymous export'}

$lock=[IO.File]::Open($journal,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
$failed=$false
try { Invoke-Undo } catch { $failed=$true } finally { $lock.Dispose() }
if (!$failed -or (Test-Path -LiteralPath $localFile) -or !(Test-Path "$testRoot/keep/PrivateName.txt")) {throw 'undo rollback'}
if (@(Get-ActiveMoves).Count -ne 2) {throw 'lost journal item'}
[IO.File]::WriteAllText($localFile,'collision')
$hidden = Invoke-Undo *>&1 | Out-String
if ($hidden -match 'PrivateName') {throw 'anonymous conflict'}
[IO.File]::Move($localFile,(Join-Path $testRoot 'saved-collision.txt'))
$hidden = Invoke-Undo *>&1 | Out-String
if ($hidden -match 'PrivateName' -or [IO.File]::ReadAllText($localFile) -ne 'inside') {throw 'anonymous undo'}

foreach ($reserved in @('待复审','跳过','__quit__','__reset__','__reopen__','..','hsu.ps1','_review.ps1')) {
    $blocked=$false
    try { Assert-Category $reserved } catch { $blocked=$true }
    if (!$blocked) {throw 'reserved name'}
}
$answers = New-Object System.Collections.Queue
foreach ($answer in @('101','-1','0','100','q')) {$answers.Enqueue($answer)}
function Read-Host { if ($answers.Count) { $answers.Dequeue() } }
if ((Read-Score) -ne 0 -or (Read-Score) -ne 100 -or $null -ne (Read-Score) -or $null -ne (Read-Score)) {throw 'score input'}
'PASS'

