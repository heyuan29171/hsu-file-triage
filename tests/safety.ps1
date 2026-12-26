# Only files created under the fixture root are touched. Do not invoke a real viewer.
$ErrorActionPreference = 'Stop'
$fixture = Join-Path ([IO.Path]::GetTempPath()) ('hsu-test-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($fixture)
function Read-Host { 'y' }
function Start-Process { throw 'Viewer launch forbidden in tests' }
. (Join-Path $PSScriptRoot '../hsu.ps1') -Path $fixture -Undo
function New-FixtureItem([string]$leaf,[string]$content) {
    $file = Join-Path $fixture $leaf
    [IO.File]::WriteAllText($file, $content)
    return [pscustomobject]@{Name=$leaf;Kind='file';File=$file;ReviewStamp=(Get-ItemStamp $file)}
}
function Assert-True($value, [string]$message) {
    if (!$value) { throw $message }
}
function Assert-Rejected([scriptblock]$action, [string]$message) {
    $blocked = $false
    try { & $action } catch { $blocked = $true }
    Assert-True $blocked $message
}

# Selection is a pure check; no real window enumeration or messages in these tests.
$window = [IntPtr]123
$fakeId = $PID + 10
$windows = @{}
$windows[$window] = @{Pid=$fakeId;Title='demo[1].pdf - Reader';Cls='Reader'}
Assert-True ((Find-ViewerWindow $windows $fakeId 'demo[1].pdf') -eq $window) 'verified viewer'
Assert-True ((Find-ViewerWindow $windows $fakeId 'other.pdf') -eq [IntPtr]::Zero) 'different document'
Assert-True ((Find-ViewerWindow $windows ($fakeId+1) 'demo[1].pdf') -eq [IntPtr]::Zero) 'different process'
$windows[$window].Cls = '#32770'
Assert-True ((Find-ViewerWindow $windows $fakeId 'demo[1].pdf') -eq [IntPtr]::Zero) 'dialog'
$windows[$window].Cls = 'Reader'
$windows[[IntPtr]124] = @{Pid=$fakeId;Title='another file';Cls='Reader'}
Assert-True ((Find-ViewerWindow $windows $fakeId 'demo[1].pdf') -eq [IntPtr]::Zero) 'shared viewer'
Assert-True (!(Test-ViewerFile 'launcher.cmd') -and !(Test-ViewerFile 'link.lnk')) 'launchers'
Assert-True (Test-ViewerFile 'deck.pptx') 'normal document'
Assert-True (!(Test-ReviewItem ([pscustomobject]@{Attributes=[IO.FileAttributes]::ReparsePoint}))) 'links'
Assert-True ((Protect-Column '=2+2') -eq "'=2+2") 'unsafe CSV text'
Assert-Rejected { Assert-Category 'aux.pdf' } 'device name'
Assert-Rejected { Assert-Category '..\escape' } 'parent traversal'

$guard = Enter-ReviewLock
try { Assert-Rejected { Enter-ReviewLock } 'two simultaneous sessions in one folder' }
finally { $guard.Dispose() }
$guard = Enter-ReviewLock
$guard.Dispose()

# A new file can have the same name as a previous submission.
$first = New-FixtureItem 'name[4].txt' 'first'
$score = 85
$memo = 'PrivateName and private contact'
$Anonymous = $true
$note = Move-ToCategory $first 'keep'
Assert-True ($note -like 'moved*') 'first move'
Save-State ([pscustomobject]@{Current=55;Items=@([pscustomobject]@{Name=$first.Name;Kind='file';Verdict='keep'})})
$new = New-FixtureItem 'name[4].txt' 'second'
$state = Sync-State
Assert-True (![IO.File]::ReadAllText($statePath).Contains($fixture)) 'absolute path leaked into state'
Assert-True ($state.Items.Count -eq 2 -and $state.Current -eq 2 -and $state.Items[1].File -eq $new.File) 'new job or stale cursor'
Assert-True (@($state.Items | Where-Object Name -eq 'keep').Count -eq 0) 'old bucket rescanned'
[IO.File]::WriteAllText($new.File,'changed')
Assert-True ((Move-ToCategory $new 'keep') -notlike 'moved*') 'changed after preview'
$new = New-FixtureItem 'name[4].txt' 'second'
$batch = [guid]::NewGuid().ToString('N')
Assert-True ((Move-ToCategory $new 'keep') -like 'moved*') 'second move'
$actual = Join-Path $fixture 'keep/name[4] (2).txt'
Assert-True ([IO.File]::ReadAllText($actual) -eq 'second') 'collision name'
$report = Join-Path $fixture "_hsu_$batch.xml"
$summary = Export-Review *>&1 | Out-String
$text = [IO.File]::ReadAllText($report)
Assert-True ($summary -notlike "*$fixture*" -and $text -notmatch 'name\[4\]|PrivateName|private contact') 'anonymous export'
Assert-Rejected { Export-Review } 'export overwrite'
Assert-True ([IO.File]::ReadAllText($report) -eq $text) 'prior export changed'

# Undo and redo must refuse changed content, even for the same file length.
$UndoLast = $true
[IO.File]::WriteAllText($actual,'edited')
Invoke-Undo
Assert-True ([IO.File]::Exists($actual) -and !(Test-Path -LiteralPath $new.File)) 'undo of a different file'
[IO.File]::WriteAllText($actual,'second')
Invoke-Undo
Assert-True ([IO.File]::ReadAllText($new.File) -eq 'second') 'undo'
[IO.File]::WriteAllText($new.File,'edited')
Invoke-RedoLast
Assert-True ([IO.File]::Exists($new.File) -and ![IO.File]::Exists($actual)) 'redo of a different file'
[IO.File]::WriteAllText($new.File,'second')
[IO.File]::WriteAllText($actual,'preexisting')
Invoke-RedoLast
Assert-True ([IO.File]::ReadAllText($actual) -eq 'preexisting') 'redo overwrote another file'
[IO.File]::Move($actual,(Join-Path $fixture '_conflict.txt'))
Invoke-RedoLast
Assert-True ([IO.File]::ReadAllText($actual) -eq 'second') 'redo failed'
$history = @(Get-ActiveMoves)
Assert-True ($history.Count -eq 2 -and $history[-1].score -eq 85 -and $history[-1].memo -eq $memo) 'redo lost review metadata'
Invoke-RedoLast
Assert-True (@(Get-ActiveMoves).Count -eq 2) 'duplicate redo'

# A changed nested file must prevent automated restoration of the whole folder.
$batch = [guid]::NewGuid().ToString('N')
$dir = [IO.Directory]::CreateDirectory((Join-Path $fixture 'folder')).FullName
[void][IO.Directory]::CreateDirectory((Join-Path $dir 'child'))
$file = Join-Path $dir 'selected.txt'
[IO.File]::WriteAllText($file,'selected')
[IO.File]::WriteAllText((Join-Path $dir 'child/extra.dat'),'inside')
$item = [pscustomobject]@{Kind='dir';Name='folder';File=$file}
Assert-True ((Move-ToCategory $item 'keep') -like 'moved*') 'folder move'
$nested = Join-Path $fixture 'keep/folder/child/extra.dat'
[IO.File]::WriteAllText($nested,'edited')
Invoke-Undo
Assert-True ([IO.File]::Exists($nested)) 'folder contents changed'
[IO.File]::WriteAllText($nested,'inside')
Invoke-Undo
Assert-True ([IO.File]::Exists($file)) 'folder restore'

# Broken state and invalid journal data should not be silently replaced.
[IO.File]::WriteAllText($statePath,'{"Items":')
Assert-Rejected { Sync-State } 'broken state accepted'
Assert-True ([IO.File]::ReadAllText($statePath) -eq '{"Items":') 'broken state overwritten'
[IO.File]::AppendAllText($journal,'{')
Assert-Rejected { Invoke-Undo } 'broken journal accepted'
'PASS safety'
