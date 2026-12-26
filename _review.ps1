# Journal entries use leaf names relative to the working folder.
$batch = [guid]::NewGuid().ToString('N')
$journal = Join-Path $root '_hsu_moves.jsonl'
function Assert-DataFile([string]$path) {
    $entry = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
    if ($entry -and ($entry.PSIsContainer -or ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint))) {
        throw 'Invalid review metadata file. Use a regular local file.'
    }
}
function Enter-ReviewLock {
    $lockPath = Join-Path $root '_hsu_session.lock'
    Assert-DataFile $lockPath
    try {
        return [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    } catch { throw 'Review folder is busy or read-only. Close the other review session and try again.' }
}
function Assert-Leaf([string]$value) {
    if ($value.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0 -or
        $value -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') { throw 'Invalid Windows name' }
    if ([string]::IsNullOrWhiteSpace($value) -or $value -match '[\\/:*?"<>|]|[. ]$' -or $value -in '.', '..') { throw 'Invalid name' }
}
function Assert-Category([string]$category) {
    Assert-Leaf $category
    if ($category -in '待复审','跳过','__quit__','__reopen__','__reset__' -or
        $category -like '_hsu_*' -or $category -in 'hsu.ps1','hsu.cmd','_review.ps1') {
        throw 'Reserved category. Choose a different name.'
    }
}
function Test-ReviewItem($entry) {
    return ($null -ne $entry -and -not ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint))
}
function Get-ReviewFile($item) {
    # Saved absolute paths become stale when a review directory is copied.
    Assert-Leaf $item.Name
    if ($item.Name -like '_*' -or $item.Name -in 'hsu.ps1','hsu.cmd' -or $item.Name -in $script:reviewCategories) { return }
    $entry = Get-Item -LiteralPath (Join-Path $root $item.Name) -Force -ErrorAction SilentlyContinue
    if (!(Test-ReviewItem $entry)) { return }
    if ($item.Kind -eq 'file' -and !$entry.PSIsContainer -and (Test-Wanted $entry)) {
        return $entry.FullName
    }
    if ($item.Kind -eq 'dir' -and $entry.PSIsContainer) {
        return (Get-LoosePpt $entry.FullName).FullName
    }
}
function Read-Score {
    while ($true) {
        $value = Read-Host 'Score (0-100, q to quit)'
        if ($null -eq $value -or $value.Trim() -match '^(q|quit|退出)$') { return }
        if ($value.Trim() -match '^(100|[0-9]{1,2})$') { return [int]$value }
    }
}
function Get-ItemStamp([string]$path) {
    $entry = Get-Item -LiteralPath $path -Force -ErrorAction Stop
    if (!(Test-ReviewItem $entry)) { throw 'Cannot verify a link or junction.' }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        if (!$entry.PSIsContainer) {
            $stream = [IO.File]::OpenRead($entry.FullName)
            try { return 'file:' + [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
            finally { $stream.Dispose() }
        }
        $rows = New-Object Text.StringBuilder
        foreach ($child in (Get-ChildItem -LiteralPath $entry.FullName -Force -ErrorAction Stop | Sort-Object Name)) {
            $name = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($child.Name))
            [void]$rows.AppendLine($name + ':' + (Get-ItemStamp $child.FullName))
        }
        $bytes = [Text.Encoding]::UTF8.GetBytes($rows.ToString())
        return 'dir:' + [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '')
    } finally { $sha.Dispose() }
}
function Test-ItemStamp($event, [string]$path) {
    if (!$event.stamp) { return $false }
    try { return (Get-ItemStamp $path) -ceq $event.stamp } catch { return $false }
}
function Add-Event($row) {
    Assert-DataFile $journal
    $row | ConvertTo-Json -Compress | Add-Content -LiteralPath $journal -Encoding UTF8 -ErrorAction Stop
}
function Get-JournalEvents {
    Assert-DataFile $journal
    if (-not (Test-Path -LiteralPath $journal)) { return }
    $seen = @{}
    try {
        foreach ($line in (Get-Content -LiteralPath $journal -Encoding UTF8 -ErrorAction Stop)) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            $e = $line | ConvertFrom-Json -ErrorAction Stop
            if ($e.undo) {
                if (!$seen.ContainsKey($e.undo) -or $e.id) { throw 'Unexpected undo' }
                $seen.Remove($e.undo)
            } else {
                if ($e.id -notmatch '^[0-9a-f]{32}$' -or $e.batch -notmatch '^[0-9a-f]{32}$' -or
                    $seen.ContainsKey($e.id)) { throw 'Invalid operation' }
                Assert-Leaf $e.name
                Assert-Leaf $e.actual
                Assert-Category $e.category
                if ($e.name -like '_*' -or $e.name -in 'hsu.cmd','hsu.ps1' -or $e.name -eq $e.category) {
                    throw 'Reserved source'
                }
                $seen[$e.id] = $true
            }
            $e
        }
    } catch { throw 'Invalid or unavailable _hsu_moves.jsonl. Preserve the journal and inspect it before continuing.' }
}
function Get-ActiveMoves {
    $events = @(Get-JournalEvents)
    $undone = @{}
    foreach ($e in $events) { if ($e.undo) { $undone[$e.undo] = 1 } }
    $events | Where-Object { $_.id -and -not $undone.ContainsKey($_.id) }
}
function Complete-Move($item,$cat,$final) {
    $row = [ordered]@{id=[guid]::NewGuid().ToString('N'); batch=$batch; name=$item.Name
        category=$cat; actual=[IO.Path]::GetFileName($final); score=$score; memo=$memo}
    try {
        $row.stamp = Get-ItemStamp $final
        Add-Event $row
    } catch {
        if (-not (Move-Raw $final (Join-Path $root $item.Name))) { throw "Journal and rollback failed. Check the results before continuing." }
        throw 'Could not verify or record the move. The item was restored to its original location.'
    }
    return "moved -> $cat"
}
function Invoke-Undo {
    $all = @(Get-ActiveMoves)
    if (!$all.Count) { Write-Host 'No pending moves in the new journal.'; return }
    $moves = @($all | Where-Object batch -eq $all[-1].batch)
    [array]::Reverse($moves)
    if ($UndoLast) { $moves = @($moves[0]) }
    if ((Read-Host "Restore $($moves.Count) items? (y/N)") -notmatch '^(y|yes|是)$') { return }
    $saved = Load-State
    $legacy = @($moves | Where-Object { !$_.stamp })
    if ($legacy.Count -and (Read-Host "$($legacy.Count) old records have no content check. Restore these too? (y/N)") -notmatch '^(y|yes|是)$') {
        $moves = @($moves | Where-Object stamp)
    }
    foreach ($m in $moves) {
        Assert-Category $m.category
        $label = if ($Anonymous) { $m.id } else { $m.name }
        Assert-Leaf $m.actual
        Assert-Leaf $m.name
        $dir = Join-Path $root $m.category
        $src = Join-Path $dir $m.actual
        $dst = Join-Path $root $m.name
        if ((Test-Path -LiteralPath $dst) -or !(Test-Path -LiteralPath $src) -or
            !(Test-ReviewItem (Get-Item -LiteralPath $dir -Force)) -or
            !(Test-ReviewItem (Get-Item -LiteralPath $src -Force))) {
            Write-Warning "Conflict or missing item: $label"
            continue
        }
        if ($m.stamp -and !(Test-ItemStamp $m $src)) {
            Write-Warning "Contents changed or unreadable: $label"
            continue
        }
        if (!(Move-Raw $src $dst)) {
            if ($Anonymous) { Write-Warning "Restore failed: $label" } else { Write-Warning $script:lastMoveError }
            continue
        }
        try { Add-Event @{undo=$m.id} } catch {
            if (!(Move-Raw $dst $src)) { throw "Undo and rollback failed. Inspect item $label before continuing." }
            throw "Could not record undo. Rolled back item $label."
        }
        if ($saved) {
            $saved.Items = @($saved.Items | Where-Object Name -ne $m.name)
            $saved.Current = 1
            Save-State $saved
        }
        Write-Host "Restored $label"
    }
}
function Invoke-RedoLast {
    $pending = @{}
    $undone = @()
    $latestByName = @{}
    foreach ($row in (Get-JournalEvents)) {
        if ($row.undo) { $undone += $pending[$row.undo] }
        else {
            $pending[$row.id] = $row
            $latestByName[$row.name] = $row.id
        }
    }
    [array]::Reverse($undone)
    $m = $undone | Where-Object { $_.stamp -and $latestByName[$_.name] -eq $_.id } | Select-Object -First 1
    if (!$m) { Write-Host 'No verified undo to redo.'; return }
    $label = if ($Anonymous) { $m.id } else { $m.name }
    if ((Read-Host "Redo $label -> $($m.category)? (y/N)") -notmatch '^(y|yes|是)$') { return }
    $saved = Load-State
    $folder = Join-Path $root $m.category
    $from = Join-Path $root $m.name
    $to = Join-Path $folder $m.actual
    $dir = Get-Item -LiteralPath $folder -Force -ErrorAction SilentlyContinue
    if (!$dir.PSIsContainer -or !(Test-ReviewItem $dir) -or (Test-Path -LiteralPath $to) -or !(Test-ItemStamp $m $from)) {
        Write-Warning "Cannot redo, conflict or changed contents: $label"
        return
    }
    if (!(Move-Raw $from $to)) { Write-Warning "Redo failed: $label"; return }
    $score = $m.score
    $memo = $m.memo
    [void](Complete-Move $m $m.category $to)
    if ($saved) {
        $saved.Items = @($saved.Items | Where-Object Name -ne $m.name)
        $saved.Current = 1
        Save-State $saved
    }
    Write-Host "Redone $label"
}
function Export-Review {
    $target = Join-Path $root ("_hsu_" + $batch + ".xml")
    $moves = @(Get-ActiveMoves)
    $stream = [IO.File]::Open($target, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
    $xml = [Xml.XmlWriter]::Create($stream)
    $ns = 'urn:schemas-microsoft-com:office:spreadsheet'
    try {
        $xml.WriteProcessingInstruction('mso-application','progid="Excel.Sheet"')
        $xml.WriteStartElement('Workbook',$ns)
        $xml.WriteStartElement('Worksheet',$ns)
        $xml.WriteAttributeString('ss','Name',$ns,'Review')
        $xml.WriteStartElement('Table',$ns)
        function Write-Cells($values) {
            $xml.WriteStartElement('Row',$ns)
            foreach ($v in $values) {
                $xml.WriteStartElement('Cell',$ns)
                $xml.WriteStartElement('Data',$ns)
                $type = if ($v -is [int] -or $v -is [long]) { 'Number' } else { 'String' }
                $xml.WriteAttributeString('ss','Type',$ns,$type)
                $xml.WriteString([string]$v)
                $xml.WriteEndElement()
                $xml.WriteEndElement()
            }
            $xml.WriteEndElement()
        }
        Write-Cells @('Name','Category','Score','Notes','Batch')
        foreach ($m in $moves) {
            $label = if ($Anonymous) { $m.id } else { $m.name }
            $notes = if ($Anonymous) { '' } else { $m.memo }
            Write-Cells @($label,$m.category,$m.score,$notes,$m.batch)
        }
    } finally { $xml.Close(); $stream.Dispose() }
    if ($Anonymous) { Write-Host ([IO.Path]::GetFileName($target)) } else { Write-Host $target }
}
function Open-Review([string]$file) {
    if (!$Anonymous) { return Open-Item $file }
    $cache = Join-Path ([IO.Path]::GetTempPath()) ("hsu-preview-" + $batch)
    $base = [IO.Path]::GetFullPath($root).TrimEnd('\','/') + [IO.Path]::DirectorySeparatorChar
    if ([IO.Path]::GetFullPath($cache).StartsWith($base,[StringComparison]::OrdinalIgnoreCase)) {
        throw 'Preview directory must be outside the review folder.'
    }
    [void][IO.Directory]::CreateDirectory($cache)
    if (!(Test-ReviewItem (Get-Item -LiteralPath $cache -Force))) { throw 'Invalid preview folder' }
    $copy = Join-Path $cache ([guid]::NewGuid().ToString('N') + [IO.Path]::GetExtension($file))
    try { [IO.File]::Copy($file,$copy,$false) } catch { throw 'Unable to create anonymous preview.' }
    return Open-Item $copy
}
