# Journal entries use leaf names relative to the working folder.
$batch = [guid]::NewGuid().ToString('N')
$journal = Join-Path $root '_hsu_moves.jsonl'
function Assert-Leaf([string]$value) {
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
    if ($item.Name -like '_*' -or $item.Name -in 'hsu.ps1','hsu.cmd' -or $item.Name -in $Categories) { return }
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
function Add-Event($row) {
    $row | ConvertTo-Json -Compress | Add-Content -LiteralPath $journal -Encoding UTF8 -ErrorAction Stop
}
function Get-ActiveMoves {
    if (-not (Test-Path -LiteralPath $journal)) { return }
    $events = @(Get-Content -LiteralPath $journal -Encoding UTF8 | ForEach-Object { $_ | ConvertFrom-Json })
    $undone = @{}
    foreach ($e in $events) { if ($e.undo) { $undone[$e.undo] = 1 } }
    $events | Where-Object { $_.id -and -not $undone.ContainsKey($_.id) }
}
function Complete-Move($item,$cat,$final) {
    $row = [ordered]@{id=[guid]::NewGuid().ToString('N'); batch=$batch; name=$item.Name
        category=$cat; actual=[IO.Path]::GetFileName($final); score=$score; memo=$memo}
    try { Add-Event $row } catch {
        if (-not (Move-Raw $final (Join-Path $root $item.Name))) { throw "Journal and rollback failed. Check the results before continuing." }
        throw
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
function Export-Review {
    $target = Join-Path $root ("_hsu_" + $batch + ".xml")
    $xml = [Xml.XmlWriter]::Create($target)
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
        foreach ($m in Get-ActiveMoves) {
            $label = if ($Anonymous) { $m.id } else { $m.name }
            Write-Cells @($label,$m.category,$m.score,$m.memo,$m.batch)
        }
    } finally { $xml.Close() }
    Write-Host $target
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
