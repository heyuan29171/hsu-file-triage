<#
  Folder Triage
  ============================================================
  Open a folder full of files/documents one at a time, look at each,
  press one key, and it files it away into a category folder and
  opens the next one.

  Put this script, _review.ps1 and hsu.cmd in the folder that directly holds
  the items, then double-click hsu.cmd.

  Keys:
    1 / 2 / 3 ...   assign to category 1 / 2 / 3 ...
    Enter           assign to category 1
    s               skip (leave in place, logged only)
    r               reopen current item
    o               open current item's folder
    k               request a normal close of a verified viewer and reopen
    q               quit (progress is saved, resumes next run)
#>

[CmdletBinding()]
param(
    [string]$Path,
    [string[]]$Categories = @('好', '中', '坏'),
    [string]$Exts = 'pptx,ppt,pptm,potx,potm,doc,docx,pdf,odt,rtf,xls,xlsx,csv,odp,key,pages,jpg,jpeg,png,gif,bmp,webp,mp4,mov,mkv,mp3,wav,md,txt,html',
    [int]$Start = 0,
    [switch]$Any,
    [switch]$NoPreview,
    [switch]$Undo, [switch]$UndoLast, [switch]$RedoLast, [switch]$Review, [switch]$Anonymous,
    [switch]$ExportReview, [switch]$Recheck,
    [switch]$Portable,
    [switch]$PinConsole
)

$ErrorActionPreference = 'Stop'

try { chcp 65001 > $null } catch {}
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$root = if ($Path) { (Resolve-Path -LiteralPath $Path).Path } elseif ($PSCommandPath) { Split-Path -Parent $PSCommandPath } else { (Get-Location).Path }
if (-not [IO.Directory]::Exists($root)) { throw 'Choose a local review directory.' }
$statePath = Join-Path $root '_hsu_state.json'
$logPath = Join-Path $root '_hsu_log.csv'

$extList = @()
if (-not $Any) {
    $extList = @($Exts.Split(',') | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ } | ForEach-Object { if ($_.StartsWith('.')) { $_ } else { '.' + $_ } })
}

$sig = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public class HsuUi {
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc cb, IntPtr l);
  delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
  [DllImport("user32.dll")] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr SetActiveWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool c);
  [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
  [DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
  [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }

  public static readonly IntPtr TOPMOST = new IntPtr(-1);
  public static readonly IntPtr NOTOPMOST = new IntPtr(-2);
  const uint SWP_NOSIZE = 0x0001, SWP_NOMOVE = 0x0002, SWP_SHOWWINDOW = 0x0040;

  public static List<string> Windows(int viewerPid) {
    var res = new List<string>();
    EnumWindows((h, l) => {
      if (!IsWindowVisible(h)) return true;
      uint pid; GetWindowThreadProcessId(h, out pid);
      if (pid != viewerPid) return true;
      var t = new StringBuilder(1024); GetWindowText(h, t, 1024);
      if (t.Length == 0) return true;
      var c = new StringBuilder(256); GetClassName(h, c, 256);
      res.Add(h.ToString() + "|" + pid + "|" + c.ToString() + "|" + t.ToString().Replace("|", " "));
      return true;
    }, IntPtr.Zero);
    return res;
  }

  public static int PidOf(IntPtr h) {
    uint pid; GetWindowThreadProcessId(h, out pid); return (int)pid;
  }

  public static int WidthOf(IntPtr h) {
    RECT r; GetWindowRect(h, out r); return r.Right - r.Left;
  }

  public static void Front(IntPtr h) {
    if (h == IntPtr.Zero) return;
    uint pid; uint tid = GetWindowThreadProcessId(h, out pid);
    uint cur = GetCurrentThreadId();
    AttachThreadInput(cur, tid, true);
    ShowWindow(h, 9);
    BringWindowToTop(h);
    SetForegroundWindow(h);
    SetActiveWindow(h);
    AttachThreadInput(cur, tid, false);
  }

  public static void Place(IntPtr h, int x, int y, int w, int hgt, bool topmost) {
    if (h == IntPtr.Zero) return;
    ShowWindow(h, 9);
    SetWindowPos(h, topmost ? TOPMOST : NOTOPMOST, x, y, w, hgt, SWP_SHOWWINDOW);
  }

  public static bool Pin(IntPtr h, int x, int y) {
    if (h == IntPtr.Zero) return false;
    return SetWindowPos(h, TOPMOST, x, y, 0, 0, SWP_NOSIZE | SWP_SHOWWINDOW);
  }
}
'@
Add-Type -TypeDefinition $sig -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.Windows.Forms

$script:viewerUi = (-not [Console]::IsInputRedirected) -and (-not [Console]::IsOutputRedirected)
$script:consoleOk = $PinConsole -and $script:viewerUi


# ---------------------------------------------------------------- window helpers

function Get-Screen { [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea }

function Get-ConsoleHwnd {
    if (-not $script:consoleOk) { return [IntPtr]::Zero }
    $h = [HsuUi]::GetConsoleWindow()
    if ($h -eq [IntPtr]::Zero) { return [IntPtr]::Zero }
    $root2 = [HsuUi]::GetAncestor($h, 2)
    if ($root2 -ne [IntPtr]::Zero) { $h = $root2 }
    if ([HsuUi]::PidOf($h) -ne $PID) { return [IntPtr]::Zero }
    return $h
}

function Set-ConsoleLayout {
    $h = Get-ConsoleHwnd
    if ($h -eq [IntPtr]::Zero) { return }
    try {
        if ([Console]::BufferWidth -lt 100) { [Console]::BufferWidth = 100 }
        [Console]::WindowWidth = 96
        [Console]::WindowHeight = 22
    } catch { }
    $wa = Get-Screen
    [HsuUi]::Pin($h, $wa.Left + 12, $wa.Top + 12) | Out-Null
}

function Focus-Console {
    $h = Get-ConsoleHwnd
    if ($h -eq [IntPtr]::Zero) { return }
    [HsuUi]::Front($h)
    $wa = Get-Screen
    [HsuUi]::Pin($h, $wa.Left + 12, $wa.Top + 12) | Out-Null
}

function Get-WindowMap([int]$viewerPid) {
    $map = @{}
    foreach ($w in [HsuUi]::Windows($viewerPid)) {
        $p = $w.Split('|')
        if ($p.Length -lt 4) { continue }
        $map[[IntPtr][long]$p[0]] = @{ Pid = [int]$p[1]; Cls = $p[2]; Title = $p[3] }
    }
    return $map
}

function Place-Viewer([IntPtr]$h) {
    $wa = Get-Screen
    $cw = 0
    $ch = Get-ConsoleHwnd
    if ($ch -ne [IntPtr]::Zero) { $cw = [HsuUi]::WidthOf($ch) }
    if ($cw -le 200) { $cw = 780 }
    $x = $wa.Left + $cw + 28
    $w = $wa.Right - $x - 16
    if ($w -lt 640) {
        $x = $wa.Left + [int]($wa.Width * 0.42)
        $w = $wa.Right - $x - 16
    }
    $hgt = $wa.Height - 48
    [HsuUi]::Place($h, $x, $wa.Top + 12, $w, $hgt, $false)
}

# ---------------------------------------------------------------- open / close

function Convert-Template([string]$src, [string]$dst) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zin = [System.IO.Compression.ZipFile]::OpenRead($src)
    try {
        $zout = [System.IO.Compression.ZipFile]::Open($dst, 'Create')
        try {
            foreach ($e in $zin.Entries) {
                $ne = $zout.CreateEntry($e.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
                $os = $ne.Open()
                try {
                    $is = $e.Open()
                    try {
                        if ($e.FullName -eq '[Content_Types].xml') {
                            $sr = New-Object System.IO.StreamReader($is)
                            $xml = $sr.ReadToEnd()
                            $sr.Close()
                            $xml = $xml.Replace('presentationml.template.main+xml', 'presentationml.presentation.main+xml')
                            $xml = $xml.Replace('ms-powerpoint.template.macroEnabled.main+xml', 'ms-powerpoint.presentation.macroEnabled.main+xml')
                            $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($xml)
                            $os.Write($bytes, 0, $bytes.Length)
                        } else {
                            $is.CopyTo($os)
                        }
                    } finally { $is.Close() }
                } finally { $os.Close() }
            }
        } finally { $zout.Dispose() }
    } finally { $zin.Dispose() }
}

# Only a new, single document window belonging to the launched process is eligible.
function Find-ViewerWindow($map, [int]$viewerPid, [string]$leaf) {
    if ($viewerPid -le 0 -or $viewerPid -eq $PID -or $map.Count -ne 1) { return [IntPtr]::Zero }
    foreach ($handle in $map.Keys) {
        $info = $map[$handle]
        if ($info.Pid -ne $viewerPid -or $info.Cls -in '#32770','NUIDialog','tooltips_class32','TaskListThumbnailWnd') { continue }
        if ($info.Title -match ('^' + [regex]::Escape($leaf) + '(?:$|\s+[-—–]\s+)')) { return $handle }
    }
    return [IntPtr]::Zero
}
function Test-ViewerFile([string]$file) {
    # -Any also includes launchers and shortcuts. They may be classified, never launched.
    return [IO.Path]::GetExtension($file).ToLowerInvariant() -notin @(
        '.exe','.com','.bat','.cmd','.ps1','.psm1','.psd1','.vbs','.vbe','.js','.jse',
        '.wsf','.wsh','.hta','.msc','.msi','.msp','.scr','.cpl','.reg','.lnk','.url',
        '.scf','.pif','.application','.appref-ms','.appx','.msix','.msixbundle','.jar'
    )
}
function Open-Item([string]$file) {
    if (!$script:viewerUi -or !(Test-ViewerFile $file)) {
        Write-Warning 'Automatic preview unavailable. Review manually before classifying.'
        return [IntPtr]::Zero
    }
    $target = $file
    $ext = [IO.Path]::GetExtension($file).ToLowerInvariant()
    if ($ext -in '.potx','.potm') {
        $newExt = if ($ext -eq '.potm') { '.pptm' } else { '.pptx' }
        $candidate = Join-Path ([IO.Path]::GetTempPath()) ('hsu-view-' + [guid]::NewGuid().ToString('N') + $newExt)
        try { Convert-Template $file $candidate; $target = $candidate } catch { $target = $file }
    }
    Write-Host '        打开中…' -ForegroundColor DarkGray
    $started = [DateTime]::UtcNow
    try {
        $viewer = Start-Process -FilePath $target -PassThru -ErrorAction Stop
        if (!$viewer -or $viewer.HasExited -or $viewer.StartTime.ToUniversalTime() -lt $started) { return [IntPtr]::Zero }
        $created = $viewer.StartTime.ToUniversalTime().Ticks
        $leaf = [IO.Path]::GetFileName($target)
        $deadline = (Get-Date).AddSeconds(6)
        while ((Get-Date) -lt $deadline -and !$viewer.HasExited) {
            Start-Sleep -Milliseconds 250
            $map = Get-WindowMap $viewer.Id
            $h = Find-ViewerWindow $map $viewer.Id $leaf
            if ($h -eq [IntPtr]::Zero -or $viewer.HasExited) { continue }
            $script:ownedViewers[$h] = @{ Id=$viewer.Id; Created=$created; Leaf=$leaf; Title=$map[$h].Title }
            Place-Viewer $h
            Focus-Console
            return $h
        }
    } catch {
        Write-Warning 'Could not verify the preview window. Check the document manually.'
    }
    Focus-Console
    return [IntPtr]::Zero
}

function Close-Item([IntPtr]$h) {
    if (!$script:viewerUi -or !$script:ownedViewers.ContainsKey($h)) { return }
    $entry = $script:ownedViewers[$h]
    $script:ownedViewers.Remove($h)
    try {
        $proc = Get-Process -Id $entry.Id -ErrorAction Stop
        if ($proc.StartTime.ToUniversalTime().Ticks -ne $entry.Created) { return }
        $now = Get-WindowMap $entry.Id
        if ((Find-ViewerWindow $now $entry.Id $entry.Leaf) -ne $h -or
            $now[$h].Title -cne $entry.Title -or $proc.HasExited -or [HsuUi]::PidOf($h) -ne $entry.Id) { return }
        [void][HsuUi]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
    } catch { return }
}

function Close-AllViewers {
    foreach ($h in $script:openedHandles) { Close-Item $h }
    $script:openedHandles = @()
    Focus-Console
}

$script:ownedViewers = @{}
$script:openedHandles = @()

# ---------------------------------------------------------------- scan / state

function Test-Wanted([System.IO.FileInfo]$f) {
    if ($Any) { return $true }
    return ($extList -contains $f.Extension.ToLowerInvariant())
}

function Get-LoosePpt([string]$dir) {
    Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue |
        Where-Object { (Test-ReviewItem $_) -and (Test-Wanted $_) } |
        Sort-Object Length -Descending |
        Select-Object -First 1
}

function Load-State {
    Assert-DataFile $statePath
    if (Test-Path -LiteralPath $statePath) {
        try {
            $s = Get-Content -LiteralPath $statePath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            if (!$s -or $s.Items -isnot [array]) { throw 'Invalid save format' }
            return $s
        } catch { throw 'Cannot read _hsu_state.json. The original state has been kept. Check it before continuing.' }
    }
    return $null
}

function Save-State($s) {
    $index = if ($Recheck) { 1 } else { $s.Current }
    Assert-DataFile $statePath
    $tmp = Join-Path $root ('_hsu_state-' + [guid]::NewGuid().ToString('N') + '.tmp')
    # An absolute source path or content check is never needed to resume a review.
    $payload = [pscustomobject]@{
        Current = $index
        Items = @($s.Items | Select-Object Kind,Name,Verdict,Time)
        Buckets = @($s.Buckets | Where-Object { $_ })
    } | ConvertTo-Json -Depth 6
    $stream = [IO.File]::Open($tmp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
        $stream.Write($bytes,0,$bytes.Length)
        $stream.Flush($true)
    } finally { $stream.Dispose() }
    if ([IO.File]::Exists($statePath)) {
        [IO.File]::Replace($tmp, $statePath, [System.Management.Automation.Language.NullString]::Value)
    } else { [IO.File]::Move($tmp, $statePath) }
}

function Sync-State {
    $old = Load-State
    $buckets = @($Categories)
    foreach ($name in @($old.Buckets)) {
        if ($name) { Assert-Category $name; $buckets += $name }
    }
    foreach ($record in (Get-JournalEvents)) {
        if ($record.category) { $buckets += $record.category }
    }
    $script:reviewCategories = @($buckets | Sort-Object -Unique)
    $prevCurrent = 1
    $items = @()
    if ($old) {
        if ($old.PSObject.Properties['Current'] -and [int]$old.Current -gt 0) { $prevCurrent = [int]$old.Current }
        foreach ($it in @($old.Items)) {
            Assert-Leaf $it.Name
            $items += [pscustomobject]@{
                Kind    = if ($it.PSObject.Properties['Kind'] -and $it.Kind) { $it.Kind } else { 'dir' }
                Name    = $it.Name
                File    = $null
                Verdict = if ($it.PSObject.Properties['Verdict']) { $it.Verdict } else { $null }
                Time    = if ($it.PSObject.Properties['Time']) { $it.Time } else { $null }
            }
        }
    }
    $state = [pscustomobject]@{ Current = $prevCurrent; Items = @($items); Buckets = $script:reviewCategories }
    if ($Start -gt 0) { $state.Current = $Start }

    $known = @{}
    foreach ($it in $state.Items) {
        # A previous move may be followed by a new submission with the same name.
        if (!$it.Verdict -or $it.Verdict -in '跳过','待复审') { $known[$it.Name] = 1 }
    }

    Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
        Where-Object { (Test-ReviewItem $_) -and $_.Name -notlike '_*' -and $_.Name -notin $script:reviewCategories } |
        Sort-Object Name |
        ForEach-Object {
            if (-not $known.ContainsKey($_.Name)) {
                $f = Get-LoosePpt $_.FullName
                if ($f) {
                    $state.Items += [pscustomobject]@{ Kind = 'dir'; Name = $_.Name; File = $f.FullName; Verdict = $null; Time = $null }
                    $known[$_.Name] = 1
                }
            }
        }

    Get-ChildItem -LiteralPath $root -File -ErrorAction SilentlyContinue |
        Where-Object { (Test-ReviewItem $_) -and (Test-Wanted $_) -and -not $_.Name.StartsWith('_') -and $_.Name -notin 'hsu.ps1','hsu.cmd' -and
            ($root -ne $PSScriptRoot -or $_.Name -notin 'README.md','使用说明.txt','LICENSE') } |
        Sort-Object Name |
        ForEach-Object {
            $n = $_.Name
            if (-not $known.ContainsKey($n)) {
                $state.Items += [pscustomobject]@{ Kind = 'file'; Name = $n; File = $_.FullName; Verdict = $null; Time = $null }
                $known[$n] = 1
            }
        }

    $alive = @()
    $position = 0
    foreach ($it in @($state.Items)) {
        $position++
        if (!$it.Verdict -or $it.Verdict -eq '待复审') {
            $it.File = Get-ReviewFile $it
        }
        if ($it.Verdict -or $it.File) { $alive += $it }
        elseif (!$Start -and $position -lt $prevCurrent) { $state.Current-- }
    }
    $state.Items = @($alive)
    if (!$Start) {
        # Resume any unclassified item skipped by a stale index, including after -Start.
        for ($i=0; $i -lt $state.Items.Count -and $i + 1 -lt $state.Current; $i++) {
            if (!$state.Items[$i].Verdict) { $state.Current = $i + 1; break }
        }
        $state.Current = [Math]::Max(1, [Math]::Min($state.Current, $state.Items.Count + 1))
    }
    Save-State $state
    return $state
}

function Count-Bucket([string]$b) {
    $p = Join-Path $root $b
    if (-not (Test-Path -LiteralPath $p) -or !(Test-ReviewItem (Get-Item -LiteralPath $p -Force))) { return 0 }
    $n = @(Get-ChildItem -LiteralPath $p -Directory -ErrorAction SilentlyContinue).Count
    if ($Any) {
        $n += @(Get-ChildItem -LiteralPath $p -File -ErrorAction SilentlyContinue).Count
    } else {
        $n += @(Get-ChildItem -LiteralPath $p -File -ErrorAction SilentlyContinue | Where-Object { $extList -contains $_.Extension.ToLowerInvariant() }).Count
    }
    return $n
}

function Protect-Column([string]$text) {
    if ($text -match '^\s*[=+@-]') { return "'" + $text }
    return $text
}
function Write-Log($item, [string]$verdict, [string]$note) {
    Assert-DataFile $logPath
    $row = [pscustomobject]@{
        时间   = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        名称   = Protect-Column $item.Name
        文件   = if ($item.File) { Protect-Column ([IO.Path]::GetFileName($item.File)) } else { '' }
        分类   = Protect-Column $verdict
        备注   = $note
    }
    $csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
    $csv = @{ LiteralPath = $logPath; Encoding = $csvEncoding }
    if ($PSVersionTable.PSVersion.Major -lt 6) { $csv.NoTypeInformation = $true }
    if (Test-Path -LiteralPath $logPath) { $csv.Append = $true } else { $csv.NoClobber = $true }
    $row | Export-Csv @csv
}

function Move-Raw([string]$src, [string]$dst) {
    for ($i = 0; $i -lt 12; $i++) {
        if ([IO.File]::Exists($dst) -or [IO.Directory]::Exists($dst)) {
            $script:lastMoveError = 'Destination already exists'
            return $false
        }
        try {
            if ([System.IO.Directory]::Exists($src)) {
                [System.IO.Directory]::Move($src, $dst)
                return $true
            }
            if ([System.IO.File]::Exists($src)) {
                [System.IO.File]::Move($src, $dst)
                return $true
            }
            $script:lastMoveError = 'source vanished'
            return $false
        } catch {
            $script:lastMoveError = $_.Exception.Message
            Start-Sleep -Milliseconds 350
        }
    }
    return $false
}

function Move-ToCategory($item, [string]$cat) {
    Assert-Category $cat
    $checked = Get-ReviewFile $item
    if (!$checked -or !$item.File -or [IO.Path]::GetFullPath($item.File) -ne $checked) {
        return 'Review source changed. Restart to rescan.'
    }
    if ($cat -eq $item.Name) { return 'Source and destination must differ.' }
    Assert-DataFile $logPath
    Assert-DataFile $journal
    if ($item.ReviewStamp -and !(Test-ItemStamp @{stamp=$item.ReviewStamp} $checked)) {
        return 'File changed during review. Please re-open the current document.'
    }
    $dstDir = Join-Path $root $cat
    [void][IO.Directory]::CreateDirectory($dstDir)
    $folder = Get-Item -LiteralPath $dstDir -Force
    if (!$folder.PSIsContainer -or !(Test-ReviewItem $folder)) { throw 'Invalid destination' }

    if ($item.Kind -eq 'file') {
        $src = $checked
        if (-not (Test-Path -LiteralPath $src)) { return 'file not found' }
        $leaf = [IO.Path]::GetFileName($src)
        $final = Join-Path $dstDir $leaf
        if (Test-Path -LiteralPath $final) {
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($leaf)
            $ext = [System.IO.Path]::GetExtension($leaf)
            $n = 2
            while (Test-Path -LiteralPath (Join-Path $dstDir ("{0} ({1}){2}" -f $stem, $n, $ext))) { $n++ }
            $final = Join-Path $dstDir ("{0} ({1}){2}" -f $stem, $n, $ext)
        }
        if (Move-Raw $src $final) { return Complete-Move $item $cat $final }
        return "MOVE FAILED: $script:lastMoveError"
    }

    $src = Join-Path $root $item.Name
    if (-not (Test-Path -LiteralPath $src)) { return 'folder not found' }
    $final = Join-Path $dstDir $item.Name
    if (Test-Path -LiteralPath $final) {
        $n = 2
        while (Test-Path -LiteralPath ($final + " ($n)")) { $n++ }
        $final = $final + " ($n)"
    }
    if (Move-Raw $src $final) { return Complete-Move $item $cat $final }
    return "MOVE FAILED: $script:lastMoveError"
}
# ---------------------------------------------------------------- preview

function Show-Counter($state) {
    $c = @{}
    foreach ($cat in $Categories) { $c[$cat] = 0 }
    foreach ($it in @($state.Items)) { if ($it.Verdict -and $c.ContainsKey($it.Verdict)) { $c[$it.Verdict]++ } }
    $a = @($Categories | ForEach-Object { "$_ $($c[$_])" }) -join '  '
    $b = @($Categories | ForEach-Object { "$_ $(Count-Bucket $_)" }) -join '  '
    return "   本次：$a      累计：$b"
}

function Show-Preview($state) {
    $pool = @($state.Items) | Where-Object { $_.File -and (Test-Path -LiteralPath $_.File) }
    if ($pool.Count -eq 0) { return }
    $n = [int][Math]::Round($pool.Count / 3)
    if ($n -lt 3) { $n = [Math]::Min(3, $pool.Count) }
    if ($n -gt $pool.Count) { $n = $pool.Count }
    $sample = @($pool | Get-Random -Count $n)

    Write-Host ""
    Write-Host "=== 随机预览 $n 份（共 $($pool.Count) 份） ===" -ForegroundColor Cyan
    Write-Host "只看不打分，看完按回车换下一份；预览里打 q 提前结束。" -ForegroundColor DarkGray
    Write-Host ""

    $k = 0
    foreach ($it in $sample) {
        $k++
        Write-Host ("-" * 72) -ForegroundColor DarkGray
        Write-Host "预览 [$k/$n] $(if (!$Anonymous) { $it.Name })" -ForegroundColor Cyan
        if ((Get-ReviewFile $it) -ne $it.File) { continue }
        $h = Open-Review $it.File
        if ($h -ne [IntPtr]::Zero) { $script:openedHandles += $h }
        Focus-Console
        $a = Read-Host "        看完按回车换下一份（q 结束预览）"
        Close-AllViewers
        if ($null -ne $a -and $a.Trim() -match '^(q|quit|退出)$') { break }
    }
    Write-Host ""
    Write-Host "预览结束，开始正式分拣。" -ForegroundColor Green
    Write-Host ""
}

# ---------------------------------------------------------------- main

. (Join-Path $PSScriptRoot '_review.ps1')
$Categories = @($Categories | ForEach-Object { $_.Split(',') })
foreach ($c in $Categories) { Assert-Category $c }
if (!$Categories.Count -or @($Categories | Sort-Object -Unique).Count -ne $Categories.Count) { throw 'Specify unique categories.' }
$script:reviewCategories = @($Categories)
if (@($Undo,$UndoLast,$RedoLast,$ExportReview | Where-Object { $_ }).Count -gt 1) {
    throw 'Choose one action: -Undo, -UndoLast, -RedoLast or -ExportReview.'
}
$sessionLock = Enter-ReviewLock
try {
    if ($Undo -or $UndoLast) { Invoke-Undo; return }
    if ($RedoLast) { Invoke-RedoLast; return }
    if ($ExportReview) { Export-Review; return }

    Set-ConsoleLayout
    $state = Sync-State
    if ($Recheck) {
        $reviewNames = @{}
        $NoPreview = $true
        foreach ($it in $state.Items) {
            if ($it.Verdict -eq '待复审') { $reviewNames[$it.Name] = 1 }
        }
        $state.Current = 1
    }
    $total = @($state.Items).Count

    Write-Host ""
    Write-Host "=== HSU · 文件批量分拣 ===" -ForegroundColor Cyan
    if (!$Anonymous) { Write-Host "目录：$root" }
    if ($Recheck) { Write-Host "待复审 $($reviewNames.Count) 项" }
    else { Write-Host "待处理 $total 项，从第 $($state.Current) 项开始" }
    Write-Host ("分类：" + ($Categories -join ' / '))
    Write-Host (Show-Counter $state)
    $keyHelp = '1/2/3=分类  Enter=第一类  v=待复审  s=跳过  r/k=重开  o=文件夹  q=退出'
    Write-Host "按键：$keyHelp" -ForegroundColor DarkGray
    Write-Host ""

    if ($total -eq 0) {
        Write-Host "这个目录里没有待处理项。把脚本放进「直接装着各个条目」的目录再运行。" -ForegroundColor Yellow
        return
    }

    if (-not $NoPreview) {
        Focus-Console
        $a = Read-Host "开始前要不要先随机预览 1/3 找找感觉？(y=要 / 回车=直接开始)"
        if ($null -eq $a) { return }
        if ($a.Trim() -match '^(y|yes|是|要|好)$') { Show-Preview $state }
    }

    while ($true) {
        $idx = [int]$state.Current
        if ($idx -lt 1) { $idx = 1 }
        $item = @($state.Items)[$idx - 1]
        if (-not $item) { Write-Host "全部完成。" -ForegroundColor Green; break }
        if ($Recheck -and !$reviewNames[$item.Name]) { $state.Current++; continue }
        if (!$Recheck -and $item.Verdict) { $state.Current = $idx + 1; Save-State $state; continue }

        if ($Recheck -and (!$item.File -or !(Test-Path -LiteralPath $item.File))) {
            Write-Warning "[$idx/$total] 暂时无法打开，保留待复审状态。"
            $state.Current++
            continue
        }
        if (-not $item.File -or -not (Test-Path -LiteralPath $item.File)) {
            Write-Host "[$idx/$total] $(if (!$Anonymous) { $item.Name })  -> 没有可打开的文件，自动跳过" -ForegroundColor Yellow
            $item.Verdict = '跳过'
            $item.Time = (Get-Date).ToString('s')
            Write-Log $item '跳过' 'no file'
            $state.Current = $idx + 1
            Save-State $state
            continue
        }

        if ((Get-ReviewFile $item) -ne $item.File) {
            Write-Warning 'The selected file changed. Restart to rescan before reviewing it.'
            Save-State $state
            break
        }
        $sizeMb = [Math]::Round((Get-Item -LiteralPath $item.File).Length / 1MB, 1)
        Write-Host ("-" * 72) -ForegroundColor DarkGray
        Write-Host "[$idx/$total] $(if (!$Anonymous) { $item.Name })" -ForegroundColor Cyan
        Write-Host "        文件：$(if (!$Anonymous) { Split-Path $item.File -Leaf })   ${sizeMb} MB"
        Write-Host (Show-Counter $state)

        try {
            $stamp = Get-ItemStamp $item.File
            $item | Add-Member -MemberType NoteProperty -Name ReviewStamp -Value $stamp -Force
        } catch {
            Write-Warning 'Cannot verify this document. Close any application using it, then resume.'
            Save-State $state
            break
        }
        $handle = Open-Review $item.File
        if ($handle -ne [IntPtr]::Zero) {
            $script:openedHandles += $handle
        } else {
            Write-Host "        无法确认独立查看窗口，请手动关闭本次预览。" -ForegroundColor Yellow
        }

        $verdict = $null
        while (-not $verdict) {
            Focus-Console
            $ans = Read-Host "        分类"
            if ($null -eq $ans) { $verdict = '__quit__'; break }
            $ans = $ans.Trim()
            if ($ans -match '^(q|quit|exit|退出)$') { $verdict = '__quit__'; break }
            if ($ans -eq 'v') { $verdict = '待复审'; break }
            if ($ans -match '^(s|skip|跳过)$') { $verdict = '跳过'; break }
            if ($ans -eq '') { $verdict = $Categories[0]; break }
            if ($ans -match '^(r|reopen|重开)$') { $verdict = '__reopen__'; break }
            if ($ans -match '^(k|reset|重置)$') { $verdict = '__reset__'; break }
            if ($ans -match '^(o|open|打开)$') {
                if ($Anonymous -or !$script:viewerUi) { continue }
                Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $item.File)
                $verdict = $null
                continue
            }
            $num = 0
            if ([int]::TryParse($ans, [ref]$num) -and $num -ge 1 -and $num -le $Categories.Count) {
                $verdict = $Categories[$num - 1]
                break
            }
            $hit = $Categories | Where-Object { $ans -eq $_ }
            if ($hit) { $verdict = @($hit)[0]; break }
            Write-Host "        可用：$($Categories -join ' / ')  或 1..$($Categories.Count)" -ForegroundColor Yellow
        }

        if ($verdict -eq '__quit__') {
            Close-AllViewers
            Save-State $state
            Write-Host ""
            Write-Host "已保存进度，下次从第 $($state.Current) 项继续。" -ForegroundColor Green
            break
        }

        if ($verdict -eq '__reopen__') { Close-AllViewers; continue }

        if ($verdict -eq '__reset__') { Close-AllViewers; continue }

        Close-AllViewers

        $score = $null
        $memo = ''
        if ($Review -and $Categories -contains $verdict) {
            $score = Read-Score
            if ($null -eq $score) { Save-State $state; break }
            $memo = Read-Host 'Notes'
            if ($null -eq $memo) { Save-State $state; break }
        }
        $note = if ($Categories -contains $verdict) { Move-ToCategory $item $verdict } else { 'skipped' }
        if ($Categories -contains $verdict -and $note -notlike 'moved -> *') {
            if ($Anonymous) { $note = 'Move failed' }
            Write-Host "        移动失败：$note" -ForegroundColor Red
            Write-Host "        请手动关闭占用文件的窗口，核对原件后再选分类。" -ForegroundColor Red
            continue
        }
        $item.Verdict = $verdict
        $item.Time = (Get-Date).ToString('s')
        $state.Current = $idx + 1
        Save-State $state
        Write-Log $item $verdict $note

        Write-Host "        => $verdict   ($note)" -ForegroundColor Green
        Write-Host (Show-Counter $state)
        if ($state.Current -gt $total) {
            Write-Host ""
            Write-Host "全部 $total 项处理完成。" -ForegroundColor Green
            break
        }
    }

    Write-Host ""
    Write-Host "结果："
    foreach ($c in $Categories) { Write-Host ("  {0}\{1} 项" -f $c, (Count-Bucket $c)) }
    Write-Host "日志：_hsu_log.csv   进度：_hsu_state.json"
} finally { $sessionLock.Dispose() }
