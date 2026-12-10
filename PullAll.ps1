#requires -Version 5.1
<#
  Pull All
  --------
  Lists every git project under your Projects folder (grouped by sub-folder),
  lets you tick / untick them, and pulls the ticked ones in parallel.

  Which folder: the nearest folder named "Projects" above this script, so the
  script can sit in any sub-folder of it (e.g. Projects\myprojects\_pull-all).
  Projects are found up to 4 folders down (Projects\<group>\<sub>\<repo>);
  a folder that is itself a git project is not searched further. -Root and
  -MaxDepth override both.

    green  = pulled OK (updated, or already up to date)
    amber  = needs attention - nothing was changed (local changes in the way,
             branch diverged, no upstream branch, detached HEAD, ...)
    red    = failed (server unreachable / VPN, auth, repo missing, timeout)
    blue   = pulling right now

  Safety: pulls run as `git pull --ff-only`, so this app never creates merge
  commits, never rebases and never touches uncommitted work. If a branch can't
  simply fast-forward, it is left exactly as it was and shown in amber.

  Tick a folder heading to tick / untick everything in it. Un-ticked projects
  are remembered in settings.json next to this script. Click a project to see
  git's output; right-click for folder / terminal / copy path. F5 rescans.
#>
param(
    [string]$Root = '',
    [int]$MaxDepth = 4,
    [int]$Parallel = 4,
    [int]$TimeoutSec = 120
)

# The window's helper types compile only on .NET Framework, so under PowerShell 7 (pwsh) the script
# starts itself again in Windows PowerShell 5.1, as the shortcut does, and returns at once.
if ($PSVersionTable.PSEdition -eq 'Core') {
    $argLine = "-NoProfile -ExecutionPolicy Bypass -STA -File `"$PSCommandPath`""
    foreach ($k in $PSBoundParameters.Keys) { $argLine += " -$k `"$($PSBoundParameters[$k])`"" }
    # conhost --headless gives it no console window; a hidden start (-WindowStyle Hidden) would hide the form too
    Start-Process -FilePath "$env:SystemRoot\System32\conhost.exe" -ArgumentList "--headless powershell.exe $argLine"
    return
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
if (-not ('PullAll.Native' -as [type])) {
    Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
namespace PullAll {
    public static class Native {
        [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
        [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] public static extern int SetWindowTheme(IntPtr hwnd, string app, string idList);
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);

        // Per-window taskbar properties, so "Pin to taskbar" on the running window pins
        // this app (relaunch command + name + icon) instead of powershell.exe.
        [StructLayout(LayoutKind.Sequential, Pack = 4)] struct PROPERTYKEY { public Guid fmtid; public uint pid; }
        [StructLayout(LayoutKind.Explicit, Size = 16)] struct PROPVARIANT { [FieldOffset(0)] public ushort vt; [FieldOffset(8)] public IntPtr p; }
        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IPropertyStore {
            void GetCount(out uint c); void GetAt(uint i, out PROPERTYKEY k);
            void GetValue(ref PROPERTYKEY k, out PROPVARIANT v); void SetValue(ref PROPERTYKEY k, ref PROPVARIANT v); void Commit();
        }
        [DllImport("shell32.dll")] static extern int SHGetPropertyStoreForWindow(IntPtr hwnd, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IPropertyStore store);
        static void SetString(IPropertyStore store, uint pid, string value) {
            PROPERTYKEY key = new PROPERTYKEY { fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), pid = pid };
            PROPVARIANT v = new PROPVARIANT { vt = 31, p = Marshal.StringToCoTaskMemUni(value) };
            try { store.SetValue(ref key, ref v); } finally { Marshal.FreeCoTaskMem(v.p); }
        }
        public static void SetWindowAppProps(IntPtr hwnd, string appId, string relaunchCommand, string displayName, string iconPath) {
            Guid iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
            IPropertyStore store;
            if (SHGetPropertyStoreForWindow(hwnd, ref iid, out store) != 0 || store == null) return;
            SetString(store, 5, appId);             // System.AppUserModel.ID
            SetString(store, 2, relaunchCommand);   // System.AppUserModel.RelaunchCommand
            SetString(store, 4, displayName);       // System.AppUserModel.RelaunchDisplayNameResource
            SetString(store, 3, iconPath);          // System.AppUserModel.RelaunchIconResource
            store.Commit();
            Marshal.ReleaseComObject(store);
        }
    }
    public class DarkMenuColors : ProfessionalColorTable {
        static readonly Color Bg = Color.FromArgb(43, 45, 49), Hover = Color.FromArgb(60, 63, 69), Edge = Color.FromArgb(68, 70, 76);
        public override Color ToolStripDropDownBackground { get { return Bg; } }
        public override Color ImageMarginGradientBegin { get { return Bg; } }
        public override Color ImageMarginGradientMiddle { get { return Bg; } }
        public override Color ImageMarginGradientEnd { get { return Bg; } }
        public override Color MenuBorder { get { return Edge; } }
        public override Color MenuItemBorder { get { return Hover; } }
        public override Color MenuItemSelected { get { return Hover; } }
    }
}
'@
}
[void][PullAll.Native]::SetProcessDPIAware()
# Own taskbar identity (matches the "Pull All" shortcut), so the window gets this
# app's icon and groups with the pinned shortcut instead of with PowerShell.
[void][PullAll.Native]::SetCurrentProcessExplicitAppUserModelID('PullAll.GitProjects')
[System.Windows.Forms.Application]::EnableVisualStyles()

# Non-ASCII characters are built from code points so the file stays plain ASCII
# (Windows PowerShell 5.1 misreads UTF-8 scripts without a BOM).
$Dot = [string][char]0x25CF
$Sep = ' ' + [char]0x00B7 + ' '
$Ell = [string][char]0x2026

# The folder to scan: the nearest ancestor named "Projects", else the folder above this script's.
function Resolve-Root([string]$Start) {
    $d = [System.IO.DirectoryInfo]::new($Start)
    while ($d) {
        if ($d.Name -eq 'Projects') { return $d.FullName }
        $d = $d.Parent
    }
    Split-Path -Parent $Start
}
if (-not $Root) { $Root = Resolve-Root $PSScriptRoot }
$Root = [System.IO.Path]::GetFullPath($Root).TrimEnd('\')
$SettingsPath = Join-Path $PSScriptRoot 'settings.json'
$GitExe = (Get-Command git.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source
if (-not $GitExe) {
    [void][System.Windows.Forms.MessageBox]::Show('Git was not found on PATH.', 'Pull All', 'OK', 'Error')
    return
}
if (-not [System.IO.Directory]::Exists($Root)) {
    [void][System.Windows.Forms.MessageBox]::Show("Folder not found:`n$Root", 'Pull All', 'OK', 'Error')
    return
}

function Rgb([int]$r, [int]$g, [int]$b) { [System.Drawing.Color]::FromArgb($r, $g, $b) }
$Palette = @{
    # surfaces
    bg        = Rgb 30 31 34
    surface   = Rgb 38 40 44
    groupBg   = Rgb 33 35 38
    headerBg  = Rgb 43 45 49
    outputBg  = Rgb 24 25 28
    border    = Rgb 58 60 66
    selection = Rgb 44 58 84
    button    = Rgb 49 51 56
    buttonHov = Rgb 60 63 69
    buttonDn  = Rgb 70 73 80
    accent    = Rgb 53 116 240
    accentHov = Rgb 76 134 245
    accentDn  = Rgb 42 95 208
    # text
    text      = Rgb 230 232 235
    muted     = Rgb 154 160 166
    output    = Rgb 201 205 210
    groupText = Rgb 138 180 248
    # status
    idle      = Rgb 128 134 142
    running   = Rgb 110 168 255
    ok        = Rgb 87 199 133
    warn      = Rgb 245 181 68
    error     = Rgb 242 118 107
}

# ---------------------------------------------------------------------------
# Worker: runs in a background runspace, one per project. Returns one object.
# ---------------------------------------------------------------------------
$Worker = {
    param([string]$Path, [string]$GitExe, [int]$TimeoutSec)

    $Sep = ' ' + [char]0x00B7 + ' '
    $log = New-Object System.Text.StringBuilder

    function Invoke-Git([string[]]$GitArgs, [int]$Timeout = 30, [switch]$Quiet) {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $GitExe
        $psi.Arguments = $GitArgs -join ' '
        $psi.WorkingDirectory = $Path
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardInput = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.EnvironmentVariables['GIT_TERMINAL_PROMPT'] = '0'   # never hang on a hidden prompt
        $psi.EnvironmentVariables['LC_ALL'] = 'C'                # English messages, so we can classify them
        $p = [System.Diagnostics.Process]::Start($psi)
        $p.StandardInput.Close()
        $outTask = $p.StandardOutput.ReadToEndAsync()
        $errTask = $p.StandardError.ReadToEndAsync()
        if ($p.WaitForExit($Timeout * 1000)) {
            $p.WaitForExit()
            $res = [pscustomobject]@{ Code = $p.ExitCode; Out = $outTask.Result.Trim(); Err = $errTask.Result.Trim(); TimedOut = $false }
        } else {
            & taskkill.exe /T /F /PID $p.Id 2>&1 | Out-Null     # also kills ssh.exe children
            $res = [pscustomobject]@{ Code = -1; Out = ''; Err = "Timed out after $Timeout seconds."; TimedOut = $true }
        }
        if (-not $Quiet) {
            [void]$log.AppendLine("> git $($GitArgs -join ' ')")
            if ($res.Out) { [void]$log.AppendLine($res.Out) }
            if ($res.Err) { [void]$log.AppendLine($res.Err) }
            [void]$log.AppendLine()
        }
        $res
    }
    function Plural([int]$n, [string]$word) { if ($n -eq 1) { "1 $word" } else { "$n ${word}s" } }
    function Done([string]$State, [string]$Label, [string]$Message, [string]$Branch) {
        [pscustomobject]@{ State = $State; Label = $Label; Message = $Message; Branch = $Branch; Log = $log.ToString().TrimEnd() }
    }

    $inside = Invoke-Git @('rev-parse', '--is-inside-work-tree') -Quiet
    if ($inside.Code -ne 0 -or $inside.Out -ne 'true') {
        return (Done 'error' 'Failed' 'Not a git working tree' '')
    }

    $sym = Invoke-Git @('symbolic-ref', '--short', '-q', 'HEAD') -Quiet
    if ($sym.Code -ne 0) {
        $sha = (Invoke-Git @('rev-parse', '--short', 'HEAD') -Quiet).Out
        return (Done 'warn' 'Needs attention' 'Detached HEAD (not on a branch) - check out a branch to pull' "detached @ $sha")
    }
    $branch = $sym.Out

    $up = Invoke-Git @('rev-parse', '--abbrev-ref', '--symbolic-full-name', '@{u}') -Quiet
    if ($up.Code -ne 0) {
        $remotes = Invoke-Git @('remote') -Quiet
        if (-not $remotes.Out) { return (Done 'warn' 'Needs attention' 'No remote configured - nothing to pull from' $branch) }
        return (Done 'warn' 'Needs attention' "Branch '$branch' has no upstream - push it with: git push -u origin $branch" $branch)
    }
    $upstream = $up.Out

    $before = (Invoke-Git @('rev-parse', '-q', '--verify', 'HEAD') -Quiet).Out
    $pull = Invoke-Git @('pull', '--ff-only', '--no-rebase') -Timeout $TimeoutSec

    if ($pull.Code -eq 0) {
        $after = (Invoke-Git @('rev-parse', '-q', '--verify', 'HEAD') -Quiet).Out
        $notes = @()
        if ($before -and $after -and $before -ne $after) {
            $label = 'Updated'
            $n = [int](Invoke-Git @('rev-list', '--count', "$before..$after") -Quiet).Out
            $stat = (Invoke-Git @('diff', '--shortstat', $before, $after) -Quiet).Out
            $files = if ($stat -match '(\d+) files? changed') { [int]$Matches[1] } else { 0 }
            $notes += "Pulled $(Plural $n 'commit'), $(Plural $files 'file') changed"
        } elseif (-not $before -and $after) {
            $label = 'Updated'
            $notes += 'Pulled the first commits'
        } else {
            $label = 'Up to date'
            $notes += 'Already up to date'
        }
        $ahead = (Invoke-Git @('rev-list', '--count', "$upstream..HEAD") -Quiet).Out
        if ($ahead -match '^\d+$' -and [int]$ahead -gt 0) { $notes += "$(Plural ([int]$ahead) 'local commit') not pushed" }
        $dirty = @(((Invoke-Git @('status', '--porcelain') -Quiet).Out -split "`n") | Where-Object { $_.Trim() }).Count
        if ($dirty -gt 0) { $notes += "$(Plural $dirty 'uncommitted file') left untouched" }
        return (Done 'ok' $label ($notes -join $Sep) $branch)
    }

    if ($pull.TimedOut) {
        return (Done 'error' 'Failed' "Timed out after $TimeoutSec s - waiting for a password, or the network is down?" $branch)
    }

    $text = "$($pull.Err)`n$($pull.Out)"
    $rules = @(
        @('warn',  'Not possible to fast-forward|have diverged|divergent|non-fast-forward', "Diverged from $upstream - merge or rebase it yourself"),
        @('warn',  'would be overwritten|commit your changes or stash|Please move or remove them', 'Your local changes conflict with incoming ones - commit or stash first'),
        @('warn',  'CONFLICT|unmerged|not concluded your merge|in the middle of|rebase-merge|rebase-apply|cherry-pick', 'Unfinished merge / rebase or conflicts - resolve them first'),
        @('warn',  "couldn't find remote ref|no such ref was fetched", "Upstream $upstream no longer exists on the remote"),
        @('warn',  'index\.lock|Another git process', 'Another git process is using this repo (index.lock)'),
        @('error', 'Permission denied|Authentication failed|Host key verification failed|publickey|could not read Username|could not read Password|Access denied|HTTP 403', 'Authentication failed - check your SSH key / credentials'),
        @('error', 'Could not resolve host|Could not resolve hostname|timed out|Connection refused|Network is unreachable|No route to host|Failed to connect|Connection reset', "Couldn't reach the server - network or VPN?"),
        @('error', 'Repository not found|does not appear to be a git repository|not found', 'Remote repository not found')
    )
    foreach ($r in $rules) {
        if ($text -match $r[1]) {
            $label = if ($r[0] -eq 'warn') { 'Needs attention' } else { 'Failed' }
            return (Done $r[0] $label $r[2] $branch)
        }
    }
    $lines = $text -split "`r?`n" | Where-Object { $_.Trim() }
    $first = $lines | Where-Object { $_ -match '^(fatal|error):' } | Select-Object -First 1
    if (-not $first) { $first = $lines | Select-Object -First 1 }
    if (-not $first) { $first = "git exited with code $($pull.Code)" }
    return (Done 'error' 'Failed' ($first -replace '^(fatal|error):\s*', '') $branch)
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
$Scale = 1.0
try { $g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $Scale = $g.DpiX / 96.0; $g.Dispose() } catch { }
function Px([double]$v) { [int][Math]::Round($v * $Scale) }

$SkipDirs = @('node_modules', 'venv', 'env', '__pycache__', 'dist', 'build', 'bin', 'obj', 'target', 'vendor')
function Find-GitRepos([string]$Dir, [int]$Depth) {
    $children = @()
    try { $children = [System.IO.Directory]::GetDirectories($Dir) } catch { return }
    foreach ($c in $children) {
        $name = [System.IO.Path]::GetFileName($c)
        if ($name.StartsWith('.') -or $SkipDirs -contains $name -or $c -eq $PSScriptRoot) { continue }
        $dotGit = Join-Path $c '.git'
        if ([System.IO.Directory]::Exists($dotGit) -or [System.IO.File]::Exists($dotGit)) { $c }
        elseif ($Depth -gt 1) { Find-GitRepos $c ($Depth - 1) }
    }
}

# Branch + last fetch time straight from .git, without running git (instant).
function Get-QuickInfo([string]$Path) {
    $gitDir = Join-Path $Path '.git'
    try {
        if ([System.IO.File]::Exists($gitDir)) {
            $line = ([System.IO.File]::ReadAllLines($gitDir)[0]) -replace '^gitdir:\s*', ''
            $gitDir = if ([System.IO.Path]::IsPathRooted($line)) { $line } else { Join-Path $Path $line }
        }
        $branch = ''
        $headFile = Join-Path $gitDir 'HEAD'
        if ([System.IO.File]::Exists($headFile)) {
            $h = [System.IO.File]::ReadAllLines($headFile)[0].Trim()
            $branch = if ($h -match '^ref:\s*refs/heads/(.+)$') { $Matches[1] } else { 'detached @ ' + $h.Substring(0, [Math]::Min(7, $h.Length)) }
        }
        $fetchHead = Join-Path $gitDir 'FETCH_HEAD'
        $fetched = if ([System.IO.File]::Exists($fetchHead)) { [System.IO.File]::GetLastWriteTime($fetchHead) } else { $null }
        [pscustomobject]@{ Branch = $branch; LastFetch = $fetched }
    } catch {
        [pscustomobject]@{ Branch = '?'; LastFetch = $null }
    }
}

function Format-Ago($t) {
    if (-not $t) { return 'Never fetched' }
    $d = (Get-Date) - $t
    if ($d.TotalMinutes -lt 1) { return 'Last fetched just now' }
    if ($d.TotalHours -lt 1) { return "Last fetched $([Math]::Floor($d.TotalMinutes)) min ago" }
    if ($d.TotalDays -lt 1) { return "Last fetched $([Math]::Floor($d.TotalHours)) h ago" }
    $n = [Math]::Floor($d.TotalDays)
    if ($n -eq 1) { 'Last fetched yesterday' } else { "Last fetched $n days ago" }
}

function Read-Settings {
    $unchecked = @()
    if (Test-Path $SettingsPath) {
        try { $j = Get-Content $SettingsPath -Raw | ConvertFrom-Json; if ($j.Unchecked) { $unchecked = @($j.Unchecked) } } catch { }
    }
    , $unchecked
}

function Save-Settings {
    $unchecked = @(Get-ProjectRows | Where-Object { -not (Test-Checked $_) } | ForEach-Object { $_.Tag.Rel })
    try { ConvertTo-Json @{ Unchecked = $unchecked } | Set-Content -Path $SettingsPath -Encoding UTF8 } catch { }
}

# --- grid rows: project rows + folder heading rows --------------------------
# Columns: 0 = checkbox, 1 = project, 2 = status, 3 = branch, 4 = details
function Get-ProjectRows { foreach ($r in $Grid.Rows) { if (-not $r.Tag.IsGroup) { $r } } }
function Test-Checked($Row) { $v = $Row.Cells[0].Value; ($v -is [bool]) -and $v }
function Get-CheckedRows { foreach ($r in Get-ProjectRows) { if (Test-Checked $r) { $r } } }
function Get-SelectedRow { if ($Grid.SelectedRows.Count) { $Grid.SelectedRows[0] } }

function Sync-GroupChecks {
    foreach ($g in $Grid.Rows) {
        if (-not $g.Tag.IsGroup) { continue }
        $kids = @(Get-ProjectRows | Where-Object { $_.Tag.Group -eq $g.Tag.Name })
        $on = @($kids | Where-Object { Test-Checked $_ }).Count
        $g.Cells[0].Value = if ($on -eq 0) { $false } elseif ($on -eq $kids.Count) { $true } else { 'partial' }
    }
}

function Switch-Check($Row) {
    if ($script:Busy -or -not $Row) { return }
    $new = -not (Test-Checked $Row)
    if ($Row.Tag.IsGroup) {
        foreach ($r in Get-ProjectRows) { if ($r.Tag.Group -eq $Row.Tag.Name) { $r.Cells[0].Value = $new } }
    } else {
        $Row.Cells[0].Value = $new
    }
    Sync-GroupChecks
    Update-PullButton
}

function Set-AllChecks([bool]$On) {
    foreach ($r in Get-ProjectRows) { $r.Cells[0].Value = $On }
    Sync-GroupChecks
    Update-PullButton
}

function Set-Status($Row, [string]$State, [string]$Label, $Message) {
    $Row.Tag.State = $State
    $c = $Row.Cells[2]
    $c.Value = "$Dot  $Label"
    $c.Style.ForeColor = $Palette[$State]
    $c.Style.SelectionForeColor = $Palette[$State]
    if ($null -ne $Message) {
        $d = $Row.Cells[4]
        $d.Value = $Message
        $d.Style.ForeColor = if ($State -eq 'idle') { $Palette.muted } else { $Palette.text }
        $d.Style.SelectionForeColor = $d.Style.ForeColor
    }
}

function Show-Details {
    $row = Get-SelectedRow
    if (-not $row) {
        $Details.Text = if ($Grid.Rows.Count) { 'Click a project to see its git output here.' } else { "No git projects found under $Root" }
        return
    }
    $t = $row.Tag
    if ($t.IsGroup) {
        $Details.Text = ("$($t.Path)`n`nFolder with $($t.Count) project(s). Tick the box on this heading to select or deselect all of them.") -replace "`r?`n", "`r`n"
        return
    }
    $body = if ($t.Log) { $t.Log } else { 'No output yet - pull this project to see what git says here.' }
    $Details.Text = ("$($t.Path)`n`n$body") -replace "`r?`n", "`r`n"
}

function Update-PullButton {
    $all = @(Get-ProjectRows).Count
    $n = @(Get-CheckedRows).Count
    $PullBtn.Text = if ($n -gt 0) { "Pull selected ($n)" } else { 'Pull selected' }
    $PullBtn.Enabled = (-not $script:Busy) -and $n -gt 0
    $PullBtn.BackColor = if ($PullBtn.Enabled) { $Palette.accent } else { $Palette.button }
    $CountLabel.Text = "$all projects$Sep$n selected"
}

function Set-Busy([bool]$On) {
    $script:Busy = $On
    foreach ($b in @($SelAllBtn, $SelNoneBtn, $RefreshBtn)) { $b.Enabled = -not $On }
    $Form.Cursor = if ($On) { [System.Windows.Forms.Cursors]::AppStarting } else { [System.Windows.Forms.Cursors]::Default }
    Update-PullButton
}

function Clear-GridSelection {
    $Grid.ClearSelection()
    $Grid.CurrentCell = $null
    Show-Details
}

function Update-ProjectList {
    $unchecked = Read-Settings
    $Grid.SuspendLayout()
    $Grid.Rows.Clear()
    $groups = [ordered]@{}
    foreach ($p in @(Find-GitRepos $Root $MaxDepth | Sort-Object)) {
        $rel = $p.Substring($Root.Length + 1)
        $parts = $rel -split '\\', 2
        if ($parts.Count -eq 2) { $gName = $parts[0]; $name = $parts[1] } else { $gName = '(top level)'; $name = $rel }
        if (-not $groups.Contains($gName)) { $groups[$gName] = New-Object System.Collections.ArrayList }
        [void]$groups[$gName].Add([pscustomobject]@{ Path = $p; Rel = $rel; Name = $name })
    }
    foreach ($gName in $groups.Keys) {
        $items = $groups[$gName]
        $g = $Grid.Rows[$Grid.Rows.Add()]
        $gPath = if ($gName -eq '(top level)') { $Root } else { Join-Path $Root $gName }
        $g.Tag = [pscustomobject]@{ IsGroup = $true; Name = $gName; Path = $gPath; Count = $items.Count }
        $g.Height = Px 30
        $g.DefaultCellStyle.BackColor = $Palette.groupBg
        $g.DefaultCellStyle.SelectionBackColor = $Palette.groupBg
        $g.DefaultCellStyle.ForeColor = $Palette.groupText
        $g.DefaultCellStyle.SelectionForeColor = $Palette.groupText
        $g.DefaultCellStyle.Font = $GroupFont
        $g.Cells[1].Value = $gName
        $g.Cells[4].Value = if ($items.Count -eq 1) { '1 project' } else { "$($items.Count) projects" }
        $g.Cells[4].Style.ForeColor = $Palette.muted
        $g.Cells[4].Style.SelectionForeColor = $Palette.muted
        $g.Cells[4].Style.Font = $Grid.DefaultCellStyle.Font
        foreach ($it in $items) {
            $info = Get-QuickInfo $it.Path
            $r = $Grid.Rows[$Grid.Rows.Add()]
            $r.Tag = [pscustomobject]@{ IsGroup = $false; Path = $it.Path; Rel = $it.Rel; Group = $gName; State = 'idle'; Log = '' }
            $r.Cells[0].Value = -not ($unchecked -contains $it.Rel)
            $r.Cells[1].Value = $it.Name
            $r.Cells[1].ToolTipText = $it.Path
            $r.Cells[3].Value = $info.Branch
            Set-Status $r 'idle' 'Ready' (Format-Ago $info.LastFetch)
        }
    }
    Sync-GroupChecks
    $Grid.ResumeLayout()
    foreach ($l in $SummaryLabels) { $l.Visible = $false }
    $ProgressLabel.Text = ''
    Clear-GridSelection
    Update-PullButton
}

function Start-Pull {
    $targets = @(Get-CheckedRows)
    if ($targets.Count -eq 0) { return }
    Save-Settings
    Set-Busy $true
    foreach ($r in Get-ProjectRows) {
        if (-not (Test-Checked $r)) { Set-Status $r 'idle' 'Not selected' '' }
    }
    foreach ($l in $SummaryLabels) { $l.Visible = $false }
    $script:Jobs = New-Object System.Collections.ArrayList
    $script:StartTime = Get-Date
    foreach ($row in $targets) {
        $row.Tag.Log = ''
        Set-Status $row 'running' "Pulling$Ell" ''
        $ps = [powershell]::Create()
        $ps.RunspacePool = $Pool
        [void]$ps.AddScript($Worker).AddArgument($row.Tag.Path).AddArgument($GitExe).AddArgument($TimeoutSec)
        [void]$script:Jobs.Add([pscustomobject]@{ PS = $ps; Handle = $ps.BeginInvoke(); Row = $row; Done = $false })
    }
    Show-Details
    $ProgressLabel.Text = "Pulling$Ell  0 of $($targets.Count) done"
    $Timer.Start()
}

function Complete-Jobs {
    foreach ($j in $script:Jobs) {
        if ($j.Done -or -not $j.Handle.IsCompleted) { continue }
        $j.Done = $true
        try {
            $r = $j.PS.EndInvoke($j.Handle) | Select-Object -Last 1
            if ($null -eq $r -or -not $r.State) {
                $err = $j.PS.Streams.Error | Select-Object -First 1
                $msg = if ($err) { "$err" } else { 'worker returned nothing' }
                Set-Status $j.Row 'error' 'Failed' "Internal error: $msg"
            } else {
                if ($r.Branch) { $j.Row.Cells[3].Value = $r.Branch }
                $j.Row.Tag.Log = $r.Log
                Set-Status $j.Row $r.State $r.Label $r.Message
            }
        } catch {
            Set-Status $j.Row 'error' 'Failed' "Internal error: $($_.Exception.Message)"
        } finally {
            $j.PS.Dispose()
        }
        if ($j.Row.Selected) { Show-Details }
    }
    $done = @($script:Jobs | Where-Object { $_.Done }).Count
    $total = $script:Jobs.Count
    if ($done -lt $total) {
        $ProgressLabel.Text = "Pulling$Ell  $done of $total done"
        return
    }
    $Timer.Stop()
    $states = @($script:Jobs | ForEach-Object { $_.Row.Tag.State })
    $SumOk.Text   = "$Dot $(@($states | Where-Object { $_ -eq 'ok' }).Count) succeeded"
    $SumWarn.Text = "$Dot $(@($states | Where-Object { $_ -eq 'warn' }).Count) need attention"
    $SumErr.Text  = "$Dot $(@($states | Where-Object { $_ -eq 'error' }).Count) failed"
    foreach ($l in $SummaryLabels) { $l.Visible = $true }
    $ProgressLabel.Text = "Done in $([Math]::Round(((Get-Date) - $script:StartTime).TotalSeconds, 1)) s"
    Set-Busy $false
}

function New-RoundRect([System.Drawing.RectangleF]$R, [float]$Radius) {
    $d = $Radius * 2
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddArc($R.X, $R.Y, $d, $d, 180, 90)
    $path.AddArc($R.Right - $d, $R.Y, $d, $d, 270, 90)
    $path.AddArc($R.Right - $d, $R.Bottom - $d, $d, $d, 0, 90)
    $path.AddArc($R.X, $R.Bottom - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    $path
}

# Custom-drawn checkbox: filled accent box with a tick, a dash for "some", or an outline.
function Draw-CheckBox([System.Drawing.Graphics]$G, [System.Drawing.Rectangle]$Cell, $Value) {
    $size = [float](Px 16)
    $x = $Cell.X + ($Cell.Width - $size) / 2
    $y = $Cell.Y + ($Cell.Height - $size) / 2
    $box = [System.Drawing.RectangleF]::new($x, $y, $size, $size)
    $G.SmoothingMode = 'AntiAlias'
    $path = New-RoundRect $box ([float](Px 3))
    $isOn = ($Value -is [bool]) -and $Value
    if ($isOn -or $Value -eq 'partial') {
        $brush = New-Object System.Drawing.SolidBrush($Palette.accent)
        $G.FillPath($brush, $path); $brush.Dispose()
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [float](Px 2))
        $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'
        if ($isOn) {
            $pts = [System.Drawing.PointF[]]@(
                [System.Drawing.PointF]::new($x + $size * 0.24, $y + $size * 0.52),
                [System.Drawing.PointF]::new($x + $size * 0.43, $y + $size * 0.70),
                [System.Drawing.PointF]::new($x + $size * 0.77, $y + $size * 0.31))
            $G.DrawLines($pen, $pts)
        } else {
            $G.DrawLine($pen, $x + $size * 0.28, $y + $size * 0.5, $x + $size * 0.72, $y + $size * 0.5)
        }
        $pen.Dispose()
    } else {
        $pen = New-Object System.Drawing.Pen($Palette.muted, [float](Px 1.5))
        $G.DrawPath($pen, $path); $pen.Dispose()
    }
    $path.Dispose()
}

function Set-DarkTheme([System.Windows.Forms.Control]$C) {
    try { [void][PullAll.Native]::SetWindowTheme($C.Handle, 'DarkMode_Explorer', $null) } catch { }
}

# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------
$script:Busy = $false
$script:Jobs = New-Object System.Collections.ArrayList

$UiFont = [System.Drawing.Font]::new('Segoe UI', 9.75)
$GroupFont = [System.Drawing.Font]::new('Segoe UI Semibold', 9.75)

$Form = New-Object System.Windows.Forms.Form
$Form.Text = 'Pull All'
$Form.Font = $UiFont
$Form.AutoScaleMode = 'None'
$Form.StartPosition = 'CenterScreen'
$Form.Size = [System.Drawing.Size]::new((Px 1000), (Px 700))
$Form.MinimumSize = [System.Drawing.Size]::new((Px 720), (Px 440))
$Form.BackColor = $Palette.bg
$Form.ForeColor = $Palette.text
$Form.KeyPreview = $true
try {
    $IconPath = Join-Path $PSScriptRoot 'PullAll.ico'
    $Form.Icon = if (Test-Path $IconPath) { [System.Drawing.Icon]::new($IconPath) } else { [System.Drawing.Icon]::ExtractAssociatedIcon($GitExe) }
} catch { }

$Layout = New-Object System.Windows.Forms.TableLayoutPanel
$Layout.Dock = 'Fill'
$Layout.ColumnCount = 1
$Layout.RowCount = 4
$Layout.Padding = [System.Windows.Forms.Padding]::new((Px 16))
[void]$Layout.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Percent', 100))
[void]$Layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('AutoSize'))
[void]$Layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Percent', 100))
[void]$Layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('Absolute', (Px 140)))
[void]$Layout.RowStyles.Add([System.Windows.Forms.RowStyle]::new('AutoSize'))
$Form.Controls.Add($Layout)

function New-Label([string]$Text, $Font, $Color) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.AutoSize = $true
    if ($Font) { $l.Font = $Font }
    if ($Color) { $l.ForeColor = $Color }
    $l.Margin = [System.Windows.Forms.Padding]::new(0, 0, (Px 14), 0)
    $l
}
function New-Button([string]$Text) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.AutoSize = $true
    $b.FlatStyle = 'Flat'
    $b.BackColor = $Palette.button
    $b.ForeColor = $Palette.text
    $b.FlatAppearance.BorderColor = $Palette.border
    $b.FlatAppearance.MouseOverBackColor = $Palette.buttonHov
    $b.FlatAppearance.MouseDownBackColor = $Palette.buttonDn
    $b.Padding = [System.Windows.Forms.Padding]::new((Px 10), (Px 3), (Px 10), (Px 3))
    $b.Margin = [System.Windows.Forms.Padding]::new((Px 8), 0, 0, 0)
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b
}

# Header: title + path on the left, list buttons on the right
$Header = New-Object System.Windows.Forms.TableLayoutPanel
$Header.Dock = 'Fill'
$Header.AutoSize = $true
$Header.ColumnCount = 2
$Header.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, (Px 12))
[void]$Header.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Percent', 100))
[void]$Header.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('AutoSize'))

$TitleBox = New-Object System.Windows.Forms.FlowLayoutPanel
$TitleBox.FlowDirection = 'TopDown'
$TitleBox.AutoSize = $true
$TitleBox.WrapContents = $false
$TitleBox.Margin = [System.Windows.Forms.Padding]::new(0)
$TitleBox.Controls.Add((New-Label 'Projects' ([System.Drawing.Font]::new('Segoe UI Semibold', 15)) $Palette.text))
$PathRow = New-Object System.Windows.Forms.FlowLayoutPanel
$PathRow.AutoSize = $true
$PathRow.WrapContents = $false
$PathRow.Margin = [System.Windows.Forms.Padding]::new(0, (Px 2), 0, 0)
$PathRow.Controls.Add((New-Label $Root $null $Palette.muted))
$CountLabel = New-Label '' $null $Palette.muted
$PathRow.Controls.Add($CountLabel)
$TitleBox.Controls.Add($PathRow)
$Header.Controls.Add($TitleBox, 0, 0)

$Buttons = New-Object System.Windows.Forms.FlowLayoutPanel
$Buttons.AutoSize = $true
$Buttons.WrapContents = $false
$Buttons.Anchor = 'Right, Bottom'
$Buttons.Margin = [System.Windows.Forms.Padding]::new(0)
$SelAllBtn = New-Button 'Select all'
$SelNoneBtn = New-Button 'Select none'
$RefreshBtn = New-Button 'Refresh'
$Buttons.Controls.AddRange(@($SelAllBtn, $SelNoneBtn, $RefreshBtn))
$Header.Controls.Add($Buttons, 1, 0)
$Layout.Controls.Add($Header, 0, 0)

# Project grid inside a 1px border frame
$GridFrame = New-Object System.Windows.Forms.Panel
$GridFrame.Dock = 'Fill'
$GridFrame.BackColor = $Palette.border
$GridFrame.Padding = [System.Windows.Forms.Padding]::new(1)
$GridFrame.Margin = [System.Windows.Forms.Padding]::new(0)

$Grid = New-Object System.Windows.Forms.DataGridView
$Grid.GetType().GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'NonPublic, Instance').SetValue($Grid, $true, $null)
$Grid.Dock = 'Fill'
$Grid.BorderStyle = 'None'
$Grid.BackgroundColor = $Palette.surface
$Grid.GridColor = $Palette.border
$Grid.CellBorderStyle = 'SingleHorizontal'
$Grid.RowHeadersVisible = $false
$Grid.AllowUserToAddRows = $false
$Grid.AllowUserToDeleteRows = $false
$Grid.AllowUserToResizeRows = $false
$Grid.AllowUserToResizeColumns = $true
$Grid.ReadOnly = $true
$Grid.MultiSelect = $false
$Grid.SelectionMode = 'FullRowSelect'
$Grid.EnableHeadersVisualStyles = $false
$Grid.ColumnHeadersBorderStyle = 'None'
$Grid.ColumnHeadersHeightSizeMode = 'DisableResizing'
$Grid.ColumnHeadersHeight = Px 34
$Grid.RowTemplate.Height = Px 33
$Grid.ShowCellToolTips = $true
$Grid.StandardTab = $true
$Grid.ColumnHeadersDefaultCellStyle.BackColor = $Palette.headerBg
$Grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = $Palette.headerBg
$Grid.ColumnHeadersDefaultCellStyle.ForeColor = $Palette.muted
$Grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = $Palette.muted
$Grid.ColumnHeadersDefaultCellStyle.Font = $GroupFont
$Grid.ColumnHeadersDefaultCellStyle.Padding = [System.Windows.Forms.Padding]::new((Px 6), 0, (Px 6), 0)
$Grid.DefaultCellStyle.BackColor = $Palette.surface
$Grid.DefaultCellStyle.ForeColor = $Palette.text
$Grid.DefaultCellStyle.SelectionBackColor = $Palette.selection
$Grid.DefaultCellStyle.SelectionForeColor = $Palette.text
$Grid.DefaultCellStyle.Font = $UiFont
$Grid.DefaultCellStyle.Padding = [System.Windows.Forms.Padding]::new((Px 6), 0, (Px 6), 0)
$Grid.DefaultCellStyle.WrapMode = 'False'
function Add-Column([string]$Header, [int]$Width, [bool]$Fill = $false) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.HeaderText = $Header
    $c.SortMode = 'NotSortable'
    if ($Fill) { $c.AutoSizeMode = 'Fill'; $c.MinimumWidth = Px 120 } else { $c.Width = $Width }
    [void]$Grid.Columns.Add($c)
    $c
}
$CheckCol = Add-Column '' (Px 44)
$CheckCol.Resizable = 'False'
[void](Add-Column 'Project' (Px 230))
[void](Add-Column 'Status' (Px 165))
[void](Add-Column 'Branch' (Px 140))
[void](Add-Column 'Details' 0 $true)
$GridFrame.Controls.Add($Grid)
$Layout.Controls.Add($GridFrame, 0, 1)

# git output of the selected project
$OutputFrame = New-Object System.Windows.Forms.Panel
$OutputFrame.Dock = 'Fill'
$OutputFrame.BackColor = $Palette.outputBg
$OutputFrame.Padding = [System.Windows.Forms.Padding]::new((Px 12), (Px 10), (Px 4), (Px 10))
$OutputFrame.Margin = [System.Windows.Forms.Padding]::new(0, (Px 12), 0, (Px 12))
$Details = New-Object System.Windows.Forms.RichTextBox   # scrollbar only appears when needed
$Details.ReadOnly = $true
$Details.DetectUrls = $false
$Details.ScrollBars = 'Vertical'
$Details.Dock = 'Fill'
$Details.BorderStyle = 'None'
$Details.Font = [System.Drawing.Font]::new('Consolas', 9.5)
$Details.BackColor = $Palette.outputBg
$Details.ForeColor = $Palette.output
$OutputFrame.Controls.Add($Details)
$Layout.Controls.Add($OutputFrame, 0, 2)

# Footer: summary on the left, Pull button on the right
$Footer = New-Object System.Windows.Forms.TableLayoutPanel
$Footer.Dock = 'Fill'
$Footer.AutoSize = $true
$Footer.ColumnCount = 2
$Footer.Margin = [System.Windows.Forms.Padding]::new(0)
[void]$Footer.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('Percent', 100))
[void]$Footer.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new('AutoSize'))

$Summary = New-Object System.Windows.Forms.FlowLayoutPanel
$Summary.AutoSize = $true
$Summary.WrapContents = $false
$Summary.Anchor = 'Left'
$Summary.Margin = [System.Windows.Forms.Padding]::new(0)
$BoldFont = [System.Drawing.Font]::new('Segoe UI Semibold', 10)
$SumOk = New-Label '' $BoldFont $Palette.ok
$SumWarn = New-Label '' $BoldFont $Palette.warn
$SumErr = New-Label '' $BoldFont $Palette.error
$SummaryLabels = @($SumOk, $SumWarn, $SumErr)
$ProgressLabel = New-Label '' $null $Palette.muted
$Summary.Controls.AddRange(@($SumOk, $SumWarn, $SumErr, $ProgressLabel))
$Footer.Controls.Add($Summary, 0, 0)

$PullBtn = New-Object System.Windows.Forms.Button
$PullBtn.FlatStyle = 'Flat'
$PullBtn.FlatAppearance.BorderSize = 0
$PullBtn.FlatAppearance.MouseOverBackColor = $Palette.accentHov
$PullBtn.FlatAppearance.MouseDownBackColor = $Palette.accentDn
$PullBtn.ForeColor = [System.Drawing.Color]::White
$PullBtn.Font = [System.Drawing.Font]::new('Segoe UI Semibold', 10.5)
$PullBtn.Size = [System.Drawing.Size]::new((Px 200), (Px 42))
$PullBtn.Margin = [System.Windows.Forms.Padding]::new(0)
$PullBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
$Footer.Controls.Add($PullBtn, 1, 0)
$Layout.Controls.Add($Footer, 0, 3)

# Right-click menu
$Menu = New-Object System.Windows.Forms.ContextMenuStrip
$Menu.Renderer = [System.Windows.Forms.ToolStripProfessionalRenderer]::new([PullAll.DarkMenuColors]::new())
$Menu.ShowImageMargin = $false
$MiOpen = $Menu.Items.Add('Open folder')
$MiTerm = $Menu.Items.Add('Open terminal here')
$MiCopy = $Menu.Items.Add('Copy path')
foreach ($mi in $Menu.Items) { $mi.ForeColor = $Palette.text }
$Grid.ContextMenuStrip = $Menu

# ---------------------------------------------------------------------------
# Events
# ---------------------------------------------------------------------------
$SelAllBtn.Add_Click({ Set-AllChecks $true })
$SelNoneBtn.Add_Click({ Set-AllChecks $false })
$RefreshBtn.Add_Click({ Save-Settings; Update-ProjectList })
$PullBtn.Add_Click({ Start-Pull })

$Grid.Add_CellPainting({
    param($s, $e)
    if ($e.RowIndex -lt 0) { return }
    if ($e.ColumnIndex -eq 0) {
        $e.PaintBackground($e.ClipBounds, $true)
        Draw-CheckBox $e.Graphics $e.CellBounds $Grid.Rows[$e.RowIndex].Cells[0].Value
    } else {
        $e.Paint($e.ClipBounds, ([System.Windows.Forms.DataGridViewPaintParts]::All -bxor [System.Windows.Forms.DataGridViewPaintParts]::Focus))
    }
    $e.Handled = $true
})
$Grid.Add_CellMouseClick({
    param($s, $e)
    if ($e.RowIndex -ge 0 -and $e.ColumnIndex -eq 0 -and $e.Button -eq 'Left') { Switch-Check $Grid.Rows[$e.RowIndex] }
})
$Grid.Add_CellMouseDown({
    param($s, $e)
    if ($e.RowIndex -ge 0 -and $e.Button -eq 'Right') {
        $Grid.CurrentCell = $Grid.Rows[$e.RowIndex].Cells[1]
        $Grid.Rows[$e.RowIndex].Selected = $true
    }
})
$Grid.Add_KeyDown({
    param($s, $e)
    if ($e.KeyCode -eq 'Space' -and $Grid.CurrentRow) { Switch-Check $Grid.CurrentRow; $e.Handled = $true }
})
$Grid.Add_SelectionChanged({ Show-Details })
$Grid.Add_DataError({ param($s, $e) $e.ThrowException = $false })

$Menu.Add_Opening({ param($s, $e) if (-not (Get-SelectedRow)) { $e.Cancel = $true } })
$MiOpen.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$((Get-SelectedRow).Tag.Path)`"" })
$MiTerm.Add_Click({ Start-Process powershell.exe -WorkingDirectory (Get-SelectedRow).Tag.Path })
$MiCopy.Add_Click({ [System.Windows.Forms.Clipboard]::SetText((Get-SelectedRow).Tag.Path) })

$Form.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'F5' -and -not $script:Busy) { Save-Settings; Update-ProjectList } })
$Form.Add_HandleCreated({
    $on = 1   # dark title bar (Windows 10 20H1+ / 11)
    try { [void][PullAll.Native]::DwmSetWindowAttribute($Form.Handle, 20, [ref]$on, 4) } catch { }
    $relaunch = "`"$env:SystemRoot\System32\conhost.exe`" --headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$PSCommandPath`""
    try { [PullAll.Native]::SetWindowAppProps($Form.Handle, 'PullAll.GitProjects', $relaunch, 'Pull All', "$IconPath,0") } catch { }
})
$Form.Add_Shown({
    Set-DarkTheme $Details
    foreach ($c in $Grid.Controls) { Set-DarkTheme $c }   # the grid's scrollbars
    Clear-GridSelection
})

$Timer = New-Object System.Windows.Forms.Timer
$Timer.Interval = 150
$Timer.Add_Tick({ Complete-Jobs })

$Form.Add_FormClosing({
    param($s, $e)
    if ($script:Busy) {
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Pulls are still running. Closing now could interrupt git halfway through updating a project.`n`nClose anyway?",
            'Pull All', 'YesNo', 'Warning', 'Button2')
        if ($answer -ne 'Yes') { $e.Cancel = $true; return }
    }
    Save-Settings
})

# ---------------------------------------------------------------------------
# Run
# ---------------------------------------------------------------------------
$Pool = [runspacefactory]::CreateRunspacePool(1, $Parallel)
$Pool.Open()
Update-ProjectList
[System.Windows.Forms.Application]::Run($Form)
$Timer.Stop()
if (-not $script:Busy) { $Pool.Close() }
$Pool.Dispose()
