# NextEventClock - always-on-top date/time + countdown to next Outlook event.
# Reads every calendar in classic Outlook (all accounts) via COM.
# Usage: powershell -STA -File NextEventClock.ps1 [-Test] [-Side Left|Right]
param(
    [switch]$Test,
    [ValidateSet('Left', 'Right')][string]$Side
)

$ErrorActionPreference = 'Stop'
$SettingsPath = Join-Path $PSScriptRoot 'settings.json'
$LookaheadDays = 7
$CountdownHours = 3
$RefreshSeconds = 60

# ---------------------------------------------------------------- calendar
$script:CalFolders = $null

function Find-CalendarFolders($folder, $list, $depth) {
    if ($depth -gt 6) { return }
    try { if ($folder.DefaultItemType -eq 1) { $list.Add($folder) } } catch {}
    try { foreach ($sub in $folder.Folders) { Find-CalendarFolders $sub $list ($depth + 1) } } catch {}
}

function Get-CalendarFolders($ns) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($store in $ns.Stores) {
        try { Find-CalendarFolders $store.GetRootFolder() $list 0 } catch {}
    }
    return $list
}

function Get-NextEvent {
    $outlook = New-Object -ComObject Outlook.Application
    $ns = $outlook.GetNamespace('MAPI')
    if (-not $script:CalFolders -or $script:CalFolders.Count -eq 0) {
        $script:CalFolders = Get-CalendarFolders $ns
    }
    $now = Get-Date
    $flt = "[Start] >= '" + $now.ToString('g') + "' AND [Start] <= '" + $now.AddDays($LookaheadDays).ToString('g') + "'"
    $best = $null
    foreach ($cal in $script:CalFolders) {
        $items = $cal.Items
        $items.IncludeRecurrences = $true
        $items.Sort('[Start]')
        $res = $items.Restrict($flt)
        $it = $res.GetFirst()
        $n = 0
        while ($it -and $n -lt 60) {
            $n++
            $ok = (-not $it.AllDayEvent) -and ($it.BusyStatus -ne 0) -and ($it.ResponseStatus -ne 4) -and ($it.MeetingStatus -ne 5) -and ($it.MeetingStatus -ne 7)
            if ($ok) {
                $start = [datetime]$it.Start
                if (-not $best -or $start -lt $best.Start) {
                    $best = [pscustomobject]@{ Start = $start; Title = [string]$it.Subject; Calendar = $cal.FolderPath }
                }
                break
            }
            $it = $res.GetNext()
        }
    }
    return $best
}

if ($Test) {
    $e = Get-NextEvent
    "Calendars found:"
    $script:CalFolders | ForEach-Object { "  " + $_.FolderPath }
    "Next event:"
    $e | Format-List
    return
}

# ---------------------------------------------------------------- UI
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;

public class ClockForm : Form {
    const int WS_EX_NOACTIVATE = 0x08000000;
    const int WS_EX_TOOLWINDOW = 0x00000080;
    const int WS_EX_TOPMOST = 0x00000008;
    protected override CreateParams CreateParams {
        get { var cp = base.CreateParams; cp.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST; return cp; }
    }
    protected override bool ShowWithoutActivation { get { return true; } }
    public ClockForm() {
        SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true);
    }
}

public static class Native {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern IntPtr FindWindow(string cls, string title);
    [DllImport("user32.dll")] public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
}
'@
[void][Native]::SetProcessDPIAware()

$created = $false
$mutex = New-Object System.Threading.Mutex($true, 'Local\NextEventClock', [ref]$created)
if (-not $created) { return }

# settings
$settings = @{ Side = 'Right' }
if (Test-Path $SettingsPath) {
    try { $j = Get-Content $SettingsPath -Raw | ConvertFrom-Json; if ($j.Side) { $settings.Side = $j.Side } } catch {}
}
if ($Side) { $settings.Side = $Side }
function Save-Settings { try { $settings | ConvertTo-Json | Set-Content $SettingsPath } catch {} }

$dot = [string][char]0x00B7
$screen = [System.Windows.Forms.Screen]::PrimaryScreen
$scale = 1.0
$g0 = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $scale = $g0.DpiX / 96.0; $g0.Dispose()

$fontTop = New-Object System.Drawing.Font('Segoe UI', 10)
$fontBot = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
$colTop = [System.Drawing.Color]::FromArgb(200, 200, 200)
$colBot = [System.Drawing.Color]::White
$bg = [System.Drawing.Color]::FromArgb(32, 32, 32)
$flashBg = [System.Drawing.Color]::FromArgb(200, 40, 40)
$script:Flash = $false
$tf = [System.Windows.Forms.TextFormatFlags]
$flags = $tf::Left -bor $tf::VerticalCenter -bor $tf::EndEllipsis -bor $tf::NoPadding -bor $tf::SingleLine

$script:Next = $null
$script:Status = 'Loading...'
$script:Lines = @('', '')
$script:LastFetch = [datetime]::MinValue

function Get-Lines {
    $now = Get-Date
    $l1 = $now.ToString('ddd MMM d') + '   ' + $now.ToString('h:mm tt')
    $e = $script:Next
    if ($e -and $e.Start -gt $now) {
        $d = $e.Start - $now
        if ($d.TotalHours -lt $CountdownHours) {
            $m = [int][math]::Floor($d.TotalMinutes)
            $when = 'in {0}:{1:00}' -f [int][math]::Floor($m / 60), ($m % 60)
        }
        elseif ($e.Start.Date -eq $now.Date) { $when = $e.Start.ToString('h:mm tt') }
        else { $when = $e.Start.ToString('ddd h:mm tt') }
        $l2 = "$($e.Title)  $dot  $when"
    }
    else { $l2 = $script:Status }
    return @($l1, $l2)
}

function Update-Next {
    $script:LastFetch = Get-Date
    try {
        $script:Next = Get-NextEvent
        $script:Status = 'No upcoming events'
    }
    catch {
        $script:CalFolders = $null
        $script:Next = $null
        $script:Status = 'Outlook unavailable'
    }
}

$form = New-Object ClockForm
$form.FormBorderStyle = 'None'
$form.StartPosition = 'Manual'
$form.ShowInTaskbar = $false
$form.TopMost = $true
$form.BackColor = $bg

function Set-FormLayout {
    $lines = Get-Lines
    $w = 0
    foreach ($l in $lines) {
        $sz = [System.Windows.Forms.TextRenderer]::MeasureText($l, $fontBot)
        if ($sz.Width -gt $w) { $w = $sz.Width }
    }
    $pad = [int](10 * $scale)
    $w = [math]::Min([math]::Max($w + 2 * $pad, [int](170 * $scale)), [int](420 * $scale))
    $bounds = $screen.Bounds; $work = $screen.WorkingArea
    $h = $bounds.Bottom - $work.Bottom
    if ($h -le 0) { $h = [int](48 * $scale) }
    $y = $bounds.Bottom - $h
    $gap = [int](8 * $scale)
    if ($settings.Side -eq 'Right') {
        $x = $bounds.Right - [int](300 * $scale) - $w
        try {
            $tray = [Native]::FindWindow('Shell_TrayWnd', $null)
            $notify = [Native]::FindWindowEx($tray, [IntPtr]::Zero, 'TrayNotifyWnd', $null)
            $r = New-Object Native+RECT
            if ($notify -ne [IntPtr]::Zero -and [Native]::GetWindowRect($notify, [ref]$r) -and $r.Left -gt ($bounds.Width / 2)) {
                $x = $r.Left - $w - $gap
            }
        } catch {}
    }
    else { $x = $bounds.Left + $gap }
    $form.SetBounds($x, $y, $w, $h)
}

$form.Add_Paint({
    param($s, $e)
    $g = $e.Graphics
    $cur = if ($script:Flash) { $flashBg } else { $bg }
    $br = New-Object System.Drawing.SolidBrush $cur
    $g.FillRectangle($br, $form.ClientRectangle)
    $br.Dispose()
    $hh = [int]($form.ClientSize.Height / 2)
    $pad = [int](10 * $scale)
    $wd = $form.ClientSize.Width - 2 * $pad
    $r1 = New-Object System.Drawing.Rectangle($pad, 0, $wd, $hh)
    $r2 = New-Object System.Drawing.Rectangle($pad, $hh, $wd, $hh)
    [System.Windows.Forms.TextRenderer]::DrawText($g, $script:Lines[0], $fontTop, $r1, $colTop, $cur, $flags)
    [System.Windows.Forms.TextRenderer]::DrawText($g, $script:Lines[1], $fontBot, $r2, $colBot, $cur, $flags)
})

# context menu
$menu = New-Object System.Windows.Forms.ContextMenuStrip
$miRefresh = $menu.Items.Add('Refresh now')
$miLeft = $menu.Items.Add('Dock left')
$miRight = $menu.Items.Add('Dock right')
[void]$menu.Items.Add('-')
$miExit = $menu.Items.Add('Exit')
$miRefresh.Add_Click({ Update-Next; $script:Lines = Get-Lines; Set-FormLayout; $form.Invalidate() })
$miLeft.Add_Click({ $settings.Side = 'Left'; Save-Settings; Set-FormLayout })
$miRight.Add_Click({ $settings.Side = 'Right'; Save-Settings; Set-FormLayout })
$miExit.Add_Click({ $form.Close() })
$form.ContextMenuStrip = $menu

# 1s tick: clock/countdown, re-assert topmost, periodic refresh
$HWND_TOPMOST = [IntPtr](-1)
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 500
$timer.Add_Tick({
    $now = Get-Date
    $due = ($now - $script:LastFetch).TotalSeconds -ge $RefreshSeconds
    $passed = $script:Next -and $script:Next.Start -le $now
    if ($due -or $passed) { Update-Next }
    $new = Get-Lines
    if ($new[0] -ne $script:Lines[0] -or $new[1] -ne $script:Lines[1]) {
        $script:Lines = $new
        Set-FormLayout
        $form.Invalidate()
    }
    # flash the background during the last 60 seconds before the event
    $remain = if ($script:Next) { ($script:Next.Start - $now).TotalSeconds } else { -1 }
    if ($remain -gt 0 -and $remain -le 60) { $script:Flash = -not $script:Flash; $form.Invalidate() }
    elseif ($script:Flash) { $script:Flash = $false; $form.Invalidate() }
    [void][Native]::SetWindowPos($form.Handle, $HWND_TOPMOST, 0, 0, 0, 0, 0x13)
})

# first load happens after the window is visible (Outlook may take a few seconds to start)
$first = New-Object System.Windows.Forms.Timer
$first.Interval = 200
$first.Add_Tick({
    $first.Stop()
    Update-Next
    $script:Lines = Get-Lines
    Set-FormLayout
    $form.Invalidate()
    $timer.Start()
})

$form.Add_Shown({ $first.Start() })
[Microsoft.Win32.SystemEvents]::add_DisplaySettingsChanged({ Set-FormLayout })

$script:Lines = Get-Lines
Set-FormLayout
[System.Windows.Forms.Application]::Run($form)
$mutex.ReleaseMutex()
