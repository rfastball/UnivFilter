# Screenshot helper for the manual. Keyboard/mouse only, no Excel COM.
# Every input is refused unless the practice workbook's Excel window is in front.
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type @"
using System; using System.Runtime.InteropServices; using System.Text; using System.Collections.Generic;
public class W {
  public struct RECT { public int L, T, R, B; }
  [StructLayout(LayoutKind.Sequential)] public struct KI { public ushort vk; public ushort scan; public uint flags; public uint time; public IntPtr extra; public uint pad1; public uint pad2; }
  [StructLayout(LayoutKind.Sequential)] public struct INPUT { public uint type; public KI ki; }
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr a, int x, int y, int cx, int cy, uint f);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc p, IntPtr l);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
  [DllImport("user32.dll")] public static extern uint SendInput(uint n, INPUT[] inp, int size);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr h, int attr, out RECT r, int size);
  public static List<IntPtr> All() { var l = new List<IntPtr>(); EnumWindows((h, p) => { if (IsWindowVisible(h)) l.Add(h); return true; }, IntPtr.Zero); return l; }
  public static void Unicode(string s) {
    foreach (char c in s) {
      var a = new INPUT[2];
      a[0].type = 1; a[0].ki.scan = c; a[0].ki.flags = 4;
      a[1].type = 1; a[1].ki.scan = c; a[1].ki.flags = 4 | 2;
      SendInput(2, a, Marshal.SizeOf(typeof(INPUT)));
      System.Threading.Thread.Sleep(15);
    }
  }
}
"@
[void][W]::SetProcessDPIAware()
$script:Raw = Join-Path $env:TEMP 'univfilter_shots'
New-Item -ItemType Directory -Force $script:Raw | Out-Null
$script:XlPids = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)

function Get-Wins {   # visible top-level windows of Excel: hwnd, class, title, visible frame rect
  foreach ($h in [W]::All()) {
    $p = 0; [void][W]::GetWindowThreadProcessId($h, [ref]$p)
    if ($script:XlPids -notcontains [int]$p) { continue }
    $t = New-Object Text.StringBuilder 300; [void][W]::GetWindowText($h, $t, 300)
    $c = New-Object Text.StringBuilder 100; [void][W]::GetClassName($h, $c, 100)
    $r = New-Object W+RECT
    if ([W]::DwmGetWindowAttribute($h, 9, [ref]$r, 16) -ne 0) { [void][W]::GetWindowRect($h, [ref]$r) }
    if ($r.R - $r.L -lt 50) { continue }
    [pscustomobject]@{ H = $h; Class = $c.ToString(); Title = $t.ToString(); L = $r.L; T = $r.T; R = $r.R; B = $r.B }
  }
}
function Main { Get-Wins | Where-Object { $_.Class -eq 'XLMAIN' -and $_.Title -like 'UnivFilter_*' } | Select-Object -First 1 }
function Guard {
  $m = Main; if (-not $m) { throw 'practice workbook window not found' }
  $p = 0; [void][W]::GetWindowThreadProcessId([W]::GetForegroundWindow(), [ref]$p)
  if ($script:XlPids -notcontains [int]$p) { throw 'Excel is not in front - input refused' }
  # another workbook's window in front would take the keys: refuse
  $fg = [W]::GetForegroundWindow()
  $other = Get-Wins | Where-Object { $_.H -eq $fg -and $_.Class -eq 'XLMAIN' -and $_.Title -notlike 'UnivFilter_*' }
  if ($other) { throw "another Excel window is in front: $($other.Title)" }
}
function Front {
  $m = Main; if (-not $m) { throw 'practice workbook window not found' }
  $fg = [W]::GetForegroundWindow(); $p = 0
  $t1 = [W]::GetWindowThreadProcessId($fg, [ref]$p); $t2 = [W]::GetCurrentThreadId()
  [void][W]::AttachThreadInput($t2, $t1, $true)
  [void][W]::ShowWindow($m.H, 9); [void][W]::BringWindowToTop($m.H); [void][W]::SetForegroundWindow($m.H)
  [void][W]::AttachThreadInput($t2, $t1, $false)
  Start-Sleep -Milliseconds 400
}
function Place([int]$x, [int]$y, [int]$w, [int]$h) {   # visible frame at x,y,w,h (physical px)
  $m = Main; $o = New-Object W+RECT; [void][W]::GetWindowRect($m.H, [ref]$o)
  $dl = $m.L - $o.L; $dt = $m.T - $o.T; $dr = $o.R - $m.R; $db = $o.B - $m.B
  [void][W]::SetWindowPos($m.H, [IntPtr]::Zero, $x - $dl, $y - $dt, $w + $dl + $dr, $h + $dt + $db, 0x0004)
  Start-Sleep -Milliseconds 500
}
$script:VK = @{ ctrl = 0x11; shift = 0x10; alt = 0x12; enter = 0x0D; esc = 0x1B; tab = 0x09; f1 = 0x70; f2 = 0x71; f3 = 0x72; f4 = 0x73; f5 = 0x74; pgdn = 0x22; pgup = 0x21; home = 0x24; del = 0x2E; down = 0x28; up = 0x26; left = 0x25; right = 0x27 }
function Hot {   # Hot ctrl shift q  /  Hot f5  /  Hot enter
  Guard
  $codes = foreach ($k in $args) { if ($script:VK.ContainsKey("$k")) { $script:VK["$k"] } else { [byte][char]("$k".ToUpper()) } }
  foreach ($c in $codes) { [W]::keybd_event($c, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 30 }
  [array]::Reverse($codes)
  foreach ($c in $codes) { [W]::keybd_event($c, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 30 }
  Start-Sleep -Milliseconds 350
}
function TypeU([string]$s) { Guard; [W]::Unicode($s); Start-Sleep -Milliseconds 300 }
function GoTo([string]$ref) { Hot f5; Start-Sleep -Milliseconds 400; TypeU $ref; Hot enter; Start-Sleep -Milliseconds 300 }
function Click([int]$x, [int]$y, [switch]$Ctrl) {   # screen px
  Guard
  [void][W]::SetCursorPos($x, $y); Start-Sleep -Milliseconds 150
  if ($Ctrl) { [W]::keybd_event(0x11, 0, 0, [UIntPtr]::Zero) }
  [W]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 60; [W]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero)
  if ($Ctrl) { [W]::keybd_event(0x11, 0, 2, [UIntPtr]::Zero) }
  Start-Sleep -Milliseconds 400
}
function Shot([string]$name, [string]$what = 'main', [int]$pad = 0) {
  # what: main | all (main + dialogs/forms) | top (the front dialog/form only)
  $m = Main; $ws = @(Get-Wins | Where-Object { $_.Class -ne 'XLMAIN' -and $_.Class -notlike 'MsoCommandBar*' -and $_.Class -notlike 'Net UI*' })
  switch ($what) {
    'main' { $set = @($m) }
    'all'  { $set = @($m) + $ws }
    'top'  { $set = @($ws | Select-Object -First 1); if (-not $set) { throw 'no dialog/form window' } }
  }
  [int]$l = ($set | Measure-Object L -Minimum).Minimum - $pad; [int]$t = ($set | Measure-Object T -Minimum).Minimum - $pad
  [int]$r = ($set | Measure-Object R -Maximum).Maximum + $pad; [int]$b = ($set | Measure-Object B -Maximum).Maximum + $pad
  [void][W]::SetCursorPos(5, 5); Start-Sleep -Milliseconds 250
  $bmp = New-Object Drawing.Bitmap ($r - $l), ($b - $t)
  $g = [Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($l, $t, 0, 0, $bmp.Size); $g.Dispose()
  $path = Join-Path $script:Raw "$name.png"; $bmp.Save($path); $bmp.Dispose()
  "$name $($r - $l)x$($b - $t) at $l,$t"
}
function WaitDialog([int]$ms = 3000) {   # wait for a dialog/form of Excel to appear
  $end = (Get-Date).AddMilliseconds($ms)
  while ((Get-Date) -lt $end) {
    $d = Get-Wins | Where-Object { $_.Class -in '#32770', 'ThunderDFrame', 'ThunderXFrame' } | Select-Object -First 1
    if ($d) { Start-Sleep -Milliseconds 350; return $d }
    Start-Sleep -Milliseconds 80
  }
  throw 'no dialog appeared'
}
