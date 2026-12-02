param([string]$Name = 'dlgshot.png')

Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public struct RECT { public int Left, Top, Right, Bottom; }
public class S {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  public static IntPtr FindDialog() {
    IntPtr found = IntPtr.Zero;
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      var cls = new StringBuilder(256);
      GetClassNameW(h, cls, 256);
      if (cls.ToString() == "NUIDialog") { found = h; return false; }
      return true;
    }, IntPtr.Zero);
    return found;
  }
}
'@

$h = [S]::FindDialog()
if ($h -eq [IntPtr]::Zero) { 'no dialog'; exit }

$null = [S]::ShowWindow($h, 5)              # SW_SHOW
$null = [S]::SetWindowPos($h, [IntPtr]::Zero, 40, 40, 0, 0, 0x0001 -bor 0x0040)  # NOSIZE|SHOWWINDOW
$null = [S]::SetForegroundWindow($h)
Start-Sleep -Milliseconds 600

$r = New-Object RECT
[void][S]::GetWindowRect($h, [ref]$r)
$w = $r.Right - $r.Left
$hh = $r.Bottom - $r.Top
Write-Output "rect $($r.Left),$($r.Top) $w x $hh"
if ($w -le 0 -or $hh -le 0) { 'empty rect'; exit }

$bmp = New-Object Drawing.Bitmap($w, $hh)
$g = [Drawing.Graphics]::FromImage($bmp)
$g.CopyFromScreen($r.Left, $r.Top, 0, 0, $bmp.Size)
$path = "C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\$Name"
$bmp.Save($path, [Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
Write-Output "saved $path"
