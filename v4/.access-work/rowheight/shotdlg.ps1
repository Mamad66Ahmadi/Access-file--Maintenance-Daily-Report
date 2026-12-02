param([string]$Name = 'dialog.png', [long]$Handle = 5835480)
$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class CapW {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hWnd, IntPtr hdc, uint flags);
}
'@
$h = [IntPtr]$Handle
$r = New-Object CapW+RECT
[void][CapW]::GetWindowRect($h, [ref]$r)
$w = $r.Right - $r.Left; $ht = $r.Bottom - $r.Top
"size $w x $ht"
$bmp = New-Object Drawing.Bitmap([Math]::Max($w,10), [Math]::Max($ht,10))
$g = [Drawing.Graphics]::FromImage($bmp)
$hdc = $g.GetHdc()
try { $ok = [CapW]::PrintWindow($h, $hdc, 2) } finally { $g.ReleaseHdc($hdc); $g.Dispose() }
$bmp.Save("$dir\$Name", [Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
"ok=$ok"
