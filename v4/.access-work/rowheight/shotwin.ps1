Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class WinShot {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hWnd, IntPtr hdc, uint flags);
}
'@
$p = Get-Process MSACCESS | Sort-Object StartTime | Select-Object -Last 1
$h = $p.MainWindowHandle
$r = New-Object WinShot+RECT
$null = [WinShot]::GetWindowRect($h, [ref]$r)
$bmp = New-Object Drawing.Bitmap(($r.Right-$r.Left), ($r.Bottom-$r.Top))
$g = [Drawing.Graphics]::FromImage($bmp)
$hdc = $g.GetHdc()
try { $null = [WinShot]::PrintWindow($h, $hdc, 2) } finally { $g.ReleaseHdc($hdc); $g.Dispose() }
$bmp.Save('C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\win.png', [Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
'saved'
