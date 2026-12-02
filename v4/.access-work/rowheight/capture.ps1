param([string]$DbName = 'stage.accdb', [string]$Name = 'before-centered.png', [string]$Setup = '')
$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Add-Type -AssemblyName System.Drawing
if (-not ('WinCap' -as [type])) {
  Add-Type @'
using System;
using System.Runtime.InteropServices;
public class WinCap {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hWnd, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int c);
}
'@
}
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\$DbName")
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1200
  if ($Setup) { $app.Run($Setup) | Out-Null; Start-Sleep -Milliseconds 1200 }
  $handle = [IntPtr][long]$app.hWndAccessApp()
  $null = [WinCap]::ShowWindow($handle, 3)
  Start-Sleep -Milliseconds 900
  $r = New-Object WinCap+RECT
  $null = [WinCap]::GetWindowRect($handle, [ref]$r)
  $w = $r.Right - $r.Left; $h = $r.Bottom - $r.Top
  $bmp = New-Object Drawing.Bitmap($w, $h)
  $g = [Drawing.Graphics]::FromImage($bmp)
  $hdc = $g.GetHdc()
  try { $ok = [WinCap]::PrintWindow($handle, $hdc, 2) } finally { $g.ReleaseHdc($hdc); $g.Dispose() }
  $bmp.Save("$dir\$Name", [Drawing.Imaging.ImageFormat]::Png)
  $bmp.Dispose()
  "captured $w x $h ok=$ok"
} finally { $app.CloseCurrentDatabase(); $app.Quit(2) }
