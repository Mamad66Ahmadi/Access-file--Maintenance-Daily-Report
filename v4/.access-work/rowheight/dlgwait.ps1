param([int]$Seconds = 90, [switch]$Close)

Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public struct RECT2 { public int Left, Top, Right, Bottom; }
public class Q {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT2 r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr a, int x, int y, int cx, int cy, uint f);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static List<IntPtr> Dialogs() {
    var found = new List<IntPtr>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      var cls = new StringBuilder(256);
      GetClassNameW(h, cls, 256);
      if (cls.ToString() == "NUIDialog") found.Add(h);
      return true;
    }, IntPtr.Zero);
    return found;
  }
  public static string ChildText(IntPtr p) {
    var sb = new StringBuilder();
    EnumChildWindows(p, delegate(IntPtr h, IntPtr l) {
      var t = new StringBuilder(8192);
      var c = new StringBuilder(256);
      GetWindowTextW(h, t, 8192);
      GetClassNameW(h, c, 256);
      var s = t.ToString().Trim();
      if (s.Length > 0) sb.AppendLine("[" + c.ToString() + "] " + s);
      return true;
    }, IntPtr.Zero);
    return sb.ToString();
  }
}
'@

$out = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\dlgreport.txt'
"started $(Get-Date -Format o)" | Set-Content -LiteralPath $out

$deadline = (Get-Date).AddSeconds($Seconds)
while ((Get-Date) -lt $deadline) {
    $list = [Q]::Dialogs()
    if ($list.Count -gt 0) {
        foreach ($h in $list) {
            $text = [Q]::ChildText($h)
            Add-Content -LiteralPath $out -Value "---- hwnd=$h $(Get-Date -Format o)"
            Add-Content -LiteralPath $out -Value $text

            $null = [Q]::SetWindowPos($h, [IntPtr]::Zero, 30, 30, 0, 0, 0x0001 -bor 0x0040)
            $null = [Q]::SetForegroundWindow($h)
            Start-Sleep -Milliseconds 500
            $r = New-Object RECT2
            [void][Q]::GetWindowRect($h, [ref]$r)
            $w = $r.Right - $r.Left; $hh = $r.Bottom - $r.Top
            if ($w -gt 0 -and $hh -gt 0) {
                $bmp = New-Object Drawing.Bitmap($w, $hh)
                $g = [Drawing.Graphics]::FromImage($bmp)
                $g.CopyFromScreen($r.Left, $r.Top, 0, 0, $bmp.Size)
                $bmp.Save('C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight\dlglive.png', [Drawing.Imaging.ImageFormat]::Png)
                $g.Dispose(); $bmp.Dispose()
                Add-Content -LiteralPath $out -Value "screenshot $w x $hh"
            }
            if ($Close) {
                [void][Q]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
                Add-Content -LiteralPath $out -Value "posted WM_CLOSE"
            }
            Start-Sleep -Milliseconds 300
        }
        break
    }
    Start-Sleep -Milliseconds 400
}
"done $(Get-Date -Format o)" | Add-Content -LiteralPath $out
