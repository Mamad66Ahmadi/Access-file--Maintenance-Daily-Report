Add-Type @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public class W {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
}
'@
$target = (Get-Process MSACCESS -ErrorAction SilentlyContinue | Select-Object -First 1).Id
if (-not $target) { 'no access process'; exit }
$items = New-Object System.Collections.ArrayList
$cb = [W+EnumProc]{
  param($h, $l)
  $p = 0
  [void][W]::GetWindowThreadProcessId($h, [ref]$p)
  if ($p -eq $target) {
    $t = New-Object Text.StringBuilder 512
    $c = New-Object Text.StringBuilder 256
    [void][W]::GetWindowTextW($h, $t, 512)
    [void][W]::GetClassNameW($h, $c, 256)
    [void]$items.Add(('{0} vis={1} class={2} title={3}' -f $h, [W]::IsWindowVisible($h), $c.ToString(), $t.ToString()))
  }
  return $true
}
[void][W]::EnumWindows($cb, [IntPtr]::Zero)
$items
