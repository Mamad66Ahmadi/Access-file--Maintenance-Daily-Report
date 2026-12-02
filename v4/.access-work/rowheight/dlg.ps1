Add-Type @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public class D {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
}
'@
$parent = [IntPtr]5835480
$cb = [D+EnumProc]{
  param($h, $l)
  $t = New-Object Text.StringBuilder 1024
  $c = New-Object Text.StringBuilder 256
  [void][D]::GetWindowTextW($h, $t, 1024)
  [void][D]::GetClassNameW($h, $c, 256)
  $s = $t.ToString().Trim()
  if ($s.Length -gt 0) { '{0} [{1}] {2}' -f $h, $c.ToString(), $s }
  return $true
}
[void][D]::EnumChildWindows($parent, $cb, [IntPtr]::Zero)
