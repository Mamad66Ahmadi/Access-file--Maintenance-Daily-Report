param([switch]$Close)

Add-Type @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public class W {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr h, uint cmd);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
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
  public static string Text(IntPtr parent) {
    var sb = new StringBuilder();
    EnumChildWindows(parent, delegate(IntPtr h, IntPtr l) {
      var t = new StringBuilder(4096);
      var c = new StringBuilder(256);
      GetWindowTextW(h, t, 4096);
      GetClassNameW(h, c, 256);
      var s = t.ToString().Trim();
      if (s.Length > 0) sb.AppendLine(c.ToString() + ": " + s);
      return true;
    }, IntPtr.Zero);
    return sb.ToString();
  }
  public static void Close(IntPtr h) { PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); }
}
'@

$all = [W]::Dialogs()
Write-Output ("NUIDialog count: " + $all.Count)
foreach ($h in $all) {
    $owner = [W]::GetWindow($h, 4)   # GW_OWNER
    $procId = 0
    [void][W]::GetWindowThreadProcessId($h, [ref]$procId)
    Write-Output ("---- handle=$h visible=" + [W]::IsWindowVisible($h) + " process=$procId")
    Write-Output ([W]::Text($h))
    if ($Close) { [W]::Close($h); Write-Output "posted WM_CLOSE" }
}
