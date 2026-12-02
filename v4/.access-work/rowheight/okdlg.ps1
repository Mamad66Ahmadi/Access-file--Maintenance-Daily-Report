Add-Type @'
using System;
using System.Runtime.InteropServices;
public class K {
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
}
'@
[void][K]::PostMessage([IntPtr]5835480, 0x0111, [IntPtr]1, [IntPtr]::Zero)
'ok posted'
