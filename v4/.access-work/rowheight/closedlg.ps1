Add-Type @'
using System;
using System.Runtime.InteropServices;
public class C {
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
}
'@
[void][C]::PostMessage([IntPtr]5835480, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
'close posted'
