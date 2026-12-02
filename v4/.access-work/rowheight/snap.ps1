param([string]$Name = 'before-centered.png')
$ErrorActionPreference='Stop'
$dir = 'C:\Users\lotus\Documents\GitHub\Access-file--Maintenance-Daily-Report\v4\.access-work\rowheight'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -match 'stage\.accdb' } | Stop-Process -Force
Start-Sleep -Milliseconds 500
Copy-Item "$dir\..\..\Maintenance Daily Reports.accdb" "$dir\stage.accdb" -Force
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
if (-not ('Win32Snap' -as [type])) {
  Add-Type 'using System; using System.Runtime.InteropServices; public static class Win32Snap { [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); }'
}
$app = New-Object -ComObject Access.Application
try {
  $app.AutomationSecurity = 1
  $app.OpenCurrentDatabase("$dir\stage.accdb")
  $app.DoCmd.OpenForm('Reports', 0)
  Start-Sleep -Milliseconds 1500
  "grid=" + $app.Eval('Forms("Reports").subReports.Form.Name')
  $handle = [IntPtr][long]$app.hWndAccessApp()
  $null = [Win32Snap]::ShowWindow($handle, 3)
  $null = [Win32Snap]::SetForegroundWindow($handle)
  Start-Sleep -Milliseconds 1500
  $screen = [Windows.Forms.Screen]::PrimaryScreen.Bounds
  $size = New-Object Drawing.Size($screen.Width, $screen.Height)
  $bitmap = New-Object Drawing.Bitmap($size.Width, $size.Height)
  $graphics = [Drawing.Graphics]::FromImage($bitmap)
  try {
    $graphics.CopyFromScreen($screen.Left, $screen.Top, 0, 0, $size)
    $bitmap.Save("$dir\$Name", [Drawing.Imaging.ImageFormat]::Png)
  } finally { $graphics.Dispose(); $bitmap.Dispose() }
  "subW=" + $app.Eval('Forms("Reports").subReports.Width')
  "gridInsideW=" + $app.Eval('Forms("Reports").subReports.Form.InsideWidth')
  "ID left=" + $app.Eval('Forms("Reports").subReports.Form.colReportID.Left')
  "Permit left=" + $app.Eval('Forms("Reports").subReports.Form.colPermitNumber.Left')
} finally {
  $app.CloseCurrentDatabase(); $app.Quit(2)
}
