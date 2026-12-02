param([switch]$Inspect)
$ErrorActionPreference='Stop'
$front = Join-Path (Split-Path $PSScriptRoot) 'Maintenance Daily Reports.accdb'
$stage = Join-Path $PSScriptRoot 'startup-layout.accdb'
$hash = (Get-FileHash $front).Hash
Copy-Item $front $stage -Force
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity=1
    $app.OpenCurrentDatabase($stage,$true)
    $name = $app.CurrentDb().Properties.Item('StartupForm').Value
    "Startup form: $name"
    $app.DoCmd.OpenForm($name,1)
    $form = $app.Forms.Item($name)
    if ($Inspect) {
        "picture=$($form.Picture) pictureMode=$($form.PictureSizeMode) modal=$($form.Modal) button=$($form.Command7.OnClick)"
        foreach ($item in 'Label14','Label15','Command7') { $control = $form.Controls.Item($item); "style $item font=$($control.FontName) $($control.FontSize) align=$($control.TextAlign) foreground=$($control.ForeColor) background=$($control.BackColor)" }
        "width=$($form.Width) height=$($form.Section(0).Height) popup=$($form.PopUp) resize=$($form.OnResize) load=$($form.OnLoad) scroll=$($form.ScrollBars) orientation=$($form.Orientation)"
        foreach ($control in $form.Controls) { "$($control.Name) $($control.ControlType) $($control.Left) $($control.Top) $($control.Width) $($control.Height) $($control.Caption)" }
        if ($form.HasModule) { $form.Module.Lines(1,$form.Module.CountOfLines) }
        return
    }
    if ($form.HasModule -or $form.OnLoad -or $form.OnResize) { throw 'Welcome startup events changed.' }
    $form.Modal=$false
    $form.PopUp=$false
    $form.AutoResize=$false
    $form.RecordSelectors=$false
    $form.NavigationButtons=$false
    $form.ScrollBars=3
    $form.Label14.Caption=(($form.Label14.Caption.Trim() -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join "`r`n`r`n")
    $form.Label14.BackStyle=1
    $form.Label14.FontName='Tahoma'
    $form.Label15.FontName='Tahoma'
    $form.Image10.SizeMode=3
    $form.OnLoad='[Event Procedure]'
    $form.OnResize='[Event Procedure]'
    $module=$form.Module
    $code=@'
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal handle As LongPtr, ByVal command As Long) As Long
Private arranging As Boolean

Private Sub Form_Load()
    ShowWindow Application.hWndAccessApp, 3
    DoCmd.Maximize
    Form_Resize
End Sub

Private Sub Form_Resize()
    Dim wide As Long, tall As Long, margin As Long, groupWidth As Long
    Dim origin As Long, topEdge As Long, textLeft As Long, textWidth As Long
    Dim textHeight As Long, buttonTop As Long, logoWidth As Long
    If arranging Or Me.InsideWidth <= 0 Or Me.InsideHeight <= 0 Then Exit Sub
    arranging = True
    On Error GoTo Failed
    wide = Me.InsideWidth
    tall = Me.InsideHeight
    If wide < 5400 Then wide = 5400
    If wide > 31000 Then wide = 31000
    margin = 240
    groupWidth = wide - 2 * margin
    If groupWidth > 16000 Then groupWidth = 16000
    origin = (wide - groupWidth) \ 2
    If groupWidth >= 9200 Then
        logoWidth = 2220
        textWidth = groupWidth - logoWidth - 540
        If textWidth > 9000 Then textWidth = 9000
        textLeft = origin + groupWidth - textWidth
        topEdge = 360
        Me.Image10.Move origin, topEdge, logoWidth, 1740
        Me.Label15.Move origin, topEdge + 1830, logoWidth, 840
        Me.Label14.FontSize = 14
        textHeight = 3300
    Else
        topEdge = 180
        Me.Image10.Move origin, topEdge, 1320, 990
        Me.Label15.Move origin + 1500, topEdge + 90, groupWidth - 1500, 780
        topEdge = topEdge + 1170
        textLeft = origin
        textWidth = groupWidth
        Me.Label14.FontSize = 12
        textHeight = 3480
    End If
    Me.Label14.Move textLeft, topEdge, textWidth, textHeight
    buttonTop = tall - 960
    If buttonTop < topEdge + textHeight + 240 Then buttonTop = topEdge + textHeight + 240
    If buttonTop > 30000 Then buttonTop = 30000
    Me.Command7.Move origin + groupWidth - 2100, buttonTop, 2100, 600
    Me.Width = origin + groupWidth + margin
    Me.Section(acDetail).Height = buttonTop + 660
    arranging = False
    Exit Sub
Failed:
    arranging = False
    Err.Raise Err.Number, "Welcome layout", Err.Description
End Sub
'@
    $module.InsertLines($module.CountOfLines + 1, ($code -replace '\r?\n', "`r`n"))
    $app.DoCmd.Close(2,$name,1)
    $app.CloseCurrentDatabase()
    $app.Quit(2)
    $app=New-Object -ComObject Access.Application
    $app.Visible=$true
    Add-Type 'using System; using System.Runtime.InteropServices; public class WelcomeWindows { [DllImport("user32")] public static extern bool IsZoomed(IntPtr hwnd); [DllImport("user32")] public static extern bool ShowWindow(IntPtr hwnd,int command); [DllImport("user32")] public static extern bool MoveWindow(IntPtr hwnd,int x,int y,int width,int height,bool repaint); }'
    $handle=[IntPtr][long]$app.hWndAccessApp()
    $null=[WelcomeWindows]::ShowWindow($handle,9)
    $app.AutomationSecurity=1
    $app.OpenCurrentDatabase($stage,$true)
    if (!$app.CurrentProject.AllForms.Item($name).IsLoaded -or ![WelcomeWindows]::IsZoomed($handle)) { throw 'Welcome did not open maximized.' }
    $form=$app.Forms.Item($name)
    $null=[WelcomeWindows]::ShowWindow($handle,9)
    foreach ($size in @(@(800,600),@(1024,768),@(1366,768),@(1920,1080))) {
        $null=[WelcomeWindows]::MoveWindow($handle,0,0,$size[0],$size[1],$true)
        Start-Sleep -Milliseconds 300
        $width=$app.Eval('Forms!welcome.InsideWidth')
        $height=$app.Eval('Forms!welcome.InsideHeight')
        $controls=@(foreach ($id in 'Command7','Image10','Label14','Label15') {
            $controlPath="Forms!welcome!$id"
            $left=$app.Eval("$controlPath.Left")
            $top=$app.Eval("$controlPath.Top")
            [pscustomobject]@{Name=$id; X=$left; Y=$top; R=$left+$app.Eval("$controlPath.Width"); B=$top+$app.Eval("$controlPath.Height")}
        })
        foreach ($item in $controls) {
            if ($item.X -lt 0 -or $item.Y -lt 0 -or $item.R -gt $width -or $item.B -gt $height) { throw "Clipped $($item.Name) at $size ($width x $height): $item" }
            foreach ($other in $controls) {
                if ($item.Name -ne $other.Name -and $item.X -lt $other.R -and $other.X -lt $item.R -and $item.Y -lt $other.B -and $other.Y -lt $item.B) { throw "Controls overlap at $size" }
            }
        }
        "Verified window $size ($width x $height twips)"
    }
    if ($app.Eval('Forms!welcome!Command7.OnClick') -ne '[Embedded Macro]') { throw 'Welcome navigation changed.' }
    $app.DoCmd.Close(2,$name,2)
    $app.CloseCurrentDatabase()
} finally { $app.Quit(2) }
if ((Test-Path ([IO.Path]::ChangeExtension($front,'laccdb'))) -or (Get-FileHash $front).Hash -ne $hash) { throw 'Source open or changed.' }
$backup=Join-Path $PSScriptRoot ('Before welcome layout '+(Get-Date -Format 'yyyyMMdd-HHmmss')+'.accdb')
[IO.File]::Replace($stage,$front,$backup)
"Installed; backup: $backup"
