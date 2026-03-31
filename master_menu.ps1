Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$C_NAVY  = [System.Drawing.Color]::FromArgb(30,58,95)
$C_BLUE  = [System.Drawing.Color]::FromArgb(0,123,255)
$C_GREEN = [System.Drawing.Color]::FromArgb(40,167,69)

$form = New-Object System.Windows.Forms.Form
$form.Text            = 'マスタ登録'
$form.Size            = New-Object System.Drawing.Size(460, 400)
$form.StartPosition   = 'CenterScreen'
$form.Font            = New-Object System.Drawing.Font('Meiryo UI', 10)
$form.BackColor       = [System.Drawing.Color]::WhiteSmoke
$form.FormBorderStyle = 'FixedSingle'
$form.MaximizeBox     = $false

# ヘッダー
$hdr = New-Object System.Windows.Forms.Panel
$hdr.Dock      = 'Top'
$hdr.Height    = 64
$hdr.BackColor = $C_NAVY
$hdrLbl = New-Object System.Windows.Forms.Label
$hdrLbl.Text      = 'マスタ登録'
$hdrLbl.ForeColor = [System.Drawing.Color]::White
$hdrLbl.Font      = New-Object System.Drawing.Font('Meiryo UI', 16, [System.Drawing.FontStyle]::Bold)
$hdrLbl.Location  = New-Object System.Drawing.Point(20, 14)
$hdrLbl.AutoSize  = $true
$hdr.Controls.Add($hdrLbl)
$form.Controls.Add($hdr)

function New-MenuBtn {
    param([string]$Text, [int]$Y, [System.Drawing.Color]$Bg)
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text      = $Text
    $btn.Location  = New-Object System.Drawing.Point(50, $Y)
    $btn.Size      = New-Object System.Drawing.Size(340, 60)
    $btn.FlatStyle = 'Flat'
    $btn.BackColor = $Bg
    $btn.ForeColor = [System.Drawing.Color]::White
    $btn.FlatAppearance.BorderSize = 0
    $btn.Font      = New-Object System.Drawing.Font('Meiryo UI', 13, [System.Drawing.FontStyle]::Bold)
    $btn.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $form.Controls.Add($btn)
    return $btn
}

$btnC = New-MenuBtn '得意先マスタ' 90  $C_NAVY
$btnE = New-MenuBtn '担当者マスタ' 168 $C_BLUE
$btnD = New-MenuBtn '部門マスタ'   246 $C_GREEN

$script:ScriptDir = $PSScriptRoot

$btnC.Add_Click({
    Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',(Join-Path $script:ScriptDir 'customers_app.ps1'))
})
$btnE.Add_Click({
    Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',(Join-Path $script:ScriptDir 'employee_app.ps1'))
})
$btnD.Add_Click({
    Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',(Join-Path $script:ScriptDir 'division_app.ps1'))
})

[System.Windows.Forms.Application]::Run($form)
