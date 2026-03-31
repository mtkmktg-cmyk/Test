$utf8bom = New-Object System.Text.UTF8Encoding($true)
$s = [System.IO.File]::ReadAllText('C:\Users\189113\Desktop\test\strings.ps1', [System.Text.Encoding]::UTF8)
$s += "`n`$L_LIST_TITLE = '得意先一覧'"
[System.IO.File]::WriteAllText('C:\Users\189113\Desktop\test\strings.ps1', $s, $utf8bom)
Write-Host 'done'
