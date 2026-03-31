. (Join-Path $PSScriptRoot strings.ps1)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$DB_HOST     = 'localhost'
$DB_PORT     = '5432'
$DB_NAME     = 'Test'
$DB_USER     = 'postgres'
$DB_PASSWORD = 'postgres'
$PSQL        = 'C:\Program Files\PostgreSQL\18\bin\psql.exe'
$SEP         = [char]30   # ASCII RS (レコード区切り文字 - データには出現しない)

# ---- DB関数 ----

function Invoke-SQL {
    param([string]$Sql)
    $env:PGPASSWORD       = $DB_PASSWORD
    $env:PGCLIENTENCODING = 'SJIS'
    $result = & $PSQL -h $DB_HOST -p $DB_PORT -U $DB_USER -d $DB_NAME `
        --no-align --tuples-only -F ([string]$SEP) -c $Sql 2>&1
    # ErrorRecord を除外して文字列のみ返す
    return $result | Where-Object { $_ -isnot [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ }
}

function Get-ColumnLabels {
    $sql = "SELECT c.column_name, COALESCE(pgd.description, c.column_name) FROM information_schema.columns c LEFT JOIN pg_class pc ON pc.relname = c.table_name LEFT JOIN pg_description pgd ON pgd.objoid = pc.oid AND pgd.objsubid = c.ordinal_position WHERE c.table_name = 'customers' ORDER BY c.ordinal_position;"
    $map = @{}
    foreach ($row in (Invoke-SQL $sql)) {
        if ($row -and $row.Trim() -ne '') {
            $cols = $row -split [regex]::Escape([string]$SEP)
            if ($cols.Count -ge 2) { $map[$cols[0].Trim()] = $cols[1].Trim() }
        }
    }
    return $map
}

function Get-Customers {
    param([string]$Filter = '')
    $cols = 'customer_id,name,short_name,kana_name,postal_code,address1,address2,tel,fax,mail'
    if ($Filter -ne '') {
        $f   = Escape-SQL $Filter
        $w   = "WHERE customer_id ILIKE '%$f%' OR name ILIKE '%$f%' OR short_name ILIKE '%$f%' OR kana_name ILIKE '%$f%' OR address1 ILIKE '%$f%' OR tel ILIKE '%$f%'"
        $sql = "SELECT $cols FROM customers $w ORDER BY customer_id;"
    } else {
        $sql = "SELECT $cols FROM customers ORDER BY customer_id;"
    }
    $list = @()
    foreach ($row in (Invoke-SQL $sql)) {
        if ($row -and $row.Trim() -ne '') {
            $c      = $row -split [regex]::Escape([string]$SEP)
            $p      = @($c) + ('','','','','','','','','','') * 1
            $list  += ,@($p[0],$p[1],$p[2],$p[3],$p[4],$p[5],$p[6],$p[7],$p[8],$p[9])
        }
    }
    return $list
}

function Escape-SQL {
    param([string]$val)
    if ($null -eq $val) { return '' }
    return $val.Replace("'", "''")
}

# ---- 入力ダイアログ ----

function Show-EditDialog {
    param([string]$Title, [hashtable]$Data = @{})

    $isNew = (-not $Data.ContainsKey('customer_id')) -or ($Data['customer_id'] -eq '')

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = $Title
    $dlg.Size            = New-Object System.Drawing.Size(520, 460)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox     = $false
    $dlg.MinimizeBox     = $false
    $dlg.BackColor       = [System.Drawing.Color]::WhiteSmoke
    $dlg.Font            = New-Object System.Drawing.Font('Meiryo UI', 9)

    # タイトル帯
    $hdr = New-Object System.Windows.Forms.Panel
    $hdr.Dock      = 'Top'
    $hdr.Height    = 36
    $hdr.BackColor = [System.Drawing.Color]::FromArgb(30,58,95)
    $lhdr = New-Object System.Windows.Forms.Label
    $lhdr.Text      = $Title
    $lhdr.ForeColor = [System.Drawing.Color]::White
    $lhdr.Font      = New-Object System.Drawing.Font('Meiryo UI', 10, [System.Drawing.FontStyle]::Bold)
    $lhdr.Location  = New-Object System.Drawing.Point(12, 8)
    $lhdr.AutoSize  = $true
    $hdr.Controls.Add($lhdr)
    $dlg.Controls.Add($hdr)

    $keys = @('customer_id','name','short_name','kana_name','postal_code','address1','address2','tel','fax','mail')
    $controls = @{}
    $y = 50
    foreach ($key in $keys) {
        $lbl = if ($script:ColLabels.ContainsKey($key)) { $script:ColLabels[$key] } else { $key }
        if ($key -eq 'customer_id') { $lbl = $lbl + ' *' }

        $l = New-Object System.Windows.Forms.Label
        $l.Text      = $lbl
        $l.Location  = New-Object System.Drawing.Point(20, ($y + 4))
        $l.Size      = New-Object System.Drawing.Size(115, 20)
        $l.ForeColor = [System.Drawing.Color]::FromArgb(60,60,60)
        $dlg.Controls.Add($l)

        $t = New-Object System.Windows.Forms.TextBox
        $t.Location    = New-Object System.Drawing.Point(140, $y)
        $t.Size        = New-Object System.Drawing.Size(330, 24)
        $t.BorderStyle = 'FixedSingle'
        $t.Text = if ($Data.ContainsKey($key) -and $null -ne $Data[$key]) { $Data[$key] } else { '' }
        if ($key -eq 'customer_id' -and -not $isNew) {
            $t.ReadOnly  = $true
            $t.BackColor = [System.Drawing.Color]::FromArgb(225,225,225)
            $t.ForeColor = [System.Drawing.Color]::FromArgb(80,80,80)
        }
        $dlg.Controls.Add($t)
        $controls[$key] = $t
        $y += 34
    }

    # ボタンパネル
    $btnPanel = New-Object System.Windows.Forms.Panel
    $btnPanel.Dock      = 'Bottom'
    $btnPanel.Height    = 52
    $btnPanel.BackColor = [System.Drawing.Color]::FromArgb(240,240,240)
    $dlg.Controls.Add($btnPanel)

    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Text      = $L_SAVE
    $btnOK.Size      = New-Object System.Drawing.Size(100, 32)
    $btnOK.Location  = New-Object System.Drawing.Point(290, 10)
    $btnOK.FlatStyle = 'Flat'
    $btnOK.BackColor = [System.Drawing.Color]::FromArgb(40,167,69)
    $btnOK.ForeColor = [System.Drawing.Color]::White
    $btnOK.FlatAppearance.BorderSize = 0
    $btnOK.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $btnPanel.Controls.Add($btnOK)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text         = $L_CANCEL
    $btnCancel.Size         = New-Object System.Drawing.Size(100, 32)
    $btnCancel.Location     = New-Object System.Drawing.Point(400, 10)
    $btnCancel.FlatStyle    = 'Flat'
    $btnCancel.BackColor    = [System.Drawing.Color]::FromArgb(108,117,125)
    $btnCancel.ForeColor    = [System.Drawing.Color]::White
    $btnCancel.FlatAppearance.BorderSize = 0
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Cursor       = [System.Windows.Forms.Cursors]::Hand
    $btnPanel.Controls.Add($btnCancel)
    $dlg.CancelButton = $btnCancel

    # 保存ボタンは検証後に閉じる（DialogResultをここでは設定しない）
    $btnOK.Add_Click({
        if ($controls['customer_id'].Text.Trim() -eq '') {
            [System.Windows.Forms.MessageBox]::Show($MSG_CODE_REQUIRED, $L_INPUT_ERR, 'OK', 'Warning') | Out-Null
            $controls['customer_id'].Focus()
            return
        }
        $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dlg.Close()
    })

    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $out = @{}
        foreach ($k in $keys) { $out[$k] = $controls[$k].Text.Trim() }
        return $out
    }
    return $null
}

# ---- カラムラベル読み込み ----
$script:ColLabels = Get-ColumnLabels

# ---- メインフォーム ----

$form = New-Object System.Windows.Forms.Form
$form.Text          = $TITLE
$form.Size          = New-Object System.Drawing.Size(1100, 640)
$form.StartPosition = 'CenterScreen'
$form.Font          = New-Object System.Drawing.Font('Meiryo UI', 9)
$form.BackColor     = [System.Drawing.Color]::WhiteSmoke

# ヘッダー帯
$header = New-Object System.Windows.Forms.Panel
$header.Dock      = 'Top'
$header.Height    = 48
$header.BackColor = [System.Drawing.Color]::FromArgb(30,58,95)
$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text      = $TITLE
$titleLabel.ForeColor = [System.Drawing.Color]::White
$titleLabel.Font      = New-Object System.Drawing.Font('Meiryo UI', 13, [System.Drawing.FontStyle]::Bold)
$titleLabel.Location  = New-Object System.Drawing.Point(16, 10)
$titleLabel.AutoSize  = $true
$header.Controls.Add($titleLabel)
$form.Controls.Add($header)

# ツールバー
$toolBar = New-Object System.Windows.Forms.Panel
$toolBar.Dock        = 'Top'
$toolBar.Height      = 50
$toolBar.BackColor   = [System.Drawing.Color]::FromArgb(248,249,250)
$form.Controls.Add($toolBar)

# ボーダー
$border = New-Object System.Windows.Forms.Panel
$border.Dock      = 'Top'
$border.Height    = 1
$border.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
$form.Controls.Add($border)

function New-ActionButton {
    param([string]$Text, [int]$X, [System.Drawing.Color]$Bg)
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text      = $Text
    $btn.Location  = New-Object System.Drawing.Point($X, 10)
    $btn.Size      = New-Object System.Drawing.Size(95, 32)
    $btn.FlatStyle = 'Flat'
    $btn.BackColor = $Bg
    $btn.ForeColor = [System.Drawing.Color]::White
    $btn.FlatAppearance.BorderSize = 0
    $btn.Cursor    = [System.Windows.Forms.Cursors]::Hand
    return $btn
}

$btnNew     = New-ActionButton $L_NEW    10  ([System.Drawing.Color]::FromArgb(40,167,69))
$btnEdit    = New-ActionButton $L_EDIT   112 ([System.Drawing.Color]::FromArgb(0,123,255))
$btnDelete  = New-ActionButton $L_DELETE 214 ([System.Drawing.Color]::FromArgb(220,53,69))
$btnRefresh = New-ActionButton $L_RELOAD 316 ([System.Drawing.Color]::FromArgb(108,117,125))
$toolBar.Controls.AddRange(@($btnNew,$btnEdit,$btnDelete,$btnRefresh))

$sep = New-Object System.Windows.Forms.Label
$sep.Location  = New-Object System.Drawing.Point(428, 8)
$sep.Size      = New-Object System.Drawing.Size(1, 34)
$sep.BackColor = [System.Drawing.Color]::FromArgb(200,200,200)
$toolBar.Controls.Add($sep)

$lblSearch = New-Object System.Windows.Forms.Label
$lblSearch.Text      = $L_SEARCH_LBL
$lblSearch.Location  = New-Object System.Drawing.Point(444, 17)
$lblSearch.Size      = New-Object System.Drawing.Size(45, 20)
$lblSearch.ForeColor = [System.Drawing.Color]::FromArgb(60,60,60)
$toolBar.Controls.Add($lblSearch)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Location    = New-Object System.Drawing.Point(494, 14)
$txtSearch.Size        = New-Object System.Drawing.Size(230, 24)
$txtSearch.BorderStyle = 'FixedSingle'
$toolBar.Controls.Add($txtSearch)

$btnSearch = New-ActionButton $L_SEARCH 732 ([System.Drawing.Color]::FromArgb(0,123,255))
$btnClear  = New-ActionButton $L_CLEAR  834 ([System.Drawing.Color]::FromArgb(108,117,125))
$toolBar.Controls.AddRange(@($btnSearch,$btnClear))

# 一覧タイトル
$gridTitlePanel = New-Object System.Windows.Forms.Panel
$gridTitlePanel.Dock      = 'Top'
$gridTitlePanel.Height    = 34
$gridTitlePanel.BackColor = [System.Drawing.Color]::FromArgb(236,240,246)
$gridTitlePanel.Padding   = New-Object System.Windows.Forms.Padding(0)

$gridTitleAccent = New-Object System.Windows.Forms.Panel
$gridTitleAccent.Dock      = 'Left'
$gridTitleAccent.Width     = 4
$gridTitleAccent.BackColor = [System.Drawing.Color]::FromArgb(30,58,95)
$gridTitlePanel.Controls.Add($gridTitleAccent)

$gridTitleLabel = New-Object System.Windows.Forms.Label
$gridTitleLabel.Text      = $L_LIST_TITLE
$gridTitleLabel.Font      = New-Object System.Drawing.Font('Meiryo UI', 10, [System.Drawing.FontStyle]::Bold)
$gridTitleLabel.ForeColor = [System.Drawing.Color]::FromArgb(30,58,95)
$gridTitleLabel.Location  = New-Object System.Drawing.Point(14, 7)
$gridTitleLabel.AutoSize  = $true
$gridTitlePanel.Controls.Add($gridTitleLabel)

$form.Controls.Add($gridTitlePanel)

# グリッド
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock                        = 'Fill'
$grid.ReadOnly                    = $true
$grid.AllowUserToAddRows          = $false
$grid.AllowUserToDeleteRows       = $false
$grid.SelectionMode               = 'FullRowSelect'
$grid.MultiSelect                 = $false
$grid.AutoSizeColumnsMode         = 'Fill'
$grid.ColumnHeadersHeightSizeMode = 'AutoSize'
$grid.RowHeadersVisible           = $false
$grid.BorderStyle                 = 'None'
$grid.CellBorderStyle             = 'SingleHorizontal'
$grid.GridColor                   = [System.Drawing.Color]::FromArgb(220,220,220)
$grid.BackgroundColor             = [System.Drawing.Color]::White
$grid.EnableHeadersVisualStyles   = $false
$grid.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(30,58,95)
$grid.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
$grid.ColumnHeadersDefaultCellStyle.Font      = New-Object System.Drawing.Font('Meiryo UI', 9, [System.Drawing.FontStyle]::Bold)
$grid.ColumnHeadersDefaultCellStyle.Padding   = New-Object System.Windows.Forms.Padding(6,0,0,0)
$grid.DefaultCellStyle.Padding               = New-Object System.Windows.Forms.Padding(6,0,0,0)
$grid.DefaultCellStyle.SelectionBackColor    = [System.Drawing.Color]::FromArgb(173,214,255)
$grid.DefaultCellStyle.SelectionForeColor    = [System.Drawing.Color]::Black
$grid.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(245,248,255)
$grid.RowTemplate.Height = 26
$form.Controls.Add($grid)

# ステータスバー
$statusBar   = New-Object System.Windows.Forms.StatusStrip
$statusBar.BackColor = [System.Drawing.Color]::FromArgb(30,58,95)
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.ForeColor = [System.Drawing.Color]::White
$statusLabel.Text = $L_READY
$statusBar.Items.Add($statusLabel) | Out-Null
$form.Controls.Add($statusBar)

# カラム定義
$colDefs = @(
    [pscustomobject]@{N='customer_id'; W=70 },
    [pscustomobject]@{N='name';        W=160},
    [pscustomobject]@{N='short_name';  W=100},
    [pscustomobject]@{N='kana_name';   W=120},
    [pscustomobject]@{N='postal_code'; W=70 },
    [pscustomobject]@{N='address1';    W=160},
    [pscustomobject]@{N='address2';    W=120},
    [pscustomobject]@{N='tel';         W=90 },
    [pscustomobject]@{N='fax';         W=90 },
    [pscustomobject]@{N='mail';        W=150}
)
foreach ($d in $colDefs) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.HeaderText = if ($script:ColLabels.ContainsKey($d.N)) { $script:ColLabels[$d.N] } else { $d.N }
    $c.Name       = $d.N
    $c.FillWeight = $d.W
    $grid.Columns.Add($c) | Out-Null
}

# ---- データ読み込み ----

function Load-Grid {
    param([string]$Filter = '')
    $grid.Rows.Clear()
    $count = 0
    foreach ($r in (Get-Customers $Filter)) {
        $grid.Rows.Add($r) | Out-Null
        $count++
    }
    if ($Filter -ne '') {
        $gridTitleLabel.Text = "$L_LIST_TITLE  [$L_SEARCH : $Filter]"
        $statusLabel.Text    = "$count $L_RECORDS  [$L_SEARCH : $Filter]"
    } else {
        $gridTitleLabel.Text = $L_LIST_TITLE
        $statusLabel.Text    = "$count $L_RECORDS"
    }
}

# ---- イベント ----

$btnRefresh.Add_Click({ Load-Grid })
$btnSearch.Add_Click({ Load-Grid $txtSearch.Text.Trim() })
$txtSearch.Add_KeyDown({ if ($_.KeyCode -eq 'Return') { Load-Grid $txtSearch.Text.Trim() } })
$btnClear.Add_Click({ $txtSearch.Text = ''; Load-Grid })

$btnNew.Add_Click({
    $data = Show-EditDialog $L_NEW
    if ($null -ne $data) {
        $id  = Escape-SQL $data['customer_id']
        $nm  = Escape-SQL $data['name']
        $sn  = Escape-SQL $data['short_name']
        $kn  = Escape-SQL $data['kana_name']
        $pc  = Escape-SQL $data['postal_code']
        $a1  = Escape-SQL $data['address1']
        $a2  = Escape-SQL $data['address2']
        $tel = Escape-SQL $data['tel']
        $fax = Escape-SQL $data['fax']
        $ml  = Escape-SQL $data['mail']
        $sql = "INSERT INTO customers(customer_id,name,short_name,kana_name,postal_code,address1,address2,tel,fax,mail) VALUES('$id','$nm','$sn','$kn','$pc','$a1','$a2','$tel','$fax','$ml');"
        $res = Invoke-SQL $sql
        if ($res -match 'ERROR') {
            [System.Windows.Forms.MessageBox]::Show($MSG_INSERT_ERR + ($res -join "`n"), $L_ERR, 'OK', 'Error') | Out-Null
        } else {
            Load-Grid $txtSearch.Text.Trim()
            $statusLabel.Text = $MSG_INSERTED + $data['customer_id']
        }
    }
})

$btnEdit.Add_Click({
    if ($grid.SelectedRows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($MSG_SELECT_EDIT, $L_INFO, 'OK', 'Information') | Out-Null
        return
    }
    $row  = $grid.SelectedRows[0]
    $data = @{
        customer_id = $row.Cells['customer_id'].Value
        name        = $row.Cells['name'].Value
        short_name  = $row.Cells['short_name'].Value
        kana_name   = $row.Cells['kana_name'].Value
        postal_code = $row.Cells['postal_code'].Value
        address1    = $row.Cells['address1'].Value
        address2    = $row.Cells['address2'].Value
        tel         = $row.Cells['tel'].Value
        fax         = $row.Cells['fax'].Value
        mail        = $row.Cells['mail'].Value
    }
    $upd = Show-EditDialog $L_EDIT_TITLE $data
    if ($null -ne $upd) {
        $id  = Escape-SQL $upd['customer_id']
        $nm  = Escape-SQL $upd['name']
        $sn  = Escape-SQL $upd['short_name']
        $kn  = Escape-SQL $upd['kana_name']
        $pc  = Escape-SQL $upd['postal_code']
        $a1  = Escape-SQL $upd['address1']
        $a2  = Escape-SQL $upd['address2']
        $tel = Escape-SQL $upd['tel']
        $fax = Escape-SQL $upd['fax']
        $ml  = Escape-SQL $upd['mail']
        $sql = "UPDATE customers SET name='$nm',short_name='$sn',kana_name='$kn',postal_code='$pc',address1='$a1',address2='$a2',tel='$tel',fax='$fax',mail='$ml' WHERE customer_id='$id';"
        $res = Invoke-SQL $sql
        if ($res -match 'ERROR') {
            [System.Windows.Forms.MessageBox]::Show($MSG_UPDATE_ERR + ($res -join "`n"), $L_ERR, 'OK', 'Error') | Out-Null
        } else {
            Load-Grid $txtSearch.Text.Trim()
            $statusLabel.Text = $MSG_UPDATED + $id
        }
    }
})

$btnDelete.Add_Click({
    if ($grid.SelectedRows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show($MSG_SELECT_DEL, $L_INFO, 'OK', 'Information') | Out-Null
        return
    }
    $row = $grid.SelectedRows[0]
    $id  = $row.Cells['customer_id'].Value
    $nm  = $row.Cells['name'].Value
    $ans = [System.Windows.Forms.MessageBox]::Show(
        $MSG_DEL_CONFIRM + "`n`n" + $L_CODE_LBL + $id + "`n" + $L_NAME_LBL + $nm,
        $L_DEL_TITLE, 'YesNo', 'Warning')
    if ($ans -eq 'Yes') {
        $res = Invoke-SQL "DELETE FROM customers WHERE customer_id='$(Escape-SQL $id)';"
        if ($res -match 'ERROR') {
            [System.Windows.Forms.MessageBox]::Show($MSG_DELETE_ERR + ($res -join "`n"), $L_ERR, 'OK', 'Error') | Out-Null
        } else {
            Load-Grid $txtSearch.Text.Trim()
            $statusLabel.Text = $MSG_DELETED + $id
        }
    }
})

$grid.Add_DoubleClick({ $btnEdit.PerformClick() })

Load-Grid
[System.Windows.Forms.Application]::Run($form)
