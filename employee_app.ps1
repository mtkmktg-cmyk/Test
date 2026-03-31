Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$DB_HOST     = 'localhost'
$DB_PORT     = '5432'
$DB_NAME     = 'Test'
$DB_USER     = 'postgres'
$DB_PASSWORD = 'postgres'
$PSQL        = 'C:\Program Files\PostgreSQL\18\bin\psql.exe'
$SEP         = [char]30

# ラベル定義
$TITLE         = '担当者マスタ保守'
$L_LIST_TITLE  = '担当者一覧'
$L_NEW         = '新規登録'
$L_EDIT        = '修正'
$L_DELETE      = '削除'
$L_RELOAD      = '更新'
$L_SEARCH_LBL  = '検索:'
$L_SEARCH      = '検索'
$L_CLEAR       = 'クリア'
$L_SAVE        = '保存'
$L_CANCEL      = 'キャンセル'
$L_READY       = '準備完了'
$L_RECORDS     = '件'
$L_ERR         = 'エラー'
$L_INFO        = '確認'
$L_INPUT_ERR   = '入力エラー'
$L_EDIT_TITLE  = '担当者修正'
$L_DEL_TITLE   = '削除確認'
$L_CODE_LBL    = 'コード: '
$L_NAME_LBL    = '名前: '
$MSG_CODE_REQUIRED = '担当者コードは必須です。'
$MSG_SELECT_EDIT   = '修正する行を選択してください。'
$MSG_SELECT_DEL    = '削除する行を選択してください。'
$MSG_DEL_CONFIRM   = '以下の担当者を削除します。よろしいですか?'
$MSG_INSERT_ERR    = '登録エラー: '
$MSG_UPDATE_ERR    = '更新エラー: '
$MSG_DELETE_ERR    = '削除エラー: '
$MSG_INSERTED      = '登録しました: '
$MSG_UPDATED       = '更新しました: '
$MSG_DELETED       = '削除しました: '

# カラムラベル（日本語固定）
$script:ColLabels = @{
    employee_id = '担当者コード'
    name        = '担当者名'
    kana_name   = 'カナ名'
    division_id = '部門コード'
    tel         = '電話番号'
    mail        = 'メールアドレス'
}

# ---- DB関数 ----

function Invoke-SQL {
    param([string]$Sql)
    $env:PGPASSWORD       = $DB_PASSWORD
    $env:PGCLIENTENCODING = 'SJIS'
    $result = & $PSQL -h $DB_HOST -p $DB_PORT -U $DB_USER -d $DB_NAME `
        --no-align --tuples-only -F ([string]$SEP) -c $Sql 2>&1
    return $result | Where-Object { $_ -isnot [System.Management.Automation.ErrorRecord] } | ForEach-Object { [string]$_ }
}

function Escape-SQL {
    param([string]$val)
    if ($null -eq $val) { return '' }
    return $val.Replace("'", "''")
}

function Get-Employees {
    param([string]$Filter = '')
    $cols = 'employee_id,name,kana_name,division_id,tel,mail'
    if ($Filter -ne '') {
        $f   = Escape-SQL $Filter
        $w   = "WHERE employee_id ILIKE '%$f%' OR name ILIKE '%$f%' OR kana_name ILIKE '%$f%' OR division_id ILIKE '%$f%'"
        $sql = "SELECT $cols FROM employee $w ORDER BY employee_id;"
    } else {
        $sql = "SELECT $cols FROM employee ORDER BY employee_id;"
    }
    $list = @()
    foreach ($row in (Invoke-SQL $sql)) {
        if ($row -and $row.Trim() -ne '') {
            $c     = $row -split [regex]::Escape([string]$SEP)
            $p     = @($c) + ('','','','','','') * 1
            $list += ,@($p[0],$p[1],$p[2],$p[3],$p[4],$p[5])
        }
    }
    return $list
}

# ---- 入力ダイアログ ----

function Show-EditDialog {
    param([string]$Title, [hashtable]$Data = @{})

    $isNew = (-not $Data.ContainsKey('employee_id')) -or ($Data['employee_id'] -eq '')

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = $Title
    $dlg.Size            = New-Object System.Drawing.Size(520, 330)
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

    $keys = @('employee_id','name','kana_name','division_id','tel','mail')
    $controls = @{}
    $y = 50
    foreach ($key in $keys) {
        $lbl = if ($script:ColLabels.ContainsKey($key)) { $script:ColLabels[$key] } else { $key }
        if ($key -eq 'employee_id') { $lbl = $lbl + ' *' }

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
        if ($key -eq 'employee_id' -and -not $isNew) {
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

    $btnOK.Add_Click({
        if ($controls['employee_id'].Text.Trim() -eq '') {
            [System.Windows.Forms.MessageBox]::Show($MSG_CODE_REQUIRED, $L_INPUT_ERR, 'OK', 'Warning') | Out-Null
            $controls['employee_id'].Focus()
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

# ---- メインフォーム ----

$form = New-Object System.Windows.Forms.Form
$form.Text          = $TITLE
$form.Size          = New-Object System.Drawing.Size(900, 580)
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
$toolBar.Dock      = 'Top'
$toolBar.Height    = 50
$toolBar.BackColor = [System.Drawing.Color]::FromArgb(248,249,250)
$form.Controls.Add($toolBar)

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
$txtSearch.Size        = New-Object System.Drawing.Size(200, 24)
$txtSearch.BorderStyle = 'FixedSingle'
$toolBar.Controls.Add($txtSearch)

$btnSearch = New-ActionButton $L_SEARCH 700 ([System.Drawing.Color]::FromArgb(0,123,255))
$btnClear  = New-ActionButton $L_CLEAR  802 ([System.Drawing.Color]::FromArgb(108,117,125))
$toolBar.Controls.AddRange(@($btnSearch,$btnClear))

# 一覧タイトル
$gridTitlePanel = New-Object System.Windows.Forms.Panel
$gridTitlePanel.Dock      = 'Top'
$gridTitlePanel.Height    = 34
$gridTitlePanel.BackColor = [System.Drawing.Color]::FromArgb(236,240,246)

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
    [pscustomobject]@{N='employee_id'; W=80 },
    [pscustomobject]@{N='name';        W=160},
    [pscustomobject]@{N='kana_name';   W=140},
    [pscustomobject]@{N='division_id'; W=90 },
    [pscustomobject]@{N='tel';         W=110},
    [pscustomobject]@{N='mail';        W=180}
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
    foreach ($r in (Get-Employees $Filter)) {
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
        $id  = Escape-SQL $data['employee_id']
        $nm  = Escape-SQL $data['name']
        $kn  = Escape-SQL $data['kana_name']
        $dv  = Escape-SQL $data['division_id']
        $tel = Escape-SQL $data['tel']
        $ml  = Escape-SQL $data['mail']
        $sql = "INSERT INTO employee(employee_id,name,kana_name,division_id,tel,mail) VALUES('$id','$nm','$kn','$dv','$tel','$ml');"
        $res = Invoke-SQL $sql
        if ($res -match 'ERROR') {
            [System.Windows.Forms.MessageBox]::Show($MSG_INSERT_ERR + ($res -join "`n"), $L_ERR, 'OK', 'Error') | Out-Null
        } else {
            Load-Grid $txtSearch.Text.Trim()
            $statusLabel.Text = $MSG_INSERTED + $data['employee_id']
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
        employee_id = $row.Cells['employee_id'].Value
        name        = $row.Cells['name'].Value
        kana_name   = $row.Cells['kana_name'].Value
        division_id = $row.Cells['division_id'].Value
        tel         = $row.Cells['tel'].Value
        mail        = $row.Cells['mail'].Value
    }
    $upd = Show-EditDialog $L_EDIT_TITLE $data
    if ($null -ne $upd) {
        $id  = Escape-SQL $upd['employee_id']
        $nm  = Escape-SQL $upd['name']
        $kn  = Escape-SQL $upd['kana_name']
        $dv  = Escape-SQL $upd['division_id']
        $tel = Escape-SQL $upd['tel']
        $ml  = Escape-SQL $upd['mail']
        $sql = "UPDATE employee SET name='$nm',kana_name='$kn',division_id='$dv',tel='$tel',mail='$ml' WHERE employee_id='$id';"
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
    $id  = $row.Cells['employee_id'].Value
    $nm  = $row.Cells['name'].Value
    $ans = [System.Windows.Forms.MessageBox]::Show(
        $MSG_DEL_CONFIRM + "`n`n" + $L_CODE_LBL + $id + "`n" + $L_NAME_LBL + $nm,
        $L_DEL_TITLE, 'YesNo', 'Warning')
    if ($ans -eq 'Yes') {
        $res = Invoke-SQL "DELETE FROM employee WHERE employee_id='$(Escape-SQL $id)';"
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
