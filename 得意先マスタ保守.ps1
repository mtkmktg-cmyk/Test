# 得意先マスタ保守
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# DB接続設定
$DB_HOST     = "localhost"
$DB_PORT     = "5432"
$DB_NAME     = "Test"
$DB_USER     = "postgres"
$DB_PASSWORD = "postgres"
$PSQL        = "C:\Program Files\PostgreSQL\18\bin\psql.exe"

function Invoke-SQL {
    param([string]$Sql)
    $env:PGPASSWORD = $DB_PASSWORD
    $result = & $PSQL -h $DB_HOST -p $DB_PORT -U $DB_USER -d $DB_NAME `
        --no-align --tuples-only --field-separator="`t" -c $Sql 2>&1
    return $result
}

function Get-Customers {
    $rows = Invoke-SQL "SELECT customer_id, name, short_name, kana_name, postal_code, address1, address2, tel, fax, mail FROM customers ORDER BY customer_id;"
    $list = @()
    foreach ($row in $rows) {
        if ($row -and $row.Trim() -ne "") {
            $cols = $row -split "`t"
            if ($cols.Count -ge 1) {
                $list += ,@($cols[0], $cols[1], $cols[2], $cols[3], $cols[4], $cols[5], $cols[6], $cols[7], $cols[8], $cols[9])
            }
        }
    }
    return $list
}

function Show-EditDialog {
    param(
        [string]$Title,
        [hashtable]$Data = @{}
    )

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = $Title
    $dialog.Size = New-Object System.Drawing.Size(480, 420)
    $dialog.StartPosition = "CenterParent"
    $dialog.FormBorderStyle = "FixedDialog"
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false

    $fields = @(
        @{Label="得意先コード *"; Key="customer_id"},
        @{Label="得意先名";       Key="name"},
        @{Label="略名";           Key="short_name"},
        @{Label="カナ名";         Key="kana_name"},
        @{Label="郵便番号";       Key="postal_code"},
        @{Label="住所1";          Key="address1"},
        @{Label="住所2";          Key="address2"},
        @{Label="電話番号";       Key="tel"},
        @{Label="FAX";            Key="fax"},
        @{Label="メールアドレス"; Key="mail"}
    )

    $controls = @{}
    $y = 15
    foreach ($f in $fields) {
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $f.Label
        $lbl.Location = New-Object System.Drawing.Point(15, ($y + 3))
        $lbl.Size = New-Object System.Drawing.Size(110, 20)
        $dialog.Controls.Add($lbl)

        $txt = New-Object System.Windows.Forms.TextBox
        $txt.Location = New-Object System.Drawing.Point(130, $y)
        $txt.Size = New-Object System.Drawing.Size(310, 22)
        $txt.Text = if ($Data.ContainsKey($f.Key)) { $Data[$f.Key] } else { "" }
        if ($f.Key -eq "customer_id" -and $Data.ContainsKey("customer_id") -and $Data["customer_id"] -ne "") {
            $txt.ReadOnly = $true
            $txt.BackColor = [System.Drawing.Color]::LightGray
        }
        $dialog.Controls.Add($txt)
        $controls[$f.Key] = $txt
        $y += 33
    }

    # ボタン
    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Text = "保存"
    $btnOK.Location = New-Object System.Drawing.Point(230, ($y + 5))
    $btnOK.Size = New-Object System.Drawing.Size(90, 30)
    $btnOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dialog.Controls.Add($btnOK)
    $dialog.AcceptButton = $btnOK

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "キャンセル"
    $btnCancel.Location = New-Object System.Drawing.Point(335, ($y + 5))
    $btnCancel.Size = New-Object System.Drawing.Size(90, 30)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dialog.Controls.Add($btnCancel)
    $dialog.CancelButton = $btnCancel

    $result = $dialog.ShowDialog()

    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        if ($controls["customer_id"].Text.Trim() -eq "") {
            [System.Windows.Forms.MessageBox]::Show("得意先コードは必須です。", "入力エラー", "OK", "Warning")
            return $null
        }
        $out = @{}
        foreach ($f in $fields) {
            $out[$f.Key] = $controls[$f.Key].Text.Trim()
        }
        return $out
    }
    return $null
}

function Escape-SQL {
    param([string]$val)
    return $val.Replace("'", "''")
}

# ── メインフォーム ──────────────────────────────────────

$form = New-Object System.Windows.Forms.Form
$form.Text = "得意先マスタ保守"
$form.Size = New-Object System.Drawing.Size(1000, 560)
$form.StartPosition = "CenterScreen"
$form.Font = New-Object System.Drawing.Font("Meiryo UI", 9)

# ツールバー
$toolBar = New-Object System.Windows.Forms.Panel
$toolBar.Dock = "Top"
$toolBar.Height = 45
$toolBar.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
$form.Controls.Add($toolBar)

function New-ToolButton {
    param([string]$Text, [int]$X)
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = $Text
    $btn.Location = New-Object System.Drawing.Point($X, 8)
    $btn.Size = New-Object System.Drawing.Size(90, 30)
    $btn.FlatStyle = "Flat"
    return $btn
}

$btnNew    = New-ToolButton "新規登録" 10
$btnEdit   = New-ToolButton "修正" 105
$btnDelete = New-ToolButton "削除" 200
$btnRefresh = New-ToolButton "更新" 295

$toolBar.Controls.Add($btnNew)
$toolBar.Controls.Add($btnEdit)
$toolBar.Controls.Add($btnDelete)
$toolBar.Controls.Add($btnRefresh)

# 検索バー
$lblSearch = New-Object System.Windows.Forms.Label
$lblSearch.Text = "検索:"
$lblSearch.Location = New-Object System.Drawing.Point(410, 14)
$lblSearch.Size = New-Object System.Drawing.Size(40, 20)
$toolBar.Controls.Add($lblSearch)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Location = New-Object System.Drawing.Point(455, 11)
$txtSearch.Size = New-Object System.Drawing.Size(200, 22)
$toolBar.Controls.Add($txtSearch)

$btnSearch = New-ToolButton "検索" 660
$toolBar.Controls.Add($btnSearch)

$btnClear = New-ToolButton "クリア" 755
$toolBar.Controls.Add($btnClear)

# DataGridView
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = "Fill"
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.SelectionMode = "FullRowSelect"
$grid.MultiSelect = $false
$grid.AutoSizeColumnsMode = "Fill"
$grid.ColumnHeadersHeightSizeMode = "AutoSize"
$grid.RowHeadersVisible = $false
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(245, 245, 255)
$form.Controls.Add($grid)

# ステータスバー
$statusBar = New-Object System.Windows.Forms.StatusStrip
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text = "準備完了"
$statusBar.Items.Add($statusLabel) | Out-Null
$form.Controls.Add($statusBar)

# カラム定義
$columns = @(
    @{Header="得意先コード"; Field="customer_id"; Width=90},
    @{Header="得意先名";     Field="name";        Width=150},
    @{Header="略名";         Field="short_name";  Width=100},
    @{Header="カナ名";       Field="kana_name";   Width=120},
    @{Header="郵便番号";     Field="postal_code"; Width=80},
    @{Header="住所1";        Field="address1";    Width=150},
    @{Header="住所2";        Field="address2";    Width=120},
    @{Header="電話番号";     Field="tel";         Width=100},
    @{Header="FAX";          Field="fax";         Width=100},
    @{Header="メール";       Field="mail";        Width=150}
)

foreach ($col in $columns) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.HeaderText = $col.Header
    $c.Name       = $col.Field
    $c.FillWeight = $col.Width
    $grid.Columns.Add($c) | Out-Null
}

# データ読み込み
function Load-Grid {
    param([string]$Filter = "")
    $grid.Rows.Clear()
    $customers = Get-Customers
    $count = 0
    foreach ($c in $customers) {
        if ($Filter -eq "" -or ($c -join " ") -match [regex]::Escape($Filter)) {
            $grid.Rows.Add($c) | Out-Null
            $count++
        }
    }
    $statusLabel.Text = "${count} 件"
}

# ── イベント ─────────────────────────────────────────

$btnRefresh.Add_Click({ Load-Grid })

$btnSearch.Add_Click({ Load-Grid $txtSearch.Text })

$txtSearch.Add_KeyDown({
    if ($_.KeyCode -eq "Return") { Load-Grid $txtSearch.Text }
})

$btnClear.Add_Click({
    $txtSearch.Text = ""
    Load-Grid
})

$btnNew.Add_Click({
    $data = Show-EditDialog "新規登録"
    if ($data) {
        $id   = Escape-SQL $data["customer_id"]
        $nm   = Escape-SQL $data["name"]
        $sn   = Escape-SQL $data["short_name"]
        $kn   = Escape-SQL $data["kana_name"]
        $pc   = Escape-SQL $data["postal_code"]
        $a1   = Escape-SQL $data["address1"]
        $a2   = Escape-SQL $data["address2"]
        $tel  = Escape-SQL $data["tel"]
        $fax  = Escape-SQL $data["fax"]
        $mail = Escape-SQL $data["mail"]
        $sql  = "INSERT INTO customers(customer_id,name,short_name,kana_name,postal_code,address1,address2,tel,fax,mail) VALUES('$id','$nm','$sn','$kn','$pc','$a1','$a2','$tel','$fax','$mail');"
        $res  = Invoke-SQL $sql
        if ($res -match "ERROR") {
            [System.Windows.Forms.MessageBox]::Show("登録エラー:`n$res", "エラー", "OK", "Error")
        } else {
            Load-Grid $txtSearch.Text
            $statusLabel.Text = "登録しました: $($data['customer_id'])"
        }
    }
})

$btnEdit.Add_Click({
    if ($grid.SelectedRows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("修正する行を選択してください。", "確認", "OK", "Information")
        return
    }
    $row = $grid.SelectedRows[0]
    $data = @{
        customer_id = $row.Cells["customer_id"].Value
        name        = $row.Cells["name"].Value
        short_name  = $row.Cells["short_name"].Value
        kana_name   = $row.Cells["kana_name"].Value
        postal_code = $row.Cells["postal_code"].Value
        address1    = $row.Cells["address1"].Value
        address2    = $row.Cells["address2"].Value
        tel         = $row.Cells["tel"].Value
        fax         = $row.Cells["fax"].Value
        mail        = $row.Cells["mail"].Value
    }
    $updated = Show-EditDialog "得意先修正" $data
    if ($updated) {
        $id   = Escape-SQL $updated["customer_id"]
        $nm   = Escape-SQL $updated["name"]
        $sn   = Escape-SQL $updated["short_name"]
        $kn   = Escape-SQL $updated["kana_name"]
        $pc   = Escape-SQL $updated["postal_code"]
        $a1   = Escape-SQL $updated["address1"]
        $a2   = Escape-SQL $updated["address2"]
        $tel  = Escape-SQL $updated["tel"]
        $fax  = Escape-SQL $updated["fax"]
        $mail = Escape-SQL $updated["mail"]
        $sql  = "UPDATE customers SET name='$nm',short_name='$sn',kana_name='$kn',postal_code='$pc',address1='$a1',address2='$a2',tel='$tel',fax='$fax',mail='$mail' WHERE customer_id='$id';"
        $res  = Invoke-SQL $sql
        if ($res -match "ERROR") {
            [System.Windows.Forms.MessageBox]::Show("更新エラー:`n$res", "エラー", "OK", "Error")
        } else {
            Load-Grid $txtSearch.Text
            $statusLabel.Text = "更新しました: $id"
        }
    }
})

$btnDelete.Add_Click({
    if ($grid.SelectedRows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("削除する行を選択してください。", "確認", "OK", "Information")
        return
    }
    $row = $grid.SelectedRows[0]
    $id  = $row.Cells["customer_id"].Value
    $nm  = $row.Cells["name"].Value
    $ans = [System.Windows.Forms.MessageBox]::Show(
        "以下の得意先を削除します。よろしいですか?`n`nコード: $id`n名前: $nm",
        "削除確認", "YesNo", "Warning")
    if ($ans -eq "Yes") {
        $eid = Escape-SQL $id
        $res = Invoke-SQL "DELETE FROM customers WHERE customer_id='$eid';"
        if ($res -match "ERROR") {
            [System.Windows.Forms.MessageBox]::Show("削除エラー:`n$res", "エラー", "OK", "Error")
        } else {
            Load-Grid $txtSearch.Text
            $statusLabel.Text = "削除しました: $id"
        }
    }
})

$grid.Add_DoubleClick({
    $btnEdit.PerformClick()
})

# 起動時データ読み込み
Load-Grid

[System.Windows.Forms.Application]::Run($form)
