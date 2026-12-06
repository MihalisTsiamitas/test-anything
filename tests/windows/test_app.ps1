# Δοκιμαστική εφαρμογή «Robot Test ERP» για τη δοκιμή του test-anything σε ΠΡΑΓΜΑΤΙΚΑ Windows.
# Μοιάζει με απλό ERP: μενού, παράθυρο παραγγελίας που αργεί 1 δευτ. να ανοίξει, πεδία, γραμμές
# παραγγελίας (5 ορατές, οι υπόλοιπες με κύλιση), κουμπί που ενεργοποιείται, μηνύματα επιτυχίας και
# σφάλματος, γραμμή κατάστασης. Ό,τι αποθηκεύει το γράφει στο -OutFile, ώστε η δοκιμή να ελέγξει
# τι παρέλαβε ΠΡΑΓΜΑΤΙΚΑ η εφαρμογή. Δεν αγγίζει τίποτα άλλο στον υπολογιστή.
param([string]$OutFile = "$env:TEMP\robot_test_received.csv")

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$global:RT = @{ Next = 5001; Known = @('CUST001', 'CUST002', 'CUST003'); Out = $OutFile }
[System.IO.File]::WriteAllText($OutFile, "Αριθμός;Πελάτης;Ημερομηνία;Είδος;Ποσότητα;Τιμή`r`n",
                               (New-Object System.Text.UTF8Encoding($true)))

function global:New-Label([string]$Text, [int]$X, [int]$Y, [int]$Tab) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.AutoSize = $true
    $l.TabIndex = $Tab
    return $l
}

function global:New-Box([int]$X, [int]$Y, [int]$Width, [int]$Tab) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($X, $Y)
    $t.Width = $Width
    $t.TabIndex = $Tab
    return $t
}

function global:Show-Message([string]$Text, [string]$Title, [string]$Icon) {
    [void][System.Windows.Forms.MessageBox]::Show($Text, $Title,
        [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::$Icon)
}

function global:Save-Order {
    $rt = $global:RT
    $grid = $rt.Grid
    [void]$grid.EndEdit()
    $cust = $rt.Cust.Text.Trim()
    if ($rt.Known -notcontains $cust) {
        Show-Message "Ο πελάτης $cust δεν βρέθηκε." 'Σφάλμα' 'Error'
        return
    }
    $lines = New-Object System.Collections.ArrayList
    $n = 0
    foreach ($row in $grid.Rows) {
        if ($row.IsNewRow) { continue }
        $n++
        $item = [string]$row.Cells[0].Value
        $qty = [string]$row.Cells[1].Value
        $price = [string]$row.Cells[2].Value
        $q = 0.0
        $okq = [double]::TryParse(($qty -replace ',', '.'), [System.Globalization.NumberStyles]::Float,
                                  [System.Globalization.CultureInfo]::InvariantCulture, [ref]$q)
        if ($item.Trim() -eq '' -or -not $okq -or $q -le 0) {
            Show-Message "Μη έγκυρη γραμμή $n." 'Σφάλμα' 'Error'
            return
        }
        [void]$lines.Add(@($item, $qty, $price))
    }
    if ($lines.Count -eq 0) {
        Show-Message 'Η παραγγελία δεν έχει γραμμές.' 'Σφάλμα' 'Error'
        return
    }
    $no = $rt.Next
    $rt.Next = $no + 1
    $enc = New-Object System.Text.UTF8Encoding($false)
    foreach ($l in $lines) {
        [System.IO.File]::AppendAllText($rt.Out, "$no;$cust;$($rt.Date.Text);$($l[0]);$($l[1]);$($l[2])`r`n", $enc)
    }
    $rt.LblLast.Text = "$no"
    $rt.Status.Text = "Αποθηκεύτηκε η $no ($($lines.Count) γραμμές)"
    Show-Message "Η παραγγελία $no καταχωρήθηκε." 'Πληροφορία' 'Information'
    $rt.Form.Close()
}

function global:Show-OrderForm {
    $rt = $global:RT
    $f = New-Object System.Windows.Forms.Form
    $f.Text = 'Νέα παραγγελία'
    $f.ClientSize = New-Object System.Drawing.Size(560, 310)
    $f.StartPosition = 'Manual'
    $f.Location = New-Object System.Drawing.Point(140, 150)

    $cust = New-Box 130 18 160 1
    $cust.CharacterCasing = 'Upper'
    $date = New-Box 130 50 120 3

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = New-Object System.Drawing.Point(20, 90)
    $grid.Size = New-Object System.Drawing.Size(520, 150)     # ~5 γραμμές ορατές
    $grid.TabIndex = 4
    $grid.EditMode = 'EditOnEnter'
    $grid.AllowUserToAddRows = $true
    $grid.SelectionMode = 'CellSelect'
    $grid.MultiSelect = $false
    $grid.AutoSizeColumnsMode = 'Fill'
    foreach ($h in @('Είδος', 'Ποσότητα', 'Τιμή')) {
        $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $c.HeaderText = $h
        $c.Name = $h
        $c.SortMode = 'NotSortable'
        [void]$grid.Columns.Add($c)
    }
    $grid.Add_Enter({                                          # μπαίνοντας με Tab: 1ο κελί σε επεξεργασία
        $g = $global:RT.Grid
        if ($g.CurrentCell -eq $null -and $g.Rows.Count -gt 0) { $g.CurrentCell = $g.Rows[0].Cells[0] }
        [void]$g.BeginEdit($true)
    })

    $save = New-Object System.Windows.Forms.Button
    $save.Text = 'Αποθήκευση'
    $save.Location = New-Object System.Drawing.Point(20, 260)
    $save.Size = New-Object System.Drawing.Size(110, 30)
    $save.TabIndex = 5
    $save.Enabled = $false                                     # γκρίζο μέχρι να δοθεί πελάτης

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = 'Ακύρωση'
    $cancel.Location = New-Object System.Drawing.Point(140, 260)
    $cancel.Size = New-Object System.Drawing.Size(110, 30)
    $cancel.TabIndex = 6

    $f.Controls.AddRange(@((New-Label 'Πελάτης' 20 22 0), $cust, (New-Label 'Ημερομηνία' 20 54 2), $date,
                           $grid, $save, $cancel))
    $rt.Form = $f; $rt.Cust = $cust; $rt.Date = $date; $rt.Grid = $grid; $rt.Save = $save
    $cust.Add_TextChanged({ $global:RT.Save.Enabled = ($global:RT.Cust.Text.Trim().Length -gt 0) })
    $cancel.Add_Click({ $global:RT.Form.Close() })
    $save.Add_Click({ Save-Order })
    $f.Show($rt.Main)
    [void]$cust.Focus()
}

$main = New-Object System.Windows.Forms.Form
$main.Text = 'Robot Test ERP'
$main.ClientSize = New-Object System.Drawing.Size(520, 200)
$main.StartPosition = 'Manual'
$main.Location = New-Object System.Drawing.Point(60, 60)

$menu = New-Object System.Windows.Forms.MenuStrip
$mAct = New-Object System.Windows.Forms.ToolStripMenuItem('Ενέργειες')
$mNew = New-Object System.Windows.Forms.ToolStripMenuItem('Νέα παραγγελία')
[void]$mAct.DropDownItems.Add($mNew)
[void]$menu.Items.Add($mAct)
$main.MainMenuStrip = $menu

$status = New-Object System.Windows.Forms.StatusStrip
$statusText = New-Object System.Windows.Forms.ToolStripStatusLabel('Έτοιμο')
[void]$status.Items.Add($statusText)

$lblLast = New-Label '-' 220 70 1
$main.Controls.AddRange(@((New-Label 'Τελευταία παραγγελία:' 20 70 0), $lblLast))
$main.Controls.Add($status)
$main.Controls.Add($menu)
$global:RT.Main = $main
$global:RT.LblLast = $lblLast
$global:RT.Status = $statusText

$mNew.Add_Click({                                              # το παράθυρο ανοίγει μετά από 1 δευτ.
    $t = New-Object System.Windows.Forms.Timer
    $t.Interval = 1000
    $t.Add_Tick({ $this.Stop(); Show-OrderForm })
    $global:RT.Timer = $t
    $t.Start()
})

[System.Windows.Forms.Application]::Run($main)
