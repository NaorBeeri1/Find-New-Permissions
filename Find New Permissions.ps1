Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Check AD module
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    [System.Windows.Forms.MessageBox]::Show("ActiveDirectory module is not available. Please install RSAT tools.", "Error")
    return
}

# ==== UI Setup ====
$form = New-Object System.Windows.Forms.Form
$form.Text = "Compare AD Group Memberships"
$form.Size = New-Object System.Drawing.Size(400, 250)
$form.StartPosition = "CenterScreen"

$label1 = New-Object System.Windows.Forms.Label
$label1.Text = "First Username:"
$label1.Location = New-Object System.Drawing.Point(20,20)
$label1.AutoSize = $true

$textBox1 = New-Object System.Windows.Forms.TextBox
$textBox1.Location = New-Object System.Drawing.Point(140, 18)
$textBox1.Width = 200

$label2 = New-Object System.Windows.Forms.Label
$label2.Text = "Second Username:"
$label2.Location = New-Object System.Drawing.Point(20,60)
$label2.AutoSize = $true

$textBox2 = New-Object System.Windows.Forms.TextBox
$textBox2.Location = New-Object System.Drawing.Point(140, 58)
$textBox2.Width = 200

$buttonCompare = New-Object System.Windows.Forms.Button
$buttonCompare.Text = "Compare"
$buttonCompare.Location = New-Object System.Drawing.Point(140, 100)
$buttonCompare.Width = 100

# ==== Compare Logic ====
$buttonCompare.Add_Click({
    $user1 = $textBox1.Text.Trim()
    $user2 = $textBox2.Text.Trim()

    if (-not $user1 -or -not $user2) {
        [System.Windows.Forms.MessageBox]::Show("Please enter both usernames.", "Missing Input")
        return
    }

    try {
        $groups1 = (Get-ADUser $user1 -Properties MemberOf).MemberOf | ForEach-Object { ($_ -split ',')[0] -replace "CN=" } | Sort-Object
        $groups2 = (Get-ADUser $user2 -Properties MemberOf).MemberOf | ForEach-Object { ($_ -split ',')[0] -replace "CN=" } | Sort-Object
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Failed to retrieve user information. Check that both usernames exist in AD.", "AD Error")
        return
    }

    $onlyUser1 = $groups1 | Where-Object { $_ -notin $groups2 }
    $onlyUser2 = $groups2 | Where-Object { $_ -notin $groups1 }

    $exportPath = "$env:USERPROFILE\Desktop\AD_Group_Comparison.xlsx"
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $wb = $excel.Workbooks.Add()
    $ws1 = $wb.Worksheets.Item(1)
    $ws1.Name = "Only $user1"
    $ws2 = $wb.Worksheets.Add()
    $ws2.Name = "Only $user2"

    for ($i = 0; $i -lt $onlyUser1.Count; $i++) { $ws1.Cells.Item($i+1, 1) = $onlyUser1[$i] }
    for ($j = 0; $j -lt $onlyUser2.Count; $j++) { $ws2.Cells.Item($j+1, 1) = $onlyUser2[$j] }

    $wb.SaveAs($exportPath)
    $wb.Close($true)
    $excel.Quit()

    [System.Windows.Forms.MessageBox]::Show("Comparison complete! File saved to Desktop as AD_Group_Comparison.xlsx", "Done")
})

# ==== Add controls to form ====
$form.Controls.Add($label1)
$form.Controls.Add($textBox1)
$form.Controls.Add($label2)
$form.Controls.Add($textBox2)
$form.Controls.Add($buttonCompare)

$form.Topmost = $true
$form.Add_Shown({ $form.Activate() })
[void]$form.ShowDialog() 

