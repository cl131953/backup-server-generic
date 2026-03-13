Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
# --- CONFIGURATION & SAVE LOGIC ---
if ($PSScriptRoot) {
    $exePath = $PSScriptRoot
} else {
    $exePath = [System.AppDomain]::CurrentDomain.BaseDirectory
}
$configFile       = Join-Path $exePath "config.json"
$backupConfigFile = Join-Path $exePath "config.lastgood.json"
$defaultDriveList = @(
    @{ Name="Transcend";          Prefix="TRANSCEND";      ToolTip="" },
    @{ Name="Samsung (No Asset)"; Prefix="SAMSUNG-BACKUP"; ToolTip="This option is for Samsung drives that do NOT have a company Asset Tag.`r`nThese drives are typically in the original packaging." }
)
$script:rootDrive          = "E:\"
$script:driveTypes         = $defaultDriveList.Clone()
$script:driveControls      = @{}
$script:suppressCheckEvent = $false
function Load-ConfigFromFile {
    param([string]$Path)
    if (Test-Path $Path) {
        try {
            $json = Get-Content -Path $Path -Raw | ConvertFrom-Json
            if ($json.RootDrive -and $json.DriveTypes) { return $json }
        } catch { return $null }
    }
    return $null
}
$loadedConfig = Load-ConfigFromFile -Path $configFile
if ($loadedConfig) {
    $script:rootDrive  = $loadedConfig.RootDrive
    $script:driveTypes = @($loadedConfig.DriveTypes)
}
# --- BRANDING COLORS ---
$colOrange = "#e47024"
$colTeal   = "#78c2ca"
$colDark   = "#797981"
$colBtn    = "#5A5A61"
$colBg     = "#333333"
# --- LOGIC FUNCTIONS ---
function Log-Message {
    param ([string]$Message)
    if ($null -ne $txtLog) {
        $txtLog.AppendText("[$((Get-Date).ToString('HH:mm:ss'))] $Message`r`n")
        $txtLog.ScrollToCaret()
    }
}
function Save-Configuration {
    try {
        $data = @{
            RootDrive  = $script:rootDrive
            DriveTypes = $script:driveTypes
        }
        $data | ConvertTo-Json -Depth 4 | Set-Content -Path $configFile
        Log-Message "Configuration saved."
    } catch {
        Log-Message "Error saving config: $_"
    }
}
function Get-NextFolderNumber {
    param ([string]$Path, [string]$Prefix)
    if (-not (Test-Path $Path)) { return 1 }
    $folders    = Get-ChildItem -Path $Path -Directory
    $pattern    = "^" + [regex]::Escape($Prefix) + "-(\d{2})$"
    $highestNum = 0
    foreach ($folder in $folders) {
        if ($folder.Name -match $pattern) {
            [int]$currentNum = $Matches[1]
            if ($currentNum -gt $highestNum) { $highestNum = $currentNum }
        }
    }
    return $highestNum + 1
}
function Update-MonthPath {
    param ([bool]$IsStartup = $false)
    $date         = Get-Date
    $newMonthName = "$($date.Month). $($date.ToString('MMMM').ToUpper()) $($date.Year)"
    $newPath      = Join-Path -Path $script:rootDrive -ChildPath $newMonthName
    if ($global:MonthPath -ne $newPath) {
        $global:MonthPath = $newPath
        if ($lblMonth) { $lblMonth.Text = "$global:MonthPath" }
        if (-not $IsStartup) { Log-Message "Target updated: $newPath" }
    }
}

# --- DRIVE ENUMERATION ---
# Returns drive letter strings (e.g. "E:\") for all local/removable drives
# that are at least 130 GB total capacity and are NOT optical disc drives.
#   Win32_LogicalDisk DriveType values:
#     2 = Removable Disk (USB, etc.)
#     3 = Local Disk (fixed internal)
#     5 = Compact Disc / Optical  <-- excluded
function Get-EligibleDrives {
    $minBytes = [long]130 * 1073741824   # 130 GB in bytes
    try {
        $drives = Get-WmiObject -Class Win32_LogicalDisk -ErrorAction Stop |
            Where-Object {
                $_.DriveType -in @(2, 3) -and
                $_.Size      -ne $null   -and
                $_.Size      -ge $minBytes
            } |
            ForEach-Object { $_.DeviceID + "\" } |
            Sort-Object
        return $drives
    } catch {
        return @()
    }
}

# --- SETTINGS GUI ---
function Show-SettingsDialog {
    param([bool]$ForceOnTop = $false)
    $setForm = New-Object System.Windows.Forms.Form
    $setForm.Text          = "Configure Drive Types"
    $setForm.Size          = New-Object System.Drawing.Size(600, 560)
    $setForm.StartPosition = "CenterParent"
    $setForm.BackColor     = $colDark
    $setForm.ForeColor     = "White"
    if ($ForceOnTop) { $setForm.TopMost = $true; $setForm.StartPosition = "CenterScreen" }
    $gridLabel          = New-Object System.Windows.Forms.Label
    $gridLabel.Text     = "Current Drive Types:"
    $gridLabel.Location = New-Object System.Drawing.Point(10, 10)
    $gridLabel.AutoSize = $true
    $setForm.Controls.Add($gridLabel)
    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location            = New-Object System.Drawing.Point(10, 30)
    $grid.Size                = New-Object System.Drawing.Size(560, 200)
    $grid.BackgroundColor     = "#333333"
    $grid.ForeColor           = "Black"
    $grid.AutoSizeColumnsMode = "Fill"
    $grid.RowHeadersVisible   = $false
    $grid.AllowUserToAddRows  = $false
    $grid.ReadOnly            = $true
    $grid.SelectionMode       = "FullRowSelect"
    $grid.MultiSelect         = $false
    $setForm.Controls.Add($grid)
    $colName            = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colName.HeaderText = "Display Name"; $colName.Name = "Name"; $colName.FillWeight = 40
    $grid.Columns.Add($colName) | Out-Null
    $colTipCol            = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colTipCol.HeaderText = "Tooltip"; $colTipCol.Name = "ToolTip"; $colTipCol.FillWeight = 60
    $grid.Columns.Add($colTipCol) | Out-Null
    $btnRemove           = New-Object System.Windows.Forms.Button
    $btnRemove.Text      = "Remove Selected"
    $btnRemove.Location  = New-Object System.Drawing.Point(410, 235)
    $btnRemove.Size      = New-Object System.Drawing.Size(160, 25)
    $btnRemove.BackColor = "#A04040"; $btnRemove.ForeColor = "White"; $btnRemove.FlatStyle = "Flat"
    $setForm.Controls.Add($btnRemove)
    $tempDrives = [System.Collections.ArrayList]@($script:driveTypes)
    function Refresh-Grid {
        $grid.Rows.Clear()
        foreach ($d in $tempDrives) { $grid.Rows.Add($d.Name, $d.ToolTip) | Out-Null }
    }
    Refresh-Grid
    $grpAdd           = New-Object System.Windows.Forms.GroupBox
    $grpAdd.Text      = "Add New Drive Type"
    $grpAdd.ForeColor = "White"
    $grpAdd.Location  = New-Object System.Drawing.Point(10, 270)
    $grpAdd.Size      = New-Object System.Drawing.Size(560, 130)
    $setForm.Controls.Add($grpAdd)
    $lblInName          = New-Object System.Windows.Forms.Label
    $lblInName.Text     = "Display Name:"
    $lblInName.Location = New-Object System.Drawing.Point(10, 25); $lblInName.AutoSize = $true
    $grpAdd.Controls.Add($lblInName)
    $txtInName          = New-Object System.Windows.Forms.TextBox
    $txtInName.Location = New-Object System.Drawing.Point(100, 22); $txtInName.Width = 200
    $grpAdd.Controls.Add($txtInName)
    $lblInTip          = New-Object System.Windows.Forms.Label
    $lblInTip.Text     = "Tooltip Text:`r`n(Hover Info)"
    $lblInTip.Location = New-Object System.Drawing.Point(10, 60)
    $lblInTip.Size     = New-Object System.Drawing.Size(80, 40)
    $grpAdd.Controls.Add($lblInTip)
    $txtInTip           = New-Object System.Windows.Forms.TextBox
    $txtInTip.Location  = New-Object System.Drawing.Point(100, 60)
    $txtInTip.Size      = New-Object System.Drawing.Size(440, 50)
    $txtInTip.Multiline = $true; $txtInTip.ScrollBars = "Vertical"
    $grpAdd.Controls.Add($txtInTip)
    $btnAdd           = New-Object System.Windows.Forms.Button
    $btnAdd.Text      = "Add to List"
    $btnAdd.Location  = New-Object System.Drawing.Point(320, 20)
    $btnAdd.Size      = New-Object System.Drawing.Size(100, 25)
    $btnAdd.BackColor = $colTeal; $btnAdd.ForeColor = "Black"; $btnAdd.FlatStyle = "Flat"
    $grpAdd.Controls.Add($btnAdd)
    $grpConfig           = New-Object System.Windows.Forms.GroupBox
    $grpConfig.Text      = "Config Backup / Restore"
    $grpConfig.ForeColor = "White"
    $grpConfig.Location  = New-Object System.Drawing.Point(10, 410)
    $grpConfig.Size      = New-Object System.Drawing.Size(380, 100)
    $setForm.Controls.Add($grpConfig)
    $btnReset           = New-Object System.Windows.Forms.Button
    $btnReset.Text      = "Load Defaults (Backup Current)"
    $btnReset.Location  = New-Object System.Drawing.Point(15, 25)
    $btnReset.Size      = New-Object System.Drawing.Size(190, 30)
    $btnReset.BackColor = $colBtn; $btnReset.ForeColor = "White"; $btnReset.FlatStyle = "Flat"
    $grpConfig.Controls.Add($btnReset)
    $btnRestore           = New-Object System.Windows.Forms.Button
    $btnRestore.Text      = "Restore Last Good Config"
    $btnRestore.Location  = New-Object System.Drawing.Point(15, 60)
    $btnRestore.Size      = New-Object System.Drawing.Size(190, 30)
    $btnRestore.BackColor = $colBtn; $btnRestore.ForeColor = "White"; $btnRestore.FlatStyle = "Flat"
    $grpConfig.Controls.Add($btnRestore)
    $lblBackupStatus          = New-Object System.Windows.Forms.Label
    $lblBackupStatus.Location = New-Object System.Drawing.Point(215, 20)
    $lblBackupStatus.Size     = New-Object System.Drawing.Size(150, 70)
    $lblBackupStatus.Text     = "Restoring defaults will move your current config to a backup file so you don't lose it."
    $lblBackupStatus.Font     = New-Object System.Drawing.Font("Segoe UI", 8)
    $grpConfig.Controls.Add($lblBackupStatus)
    $btnSave           = New-Object System.Windows.Forms.Button
    $btnSave.Text      = "Save Config & Close"
    $btnSave.Location  = New-Object System.Drawing.Point(410, 440)
    $btnSave.Size      = New-Object System.Drawing.Size(160, 40)
    $btnSave.BackColor = $colOrange; $btnSave.ForeColor = "White"; $btnSave.FlatStyle = "Flat"
    $setForm.Controls.Add($btnSave)
    $btnAdd.Add_Click({
        $name = $txtInName.Text.Trim()
        $tip  = $txtInTip.Text.Trim()
        if ([string]::IsNullOrEmpty($name)) {
            [System.Windows.Forms.MessageBox]::Show("Please enter a Display Name.", "Error", "OK", "Error")
            return
        }
        $prefix = $name.ToUpper() -replace '[^A-Z0-9]', '-' -replace '-+', '-' -replace '^-|-$', ''
        if ([string]::IsNullOrEmpty($prefix)) {
            [System.Windows.Forms.MessageBox]::Show("Could not generate a valid Folder Prefix.`nPlease use standard letters/numbers.", "Error", "OK", "Error")
            return
        }
        $tempDrives.Add(@{ Name=$name; Prefix=$prefix; ToolTip=$tip }) | Out-Null
        Refresh-Grid
        $txtInName.Clear(); $txtInTip.Clear(); $txtInName.Focus()
    })
    $btnRemove.Add_Click({
        if ($grid.SelectedRows.Count -gt 0) {
            $tempDrives.RemoveAt($grid.SelectedRows[0].Index)
            Refresh-Grid
        }
    })
    $btnReset.Add_Click({
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "This will backup your current settings file and load the application defaults.`n`nProceed?",
            "Reset Defaults", "YesNo", "Question")
        if ($confirm -eq "Yes") {
            if (Test-Path $configFile) {
                Copy-Item -Path $configFile -Destination $backupConfigFile -Force
            }
            $tempDrives.Clear()
            foreach ($item in $defaultDriveList) { $tempDrives.Add($item) | Out-Null }
            Refresh-Grid
            [System.Windows.Forms.MessageBox]::Show(
                "Defaults loaded.`nPrevious config backed up.`n`nClick 'Save Config & Close' to apply.", "Done")
        }
    })
    $btnRestore.Add_Click({
        if (Test-Path $backupConfigFile) {
            $bkp = Load-ConfigFromFile -Path $backupConfigFile
            if ($bkp) {
                $tempDrives.Clear()
                foreach ($item in $bkp.DriveTypes) { $tempDrives.Add($item) | Out-Null }
                Refresh-Grid
                [System.Windows.Forms.MessageBox]::Show(
                    "Backup configuration loaded.`n`nClick 'Save Config & Close' to apply.", "Restored")
            } else {
                [System.Windows.Forms.MessageBox]::Show("Backup file exists but appears corrupt.", "Error", "OK", "Error")
            }
        } else {
            [System.Windows.Forms.MessageBox]::Show("No backup configuration found.", "Info", "OK", "Information")
        }
    })
    $btnSave.Add_Click({
        if ($tempDrives.Count -eq 0) {
            $ans = [System.Windows.Forms.MessageBox]::Show("You have no drives configured. Are you sure?", "Warning", "YesNo", "Warning")
            if ($ans -eq "No") { return }
        }
        $script:driveTypes = $tempDrives
        Save-Configuration
        $setForm.DialogResult = "OK"
        $setForm.Close()
    })
    return $setForm.ShowDialog()
}
# --- MAIN GUI SETUP ---
$form                 = New-Object System.Windows.Forms.Form
$form.Text            = "Show Drive Backup - On Services"
$form.Size            = New-Object System.Drawing.Size(520, 1200)
$form.StartPosition   = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox     = $false
$form.BackColor       = $colDark
$form.ForeColor       = "White"
$fontHeader    = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$fontSubHeader = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
$fontInput     = New-Object System.Drawing.Font("Segoe UI", 12)
$fontBigInput  = New-Object System.Drawing.Font("Segoe UI", 14)
$fontSmall     = New-Object System.Drawing.Font("Segoe UI", 10)
# 0. LOGO
## $rawBase64 = "LOGO_IMAGE_KEY"
[int]$logoWidth=400; [int]$logoHeight=100; [int]$marginTop=10; [int]$gapBelow=5; [int]$formWidth=520
$logoX = ($formWidth / 2) - ($logoWidth / 2) - 10
if (-not [string]::IsNullOrEmpty($rawBase64) -and $rawBase64 -ne "PASTE_YOUR_STRING_HERE") {
    $pbLogo          = New-Object System.Windows.Forms.PictureBox
    $pbLogo.Location = New-Object System.Drawing.Point($logoX, $marginTop)
    $pbLogo.Size     = New-Object System.Drawing.Size($logoWidth, $logoHeight)
    $pbLogo.SizeMode = "Zoom"
    try {
        $imageBytes   = [System.Convert]::FromBase64String($rawBase64)
        $ms           = New-Object System.IO.MemoryStream($imageBytes, 0, $imageBytes.Length)
        $pbLogo.Image = [System.Drawing.Image]::FromStream($ms)
        $form.Controls.Add($pbLogo)
    } catch {}
}
$lblSubtitle           = New-Object System.Windows.Forms.Label
$lblSubtitle.Text      = "Show Drive Backup"
$subtitleY             = $marginTop + $logoHeight + 2
$lblSubtitle.Location  = New-Object System.Drawing.Point(0, $subtitleY)
$lblSubtitle.Size      = New-Object System.Drawing.Size($formWidth, 30)
$lblSubtitle.TextAlign = "MiddleCenter"
$lblSubtitle.Font      = $fontSubHeader
$form.Controls.Add($lblSubtitle)
$lblMonth           = New-Object System.Windows.Forms.Label
$headerY            = $subtitleY + 30 + $gapBelow
$lblMonth.Location  = New-Object System.Drawing.Point(20, $headerY)
$lblMonth.Size      = New-Object System.Drawing.Size(460, 40)
$lblMonth.TextAlign = "MiddleCenter"
$lblMonth.Font      = $fontHeader
$lblMonth.ForeColor = $colTeal
$form.Controls.Add($lblMonth)
$currentY = $headerY + 50
# 2. Show Name
$lblShow          = New-Object System.Windows.Forms.Label
$lblShow.Text     = "Show Name:"
$lblShow.Location = New-Object System.Drawing.Point(20, $currentY)
$lblShow.Size     = New-Object System.Drawing.Size(110, 30)
$lblShow.Font     = $fontInput
$form.Controls.Add($lblShow)
$txtShowName          = New-Object System.Windows.Forms.TextBox
$txtShowName.Location = New-Object System.Drawing.Point(135, ($currentY - 3))
$txtShowName.Size     = New-Object System.Drawing.Size(345, 35)
$txtShowName.Font     = $fontBigInput
$form.Controls.Add($txtShowName)
$currentY += 50
# 3. Dynamic Drive Counts
$pnlDrives               = New-Object System.Windows.Forms.FlowLayoutPanel
$pnlDrives.Location      = New-Object System.Drawing.Point(20, $currentY)
$pnlDrives.Size          = New-Object System.Drawing.Size(420, 200)
$pnlDrives.FlowDirection = "TopDown"
$pnlDrives.WrapContents  = $false
$pnlDrives.AutoScroll    = $true
$form.Controls.Add($pnlDrives)
$btnSettings           = New-Object System.Windows.Forms.Button
$btnSettings.Text      = "⚙"
$btnSettings.Font      = New-Object System.Drawing.Font("Segoe UI", 16)
$btnSettings.Location  = New-Object System.Drawing.Point(445, $currentY)
$btnSettings.Size      = New-Object System.Drawing.Size(35, 35)
$btnSettings.FlatStyle = "Flat"
$btnSettings.BackColor = $colBtn
$toolTip              = New-Object System.Windows.Forms.ToolTip
$toolTip.AutoPopDelay = 10000
$toolTip.InitialDelay = 500
$toolTip.ReshowDelay  = 200
$toolTip.ShowAlways   = $true
$toolTip.SetToolTip($btnSettings, "Configure Drive Types")
$form.Controls.Add($btnSettings)
function Render-DriveControls {
    $pnlDrives.Controls.Clear()
    $script:driveControls.Clear()
    foreach ($dtype in $script:driveTypes) {
        $rowPanel        = New-Object System.Windows.Forms.Panel
        $rowPanel.Size   = New-Object System.Drawing.Size(380, 35)
        $rowPanel.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 5)
        $lbl           = New-Object System.Windows.Forms.Label
        $lbl.Text      = $dtype.Name + ":"
        $lbl.AutoSize  = $false
        $lbl.Size      = New-Object System.Drawing.Size(200, 30)
        $lbl.Location  = New-Object System.Drawing.Point(0, 0)
        $lbl.Font      = $fontInput
        $lbl.TextAlign = "MiddleRight"
        $rowPanel.Controls.Add($lbl)
        $num          = New-Object System.Windows.Forms.NumericUpDown
        $num.Location = New-Object System.Drawing.Point(210, 2)
        $num.Width    = 60
        $num.Font     = $fontInput
        $num.Minimum  = 0; $num.Maximum = 99
        $rowPanel.Controls.Add($num)
        $script:driveControls[$dtype.Prefix] = $num
        if (-not [string]::IsNullOrWhiteSpace($dtype.ToolTip)) {
            $info           = New-Object System.Windows.Forms.Label
            $info.Text      = "?"
            $info.Font      = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
            $info.TextAlign = "MiddleCenter"
            $info.BackColor = "#606060"; $info.ForeColor = "White"
            $info.Cursor    = [System.Windows.Forms.Cursors]::Hand
            $info.Location  = New-Object System.Drawing.Point(280, 5)
            $info.Size      = New-Object System.Drawing.Size(20, 20)
            $toolTip.SetToolTip($info, $dtype.ToolTip)
            $rowPanel.Controls.Add($info)
        }
        $pnlDrives.Controls.Add($rowPanel)
    }
}
Render-DriveControls
$currentY += 215
# 4. Action Buttons
$btnCreate                           = New-Object System.Windows.Forms.Button
$btnCreate.Text                      = "CREATE DRIVE FOLDERS"
$btnCreate.Location                  = New-Object System.Drawing.Point(20, $currentY)
$btnCreate.Size                      = New-Object System.Drawing.Size(460, 50)
$btnCreate.Font                      = $fontHeader
$btnCreate.BackColor                 = $colOrange
$btnCreate.FlatStyle                 = "Flat"
$btnCreate.FlatAppearance.BorderSize = 0
$form.Controls.Add($btnCreate)
$currentY += 60
$btnOpen           = New-Object System.Windows.Forms.Button
$btnOpen.Text      = "Open Show Folder"
$btnOpen.Location  = New-Object System.Drawing.Point(20, $currentY)
$btnOpen.Size      = New-Object System.Drawing.Size(220, 35)
$btnOpen.Font      = $fontSmall
$btnOpen.BackColor = $colBtn; $btnOpen.ForeColor = $colTeal; $btnOpen.FlatStyle = "Flat"
$form.Controls.Add($btnOpen)
$btnClear           = New-Object System.Windows.Forms.Button
$btnClear.Text      = "Clear / New Show"
$btnClear.Location  = New-Object System.Drawing.Point(260, $currentY)
$btnClear.Size      = New-Object System.Drawing.Size(220, 35)
$btnClear.Font      = $fontSmall
$btnClear.BackColor = $colBtn; $btnClear.ForeColor = "White"; $btnClear.FlatStyle = "Flat"
$form.Controls.Add($btnClear)
$currentY += 50
# 5. Log Box
$txtLog             = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline   = $true; $txtLog.ScrollBars = "Vertical"
$txtLog.Location    = New-Object System.Drawing.Point(20, $currentY)
$txtLog.Size        = New-Object System.Drawing.Size(460, 180)
$txtLog.Font        = $fontSmall; $txtLog.ReadOnly = $true
$txtLog.BackColor   = "#1E1E1E"; $txtLog.ForeColor = $colTeal; $txtLog.BorderStyle = "FixedSingle"
$form.Controls.Add($txtLog)
$currentY += 195
# 6. Barcode
$pnlBarcode           = New-Object System.Windows.Forms.Panel
$pnlBarcode.Location  = New-Object System.Drawing.Point(20, $currentY)
$pnlBarcode.Size      = New-Object System.Drawing.Size(460, 80)
$pnlBarcode.BackColor = "#55555B"
$form.Controls.Add($pnlBarcode)
$lblBarcode           = New-Object System.Windows.Forms.Label
$lblBarcode.Text      = "SCAN BARCODE:"
$lblBarcode.Location  = New-Object System.Drawing.Point(10, 10)
$lblBarcode.Font      = $fontSmall; $lblBarcode.ForeColor = $colTeal
$pnlBarcode.Controls.Add($lblBarcode)
$txtBarcode          = New-Object System.Windows.Forms.TextBox
$txtBarcode.Location = New-Object System.Drawing.Point(10, 35)
$txtBarcode.Size     = New-Object System.Drawing.Size(330, 35)
$txtBarcode.Font     = $fontBigInput
$pnlBarcode.Controls.Add($txtBarcode)
$btnScan           = New-Object System.Windows.Forms.Button
$btnScan.Text      = "ADD"
$btnScan.Location  = New-Object System.Drawing.Point(350, 35)
$btnScan.Size      = New-Object System.Drawing.Size(100, 33)
$btnScan.BackColor = $colTeal; $btnScan.FlatStyle = "Flat"
$pnlBarcode.Controls.Add($btnScan)
$currentY += 95
# 7. Instructions
$lblInstructions           = New-Object System.Windows.Forms.Label
$lblInstructions.Location  = New-Object System.Drawing.Point(20, $currentY)
$lblInstructions.Size      = New-Object System.Drawing.Size(460, 160)
$lblInstructions.Font      = $fontSmall
$lblInstructions.BackColor = "#606068"
$lblInstructions.Padding   = New-Object System.Windows.Forms.Padding(10)
$lblInstructions.Text      = "INSTRUCTIONS:`r`n1. Enter the Show Name first.`r`n2. Select drive quantities and click 'CREATE'.`r`n3. If Show exists, it will confirm and add NEXT numbered folders.`r`n4. Use the Scanner box at the bottom for barcodes."
$form.Controls.Add($lblInstructions)
$currentY += 170
# 8. Drive Setting
$pnlDrive           = New-Object System.Windows.Forms.Panel
$pnlDrive.Location  = New-Object System.Drawing.Point(20, $currentY)
$pnlDrive.Size      = New-Object System.Drawing.Size(460, 40)
$pnlDrive.BackColor = $colDark
$form.Controls.Add($pnlDrive)
$lblChangeDrive          = New-Object System.Windows.Forms.Label
$lblChangeDrive.Text     = "Root Drive Letter:"
$lblChangeDrive.AutoSize = $true
$lblChangeDrive.Location = New-Object System.Drawing.Point(0, 8)
$lblChangeDrive.Font     = $fontSmall
$pnlDrive.Controls.Add($lblChangeDrive)
$cmbDrive               = New-Object System.Windows.Forms.ComboBox
$cmbDrive.Location      = New-Object System.Drawing.Point(130, 5)
$cmbDrive.Width         = 80
$cmbDrive.DropDownStyle = "DropDownList"

# Enumerate only real local/removable drives >= 130 GB; skip optical discs.
$eligibleDrives = Get-EligibleDrives
if ($eligibleDrives.Count -gt 0) {
    $cmbDrive.Items.AddRange($eligibleDrives)
    $selIdx = $cmbDrive.Items.IndexOf($script:rootDrive)
    $cmbDrive.SelectedIndex = if ($selIdx -ge 0) { $selIdx } else { 0 }
} else {
    # No qualifying drives found — leave the combo empty and warn on startup.
    $cmbDrive.Items.Add("(none)") | Out-Null
    $cmbDrive.SelectedIndex = 0
    $cmbDrive.Enabled = $false
}

$pnlDrive.Controls.Add($cmbDrive)
$chkDefault          = New-Object System.Windows.Forms.CheckBox
$chkDefault.Text     = "Save as Default"
$chkDefault.AutoSize = $true
$chkDefault.Location = New-Object System.Drawing.Point(230, 8)
$chkDefault.Font     = $fontSmall
$pnlDrive.Controls.Add($chkDefault)
# --- INITIALIZE & EVENTS ---
$global:MonthPath = ""
Update-MonthPath -IsStartup $true
# Check the box on startup if a config was previously saved
$chkDefault.Checked = ($null -ne $loadedConfig)
$btnSettings.Add_Click({
    $res = Show-SettingsDialog
    if ($res -eq "OK") { Render-DriveControls }
})
$cmbDrive.Add_SelectedIndexChanged({
    if ($null -ne $cmbDrive.SelectedItem -and $cmbDrive.SelectedItem -ne "(none)") {
        $script:rootDrive = $cmbDrive.SelectedItem.ToString()
        Log-Message "Root drive set to $script:rootDrive"
        # Session-only change — uncheck without triggering the save prompt
        $script:suppressCheckEvent = $true
        $chkDefault.Checked = $false
        $script:suppressCheckEvent = $false
        Update-MonthPath -IsStartup $false
    }
})
$chkDefault.Add_CheckedChanged({
    if ($script:suppressCheckEvent) { return }
    if ($chkDefault.Checked) {
        # If a different drive is already saved in config, confirm before overwriting
        $existingConfig = Load-ConfigFromFile -Path $configFile
        if ($existingConfig -and $existingConfig.RootDrive -ne $script:rootDrive) {
            $confirm = [System.Windows.Forms.MessageBox]::Show(
                "The saved default drive is '$($existingConfig.RootDrive)'.`r`nSave '$script:rootDrive' as the new default?",
                "Change Default Drive",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($confirm -eq "No") {
                $script:suppressCheckEvent = $true
                $chkDefault.Checked = $false
                $script:suppressCheckEvent = $false
                return
            }
        }
        Save-Configuration
    }
})
$btnCreate.Add_Click({
    $showName = $txtShowName.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($showName)) { Log-Message "ERROR: Enter Show Name."; return }
    $totalDrives = 0
    foreach ($key in $script:driveControls.Keys) { $totalDrives += $script:driveControls[$key].Value }
    try {
        if (-not (Test-Path $global:MonthPath)) {
            New-Item $global:MonthPath -ItemType Directory | Out-Null
        }
        $showPath = Join-Path $global:MonthPath $showName
        if (Test-Path $showPath) {
            if ($totalDrives -gt 0) {
                $details = @()
                foreach ($dtype in $script:driveTypes) {
                    $ctrl = $script:driveControls[$dtype.Prefix]
                    if ($ctrl -and $ctrl.Value -gt 0) {
                        $next = Get-NextFolderNumber -Path $showPath -Prefix $dtype.Prefix
                        $details += "  $($dtype.Name): continuing from #$("{0:D2}" -f $next)"
                    }
                }
                $detailText = if ($details.Count -gt 0) { "`r`n`r`n" + ($details -join "`r`n") } else { "" }
                $confirm = [System.Windows.Forms.MessageBox]::Show(
                    "The show '$showName' already exists.$detailText`r`n`r`nAdd NEW numbered folders?",
                    "Show Exists",
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question)
                if ($confirm -eq "No") { return }
            }
        } else {
            New-Item $showPath -ItemType Directory | Out-Null
            Log-Message "Created Show: $showName"
        }
        foreach ($dtype in $script:driveTypes) {
            $prefix = $dtype.Prefix
            $ctrl   = $script:driveControls[$prefix]
            if ($ctrl -and $ctrl.Value -gt 0) {
                $start = Get-NextFolderNumber -Path $showPath -Prefix $prefix
                for ($i = 0; $i -lt $ctrl.Value; $i++) {
                    $num = "{0:D2}" -f ($start + $i)
                    New-Item "$showPath\$prefix-$num" -ItemType Directory | Out-Null
                    Log-Message "Created: $prefix-$num"
                }
                $ctrl.Value = 0
            }
        }
    } catch {
        Log-Message "ERROR creating folders: $_"
    }
})
$btnScan.Add_Click({
    $barcode  = $txtBarcode.Text.Trim()
    $showName = $txtShowName.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($showName)) { Log-Message "ERROR: Enter Show Name."; return }
    if ([string]::IsNullOrWhiteSpace($barcode))  { return }
    try {
        if (-not (Test-Path $global:MonthPath)) {
            New-Item $global:MonthPath -ItemType Directory | Out-Null
        }
        $showPath    = Join-Path $global:MonthPath $showName
        if (-not (Test-Path $showPath)) { New-Item $showPath -ItemType Directory | Out-Null }
        $barcodePath = Join-Path $showPath $barcode
        if (-not (Test-Path $barcodePath)) {
            New-Item $barcodePath -ItemType Directory | Out-Null
            Log-Message "SCANNED: $barcode"
        } else {
            Log-Message "EXISTING: $barcode"
        }
    } catch {
        Log-Message "ERROR scanning barcode: $_"
    }
    $txtBarcode.Clear(); $txtBarcode.Focus()
})
$btnOpen.Add_Click({
    $path = Join-Path $global:MonthPath $txtShowName.Text.Trim()
    if (Test-Path $path) { Invoke-Item $path } else { Log-Message "Folder not found." }
})
$btnClear.Add_Click({
    $txtShowName.Text = ""
    foreach ($key in $script:driveControls.Keys) { $script:driveControls[$key].Value = 0 }
    $txtBarcode.Clear(); $txtShowName.Focus()
})

if (-not $cmbDrive.Enabled) {
    Log-Message "WARNING: No drives found with 130 GB+ capacity. Connect a drive and restart."
} else {
    Log-Message "Ready. Target: $global:MonthPath"
}
[void] $form.ShowDialog()
