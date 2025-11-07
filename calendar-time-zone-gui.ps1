#Requires -Modules ExchangeOnlineManagement
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Function to check for existing Exchange Online session or connect
function Connect-ToExchangeOnline {
    try {
        Write-Host "Checking for existing Exchange Online session..."
        Get-Mailbox -ResultSize 1 -ErrorAction Stop | Out-Null
        Write-Host "Existing session found. Using current session." -ForegroundColor Green
        return $true
    } catch {
        Write-Host "No active Exchange Online session found. Connecting..."
        try {
            Connect-ExchangeOnline -ShowProgress $true -ErrorAction Stop
            Write-Host "Connected successfully!" -ForegroundColor Green
            return $true
        } catch {
            Write-Host "Failed to connect to Exchange Online: $_" -ForegroundColor Red
            [System.Windows.Forms.MessageBox]::Show("Failed to connect to Exchange Online: $_", "Connection Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return $false
        }
    }
}

# Function to get all room resource mailboxes
function Get-RoomResourceMailboxes {
    try {
        $rooms = Get-Mailbox -RecipientTypeDetails RoomMailbox -ResultSize Unlimited | 
                 Select-Object DisplayName, Alias, PrimarySmtpAddress
        if ($rooms.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No room resource mailboxes found.", "No Rooms Found", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return $null
        }
        return $rooms
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error retrieving room mailboxes: $_", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return $null
    }
}

# Function to get timezone information for a room
function Get-RoomTimezoneInfo {
    param (
        [Parameter(Mandatory = $true)]
        [string]$MailboxIdentity
    )
    try {
        $calendarConfig = Get-MailboxCalendarConfiguration -Identity $MailboxIdentity
        return [PSCustomObject]@{
            DisplayName          = (Get-Mailbox -Identity $MailboxIdentity).DisplayName
            PrimarySmtpAddress   = $MailboxIdentity
            WorkingHoursTimeZone = $calendarConfig.WorkingHoursTimeZone
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error retrieving timezone info for $MailboxIdentity : $_", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return $null
    }
}

# Function to update timezone for a room
function Update-RoomTimezone {
    param (
        [Parameter(Mandatory = $true)]
        [string]$MailboxIdentity,
        [Parameter(Mandatory = $true)]
        [string]$NewTimeZone,
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Label]$StatusLabel
    )
    try {
        $StatusLabel.Text = "Validating timezone for $MailboxIdentity..."
        $validTimeZones = [System.TimeZoneInfo]::GetSystemTimeZones().Id
        if ($NewTimeZone -notin $validTimeZones) {
            $errorMsg = "Invalid timezone: $NewTimeZone. Please select a valid Windows timezone."
            $StatusLabel.Text = $errorMsg
            [System.Windows.Forms.MessageBox]::Show($errorMsg, "Invalid Timezone", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return $false
        }

        $StatusLabel.Text = "Updating WorkingHoursTimeZone for $MailboxIdentity to $NewTimeZone..."
        Set-MailboxCalendarConfiguration -Identity $MailboxIdentity -WorkingHoursTimeZone $NewTimeZone -Confirm:$false
        $successMsg = "Successfully updated WorkingHoursTimeZone for $MailboxIdentity to $NewTimeZone"
        $StatusLabel.Text = $successMsg
        [System.Windows.Forms.MessageBox]::Show($successMsg, "Success", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return $true
    } catch {
        $errorMsg = "Failed to update WorkingHoursTimeZone for $MailboxIdentity : $_"
        $StatusLabel.Text = $errorMsg
        [System.Windows.Forms.MessageBox]::Show($errorMsg, "Update Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return $false
    }
}

# Function to report rooms not in Eastern Standard Time
function Report-NonEasternTimeRooms {
    param (
        [Parameter(Mandatory = $true)]
        [array]$Rooms,
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.DataGridView]$DataGridView,
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Label]$StatusLabel
    )
    $StatusLabel.Text = "Generating report for non-Eastern Standard Time rooms..."
    $DataGridView.Rows.Clear()
    $nonEasternRooms = @()
    foreach ($room in $Rooms) {
        $timezoneInfo = Get-RoomTimezoneInfo -MailboxIdentity $room.PrimarySmtpAddress
        if ($timezoneInfo -and $timezoneInfo.WorkingHoursTimeZone -ne "Eastern Standard Time") {
            $nonEasternRooms += $timezoneInfo
            $DataGridView.Rows.Add($timezoneInfo.DisplayName, $timezoneInfo.PrimarySmtpAddress, $timezoneInfo.WorkingHoursTimeZone)
        }
    }
    if ($nonEasternRooms.Count -eq 0) {
        $StatusLabel.Text = "All room resource calendars are set to Eastern Standard Time."
        [System.Windows.Forms.MessageBox]::Show("All room resource calendars are set to Eastern Standard Time.", "No Issues Found", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    } else {
        $StatusLabel.Text = "Report generated: Found $($nonEasternRooms.Count) rooms not in Eastern Standard Time."
    }
}

# Create the main form
$form = New-Object System.Windows.Forms.Form
$form.Text = "Room Resource Mailbox Management"
$form.Size = New-Object System.Drawing.Size(800, 650)
$form.StartPosition = "CenterScreen"

# Create DataGridView to display results
$dataGridView = New-Object System.Windows.Forms.DataGridView
$dataGridView.Location = New-Object System.Drawing.Point(10, 10)
$dataGridView.Size = New-Object System.Drawing.Size(760, 300)
$dataGridView.ColumnCount = 3
$dataGridView.Columns[0].Name = "Display Name"
$dataGridView.Columns[1].Name = "Primary SMTP Address"
$dataGridView.Columns[2].Name = "Working Hours TimeZone"
$dataGridView.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
$form.Controls.Add($dataGridView)

# Create ListBox for selecting rooms
$listBox = New-Object System.Windows.Forms.ListBox
$listBox.Location = New-Object System.Drawing.Point(10, 320)
$listBox.Size = New-Object System.Drawing.Size(300, 100)
$listBox.SelectionMode = "One"
$form.Controls.Add($listBox)

# Create ComboBox for selecting timezones
$timezoneComboBox = New-Object System.Windows.Forms.ComboBox
$timezoneComboBox.Location = New-Object System.Drawing.Point(320, 320)
$timezoneComboBox.Size = New-Object System.Drawing.Size(200, 30)
$timezoneComboBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
[System.TimeZoneInfo]::GetSystemTimeZones().Id | ForEach-Object { $timezoneComboBox.Items.Add($_) }
$timezoneComboBox.SelectedItem = "Eastern Standard Time"
$form.Controls.Add($timezoneComboBox)

# Create status label
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(10, 470)
$statusLabel.Size = New-Object System.Drawing.Size(760, 30)
$statusLabel.Text = "Ready"
$form.Controls.Add($statusLabel)

# Create buttons
$listButton = New-Object System.Windows.Forms.Button
$listButton.Location = New-Object System.Drawing.Point(10, 510)
$listButton.Size = New-Object System.Drawing.Size(150, 30)
$listButton.Text = "List All Rooms"
$form.Controls.Add($listButton)

$updateButton = New-Object System.Windows.Forms.Button
$updateButton.Location = New-Object System.Drawing.Point(170, 510)
$updateButton.Size = New-Object System.Drawing.Size(150, 30)
$updateButton.Text = "Update Selected Room"
$form.Controls.Add($updateButton)

$reportButton = New-Object System.Windows.Forms.Button
$reportButton.Location = New-Object System.Drawing.Point(330, 510)
$reportButton.Size = New-Object System.Drawing.Size(150, 30)
$reportButton.Text = "Report Non-Eastern Rooms"
$form.Controls.Add($reportButton)

$updateAllButton = New-Object System.Windows.Forms.Button
$updateAllButton.Location = New-Object System.Drawing.Point(490, 510)
$updateAllButton.Size = New-Object System.Drawing.Size(150, 30)
$updateAllButton.Text = "Update All to EST"
$form.Controls.Add($updateAllButton)

$exitButton = New-Object System.Windows.Forms.Button
$exitButton.Location = New-Object System.Drawing.Point(650, 510)
$exitButton.Size = New-Object System.Drawing.Size(120, 30)
$exitButton.Text = "Exit"
$form.Controls.Add($exitButton)

# Initialize rooms and populate ListBox
$global:rooms = $null
if (Connect-ToExchangeOnline) {
    $global:rooms = Get-RoomResourceMailboxes
    if ($global:rooms) {
        foreach ($room in $global:rooms) {
            $listBox.Items.Add($room.PrimarySmtpAddress)
        }
    } else {
        $statusLabel.Text = "No room mailboxes found."
        $exitButton.Add_Click({
            $disconnect = [System.Windows.Forms.MessageBox]::Show("Would you like to disconnect from Exchange Online?", "Disconnect", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($disconnect -eq "Yes") {
                Disconnect-ExchangeOnline -Confirm:$false
                [System.Windows.Forms.MessageBox]::Show("Disconnected from Exchange Online.", "Disconnected", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            }
            $form.Close()
        })
        return
    }
}

# Button click events
$listButton.Add_Click({
    $statusLabel.Text = "Listing all room resource mailboxes..."
    $dataGridView.Rows.Clear()
    foreach ($room in $global:rooms) {
        $timezoneInfo = Get-RoomTimezoneInfo -MailboxIdentity $room.PrimarySmtpAddress
        if ($timezoneInfo) {
            $dataGridView.Rows.Add($timezoneInfo.DisplayName, $timezoneInfo.PrimarySmtpAddress, $timezoneInfo.WorkingHoursTimeZone)
        }
    }
    $statusLabel.Text = "Listed $($global:rooms.Count) room resource mailboxes."
})

$updateButton.Add_Click({
    if ($listBox.SelectedItem) {
        $selectedRoom = $listBox.SelectedItem
        $newTimeZone = $timezoneComboBox.SelectedItem
        Update-RoomTimezone -MailboxIdentity $selectedRoom -NewTimeZone $newTimeZone -StatusLabel $statusLabel
    } else {
        $statusLabel.Text = "No room selected."
        [System.Windows.Forms.MessageBox]::Show("Please select a room from the list.", "No Room Selected", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    }
})

$reportButton.Add_Click({
    Report-NonEasternTimeRooms -Rooms $global:rooms -DataGridView $dataGridView -StatusLabel $statusLabel
})

$updateAllButton.Add_Click({
    $confirm = [System.Windows.Forms.MessageBox]::Show("Are you sure you want to update ALL room resource calendars to Eastern Standard Time?", "Confirm Update", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
    if ($confirm -eq "Yes") {
        $statusLabel.Text = "Updating all room resource calendars to Eastern Standard Time..."
        $successCount = 0
        foreach ($room in $global:rooms) {
            if (Update-RoomTimezone -MailboxIdentity $room.PrimarySmtpAddress -NewTimeZone "Eastern Standard Time" -StatusLabel $statusLabel) {
                $successCount++
            }
        }
        $statusLabel.Text = "Updated $successCount out of $($global:rooms.Count) room resource calendars to Eastern Standard Time."
        [System.Windows.Forms.MessageBox]::Show("Updated $successCount out of $($global:rooms.Count) room resource calendars to Eastern Standard Time.", "Bulk Update Complete", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    } else {
        $statusLabel.Text = "Bulk update cancelled."
    }
})

$exitButton.Add_Click({
    $statusLabel.Text = "Exiting application..."
    $disconnect = [System.Windows.Forms.MessageBox]::Show("Would you like to disconnect from Exchange Online?", "Disconnect", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
    if ($disconnect -eq "Yes") {
        Disconnect-ExchangeOnline -Confirm:$false
        $statusLabel.Text = "Disconnected from Exchange Online."
        [System.Windows.Forms.MessageBox]::Show("Disconnected from Exchange Online.", "Disconnected", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    }
    $form.Close()
})

# Show the form
[void]$form.ShowDialog()