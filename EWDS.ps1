#Requires -Version 5.1
<#
    EWDS - PowerShell-Version des HTA (WinPE-Deployment mit AD-Login)
    Voraussetzungen in WinPE: WinPE-WMI, WinPE-NetFx, WinPE-PowerShell
    (und ADSI-Support, siehe https://www.deploymentresearch.com/adding-adsi-support-for-winpe-10/)
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.DirectoryServices

[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------- Einstellungen
$AdminPassword = 'pa$$w0rd'          # Wert fuer %ADMINPASSWORD% (Single Quotes!)
$UnattendPath  = 'X:\Unattend.xml'
$DriveLetter   = 'M:'

# ---------------------------------------------------------------- Zustand
$state = @{
    DNSDomain    = ''
    DNSServer    = ''
    Path         = ''
    DriverPath   = ''
    User         = ''
    Password     = ''
    OS           = ''
    OU           = ''
    Model        = ''      # Original-Modellname
    DrvModel     = ''      # Ordnername (lowercase, Sonderzeichen -> "-")
    Manufacturer = ''
    Serial       = ''
    Entries      = [ordered]@{}   # OS-Name -> Zeile aus EWDS.ini
}

# ---------------------------------------------------------------- GUI
$form = New-Object System.Windows.Forms.Form
$form.Text            = 'EWDS MSEG 20271122'
$form.ClientSize      = New-Object System.Drawing.Size(580, 655)
$form.StartPosition   = 'CenterScreen'
$form.BackColor       = [System.Drawing.Color]::FromArgb(242, 242, 242)
$form.Font            = New-Object System.Drawing.Font('Arial', 9)
$form.AutoScaleMode   = 'Dpi'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox     = $false

function New-Label($text, $y) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point(15, $y); $l.AutoSize = $true
    $form.Controls.Add($l); $l
}

$null = New-Label 'DNS Domain:' 10
$txtDomain = New-Object System.Windows.Forms.TextBox
$txtDomain.Location = New-Object System.Drawing.Point(15, 30)
$txtDomain.Size = New-Object System.Drawing.Size(380, 24)
$form.Controls.Add($txtDomain)

$null = New-Label 'Username:' 65
$txtUser = New-Object System.Windows.Forms.TextBox
$txtUser.Text = 'Administrator'
$txtUser.Location = New-Object System.Drawing.Point(15, 85)
$txtUser.Size = New-Object System.Drawing.Size(290, 24)
$form.Controls.Add($txtUser)

$null = New-Label 'Password:' 120
$txtPass = New-Object System.Windows.Forms.TextBox
$txtPass.UseSystemPasswordChar = $true
$txtPass.Location = New-Object System.Drawing.Point(15, 140)
$txtPass.Size = New-Object System.Drawing.Size(290, 24)
$form.Controls.Add($txtPass)

$btnLogin = New-Object System.Windows.Forms.Button
$btnLogin.Text = 'Login'
$btnLogin.Font = New-Object System.Drawing.Font('Arial', 9, [System.Drawing.FontStyle]::Bold)
$btnLogin.Location = New-Object System.Drawing.Point(15, 175)
$btnLogin.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.Add($btnLogin)

$null = New-Label 'OS:' 215
$cmbOS = New-Object System.Windows.Forms.ComboBox
$cmbOS.DropDownStyle = 'DropDownList'
$cmbOS.Location = New-Object System.Drawing.Point(15, 235)
$cmbOS.Size = New-Object System.Drawing.Size(380, 24)
$form.Controls.Add($cmbOS)

$null = New-Label 'Name:' 270
$cmbName = New-Object System.Windows.Forms.ComboBox
$cmbName.DropDownStyle = 'DropDown'     # editierbar: Auswahl oder freie Eingabe
$cmbName.Location = New-Object System.Drawing.Point(15, 290)
$cmbName.Size = New-Object System.Drawing.Size(380, 24)
$form.Controls.Add($cmbName)

$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Text = 'Install'
$btnInstall.Font = New-Object System.Drawing.Font('Arial', 9, [System.Drawing.FontStyle]::Bold)
$btnInstall.Location = New-Object System.Drawing.Point(15, 325)
$btnInstall.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.Add($btnInstall)

$null = New-Label 'Log:' 365
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true
$txtLog.ReadOnly = $true
$txtLog.ScrollBars = 'Vertical'
$txtLog.Location = New-Object System.Drawing.Point(15, 385)
$txtLog.Size = New-Object System.Drawing.Size(550, 255)
$form.Controls.Add($txtLog)

function Write-Log([string]$msg) {
    $txtLog.AppendText($msg + [Environment]::NewLine)
    [System.Windows.Forms.Application]::DoEvents()
}

# ---------------------------------------------------------------- Hilfsfunktionen
function New-DirEntry([string]$path) {
    # Bindet explizit mit den eingegebenen Credentials und erzwingt den Bind
    $de = New-Object System.DirectoryServices.DirectoryEntry(
        $path, "$($state.User)@$($state.DNSDomain)", $state.Password,
        [System.DirectoryServices.AuthenticationTypes]::Secure)
    $null = $de.NativeObject      # wirft Exception, wenn Bind fehlschlaegt
    return $de
}

function Update-Names {
    $state.OS = [string]$cmbOS.SelectedItem
    $cmbName.Items.Clear()
    $cmbName.Text = ''
    if (-not $state.OS) { return }

    $parts = $state.Entries[$state.OS] -split '#'
    $state.OU = $parts[1]
    $dcPart = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
    $ldap = "LDAP://$($state.DNSDomain)/$($state.OU),$dcPart"

    try {
        $ou = New-DirEntry $ldap
        Write-Log 'OU OK'

        foreach ($obj in $ou.Children) {
            if ($obj.Name -like 'CN=*') {
                $cn = [string]$obj.Properties['cn'][0]
                $idx = $cmbName.Items.Add($cn)

                # Geraetenamen anhand der Seriennummer automatisch auswaehlen
                if ($state.Serial -and
                    [string]$obj.Properties['serialNumber'].Value -eq $state.Serial) {
                    $cmbName.SelectedIndex = $idx
                }
            }
        }
    }
    catch {
        Write-Log "OU not found error: $($_.Exception.Message)"
    }
}

# ---------------------------------------------------------------- Window_onLoad
$form.Add_Shown({
    try {
        $nics = Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = True' -ErrorAction Stop
        foreach ($nic in $nics) {
            if (-not $state.DNSDomain -and $nic.DNSDomain) { $state.DNSDomain = $nic.DNSDomain }
            if (-not $state.DNSServer -and $nic.DNSServerSearchOrder -and $nic.DNSServerSearchOrder[0]) {
                $state.DNSServer = [string]$nic.DNSServerSearchOrder[0]
            }
        }

        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $state.Model        = "$($cs.Model)".Trim()
        $state.Manufacturer = "$($cs.Manufacturer)".Trim()
        $state.DrvModel     = ($state.Model.ToLower() -replace '[ /\\:]', '-')

        $enc = Get-CimInstance Win32_SystemEnclosure -ErrorAction Stop
        $state.Serial = "$(@($enc)[0].SerialNumber)".Trim()
    }
    catch {
        Write-Log "WMI error: $($_.Exception.Message)"
    }

    $txtDomain.Text = $state.DNSDomain      # vorbefuellt, kann ueberschrieben werden

    Write-Log "Manufacturer:$($state.Manufacturer)"
    Write-Log "Model:$($state.DrvModel)"
    Write-Log "SN:$($state.Serial)"
    Write-Log "DNS Domain:$($state.DNSDomain)"
    Write-Log "DNS Server:$($state.DNSServer)"
})

# ---------------------------------------------------------------- Login
$btnLogin.Add_Click({
    $state.User     = $txtUser.Text
    $state.Password = $txtPass.Text
    $state.DNSDomain = $txtDomain.Text.Trim()

    if (-not $state.DNSDomain) {
        Write-Log 'DNS Domain missing!'
        return
    }

    try {
        # AD-Login pruefen
        $null = New-DirEntry "LDAP://$($state.DNSDomain)"
    }
    catch {
        Write-Log "AD login error: $($_.Exception.Message)"
        return
    }
    Write-Log 'AD login OK'

    try {
        $state.Path       = "\\$($state.DNSDomain)\DFS\software\EWDS\"
        $state.DriverPath = $state.Path + 'Drivers\'

        # Netzlaufwerk verbinden
        $share = "\\$($state.DNSDomain)\DFS\software"
        Write-Log "Try monting $share"
        $out = & net.exe use $DriveLetter $share "/user:$($state.User)@$($state.DNSDomain)" $state.Password 2>&1
        if ($LASTEXITCODE -ne 0) { throw ($out -join ' ') }
        Write-Log 'OK'

        # Treiber-Modellordner anlegen
        if ($state.DrvModel) {
            $target = Join-Path $state.DriverPath $state.DrvModel
            Write-Log "Create $target"
            foreach ($dir in @($state.DriverPath, $target, "$target\x64", "$target\x86")) {
                $null = New-Item -ItemType Directory -Path $dir -Force
            }
        }

        # OS-Liste laden (Format: Name#OU#Unattend-Vorlage#Installationsbefehl)
        $cmbOS.Items.Clear()
        $state.Entries.Clear()
        foreach ($line in [System.IO.File]::ReadAllLines($state.Path + 'EWDS.ini')) {
            if ($line -ne '') {
                $norm = $line.Replace('###', '#').Replace('##', '#')
                $name = ($norm -split '#')[0]
                $state.Entries[$name] = $norm
                $null = $cmbOS.Items.Add($name)
            }
        }
        if ($cmbOS.Items.Count -gt 0) { $cmbOS.SelectedIndex = 0 }   # loest Update-Names aus
    }
    catch {
        Write-Log "Error: $($_.Exception.Message)"
    }
})

$cmbOS.Add_SelectedIndexChanged({ Update-Names })

# ---------------------------------------------------------------- Install
$btnInstall.Add_Click({
    $computerName = $cmbName.Text.Trim()

    if (-not $state.OS -or -not $computerName) {
        Write-Log 'Parameters missing!'
        return
    }

    try {
        $parts           = $state.Entries[$state.OS] -split '#'
        $templateFile    = $parts[2]
        $installCommand  = $parts[3]

        Copy-Item -Path $templateFile -Destination $UnattendPath -Force
        $xml = [System.IO.File]::ReadAllText($UnattendPath)

        # XML-Sonderzeichen (&, <, >, ") in Benutzer/Passwort escapen
        $esc = { param($s) [System.Security.SecurityElement]::Escape($s) }

        $xml = $xml.Replace('%OU%',            $state.OU).
                    Replace('%USERDOMAIN%',    $state.DNSDomain).
                    Replace('%USERNAME%',      (& $esc $state.User)).
                    Replace('%USERPASSWORD%',  (& $esc $state.Password)).
                    Replace('%ADMINPASSWORD%', (& $esc $AdminPassword)).
                    Replace('%DOMAIN%',        $state.DNSDomain).
                    Replace('%DNSDOMAIN%',     $state.DNSDomain).
                    Replace('%COMPUTERNAME%',  $computerName).
                    Replace('%MODEL%',         $state.DrvModel)

        [System.IO.File]::WriteAllText($UnattendPath, $xml, (New-Object System.Text.UTF8Encoding($false)))

        Start-Process -FilePath 'cmd.exe' -ArgumentList "/c `"$installCommand`""
        Write-Log "cmd.exe /c `"$installCommand`""
    }
    catch {
        Write-Log "Install error: $($_.Exception.Message)"
    }
})

[void]$form.ShowDialog()
