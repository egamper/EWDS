#Requires -Version 5.1
<#
    EWDS - PowerShell version of the HTA (WinPE deployment with AD login)
    Requirements in WinPE: WinPE-WMI, WinPE-NetFx, WinPE-Scripting, WinPE-PowerShell
    (plus ADSI support, see https://www.deploymentresearch.com/adding-adsi-support-for-winpe-10/)
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.DirectoryServices

[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------- Settings
$Version        = '20261201'
$AdminPwLength  = 20                 # length of the generated local admin password
$UnattendPath   = 'X:\Unattend.xml'
$DriveLetter    = 'M:'
$LogFile        = 'X:\EWDS.log'      # in addition to the log window; $null = no log file

# ---------------------------------------------------------------- State
$state = @{
    DNSDomain    = ''
    DNSServer    = ''
    Path         = ''
    DriverPath   = ''
    User         = ''
    Password     = ''
    OS           = ''
    OU           = ''
    Model        = ''      # original model name
    DrvModel     = ''      # folder name (lowercase, special characters -> "-")
    Manufacturer = ''
    Serial       = ''
    Entries      = [ordered]@{}   # OS name -> line from EWDS.ini
}
$script:Loading = $false

# ---------------------------------------------------------------- GUI
$form = New-Object System.Windows.Forms.Form
$form.Text            = "EWDS MSEG $Version"
$form.ClientSize      = New-Object System.Drawing.Size(580, 700)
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
$cmbName.DropDownStyle = 'DropDown'     # editable: pick from the list or type a name
$cmbName.Location = New-Object System.Drawing.Point(15, 290)
$cmbName.Size = New-Object System.Drawing.Size(380, 24)
$form.Controls.Add($cmbName)

$null = New-Label 'Local Admin Password:' 325
$txtLocalAdmin = New-Object System.Windows.Forms.TextBox   # visible on purpose, so it can be noted down
$txtLocalAdmin.Location = New-Object System.Drawing.Point(15, 345)
$txtLocalAdmin.Size = New-Object System.Drawing.Size(380, 24)
$form.Controls.Add($txtLocalAdmin)

$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Text = 'Install'
$btnInstall.Font = New-Object System.Drawing.Font('Arial', 9, [System.Drawing.FontStyle]::Bold)
$btnInstall.Location = New-Object System.Drawing.Point(15, 380)
$btnInstall.Size = New-Object System.Drawing.Size(90, 28)
$form.Controls.Add($btnInstall)

$null = New-Label 'Log:' 420
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true
$txtLog.ReadOnly = $true
$txtLog.ScrollBars = 'Vertical'
$txtLog.Location = New-Object System.Drawing.Point(15, 440)
$txtLog.Size = New-Object System.Drawing.Size(550, 245)
$form.Controls.Add($txtLog)

# ---------------------------------------------------------------- Logging
# Levels: INFO, OK, WARN, ERROR, DEBUG. Passwords are never logged (length only).
function Write-Log([string]$msg, [string]$level = 'INFO') {
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'HH:mm:ss'), $level.PadRight(5), $msg
    $txtLog.AppendText($line + [Environment]::NewLine)
    if ($LogFile) {
        try { [System.IO.File]::AppendAllText($LogFile, $line + [Environment]::NewLine) } catch {}
    }
    [System.Windows.Forms.Application]::DoEvents()
}

function Write-LogError([string]$context, $err) {
    $ex = $err.Exception
    Write-Log "$context : $($ex.Message)" 'ERROR'
    Write-Log "  Type    : $($ex.GetType().FullName)" 'ERROR'
    if ($ex.InnerException) { Write-Log "  Inner   : $($ex.InnerException.Message)" 'ERROR' }
    if ($ex -is [System.Runtime.InteropServices.COMException]) {
        Write-Log ('  HRESULT : 0x{0:X8}' -f $ex.ErrorCode) 'ERROR'
    }
    if ($err.InvocationInfo) { Write-Log "  Line    : $($err.InvocationInfo.ScriptLineNumber)" 'DEBUG' }
}

# ---------------------------------------------------------------- Helper functions
$script:Rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider

# Uniformly distributed random integer in 0..($max-1) (rejection sampling, no modulo bias)
function Get-RandomIndex([int]$max) {
    $buf = New-Object byte[] 4
    $limit = [uint64]([math]::Floor(4294967296 / $max) * $max)
    do {
        $script:Rng.GetBytes($buf)
        $v = [uint64][BitConverter]::ToUInt32($buf, 0)
    } while ($v -ge $limit)
    return [int]($v % $max)
}

# Random password: at least one upper, lower, digit and symbol; ambiguous characters
# (0/O, 1/l/I) and '%' are left out ('%' would collide with the unattend placeholders)
function New-RandomPassword([int]$length = 20) {
    $upper = 'ABCDEFGHJKLMNPQRSTUVWXYZ'
    $lower = 'abcdefghijkmnopqrstuvwxyz'
    $digit = '23456789'
    $sym   = '!#*+-=?@_'
    $all   = $upper + $lower + $digit + $sym

    $chars = New-Object System.Collections.Generic.List[char]
    foreach ($set in @($upper, $lower, $digit, $sym)) { $chars.Add($set[(Get-RandomIndex $set.Length)]) }
    while ($chars.Count -lt $length) { $chars.Add($all[(Get-RandomIndex $all.Length)]) }

    # Fisher-Yates shuffle so the guaranteed characters are not always at the start
    for ($i = $chars.Count - 1; $i -gt 0; $i--) {
        $j = Get-RandomIndex ($i + 1)
        $tmp = $chars[$i]; $chars[$i] = $chars[$j]; $chars[$j] = $tmp
    }
    return -join $chars
}

function New-DirEntry([string]$path) {
    # Binds explicitly with the entered credentials and forces the bind
    Write-Log "LDAP bind: $path (as $($state.User)@$($state.DNSDomain))" 'DEBUG'
    $de = New-Object System.DirectoryServices.DirectoryEntry(
        $path, "$($state.User)@$($state.DNSDomain)", $state.Password,
        [System.DirectoryServices.AuthenticationTypes]::Secure)
    $null = $de.NativeObject      # throws if the bind fails
    return $de
}

function Update-Names {
    if ($script:Loading) { return }

    $state.OS = [string]$cmbOS.SelectedItem
    $cmbName.Items.Clear()
    $cmbName.Text = ''
    if (-not $state.OS) { Write-Log 'No OS selected' 'WARN'; return }

    Write-Log "--- Loading computer list for OS: $($state.OS) ---"

    $parts = $state.Entries[$state.OS] -split '#'
    if ($parts.Count -lt 2 -or -not $parts[1]) {
        Write-Log "EWDS.ini entry '$($state.OS)' has no OU (field 2)" 'ERROR'
        return
    }
    $state.OU = $parts[1]
    $dcPart = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
    $ldap = "LDAP://$($state.DNSDomain)/$($state.OU),$dcPart"
    Write-Log "OU      : $($state.OU)"
    Write-Log "LDAP    : $ldap"
    Write-Log "Serial  : '$($state.Serial)' (used for auto-selection)"

    try {
        $ou = New-DirEntry $ldap
        $ouDn = ''; $ouClass = ''
        try { $ouDn = [string]$ou.Properties['distinguishedName'].Value; $ouClass = [string]$ou.SchemaClassName } catch {}
        Write-Log "OU OK -> DN=$ouDn, class=$ouClass" 'OK'

        # Read objects with a DirectorySearcher (one level below the OU)
        $searcher = New-Object System.DirectoryServices.DirectorySearcher($ou)
        $searcher.Filter      = '(objectClass=*)'
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::OneLevel
        $searcher.PageSize    = 1000
        [void]$searcher.PropertiesToLoad.Add('name')
        [void]$searcher.PropertiesToLoad.Add('distinguishedName')
        [void]$searcher.PropertiesToLoad.Add('serialNumber')
        Write-Log "Search  : filter=$($searcher.Filter), scope=OneLevel" 'DEBUG'

        $results = $searcher.FindAll()
        $total = 0; $count = 0; $skipped = 0; $matched = ''

        foreach ($r in $results) {
            $total++
            $dn = ''
            if ($r.Properties['distinguishedname'].Count -gt 0) { $dn = [string]$r.Properties['distinguishedname'][0] }
            $cn = ''
            if ($r.Properties['name'].Count -gt 0) { $cn = [string]$r.Properties['name'][0] }
            $sn = ''
            if ($r.Properties['serialnumber'].Count -gt 0) { $sn = [string]$r.Properties['serialnumber'][0] }

            # Skip sub-OUs and objects without a name
            if (-not $dn.StartsWith('CN=', [System.StringComparison]::OrdinalIgnoreCase) -or -not $cn) {
                $skipped++
                continue
            }

            $idx = $cmbName.Items.Add($cn)
            $count++

            # Auto-select the device name based on the serial number
            if ($state.Serial -and $sn -and $sn -eq $state.Serial) {
                $cmbName.SelectedIndex = $idx
                $matched = $cn
            }
        }
        $results.Dispose()

        # Only a summary is logged, not the list of computers (it can get very long)
        Write-Log "Result: $total objects, $count computers, $skipped skipped (sub-OUs etc.)" 'OK'
        if ($matched) {
            Write-Log "Auto-selected by serial number: $matched" 'OK'
        } else {
            Write-Log 'No serial number match - select or type a name' 'WARN'
        }
        if ($total -eq 0) {
            Write-Log 'The OU contains no objects directly below it (sub-OU or wrong OU path in EWDS.ini?)' 'WARN'
        }
    }
    catch {
        Write-LogError 'OU query failed' $_
    }
}

# ---------------------------------------------------------------- Window_onLoad
$form.Add_Shown({
    Write-Log "=== EWDS MSEG $Version started ==="
    Write-Log "PowerShell $($PSVersionTable.PSVersion) | OS $([Environment]::OSVersion.Version) | Host $($env:COMPUTERNAME)" 'DEBUG'
    if ($PSCommandPath) { Write-Log "Script: $PSCommandPath" 'DEBUG' }
    if ($LogFile) { Write-Log "Log file: $LogFile" 'DEBUG' }

    # New random local admin password on every run (editable)
    $txtLocalAdmin.Text = New-RandomPassword $AdminPwLength
    Write-Log "Local admin password generated ($AdminPwLength characters)" 'OK'

    try {
        $nics = @(Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = True' -ErrorAction Stop)
        Write-Log "Network adapters with IP: $($nics.Count)"
        foreach ($nic in $nics) {
            Write-Log "  NIC: $($nic.Description)" 'DEBUG'
            Write-Log "       IP=$($nic.IPAddress -join ', ') GW=$($nic.DefaultIPGateway -join ', ') DHCP=$($nic.DHCPEnabled) MAC=$($nic.MACAddress)" 'DEBUG'
            Write-Log "       DNS=$($nic.DNSServerSearchOrder -join ', ') suffix='$($nic.DNSDomain)'" 'DEBUG'
            if (-not $state.DNSDomain -and $nic.DNSDomain) { $state.DNSDomain = $nic.DNSDomain }
            if (-not $state.DNSServer -and $nic.DNSServerSearchOrder -and $nic.DNSServerSearchOrder[0]) {
                $state.DNSServer = [string]$nic.DNSServerSearchOrder[0]
            }
        }
        if ($nics.Count -eq 0) { Write-Log 'No network adapter with an IP found (check drivers/DHCP)' 'WARN' }

        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $state.Model        = "$($cs.Model)".Trim()
        $state.Manufacturer = "$($cs.Manufacturer)".Trim()
        $state.DrvModel     = ($state.Model.ToLower() -replace '[ /\\:]', '-')

        $enc = Get-CimInstance Win32_SystemEnclosure -ErrorAction Stop
        $state.Serial = "$(@($enc)[0].SerialNumber)".Trim()
    }
    catch {
        Write-LogError 'WMI query failed' $_
    }

    $txtDomain.Text = $state.DNSDomain      # prefilled, can be overwritten

    Write-Log "Manufacturer : $($state.Manufacturer)"
    Write-Log "Model        : $($state.Model)  (folder: $($state.DrvModel))"
    Write-Log "Serial       : $($state.Serial)"
    Write-Log "DNS Domain   : $($state.DNSDomain)"
    Write-Log "DNS Server   : $($state.DNSServer)"
    if (-not $state.DNSDomain) { Write-Log 'No DNS domain detected - please enter it in the field' 'WARN' }
})

# ---------------------------------------------------------------- Login
$btnLogin.Add_Click({
    Write-Log '--- Login ---'
    $state.User      = $txtUser.Text.Trim()
    $state.Password  = $txtPass.Text
    $state.DNSDomain = $txtDomain.Text.Trim()

    if (-not $state.DNSDomain) { Write-Log 'DNS domain is missing!' 'ERROR'; return }
    if (-not $state.User)      { Write-Log 'Username is missing!' 'ERROR'; return }
    Write-Log "Domain: $($state.DNSDomain) | User: $($state.User) | Password length: $($state.Password.Length)"

    # Check DNS resolution of the domain
    try {
        $ips = [System.Net.Dns]::GetHostAddresses($state.DNSDomain) | ForEach-Object { $_.IPAddressToString }
        Write-Log "DNS resolution $($state.DNSDomain): $($ips -join ', ')" 'DEBUG'
    }
    catch {
        Write-Log "DNS resolution for $($state.DNSDomain) failed: $($_.Exception.Message)" 'WARN'
    }

    try {
        # Verify the AD login
        $null = New-DirEntry "LDAP://$($state.DNSDomain)"
    }
    catch {
        Write-LogError 'AD login failed' $_
        return
    }
    Write-Log 'AD login OK' 'OK'

    try {
        $state.Path       = "\\$($state.DNSDomain)\DFS\software\EWDS\"
        $state.DriverPath = $state.Path + 'Drivers\'

        # Connect the network drive
        $share = "\\$($state.DNSDomain)\DFS\software"

        # Disconnect a leftover mapping of the drive letter first (e.g. from an earlier session
        # of this script), otherwise: system error 85 "local device name is already in use"
        $cur = (& net.exe use $DriveLetter 2>&1 | ForEach-Object { $_.ToString() }) -join ' '
        if ($LASTEXITCODE -eq 0) {
            Write-Log "$DriveLetter is already connected - disconnecting the old connection" 'WARN'
            Write-Log "  Previous: $($cur -replace '\s+', ' ')" 'DEBUG'
            $del = (& net.exe use $DriveLetter /delete /y 2>&1 | ForEach-Object { $_.ToString() }) -join ' '
            Write-Log "  net use /delete -> exit code $LASTEXITCODE : $($del.Trim())" 'DEBUG'
        }

        Write-Log "Connecting $share as $DriveLetter"
        $out = (& net.exe use $DriveLetter $share "/user:$($state.User)@$($state.DNSDomain)" $state.Password 2>&1 |
                ForEach-Object { $_.ToString() }) -join ' '
        $rc = $LASTEXITCODE
        Write-Log "net use -> exit code $rc : $($out.Trim())" 'DEBUG'
        if ($rc -eq 1219 -or $out -match '1219') {
            Write-Log 'A connection to this server with different credentials already exists (error 1219) - try "net use * /delete /y"' 'WARN'
        }
        if ($rc -ne 0) { throw "net use failed (exit code $rc): $($out.Trim())" }
        Write-Log 'Network drive OK' 'OK'

        # Create the driver model folder
        if ($state.DrvModel) {
            $target = Join-Path $state.DriverPath $state.DrvModel
            Write-Log "Creating driver folder: $target"
            foreach ($dir in @($state.DriverPath, $target, "$target\x64", "$target\x86")) {
                $existed = Test-Path $dir
                $null = New-Item -ItemType Directory -Path $dir -Force
                Write-Log "  $dir $(if ($existed) { '(already existed)' } else { '(created)' })" 'DEBUG'
            }
        } else {
            Write-Log 'No model name - driver folder is not created' 'WARN'
        }

        # Load the OS list (format: name#OU#unattend template#install command)
        $iniPath = $state.Path + 'EWDS.ini'
        Write-Log "Reading $iniPath"
        if (-not (Test-Path $iniPath)) { throw "EWDS.ini not found: $iniPath" }

        $script:Loading = $true
        $cmbOS.Items.Clear()
        $state.Entries.Clear()
        $lineNo = 0
        foreach ($line in [System.IO.File]::ReadAllLines($iniPath)) {
            $lineNo++
            if ($line -ne '') {
                $norm = $line.Replace('###', '#').Replace('##', '#')
                $p = $norm -split '#'
                $name = $p[0]
                if ($state.Entries.Contains($name)) { Write-Log "  Line ${lineNo}: duplicate name '$name' - last entry wins" 'WARN' }
                $state.Entries[$name] = $norm
                if (-not $cmbOS.Items.Contains($name)) { $null = $cmbOS.Items.Add($name) }

                if ($p.Count -lt 4) {
                    Write-Log "  Line ${lineNo}: '$name' has only $($p.Count) of 4 fields" 'WARN'
                } else {
                    Write-Log "  OS '$name' | OU=$($p[1]) | template=$($p[2]) | command=$($p[3])" 'DEBUG'
                    if (-not (Test-Path $p[2])) { Write-Log "    Template not found: $($p[2])" 'WARN' }
                }
            }
        }
        $script:Loading = $false
        Write-Log "$($cmbOS.Items.Count) OS entries loaded" 'OK'
        if ($cmbOS.Items.Count -gt 0) { $cmbOS.SelectedIndex = 0 }   # triggers Update-Names
    }
    catch {
        $script:Loading = $false
        Write-LogError 'Error after login' $_
    }
})

$cmbOS.Add_SelectedIndexChanged({ Update-Names })

# ---------------------------------------------------------------- Install
$btnInstall.Add_Click({
    Write-Log '--- Install ---'
    $computerName  = $cmbName.Text.Trim()
    $localAdminPw  = $txtLocalAdmin.Text

    if (-not $state.OS)     { Write-Log 'Missing parameter: OS' 'ERROR'; return }
    if (-not $computerName) { Write-Log 'Missing parameter: computer name' 'ERROR'; return }
    if (-not $localAdminPw) { Write-Log 'Missing parameter: local admin password' 'ERROR'; return }

    try {
        $parts           = $state.Entries[$state.OS] -split '#'
        $templateFile    = $parts[2]
        $installCommand  = $parts[3]

        Write-Log "OS            : $($state.OS)"
        Write-Log "Computer name : $computerName"
        Write-Log "OU            : $($state.OU)"
        Write-Log "Domain        : $($state.DNSDomain)"
        Write-Log "Model         : $($state.DrvModel)"
        Write-Log "Local admin pw: set ($($localAdminPw.Length) characters)"
        Write-Log "Template      : $templateFile"
        if (-not (Test-Path $templateFile)) { throw "Unattend template not found: $templateFile" }

        # Does the computer account already exist? An existing account is reused by the
        # domain join and is NOT moved to the OU from the unattend file.
        try {
            $root = New-DirEntry "LDAP://$($state.DNSDomain)"
            $ds = New-Object System.DirectoryServices.DirectorySearcher($root)
            $safe = $computerName.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29')
            $ds.Filter = '(&(objectCategory=computer)(sAMAccountName=' + $safe + '$))'
            $ds.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
            [void]$ds.PropertiesToLoad.Add('distinguishedName')
            [void]$ds.PropertiesToLoad.Add('whenCreated')
            $hit = $ds.FindOne()
            if ($hit) {
                $hitDn = [string]$hit.Properties['distinguishedname'][0]
                $created = [string]$hit.Properties['whencreated'][0]
                Write-Log "Computer account already exists: $hitDn (created: $created)" 'WARN'
                $dcPart = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
                $expectedParent = $state.OU + ',' + $dcPart
                if (-not $hitDn.EndsWith(',' + $expectedParent, [System.StringComparison]::OrdinalIgnoreCase)) {
                    Write-Log "The account is NOT in the selected OU ($expectedParent) and will not be moved by the join" 'WARN'
                }
            } else {
                Write-Log "Computer account '$computerName' does not exist yet - it will be created by the join" 'DEBUG'
            }
        }
        catch {
            Write-Log "Account check failed: $($_.Exception.Message)" 'WARN'
        }

        Copy-Item -Path $templateFile -Destination $UnattendPath -Force
        Write-Log "Template copied to $UnattendPath" 'DEBUG'
        $xml = [System.IO.File]::ReadAllText($UnattendPath)

        $found = [regex]::Matches($xml, '%[A-Z]+%') | ForEach-Object { $_.Value } | Sort-Object -Unique
        Write-Log "Placeholders in template: $($found -join ' ')" 'DEBUG'

        # Escape XML special characters (&, <, >, ") in user name and passwords
        $esc = { param($s) [System.Security.SecurityElement]::Escape($s) }

        # MachineObjectOU needs the full DN including the DC=... part
        $dcPartFull = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
        $ouFull = $state.OU
        if ($ouFull -notmatch '(^|,)\s*DC=') { $ouFull = $ouFull + ',' + $dcPartFull }
        Write-Log "%OU% is replaced by: $ouFull"

        $xml = $xml.Replace('%OU%',            $ouFull).
                    Replace('%USERDOMAIN%',    $state.DNSDomain).
                    Replace('%USERNAME%',      (& $esc $state.User)).
                    Replace('%USERPASSWORD%',  (& $esc $state.Password)).
                    Replace('%ADMINPASSWORD%', (& $esc $localAdminPw)).
                    Replace('%DOMAIN%',        $state.DNSDomain).
                    Replace('%DNSDOMAIN%',     $state.DNSDomain).
                    Replace('%COMPUTERNAME%',  $computerName).
                    Replace('%MODEL%',         $state.DrvModel)

        $moum = [regex]::Matches($xml, '<MachineObjectOU>(.*?)</MachineObjectOU>') | ForEach-Object { $_.Groups[1].Value }
        if ($moum) { Write-Log "MachineObjectOU in Unattend.xml: $($moum -join ' | ')" 'INFO' }
        else       { Write-Log 'No <MachineObjectOU> found in the unattend file' 'WARN' }

        # Warn about placeholders that were not replaced
        $left = [regex]::Matches($xml, '%[A-Z]+%') | ForEach-Object { $_.Value } | Sort-Object -Unique
        if ($left) { Write-Log "Unreplaced placeholders: $($left -join ' ')" 'WARN' }

        [System.IO.File]::WriteAllText($UnattendPath, $xml, (New-Object System.Text.UTF8Encoding($false)))
        Write-Log "Unattend.xml written ($((Get-Item $UnattendPath).Length) bytes)" 'OK'

        Write-Log "Starting: cmd.exe /c `"$installCommand`""
        $proc = Start-Process -FilePath 'cmd.exe' -ArgumentList "/c `"$installCommand`"" -PassThru
        Write-Log "Process started (PID $($proc.Id))" 'OK'
    }
    catch {
        Write-LogError 'Install failed' $_
    }
})

[void]$form.ShowDialog()
