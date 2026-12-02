#Requires -Version 5.1
<#
    EWDS - PowerShell-Version des HTA (WinPE-Deployment mit AD-Login)
    Voraussetzungen in WinPE: WinPE-WMI, WinPE-NetFx, WinPE-Scripting, WinPE-PowerShell
    (und ADSI-Support, siehe https://www.deploymentresearch.com/adding-adsi-support-for-winpe-10/)
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.DirectoryServices

[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------------------------------------------------------------- Einstellungen
$Version       = '20271122'
$AdminPassword = 'pa$$w0rd'          # Wert fuer %ADMINPASSWORD% (Single Quotes!)
$UnattendPath  = 'X:\Unattend.xml'
$DriveLetter   = 'M:'
$LogFile       = 'X:\EWDS.log'       # zusaetzlich zum Log-Fenster; $null = keine Logdatei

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
$txtLog.Size = New-Object System.Drawing.Size(550, 300)
$form.Controls.Add($txtLog)

# ---------------------------------------------------------------- Logging
# Level: INFO, OK, WARN, ERROR, DEBUG. Passwoerter werden nie geloggt.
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
    Write-Log "  Typ     : $($ex.GetType().FullName)" 'ERROR'
    if ($ex.InnerException) { Write-Log "  Inner   : $($ex.InnerException.Message)" 'ERROR' }
    if ($ex -is [System.Runtime.InteropServices.COMException]) {
        Write-Log ('  HRESULT : 0x{0:X8}' -f $ex.ErrorCode) 'ERROR'
    }
    if ($err.InvocationInfo) { Write-Log "  Zeile   : $($err.InvocationInfo.ScriptLineNumber)" 'DEBUG' }
}

# ---------------------------------------------------------------- Hilfsfunktionen
function New-DirEntry([string]$path) {
    # Bindet explizit mit den eingegebenen Credentials und erzwingt den Bind
    Write-Log "LDAP-Bind: $path (als $($state.User)@$($state.DNSDomain))" 'DEBUG'
    $de = New-Object System.DirectoryServices.DirectoryEntry(
        $path, "$($state.User)@$($state.DNSDomain)", $state.Password,
        [System.DirectoryServices.AuthenticationTypes]::Secure)
    $null = $de.NativeObject      # wirft Exception, wenn Bind fehlschlaegt
    return $de
}

function Update-Names {
    if ($script:Loading) { return }

    $state.OS = [string]$cmbOS.SelectedItem
    $cmbName.Items.Clear()
    $cmbName.Text = ''
    if (-not $state.OS) { Write-Log 'Kein OS ausgewaehlt' 'WARN'; return }

    Write-Log "--- Lade Computerliste fuer OS: $($state.OS) ---"

    $parts = $state.Entries[$state.OS] -split '#'
    if ($parts.Count -lt 2 -or -not $parts[1]) {
        Write-Log "EWDS.ini-Eintrag '$($state.OS)' hat keine OU (Spalte 2)" 'ERROR'
        return
    }
    $state.OU = $parts[1]
    $dcPart = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
    $ldap = "LDAP://$($state.DNSDomain)/$($state.OU),$dcPart"
    Write-Log "OU      : $($state.OU)"
    Write-Log "LDAP    : $ldap"
    Write-Log "Serial  : '$($state.Serial)' (fuer Auto-Auswahl)"

    try {
        $ou = New-DirEntry $ldap
        $ouDn = ''; $ouClass = ''
        try { $ouDn = [string]$ou.Properties['distinguishedName'].Value; $ouClass = [string]$ou.SchemaClassName } catch {}
        Write-Log "OU OK -> DN=$ouDn, Klasse=$ouClass" 'OK'

        # Objekte per DirectorySearcher lesen (eine Ebene unterhalb der OU)
        $searcher = New-Object System.DirectoryServices.DirectorySearcher($ou)
        $searcher.Filter      = '(objectClass=*)'
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::OneLevel
        $searcher.PageSize    = 1000
        [void]$searcher.PropertiesToLoad.Add('name')
        [void]$searcher.PropertiesToLoad.Add('distinguishedName')
        [void]$searcher.PropertiesToLoad.Add('objectClass')
        [void]$searcher.PropertiesToLoad.Add('serialNumber')
        Write-Log "Suche   : Filter=$($searcher.Filter), Scope=OneLevel" 'DEBUG'

        $results = $searcher.FindAll()
        $total = 0; $count = 0; $skipped = 0; $matched = ''

        foreach ($r in $results) {
            $total++
            $dn = ''
            if ($r.Properties['distinguishedname'].Count -gt 0) { $dn = [string]$r.Properties['distinguishedname'][0] }
            $cn = ''
            if ($r.Properties['name'].Count -gt 0) { $cn = [string]$r.Properties['name'][0] }
            $cls = ''
            if ($r.Properties['objectclass'].Count -gt 0) { $cls = [string]($r.Properties['objectclass'][($r.Properties['objectclass'].Count - 1)]) }
            $sn = ''
            if ($r.Properties['serialnumber'].Count -gt 0) { $sn = [string]$r.Properties['serialnumber'][0] }

            if (-not $dn.StartsWith('CN=', [System.StringComparison]::OrdinalIgnoreCase)) {
                $skipped++
                Write-Log "  - uebersprungen (kein CN=): $dn [$cls]" 'DEBUG'
                continue
            }
            if (-not $cn) {
                $skipped++
                Write-Log "  - uebersprungen (kein Name): $dn" 'WARN'
                continue
            }

            $idx = $cmbName.Items.Add($cn)
            $count++
            Write-Log "  + $cn [$cls] serial='$sn'" 'DEBUG'

            # Geraetenamen anhand der Seriennummer automatisch auswaehlen
            if ($state.Serial -and $sn -and $sn -eq $state.Serial) {
                $cmbName.SelectedIndex = $idx
                $matched = $cn
            }
        }
        $results.Dispose()

        Write-Log "Ergebnis: $total Objekte, $count Computer, $skipped uebersprungen" 'OK'
        if ($matched) {
            Write-Log "Auto-Auswahl per Seriennummer: $matched" 'OK'
        } else {
            Write-Log 'Keine Seriennummer-Uebereinstimmung - Name bitte waehlen oder eintippen' 'WARN'
        }
        if ($total -eq 0) {
            Write-Log 'Die OU enthaelt keine Objekte direkt unterhalb (evtl. Unter-OU oder falscher OU-Pfad in EWDS.ini)' 'WARN'
        }
    }
    catch {
        Write-LogError 'OU-Abfrage fehlgeschlagen' $_
    }
}

# ---------------------------------------------------------------- Window_onLoad
$form.Add_Shown({
    Write-Log "=== EWDS MSEG $Version gestartet ==="
    Write-Log "PowerShell $($PSVersionTable.PSVersion) | OS $([Environment]::OSVersion.Version) | Rechner $($env:COMPUTERNAME)" 'DEBUG'
    if ($PSCommandPath) { Write-Log "Skript: $PSCommandPath" 'DEBUG' }
    if ($LogFile) { Write-Log "Logdatei: $LogFile" 'DEBUG' }

    try {
        $nics = @(Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = True' -ErrorAction Stop)
        Write-Log "Netzwerkadapter mit IP: $($nics.Count)"
        foreach ($nic in $nics) {
            Write-Log "  NIC: $($nic.Description)" 'DEBUG'
            Write-Log "       IP=$($nic.IPAddress -join ', ') GW=$($nic.DefaultIPGateway -join ', ') DHCP=$($nic.DHCPEnabled) MAC=$($nic.MACAddress)" 'DEBUG'
            Write-Log "       DNS=$($nic.DNSServerSearchOrder -join ', ') Suffix='$($nic.DNSDomain)'" 'DEBUG'
            if (-not $state.DNSDomain -and $nic.DNSDomain) { $state.DNSDomain = $nic.DNSDomain }
            if (-not $state.DNSServer -and $nic.DNSServerSearchOrder -and $nic.DNSServerSearchOrder[0]) {
                $state.DNSServer = [string]$nic.DNSServerSearchOrder[0]
            }
        }
        if ($nics.Count -eq 0) { Write-Log 'Kein Netzwerkadapter mit IP gefunden (Treiber/DHCP pruefen)' 'WARN' }

        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $state.Model        = "$($cs.Model)".Trim()
        $state.Manufacturer = "$($cs.Manufacturer)".Trim()
        $state.DrvModel     = ($state.Model.ToLower() -replace '[ /\\:]', '-')

        $enc = Get-CimInstance Win32_SystemEnclosure -ErrorAction Stop
        $state.Serial = "$(@($enc)[0].SerialNumber)".Trim()
    }
    catch {
        Write-LogError 'WMI-Abfrage fehlgeschlagen' $_
    }

    $txtDomain.Text = $state.DNSDomain      # vorbefuellt, kann ueberschrieben werden

    Write-Log "Manufacturer : $($state.Manufacturer)"
    Write-Log "Model        : $($state.Model)  (Ordner: $($state.DrvModel))"
    Write-Log "Serial       : $($state.Serial)"
    Write-Log "DNS Domain   : $($state.DNSDomain)"
    Write-Log "DNS Server   : $($state.DNSServer)"
    if (-not $state.DNSDomain) { Write-Log 'Keine DNS-Domain erkannt - bitte im Feld eintragen' 'WARN' }
})

# ---------------------------------------------------------------- Login
$btnLogin.Add_Click({
    Write-Log '--- Login ---'
    $state.User      = $txtUser.Text.Trim()
    $state.Password  = $txtPass.Text
    $state.DNSDomain = $txtDomain.Text.Trim()

    if (-not $state.DNSDomain) { Write-Log 'DNS Domain fehlt!' 'ERROR'; return }
    if (-not $state.User)      { Write-Log 'Username fehlt!' 'ERROR'; return }
    Write-Log "Domain: $($state.DNSDomain) | User: $($state.User) | Passwortlaenge: $($state.Password.Length)"

    # DNS-Aufloesung der Domain pruefen
    try {
        $ips = [System.Net.Dns]::GetHostAddresses($state.DNSDomain) | ForEach-Object { $_.IPAddressToString }
        Write-Log "DNS-Aufloesung $($state.DNSDomain): $($ips -join ', ')" 'DEBUG'
    }
    catch {
        Write-Log "DNS-Aufloesung fuer $($state.DNSDomain) fehlgeschlagen: $($_.Exception.Message)" 'WARN'
    }

    try {
        # AD-Login pruefen
        $null = New-DirEntry "LDAP://$($state.DNSDomain)"
    }
    catch {
        Write-LogError 'AD login fehlgeschlagen' $_
        return
    }
    Write-Log 'AD login OK' 'OK'

    try {
        $state.Path       = "\\$($state.DNSDomain)\DFS\software\EWDS\"
        $state.DriverPath = $state.Path + 'Drivers\'

        # Netzlaufwerk verbinden
        $share = "\\$($state.DNSDomain)\DFS\software"
        Write-Log "Verbinde $share als $DriveLetter"
        $out = & net.exe use $DriveLetter $share "/user:$($state.User)@$($state.DNSDomain)" $state.Password 2>&1
        $rc = $LASTEXITCODE
        Write-Log "net use -> ExitCode $rc : $(($out | Out-String).Trim())" 'DEBUG'
        if ($rc -ne 0) { throw "net use fehlgeschlagen (ExitCode $rc): $(($out | Out-String).Trim())" }
        Write-Log 'Netzlaufwerk OK' 'OK'

        # Treiber-Modellordner anlegen
        if ($state.DrvModel) {
            $target = Join-Path $state.DriverPath $state.DrvModel
            Write-Log "Erstelle Treiberordner: $target"
            foreach ($dir in @($state.DriverPath, $target, "$target\x64", "$target\x86")) {
                $existed = Test-Path $dir
                $null = New-Item -ItemType Directory -Path $dir -Force
                Write-Log "  $dir $(if ($existed) { '(existierte bereits)' } else { '(neu angelegt)' })" 'DEBUG'
            }
        } else {
            Write-Log 'Kein Modellname - Treiberordner wird nicht angelegt' 'WARN'
        }

        # OS-Liste laden (Format: Name#OU#Unattend-Vorlage#Installationsbefehl)
        $iniPath = $state.Path + 'EWDS.ini'
        Write-Log "Lese $iniPath"
        if (-not (Test-Path $iniPath)) { throw "EWDS.ini nicht gefunden: $iniPath" }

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
                if ($state.Entries.Contains($name)) { Write-Log "  Zeile ${lineNo}: doppelter Name '$name' - letzter Eintrag gilt" 'WARN' }
                $state.Entries[$name] = $norm
                if (-not $cmbOS.Items.Contains($name)) { $null = $cmbOS.Items.Add($name) }

                if ($p.Count -lt 4) {
                    Write-Log "  Zeile ${lineNo}: '$name' hat nur $($p.Count) von 4 Feldern" 'WARN'
                } else {
                    Write-Log "  OS '$name' | OU=$($p[1]) | Vorlage=$($p[2]) | Befehl=$($p[3])" 'DEBUG'
                    if (-not (Test-Path $p[2])) { Write-Log "    Vorlage nicht gefunden: $($p[2])" 'WARN' }
                }
            }
        }
        $script:Loading = $false
        Write-Log "$($cmbOS.Items.Count) OS-Eintraege geladen" 'OK'
        if ($cmbOS.Items.Count -gt 0) { $cmbOS.SelectedIndex = 0 }   # loest Update-Names aus
    }
    catch {
        $script:Loading = $false
        Write-LogError 'Fehler nach Login' $_
    }
})

$cmbOS.Add_SelectedIndexChanged({ Update-Names })

# ---------------------------------------------------------------- Install
$btnInstall.Add_Click({
    Write-Log '--- Install ---'
    $computerName = $cmbName.Text.Trim()

    if (-not $state.OS)    { Write-Log 'Parameter fehlt: OS' 'ERROR'; return }
    if (-not $computerName) { Write-Log 'Parameter fehlt: Computername' 'ERROR'; return }

    try {
        $parts           = $state.Entries[$state.OS] -split '#'
        $templateFile    = $parts[2]
        $installCommand  = $parts[3]

        Write-Log "OS          : $($state.OS)"
        Write-Log "Computername: $computerName"
        Write-Log "OU          : $($state.OU)"
        Write-Log "Domain      : $($state.DNSDomain)"
        Write-Log "Modell      : $($state.DrvModel)"
        Write-Log "Vorlage     : $templateFile"
        if (-not (Test-Path $templateFile)) { throw "Unattend-Vorlage nicht gefunden: $templateFile" }

        # Existiert das Computerkonto schon? Beim Domain-Join wird ein vorhandenes Konto
        # wiederverwendet und NICHT in die OU aus der Unattend.xml verschoben.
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
                Write-Log "Computerkonto existiert bereits: $hitDn (erstellt: $created)" 'WARN'
                $dcPart = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
                $expectedParent = $state.OU + ',' + $dcPart
                if (-not $hitDn.EndsWith(',' + $expectedParent, [System.StringComparison]::OrdinalIgnoreCase)) {
                    Write-Log "Das Konto liegt NICHT in der gewaehlten OU ($expectedParent) und wird beim Join dort nicht verschoben" 'WARN'
                }
            } else {
                Write-Log "Computerkonto '$computerName' existiert noch nicht - wird beim Join neu angelegt" 'DEBUG'
            }
        }
        catch {
            Write-Log "Konto-Pruefung fehlgeschlagen: $($_.Exception.Message)" 'WARN'
        }

        Copy-Item -Path $templateFile -Destination $UnattendPath -Force
        Write-Log "Vorlage kopiert nach $UnattendPath" 'DEBUG'
        $xml = [System.IO.File]::ReadAllText($UnattendPath)

        $found = [regex]::Matches($xml, '%[A-Z]+%') | ForEach-Object { $_.Value } | Sort-Object -Unique
        Write-Log "Platzhalter in Vorlage: $($found -join ' ')" 'DEBUG'

        # XML-Sonderzeichen (&, <, >, ") in Benutzer/Passwort escapen
        $esc = { param($s) [System.Security.SecurityElement]::Escape($s) }

        # MachineObjectOU braucht den vollstaendigen DN inkl. DC=...-Teil
        $dcPartFull = 'DC=' + ($state.DNSDomain -replace '\.', ',DC=')
        $ouFull = $state.OU
        if ($ouFull -notmatch '(^|,)\s*DC=') { $ouFull = $ouFull + ',' + $dcPartFull }
        Write-Log "%OU% wird ersetzt durch: $ouFull"

        $xml = $xml.Replace('%OU%',            $ouFull).
                    Replace('%USERDOMAIN%',    $state.DNSDomain).
                    Replace('%USERNAME%',      (& $esc $state.User)).
                    Replace('%USERPASSWORD%',  (& $esc $state.Password)).
                    Replace('%ADMINPASSWORD%', (& $esc $AdminPassword)).
                    Replace('%DOMAIN%',        $state.DNSDomain).
                    Replace('%DNSDOMAIN%',     $state.DNSDomain).
                    Replace('%COMPUTERNAME%',  $computerName).
                    Replace('%MODEL%',         $state.DrvModel)

        $moum = [regex]::Matches($xml, '<MachineObjectOU>(.*?)</MachineObjectOU>') | ForEach-Object { $_.Groups[1].Value }
        if ($moum) { Write-Log "MachineObjectOU in Unattend.xml: $($moum -join ' | ')" 'INFO' }
        else       { Write-Log 'Kein <MachineObjectOU> in der Unattend.xml gefunden' 'WARN' }

        $left = [regex]::Matches($xml, '%[A-Z]+%') | ForEach-Object { $_.Value } | Sort-Object -Unique
        if ($left) { Write-Log "Nicht ersetzte Platzhalter: $($left -join ' ')" 'WARN' }

        [System.IO.File]::WriteAllText($UnattendPath, $xml, (New-Object System.Text.UTF8Encoding($false)))
        Write-Log "Unattend.xml geschrieben ($((Get-Item $UnattendPath).Length) Bytes)" 'OK'

        Write-Log "Starte: cmd.exe /c `"$installCommand`""
        $proc = Start-Process -FilePath 'cmd.exe' -ArgumentList "/c `"$installCommand`"" -PassThru
        Write-Log "Prozess gestartet (PID $($proc.Id))" 'OK'
    }
    catch {
        Write-LogError 'Install fehlgeschlagen' $_
    }
})

[void]$form.ShowDialog()
