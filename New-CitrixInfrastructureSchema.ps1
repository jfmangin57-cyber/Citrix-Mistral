#Requires -Version 5.1
<#
.SYNOPSIS
    Citrix CVAD Infrastructure Schema Generator.

.DESCRIPTION
    GUI wizard (default mode) that collects the Citrix infrastructure building blocks
    (Delivery Controllers, StoreFront, NetScaler DMZ/LAN appliances, License Server /
    RDS CAL / KMS placement, PVS, WEM, Session Recording, SQL servers and FSLogix file
    servers), lets you review hostnames / IP addresses (NSIP / SNIP / VIP for NetScaler,
    TCP port + instance name for SQL), and generates an interactive HTML architecture
    schema in the style of the "Citrix CVAD Full Infrastructure & Database Port
    Architecture" blueprint (zones, cards, connection badges, flow filters and a
    firewall / database port matrix).

    A console mode is available for automation: -NoGui.

.PARAMETER NoGui
    Skip the GUI and generate the schema from the parameter values / defaults.

.PARAMETER DeliveryControllers
    Number of Delivery Controllers (DDC). Default 2.

.PARAMETER StoreFrontServers
    Number of StoreFront servers. Default 2.

.PARAMETER NetScalerDmz
    Number of NetScaler DMZ appliances (Gateway). Default 2.

.PARAMETER NetScalerLan
    Number of NetScaler LAN appliances (Load Balancer). Default 2.

.PARAMETER LicenseSplit
    When specified, Microsoft RDS CAL / KMS are hosted on a separate server from the
    Citrix License Server. Default: hosted on the same server.

.PARAMETER PvsServers
    Number of Citrix Provisioning (PVS) servers. Default 2.

.PARAMETER WemServers
    Number of WEM infrastructure servers. Default 1.

.PARAMETER RecordingServers
    Number of Session Recording servers. Default 1.

.PARAMETER SqlServers
    Number of SQL servers. Default 2.

.PARAMETER FileServers
    Number of file servers hosting FSLogix profiles. Default 2.

.PARAMETER BaseIp
    First IP address used by the automatic IP / hostname suggestion engine.

.PARAMETER OutFile
    Path of the generated HTML file (console mode or pre-selected save target).

.EXAMPLE
    .\New-CitrixInfrastructureSchema.ps1
    Launches the GUI wizard.

.EXAMPLE
    .\New-CitrixInfrastructureSchema.ps1 -NoGui -DeliveryControllers 4 -PvsServers 4 -OutFile C:\Temp\schema.html
#>
[CmdletBinding()]
param(
    [switch]$NoGui,
    [ValidateRange(1, 99)]  [int]$DeliveryControllers = 2,
    [ValidateRange(0, 99)]  [int]$StoreFrontServers   = 2,
    [ValidateRange(0, 99)]  [int]$NetScalerDmz        = 2,
    [ValidateRange(0, 99)]  [int]$NetScalerLan        = 2,
    [switch]$LicenseSplit,
    [ValidateRange(0, 99)]  [int]$PvsServers          = 2,
    [ValidateRange(0, 99)]  [int]$WemServers          = 1,
    [ValidateRange(0, 99)]  [int]$RecordingServers    = 1,
    [ValidateRange(1, 99)]  [int]$SqlServers          = 2,
    [ValidateRange(1, 99)]  [int]$FileServers         = 2,
    [string]$BaseIp = '10.0.0.11',
    [string]$OutFile = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

# ---------------------------------------------------------------------------
# Role definitions used by both the GUI and the console mode
# ---------------------------------------------------------------------------
$script:RoleDefs = @(
    @{ Key = 'ddcs';        Title = 'Delivery Controllers (CVAD)';         Props = @('name', 'ip');                   Prefix = 'DDC' },
    @{ Key = 'storefront';  Title = 'StoreFront Servers';                  Props = @('name', 'ip');                   Prefix = 'SF' },
    @{ Key = 'nsDmz';       Title = 'NetScaler DMZ Appliances (Gateway)';  Props = @('name', 'nsip', 'snip', 'vip');  Prefix = 'NS-DMZ' },
    @{ Key = 'nsLan';       Title = 'NetScaler LAN Appliances (LB)';       Props = @('name', 'nsip', 'snip', 'vip');  Prefix = 'NS-LAN' },
    @{ Key = 'pvs';         Title = 'Provisioning Services (PVS) Servers'; Props = @('name', 'ip');                   Prefix = 'PVS' },
    @{ Key = 'wem';         Title = 'WEM Infrastructure Servers';          Props = @('name', 'ip');                   Prefix = 'WEM' },
    @{ Key = 'recording';   Title = 'Session Recording Servers';           Props = @('name', 'ip');                   Prefix = 'REC' },
    @{ Key = 'sql';         Title = 'SQL Servers';                         Props = @('name', 'ip', 'port', 'instance'); Prefix = 'SQL' },
    @{ Key = 'fileServers'; Title = 'File Servers (FSLogix Profiles)';     Props = @('name', 'ip');                   Prefix = 'FS' }
)

# ---------------------------------------------------------------------------
# Automatic hostname / IP suggestion engine
# ---------------------------------------------------------------------------
$script:IpCounter = 0

function Reset-IpCounter {
    param([string]$StartIp)
    if (-not $StartIp) { $StartIp = '10.0.0.11' }
    try {
        $parts = $StartIp.Split('.')
        $script:IpCounter = [int]$parts[3]
    } catch {
        $script:IpCounter = 11
    }
}

function Get-NextIp {
    $script:IpCounter++
    return "10.0.0.{0}" -f $script:IpCounter
}

function Get-SuggestedName {
    param([string]$Prefix, [int]$Index)
    return ('{0}-{1:d2}' -f $Prefix, ($Index + 1))
}

function New-DefaultConfig {
    param(
        [int]$Ddc = 2, [int]$Sf = 2, [int]$Dmz = 2, [int]$Lan = 2,
        [switch]$SplitLicense,
        [int]$Pvs = 2, [int]$Wem = 1, [int]$Rec = 1, [int]$Sql = 2, [int]$Fs = 2,
        [string]$StartIp = '10.0.0.11'
    )

    Reset-IpCounter -StartIp $StartIp

    $counts = @{
        ddcs        = $Ddc
        storefront  = $Sf
        nsDmz       = $Dmz
        nsLan       = $Lan
        pvs         = $Pvs
        wem         = $Wem
        recording   = $Rec
        sql         = $Sql
        fileServers = $Fs
    }

    $config = @{
        generated          = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        licenseSameServer  = (-not $SplitLicense)
        licenseName        = Get-SuggestedName -Prefix 'LIC' -Index 0
        licenseIp          = Get-NextIp
        rdsKmsName         = Get-SuggestedName -Prefix 'RDSKMS' -Index 0
        rdsKmsIp           = Get-NextIp
    }

    foreach ($role in $script:RoleDefs) {
        $list = @()
        for ($i = 0; $i -lt $counts[$role.Key]; $i++) {
            $item = @{ __pad = $false }
            foreach ($prop in $role.Props) {
                switch ($prop) {
                    'name'     { $item.name     = Get-SuggestedName -Prefix $role.Prefix -Index $i }
                    'ip'       { $item.ip       = Get-NextIp }
                    'nsip'     { $item.nsip     = Get-NextIp }
                    'snip'     { $item.snip     = Get-NextIp }
                    'vip'      { $item.vip      = Get-NextIp }
                    'port'     { $item.port     = 1433 }
                    'instance' { $item.instance = 'MSSQLSERVER' }
                }
            }
            $list += $item
        }
        $list += @{ __pad = $true }
        $config[$role.Key] = $list
    }

    return $config
}

# ---------------------------------------------------------------------------
# HTML generation
# ---------------------------------------------------------------------------
function ConvertTo-InfrastructureHtml {
    param([hashtable]$Config)

    $json = $Config | ConvertTo-Json -Depth 6
    $json = $json.Replace('<', '\u003c')
    return $script:HtmlTemplate.Replace('__CONFIG_JSON__', $json)
}

function Save-InfrastructureHtml {
    param([hashtable]$Config, [string]$Path)

    $html = ConvertTo-InfrastructureHtml -Config $Config
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $html, $utf8)
    return $Path
}

# ---------------------------------------------------------------------------
# GUI wizard (default mode)
# ---------------------------------------------------------------------------
$script:WizardForm     = $null
$script:PnlStep1       = $null
$script:PnlStep2       = $null
$script:PnlScroll      = $null
$script:PnlBottom      = $null
$script:Spin           = @{}
$script:ChkSame        = $null
$script:TxtBase        = $null
$script:FieldControls  = @{}
$script:Config         = $null

function Read-WizardStep1 {
    return New-DefaultConfig -Ddc $script:Spin['ddcs'].Value -Sf $script:Spin['sf'].Value `
        -Dmz $script:Spin['dmz'].Value -Lan $script:Spin['lan'].Value `
        -Pvs $script:Spin['pvs'].Value -Wem $script:Spin['wem'].Value `
        -Rec $script:Spin['rec'].Value -Sql $script:Spin['sql'].Value `
        -Fs $script:Spin['fs'].Value -SplitLicense:(-not $script:ChkSame.Checked) `
        -StartIp $script:TxtBase.Text
}

function New-WizardStep2 {
    $script:FieldControls = @{}
    $script:PnlScroll.Controls.Clear()
    $x = $script:PnlScroll.Padding.Left
    $y = 10

    $licBox             = New-Object System.Windows.Forms.GroupBox
    $licBox.Text        = 'Licensing (Citrix LAS / MS RDS CAL / MS KMS)'
    $licBox.Location    = New-Object System.Drawing.Point($x, $y)
    $licBox.Width       = 820
    $licBox.Height      = 110
    $script:PnlScroll.Controls.Add($licBox)

    $lblLic             = New-Object System.Windows.Forms.Label
    $lblLic.Text        = 'Citrix License Server'
    $lblLic.AutoSize    = $true
    $lblLic.Location    = New-Object System.Drawing.Point(14, 26)
    $licBox.Controls.Add($lblLic)

    $txtLicName                 = New-Object System.Windows.Forms.TextBox
    $txtLicName.Text            = [string]$script:Config.licenseName
    $txtLicName.Width           = 140
    $txtLicName.Location        = New-Object System.Drawing.Point(14, 46)
    $licBox.Controls.Add($txtLicName)

    $txtLicIp                   = New-Object System.Windows.Forms.TextBox
    $txtLicIp.Text              = [string]$script:Config.licenseIp
    $txtLicIp.Width             = 140
    $txtLicIp.Location          = New-Object System.Drawing.Point(164, 46)
    $licBox.Controls.Add($txtLicIp)

    $script:FieldControls['license|name'] = $txtLicName
    $script:FieldControls['license|ip']   = $txtLicIp

    $lblRds             = New-Object System.Windows.Forms.Label
    $lblRds.Text        = 'RDS CAL / KMS server (if separate)'
    $lblRds.AutoSize    = $true
    $lblRds.Location    = New-Object System.Drawing.Point(330, 26)
    $licBox.Controls.Add($lblRds)

    $script:TxtRdsName          = New-Object System.Windows.Forms.TextBox
    $script:TxtRdsName.Text     = [string]$script:Config.rdsKmsName
    $script:TxtRdsName.Width    = 140
    $script:TxtRdsName.Location = New-Object System.Drawing.Point(330, 46)
    $licBox.Controls.Add($script:TxtRdsName)

    $script:TxtRdsIp            = New-Object System.Windows.Forms.TextBox
    $script:TxtRdsIp.Text       = [string]$script:Config.rdsKmsIp
    $script:TxtRdsIp.Width      = 140
    $script:TxtRdsIp.Location   = New-Object System.Drawing.Point(480, 46)
    $licBox.Controls.Add($script:TxtRdsIp)

    $script:FieldControls['rdsKms|name'] = $script:TxtRdsName
    $script:FieldControls['rdsKms|ip']   = $script:TxtRdsIp

    $script:ChkSame2             = New-Object System.Windows.Forms.CheckBox
    $script:ChkSame2.Text        = 'Same server'
    $script:ChkSame2.Checked     = ($script:Config.licenseSameServer -eq $true)
    $script:ChkSame2.AutoSize    = $true
    $script:ChkSame2.Location    = New-Object System.Drawing.Point(650, 45)
    $licBox.Controls.Add($script:ChkSame2)
    $script:FieldControls['license|same'] = $script:ChkSame2

    $script:TxtRdsName.Enabled = (-not $script:ChkSame2.Checked)
    $script:TxtRdsIp.Enabled   = (-not $script:ChkSame2.Checked)
    $script:ChkSame2.Add_CheckedChanged({
        $enabled = (-not $script:ChkSame2.Checked)
        $script:TxtRdsName.Enabled = $enabled
        $script:TxtRdsIp.Enabled   = $enabled
    })

    $y += $licBox.Height + 12

    foreach ($role in $script:RoleDefs) {
        $count = @($script:Config[$role.Key] | Where-Object { -not $_.__pad }).Count
        if ($count -eq 0) { continue }

        $headers = @('Hostname')
        foreach ($prop in $role.Props) {
            if ($prop -eq 'name') { continue }
            switch ($prop) {
                'ip'       { $headers += 'IP address' }
                'nsip'     { $headers += 'NSIP' }
                'snip'     { $headers += 'SNIP' }
                'vip'      { $headers += 'VIP' }
                'port'     { $headers += 'SQL TCP port' }
                'instance' { $headers += 'SQL instance' }
            }
        }

        $box             = New-Object System.Windows.Forms.GroupBox
        $box.Text        = ('{0}  (x{1})' -f $role.Title, $count)
        $box.Location    = New-Object System.Drawing.Point($x, $y)
        $box.Width       = 820
        $box.Height      = 44 + 30 + ($count * 32) + 6
        $script:PnlScroll.Controls.Add($box)

        $hw = @(150, 150, 130, 130, 130, 120, 140)
        $cx = 14
        $hi = 0
        foreach ($h in $headers) {
            $lblH             = New-Object System.Windows.Forms.Label
            $lblH.Text        = $h
            $lblH.AutoSize    = $true
            $lblH.Location    = New-Object System.Drawing.Point($cx, 20)
            $box.Controls.Add($lblH)
            $cx += $hw[$hi]
            $hi++
        }

        for ($i = 0; $i -lt $count; $i++) {
            $item = $script:Config[$role.Key][$i]
            $cx = 14
            $hi = 0
            foreach ($prop in $role.Props) {
                $txt           = New-Object System.Windows.Forms.TextBox
                $txt.Text      = [string]$item[$prop]
                $txt.Width     = $hw[$hi] - 14
                $txt.Location  = New-Object System.Drawing.Point($cx, (44 + $i * 32))
                $box.Controls.Add($txt)
                $script:FieldControls['{0}|{1}|{2}' -f $role.Key, $i, $prop] = $txt
                $cx += $hw[$hi]
                $hi++
            }
        }

        $y += $box.Height + 12
    }

    $script:PnlScroll.VerticalScroll.Value = 0
}

function Show-Wizard {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $script:Config = $null

    $form                    = New-Object System.Windows.Forms.Form
    $form.Text               = 'Citrix CVAD Infrastructure Schema Generator'
    $form.Size               = New-Object System.Drawing.Size(920, 720)
    $form.MinimumSize        = New-Object System.Drawing.Size(880, 620)
    $form.StartPosition      = 'CenterScreen'
    $form.Font               = New-Object System.Drawing.Font('Segoe UI', 9)
    $form.BackColor          = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $script:WizardForm       = $form

    # ------------------------------ STEP 1 ------------------------------
    $script:PnlStep1             = New-Object System.Windows.Forms.Panel
    $script:PnlStep1.Dock        = 'Fill'
    $script:PnlStep1.AutoScroll  = $true
    $form.Controls.Add($script:PnlStep1)
    $script:PnlStep1.BringToFront()

    $lblHead1               = New-Object System.Windows.Forms.Label
    $lblHead1.Text          = 'Step 1 - Select the building blocks of the Citrix infrastructure'
    $lblHead1.Font          = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblHead1.ForeColor     = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $lblHead1.Location      = New-Object System.Drawing.Point(20, 15)
    $lblHead1.AutoSize      = $true
    $script:PnlStep1.Controls.Add($lblHead1)

    $lblSub1               = New-Object System.Windows.Forms.Label
    $lblSub1.Text          = 'Enter the number of servers / appliances for each building block. Hostnames and IP addresses are suggested automatically and can be refined in step 2.'
    $lblSub1.ForeColor     = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblSub1.Location      = New-Object System.Drawing.Point(22, 48)
    $lblSub1.MaximumSize   = New-Object System.Drawing.Size(830, 0)
    $lblSub1.AutoSize      = $true
    $script:PnlStep1.Controls.Add($lblSub1)

    $tbl1                       = New-Object System.Windows.Forms.TableLayoutPanel
    $tbl1.ColumnCount           = 2
    $tbl1.Location              = New-Object System.Drawing.Point(22, 90)
    $tbl1.AutoSize              = $true
    $null = $tbl1.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 420)))
    $null = $tbl1.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 130)))
    $script:PnlStep1.Controls.Add($tbl1)

    $spinDefs = @(
        @{ Key = 'ddcs';  Label = 'Number of Delivery Controllers (DDC)';               Value = 2 },
        @{ Key = 'sf';    Label = 'Number of StoreFront servers';                       Value = 2 },
        @{ Key = 'dmz';   Label = 'Number of NetScaler DMZ appliances (Gateway)';       Value = 2 },
        @{ Key = 'lan';   Label = 'Number of NetScaler LAN appliances (Load Balancer)'; Value = 2 },
        @{ Key = 'pvs';   Label = 'Number of PVS servers';                              Value = 2 },
        @{ Key = 'wem';   Label = 'Number of WEM servers';                              Value = 1 },
        @{ Key = 'rec';   Label = 'Number of Session Recording servers';                Value = 1 },
        @{ Key = 'sql';   Label = 'Number of SQL servers';                              Value = 2 },
        @{ Key = 'fs';    Label = 'Number of file servers (FSLogix profiles)';          Value = 2 }
    )

    $script:Spin = @{}
    $row = 0
    foreach ($def in $spinDefs) {
        $lbl            = New-Object System.Windows.Forms.Label
        $lbl.Text       = $def.Label
        $lbl.AutoSize   = $true
        $lbl.Anchor     = 'Left'
        $lbl.Margin     = New-Object System.Windows.Forms.Padding(0, 8, 8, 8)
        $null = $tbl1.Controls.Add($lbl, 0, $row)

        $num                  = New-Object System.Windows.Forms.NumericUpDown
        $num.Minimum          = 0
        $num.Maximum          = 99
        $num.Value            = $def.Value
        $num.Width            = 70
        $num.Anchor           = 'Left'
        $num.Margin           = New-Object System.Windows.Forms.Padding(0, 8, 0, 8)
        $null = $tbl1.Controls.Add($num, 1, $row)
        $script:Spin[$def.Key] = $num
        $row++
    }

    $script:ChkSame             = New-Object System.Windows.Forms.CheckBox
    $script:ChkSame.Text        = 'Citrix License Server, RDS CAL and KMS hosted on the same server'
    $script:ChkSame.Checked     = $true
    $script:ChkSame.AutoSize    = $true
    $script:ChkSame.Location    = New-Object System.Drawing.Point(22, ($tbl1.Bottom + 18))
    $script:PnlStep1.Controls.Add($script:ChkSame)

    $lblBase             = New-Object System.Windows.Forms.Label
    $lblBase.Text        = 'First IP address for automatic suggestions:'
    $lblBase.AutoSize    = $true
    $lblBase.Location    = New-Object System.Drawing.Point(22, ($script:ChkSame.Bottom + 14))
    $script:PnlStep1.Controls.Add($lblBase)

    $script:TxtBase             = New-Object System.Windows.Forms.TextBox
    $script:TxtBase.Text        = $BaseIp
    $script:TxtBase.Width       = 120
    $script:TxtBase.Location    = New-Object System.Drawing.Point(280, ($lblBase.Top - 3))
    $script:PnlStep1.Controls.Add($script:TxtBase)

    $btnNext             = New-Object System.Windows.Forms.Button
    $btnNext.Text        = 'Next  >'
    $btnNext.Size        = New-Object System.Drawing.Size(120, 32)
    $btnNext.BackColor   = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $btnNext.ForeColor   = [System.Drawing.Color]::White
    $btnNext.FlatStyle   = 'Flat'
    $btnNext.Location    = New-Object System.Drawing.Point(22, ($lblBase.Bottom + 20))
    $script:PnlStep1.Controls.Add($btnNext)

    # ------------------------------ STEP 2 ------------------------------
    $script:PnlStep2            = New-Object System.Windows.Forms.Panel
    $script:PnlStep2.Dock       = 'Fill'
    $script:PnlStep2.Visible    = $false
    $form.Controls.Add($script:PnlStep2)

    $lblHead2               = New-Object System.Windows.Forms.Label
    $lblHead2.Text          = 'Step 2 - Review hostnames and addressing'
    $lblHead2.Font          = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblHead2.Location      = New-Object System.Drawing.Point(20, 15)
    $lblHead2.AutoSize      = $true
    $script:PnlStep2.Controls.Add($lblHead2)

    $lblSub2               = New-Object System.Windows.Forms.Label
    $lblSub2.Text          = 'NetScaler appliances require NSIP / SNIP / VIP. SQL servers require the TCP port (default 1433) and the instance name.'
    $lblSub2.ForeColor     = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblSub2.Location      = New-Object System.Drawing.Point(22, 48)
    $lblSub2.AutoSize      = $true
    $script:PnlStep2.Controls.Add($lblSub2)

    $btnReset             = New-Object System.Windows.Forms.Button
    $btnReset.Text        = 'Reset to defaults'
    $btnReset.AutoSize    = $true
    $btnReset.FlatStyle   = 'Flat'
    $btnReset.Location    = New-Object System.Drawing.Point(22, ($lblSub2.Bottom + 8))
    $script:PnlStep2.Controls.Add($btnReset)

    $script:PnlScroll             = New-Object System.Windows.Forms.Panel
    $script:PnlScroll.Dock        = 'Fill'
    $script:PnlScroll.AutoScroll  = $true
    $script:PnlScroll.Padding     = New-Object System.Windows.Forms.Padding(22, 80, 22, 60)
    $script:PnlStep2.Controls.Add($script:PnlScroll)
    $script:PnlScroll.BringToFront()

    $script:PnlBottom              = New-Object System.Windows.Forms.Panel
    $script:PnlBottom.Dock         = 'Bottom'
    $script:PnlBottom.Height       = 52
    $script:PnlStep2.Controls.Add($script:PnlBottom)
    $script:PnlBottom.BringToFront()

    $btnBack             = New-Object System.Windows.Forms.Button
    $btnBack.Text        = '<  Back'
    $btnBack.Size        = New-Object System.Drawing.Size(100, 32)
    $btnBack.FlatStyle   = 'Flat'
    $btnBack.Location    = New-Object System.Drawing.Point(22, 10)
    $script:PnlBottom.Controls.Add($btnBack)

    $btnGenerate             = New-Object System.Windows.Forms.Button
    $btnGenerate.Text        = 'Generate schema (HTML)'
    $btnGenerate.Size        = New-Object System.Drawing.Size(200, 32)
    $btnGenerate.BackColor   = [System.Drawing.Color]::FromArgb(5, 150, 105)
    $btnGenerate.ForeColor   = [System.Drawing.Color]::White
    $btnGenerate.FlatStyle   = 'Flat'
    $btnGenerate.Anchor      = 'Right'
    $script:PnlBottom.Controls.Add($btnGenerate)
    $script:PnlBottom.Add_Resize({
        $script:PnlBottom.Controls | Where-Object { $_.Text -eq 'Generate schema (HTML)' } | ForEach-Object {
            $_.Location = New-Object System.Drawing.Point(($script:PnlBottom.Width - 222), 10)
        }
    })

    # ------------------------------ EVENTS ------------------------------
    $btnNext.Add_Click({
        if ($script:Spin['ddcs'].Value -lt 1) {
            [System.Windows.Forms.MessageBox]::Show($script:WizardForm, 'At least one Delivery Controller is required.', 'Validation', 'OK', 'Warning') | Out-Null
            return
        }
        if ($script:Spin['sql'].Value -lt 1) {
            [System.Windows.Forms.MessageBox]::Show($script:WizardForm, 'At least one SQL server is required.', 'Validation', 'OK', 'Warning') | Out-Null
            return
        }
        $script:Config = Read-WizardStep1
        New-WizardStep2
        $script:PnlStep1.Visible = $false
        $script:PnlStep2.Visible = $true
    })

    $btnBack.Add_Click({
        $script:PnlStep2.Visible = $false
        $script:PnlStep1.Visible = $true
    })

    $btnReset.Add_Click({
        $script:Config = Read-WizardStep1
        New-WizardStep2
    })

    $btnGenerate.Add_Click({
        try {
            $script:Config.licenseSameServer = $script:FieldControls['license|same'].Checked
            $script:Config.licenseName       = $script:FieldControls['license|name'].Text.Trim()
            $script:Config.licenseIp         = $script:FieldControls['license|ip'].Text.Trim()
            $script:Config.rdsKmsName        = $script:FieldControls['rdsKms|name'].Text.Trim()
            $script:Config.rdsKmsIp          = $script:FieldControls['rdsKms|ip'].Text.Trim()

            foreach ($role in $script:RoleDefs) {
                $count = @($script:Config[$role.Key] | Where-Object { -not $_.__pad }).Count
                $list = @()
                for ($i = 0; $i -lt $count; $i++) {
                    $item = @{ __pad = $false }
                    foreach ($prop in $role.Props) {
                        $value = $script:FieldControls['{0}|{1}|{2}' -f $role.Key, $i, $prop].Text.Trim()
                        if ($prop -eq 'port') {
                            $port = 0
                            if (-not [int]::TryParse($value, [ref]$port) -or $port -lt 1 -or $port -gt 65535) { $port = 1433 }
                            $item.port = $port
                        } else {
                            $item[$prop] = $value
                        }
                    }
                    $list += $item
                }
                $list += @{ __pad = $true }
                $script:Config[$role.Key] = $list
            }

            $sfd                  = New-Object System.Windows.Forms.SaveFileDialog
            $sfd.Filter           = 'HTML files (*.html)|*.html|All files (*.*)|*.*'
            $sfd.FileName         = 'citrix_cvad_infrastructure_schema.html'
            $sfd.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
            $sfd.Title            = 'Save the Citrix infrastructure schema'

            if ($sfd.ShowDialog($script:WizardForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }

            Save-InfrastructureHtml -Config $script:Config -Path $sfd.FileName | Out-Null

            $answer = [System.Windows.Forms.MessageBox]::Show(
                $script:WizardForm,
                "Schema saved to:`n$($sfd.FileName)`n`nOpen it in the default browser now?",
                'Schema generated', 'YesNo', 'Information')
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
                Start-Process $sfd.FileName
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show($script:WizardForm, "Generation failed:`n$($_.Exception.Message)", 'Error', 'OK', 'Error') | Out-Null
        }
    })

    [void]$form.ShowDialog()
    $form.Dispose()
}

# ---------------------------------------------------------------------------
# Interactive HTML template (single-quoted here-string; __CONFIG_JSON__ token
# is replaced with the collected configuration serialized as JSON)
# ---------------------------------------------------------------------------
$script:HtmlTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Citrix CVAD Infrastructure Schema (Generated)</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap" rel="stylesheet">
    <style>
        body { font-family: 'Inter', sans-serif; background-color: #f8fafc; }
        .mono { font-family: 'JetBrains Mono', monospace; }
        .visio-canvas {
            background-color: #ffffff;
            background-image:
                linear-gradient(to right, #f1f5f9 1px, transparent 1px),
                linear-gradient(to bottom, #f1f5f9 1px, transparent 1px),
                linear-gradient(to right, #e2e8f0 1px, transparent 1px),
                linear-gradient(to bottom, #e2e8f0 1px, transparent 1px);
            background-size: 20px 20px, 20px 20px, 100px 100px, 100px 100px;
        }
        .conn-line { transition: opacity .25s ease, stroke-width .25s ease; }
        .conn-badge { transition: opacity .25s ease, transform .2s ease; cursor: pointer; }
        .conn-badge:hover { transform: scale(1.04); }
        .dimmed { opacity: 0.14 !important; }
        .highlighted { opacity: 1 !important; }
        .fbtn {
            padding: 4px 10px; border-radius: 6px; font-size: 12px; font-weight: 500;
            background: rgba(15,23,42,.7); color: #cbd5e1; border: 1px solid #334155;
            transition: all .15s ease; cursor: pointer;
        }
        .fbtn:hover { background: #334155; color: #fff; }
        .fbtn.active { background: #2563eb; color: #fff; border-color: #2563eb; box-shadow: 0 1px 3px rgba(0,0,0,.25); }
        #matrix-body tr { cursor: pointer; transition: background .15s ease; }
        #matrix-body tr:hover { background: #f1f5f9; }
        .pill { display: inline-block; padding: 2px 8px; border-radius: 9999px; font-size: 11px; font-weight: 600; }
    </style>
</head>
<body class="text-slate-800 antialiased min-h-screen flex flex-col">

    <header class="bg-slate-900 text-white border-b border-slate-800 px-4 sm:px-6 py-4 shadow-sm">
        <div class="max-w-[1500px] mx-auto flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
            <div>
                <h1 class="text-lg sm:text-xl font-bold tracking-tight">Citrix CVAD Infrastructure &amp; Database Port Architecture</h1>
                <p class="text-xs sm:text-sm text-slate-400 mt-1" id="hdr-sub"></p>
            </div>
            <div class="flex flex-wrap items-center gap-1.5" id="summary-chips"></div>
        </div>
    </header>

    <div class="bg-slate-800 text-slate-300 border-b border-slate-700 px-4 sm:px-6 py-2.5">
        <div class="max-w-[1500px] mx-auto flex flex-wrap items-center gap-2" id="filter-controls">
            <span class="text-xs font-medium text-slate-400 mr-1">Filter Flows:</span>
        </div>
    </div>

    <main class="flex-1 max-w-[1500px] w-full mx-auto px-4 sm:px-6 py-6 space-y-6">

        <div class="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
            <div class="bg-slate-50 border-b border-slate-200 px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                <div class="flex flex-wrap items-center gap-4" id="legend-bar">
                    <span class="font-semibold text-slate-700">Legend:</span>
                </div>
                <div class="text-slate-500 italic">Click any connection badge or table row to isolate traffic</div>
            </div>
            <div class="visio-canvas w-full overflow-x-auto">
                <svg id="architecture-svg" class="w-full h-auto select-none" xmlns="http://www.w3.org/2000/svg"></svg>
            </div>
        </div>

        <div class="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
            <div class="px-5 py-4 border-b border-slate-200">
                <h2 class="text-base font-bold text-slate-800">Citrix CVAD Complete Firewall &amp; Database Port Matrix</h2>
                <p class="text-xs text-slate-500">Generated from the wizard entries &mdash; click a row to highlight the matching flow in the diagram.</p>
            </div>
            <div class="overflow-x-auto">
                <table class="w-full text-left border-collapse text-xs sm:text-sm">
                    <thead>
                        <tr class="bg-slate-50 border-b border-slate-200 text-slate-600 uppercase text-[11px] tracking-wider">
                            <th class="py-3 px-4 font-semibold">Flow Group</th>
                            <th class="py-3 px-4 font-semibold">Source</th>
                            <th class="py-3 px-4 font-semibold">Destination</th>
                            <th class="py-3 px-4 font-semibold">Protocol / Ports</th>
                            <th class="py-3 px-4 font-semibold">Purpose</th>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-slate-100" id="matrix-body"></tbody>
                </table>
            </div>
        </div>
    </main>

    <footer class="bg-slate-900 text-slate-400 text-xs px-6 py-3 text-center">
        Generated by New-CitrixInfrastructureSchema.ps1
    </footer>

<script>
const RAW = __CONFIG_JSON__;

const arr = a => (Array.isArray(a) ? a : (a ? [a] : [])).filter(x => x && !x.__pad);
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const C = {
    licSame: !!RAW.licenseSameServer,
    lic:  { name: RAW.licenseName || 'LIC-01',    ip: RAW.licenseIp || '' },
    rds:  { name: RAW.rdsKmsName  || 'RDSKMS-01', ip: RAW.rdsKmsIp  || '' },
    ddcs: arr(RAW.ddcs),
    sf:   arr(RAW.storefront),
    dmz:  arr(RAW.nsDmz),
    lan:  arr(RAW.nsLan),
    pvs:  arr(RAW.pvs),
    wem:  arr(RAW.wem),
    rec:  arr(RAW.recording),
    sql:  arr(RAW.sql),
    fs:   arr(RAW.fileServers)
};

const CATS = {
    access:  { color: '#2563eb', label: 'Access & NetScaler LB' },
    xml:     { color: '#1d4ed8', label: 'StoreFront / XML / STA' },
    broker:  { color: '#0ea5e9', label: 'DDC / VDA Broker' },
    pvs:     { color: '#d97706', label: 'PVS PXE / vDisk' },
    wemrec:  { color: '#0891b2', label: 'WEM & Recording' },
    lic:     { color: '#e11d48', label: 'Licensing (LAS / RDS / KMS)' },
    sql:     { color: '#7c3aed', label: 'SQL Database Traffic' },
    profile: { color: '#16a34a', label: 'FSLogix Profile (SMB)' }
};

const PAL = {
    client: { stroke: '#2563eb', head: '#2563eb', accent: '#1d4ed8' },
    ns:     { stroke: '#7c3aed', head: '#6d28d9', accent: '#5b21b6' },
    sf:     { stroke: '#059669', head: '#059669', accent: '#065f46' },
    ddc:    { stroke: '#2563eb', head: '#1e40af', accent: '#1d4ed8' },
    pvs:    { stroke: '#d97706', head: '#b45309', accent: '#92400e' },
    wem:    { stroke: '#0891b2', head: '#0e7490', accent: '#155e75' },
    rec:    { stroke: '#0284c7', head: '#0284c7', accent: '#0369a1' },
    lic:    { stroke: '#e11d48', head: '#be123c', accent: '#9f1239' },
    vda:    { stroke: '#0d9488', head: '#0f766e', accent: '#115e59' },
    sql:    { stroke: '#7c3aed', head: '#5b21b6', accent: '#6d28d9' },
    fs:     { stroke: '#16a34a', head: '#15803d', accent: '#166534' }
};

const zones = [];
function zone(key, title, c) { const z = { key: key, title: title, c: c, nodes: [] }; zones.push(z); return z; }
const zAccess = zone('access', 'ACCESS & NETSCALER TIER',        { bg: '#eff6ff', border: '#93c5fd', text: '#1d4ed8' });
const zCtl    = zone('ctl',    'CVAD CONTROL PLANE',             { bg: '#f0fdf4', border: '#86efac', text: '#15803d' });
const zProv   = zone('prov',   'PROVISIONING, UEM & LICENSING',  { bg: '#fffbeb', border: '#fcd34d', text: '#92400e' });
const zWork   = zone('work',   'XENAPP VDAs & FSLOGIX PROFILES', { bg: '#ecfeff', border: '#67e8f9', text: '#0e7490' });
const zSql    = zone('sql',    'SQL DATA TIER',                  { bg: '#faf5ff', border: '#c4b5fd', text: '#6d28d9' });

const nodes = {};
function node(id, z, pal, title, sub, rows) {
    const n = { id: id, pal: pal, title: title, sub: sub, rows: rows, zone: z };
    z.nodes.push(n);
    nodes[id] = n;
    return n;
}

node('client', zAccess, 'client', 'Citrix Workspace Clients', 'Internal & External Workspace App', [
    { t: '\u2022 Connects to StoreFront / Gateway VIP' },
    { t: '\u2022 Launches ICA/HDX to XenApp VDAs' },
    { kind: 'box', lines: [
        { t: 'SF VIP: TCP 443 (HTTPS)', c: '#1e40af' },
        { t: 'ICA/EDT: TCP/UDP 1494, 2598', c: '#0e7490' }
    ] }
]);

C.dmz.forEach((a, i) => node('dmz-' + i, zAccess, 'ns', 'NetScaler DMZ ' + a.name, 'Gateway / ICA Proxy (DMZ)', [
    { kind: 'kv', k: 'NSIP', v: a.nsip },
    { kind: 'kv', k: 'SNIP', v: a.snip },
    { kind: 'kv', k: 'VIP',  v: a.vip },
    { kind: 'box', lines: [
        { t: 'Gateway / ICA Proxy: TCP 443', c: '#5b21b6' },
        { t: 'HA Heartbeat: UDP 3003', c: '#5b21b6' }
    ] }
]));

C.lan.forEach((a, i) => node('lan-' + i, zAccess, 'ns', 'NetScaler LAN ' + a.name, 'Load Balancer (LAN)', [
    { kind: 'kv', k: 'NSIP', v: a.nsip },
    { kind: 'kv', k: 'SNIP', v: a.snip },
    { kind: 'kv', k: 'VIP',  v: a.vip },
    { kind: 'box', lines: [
        { t: 'StoreFront LB VIP: TCP 443 / 80', c: '#5b21b6' },
        { t: 'SNIP \u2192 backends (TCP 443)', c: '#5b21b6' }
    ] }
]));

C.sf.forEach((s, i) => node('sf-' + i, zCtl, 'sf', 'StoreFront ' + s.name, 'Store / Authentication / Aggregation', [
    { kind: 'kv', k: 'IP', v: s.ip },
    { t: '\u2022 Queries all DDCs (XML + STA)' },
    { kind: 'box', lines: [
        { t: 'SF sync: TCP 808 / 445', c: '#047857' },
        { t: 'XML/STA \u2192 DDC: TCP 443 / 80', c: '#1d4ed8' }
    ] }
]));

C.ddcs.forEach((d, i) => node('ddc-' + i, zCtl, 'ddc', 'Delivery Controller ' + d.name, 'Broker / XML / STA', [
    { kind: 'kv', k: 'IP', v: d.ip },
    { kind: 'box', lines: [
        { t: 'Broker (CBP): TCP 80 / 443', c: '#1d4ed8' },
        { t: 'XML & STA: TCP 80 / 443', c: '#1d4ed8' }
    ] }
]));

C.pvs.forEach((p, i) => node('pvs-' + i, zProv, 'pvs', 'PVS Server ' + p.name, 'Provisioning Services', [
    { kind: 'kv', k: 'IP', v: p.ip },
    { kind: 'box', lines: [
        { t: 'PXE/TFTP: UDP 67/68, 69, 4011', c: '#92400e' },
        { t: 'vDisk stream: UDP 6890-6909', c: '#92400e' },
        { t: 'SOAP: TCP 54321-54323', c: '#92400e' }
    ] }
]));

C.wem.forEach((w, i) => node('wem-' + i, zProv, 'wem', 'WEM Server ' + w.name, 'Norskale Infrastructure Service', [
    { kind: 'kv', k: 'IP', v: w.ip },
    { kind: 'box', lines: [
        { t: 'Agent broker: TCP 8286', c: '#155e75' },
        { t: 'Cache sync: TCP 8288 / console 8284', c: '#155e75' }
    ] }
]));

C.rec.forEach((r, i) => node('rec-' + i, zProv, 'rec', 'Session Recording ' + r.name, 'IIS Broker + Storage Manager', [
    { kind: 'kv', k: 'IP', v: r.ip },
    { kind: 'box', lines: [
        { t: 'VDA stream: TCP 443 / 80 / 1801', c: '#0369a1' },
        { t: 'ICL storage: SMB TCP 445', c: '#0369a1' }
    ] }
]));

const licLines = [
    { kind: 'kv', k: 'IP', v: C.lic.ip },
    { kind: 'box', lines: [
        { t: 'Citrix LAS: TCP 27000 / 7279', c: '#be123c' },
        { t: 'LAS Cloud sync: TCP 443 out', c: '#be123c' }
    ] }
];
if (C.licSame) {
    licLines[1].lines.push({ t: 'RDS CAL: RPC 135 + 49152+', c: '#be123c' });
    licLines[1].lines.push({ t: 'KMS: TCP 1688', c: '#be123c' });
}
node('lic', zProv, 'lic', 'Citrix License Server ' + C.lic.name, C.licSame ? '+ MS RDS CAL + MS KMS (co-hosted)' : 'Citrix LAS only', licLines);

if (!C.licSame) {
    node('rdskms', zProv, 'lic', 'MS RDS CAL & KMS ' + C.rds.name, 'Microsoft Licensing (separate server)', [
        { kind: 'kv', k: 'IP', v: C.rds.ip },
        { kind: 'box', lines: [
            { t: 'RDS CAL: RPC 135 + 49152+', c: '#be123c' },
            { t: 'KMS: TCP 1688', c: '#be123c' }
        ] }
    ]);
}

const vdaLines = [
    { t: '\u2022 Registered with CVAD Delivery Controllers' },
    { kind: 'box', lines: [
        { t: 'ICA/HDX: TCP/UDP 1494, 2598', c: '#1d4ed8' },
        { t: 'FSLogix agent \u2192 SMB TCP 445', c: '#166534' }
    ] }
];
if (C.pvs.length) vdaLines[1].lines.push({ t: 'PVS target: UDP 6890-6909', c: '#92400e' });
if (C.wem.length) vdaLines[1].lines.push({ t: 'WEM agent: TCP 8286 / 8288', c: '#155e75' });
if (C.rec.length) vdaLines[1].lines.push({ t: 'Recording: TCP 443 / 80 / 1801', c: '#0369a1' });
node('vda', zWork, 'vda', 'XenApp VDA Workers', 'Multi-Session Windows (Pooled / Shared)', vdaLines);

C.fs.forEach((f, i) => node('fs-' + i, zWork, 'fs', 'File Server ' + f.name, 'FSLogix Profile Containers', [
    { kind: 'kv', k: 'IP', v: f.ip },
    { kind: 'box', lines: [
        { t: 'FSLogix VHD(X): SMB TCP 445', c: '#166534' },
        { t: 'Profile / ODFC container share', c: '#166534' }
    ] }
]));

C.sql.forEach((q, i) => node('sql-' + i, zSql, 'sql', 'SQL Server ' + q.name, 'Instance: ' + (q.instance || 'MSSQLSERVER'), [
    { kind: 'kv', k: 'IP', v: q.ip },
    { kind: 'box', lines: [
        { t: 'TDS endpoint: TCP ' + (q.port || 1433), c: '#6d28d9' },
        { t: 'CVAD / PVS / WEM / REC databases', c: '#6d28d9' }
    ] }
]));

// ------------------------- Connections -------------------------
const conns = [];
function conn(id, cat, from, to, title, lines, desc, opts) {
    const cn = { id: id, cat: cat, from: from, to: to, title: title, lines: lines, desc: desc,
                 fromSide: 'r', toSide: 'l', srcLabel: nodes[from] ? nodes[from].title : from,
                 dstLabel: nodes[to] ? nodes[to].title : to };
    if (opts) { for (const k in opts) { cn[k] = opts[k]; } }
    conns.push(cn);
}

const nsToSf = C.lan.length ? 'lan-0' : (C.dmz.length ? 'dmz-0' : null);

if (C.dmz.length) conn('conn-client-dmz', 'access', 'client', 'dmz-0', 'External access',
    [{ t: 'TCP 443 (HTTPS)' }],
    'External Workspace App connects to the DMZ NetScaler Gateway VIP (ICA proxy).',
    { srcLabel: 'Citrix Workspace Clients', dstLabel: 'NetScaler DMZ (x' + C.dmz.length + ')' });

if (C.lan.length) conn('conn-client-lan', 'access', 'client', 'lan-0', 'Internal access',
    [{ t: 'TCP 443 (HTTPS)' }],
    'Internal Workspace App connects to the LAN NetScaler Load Balancer VIP.',
    { srcLabel: 'Citrix Workspace Clients', dstLabel: 'NetScaler LAN (x' + C.lan.length + ')' });

if (C.dmz.length && C.lan.length) conn('conn-dmz-lan', 'access', 'dmz-0', 'lan-0', 'Gateway proxy',
    [{ t: 'TCP 443' }],
    'DMZ Gateway proxies authenticated user traffic to the LAN NetScaler.',
    { fromSide: 'r', toSide: 'r', dstLabel: 'NetScaler LAN (x' + C.lan.length + ')' });

if (nsToSf && C.sf.length) conn('conn-ns-sf', 'access', nsToSf, 'sf-0', 'StoreFront LB',
    [{ t: 'TCP 443 / 80' }],
    'NetScaler load-balances StoreFront traffic (COOKIEINSERT / SOURCEIP persistence).',
    { srcLabel: 'NetScaler VIP', dstLabel: 'StoreFront (x' + C.sf.length + ')' });
else if (!nsToSf && C.sf.length) conn('conn-client-sf', 'access', 'client', 'sf-0', 'StoreFront direct',
    [{ t: 'TCP 443 / 80' }],
    'Workspace App connects directly to StoreFront (no NetScaler defined).',
    { srcLabel: 'Citrix Workspace Clients', dstLabel: 'StoreFront (x' + C.sf.length + ')' });

C.ddcs.forEach((d, i) => {
    const src = C.sf.length ? 'sf-0' : (nsToSf ? nsToSf : 'client');
    const srcLabel = C.sf.length ? 'StoreFront (x' + C.sf.length + ')' : (nsToSf ? 'NetScaler' : 'Citrix Workspace Clients');
    conn('conn-xml-ddc-' + i, 'xml', src, 'ddc-' + i, 'XML / STA',
        [{ t: 'TCP 443 / 80 (XML + STA)' }],
        'Store enumeration and Secure Ticket Authority requests to ' + d.name + '.',
        { srcLabel: srcLabel, dstLabel: d.name });
});

conn('conn-ddc-vda', 'broker', 'ddc-0', 'vda', 'Broker CBP',
    [{ t: 'TCP 80 / 443 (CBP)' }],
    'Citrix Broker Protocol: VDA registration and brokered session launch (bidirectional).',
    { bidir: true, srcLabel: 'Delivery Controllers (x' + C.ddcs.length + ')', dstLabel: 'XenApp VDA Workers' });

if (C.pvs.length) conn('conn-pvs-vda', 'pvs', 'pvs-0', 'vda', 'PXE / vDisk',
    [{ t: 'UDP 67/68, 69, 4011' }, { t: 'UDP 6890-6909 (vDisk)' }],
    'PXE/TFTP bootstrap and active HA vDisk streaming from PVS to target devices.',
    { bidir: true, srcLabel: 'PVS Servers (x' + C.pvs.length + ')', dstLabel: 'XenApp VDA Target Devices' });

if (C.wem.length) conn('conn-vda-wem', 'wemrec', 'vda', 'wem-0', 'WEM agent',
    [{ t: 'TCP 8286 / 8288' }],
    'WEM agent connects to the infrastructure broker for policies and cache sync.',
    { fromSide: 'l', toSide: 'r', srcLabel: 'XenApp VDA WEM Agent', dstLabel: 'WEM Server (x' + C.wem.length + ')' });

if (C.rec.length) conn('conn-vda-rec', 'wemrec', 'vda', 'rec-0', 'Recording',
    [{ t: 'TCP 443 / 80 / 1801' }],
    'Session Recording agent streams ICA graphics and events to the recording server.',
    { fromSide: 'l', toSide: 'r', srcLabel: 'XenApp VDA Recording Agent', dstLabel: 'Session Recording (x' + C.rec.length + ')' });

conn('conn-ddc-lic', 'lic', 'ddc-0', 'lic', 'Citrix LAS',
    [{ t: 'TCP 27000 / 7279' }],
    'Delivery Controllers check out Citrix CVAD licenses from the License Server.',
    { srcLabel: 'Delivery Controllers (x' + C.ddcs.length + ')' });

if (C.pvs.length) conn('conn-pvs-lic', 'lic', 'pvs-0', 'lic', 'PVS license',
    [{ t: 'TCP 27000 / 7279' }],
    'PVS servers check out Citrix Provisioning licenses.',
    { fromSide: 'r', toSide: 'r' });

if (C.wem.length) conn('conn-wem-lic', 'lic', 'wem-0', 'lic', 'WEM license',
    [{ t: 'TCP 27000 / 7279' }],
    'WEM infrastructure server checks out Citrix WEM licenses.',
    { fromSide: 'r', toSide: 'r' });

const kmsTarget = C.licSame ? 'lic' : 'rdskms';
conn('conn-vda-rds', 'lic', 'vda', kmsTarget, 'RDS CAL & KMS',
    [{ t: 'RPC 135 + 49152+' }, { t: 'TCP 1688 (KMS)' }],
    'VDAs request Microsoft RDS Per-Device CALs and Windows/Office KMS activation.',
    { fromSide: 'l', toSide: 'r', srcLabel: 'XenApp VDA Workers',
      dstLabel: C.licSame ? 'License Server (co-hosted)' : C.rds.name });

C.sql.forEach((q, i) => {
    conn('conn-ddc-sql-' + i, 'sql', 'ddc-0', 'sql-' + i, 'CVAD DBs',
        [{ t: 'TCP ' + (q.port || 1433) + ' (TDS)' }, { t: 'Instance: ' + (q.instance || 'MSSQLSERVER') }],
        'Site, Monitoring and Logging databases for the CVAD Delivery Controllers.',
        { srcLabel: 'Delivery Controllers (x' + C.ddcs.length + ')', dstLabel: q.name });
});

if (C.pvs.length) conn('conn-pvs-sql', 'sql', 'pvs-0', 'sql-0', 'PVS DB',
    [{ t: 'TCP ' + (C.sql[0].port || 1433) + ' (TDS)' }],
    'PVS farm configuration database (targets, vDisk inventory).',
    { fromSide: 'r', toSide: 'r', srcLabel: 'PVS Servers (x' + C.pvs.length + ')', dstLabel: C.sql[0].name + ' (CitrixPVS_DB)' });

if (C.wem.length) conn('conn-wem-sql', 'sql', 'wem-0', 'sql-0', 'WEM DB',
    [{ t: 'TCP ' + (C.sql[0].port || 1433) + ' (TDS)' }],
    'WEM configuration sets, actions and CPU/RAM optimization rules.',
    { fromSide: 'r', toSide: 'r', srcLabel: 'WEM Server (x' + C.wem.length + ')', dstLabel: C.sql[0].name + ' (CitrixWEM_DB)' });

if (C.rec.length) conn('conn-rec-sql', 'sql', 'rec-0', 'sql-0', 'Recording DBs',
    [{ t: 'TCP ' + (C.sql[0].port || 1433) + ' (TDS)' }],
    'Session Recording metadata and logging databases.',
    { fromSide: 'r', toSide: 'r', srcLabel: 'Session Recording (x' + C.rec.length + ')', dstLabel: C.sql[0].name + ' (Recording DBs)' });

C.fs.forEach((f, i) => conn('conn-vda-fs-' + i, 'profile', 'vda', 'fs-' + i, 'FSLogix SMB',
    [{ t: 'SMB TCP 445' }],
    'FSLogix mounts and diffs user profile containers (VHD/X) on ' + f.name + '.',
    { fromSide: 'b', toSide: 't', srcLabel: 'XenApp VDA Workers (FSLogix)', dstLabel: f.name }));

// ------------------------- Layout & render -------------------------
function measure(n) {
    const headH = n.sub ? 42 : 34;
    let y = headH + 6;
    n.rows.forEach(r => {
        if (r.kind === 'box') { const bh = r.lines.length * 13 + 10; r._bh = bh; y += bh + 6; }
        else { y += 15; }
    });
    n.h = y + 4;
}

let svgW = 0, svgH = 0;
function layout() {
    let x = 24, maxBottom = 0;
    zones.forEach(z => {
        if (!z.nodes.length) { z.skip = true; return; }
        z.x = x; z.w = 262;
        let y = 64;
        z.nodes.forEach(n => { n.w = 238; n.x = z.x + 12; n.y = y; measure(n); y += n.h + 14; });
        z.bottom = y - 14;
        maxBottom = Math.max(maxBottom, z.bottom);
        x += z.w + 34;
    });
    svgW = x - 34 + 20;
    svgH = maxBottom + 16;
}

function cardSVG(n) {
    const p = PAL[n.pal], w = n.w, headH = n.sub ? 42 : 34;
    let s = '<g transform="translate(' + n.x + ',' + n.y + ')" filter="url(#card-shadow)">';
    s += '<rect width="' + w + '" height="' + n.h + '" rx="10" fill="#ffffff" stroke="' + p.stroke + '" stroke-width="2"/>';
    s += '<rect width="' + w + '" height="' + headH + '" rx="10" fill="' + p.head + '"/>';
    s += '<rect y="' + (headH - 8) + '" width="' + w + '" height="8" fill="' + p.head + '"/>';
    s += '<text x="12" y="20" font-size="11.5" font-weight="700" fill="#ffffff">' + esc(n.title) + '</text>';
    if (n.sub) s += '<text x="12" y="34" font-size="9" fill="#e2e8f0">' + esc(n.sub) + '</text>';
    let y = headH + 6;
    n.rows.forEach(r => {
        if (r.kind === 'box') {
            s += '<rect x="10" y="' + y + '" width="' + (w - 20) + '" height="' + r._bh + '" rx="5" fill="#f8fafc" stroke="#cbd5e1"/>';
            let ly = y + 13;
            r.lines.forEach(l => {
                s += '<text x="16" y="' + ly + '" font-size="8.6" class="mono" fill="' + (l.c || '#334155') + '">' + esc(l.t) + '</text>';
                ly += 13;
            });
            y += r._bh + 6;
        } else if (r.kind === 'kv') {
            s += '<text x="12" y="' + (y + 11) + '" font-size="9.4" fill="#334155"><tspan font-weight="600">' + esc(r.k) + ':</tspan> <tspan class="mono" fill="#0f172a">' + esc(r.v) + '</tspan></text>';
            y += 15;
        } else {
            s += '<text x="12" y="' + (y + 11) + '" font-size="9.2" fill="' + (r.c || '#475569') + '">' + esc(r.t) + '</text>';
            y += 15;
        }
    });
    s += '</g>';
    return s;
}

function anchor(id, side) {
    const n = nodes[id];
    const cy = n.y + n.h / 2;
    if (side === 'l') return { x: n.x, y: cy, zone: n.zone, side: 'l' };
    if (side === 't') return { x: n.x + n.w / 2, y: n.y, zone: n.zone, side: 't' };
    if (side === 'b') return { x: n.x + n.w / 2, y: n.y + n.h, zone: n.zone, side: 'b' };
    return { x: n.x + n.w, y: cy, zone: n.zone, side: 'r' };
}

const STANDOFF = 5;
function standoff(a, d) {
    const off = d || STANDOFF;
    if (a.side === 'l') return { x: a.x - off, y: a.y, zone: a.zone, side: a.side };
    if (a.side === 'r') return { x: a.x + off, y: a.y, zone: a.zone, side: a.side };
    if (a.side === 't') return { x: a.x, y: a.y - off, zone: a.zone, side: a.side };
    return { x: a.x, y: a.y + off, zone: a.zone, side: a.side };
}

let gutterUse = {};
function nextGutterX(edgeX, dir) {
    const k = Math.round(edgeX) * (dir > 0 ? 1 : -1);
    gutterUse[k] = (gutterUse[k] || 0) + 1;
    const off = Math.min((gutterUse[k] - 1) * 7, 20);
    return edgeX + dir * (11 + off);
}

function edgePath(cn) {
    if (cn._e) return cn._e;
    const fromNode = nodes[cn.from], toNode = nodes[cn.to];
    let fromSide = cn.fromSide, toSide = cn.toSide;
    const sameZone = fromNode.zone === toNode.zone;
    if (!sameZone) {
        const l2r = fromNode.zone.x < toNode.zone.x;
        fromSide = l2r ? 'r' : 'l';
        toSide = l2r ? 'l' : 'r';
    } else if (fromSide === 'b' || toSide === 't') {
        const aT = anchor(cn.from, 'b'), bT = anchor(cn.to, 't');
        if (bT.y - aT.y > 26) { fromSide = 'r'; toSide = 'r'; }
    } else {
        toSide = fromSide;
    }
    const a0 = anchor(cn.from, fromSide), b0 = anchor(cn.to, toSide);
    if (sameZone && fromSide === 'b') {
        const a = standoff(a0, 2), b = standoff(b0, 2);
        cn._e = { d: 'M ' + a.x + ' ' + a.y + ' L ' + b.x + ' ' + b.y, a: a0, b: b0, midX: a0.x, straight: true };
        return cn._e;
    }
    const a = standoff(a0), b = standoff(b0);
    let mx;
    if (sameZone) {
        const right = fromSide === 'r';
        mx = right ? nextGutterX(a0.zone.x + a0.zone.w, 1) : nextGutterX(a0.zone.x, -1);
    } else {
        const l2r = a0.zone.x < b0.zone.x;
        mx = l2r ? nextGutterX(b0.zone.x, -1) : nextGutterX(b0.zone.x + b0.zone.w, 1);
    }
    cn._e = { d: 'M ' + a.x + ' ' + a.y + ' L ' + mx + ' ' + a.y + ' L ' + mx + ' ' + b.y + ' L ' + b.x + ' ' + b.y,
              a: a0, b: b0, midX: mx, straight: false };
    return cn._e;
}

function connGroupAttr(cn) {
    return 'class="conn-group" data-cat="' + cn.cat + '" data-id="' + cn.id + '"';
}

function connPathSVG(cn) {
    const e = edgePath(cn);
    const c = CATS[cn.cat].color;
    const markers = (cn.bidir ? 'marker-start="url(#arrow-' + cn.cat + ')" ' : '') + 'marker-end="url(#arrow-' + cn.cat + ')"';
    return '<g ' + connGroupAttr(cn) + '>' +
        '<path d="' + e.d + '" stroke="' + c + '" stroke-width="2.4" fill="none" ' + markers + ' class="conn-line" onclick="selectConnection(\'' + cn.id + '\')"/>' +
        '</g>';
}

function rectsIntersect(r1, r2) {
    return r1.x < r2.x + r2.w && r1.x + r1.w > r2.x && r1.y < r2.y + r2.h && r1.y + r1.h > r2.y;
}

let placedBadges = [];
function placeBadge(e, w, h, straight) {
    const cardRects = [];
    zones.forEach(z => { if (!z.skip) z.nodes.forEach(n => cardRects.push({ x: n.x, y: n.y, w: n.w, h: n.h })); });
    const my = Math.round((e.a.y + e.b.y) / 2);
    const cands = [];
    if (straight) {
        cands.push([e.midX + 12, my - h / 2], [e.midX - w - 12, my - h / 2]);
    } else {
        cands.push([e.midX + 10, my - h / 2], [e.midX - w - 10, my - h / 2]);
        cands.push([e.midX + 10, e.a.y - h - 8], [e.midX + 10, e.b.y + 8]);
        cands.push([e.midX - w - 10, e.a.y - h - 8], [e.midX - w - 10, e.b.y + 8]);
    }
    cands.push([e.a.x + 8, e.a.y + 10], [e.a.x + 8, e.a.y - h - 10]);
    cands.push([e.b.x - w - 8, e.b.y + 10], [e.b.x - w - 8, e.b.y - h - 10]);
    cands.push([e.b.x + 8, e.b.y + 10], [e.b.x + 8, e.b.y - h - 10]);
    const clamp = r => ({ x: Math.max(6, Math.min(r.x, svgW - w - 6)), y: Math.max(28, Math.min(r.y, svgH - h - 6)), w: w, h: h });
    const free = r => !cardRects.some(c => rectsIntersect(r, c)) && !placedBadges.some(c => rectsIntersect(r, c));
    for (const c of cands) {
        const r = clamp({ x: c[0], y: c[1] });
        if (free(r)) { placedBadges.push(r); return r; }
    }
    const ix = Math.round(e.midX), iy = my;
    const grid = [];
    for (let gx = 6; gx < svgW - w - 6; gx += 22) {
        for (let gy = 28; gy < svgH - h - 6; gy += 14) {
            const cx = gx + w / 2, cy = gy + h / 2;
            grid.push([Math.abs(cx - ix) + Math.abs(cy - iy) * 2, gx, gy]);
        }
    }
    grid.sort((p, q) => p[0] - q[0]);
    for (const g of grid) {
        const r = { x: g[1], y: g[2], w: w, h: h };
        if (free(r)) { placedBadges.push(r); return r; }
    }
    const r = clamp({ x: e.midX + 10, y: my - h / 2 });
    placedBadges.push(r);
    return r;
}

function connBadgeSVG(cn) {
    const e = edgePath(cn);
    const c = CATS[cn.cat].color;
    const w = Math.min(150, Math.max(70, Math.max.apply(null, cn.lines.map(l => l.t.length)) * 5.0 + 16));
    const h = cn.lines.length * 12 + 22;
    const pos = placeBadge(e, w, h, e.straight);
    let s = '<g ' + connGroupAttr(cn) + '>';
    s += '<g class="conn-badge" transform="translate(' + pos.x + ',' + pos.y + ')" onclick="selectConnection(\'' + cn.id + '\')">';
    s += '<rect width="' + w + '" height="' + h + '" rx="6" fill="#ffffff" stroke="' + c + '" stroke-width="1.5"/>';
    s += '<text x="' + (w / 2) + '" y="13" text-anchor="middle" font-size="8.4" font-weight="700" fill="' + c + '">' + esc(cn.title) + '</text>';
    cn.lines.forEach((l, i) => {
        s += '<text x="' + (w / 2) + '" y="' + (25 + i * 12) + '" text-anchor="middle" font-size="8" class="mono" fill="#334155">' + esc(l.t) + '</text>';
    });
    s += '</g></g>';
    return s;
}

function render() {
    layout();
    placedBadges = [];
    gutterUse = {};
    let s = '<defs>';
    s += '<filter id="card-shadow" x="-5%" y="-5%" width="110%" height="110%">' +
         '<feDropShadow dx="0" dy="3" stdDeviation="4" flood-color="#0f172a" flood-opacity="0.07"/></filter>';
    for (const key in CATS) {
        s += '<marker id="arrow-' + key + '" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">' +
             '<path d="M 0 1 L 10 5 L 0 9 z" fill="' + CATS[key].color + '"/></marker>';
    }
    s += '</defs>';

    zones.forEach(z => {
        if (z.skip) return;
        s += '<rect x="' + z.x + '" y="20" width="' + z.w + '" height="' + (z.bottom + 12 - 20) + '" rx="12" fill="' + z.c.bg + '" fill-opacity="0.55" stroke="' + z.c.border + '" stroke-width="1.5" stroke-dasharray="6 4"/>';
        s += '<text x="' + (z.x + 14) + '" y="44" font-size="10.5" font-weight="700" fill="' + z.c.text + '" letter-spacing="0.05em">' + esc(z.title) + '</text>';
    });

    conns.forEach(cn => { s += connPathSVG(cn); });
    zones.forEach(z => { if (!z.skip) z.nodes.forEach(n => { s += cardSVG(n); }); });
    conns.forEach(cn => { s += connBadgeSVG(cn); });

    const svg = document.getElementById('architecture-svg');
    svg.setAttribute('viewBox', '0 0 ' + svgW + ' ' + svgH);
    svg.innerHTML = s;
}

// ------------------------- Header, filters, legend, matrix -------------------------
function renderHeader() {
    const chips = [];
    chips.push(C.ddcs.length + ' DDC');
    if (C.sf.length) chips.push(C.sf.length + ' StoreFront');
    if (C.dmz.length) chips.push(C.dmz.length + ' NetScaler DMZ');
    if (C.lan.length) chips.push(C.lan.length + ' NetScaler LAN');
    if (C.pvs.length) chips.push(C.pvs.length + ' PVS');
    if (C.wem.length) chips.push(C.wem.length + ' WEM');
    if (C.rec.length) chips.push(C.rec.length + ' Recording');
    chips.push(C.sql.length + ' SQL');
    chips.push(C.fs.length + ' FSLogix FS');
    chips.push(C.licSame ? 'License + RDS CAL + KMS co-hosted' : 'License server split from RDS CAL / KMS');
    document.getElementById('summary-chips').innerHTML = chips.map(t =>
        '<span class="px-2.5 py-0.5 text-xs font-semibold bg-emerald-500/20 text-emerald-300 border border-emerald-500/30 rounded-md">' + esc(t) + '</span>').join('');
    document.getElementById('hdr-sub').textContent =
        'Generated ' + (RAW.generated || '') + ' \u2014 interactive schema: click flows to isolate, use the filter toolbar to focus on a traffic category.';
}

function renderFilters() {
    const present = [];
    const order = ['access', 'xml', 'broker', 'pvs', 'wemrec', 'lic', 'sql', 'profile'];
    order.forEach(k => { if (conns.some(c => c.cat === k)) present.push(k); });
    let html = '<button class="fbtn active" data-filter="all" onclick="filterConnections(\'all\')">All Flows</button>';
    present.forEach(k => {
        html += '<button class="fbtn" data-filter="' + k + '" onclick="filterConnections(\'' + k + '\')">' +
                '<span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:' + CATS[k].color + ';margin-right:6px"></span>' +
                esc(CATS[k].label) + '</button>';
    });
    document.getElementById('filter-controls').innerHTML += html;

    let legend = '<span class="font-semibold text-slate-700">Legend:</span>';
    present.forEach(k => {
        legend += '<span class="flex items-center gap-1.5"><span style="display:inline-block;width:16px;height:2px;background:' + CATS[k].color + '"></span>' + esc(CATS[k].label) + '</span>';
    });
    document.getElementById('legend-bar').innerHTML = legend;
}

function renderMatrix() {
    const rows = conns.map(cn => {
        const color = CATS[cn.cat].color;
        return '<tr data-conn="' + cn.id + '" data-cat="' + cn.cat + '" onclick="selectConnection(\'' + cn.id + '\')">' +
            '<td class="py-3 px-4 whitespace-nowrap"><span class="pill" style="background:' + color + '1a;color:' + color + ';border:1px solid ' + color + '55">' + esc(CATS[cn.cat].label) + '</span></td>' +
            '<td class="py-3 px-4 font-medium text-slate-800">' + esc(cn.srcLabel) + '</td>' +
            '<td class="py-3 px-4 font-medium text-slate-800">' + esc(cn.dstLabel) + '</td>' +
            '<td class="py-3 px-4 mono text-xs font-semibold" style="color:' + color + '">' + cn.lines.map(l => esc(l.t)).join('<br>') + '</td>' +
            '<td class="py-3 px-4 text-slate-600">' + esc(cn.desc) + '</td>' +
            '</tr>';
    }).join('');
    document.getElementById('matrix-body').innerHTML = rows;
}

function filterConnections(cat) {
    document.querySelectorAll('.fbtn').forEach(b => b.classList.toggle('active', b.dataset.filter === cat));
    document.querySelectorAll('.conn-group').forEach(g => g.classList.toggle('dimmed', cat !== 'all' && g.dataset.cat !== cat));
    document.querySelectorAll('#matrix-body tr').forEach(r => r.classList.toggle('dimmed', cat !== 'all' && r.dataset.cat !== cat));
}

let selectedConn = null;
function selectConnection(id) {
    if (selectedConn === id) {
        selectedConn = null;
        document.querySelectorAll('.dimmed').forEach(el => el.classList.remove('dimmed'));
        return;
    }
    selectedConn = id;
    document.querySelectorAll('.conn-group').forEach(g => g.classList.toggle('dimmed', g.dataset.id !== id));
    document.querySelectorAll('#matrix-body tr').forEach(r => r.classList.toggle('dimmed', r.dataset.conn !== id));
}

renderHeader();
renderFilters();
renderMatrix();
render();
</script>
</body>
</html>
'@

# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
if ($NoGui) {
    if (-not $OutFile) { $OutFile = Join-Path (Get-Location) 'citrix_cvad_infrastructure_schema.html' }
    $cfg = New-DefaultConfig -Ddc $DeliveryControllers -Sf $StoreFrontServers -Dmz $NetScalerDmz `
        -Lan $NetScalerLan -Pvs $PvsServers -Wem $WemServers -Rec $RecordingServers `
        -Sql $SqlServers -Fs $FileServers -SplitLicense:$LicenseSplit -StartIp $BaseIp
    $path = Save-InfrastructureHtml -Config $cfg -Path $OutFile
    Write-Host "Citrix infrastructure schema written to: $path"
} else {
    Show-Wizard
}
