<#
.SYNOPSIS
    Build a Visio (.vsdx) diagram from a Citrix NetScaler ns.conf

.DESCRIPTION
    Draws, left to right:
      CS vserver -> CS policy / action -> LB vserver -> Service / Service group -> Back-end server

    PDF: -Pdf also writes a PDF next to each .vsdx; -PdfOnly writes only the PDF (an -OutputPath ending in
    .pdf means the same). The PDF is drawn directly by the script (same layout, standard Helvetica font):
    Visio is not needed to produce it.

    GUI mode (-Gui): a Windows Forms window lists every CS and LB vserver of the file. Click a
    vserver and its Visio diagram is created (and opened) immediately.

    Load balancers can also be drawn DIRECTLY (without any content-switching vserver in front of
    them) with -LbVserver / -LbOnly; columns that would be empty are dropped from the layout.

    Understands (NetScaler 10.x - 14.x syntax):
      add server | add service | add serviceGroup
      add lb vserver | bind lb vserver (services / service groups, -backupVServer)
      add cs vserver | add cs action | add cs policy
      bind cs vserver (policy based, default target, -targetLBVserver, -lbvserver)
      bind serviceGroup <sg> <server> <port>

    No Visio and no modules required: the .vsdx package (zip + XML) is written directly.
    Works on Windows PowerShell 5.1 and PowerShell 7+ (Windows, Linux, macOS).

.PARAMETER ConfPath
    Path to the ns.conf file.

.PARAMETER OutputPath
    Output .vsdx file. Default: same name/folder as the ns.conf, extension .vsdx.

.PARAMETER CsVserver
    Only draw these CS vservers (one or more names).

.PARAMETER All
    Also draw every LB vserver that is not behind any CS vserver.

.PARAMETER LbVserver
    Draw these LB vservers directly (one or more names): LB vserver -> services / service groups ->
    backend servers (+ backup-vserver chain), even if no CS vserver points at them. Added to the
    content-switching topology unless -LbOnly is also used.

.PARAMETER LbOnly
    Do not draw content switching at all. Draws the LB vservers named in -LbVserver, or ALL LB
    vservers when -LbVserver is not given. Works on configs that have no CS vserver. Cannot be
    combined with -CsVserver.

.PARAMETER GwVserver
    Draw these NetScaler Gateway (VPN) vservers: Gateway vserver -> bound policies / STA servers /
    authentication profile -> targets (STA servers, StoreFront / Web Interface URLs, authentication servers;
    through an authentication profile: authentication vserver -> its policies -> LDAP / RADIUS / ... servers).
    Also drawn for each Gateway vserver: every policy bound to it (session, authentication, responder, rewrite,
    application firewall, traffic, cache, compression, AppFlow, audit, authorization ...) with its binding type
    (REQUEST / RESPONSE), priority, goto expression and the action / profile it uses (responder / rewrite action,
    application firewall profile, traffic action), plus a "Profiles / settings" box (TCP / HTTP / net / SSL
    profile, cipher groups, EULA, bookmarks, intranet applications, ...).
    Added to the content-switching topology unless -GwOnly is also used.

.PARAMETER GwOnly
    Do not draw content switching. Draws the Gateway vservers named in -GwVserver, or ALL Gateway vservers when
    -GwVserver is not given. Can be combined with -LbOnly. Cannot be combined with -CsVserver.

.PARAMETER LbDetails
    Show extra load-balancer information on the nodes: LB method, persistence (+ timeout), backup
    vserver, and the port(s) of service-group members.

.PARAMETER Pdf
    Also create a PDF of every diagram (same name as the .vsdx, extension .pdf).

.PARAMETER PdfOnly
    Create only the PDF, no .vsdx. Implied when -OutputPath ends with .pdf.

.PARAMETER Video
    Also create an MP4 video: an animated guided tour of the diagram. A 16:9 camera starts on the full
    page, then moves between the boxes of the main traffic path (CS vserver > policy > LB vserver >
    service / group > back-end server, plus the backup vserver) and zooms out at the end. Needs ffmpeg
    in PATH and Windows (frames are drawn with System.Drawing); without them a warning is written and
    the other outputs are still created. An -OutputPath ending in .mp4 means video only.

.PARAMETER Md
    Also create a Markdown report (.md, same name as the .vsdx): the same content as the diagram in
    text form - an overview table, then one section per CS / Gateway / LB vserver with the traffic
    paths as a tree (policies, LB vservers, services, back-end servers, states). An -OutputPath
    ending in .md means the Markdown report only.

.PARAMETER Gui
    Open the graphical interface (Windows only). ConfPath is optional in this mode (use the Browse
    button). In the GUI: click a vserver to create its diagram - a CS vserver gives CS -> policies ->
    LB -> services -> servers, an LB vserver is drawn directly. Several vservers can be selected and
    drawn into one diagram, or into one file each. -OutputPath (a folder) and -LbDetails preset the
    output folder and the "LB details" tick box. All the format / behaviour tick boxes start UNTICKED
    ("create on click", "Create Visio file", "Create PDF", "Create Markdown report", "Create video", "Open after creation"); -Pdf pre-ticks both
    formats and -PdfOnly pre-ticks PDF only.

.PARAMETER Title
    Diagram title.

.EXAMPLE
    .\NsConf2Visio.ps1 .\ns.conf

.EXAMPLE
    .\NsConf2Visio.ps1 .\ns.conf -OutputPath C:\temp\topology.vsdx -CsVserver cs_www,cs_http

.EXAMPLE
    .\NsConf2Visio.ps1 .\ns.conf -All

.EXAMPLE
    # every NetScaler Gateway vserver, as PDF
    .\NsConf2Visio.ps1 .\ns.conf -GwOnly -PdfOnly

.EXAMPLE
    # one Gateway vserver
    .\NsConf2Visio.ps1 .\ns.conf -GwOnly -GwVserver gw_vs

.EXAMPLE
    # Visio file + PDF
    .\NsConf2Visio.ps1 .\ns.conf -Pdf

.EXAMPLE
    # animated tour of the topology as MP4 (needs ffmpeg in PATH)
    .\NsConf2Visio.ps1 .\ns.conf -Video

.EXAMPLE
    # Markdown report only
    .\NsConf2Visio.ps1 .\ns.conf -OutputPath C:\temp\topology.md

.EXAMPLE
    # PDF only, one load balancer
    .\NsConf2Visio.ps1 .\ns.conf -LbOnly -LbVserver lb_web -OutputPath C:\temp\lb_web.pdf

.EXAMPLE
    # graphical interface: pick the ns.conf, click a vserver -> Visio file
    .\NsConf2Visio.ps1 -Gui

.EXAMPLE
    # graphical interface with the file preloaded and a fixed output folder
    .\NsConf2Visio.ps1 .\ns.conf -Gui -OutputPath C:\temp\visio

.EXAMPLE
    # CS topology plus two load balancers drawn directly
    .\NsConf2Visio.ps1 .\ns.conf -LbVserver lb_web,lb_api

.EXAMPLE
    # only these load balancers, with method / persistence / backup details
    .\NsConf2Visio.ps1 .\ns.conf -LbOnly -LbVserver lb_web -LbDetails

.EXAMPLE
    # every load balancer of the file, no content switching
    .\NsConf2Visio.ps1 .\ns.conf -LbOnly
#>
[CmdletBinding(DefaultParameterSetName = 'Cli')]
param(
    [Parameter(ParameterSetName = 'Cli', Mandatory = $true, Position = 0)]
    [Parameter(ParameterSetName = 'Gui', Position = 0)]
    [string]$ConfPath,
    [string]$OutputPath,
    [string[]]$CsVserver,
    [switch]$All,
    [string[]]$LbVserver,
    [switch]$LbOnly,
    [string[]]$GwVserver,
    [switch]$GwOnly,
    [switch]$LbDetails,
    [switch]$Pdf,
    [switch]$PdfOnly,
    [switch]$Video,
    [switch]$Md,
    [Parameter(ParameterSetName = 'Gui', Mandatory = $true)][switch]$Gui,
    [string]$Title = 'Citrix NetScaler - Content Switching topology'
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$Ellipsis = [string][char]0x2026

# =========================================================================== #
# 1. Parsing
# =========================================================================== #

function ConvertTo-Tokens {
    # shlex-like tokenizer: whitespace separated, "double quoted" with \" and \\ escapes
    param([string]$Line)
    $tokens = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQ = $false
    $has = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $c = $Line[$i]
        if ($inQ) {
            if ($c -eq [char]'\' -and ($i + 1) -lt $Line.Length -and ($Line[$i + 1] -eq [char]'"' -or $Line[$i + 1] -eq [char]'\')) {
                [void]$sb.Append($Line[$i + 1]); $i++
            }
            elseif ($c -eq [char]'"') { $inQ = $false }
            else { [void]$sb.Append($c) }
        }
        else {
            if ($c -eq [char]'"') { $inQ = $true; $has = $true }
            elseif ([char]::IsWhiteSpace($c)) {
                if ($has -or $sb.Length -gt 0) { $tokens.Add($sb.ToString()); [void]$sb.Clear(); $has = $false }
            }
            else { [void]$sb.Append($c) }
        }
    }
    if ($has -or $sb.Length -gt 0) { $tokens.Add($sb.ToString()) }
    return , $tokens.ToArray()
}

function Test-Flag {
    param([string]$Token)
    return ($Token.Length -gt 1 -and $Token[0] -eq [char]'-' -and -not [char]::IsDigit($Token[1]))
}

function Split-Args {
    # -> @{ Pos = string[]; Opts = hashtable (keys lower-cased) }
    param([string[]]$Tokens)
    $pos = New-Object System.Collections.Generic.List[string]
    $opts = @{}
    $i = 0
    $n = @($Tokens).Count
    while ($i -lt $n) {
        $t = $Tokens[$i]
        if (Test-Flag $t) {
            $key = $t.Substring(1).ToLowerInvariant()
            if (($i + 1) -lt $n -and -not (Test-Flag $Tokens[$i + 1])) { $opts[$key] = $Tokens[$i + 1]; $i += 2 }
            else { $opts[$key] = $true; $i += 1 }
        }
        else { $pos.Add($t); $i += 1 }
    }
    return @{ Pos = $pos.ToArray(); Opts = $opts }
}

function Get-Slice {
    param([string[]]$Arr, [int]$From)
    if (@($Arr).Count -le $From) { return , @() }
    return , @($Arr[$From..(@($Arr).Count - 1)])
}

function Get-OptStr {
    param($Opts, [string]$Key)
    if ($Opts.ContainsKey($Key) -and ($Opts[$Key] -is [string])) { return [string]$Opts[$Key] }
    return $null
}

function Get-State {
    param($Opts)
    $s = Get-OptStr $Opts 'state'
    if ($s) { return $s.ToUpperInvariant() }
    return 'ENABLED'
}

function New-Conf {
    return @{
        Servers    = [ordered]@{}   # name -> Ip, State, Comment
        Services   = [ordered]@{}   # name -> Server, Proto, Port, State
        Sgs        = [ordered]@{}   # name -> Proto, State, Members[]
        Lbs        = [ordered]@{}   # name -> Proto, Ip, Port, State, Backup, Members[]
        Css        = [ordered]@{}   # name -> Proto, Ip, Port, State, DefaultLb, Binds[]
        CsActions  = @{}            # name -> Target
        CsPolicies = @{}            # name -> Rule, Action
        Gws        = [ordered]@{}   # Gateway (VPN) vservers: name -> Proto, Ip, Port, State, AuthnProfile, Theme, Binds[]
        VpnSessPol = @{}            # session policy -> Rule, Action
        VpnSessAct = @{}            # session action -> Home (-wihome), StoreFront (-storefronturl)
        AuthPol    = @{}            # authentication policy -> Type, Rule, Action
        AuthAct    = @{}            # authentication action -> Type, Address (server)
        AuthVs     = [ordered]@{}   # authentication vservers: name -> Proto, Ip, Port, State, Binds[]
        AuthnProfiles = @{}         # authentication profile -> authentication vserver
        SslVsBinds = @{}            # vserver -> certificate keys
        SslVsProfile = @{}          # vserver -> SSL profile (set ssl vserver -sslProfile)
        SslVsCiphers = @{}          # vserver -> cipher groups (bind ssl vserver -cipherName)
        OtherPol   = @{}            # other policies (responder / rewrite / appfw / traffic / cache ...): name -> list of @{ Feature; Label; Rule; Action }
        OtherAct   = @{}            # actions / profiles: "feature:name" -> @{ Label; Detail }
    }
}

function Set-GwProfiles {
    # profiles / settings given on 'add vpn vserver' or 'set vpn vserver'
    param($Gw, $Opts)
    $map = [ordered]@{ tcpprofilename = 'TCP profile'; httpprofilename = 'HTTP profile'; netprofile = 'Net profile'
        rdpserverprofilename = 'RDP server profile'; icaonly = 'ICA only'; appflowlog = 'AppFlow log'; deploymenttype = 'deployment' }
    foreach ($k in $map.Keys) {
        $v = Get-OptStr $Opts $k
        if (-not $v) { continue }
        if (($k -eq 'icaonly' -or $k -eq 'appflowlog') -and $v.ToUpperInvariant() -notin @('ON', 'ENABLED')) { continue }
        $Gw.Profiles[$map[$k]] = $v
    }
}

function Get-Pos {
    param($Pos, [int]$Index)
    if (@($Pos).Count -gt $Index) { return [string]$Pos[$Index] }
    return ''
}

function Read-NsConf {
    param([string]$Path)
    $conf = New-Conf

    foreach ($raw in [System.IO.File]::ReadLines((Resolve-Path -LiteralPath $Path).ProviderPath)) {
        $line = $raw.Trim()
        if (-not $line -or $line.StartsWith('#')) { continue }
        $t = ConvertTo-Tokens $line
        if ($t.Count -lt 3) { continue }
        $verb = $t[0].ToLowerInvariant()
        $kind = $t[1].ToLowerInvariant()
        $sub = $t[2].ToLowerInvariant()
        try {
            switch ($verb) {
                'add' {
                    $a = Split-Args (Get-Slice $t 2)
                    switch ($kind) {
                        'server' {
                            $conf.Servers[$a.Pos[0]] = @{
                                Ip      = (Get-Pos $a.Pos 1)
                                State   = (Get-State $a.Opts)
                                Comment = [string](Get-OptStr $a.Opts 'comment')
                            }
                        }
                        'service' {
                            $conf.Services[$a.Pos[0]] = @{
                                Server = (Get-Pos $a.Pos 1); Proto = (Get-Pos $a.Pos 2)
                                Port = (Get-Pos $a.Pos 3); State = (Get-State $a.Opts)
                            }
                        }
                        'servicegroup' {
                            $conf.Sgs[$a.Pos[0]] = @{
                                Proto = (Get-Pos $a.Pos 1); State = (Get-State $a.Opts)
                                Members = (New-Object System.Collections.Generic.List[object])
                            }
                        }
                        'lb' {
                            if ($sub -eq 'vserver') {
                                $a = Split-Args (Get-Slice $t 3)
                                $conf.Lbs[$a.Pos[0]] = @{
                                    Proto = (Get-Pos $a.Pos 1); Ip = (Get-Pos $a.Pos 2); Port = (Get-Pos $a.Pos 3)
                                    State = (Get-State $a.Opts); Backup = (Get-OptStr $a.Opts 'backupvserver')
                                    Method = (Get-OptStr $a.Opts 'lbmethod'); Persistence = (Get-OptStr $a.Opts 'persistencetype')
                                    Timeout = (Get-OptStr $a.Opts 'timeout')
                                    Members = (New-Object System.Collections.Generic.List[object])
                                }
                            }
                        }
                        'vpn' {
                            $a = Split-Args (Get-Slice $t 3)
                            switch ($sub) {
                                'vserver' {
                                    $conf.Gws[$a.Pos[0]] = @{
                                        Proto = (Get-Pos $a.Pos 1); Ip = (Get-Pos $a.Pos 2); Port = (Get-Pos $a.Pos 3)
                                        State = (Get-State $a.Opts); AuthnProfile = (Get-OptStr $a.Opts 'authnprofile'); Theme = ''
                                        Binds = (New-Object System.Collections.Generic.List[object])
                                        Profiles = [ordered]@{}; Extras = (New-Object System.Collections.Generic.List[string])
                                    }
                                    Set-GwProfiles $conf.Gws[$a.Pos[0]] $a.Opts
                                }
                                'sessionpolicy' {
                                    $rule = Get-OptStr $a.Opts 'rule'; if (-not $rule) { $rule = Get-Pos $a.Pos 1 }
                                    $act = Get-OptStr $a.Opts 'action'; if (-not $act) { $act = Get-Pos $a.Pos 2 }
                                    $conf.VpnSessPol[$a.Pos[0]] = @{ Rule = $rule; Action = $act }
                                }
                                { $_ -in @('trafficpolicy', 'clientlessaccesspolicy', 'eula') } {
                                    $rule = Get-OptStr $a.Opts 'rule'; if (-not $rule) { $rule = Get-Pos $a.Pos 1 }
                                    $act = Get-OptStr $a.Opts 'action'; if (-not $act) { $act = Get-Pos $a.Pos 2 }
                                    $lbl = switch ($sub) { 'trafficpolicy' { 'traffic policy' } 'clientlessaccesspolicy' { 'clientless access policy' } default { 'EULA' } }
                                    if (-not $conf.OtherPol.ContainsKey($a.Pos[0])) { $conf.OtherPol[$a.Pos[0]] = New-Object System.Collections.Generic.List[object] }
                                    $conf.OtherPol[$a.Pos[0]].Add(@{ Feature = 'vpn'; Label = $lbl; Rule = $rule; Action = $act })
                                }
                                { $_ -in @('trafficaction', 'clientlessaccessprofile') } {
                                    $det = Get-Pos $a.Pos 1
                                    if ($sub -eq 'trafficaction') { $conf.OtherAct["vpn:$($a.Pos[0])"] = @{ Label = 'traffic action'; Type = $det; Target = $null } }
                                    else { $conf.OtherAct["vpn:$($a.Pos[0])"] = @{ Label = 'clientless access profile'; Type = ''; Target = $null } }
                                }
                                'sessionaction' {
                                    $conf.VpnSessAct[$a.Pos[0]] = @{ Home = (Get-OptStr $a.Opts 'wihome'); StoreFront = (Get-OptStr $a.Opts 'storefronturl') }
                                }
                            }
                        }
                        { $_ -in @('responder', 'rewrite', 'appfw', 'cache', 'cmp', 'appflow', 'feo', 'transform', 'authorization', 'audit', 'tm', 'ica', 'ssl') } {
                            # policies / actions / profiles that can be bound to a Gateway vserver (responder, rewrite, app firewall,
                            # traffic, cache, compression, appflow, audit, authorization ...)
                            $a = Split-Args (Get-Slice $t 3)
                            if ($a.Pos.Count -ge 1) {
                                $fname = $a.Pos[0]
                                if ($sub -match 'policy$') {
                                    $rule = Get-OptStr $a.Opts 'rule'; if (-not $rule) { $rule = Get-Pos $a.Pos 1 }
                                    $act = Get-OptStr $a.Opts 'action'
                                    if (-not $act) { $act = Get-OptStr $a.Opts 'profilename' }
                                    if (-not $act) { $act = Get-OptStr $a.Opts 'profile' }
                                    if (-not $act) { $act = Get-Pos $a.Pos 2 }
                                    $lbl = if ($kind -eq 'tm') { ($sub -replace 'policy$', '') + ' policy' } else { "$kind policy" }
                                    if (-not $conf.OtherPol.ContainsKey($fname)) { $conf.OtherPol[$fname] = New-Object System.Collections.Generic.List[object] }
                                    $conf.OtherPol[$fname].Add(@{ Feature = $kind; Label = $lbl; Rule = $rule; Action = $act })
                                }
                                elseif ($sub -eq 'action') {
                                    $det = (Get-Pos $a.Pos 1)
                                    $tg = Get-OptStr $a.Opts 'target'; if (-not $tg) { $tg = Get-Pos $a.Pos 2 }
                                    $conf.OtherAct["${kind}:$fname"] = @{ Label = "$kind action"; Type = $det; Target = $tg }
                                }
                                elseif ($sub -eq 'profile' -and $kind -eq 'appfw') {
                                    $conf.OtherAct["appfw:$fname"] = @{ Label = 'application firewall profile'; Type = (Get-OptStr $a.Opts 'type'); Target = $null }
                                }
                            }
                        }
                        'authentication' {
                            $a = Split-Args (Get-Slice $t 3)
                            if ($sub -eq 'vserver') {
                                $conf.AuthVs[$a.Pos[0]] = @{
                                    Proto = (Get-Pos $a.Pos 1); Ip = (Get-Pos $a.Pos 2); Port = (Get-Pos $a.Pos 3)
                                    State = (Get-State $a.Opts); Binds = (New-Object System.Collections.Generic.List[object])
                                }
                            }
                            elseif ($sub -eq 'authnprofile') { $conf.AuthnProfiles[$a.Pos[0]] = (Get-OptStr $a.Opts 'authnvsname') }
                            elseif ($sub -match '^(\w*)action$') {
                                $aType = $Matches[1]
                                $addr = ''
                                foreach ($ak in @('serverip', 'servername', 'samlidpurl', 'metadataurl', 'authorizationendpoint', 'domain', 'kdcserver')) {
                                    $av = Get-OptStr $a.Opts $ak
                                    if ($av) { $addr = $av; break }
                                }
                                $aPort = Get-OptStr $a.Opts 'serverport'
                                if ($addr -and $aPort -and $addr -notmatch '://') { $addr = "${addr}:$aPort" }
                                $conf.AuthAct[$a.Pos[0]] = @{ Type = $aType; Address = $addr }
                            }
                            elseif ($sub -match '^(\w*)policy$') {
                                $rule = Get-OptStr $a.Opts 'rule'; if (-not $rule) { $rule = Get-Pos $a.Pos 1 }
                                $act = Get-OptStr $a.Opts 'action'; if (-not $act) { $act = Get-Pos $a.Pos 2 }
                                $conf.AuthPol[$a.Pos[0]] = @{ Type = $Matches[1]; Rule = $rule; Action = $act }
                            }
                        }
                        'cs' {
                            $a = Split-Args (Get-Slice $t 3)
                            switch ($sub) {
                                'vserver' {
                                    $conf.Css[$a.Pos[0]] = @{
                                        Proto = (Get-Pos $a.Pos 1); Ip = (Get-Pos $a.Pos 2); Port = (Get-Pos $a.Pos 3)
                                        State = (Get-State $a.Opts); DefaultLb = (Get-OptStr $a.Opts 'lbvserver')
                                        Binds = (New-Object System.Collections.Generic.List[object])
                                    }
                                }
                                'action' {
                                    $tgt = Get-OptStr $a.Opts 'targetlbvserver'
                                    if (-not $tgt) { $tgt = Get-OptStr $a.Opts 'targetvserver' }
                                    if (-not $tgt) { $tgt = Get-OptStr $a.Opts 'targetvserverexpr' }
                                    $conf.CsActions[$a.Pos[0]] = @{ Target = $tgt }
                                }
                                'policy' {
                                    $rule = Get-OptStr $a.Opts 'rule'
                                    if (-not $rule) {
                                        $u = Get-OptStr $a.Opts 'url'
                                        $d = Get-OptStr $a.Opts 'domain'
                                        if ($u) { $rule = "URL $u" } elseif ($d) { $rule = "DOMAIN $d" } else { $rule = '' }
                                    }
                                    $conf.CsPolicies[$a.Pos[0]] = @{ Rule = $rule; Action = (Get-OptStr $a.Opts 'action') }
                                }
                            }
                        }
                    }
                }
                'set' {
                    $a = Split-Args (Get-Slice $t 3)
                    if ($kind -eq 'cs' -and $sub -eq 'vserver') {
                        $n = Get-Pos $a.Pos 0
                        $v = Get-OptStr $a.Opts 'lbvserver'
                        if ($conf.Css.Contains($n) -and $v) { $conf.Css[$n].DefaultLb = $v }
                    }
                    elseif ($kind -eq 'lb' -and $sub -eq 'vserver') {
                        $n = Get-Pos $a.Pos 0
                        $v = Get-OptStr $a.Opts 'backupvserver'
                        if ($conf.Lbs.Contains($n) -and $v) { $conf.Lbs[$n].Backup = $v }
                    }
                    elseif ($kind -eq 'vpn' -and $sub -eq 'vserver') {
                        $n = Get-Pos $a.Pos 0
                        $v = Get-OptStr $a.Opts 'authnprofile'
                        if ($conf.Gws.Contains($n) -and $v) { $conf.Gws[$n].AuthnProfile = $v }
                        if ($conf.Gws.Contains($n)) { Set-GwProfiles $conf.Gws[$n] $a.Opts }
                    }
                    elseif ($kind -eq 'ssl' -and $sub -eq 'vserver') {
                        $n = Get-Pos $a.Pos 0
                        $v = Get-OptStr $a.Opts 'sslprofile'
                        if ($v) { $conf.SslVsProfile[$n] = $v }
                    }
                }
                'bind' {
                    if ($kind -eq 'servicegroup') {
                        $a = Split-Args (Get-Slice $t 2)
                        if (@($a.Pos).Count -ge 2) {      # skips monitor-only binds
                            $sgName = $a.Pos[0]
                            if (-not $conf.Sgs.Contains($sgName)) {
                                $conf.Sgs[$sgName] = @{ Proto = ''; State = 'ENABLED'; Members = (New-Object System.Collections.Generic.List[object]) }
                            }
                            $conf.Sgs[$sgName].Members.Add(@{
                                    Server = $a.Pos[1]; Port = (Get-Pos $a.Pos 2); State = (Get-State $a.Opts)
                                })
                        }
                    }
                    elseif ($kind -eq 'lb' -and $sub -eq 'vserver') {
                        $a = Split-Args (Get-Slice $t 3)
                        if (@($a.Pos).Count -ge 2 -and -not $a.Opts.ContainsKey('policyname')) {
                            $lbName = $a.Pos[0]
                            if (-not $conf.Lbs.Contains($lbName)) {
                                $conf.Lbs[$lbName] = @{ Proto = ''; Ip = ''; Port = ''; State = 'ENABLED'; Backup = $null
                                    Members = (New-Object System.Collections.Generic.List[object])
                                }
                            }
                            $conf.Lbs[$lbName].Members.Add($a.Pos[1])
                        }
                    }
                    elseif ($kind -eq 'vpn' -and $sub -eq 'vserver') {
                        $a = Split-Args (Get-Slice $t 3)
                        if (@($a.Pos).Count -ge 1) {
                            $gwName = $a.Pos[0]
                            if (-not $conf.Gws.Contains($gwName)) {
                                $conf.Gws[$gwName] = @{ Proto = ''; Ip = ''; Port = ''; State = 'ENABLED'; AuthnProfile = $null; Theme = ''
                                    Binds = (New-Object System.Collections.Generic.List[object])
                                    Profiles = [ordered]@{}; Extras = (New-Object System.Collections.Generic.List[string])
                                }
                            }
                            $gwPol = Get-OptStr $a.Opts 'policy'; if (-not $gwPol) { $gwPol = Get-OptStr $a.Opts 'policyname' }
                            $gwSta = Get-OptStr $a.Opts 'staserver'
                            $gwTheme = Get-OptStr $a.Opts 'portaltheme'
                            if ($gwPol) {
                                $gwType = Get-OptStr $a.Opts 'type'
                                $gwGoto = Get-OptStr $a.Opts 'gotopriorityexpression'
                                $gwSec = [bool]($a.Opts.ContainsKey('secondary') -and $a.Opts['secondary'] -ne 'false')
                                $gwGrp = [bool]($a.Opts.ContainsKey('groupextraction') -and $a.Opts['groupextraction'] -ne 'false')
                                $conf.Gws[$gwName].Binds.Add(@{ Kind = 'policy'; Policy = $gwPol; Url = ''; Priority = [string](Get-OptStr $a.Opts 'priority')
                                        Type = $gwType; Goto = $gwGoto; Secondary = $gwSec; GroupExtraction = $gwGrp
                                        Idx = $conf.Gws[$gwName].Binds.Count })
                            }
                            foreach ($ek in @(@('eula', 'EULA'), @('urlname', 'bookmark'), @('intranetapplication', 'intranet app'), @('appcontroller', 'app controller'),
                                    @('epaprofile', 'EPA profile'), @('formssoprofile', 'form SSO profile'), @('userdomain', 'user domain'))) {
                                $ev = Get-OptStr $a.Opts $ek[0]
                                if ($ev) { $conf.Gws[$gwName].Extras.Add("$($ek[1]): $ev") }
                            }
                            if ($gwSta) {
                                $conf.Gws[$gwName].Binds.Add(@{ Kind = 'sta'; Policy = ''; Url = $gwSta; Priority = ''; Idx = $conf.Gws[$gwName].Binds.Count })
                            }
                            if ($gwTheme) { $conf.Gws[$gwName].Theme = $gwTheme }
                        }
                    }
                    elseif ($kind -eq 'ssl' -and $sub -eq 'vserver') {
                        $a = Split-Args (Get-Slice $t 3)
                        $ck = Get-OptStr $a.Opts 'certkeyname'
                        $cph = Get-OptStr $a.Opts 'ciphername'
                        if ($cph -and @($a.Pos).Count -ge 1) {
                            if (-not $conf.SslVsCiphers.ContainsKey($a.Pos[0])) { $conf.SslVsCiphers[$a.Pos[0]] = New-Object System.Collections.Generic.List[string] }
                            $conf.SslVsCiphers[$a.Pos[0]].Add($cph)
                        }
                        if ($ck -and @($a.Pos).Count -ge 1) {
                            if (-not $conf.SslVsBinds.ContainsKey($a.Pos[0])) { $conf.SslVsBinds[$a.Pos[0]] = New-Object System.Collections.Generic.List[string] }
                            $conf.SslVsBinds[$a.Pos[0]].Add($ck)
                        }
                    }
                    elseif ($kind -eq 'authentication' -and $sub -eq 'vserver') {
                        $a = Split-Args (Get-Slice $t 3)
                        $avPol = Get-OptStr $a.Opts 'policy'; if (-not $avPol) { $avPol = Get-OptStr $a.Opts 'policyname' }
                        if ($avPol -and @($a.Pos).Count -ge 1) {
                            $avName = $a.Pos[0]
                            if (-not $conf.AuthVs.Contains($avName)) {
                                $conf.AuthVs[$avName] = @{ Proto = ''; Ip = ''; Port = ''; State = 'ENABLED'; Binds = (New-Object System.Collections.Generic.List[object]) }
                            }
                            $conf.AuthVs[$avName].Binds.Add(@{ Policy = $avPol; Priority = [string](Get-OptStr $a.Opts 'priority'); Idx = $conf.AuthVs[$avName].Binds.Count })
                        }
                    }
                    elseif ($kind -eq 'cs' -and $sub -eq 'vserver') {
                        $a = Split-Args (Get-Slice $t 3)
                        if (@($a.Pos).Count -ge 1) {
                            $csName = $a.Pos[0]
                            if (-not $conf.Css.Contains($csName)) {
                                $conf.Css[$csName] = @{ Proto = ''; Ip = ''; Port = ''; State = 'ENABLED'; DefaultLb = $null
                                    Binds = (New-Object System.Collections.Generic.List[object])
                                }
                            }
                            $lbArg = $null
                            if (@($a.Pos).Count -gt 1) { $lbArg = $a.Pos[1] } else { $lbArg = Get-OptStr $a.Opts 'lbvserver' }
                            $pol = Get-OptStr $a.Opts 'policyname'
                            if ($pol) {
                                $target = Get-OptStr $a.Opts 'targetlbvserver'
                                if (-not $target) { $target = $lbArg }
                                $prio = Get-OptStr $a.Opts 'priority'
                                $conf.Css[$csName].Binds.Add(@{
                                        Policy = $pol; Priority = [string]$prio; Target = $target
                                        Idx = $conf.Css[$csName].Binds.Count
                                    })
                            }
                            elseif ($lbArg) { $conf.Css[$csName].DefaultLb = $lbArg }
                        }
                    }
                }
            }
        }
        catch {
            Write-Warning ("Could not parse: " + $line.Substring(0, [Math]::Min(80, $line.Length)) + " (" + $_.Exception.Message + ")")
        }
    }
    return $conf
}

# =========================================================================== #
# 2. Graph model
# =========================================================================== #

$COL_CS = 0; $COL_POL = 1; $COL_LB = 2; $COL_SVC = 3; $COL_SRV = 4
$STYLE = @{   # fill, line
    cs  = @('#DAE8FC', '#2F5597')
    pol = @('#FFF2CC', '#BF9000')
    lb  = @('#D5E8D4', '#548235')
    svc = @('#FCE4D6', '#C55A11')
    srv = @('#EDEDED', '#595959')
    gw  = @('#E4DFEC', '#5B3F8C')      # Gateway (VPN) / authentication vservers
    tgt = @('#DDF1EF', '#1F8A84')      # targets: STA, StoreFront, authentication servers
    ext = @('#FFFFFF', '#999999')
}
$COLOR_DOWN = '#C00000'

function Get-Trunc {
    param([string]$Text, [int]$N)
    $s = (($Text -split '\s+') -join ' ').Trim()
    if ($s.Length -le $N) { return $s }
    return $s.Substring(0, $N - 1) + $Ellipsis
}

function Get-RuleLines {
    # Text shown for a CS policy rule. Every HTTP.REQ.HOSTNAME expression is listed IN FULL, one per line
    # ("host = www.a.com", "or host ends with .corp.com" ...); what is left of the rule is shown after them.
    # Rules without a hostname keep the old short form.
    param([string]$Rule)
    $out = New-Object System.Collections.Generic.List[string]
    if (-not $Rule) { return , $out }
    if ($Rule -match '^DOMAIN\s+(.+)$') { $out.Add('host = ' + (Get-Trunc $Matches[1] 80)); return , $out }   # legacy "-domain"
    $rx = 'HTTP\.REQ\.HOSTNAME(?:\.[A-Za-z_]+(?:\([^"()]*\))?)*?\.([A-Za-z_]+)\(\s*(re)?"([^"]*)"\s*\)'
    $found = [regex]::Matches($Rule, $rx, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($found.Count -eq 0) { $out.Add((Get-Trunc $Rule 60)); return , $out }
    $prevEnd = 0
    $first = $true
    foreach ($m in $found) {
        $opName = $m.Groups[1].Value.ToUpperInvariant()
        switch ($opName) {
            'EQ' { $opText = '=' }
            'NE' { $opText = '!=' }
            'CONTAINS' { $opText = 'contains' }
            'NOT_CONTAINS' { $opText = 'does not contain' }
            'STARTSWITH' { $opText = 'starts with' }
            'ENDSWITH' { $opText = 'ends with' }
            'REGEX_MATCH' { $opText = 'matches' }
            default { $opText = '.' + $opName.ToLowerInvariant() }
        }
        $prefix = ''
        if (-not $first) {
            $gap = $Rule.Substring($prevEnd, $m.Index - $prevEnd)
            $hasOr = $gap.Contains('||'); $hasAnd = $gap.Contains('&&')
            if ($hasOr -and -not $hasAnd) { $prefix = 'or ' } elseif ($hasAnd -and -not $hasOr) { $prefix = 'and ' } else { $prefix = '+ ' }
        }
        $out.Add($prefix + 'host ' + $opText + ' ' + (Get-Trunc $m.Groups[3].Value 80))
        $prevEnd = $m.Index + $m.Length
        $first = $false
    }
    # remainder of the rule once the hostname expressions are removed (path / header conditions ...)
    $rest = [regex]::Replace($Rule, $rx, '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    for ($k = 0; $k -lt 8; $k++) {
        $before = $rest
        $rest = [regex]::Replace($rest, '\(\s*\)', '')
        $rest = [regex]::Replace($rest, '\(\s*(&&|\|\|)', '(')
        $rest = [regex]::Replace($rest, '(&&|\|\|)\s*\)', ')')
        $rest = [regex]::Replace($rest, '(&&|\|\|)\s*(&&|\|\|)', '$1')
        $rest = [regex]::Replace($rest, '^\s*(&&|\|\|)\s*', '')
        $rest = [regex]::Replace($rest, '\s*(&&|\|\|)\s*$', '')
        $rest = $rest.Trim()
        if ($rest -eq $before) { break }
    }
    if ($rest -match '\w') { $out.Add('other: ' + (Get-Trunc $rest 60)) }
    return , $out
}

function Get-Endpoint {
    param($D)
    $ip = $D.Ip; $port = $D.Port; $proto = $D.Proto
    if ($ip -and $port -and $port -ne '0') { $ep = "${ip}:${port}" } else { $ep = [string]$ip }
    return ("$proto $ep").Trim()
}

function Add-GNode {
    param([string]$Id, [string]$Kind, [int]$Col, [string]$NodeTitle, [string[]]$Lines = @(), [string]$State = 'ENABLED', [bool]$Dashed = $false)
    if (-not $script:G.Nodes.Contains($Id)) {
        $script:G.Nodes[$Id] = @{ Kind = $Kind; Col = $Col; Title = $NodeTitle; Lines = @($Lines); State = $State; Dashed = $Dashed }
        $script:G.Succ[$Id] = New-Object System.Collections.Generic.List[string]
    }
    return $Id
}

function Add-GEdge {
    param([string]$A, [string]$B, [bool]$Dashed = $false)
    if (-not $script:G.Succ[$A].Contains($B)) {
        $script:G.Succ[$A].Add($B)
        $script:G.Edges.Add(@{ A = $A; B = $B; Dashed = $Dashed })
    }
}

function Add-ServerNode {
    param([string]$Token)
    $info = $script:Conf.Servers[$Token]
    $lines = @()
    $state = 'ENABLED'
    if ($info) {
        if ($info.Ip -and $info.Ip -ne $Token) { $lines += $info.Ip }
        if ($info.Comment) { $lines += (Get-Trunc $info.Comment 34) }
        $state = $info.State
    }
    return (Add-GNode -Id "srv:$Token" -Kind 'srv' -Col $COL_SRV -NodeTitle $Token -Lines $lines -State $state)
}

function Add-BackendNode {
    param([string]$Name)
    $c = $script:Conf
    if ($c.Services.Contains($Name)) {
        $s = $c.Services[$Name]
        $nid = Add-GNode -Id "svc:$Name" -Kind 'svc' -Col $COL_SVC -NodeTitle $Name `
            -Lines @(("Service $($s.Proto) :$($s.Port)").Trim()) -State $s.State
        if ($script:G.Succ[$nid].Count -eq 0) { Add-GEdge $nid (Add-ServerNode $s.Server) }
    }
    elseif ($c.Sgs.Contains($Name)) {
        $sg = $c.Sgs[$Name]
        $sgLines = @(("Service group $($sg.Proto) ($($sg.Members.Count))").Replace('  ', ' '))
        if ($script:LbDetails) {
            $ports = @($sg.Members | ForEach-Object { $_.Port } | Where-Object { $_ } | Select-Object -Unique)
            if ($ports.Count) { $sgLines += ('port: ' + ($ports -join ', ')) }
        }
        $nid = Add-GNode -Id "sg:$Name" -Kind 'svc' -Col $COL_SVC -NodeTitle $Name -Lines $sgLines -State $sg.State
        if ($script:G.Succ[$nid].Count -eq 0) {
            foreach ($m in $sg.Members) {
                $srv = Add-ServerNode $m.Server
                Add-GEdge $nid $srv
                if ($m.Port -and $m.State -ne 'ENABLED') { $script:G.Nodes[$srv].State = $m.State }
            }
        }
    }
    else {
        $nid = Add-GNode -Id "svc:$Name" -Kind 'ext' -Col $COL_SVC -NodeTitle $Name -Lines @('(not defined in file)') -Dashed $true
    }
    return $nid
}

function Add-LbNode {
    param([string]$Name)
    $c = $script:Conf
    if ($c.Lbs.Contains($Name)) {
        $lb = $c.Lbs[$Name]
        $lbLines = @(Get-Endpoint $lb)
        if ($script:LbDetails) {
            $meth = $lb.Method; if (-not $meth) { $meth = 'ROUNDROBIN' }
            $lbLines += "method: $meth"
            if ($lb.Persistence -and $lb.Persistence -ne 'NONE') {
                $pers = "persistence: $($lb.Persistence)"
                if ($lb.Timeout) { $pers += " ($($lb.Timeout) min)" }
                $lbLines += $pers
            }
            if ($lb.Backup) { $lbLines += "backup: $($lb.Backup)" }
        }
        $nid = Add-GNode -Id "lb:$Name" -Kind 'lb' -Col $COL_LB -NodeTitle $Name -Lines $lbLines -State $lb.State
        if ($script:G.Succ[$nid].Count -eq 0) {
            foreach ($m in $lb.Members) { Add-GEdge $nid (Add-BackendNode $m) }
        }
    }
    else {
        $nid = Add-GNode -Id "lb:$Name" -Kind 'ext' -Col $COL_LB -NodeTitle $Name -Lines @('(not defined in file)') -Dashed $true
    }
    return $nid
}

function Add-BackupChain {
    param([string]$Name, [string[]]$Seen = @())
    $lb = $script:Conf.Lbs[$Name]
    if ($lb -and $lb.Backup -and ($Seen -notcontains $lb.Backup)) {
        $dst = Add-LbNode $lb.Backup
        Add-GEdge "lb:$Name" $dst $true
        Add-BackupChain $lb.Backup ($Seen + $Name)
    }
}

function Get-GwPolicyInfo {
    # kind / label / rule / action of a policy bound to a Gateway or authentication vserver
    param([string]$Name)
    $c = $script:Conf
    if ($c.VpnSessPol.ContainsKey($Name)) {
        $p = $c.VpnSessPol[$Name]
        return @{ Kind = 'session'; Label = 'session policy'; Rule = $p.Rule; Action = $p.Action }
    }
    if ($c.AuthPol.ContainsKey($Name)) {
        $p = $c.AuthPol[$Name]
        $t = $p.Type; if (-not $t) { $t = 'advanced' }
        return @{ Kind = 'auth'; Label = "$t authentication policy"; Rule = $p.Rule; Action = $p.Action }
    }
    if ($c.OtherPol.ContainsKey($Name)) {
        $plist = $c.OtherPol[$Name].ToArray()
        $p = $plist[0]
        $lbl = (@($plist | ForEach-Object { $_.Label } | Select-Object -Unique) -join ' / ')
        return @{ Kind = 'other'; Label = $lbl; Rule = $p.Rule; Action = $p.Action; Feature = $p.Feature }
    }
    return @{ Kind = 'other'; Label = 'policy'; Rule = ''; Action = ''; Feature = '' }
}

function Add-PolicyTargets {
    # servers a Gateway / authentication policy leads to: StoreFront (session action) or the authentication server
    param([string]$PolId, $Info, [int]$TargetCol)
    $c = $script:Conf
    if ($Info.Kind -eq 'session' -and $Info.Action -and $c.VpnSessAct.ContainsKey($Info.Action)) {
        $act = $c.VpnSessAct[$Info.Action]
        foreach ($url in @($act.Home, $act.StoreFront)) {
            if (-not $url) { continue }
            $tid = Add-GNode -Id "tgt${TargetCol}:sf:$url" -Kind 'tgt' -Col $TargetCol -NodeTitle 'StoreFront / Web Interface' -Lines @((Get-Trunc $url 80))
            Add-GEdge $PolId $tid
        }
    }
    elseif ($Info.Kind -eq 'other' -and $Info.Action) {
        # action / profile of a responder, rewrite, application firewall, traffic ... policy
        $key = "$($Info.Feature):$($Info.Action)"
        if ($c.OtherAct.ContainsKey($key)) {
            $oa = $c.OtherAct[$key]
            $ttl = (Get-Culture).TextInfo.ToTitleCase($oa.Label)
            $lns = @($Info.Action)
            if ($oa.Type) { $lns += "type: $($oa.Type)" }
            if ($oa.Target) { $lns += ('target: ' + (Get-Trunc $oa.Target 70)) }
            $tid = Add-GNode -Id "tgt${TargetCol}:oact:${key}" -Kind 'tgt' -Col $TargetCol -NodeTitle $ttl -Lines $lns
            Add-GEdge $PolId $tid
        }
        elseif ($Info.Feature -eq 'appfw') {
            $tid = Add-GNode -Id "tgt${TargetCol}:oact:${key}" -Kind 'tgt' -Col $TargetCol -NodeTitle 'Application Firewall Profile' -Lines @($Info.Action)
            Add-GEdge $PolId $tid
        }
    }
    elseif ($Info.Kind -eq 'auth' -and $Info.Action -and $c.AuthAct.ContainsKey($Info.Action)) {
        $aa = $c.AuthAct[$Info.Action]
        if ($aa.Address) {
            $ttl = 'Authentication server'
            if ($aa.Type) { $ttl = $aa.Type.ToUpperInvariant() + ' server' }
            $tid = Add-GNode -Id "tgt${TargetCol}:auth:$($aa.Type):$($aa.Address)" -Kind 'tgt' -Col $TargetCol -NodeTitle $ttl -Lines @((Get-Trunc $aa.Address 80))
            Add-GEdge $PolId $tid
        }
    }
}

function Get-PolicyNodeLines {
    param($Info, [string]$Priority, $Bind = $null)
    $out = @($Info.Label)
    if ($Bind -and $Bind.Type) { $out[0] = "$($Info.Label) ($($Bind.Type))" }
    if ($Info.Rule) { foreach ($rl in (Get-RuleLines $Info.Rule)) { $out += $rl } }
    if ($Info.Action) { $out += "action: $($Info.Action)" }
    if ($Priority) { $out += "prio $Priority" }
    if ($Bind) {
        if ($Bind.Goto) { $out += "goto: $($Bind.Goto)" }
        if ($Bind.Secondary) { $out += 'secondary' }
        if ($Bind.GroupExtraction) { $out += 'group extraction' }
    }
    return , $out
}

function Get-SortedBinds {
    # bindings in priority order (non-numeric priorities last), stable on the original order
    param($Binds)
    return , @($Binds | Sort-Object `
        @{ Expression = { if ($_.Priority -match '^\d+$') { [int64]$_.Priority } else { [int64]1000000000 } } },
        @{ Expression = { $_.Idx } })
}

function Add-AuthVsNode {
    # authentication vserver reached through an authentication profile: vserver > its policies > authentication servers
    param([string]$Name)
    $c = $script:Conf
    if (-not $c.AuthVs.Contains($Name)) {
        return (Add-GNode -Id "authvs:$Name" -Kind 'ext' -Col $COL_LB -NodeTitle $Name -Lines @('(not defined in file)') -Dashed $true)
    }
    $v = $c.AuthVs[$Name]
    $id = Add-GNode -Id "authvs:$Name" -Kind 'gw' -Col $COL_LB -NodeTitle $Name -Lines @('Authentication vserver', (Get-Endpoint $v)) -State $v.State
    if ($script:G.Succ[$id].Count -eq 0) {
        $binds = Get-SortedBinds $v.Binds
        $j = 0
        foreach ($b in $binds) {
            $info = Get-GwPolicyInfo $b.Policy
            $pid2 = Add-GNode -Id "authpol:${Name}:${j}:$($b.Policy)" -Kind 'pol' -Col $COL_SVC -NodeTitle $b.Policy -Lines (Get-PolicyNodeLines $info $b.Priority)
            Add-GEdge $id $pid2
            Add-PolicyTargets $pid2 $info $COL_SRV
            $j++
        }
    }
    return $id
}

function Add-GwNode {
    # Gateway (VPN) vserver > bound policies / STA servers / authentication profile > targets
    param([string]$Name)
    $c = $script:Conf
    $gw = $c.Gws[$Name]
    $gLines = @(Get-Endpoint $gw)
    if ($c.SslVsBinds.ContainsKey($Name)) { $gLines += ('cert: ' + (Get-Trunc ($c.SslVsBinds[$Name] -join ', ') 40)) }
    if ($gw.Theme) { $gLines += "theme: $($gw.Theme)" }
    $gid = Add-GNode -Id "gw:$Name" -Kind 'gw' -Col $COL_CS -NodeTitle $Name -Lines $gLines -State $gw.State
    if ($script:G.Succ[$gid].Count -gt 0) { return $gid }

    $binds = Get-SortedBinds $gw.Binds
    $i = 0
    $staId = $null
    foreach ($b in $binds) {
        if ($b.Kind -eq 'sta') {
            if (-not $staId) {
                $staId = Add-GNode -Id "gwsta:$Name" -Kind 'pol' -Col $COL_POL -NodeTitle 'STA servers' -Lines @('Secure Ticket Authority')
                Add-GEdge $gid $staId
            }
            $tid = Add-GNode -Id "tgt${COL_LB}:sta:$($b.Url)" -Kind 'tgt' -Col $COL_LB -NodeTitle 'STA server' -Lines @((Get-Trunc $b.Url 80))
            Add-GEdge $staId $tid
        }
        else {
            $info = Get-GwPolicyInfo $b.Policy
            $pid2 = Add-GNode -Id "gwpol:${Name}:${i}:$($b.Policy)" -Kind 'pol' -Col $COL_POL -NodeTitle $b.Policy -Lines (Get-PolicyNodeLines $info $b.Priority $b)
            Add-GEdge $gid $pid2
            Add-PolicyTargets $pid2 $info $COL_LB
        }
        $i++
    }
    # profiles / settings linked to the Gateway VIP (TCP / HTTP / SSL / net profile, ciphers, EULA, bookmarks ...)
    $pl = New-Object System.Collections.Generic.List[string]
    foreach ($pk in @($gw.Profiles.Keys)) { $pl.Add("${pk}: $($gw.Profiles[$pk])") }
    if ($c.SslVsProfile.ContainsKey($Name)) { $pl.Add("SSL profile: $($c.SslVsProfile[$Name])") }
    if ($c.SslVsCiphers.ContainsKey($Name)) { $pl.Add('ciphers: ' + (Get-Trunc ($c.SslVsCiphers[$Name] -join ', ') 60)) }
    foreach ($ex in @($gw.Extras)) { $pl.Add((Get-Trunc $ex 70)) }
    if ($pl.Count -gt 0) {
        $prId = Add-GNode -Id "gwprof:$Name" -Kind 'pol' -Col $COL_POL -NodeTitle 'Profiles / settings' -Lines @($pl.ToArray())
        Add-GEdge $gid $prId
    }
    if ($gw.AuthnProfile) {
        $apId = Add-GNode -Id "gwap:$Name" -Kind 'pol' -Col $COL_POL -NodeTitle 'Authentication profile' -Lines @([string]$gw.AuthnProfile)
        Add-GEdge $gid $apId
        $vsName = $c.AuthnProfiles[$gw.AuthnProfile]
        if ($vsName) { Add-GEdge $apId (Add-AuthVsNode $vsName) }
    }
    return $gid
}

function New-Graph {
    param([string[]]$CsFilter, [bool]$IncludeAll, [string[]]$LbFilter, [bool]$SkipCs, [string[]]$GwFilter = @(), [bool]$IncludeAllGw = $false)
    $script:G = @{
        Nodes  = [ordered]@{}
        Succ   = @{}
        Edges  = (New-Object System.Collections.Generic.List[object])
        Attach = @{}          # vserver -> its backup vserver, drawn right below it (vertical arrow)
    }
    $c = $script:Conf

    $csNames = @()
    if (-not $SkipCs) { $csNames = @($c.Css.Keys) }
    foreach ($csName in $csNames) {
        if ($CsFilter -and ($CsFilter -notcontains $csName)) { continue }
        $cs = $c.Css[$csName]
        $cid = Add-GNode -Id "cs:$csName" -Kind 'cs' -Col $COL_CS -NodeTitle $csName -Lines @(Get-Endpoint $cs) -State $cs.State

        $binds = Get-SortedBinds $cs.Binds
        $i = 0
        foreach ($b in $binds) {
            $pol = $c.CsPolicies[$b.Policy]
            $act = $null
            if ($pol -and $pol.Action) { $act = $c.CsActions[$pol.Action] }
            $target = $b.Target
            if (-not $target -and $act) { $target = $act.Target }
            # a bound policy that is neither a CS policy nor routes to an LB vserver (e.g. a rewrite / responder
            # policy bound with -type REQUEST) is not content-switching routing: do not draw it
            if (-not $pol -and -not $target) { continue }
            $lines = @()
            if ($pol -and $pol.Rule) { foreach ($ruleLine in (Get-RuleLines $pol.Rule)) { $lines += $ruleLine } }
            if ($pol -and $pol.Action) { $lines += "action: $($pol.Action)" }
            if ($b.Priority) { $lines += "prio $($b.Priority)" }
            $pid2 = Add-GNode -Id "pol:${csName}:${i}:$($b.Policy)" -Kind 'pol' -Col $COL_POL -NodeTitle $b.Policy -Lines $lines
            Add-GEdge $cid $pid2
            if ($target) {
                Add-GEdge $pid2 (Add-LbNode $target)
                Add-BackupChain $target
            }
            $i++
        }
        if ($cs.DefaultLb) {
            $did = Add-GNode -Id "pol:${csName}:default" -Kind 'pol' -Col $COL_POL -NodeTitle '(default target)'
            Add-GEdge $cid $did
            Add-GEdge $did (Add-LbNode $cs.DefaultLb)
            Add-BackupChain $cs.DefaultLb
        }
    }

    # load balancers requested directly (-LbVserver)
    foreach ($name in $LbFilter) {
        [void](Add-LbNode $name)
        Add-BackupChain $name
    }

    # Gateway (VPN) vservers requested (-GwVserver / -GwOnly)
    $gwNames = @($GwFilter)
    if ($IncludeAllGw) { $gwNames = @($c.Gws.Keys) }
    foreach ($name in $gwNames) { [void](Add-GwNode $name) }

    if ($IncludeAll) {
        foreach ($name in @($c.Lbs.Keys)) {
            if (-not $script:G.Nodes.Contains("lb:$name")) {
                [void](Add-LbNode $name)
                Add-BackupChain $name
            }
        }
    }
    Expand-Graph
}

function Expand-Graph {
    # Turn the graph into a FOREST so that orthogonal arrows never have to cross:
    #  - a service group / server / target reached from several parents is drawn once per parent;
    #  - a load balancer reached through policies of SEVERAL CS vservers is drawn once per CS vserver
    #    (policies of one CS vserver pointing at the same LB keep a single fan-in);
    #  - a backup vserver is drawn right below its primary (vertical arrow) when nothing else points at it,
    #    otherwise the backup is written as text on the primary.
    $nodes = $script:G.Nodes
    $edges = New-Object System.Collections.Generic.List[object]
    $backups = New-Object System.Collections.Generic.List[object]
    foreach ($e in $script:G.Edges) {
        if ($nodes[$e.A].Col -eq $nodes[$e.B].Col) { $backups.Add($e) }
        else { $edges.Add(@{ A = $e.A; B = $e.B; Dashed = $e.Dashed; Pos = $edges.Count }) }
    }
    # incoming / outgoing edge lists per node, kept in $edges order (Pos):
    # one dictionary lookup replaces the "scan the whole edge list" done for every node below
    $inE = @{}
    $outE = @{}
    foreach ($e in $edges) {
        if (-not $outE.ContainsKey($e.A)) { $outE[$e.A] = New-Object System.Collections.Generic.List[object] }
        [void]$outE[$e.A].Add($e)
        if (-not $inE.ContainsKey($e.B)) { $inE[$e.B] = New-Object System.Collections.Generic.List[object] }
        [void]$inE[$e.B].Add($e)
    }
    $clones = @{}
    for ($col = 1; $col -le 4; $col++) {
        $ids = @($nodes.Keys | Where-Object { $nodes[$_].Col -eq $col })
        foreach ($b in $ids) {
            if (-not $inE.ContainsKey($b)) { continue }
            $incoming = $inE[$b]
            if ($incoming.Count -le 1) { continue }
            $parts = New-Object System.Collections.Generic.List[object]
            if ($col -eq $COL_LB) {
                $groups = [ordered]@{}
                foreach ($e in $incoming) {
                    $root = $e.A
                    $up = $inE[$e.A]
                    if ($up -and $up.Count -gt 0) { $root = $up[0].A }
                    if (-not $groups.Contains($root)) { $groups[$root] = New-Object System.Collections.Generic.List[object] }
                    $groups[$root].Add($e)
                }
                foreach ($g in $groups.Values) { $parts.Add($g) }
            }
            else {
                foreach ($e in $incoming) {
                    $one = New-Object System.Collections.Generic.List[object]
                    $one.Add($e)
                    $parts.Add($one)
                }
            }
            for ($k = 1; $k -lt $parts.Count; $k++) {
                $num = 2
                if ($clones.ContainsKey($b)) { $num = $clones[$b].Count + 2 }
                $cid = "${b}#$num"
                $src = $nodes[$b]
                $nodes[$cid] = @{ Kind = $src.Kind; Col = $src.Col; Title = $src.Title; Lines = @($src.Lines); State = $src.State; Dashed = $src.Dashed }
                if (-not $clones.ContainsKey($b)) { $clones[$b] = New-Object System.Collections.Generic.List[string] }
                $clones[$b].Add($cid)
                if (-not $inE.ContainsKey($cid)) { $inE[$cid] = New-Object System.Collections.Generic.List[object] }
                if (-not $outE.ContainsKey($cid)) { $outE[$cid] = New-Object System.Collections.Generic.List[object] }
                foreach ($e in $parts[$k]) {
                    $list = $inE[$e.B]
                    for ($ri = 0; $ri -lt $list.Count; $ri++) { if ([object]::ReferenceEquals($list[$ri], $e)) { $list.RemoveAt($ri); break } }
                    $e.B = $cid
                    $i = $inE[$cid].Count
                    while ($i -gt 0 -and $inE[$cid][$i - 1].Pos -gt $e.Pos) { $i-- }
                    $inE[$cid].Insert($i, $e)
                }
                foreach ($oe in $outE[$b]) {
                    $ne = @{ A = $cid; B = $oe.B; Dashed = $oe.Dashed; Pos = $edges.Count }
                    $edges.Add($ne)
                    [void]$outE[$cid].Add($ne)
                    if (-not $inE.ContainsKey($ne.B)) { $inE[$ne.B] = New-Object System.Collections.Generic.List[object] }
                    [void]$inE[$ne.B].Add($ne)
                }
            }
        }
    }

    $attach = @{}
    $attached = New-Object 'System.Collections.Generic.HashSet[string]'
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($be in $backups) {
        $a = $be.A; $b = $be.B
        $bin = $inE[$b]
        $hasIn = ($null -ne $bin -and $bin.Count -gt 0)
        $x = $b; $cycle = ($x -eq $a)
        while (-not $cycle -and $attach.ContainsKey($x)) { $x = $attach[$x]; if ($x -eq $a) { $cycle = $true } }
        if (-not $hasIn -and -not $attached.Contains($b) -and $a -ne $b -and -not $attach.ContainsKey($a) -and -not $cycle) {
            $attach[$a] = $b
            [void]$attached.Add($b)
            $kept.Add(@{ A = $a; B = $b; Dashed = $true })
        }
        else {
            $tx = 'backup: ' + $nodes[$b].Title
            if (@($nodes[$a].Lines) -notcontains $tx) { $nodes[$a].Lines = @($nodes[$a].Lines) + $tx }
        }
    }
    foreach ($be in $kept) {                           # copies of a vserver whose backup arrow is drawn once: say it in text
        if (-not $clones.ContainsKey($be.A)) { continue }
        $tx = 'backup: ' + $nodes[$be.B].Title
        foreach ($cid in $clones[$be.A]) { if (@($nodes[$cid].Lines) -notcontains $tx) { $nodes[$cid].Lines = @($nodes[$cid].Lines) + $tx } }
    }

    $script:G.Edges = New-Object System.Collections.Generic.List[object]
    foreach ($id in @($nodes.Keys)) { $script:G.Succ[$id] = New-Object System.Collections.Generic.List[string] }
    foreach ($e in $edges) { $script:G.Edges.Add($e); $script:G.Succ[$e.A].Add($e.B) }
    foreach ($e in $kept) { $script:G.Edges.Add($e); $script:G.Succ[$e.A].Add($e.B) }
    $script:G.Attach = $attach
}

# =========================================================================== #
# 3. Layout (inches)
# =========================================================================== #

$COL_W = @(2.3, 3.0, 2.3, 2.3, 2.1)
$COL_GAP = 0.9
$V_GAP = 0.22
$MARGIN = 0.6
$HEADER_H = 1.2
$TITLE_PT = 10
$SUB_PT = 8

$PORT_GAP = 0.14          # minimum distance between two arrows on the same side of a box (inches)

function Get-NodeHeight {
    param($N)
    return 0.30 + 0.17 * @($N.Lines).Count
}

function Initialize-Degrees {
    # a box with many arrows on one side grows so that every arrow has its own point of attachment
    $script:DegH = @{}
    $in = @{}; $out = @{}
    foreach ($e in $script:G.Edges) {
        if ($script:G.Nodes[$e.A].Col -eq $script:G.Nodes[$e.B].Col) { continue }
        $out[$e.A] = 1 + [int]$out[$e.A]
        $in[$e.B] = 1 + [int]$in[$e.B]
    }
    foreach ($id in @($script:G.Nodes.Keys)) {
        $d = [Math]::Max([int]$in[$id], [int]$out[$id])
        $script:DegH[$id] = [Math]::Min(4.0, $PORT_GAP * ($d + 1))
    }
}

function Get-NodeH {
    param([string]$Id)
    $text = Get-NodeHeight $script:G.Nodes[$Id]
    if ($script:DegH.ContainsKey($Id) -and $script:DegH[$Id] -gt $text) { return $script:DegH[$Id] }
    return $text
}

function Get-EdgePorts {
    # y of the point where each arrow leaves its source (right side) and enters its target (left side);
    # the arrows of one side are spread evenly and ordered like the boxes they connect to (no crossing)
    param($Boxes)
    $edges = $script:G.Edges; $nodes = $script:G.Nodes
    $cnt = $edges.Count
    $ya = New-Object 'double[]' $cnt
    $yb = New-Object 'double[]' $cnt
    $outL = @{}; $inL = @{}
    for ($i = 0; $i -lt $cnt; $i++) {
        $e = $edges[$i]
        if ($nodes[$e.A].Col -eq $nodes[$e.B].Col) { continue }
        if (-not $outL.ContainsKey($e.A)) { $outL[$e.A] = New-Object System.Collections.Generic.List[int] }
        $outL[$e.A].Add($i)
        if (-not $inL.ContainsKey($e.B)) { $inL[$e.B] = New-Object System.Collections.Generic.List[int] }
        $inL[$e.B].Add($i)
    }
    foreach ($id in @($outL.Keys)) {
        $bx = $Boxes[$id]
        $sorted = @($outL[$id] | Sort-Object { $t = $Boxes[$edges[$_].B]; $t.Y + $t.H / 2 }, { $_ })
        for ($r = 0; $r -lt $sorted.Count; $r++) { $ya[$sorted[$r]] = $bx.Y + $bx.H * ($r + 1) / ($sorted.Count + 1) }
    }
    foreach ($id in @($inL.Keys)) {
        $bx = $Boxes[$id]
        $sorted = @($inL[$id] | Sort-Object { $t = $Boxes[$edges[$_].A]; $t.Y + $t.H / 2 }, { $_ })
        for ($r = 0; $r -lt $sorted.Count; $r++) { $yb[$sorted[$r]] = $bx.Y + $bx.H * ($r + 1) / ($sorted.Count + 1) }
    }
    return @{ Ya = $ya; Yb = $yb }
}

function Get-ChannelTracks {
    # Orthogonal routing between two columns: an arrow is  ->  (port) --- track --- (port) ->  with its own vertical
    # track. Two arrows would cross if the track of one lay on the wrong side of the other's horizontal part, so
    # for every pair of overlapping arrows an order constraint "this track left of that one" is derived; tracks are
    # then assigned in topological order (a track is shared only by arrows whose vertical parts do not overlap).
    param($Ports)
    $edges = $script:G.Edges; $nodes = $script:G.Nodes
    $eps = 1e-6
    $trackOf = New-Object 'int[]' $edges.Count
    for ($i = 0; $i -lt $edges.Count; $i++) { $trackOf[$i] = -1 }
    $nTracks = @(0, 0, 0, 0, 0)
    $spacing = @(0.1, 0.1, 0.1, 0.1, 0.1)
    $byChan = @{}
    for ($i = 0; $i -lt $edges.Count; $i++) {
        $e = $edges[$i]
        $ca = $nodes[$e.A].Col
        if ($ca -eq $nodes[$e.B].Col) { continue }
        if ([Math]::Abs($Ports.Ya[$i] - $Ports.Yb[$i]) -lt $eps) { continue }           # straight arrow: no track needed
        if (-not $byChan.ContainsKey($ca)) { $byChan[$ca] = New-Object System.Collections.Generic.List[int] }
        $byChan[$ca].Add($i)
    }
    foreach ($ch in @($byChan.Keys)) {
        $lo = @{}; $hi = @{}
        foreach ($i in $byChan[$ch]) { $lo[$i] = [Math]::Min($Ports.Ya[$i], $Ports.Yb[$i]); $hi[$i] = [Math]::Max($Ports.Ya[$i], $Ports.Yb[$i]) }
        $ids = @($byChan[$ch] | Sort-Object { $lo[$_] }, { $_ })
        $preds = @{}
        foreach ($i in $ids) { $preds[$i] = New-Object 'System.Collections.Generic.HashSet[int]' }
        for ($p = 0; $p -lt $ids.Count; $p++) {
            $i = $ids[$p]
            for ($q = $p + 1; $q -lt $ids.Count; $q++) {
                $j = $ids[$q]
                if ($lo[$j] -gt $hi[$i] + $eps) { break }                              # sorted: nothing further overlaps i
                # "u is left of v"  ==>  preds[v] contains u
                if ($Ports.Ya[$j] -gt $lo[$i] + $eps -and $Ports.Ya[$j] -lt $hi[$i] - $eps) { [void]$preds[$i].Add($j) }
                if ($Ports.Ya[$i] -gt $lo[$j] + $eps -and $Ports.Ya[$i] -lt $hi[$j] - $eps) { [void]$preds[$j].Add($i) }
                if ($Ports.Yb[$j] -gt $lo[$i] + $eps -and $Ports.Yb[$j] -lt $hi[$i] - $eps) { [void]$preds[$j].Add($i) }
                if ($Ports.Yb[$i] -gt $lo[$j] + $eps -and $Ports.Yb[$i] -lt $hi[$j] - $eps) { [void]$preds[$i].Add($j) }
                if ([Math]::Abs($Ports.Ya[$j] - $Ports.Yb[$i]) -lt $eps) { [void]$preds[$i].Add($j) }       # collinear parts
                if ([Math]::Abs($Ports.Ya[$i] - $Ports.Yb[$j]) -lt $eps) { [void]$preds[$j].Add($i) }
            }
        }
        $tr = @{}
        $onTrack = @{}
        $done = New-Object 'System.Collections.Generic.HashSet[int]'
        $pending = New-Object System.Collections.Generic.List[int]
        foreach ($i in $ids) { $pending.Add($i) }
        $tmax = -1
        while ($pending.Count -gt 0) {
            $pick = -1
            for ($k = 0; $k -lt $pending.Count; $k++) {
                $ready = $true
                foreach ($pr in $preds[$pending[$k]]) { if (-not $done.Contains($pr)) { $ready = $false; break } }
                if ($ready) { $pick = $k; break }
            }
            if ($pick -lt 0) { $pick = 0 }                                             # cyclic constraints: a crossing is unavoidable
            $i = $pending[$pick]
            $pending.RemoveAt($pick)
            $tt = 0
            foreach ($pr in $preds[$i]) { if ($done.Contains($pr) -and ($tr[$pr] + 1) -gt $tt) { $tt = $tr[$pr] + 1 } }
            while ($true) {
                $clash = $false
                if ($onTrack.ContainsKey($tt)) {
                    foreach ($f in $onTrack[$tt]) { if ($lo[$f] -lt $hi[$i] - $eps -and $lo[$i] -lt $hi[$f] - $eps) { $clash = $true; break } }
                }
                if (-not $clash) { break }
                $tt++
            }
            $tr[$i] = $tt
            [void]$done.Add($i)
            if (-not $onTrack.ContainsKey($tt)) { $onTrack[$tt] = New-Object System.Collections.Generic.List[int] }
            $onTrack[$tt].Add($i)
            if ($tt -gt $tmax) { $tmax = $tt }
            $trackOf[$i] = $tt
        }
        $nTracks[$ch] = $tmax + 1
        if ($nTracks[$ch] -gt 10) { $spacing[$ch] = [Math]::Max(0.03, 1.0 / $nTracks[$ch]) }
    }
    return @{ Track = $trackOf; T = $nTracks; Spacing = $spacing }
}

function Get-Routes {
    # polyline (top-down inches) of every arrow, in the order of $script:G.Edges
    param($Pos, $Ports, $Tracks)
    $edges = $script:G.Edges; $nodes = $script:G.Nodes
    $routes = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $edges.Count; $i++) {
        $e = $edges[$i]
        $a = $Pos[$e.A]; $b = $Pos[$e.B]
        $pts = New-Object System.Collections.Generic.List[object]
        if ($nodes[$e.A].Col -eq $nodes[$e.B].Col) {                   # backup vserver: straight vertical to its neighbour
            $cx = $a.X + $a.W / 2
            if ($b.Y -ge $a.Y) { $pts.Add(@($cx, ($a.Y + $a.H))); $pts.Add(@($cx, $b.Y)) }
            else { $pts.Add(@($cx, $a.Y)); $pts.Add(@($cx, ($b.Y + $b.H))) }
        }
        else {
            $x1 = $a.X + $a.W; $x2 = $b.X
            $y1 = $Ports.Ya[$i]; $y2 = $Ports.Yb[$i]
            $trk = $Tracks.Track[$i]
            if ($trk -lt 0) { $pts.Add(@($x1, $y1)); $pts.Add(@($x2, $y1)) }
            else {
                $ch = $nodes[$e.A].Col
                $sp = $Tracks.Spacing[$ch]
                $xt = $x1 + (($x2 - $x1) - $sp * ($Tracks.T[$ch] - 1)) / 2 + $sp * $trk
                $pts.Add(@($x1, $y1)); $pts.Add(@($xt, $y1)); $pts.Add(@($xt, $y2)); $pts.Add(@($x2, $y2))
            }
        }
        $routes.Add(@{ Pts = $pts; Dashed = [bool]$e.Dashed })
    }
    return , $routes
}

function Build-OwnedTree {
    # spanning tree LB vserver > service / group > server: a node belongs to the FIRST parent that reaches it
    # (a server shared by two groups is placed once, the second arrow is simply drawn across)
    param([string]$Id)
    foreach ($k in $script:G.Succ[$Id]) {
        if ($script:G.Nodes[$k].Col -ne ($script:G.Nodes[$Id].Col + 1)) { continue }     # skips backup-vserver links
        if ($script:AOwned.Contains($k)) { continue }
        [void]$script:AOwned.Add($k)
        $script:AKids[$Id].Add($k)
        Build-OwnedTree $k
    }
}

function Get-BandHeight {
    # height of the vertical band a node needs: its own height or the stack of its children, whichever is larger
    param([string]$Id)
    $blk = 0.0
    $n = $script:AKids[$Id].Count
    if ($n -gt 0) {
        foreach ($k in $script:AKids[$Id]) { $blk += (Get-BandHeight $k) + $V_GAP }
        $blk -= $V_GAP
    }
    $script:ABlk[$Id] = $blk
    $band = [Math]::Max($script:AEff[$Id], $blk)
    $script:ABand[$Id] = $band
    return $band
}

function Set-BandPosition {
    # stack the children (centred) inside the band, then put the node at the average of their centres: a single
    # child ends up at exactly the node's height (horizontal arrow), several children are balanced around it.
    # The node stays inside its band so that the policies stacked around an LB vserver never reach a neighbour.
    param([string]$Id, [double]$Top)
    $band = $script:ABand[$Id]
    $center = $Top + $band / 2
    $n = $script:AKids[$Id].Count
    if ($n -gt 0) {
        $y = $Top + ($band - $script:ABlk[$Id]) / 2
        $sum = 0.0
        foreach ($k in $script:AKids[$Id]) { Set-BandPosition $k $y; $sum += $script:AC[$k]; $y += $script:ABand[$k] + $V_GAP }
        $mean = $sum / $n
        $lo = $Top + $script:AEff[$Id] / 2
        $hi = $Top + $band - $script:AEff[$Id] / 2
        $center = [Math]::Min([Math]::Max($mean, $lo), $hi)
    }
    $script:AC[$Id] = $center
}

function Set-AlignedY {
    # Layout: every arrow between neighbouring columns is horizontal when the node has a single child / parent
    # (equal vertical centres): CS policy > LB vserver > service / group > server. A node with several children
    # is centred on them; policies that share one LB vserver are stacked around it (the LB's band is made tall
    # enough for them). Fills $script:Y (top of each node).
    param([string[]]$Keys)
    $nodes = $script:G.Nodes
    $hgt = @{}
    $script:AEff = @{}
    $order = @{}
    $idx = 0
    foreach ($id in $Keys) { $hgt[$id] = Get-NodeH $id; $script:AEff[$id] = $hgt[$id]; $order[$id] = $idx; $idx++ }

    # policies pointing at each LB vserver, in CS / priority order (= edge order)
    $incoming = @{}
    foreach ($e in $script:G.Edges) {
        if ($nodes[$e.A].Col -eq $COL_POL -and $nodes[$e.B].Col -eq $COL_LB) {
            if (-not $incoming.ContainsKey($e.B)) { $incoming[$e.B] = New-Object System.Collections.Generic.List[string] }
            $incoming[$e.B].Add($e.A)
        }
    }
    $blockH = @{}
    foreach ($lb in @($incoming.Keys)) {
        $b = 0.0
        foreach ($p in $incoming[$lb]) { $b += $hgt[$p] + $V_GAP }
        $b -= $V_GAP
        $blockH[$lb] = $b
        if ($b -gt $script:AEff[$lb]) { $script:AEff[$lb] = $b }      # the LB's row must hold its policies
    }

    # 1. right part (LB vservers > services > servers) laid out as bands: every LB vserver is the root of a band
    $script:AC = @{}
    $script:AKids = @{}; $script:ABand = @{}; $script:ABlk = @{}
    $script:AOwned = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($id in $Keys) { $script:AKids[$id] = New-Object System.Collections.Generic.List[string] }
    # rows follow the order of the policies that point at them; a backup vserver sits right below its primary
    $rootIds = @($Keys | Where-Object { $nodes[$_].Col -eq $COL_LB })
    $rkey = @{}
    foreach ($r in $rootIds) { $rkey[$r] = 1000000 + $order[$r] }
    foreach ($e in $script:G.Edges) {
        if ($nodes[$e.B].Col -eq $COL_LB -and $nodes[$e.A].Col -eq $COL_POL -and $order[$e.A] -lt $rkey[$e.B]) { $rkey[$e.B] = $order[$e.A] }
    }
    $attachedSet = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($v in $script:G.Attach.Values) { [void]$attachedSet.Add([string]$v) }
    $roots = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($rootIds | Sort-Object { $rkey[$_] }, { $order[$_] })) {
        if ($attachedSet.Contains($r)) { continue }
        $x = $r
        while ($true) {
            $roots.Add($x)
            if ($script:G.Attach.ContainsKey($x)) { $x = $script:G.Attach[$x] } else { break }
        }
    }
    foreach ($r in $roots) { [void]$script:AOwned.Add($r) }
    foreach ($r in $roots) { Build-OwnedTree $r }
    $cursor = 0.0
    foreach ($r in $roots) {
        $null = Get-BandHeight $r
        Set-BandPosition $r $cursor
        $cursor += $script:ABand[$r] + $V_GAP
    }
    foreach ($id in $Keys) {                       # services / servers nobody owns (should not happen): below, in order
        $c2 = $nodes[$id].Col
        if (($c2 -eq $COL_SVC -or $c2 -eq $COL_SRV) -and -not $script:AC.ContainsKey($id)) {
            $script:AC[$id] = $cursor + $hgt[$id] / 2; $cursor += $hgt[$id] + $V_GAP
        }
    }

    # 2. policies take the level of their LB vserver (one policy: exactly the same centre)
    foreach ($lb in @($incoming.Keys)) {
        $c = $script:AC[$lb]
        $list = $incoming[$lb]
        if ($list.Count -eq 1) { $script:AC[$list[0]] = $c }
        else {
            $top = $c - $blockH[$lb] / 2
            foreach ($p in $list) { $script:AC[$p] = $top + $hgt[$p] / 2; $top += $hgt[$p] + $V_GAP }
        }
    }

    # anything still unplaced (policy without LB, CS vserver without policy) goes below, in order
    $tail = 0.0
    foreach ($id in @($script:AC.Keys)) { $bt = $script:AC[$id] + $script:AEff[$id] / 2; if ($bt -gt $tail) { $tail = $bt } }
    $tail += $V_GAP
    foreach ($id in $Keys) {
        if ($nodes[$id].Col -eq $COL_POL -and -not $script:AC.ContainsKey($id)) {
            $script:AC[$id] = $tail + $hgt[$id] / 2; $tail += $hgt[$id] + $V_GAP
        }
    }

    # 3. CS vservers: centred on their policies
    foreach ($id in $Keys) {
        if ($nodes[$id].Col -ne $COL_CS) { continue }
        $kids = @($script:G.Succ[$id] | Where-Object { $script:AC.ContainsKey($_) })
        if ($kids.Count -gt 0) {
            $sum = 0.0
            foreach ($k in $kids) { $sum += $script:AC[$k] }
            $script:AC[$id] = $sum / $kids.Count
        }
        else { $script:AC[$id] = $tail + $hgt[$id] / 2; $tail += $hgt[$id] + $V_GAP }
    }
    foreach ($id in $Keys) {                                       # safety net: every node gets a place
        if (-not $script:AC.ContainsKey($id)) { $script:AC[$id] = $tail + $hgt[$id] / 2; $tail += $hgt[$id] + $V_GAP }
    }
    foreach ($col in @($COL_CS, $COL_POL)) {                       # CS vservers / policies must not overlap
        $ids = @($Keys | Where-Object { $nodes[$_].Col -eq $col } | Sort-Object { $script:AC[$_] }, { $order[$_] })
        $prevBottom = -1e9
        foreach ($id in $ids) {
            $minC = $prevBottom + $V_GAP + $hgt[$id] / 2
            if ($script:AC[$id] -lt $minC) { $script:AC[$id] = $minC }
            $prevBottom = $script:AC[$id] + $hgt[$id] / 2
        }
    }

    # centres -> tops, shifted so that the highest node starts at 0
    $minTop = 1e9
    foreach ($id in $Keys) { $t = $script:AC[$id] - $hgt[$id] / 2; if ($t -lt $minTop) { $minTop = $t } }
    foreach ($id in $Keys) { $script:Y[$id] = $script:AC[$id] - $hgt[$id] / 2 - $minTop }
}

function Get-Layout {
    $keys = @($script:G.Nodes.Keys)
    # only the columns that really contain nodes are laid out (LB-only diagrams have no CS / policy columns)
    $usedCols = @()
    for ($ci = 0; $ci -lt 5; $ci++) {
        foreach ($nodeId in $keys) { if ($script:G.Nodes[$nodeId].Col -eq $ci) { $usedCols += $ci; break } }
    }
    $kindsPresent = @($script:G.Nodes.Values | ForEach-Object { $_.Kind } | Select-Object -Unique)
    $colW = @($COL_W)
    $longest = @(0, 0, 0, 0, 0)
    foreach ($nodeId in $keys) {                       # policy / target boxes carry long text (rules, URLs): widen their column
        $nd = $script:G.Nodes[$nodeId]
        if ($nd.Kind -ne 'pol' -and $nd.Kind -ne 'tgt') { continue }
        foreach ($txt in (@($nd.Title) + @($nd.Lines))) { if ($txt.Length -gt $longest[$nd.Col]) { $longest[$nd.Col] = $txt.Length } }
    }
    for ($ci = 0; $ci -lt 5; $ci++) {
        $wantW = [Math]::Min(6.5, $longest[$ci] * 0.058 + 0.35)       # ~8 pt text: 0.058 in per character
        if ($longest[$ci] -gt 0 -and $wantW -gt $colW[$ci]) { $colW[$ci] = $wantW }
    }
    Initialize-Degrees
    $script:Y = @{}
    Set-AlignedY $keys                  # policy > LB > service > server arrows horizontal wherever the graph allows

    $boxes = @{}
    foreach ($id in $keys) { $boxes[$id] = @{ Y = $HEADER_H + $script:Y[$id]; H = (Get-NodeH $id) } }
    $ports = Get-EdgePorts $boxes
    $tracks = Get-ChannelTracks $ports

    # the gap between two columns holds the vertical tracks of its arrows: it grows with their number
    $xs = @(0.0, 0.0, 0.0, 0.0, 0.0)
    $gaps = @($COL_GAP, $COL_GAP, $COL_GAP, $COL_GAP, $COL_GAP)
    for ($ci = 0; $ci -lt 4; $ci++) {
        if ($tracks.T[$ci] -gt 0) {
            $need = 0.3 + $tracks.Spacing[$ci] * ($tracks.T[$ci] - 1)
            if ($need -gt $gaps[$ci]) { $gaps[$ci] = $need }
        }
    }
    $acc = $MARGIN
    foreach ($ci in $usedCols) { $xs[$ci] = $acc; $acc += $colW[$ci] + $gaps[$ci] }
    $minW = $MARGIN + 6.5 + $MARGIN                                       # room for the title
    $pageW = [Math]::Max(($acc - $gaps[$usedCols[-1]] + $MARGIN), $minW)

    $maxBottom = 1.0
    foreach ($id in $keys) {
        $bt = $boxes[$id].Y - $HEADER_H + $boxes[$id].H
        if ($bt -gt $maxBottom) { $maxBottom = $bt }
    }
    $pageH = $HEADER_H + $maxBottom + $MARGIN
    $pos = @{}
    foreach ($id in $keys) {
        $n = $script:G.Nodes[$id]
        $pos[$id] = @{ X = $xs[$n.Col]; Y = $boxes[$id].Y; W = $colW[$n.Col]; H = $boxes[$id].H }
    }
    $routes = Get-Routes $pos $ports $tracks
    return @{ Pos = $pos; PageW = $pageW; PageH = $pageH; Xs = $xs; ColW = $colW; Used = $usedCols; Kinds = $kindsPresent; Routes = $routes }
}

# =========================================================================== #
# 4. VSDX writer
#    The package skeleton (document.xml, styles, fonts, masters, window, doc
#    properties) is a Visio-authored template embedded below; only the page
#    content (pages.xml / page1.xml) is generated.
# =========================================================================== #

$NS = 'http://schemas.microsoft.com/office/visio/2012/main'
$NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$INCH_PER_PT = 1.0 / 72.0
$SHAPE_STYLE = 'LineStyle="3" FillStyle="3" TextStyle="3"'    # style 3 = "Normal" in the template

$TemplateB64 = @'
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
OlkbSricvaGEY1kc6valbI7C0edSKwqHvwlezvKIGU7vO7e9n4xP2gkfyl5yEXkSl00AqcYxPtr3qKV8j2BuOSrvQ6bn/Y9mxv9o
ZvyP5ofyP/LpY3ABy/4gr3vlhDIdrnyKmQ4PknSmw4aVz6nuiLQ8/a+vqSqRra9EVlS70xKLkP8qDrOB7H5WS//YmvB/Kh+5Wts5
yTsneeck75zknZP8VidZ35HAgoz6DgVmQ98vel3dMvdAUaWMorLVymZBtTLaRK4qGZMcrHoZi4Nmq5ix5ZWqmRFQrqoZQaDVzbgB
/e5VzriJXVc7Y3FrueoZ3Rmk+hk7qEgVNNpcrhoaG3i2KhrrLJ8rQ+nybJU0JgpotTTVXK6K0iyqojR1qijNoipKajT5ckZy1Nma
NgomlczR7eXq7lDhczWGh1ddqoHFHSOFdoXAoc6cU8VWdIO5uivSy0jVXikx6WpNTIDlqk38TZh2KqHKaU9uP3U8o1DBuk4vRKjr
NEPMw8mlG2KrlUo7zFaPIZmGCH8u4xDrIZ95iG0FmYGIOjb5TERqwQtsdDYzUX3jktMUNfEFL/RU+niTN3XNdeYWH5cia0sm50MP
Rib0YGRCD8Z2vKu7Ozu5PPnSufjpk9YrOxpO3FJxBipQgaM/QLwCH9j7hC3wtlXRC5xDEcSgGdBYBg3faJcVYQ6aYaMeioIeBfPe
gKcoBEJxKSIhBSxEQESLa7gplyI8UsCqiJIUcGLBkqLO/kzMhNZdyuAGLUMb91UYSCkeIpH6VNzfRoyacRecuSj8QunSXIWuNse6
dkub5WwDW4hX96IGCK3yVSOlcjIMKlX9KoGp4ksKJ1UB661CvjJYj0uqFtZjkyqIN2Pb4HxhxbgbMOkvB1K0uwGPvr7MFvfqwzeY
fqYIuFiBS4XBxSz5YmHsxiQVDWs2myok1uTY1ING64o1uXKFxoVcu8/m+B6fzbFBigZ9sc6XaTcbjVq9uChcgpGF4RISKw6XQHcF
dKpInAbmCsXleeLF4ivcn4wiUXcobR2IBpiIVv9rcaZ8eSsWEPr/DT7R92ZlDEqD7R1DUe9R61hsjOn6x414MzWRJGc8xWT45nYP
v7rdw69t9/Dr2z38xnYPv7ndw29t9/D3t3v47e0c/vt+WMLOMu8s884y7yzzzjLvLPPOMr+XZValb7RW6RurkBidwkFAtreC5MNk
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
b20ueG1sUEsFBgAAAAALAAsA8QIAACsjAAAAAA==
'@

function Format-Num {
    param([double]$X)
    return $X.ToString('0.000000', $Inv)
}

function Format-Xml {
    param([string]$S)
    return [System.Security.SecurityElement]::Escape($S)
}

$CellCache = @{}                             # New-Cell is pure: cache its XML by (N, V, F)

function New-Cell {
    param([string]$N, $V, [string]$F)
    $key = "$N|$V|$F"
    $cached = $CellCache[$key]
    if ($cached) { return $cached }
    $fa = ''
    if ($F) { $fa = ' F="' + (Format-Xml $F) + '"' }
    $cached = '<Cell N="' + $N + '" V="' + (Format-Xml ([string]$V)) + '"' + $fa + '/>'
    $CellCache[$key] = $cached
    return $cached
}

function Get-RectGeometry {
    param([double]$W, [double]$H, [int]$NoFill = 0, [int]$NoLine = 0)
    $ws = Format-Num $W; $hs = Format-Num $H
    return '<Section N="Geometry" IX="0">' +
    (New-Cell NoFill $NoFill) + (New-Cell NoLine $NoLine) + (New-Cell NoShow 0) + (New-Cell NoSnap 0) + (New-Cell NoQuickDrag 0) +
    '<Row T="MoveTo" IX="1">' + (New-Cell X 0) + (New-Cell Y 0) + '</Row>' +
    '<Row T="LineTo" IX="2">' + (New-Cell X $ws 'Width') + (New-Cell Y 0) + '</Row>' +
    '<Row T="LineTo" IX="3">' + (New-Cell X $ws 'Width') + (New-Cell Y $hs 'Height') + '</Row>' +
    '<Row T="LineTo" IX="4">' + (New-Cell X 0) + (New-Cell Y $hs 'Height') + '</Row>' +
    '<Row T="LineTo" IX="5">' + (New-Cell X 0) + (New-Cell Y 0) + '</Row>' +
    '</Section>'
}

$CharRowCache = @{}                          # New-CharRow / New-ParaRow are pure too: cache their XML

function New-CharRow {
    # complete Character row, like Visio writes it (Visio does NOT inherit cells missing from a local row:
    # they become 0 -> font scale 0 / overlapping glyphs)
    param([int]$Ix, [string]$Color, [int]$Style, [double]$SizeIn)
    $key = "$Ix|$Color|$Style|$SizeIn"
    $cached = $CharRowCache[$key]
    if ($cached) { return $cached }
    $cached = "<Row IX=`"$Ix`">" + (New-Cell Font 'Calibri') + (New-Cell Color $Color) + (New-Cell Style $Style) +
    (New-Cell Case 0) + (New-Cell Pos 0) + (New-Cell FontScale 1) + (New-Cell Size (Format-Num $SizeIn)) +
    (New-Cell DblUnderline 0) + (New-Cell Overline 0) + (New-Cell Strikethru 0) + (New-Cell DoubleStrikethrough 0) +
    (New-Cell Letterspace 0) + (New-Cell ColorTrans 0) + (New-Cell AsianFont 0) + (New-Cell ComplexScriptFont 0) +
    (New-Cell ComplexScriptSize -1) + '</Row>'
    $CharRowCache[$key] = $cached
    return $cached
}

$ParaRowCache = @{}

function New-ParaRow {
    # complete Paragraph row (SpLine -1.2 = 1.2 lines; a missing SpLine means 0 = lines drawn on top of each other)
    param([int]$Align)
    $cached = $ParaRowCache[$Align]
    if ($cached) { return $cached }
    $cached = '<Row IX="0">' + (New-Cell IndFirst 0) + (New-Cell IndLeft 0) + (New-Cell IndRight 0) + (New-Cell SpLine -1.2) +
    (New-Cell SpBefore 0) + (New-Cell SpAfter 0) + (New-Cell HorzAlign $Align) + (New-Cell Bullet 0) + (New-Cell BulletStr '') +
    (New-Cell BulletFont 0) + (New-Cell BulletFontSize -1) + (New-Cell TextPosAfterBullet 0) + (New-Cell Flags 0) + '</Row>'
    $ParaRowCache[$Align] = $cached
    return $cached
}

function Get-TextBlock {
    # -> @{ Sec = character/paragraph sections; Txt = <Text> element }
    param([string]$Text, [string[]]$Lines, [string]$Color, [double]$TitlePt = $TITLE_PT, [double]$SubPt = $SUB_PT, [bool]$Bold = $true, [int]$Align = 1)
    # Visio's own text model: every paragraph starts with <pp> and ENDS with a paragraph mark (LF),
    # e.g. <Text><pp IX="0"/><cp IX="0"/>Title&#10;<pp IX="0"/><cp IX="1"/>line&#10;</Text>
    # (an unterminated paragraph is read past its end by Visio -> random garbage layout)
    $body = '<pp IX="0"/><cp IX="0"/>' + (Format-Xml (($Text -replace '\s*[\r\n]+\s*', ' ').Trim())) + "`n"
    foreach ($ln in @($Lines)) {
        $body += '<pp IX="0"/><cp IX="1"/>' + (Format-Xml (([string]$ln -replace '\s*[\r\n]+\s*', ' ').Trim())) + "`n"
    }
    $boldVal = 0; if ($Bold) { $boldVal = 1 }
    $sec = '<Section N="Character">' +
    (New-CharRow 0 $Color $boldVal ($TitlePt * $INCH_PER_PT)) +
    (New-CharRow 1 $Color 0 ($SubPt * $INCH_PER_PT)) +
    '</Section>' +
    '<Section N="Paragraph">' + (New-ParaRow $Align) + '</Section>'
    return @{ Sec = $sec; Txt = "<Text>$body</Text>" }
}

function New-ConnRow {
    param([int]$Ix, [double]$X, [string]$Xf, [double]$Y, [string]$Yf, [int]$Dx, [int]$Dy)
    return "<Row IX=`"$Ix`">" + (New-Cell X (Format-Num $X) $Xf) + (New-Cell Y (Format-Num $Y) $Yf) +
    (New-Cell DirX $Dx) + (New-Cell DirY $Dy) + (New-Cell Type 0) + (New-Cell AutoGen 0) + '</Row>'
}

function New-BoxShape {
    param([int]$Id, [string]$Name, [double]$X, [double]$Y, [double]$W, [double]$H, [double]$PageH,
        [string]$Fill, [string]$Line, [string]$Text, [string[]]$Lines = @(),
        [bool]$Dashed = $false, [string]$TextColor = '#000000', [double]$Rounding = 0.06,
        [bool]$Connectable = $true, [double]$LineW = 1.25)
    $cx = $X + $W / 2; $cy = $PageH - ($Y + $H / 2)
    $tb = Get-TextBlock -Text $Text -Lines $Lines -Color $TextColor
    $conn = ''
    if ($Connectable) {
        $conn = '<Section N="Connection">' +
        (New-ConnRow 0 0 'Width*0' ($H / 2) 'Height*0.5' -1 0) +        # X1,Y1 left
        (New-ConnRow 1 $W 'Width*1' ($H / 2) 'Height*0.5' 1 0) +        # X2,Y2 right
        (New-ConnRow 2 ($W / 2) 'Width*0.5' $H 'Height*1' 0 1) +        # X3,Y3 top
        (New-ConnRow 3 ($W / 2) 'Width*0.5' 0 'Height*0' 0 -1) +        # X4,Y4 bottom
        '</Section>'
    }
    $lp = 1; if ($Dashed) { $lp = 2 }
    $nm = Format-Xml $Name
    return "<Shape ID=`"$Id`" NameU=`"$nm`" Name=`"$nm`" Type=`"Shape`" $SHAPE_STYLE>" +
    (New-Cell PinX (Format-Num $cx)) + (New-Cell PinY (Format-Num $cy)) + (New-Cell Width (Format-Num $W)) + (New-Cell Height (Format-Num $H)) +
    (New-Cell LocPinX (Format-Num ($W / 2)) 'Width*0.5') + (New-Cell LocPinY (Format-Num ($H / 2)) 'Height*0.5') + (New-Cell Angle 0) +
    (New-Cell FlipX 0) + (New-Cell FlipY 0) + (New-Cell ResizeMode 0) + (New-Cell ObjType 1) +
    (New-Cell Rounding (Format-Num $Rounding)) +
    (New-Cell FillForegnd $Fill) + (New-Cell FillBkgnd $Fill) + (New-Cell FillPattern 1) +
    (New-Cell LineColor $Line) + (New-Cell LineWeight (Format-Num ($LineW * $INCH_PER_PT))) + (New-Cell LinePattern $lp) +
    (New-Cell LeftMargin (Format-Num 0.04)) + (New-Cell RightMargin (Format-Num 0.04)) +
    (New-Cell TopMargin (Format-Num 0.03)) + (New-Cell BottomMargin (Format-Num 0.03)) +
    (New-Cell VerticalAlign 1) +
    $tb.Sec + $conn + (Get-RectGeometry $W $H) + $tb.Txt + '</Shape>'
}

function New-LabelShape {
    param([int]$Id, [string]$Name, [double]$X, [double]$Y, [double]$W, [double]$H, [double]$PageH,
        [string]$Text, [double]$Pt, [bool]$Bold = $false, [string]$Color = '#000000', [int]$Align = 0)
    $cx = $X + $W / 2; $cy = $PageH - ($Y + $H / 2)
    $tb = Get-TextBlock -Text $Text -Lines @() -Color $Color -TitlePt $Pt -Bold $Bold -Align $Align
    $nm = Format-Xml $Name
    return "<Shape ID=`"$Id`" NameU=`"$nm`" Name=`"$nm`" Type=`"Shape`" $SHAPE_STYLE>" +
    (New-Cell PinX (Format-Num $cx)) + (New-Cell PinY (Format-Num $cy)) + (New-Cell Width (Format-Num $W)) + (New-Cell Height (Format-Num $H)) +
    (New-Cell LocPinX (Format-Num ($W / 2)) 'Width*0.5') + (New-Cell LocPinY (Format-Num ($H / 2)) 'Height*0.5') + (New-Cell Angle 0) +
    (New-Cell FlipX 0) + (New-Cell FlipY 0) + (New-Cell ResizeMode 0) + (New-Cell ObjType 1) +
    (New-Cell TxtPinX (Format-Num ($W / 2)) 'Width*0.5') + (New-Cell TxtPinY (Format-Num ($H / 2)) 'Height*0.5') +
    (New-Cell TxtLocPinX (Format-Num ($W / 2)) 'TxtWidth*0.5') + (New-Cell TxtLocPinY (Format-Num ($H / 2)) 'TxtHeight*0.5') +
    (New-Cell TxtWidth (Format-Num $W) 'Width*1') + (New-Cell TxtHeight (Format-Num $H) 'Height*1') + (New-Cell TxtAngle 0) +
    (New-Cell Rounding (Format-Num 0)) +
    (New-Cell FillForegnd '#FFFFFF') + (New-Cell FillBkgnd '#FFFFFF') + (New-Cell FillPattern 1) +
    (New-Cell LineColor '#FFFFFF') + (New-Cell LineWeight (Format-Num (1.0 * $INCH_PER_PT))) + (New-Cell LinePattern 1) +
    (New-Cell LeftMargin (Format-Num 0.04)) + (New-Cell RightMargin (Format-Num 0.04)) +
    (New-Cell TopMargin (Format-Num 0.03)) + (New-Cell BottomMargin (Format-Num 0.03)) +
    (New-Cell VerticalAlign 1) +
    $tb.Sec + (Get-RectGeometry $W $H) + $tb.Txt + '</Shape>'
}

function New-PolylineShape {
    # one arrow = one open polyline (horizontal / vertical segments only) with an arrow head at its end
    param([int]$Id, [string]$Name, $Pts, [double]$PageH, [string]$Color, [bool]$Dashed)
    $px = New-Object System.Collections.Generic.List[double]
    $py = New-Object System.Collections.Generic.List[double]
    foreach ($pt in $Pts) { $px.Add([double]$pt[0]); $py.Add($PageH - [double]$pt[1]) }
    $minX = $px[0]; $maxX = $px[0]; $minY = $py[0]; $maxY = $py[0]
    for ($k = 1; $k -lt $px.Count; $k++) {
        if ($px[$k] -lt $minX) { $minX = $px[$k] } elseif ($px[$k] -gt $maxX) { $maxX = $px[$k] }
        if ($py[$k] -lt $minY) { $minY = $py[$k] } elseif ($py[$k] -gt $maxY) { $maxY = $py[$k] }
    }
    $w = [Math]::Max(0.0001, $maxX - $minX); $h = [Math]::Max(0.0001, $maxY - $minY)
    $lp = 1; if ($Dashed) { $lp = 2 }
    $nm = Format-Xml $Name
    $rows = ''
    for ($k = 0; $k -lt $px.Count; $k++) {
        $rt = 'LineTo'; if ($k -eq 0) { $rt = 'MoveTo' }
        $rows += "<Row T=`"$rt`" IX=`"$($k + 1)`">" + (New-Cell X (Format-Num ($px[$k] - $minX))) + (New-Cell Y (Format-Num ($py[$k] - $minY))) + '</Row>'
    }
    return "<Shape ID=`"$Id`" NameU=`"$nm`" Name=`"$nm`" Type=`"Shape`" $SHAPE_STYLE>" +
    (New-Cell PinX (Format-Num ($minX + $w / 2))) + (New-Cell PinY (Format-Num ($minY + $h / 2))) +
    (New-Cell Width (Format-Num $w)) + (New-Cell Height (Format-Num $h)) +
    (New-Cell LocPinX (Format-Num ($w / 2)) 'Width*0.5') + (New-Cell LocPinY (Format-Num ($h / 2)) 'Height*0.5') + (New-Cell Angle 0) +
    (New-Cell FlipX 0) + (New-Cell FlipY 0) + (New-Cell ResizeMode 0) +
    (New-Cell LineColor $Color) + (New-Cell LineWeight (Format-Num (1.0 * $INCH_PER_PT))) + (New-Cell LinePattern $lp) +
    (New-Cell EndArrow 5) + (New-Cell EndArrowSize 1) +
    '<Section N="Geometry" IX="0">' +
    (New-Cell NoFill 1) + (New-Cell NoLine 0) + (New-Cell NoShow 0) + (New-Cell NoSnap 0) + (New-Cell NoQuickDrag 0) +
    $rows + '</Section></Shape>'
}

function New-PageXml {
    param($Layout, [string]$DiagramTitle, [string]$ConfName)
    $pos = $Layout.Pos; $pageW = $Layout.PageW; $pageH = $Layout.PageH; $xs = $Layout.Xs
    $shapes = New-Object System.Text.StringBuilder
    $script:SidCounter = 0
    function Get-NextId { $script:SidCounter++; return $script:SidCounter }

    $ids = @{}
    foreach ($key in @($script:G.Nodes.Keys)) { $ids[$key] = Get-NextId }

    # arrows first (drawn behind the boxes): orthogonal polylines, each one its own shape
    for ($ei = 0; $ei -lt $script:G.Edges.Count; $ei++) {
        $e = $script:G.Edges[$ei]
        $color = '#7F7F7F'; if ($e.Dashed) { $color = '#C55A11' }
        $cid = Get-NextId
        [void]$shapes.Append((New-PolylineShape -Id $cid -Name "Arrow.$cid" -Pts $Layout.Routes[$ei].Pts -PageH $pageH -Color $color -Dashed ([bool]$e.Dashed)))
    }

    foreach ($key in @($script:G.Nodes.Keys)) {
        $n = $script:G.Nodes[$key]
        $p = $pos[$key]
        $st = Get-NodeStyle $n
        [void]$shapes.Append((New-BoxShape -Id $ids[$key] -Name "$($n.Kind).$($n.Title)" -X $p.X -Y $p.Y -W $p.W -H $p.H -PageH $pageH `
                    -Fill $st.Fill -Line $st.Line -Text $n.Title -Lines $st.Lines -Dashed ([bool]$st.Dashed) -TextColor $st.TextColor))
    }

    # title and column headers
    [void]$shapes.Append((New-LabelShape -Id (Get-NextId) -Name 'Title' -X $MARGIN -Y 0.25 -W ($pageW - 2 * $MARGIN) -H 0.35 -PageH $pageH -Text $DiagramTitle -Pt 16 -Bold $true))
    [void]$shapes.Append((New-LabelShape -Id (Get-NextId) -Name 'Source' -X $MARGIN -Y 0.6 -W ($pageW - 2 * $MARGIN) -H 0.2 -PageH $pageH -Text "Source: $ConfName" -Pt 8 -Color '#595959'))
    $heads = Get-ColumnHeaders
    foreach ($i in $Layout.Used) {
        [void]$shapes.Append((New-LabelShape -Id (Get-NextId) -Name "Header$i" -X $xs[$i] -Y ($HEADER_H - 0.35) -W $Layout.ColW[$i] -H 0.25 -PageH $pageH `
                    -Text $heads[$i] -Pt 10 -Bold $true -Color '#404040' -Align 1))
    }

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
    "<PageContents xmlns=`"$NS`" xmlns:r=`"$NS_R`" xml:space=`"preserve`">" +
    '<Shapes>' + $shapes.ToString() + '</Shapes></PageContents>'
}

function New-PagesXml {
    param([double]$PageW, [double]$PageH)
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
    "<Pages xmlns=`"$NS`" xmlns:r=`"$NS_R`" xml:space=`"preserve`">" +
    "<Page ID=`"0`" NameU=`"Page-1`" Name=`"Page-1`" ViewScale=`"-1`" ViewCenterX=`"$(Format-Num ($PageW / 2))`" ViewCenterY=`"$(Format-Num ($PageH / 2))`">" +
    '<PageSheet LineStyle="0" FillStyle="0" TextStyle="0">' +
    (New-Cell PageWidth (Format-Num $PageW)) + (New-Cell PageHeight (Format-Num $PageH)) +
    (New-Cell ShdwOffsetX '0.1181102362204724') + (New-Cell ShdwOffsetY '-0.1181102362204724') +
    '<Cell N="PageScale" V="0.03937007874015748" U="MM"/><Cell N="DrawingScale" V="0.03937007874015748" U="MM"/>' +
    (New-Cell DrawingSizeType 0) + (New-Cell DrawingScaleType 0) + (New-Cell InhibitSnap 0) +
    '<Cell N="PageLockReplace" V="0" U="BOOL"/><Cell N="PageLockDuplicate" V="0" U="BOOL"/>' +
    (New-Cell UIVisibility 0) + (New-Cell ShdwType 0) + (New-Cell ShdwObliqueAngle 0) + (New-Cell ShdwScaleFactor 1) +
    (New-Cell DrawingResizeType 1) + (New-Cell PageShapeSplit 1) +
    '</PageSheet><Rel r:id="rId1"/></Page></Pages>'
}

function New-CoreXml {
    $now = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", $Inv)
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>NetScaler topology</dc:title><dc:creator>NsConf2Visio</dc:creator>' +
    "<dcterms:created xsi:type=`"dcterms:W3CDTF`">$now</dcterms:created>" +
    "<dcterms:modified xsi:type=`"dcterms:W3CDTF`">$now</dcterms:modified>" +
    '</cp:coreProperties>'
}

$script:VsdxTemplate = $null                   # decoded template parts, re-used by every Write-Vsdx call

function Get-VsdxTemplate {
    Add-Type -AssemblyName System.IO.Compression
    if ($script:VsdxTemplate) { return $script:VsdxTemplate }
    $tplBytes = [Convert]::FromBase64String(($TemplateB64 -replace '\s', ''))
    $tplMs = New-Object System.IO.MemoryStream(, $tplBytes)
    $tplZip = New-Object System.IO.Compression.ZipArchive($tplMs, [System.IO.Compression.ZipArchiveMode]::Read)
    $parts = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($entry in $tplZip.Entries) {
        $s = $entry.Open()
        $buf = New-Object System.IO.MemoryStream
        $s.CopyTo($buf)
        $s.Dispose()
        $parts[$entry.FullName] = $buf.ToArray()
    }
    $tplZip.Dispose()
    $script:VsdxTemplate = $parts
    return $parts
}

function Write-Vsdx {
    param([string]$Path, [string]$PageXml, [double]$PageW, [double]$PageH)
    Add-Type -AssemblyName System.IO.Compression
    $enc = New-Object System.Text.UTF8Encoding($false)

    # parts of the Visio-authored template: name -> byte[] (shallow copy: only the keys set below change)
    $tpl = Get-VsdxTemplate
    $parts = New-Object System.Collections.Specialized.OrderedDictionary
    foreach ($name in @($tpl.Keys)) { $parts[$name] = $tpl[$name] }
    foreach ($name in @($parts.Keys)) {        # open the window "fit to page", centred on our page
        if ($name -ne 'visio/windows.xml') { continue }
        $txt = $enc.GetString([byte[]]$parts[$name])
        $txt = [regex]::Replace($txt, "ViewScale='[^']*'", "ViewScale='-1'")
        $txt = [regex]::Replace($txt, "ViewCenterX='[^']*'", "ViewCenterX='$(Format-Num ($PageW / 2))'")
        $txt = [regex]::Replace($txt, "ViewCenterY='[^']*'", "ViewCenterY='$(Format-Num ($PageH / 2))'")
        $parts[$name] = $enc.GetBytes($txt)
    }
    $parts['docProps/core.xml'] = $enc.GetBytes((New-CoreXml))
    $parts['visio/pages/pages.xml'] = $enc.GetBytes((New-PagesXml -PageW $PageW -PageH $PageH))
    $parts['visio/pages/page1.xml'] = $enc.GetBytes($PageXml)

    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in @($parts.Keys)) {
                $entry = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
                $stream = $entry.Open()
                try {
                    $bytes = [byte[]]$parts[$name]
                    $stream.Write($bytes, 0, $bytes.Length)
                }
                finally { $stream.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $fs.Dispose() }
}

# =========================================================================== #
# 4b. PDF writer (native, no Visio needed): same layout, drawn with standard Helvetica
# =========================================================================== #

# Helvetica / Helvetica-Bold advance widths (1/1000 em) for ASCII 32..126, used to centre and fit text
$K_HELV = @(
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556,
    556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778,
    722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278,
    278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
    556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584
)
$K_HELVB = @(
    278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556,
    556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778,
    722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333,
    278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611,
    611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584
)
function Get-ColumnHeaders {
    # column titles, adapted to the kinds of node the diagram really contains
    $at = @{}
    foreach ($n in $script:G.Nodes.Values) {
        if (-not $at.ContainsKey($n.Col)) { $at[$n.Col] = @{} }
        $at[$n.Col][$n.Kind] = $true
    }
    $has = { param($col, $kind) $at.ContainsKey($col) -and $at[$col].ContainsKey($kind) }
    $h0 = 'Content Switching vServer'
    if ((& $has 0 'gw') -and (& $has 0 'cs')) { $h0 = 'CS / Gateway vServer' } elseif (& $has 0 'gw') { $h0 = 'NetScaler Gateway vServer' }
    $h1 = 'CS policy / action'
    if ((& $has 0 'gw') -and (& $has 0 'cs')) { $h1 = 'Policy / action / binding' } elseif (& $has 0 'gw') { $h1 = 'Policy / binding' }
    $h2 = 'Load Balancing vServer'
    $other2 = ((& $has 2 'tgt') -or (& $has 2 'gw'))
    if ($other2 -and (& $has 2 'lb')) { $h2 = 'LB vServer / target' } elseif ($other2) { $h2 = 'Target / authentication vServer' }
    $h3 = 'Service / Service group'
    if ((& $has 3 'pol') -and (& $has 3 'svc')) { $h3 = 'Service group / auth policy' } elseif (& $has 3 'pol') { $h3 = 'Authentication policy' }
    $h4 = 'Back-end server'
    if ((& $has 4 'tgt') -and (& $has 4 'srv')) { $h4 = 'Back-end / authentication server' } elseif (& $has 4 'tgt') { $h4 = 'Authentication server' }
    return , @($h0, $h1, $h2, $h3, $h4)
}

function Get-NodeStyle {
    # colours / text / dash of a node (shared by the .vsdx and the PDF writer)
    param($Node)
    $isDown = ($Node.State -eq 'DISABLED' -or $Node.State -eq 'OUT OF SERVICE')
    $nodeLines = @($Node.Lines)
    $lineCol = $STYLE[$Node.Kind][1]
    $textCol = '#000000'
    if ($isDown) { $nodeLines += '[DISABLED]'; $lineCol = $COLOR_DOWN; $textCol = $COLOR_DOWN }
    return @{ Fill = $STYLE[$Node.Kind][0]; Line = $lineCol; TextColor = $textCol; Lines = $nodeLines; Dashed = ($Node.Dashed -or $isDown) }
}

function Get-TextWidthPt {
    param([string]$Text, [bool]$Bold, [double]$Size)
    $tab = $K_HELV; $def = 556
    if ($Bold) { $tab = $K_HELVB; $def = 611 }
    $total = 0
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int]$ch
        if ($code -ge 32 -and $code -le 126) { $total += $tab[$code - 32] }
        elseif ($code -eq 0x2026) { $total += 1000 }
        else { $total += $def }
    }
    return $total * $Size / 1000.0
}

$PdfPlainRx = '[\x20-\x26\x2B\x2C\x2E-\x5B\x5D-\x7E]*'      # printable ASCII without ( ) backslash

function ConvertTo-PdfString {
    # PDF literal string, WinAnsi: ASCII as is, ellipsis and Latin-1 as octal escapes, anything else '?'
    param([string]$Text)
    if ($Text -match "^$PdfPlainRx`$") { return '(' + $Text + ')' }        # fast path: nothing to escape
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('(')
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int]$ch
        if ($code -eq 92 -or $code -eq 40 -or $code -eq 41) { [void]$sb.Append('\').Append($ch) }
        elseif ($code -ge 32 -and $code -le 126) { [void]$sb.Append($ch) }
        elseif ($code -eq 0x2026) { [void]$sb.Append('\205') }
        elseif ($code -ge 0xA0 -and $code -le 0xFF) { [void]$sb.Append('\' + [Convert]::ToString($code, 8)) }
        else { [void]$sb.Append('?') }
    }
    [void]$sb.Append(')')
    return $sb.ToString()
}

function Format-Pt {
    param([double]$X)
    return $X.ToString('0.##', $Inv)
}

$PdfColorCache = @{}                         # Get-PdfColor is pure: cache its output per colour

function Get-PdfColor {
    param([string]$Hex)
    $cached = $PdfColorCache[$Hex]
    if ($cached) { return $cached }
    $h = $Hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16) / 255.0
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16) / 255.0
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16) / 255.0
    $cached = ($r.ToString('0.###', $Inv) + ' ' + $g.ToString('0.###', $Inv) + ' ' + $b.ToString('0.###', $Inv))
    $PdfColorCache[$Hex] = $cached
    return $cached
}

function Add-PdfText {
    # one line of text; Align 'c' = centred on $X, 'l' = starting at $X ; shrinks / truncates to fit $MaxW
    param([string]$Text, [double]$X, [double]$Baseline, [double]$Size, [bool]$Bold, [string]$Color, [string]$Align, [double]$MaxW)
    if (-not $Text) { return }
    $w = Get-TextWidthPt $Text $Bold $Size
    if ($w -gt $MaxW) {
        $Size = [Math]::Max($Size * ($MaxW / $w), $Size * 0.65)
        $w = Get-TextWidthPt $Text $Bold $Size
        while ($w -gt $MaxW -and $Text.Length -gt 2) {
            $Text = $Text.Substring(0, $Text.Length - 2) + [string][char]0x2026
            $w = Get-TextWidthPt $Text $Bold $Size
        }
    }
    $x0 = $X
    if ($Align -eq 'c') { $x0 = $X - $w / 2 }
    $font = 'F1'; if ($Bold) { $font = 'F2' }
    [void]$script:PdfC.Append('BT /' + $font + ' ' + (Format-Pt $Size) + ' Tf ' + (Get-PdfColor $Color) + ' rg ' +
        (Format-Pt $x0) + ' ' + (Format-Pt $Baseline) + ' Td ' + (ConvertTo-PdfString $Text) + " Tj ET`n")
}

function Add-PdfRoundRect {
    param([double]$X, [double]$Y, [double]$W, [double]$H, [double]$R, [string]$Fill, [string]$Stroke, [double]$LineW, [bool]$Dashed)
    $k = 0.5523 * $R
    $c = $script:PdfC
    $dash = '[] 0 d'; if ($Dashed) { $dash = '[4 3] 0 d' }
    [void]$c.Append($dash + ' ' + (Format-Pt $LineW) + ' w ' + (Get-PdfColor $Fill) + ' rg ' + (Get-PdfColor $Stroke) + " RG`n")
    $f = { param($v) Format-Pt $v }
    $path = (& $f ($X + $R)) + ' ' + (& $f $Y) + ' m ' +
    (& $f ($X + $W - $R)) + ' ' + (& $f $Y) + ' l ' +
    (& $f ($X + $W - $R + $k)) + ' ' + (& $f $Y) + ' ' + (& $f ($X + $W)) + ' ' + (& $f ($Y + $R - $k)) + ' ' + (& $f ($X + $W)) + ' ' + (& $f ($Y + $R)) + ' c ' +
    (& $f ($X + $W)) + ' ' + (& $f ($Y + $H - $R)) + ' l ' +
    (& $f ($X + $W)) + ' ' + (& $f ($Y + $H - $R + $k)) + ' ' + (& $f ($X + $W - $R + $k)) + ' ' + (& $f ($Y + $H)) + ' ' + (& $f ($X + $W - $R)) + ' ' + (& $f ($Y + $H)) + ' c ' +
    (& $f ($X + $R)) + ' ' + (& $f ($Y + $H)) + ' l ' +
    (& $f ($X + $R - $k)) + ' ' + (& $f ($Y + $H)) + ' ' + (& $f $X) + ' ' + (& $f ($Y + $H - $R + $k)) + ' ' + (& $f $X) + ' ' + (& $f ($Y + $H - $R)) + ' c ' +
    (& $f $X) + ' ' + (& $f ($Y + $R)) + ' l ' +
    (& $f $X) + ' ' + (& $f ($Y + $R - $k)) + ' ' + (& $f ($X + $R - $k)) + ' ' + (& $f $Y) + ' ' + (& $f ($X + $R)) + ' ' + (& $f $Y) + ' c h B'
    [void]$c.Append($path + "`n")
}

function Add-PdfPolyline {
    # $Pts: top-down inches; drawn as one stroked path with a filled arrow head at the last point
    param($Pts, [double]$PageH, [string]$Color, [bool]$Dashed)
    $c = $script:PdfC
    $n = $Pts.Count
    if ($n -lt 2) { return }
    $px = New-Object System.Collections.Generic.List[double]
    $py = New-Object System.Collections.Generic.List[double]
    foreach ($pt in $Pts) { $px.Add([double]$pt[0] * 72); $py.Add(($PageH - [double]$pt[1]) * 72) }
    $x2 = $px[$n - 1]; $y2 = $py[$n - 1]
    $dx = $x2 - $px[$n - 2]; $dy = $y2 - $py[$n - 2]
    $len = [Math]::Sqrt($dx * $dx + $dy * $dy)
    if ($len -lt 0.01) { return }
    $ux = $dx / $len; $uy = $dy / $len
    $head = [Math]::Min(7.0, $len)
    $bx = $x2 - $ux * $head; $by = $y2 - $uy * $head          # arrow-head base
    $qx = -$uy * 3.2; $qy = $ux * 3.2
    $dash = '[] 0 d'; if ($Dashed) { $dash = '[4 3] 0 d' }
    $path = $dash + ' 1 w ' + (Get-PdfColor $Color) + ' RG ' + (Format-Pt $px[0]) + ' ' + (Format-Pt $py[0]) + ' m '
    for ($k = 1; $k -lt $n - 1; $k++) { $path += (Format-Pt $px[$k]) + ' ' + (Format-Pt $py[$k]) + ' l ' }
    $path += (Format-Pt $bx) + ' ' + (Format-Pt $by) + " l S`n"
    [void]$c.Append($path)
    [void]$c.Append('[] 0 d ' + (Get-PdfColor $Color) + ' rg ' + (Format-Pt $x2) + ' ' + (Format-Pt $y2) + ' m ' +
        (Format-Pt ($bx + $qx)) + ' ' + (Format-Pt ($by + $qy)) + ' l ' + (Format-Pt ($bx - $qx)) + ' ' + (Format-Pt ($by - $qy)) + " l f`n")
}

function Write-DiagramPdf {
    param([string]$Path, $Layout, [string]$DiagramTitle, [string]$ConfName)
    $pos = $Layout.Pos; $pageH = $Layout.PageH; $xs = $Layout.Xs
    $widthPt = $Layout.PageW * 72; $heightPt = $pageH * 72
    # PDF viewers limit a page to 200 inches: scale very large diagrams down
    $scale = 1.0
    $limit = 14000.0
    if ($widthPt -gt $limit -or $heightPt -gt $limit) { $scale = $limit / [Math]::Max($widthPt, $heightPt) }
    $script:PdfC = New-Object System.Text.StringBuilder
    [void]$script:PdfC.Append((Format-Pt $scale) + ' 0 0 ' + (Format-Pt $scale) + " 0 0 cm`n")

    # arrows first (behind the boxes)
    for ($ei = 0; $ei -lt $script:G.Edges.Count; $ei++) {
        $col = '#7F7F7F'; if ($script:G.Edges[$ei].Dashed) { $col = '#C55A11' }
        Add-PdfPolyline $Layout.Routes[$ei].Pts $pageH $col ([bool]$script:G.Edges[$ei].Dashed)
    }

    # boxes
    foreach ($key in @($script:G.Nodes.Keys)) {
        $n = $script:G.Nodes[$key]; $p = $pos[$key]
        $st = Get-NodeStyle $n
        $bx = $p.X * 72; $by = ($pageH - ($p.Y + $p.H)) * 72; $bw = $p.W * 72; $bh = $p.H * 72
        Add-PdfRoundRect $bx $by $bw $bh 4.3 $st.Fill $st.Line 1.25 ([bool]$st.Dashed)
        $nLines = @($st.Lines).Count
        $blockH = 12.0 + 9.8 * $nLines
        $top = $by + $bh / 2 + $blockH / 2
        $cx = $bx + $bw / 2
        Add-PdfText $n.Title $cx ($top - 1 - 9.3) 10 $true $st.TextColor 'c' ($bw - 8)
        $ly = $top - 12.0
        foreach ($ln in @($st.Lines)) {
            Add-PdfText ([string]$ln) $cx ($ly - 0.9 - 7.4) 8 $false $st.TextColor 'c' ($bw - 8)
            $ly -= 9.8
        }
    }

    # title, source, column headers
    $titleMid = ($pageH - (0.25 + 0.175)) * 72
    Add-PdfText $DiagramTitle (($MARGIN + 0.04) * 72) ($titleMid - 5.2) 16 $true '#000000' 'l' (($Layout.PageW - 2 * $MARGIN) * 72)
    $srcMid = ($pageH - (0.6 + 0.1)) * 72
    Add-PdfText ("Source: $ConfName") (($MARGIN + 0.04) * 72) ($srcMid - 2.6) 8 $false '#595959' 'l' (($Layout.PageW - 2 * $MARGIN) * 72)
    $hdrMid = ($pageH - ($HEADER_H - 0.35 + 0.125)) * 72
    $heads = Get-ColumnHeaders
    foreach ($i in $Layout.Used) {
        Add-PdfText $heads[$i] (($xs[$i] + $Layout.ColW[$i] / 2) * 72) ($hdrMid - 3.2) 10 $true '#404040' 'c' ($Layout.ColW[$i] * 72)
    }

    # ---- assemble the file (all ASCII, so character count == byte count) ----
    $content = $script:PdfC.ToString()
    $pg = (Format-Pt ($widthPt * $scale)) + ' ' + (Format-Pt ($heightPt * $scale))
    $objs = New-Object System.Collections.Generic.List[string]
    $objs.Add('<< /Type /Catalog /Pages 2 0 R >>')
    $objs.Add('<< /Type /Pages /Kids [3 0 R] /Count 1 >>')
    $objs.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 $pg] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 4 0 R >>")
    $objs.Add("<< /Length $($content.Length) >>`nstream`n$content`nendstream")
    $objs.Add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>')
    $objs.Add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>')
    $objs.Add('<< /Title ' + (ConvertTo-PdfString $DiagramTitle) + ' /Producer (NsConf2Visio) /Creator (NsConf2Visio) >>')
    $out = New-Object System.Text.StringBuilder
    [void]$out.Append("%PDF-1.4`n")
    $offsets = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $objs.Count; $i++) {
        $offsets.Add($out.Length)
        [void]$out.Append("$($i + 1) 0 obj`n" + $objs[$i] + "`nendobj`n")
    }
    $xref = $out.Length
    [void]$out.Append("xref`n0 $($objs.Count + 1)`n0000000000 65535 f `n")
    foreach ($o in $offsets) { [void]$out.Append($o.ToString('0000000000', $Inv) + " 00000 n `n") }
    [void]$out.Append("trailer`n<< /Size $($objs.Count + 1) /Root 1 0 R /Info 7 0 R >>`nstartxref`n$xref`n%%EOF`n")
    [System.IO.File]::WriteAllBytes($Path, [System.Text.Encoding]::ASCII.GetBytes($out.ToString()))
}

# =========================================================================== #
# 5. Build helper (shared by the command line and the GUI)
# =========================================================================== #

function Get-SafeName {
    param([string]$Text)
    return ($Text -replace '[^\w\.\-]', '_')
}

function Invoke-DiagramBuild {
    # graph -> layout -> .vsdx and / or .pdf ; returns the paths really written
    # (if a target is locked, e.g. still open in Visio / a PDF viewer, a time-stamped name is used instead)
    param([string[]]$CsFilter, [bool]$IncludeAll, [string[]]$LbFilter, [bool]$SkipCs,
        [string]$DiagramTitle, [string]$OutFile, [bool]$Details, [bool]$MakeVsdx = $true, [bool]$MakePdf = $false,
        [string[]]$GwFilter = @(), [bool]$IncludeAllGw = $false, [bool]$MakeVideo = $false, [bool]$MakeMd = $false)
    $script:LbDetails = $Details
    $null = New-Graph -CsFilter $CsFilter -IncludeAll $IncludeAll -LbFilter $LbFilter -SkipCs $SkipCs -GwFilter $GwFilter -IncludeAllGw $IncludeAllGw
    if ($script:G.Nodes.Count -eq 0) { throw 'Nothing to draw.' }
    $layout = Get-Layout
    $files = New-Object System.Collections.Generic.List[string]

    if ($MakeVsdx) {
        $vsdxPath = [System.IO.Path]::ChangeExtension($OutFile, '.vsdx')
        $pageXml = New-PageXml -Layout $layout -DiagramTitle $DiagramTitle -ConfName $script:ConfName
        $files.Add((Write-WithLockFallback $vsdxPath {
                    param($target) $null = Write-Vsdx -Path $target -PageXml $pageXml -PageW $layout.PageW -PageH $layout.PageH }))
    }
    if ($MakePdf) {
        $pdfPath = [System.IO.Path]::ChangeExtension($OutFile, '.pdf')
        $files.Add((Write-WithLockFallback $pdfPath {
                    param($target) $null = Write-DiagramPdf -Path $target -Layout $layout -DiagramTitle $DiagramTitle -ConfName $script:ConfName }))
    }
    if ($MakeMd) {
        $mdPath = [System.IO.Path]::ChangeExtension($OutFile, '.md')
        $files.Add((Write-WithLockFallback $mdPath {
                    param($target) $null = Write-DiagramMd -Path $target -Layout $layout -DiagramTitle $DiagramTitle -ConfName $script:ConfName }))
    }
    if ($MakeVideo) {
        $videoPath = [System.IO.Path]::ChangeExtension($OutFile, '.mp4')
        $file = Write-DiagramVideo -Path $videoPath -Layout $layout -DiagramTitle $DiagramTitle -ConfName $script:ConfName
        if ($file) { $files.Add($file) }
    }
    return , $files.ToArray()
}

function Write-WithLockFallback {
    param([string]$Path, [scriptblock]$Writer)
    $target = $Path
    try { & $Writer $target }
    catch {
        if ($_.Exception.GetBaseException() -isnot [System.IO.IOException]) { throw }
        $dir = Split-Path -Path $Path -Parent
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($Path)
        $ext = [System.IO.Path]::GetExtension($Path)
        $target = Join-Path $dir ($stem + '_' + (Get-Date).ToString('HHmmss', $Inv) + $ext)
        Write-Warning "'$Path' is locked (open in Visio / a PDF viewer?) - writing '$target' instead."
        & $Writer $target
    }
    return $target
}

# =========================================================================== #
# 5 bis. Video (animated guided tour, needs Windows + ffmpeg)
# =========================================================================== #

function Get-VidColor {
    param([string]$Hex)
    return [System.Drawing.ColorTranslator]::FromHtml($Hex)
}

function Get-VidEnum {
    # enum value by name: Write-DiagramVideo needs it because PowerShell folds constant member reads
    # like [System.Drawing.FontStyle]::Bold at compile time, which would start GDI+ and crash on Linux
    param([Type]$T, [string]$Name)
    return [Enum]::Parse($T, $Name)
}

function Get-VidClampRect {
    # 16:9 camera window: fixes the aspect ratio, then clamps the rectangle inside the page
    param([double]$X, [double]$Y, [double]$W, [double]$H, [double]$PageW, [double]$PageH, [double]$Ar)
    $W = [Math]::Min($W, $PageW); $H = [Math]::Min($H, $PageH)
    if ($H * $Ar -le $W) { $W = $H * $Ar } else { $H = $W / $Ar }
    $X = [Math]::Max(0.0, [Math]::Min($X, $PageW - $W))
    $Y = [Math]::Max(0.0, [Math]::Min($Y, $PageH - $H))
    return , @($X, $Y, $W, $H)
}

function Get-VidFocusRect {
    # camera window centred on a node (node size padded, never narrower than 3.4 inches)
    param([double]$X, [double]$Y, [double]$W, [double]$H, [double]$PageW, [double]$PageH, [double]$Ar)
    $fw = [Math]::Max($W, $H) * $Ar * 1.55
    if ($fw -lt 3.4) { $fw = 3.4 }
    return (Get-VidClampRect ($X + $W / 2 - $fw / 2) ($Y + $H / 2 - $fw / $Ar / 2) $fw ($fw / $Ar) $PageW $PageH $Ar)
}

function Get-VideoTourStops {
    # node ids the camera visits: main traffic path of the first CS / Gateway vserver, then its backup
    param($Layout)
    $nodes = $script:G.Nodes
    $pos = $Layout.Pos
    $rank = { param($Id) @([double]$pos[$Id].Y, [double]$pos[$Id].X) }
    $start = $null
    foreach ($id in @($nodes.Keys)) {
        if ($nodes[$id].Col -ne $COL_CS) { continue }
        if ($null -eq $start) { $start = $id; continue }
        $a = & $rank $id; $b = & $rank $start
        if ($a[0] -lt $b[0] -or ($a[0] -eq $b[0] -and $a[1] -lt $b[1])) { $start = $id }
    }
    if (-not $start) { return @() }
    $stops = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    $cur = $start
    while ($cur -and $stops.Count -lt 8 -and -not $seen.ContainsKey($cur)) {
        $seen[$cur] = $true
        $stops.Add($cur)
        $next = $null
        foreach ($s in @($script:G.Succ[$cur])) {
            if ($nodes[$s].Col -ne ($nodes[$cur].Col + 1)) { continue }
            if (-not $next) { $next = $s; continue }
            $a = & $rank $s; $b = & $rank $next
            if ($a[0] -lt $b[0] -or ($a[0] -eq $b[0] -and $a[1] -lt $b[1])) { $next = $s }
        }
        $cur = $next
    }
    foreach ($s in @($stops.ToArray())) {
        $bk = [string]$script:G.Attach[$s]
        if ($bk -and -not $seen.ContainsKey($bk) -and $nodes.Contains($bk) -and $pos.Contains($bk)) {
            $stops.Add($bk); break
        }
    }
    return $stops.ToArray()
}

function Add-VidPolyline {
    # one route: stroked polyline with a filled arrow head (same geometry as Add-PdfPolyline)
    param($Gfx, $Pts, [double]$Scale, [string]$ColorHex, [bool]$Dashed)
    $n = $Pts.Count
    if ($n -lt 2) { return }
    $ptsArr = New-Object 'System.Drawing.PointF[]' $n
    for ($i = 0; $i -lt $n; $i++) {
        $ptsArr[$i] = [System.Drawing.PointF]::new([float]([double]$Pts[$i][0] * $Scale), [float]([double]$Pts[$i][1] * $Scale))
    }
    $col = Get-VidColor $ColorHex
    $pen = New-Object System.Drawing.Pen($col, [float](1.0 * $Scale / 72.0))
    if ($Dashed) { $pen.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash }
    $Gfx.DrawLines($pen, $ptsArr)
    $pen.Dispose()
    $dx = $ptsArr[$n - 1].X - $ptsArr[$n - 2].X; $dy = $ptsArr[$n - 1].Y - $ptsArr[$n - 2].Y
    $len = [Math]::Sqrt($dx * $dx + $dy * $dy)
    if ($len -lt 0.01) { return }
    $ux = $dx / $len; $uy = $dy / $len
    $head = [Math]::Min(7.0 * $Scale / 72.0, $len)
    $bx = $ptsArr[$n - 1].X - $ux * $head; $by = $ptsArr[$n - 1].Y - $uy * $head
    $qx = -$uy * 3.2 * $Scale / 72.0; $qy = $ux * 3.2 * $Scale / 72.0
    $tri = New-Object 'System.Drawing.PointF[]' 3
    $tri[0] = [System.Drawing.PointF]::new([float]$ptsArr[$n - 1].X, [float]$ptsArr[$n - 1].Y)
    $tri[1] = [System.Drawing.PointF]::new([float]($bx + $qx), [float]($by + $qy))
    $tri[2] = [System.Drawing.PointF]::new([float]($bx - $qx), [float]($by - $qy))
    $brush = New-Object System.Drawing.SolidBrush($col)
    $Gfx.FillPolygon($brush, $tri)
    $brush.Dispose()
}

function Add-VidText {
    # one line of text (baseline in pixels), centred ('c') or left ('l'), truncated to fit $MaxW
    param($Gfx, [string]$Text, [double]$X, [double]$BaselineY, [double]$SizePt, [bool]$Bold,
        [string]$ColorHex, [double]$MaxW, [double]$Scale, $SfC, $SfL, [string]$Align)
    if (-not $Text) { return }
    $style = [System.Drawing.FontStyle]::Regular
    if ($Bold) { $style = [System.Drawing.FontStyle]::Bold }
    $fontName = 'Arial'          # variable: stops PowerShell from folding the ctor at compile time
    $font = [System.Drawing.Font]::new($fontName, [float]($SizePt * $Scale / 72.0), $style, [System.Drawing.GraphicsUnit]::Pixel)
    if ($MaxW -gt 0) {
        while ($Text.Length -gt 2 -and $Gfx.MeasureString($Text, $font).Width -gt $MaxW) {
            $Text = $Text.Substring(0, $Text.Length - 2) + $Ellipsis
        }
    }
    $h = [double]$font.Height
    $brush = New-Object System.Drawing.SolidBrush((Get-VidColor $ColorHex))
    if ($Align -eq 'l') {
        $rect = [System.Drawing.RectangleF]::new([float]$X, [float]($BaselineY - 1.2 * $h), [float][Math]::Max($MaxW, 4 * $h), [float](1.7 * $h))
        $Gfx.DrawString($Text, $font, $brush, $rect, $SfL)
    }
    else {
        $w = [Math]::Max($MaxW, $Gfx.MeasureString($Text, $font).Width)
        $rect = [System.Drawing.RectangleF]::new([float]($X - $w / 2), [float]($BaselineY - 1.2 * $h), [float]$w, [float](1.7 * $h))
        $Gfx.DrawString($Text, $font, $brush, $rect, $SfC)
    }
    $brush.Dispose(); $font.Dispose()
}

function Add-VidBox {
    # one node box: rounded rectangle, centred title, detail lines (same metrics as Write-DiagramPdf)
    param($Gfx, $Node, $P, [double]$Scale, $SfC)
    $px = $Scale / 72.0
    $st = Get-NodeStyle $Node
    $x = [double]$P.X * $Scale; $y = [double]$P.Y * $Scale
    $w = [double]$P.W * $Scale; $h = [double]$P.H * $Scale
    $r = 4.3 * $px
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = 2 * $r
    [void]$path.AddArc([float]$x, [float]$y, [float]$d, [float]$d, 180, 90)
    [void]$path.AddArc([float]($x + $w - $d), [float]$y, [float]$d, [float]$d, 270, 90)
    [void]$path.AddArc([float]($x + $w - $d), [float]($y + $h - $d), [float]$d, [float]$d, 0, 90)
    [void]$path.AddArc([float]$x, [float]($y + $h - $d), [float]$d, [float]$d, 90, 90)
    [void]$path.CloseFigure()
    $fill = New-Object System.Drawing.SolidBrush((Get-VidColor $st.Fill))
    $Gfx.FillPath($fill, $path)
    $pen = New-Object System.Drawing.Pen((Get-VidColor $st.Line), [float](1.25 * $px))
    if ($st.Dashed) { $pen.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash }
    $Gfx.DrawPath($pen, $path)
    $pen.Dispose(); $fill.Dispose(); $path.Dispose()

    $lines = @($st.Lines)
    $blockH = 12.0 + 9.8 * $lines.Count
    $cx = $x + $w / 2
    $maxW = [Math]::Max(8 * $px, $w - 8 * $px)
    Add-VidText $Gfx ([string]$Node.Title) $cx ($y + $h / 2 - $blockH * $px / 2 + 10.3 * $px) 10 $true $st.TextColor $maxW $Scale $SfC $null 'c'
    for ($i = 0; $i -lt $lines.Count; $i++) {
        Add-VidText $Gfx ([string]$lines[$i]) $cx ($y + $h / 2 - $blockH * $px / 2 + (20.3 + 9.8 * $i) * $px) 8 $false $st.TextColor $maxW $Scale $SfC $null 'c'
    }
}

function Write-DiagramVideo {
    # animated 16:9 guided tour: the page is drawn once with System.Drawing, a camera crops it into
    # 1280x720 frames piped to ffmpeg ; returns the video path, or $null when not possible
    param([string]$Path, $Layout, [string]$DiagramTitle, [string]$ConfName)

    if (-not ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)) {
        Write-Warning 'Video needs Windows (frames are drawn with System.Drawing) - no video created.'
        return $null
    }
    if (-not (Get-Command ffmpeg -ErrorAction SilentlyContinue)) {
        Write-Warning 'ffmpeg was not found in PATH - no video created (https://ffmpeg.org).'
        return $null
    }
    try { $null = Add-Type -AssemblyName System.Drawing } catch {
        Write-Warning "System.Drawing is not available - no video created ($($_.Exception.Message))."
        return $null
    }

    $stops = Get-VideoTourStops $Layout
    if (-not $stops -or @($stops).Count -eq 0) { return $null }

    $outW = 1280; $outH = 720; $fps = 30
    $ar = $outW / [double]$outH
    $pageW = [double]$Layout.PageW; $pageH = [double]$Layout.PageH
    $pos = $Layout.Pos
    $scale = [Math]::Floor([Math]::Min([Math]::Min(150.0, 8000.0 / $pageW), 8000.0 / $pageH))
    if ($scale -lt 24) { $scale = 24 }
    $px = $scale / 72.0

    # ---- the page, drawn once (every frame is a crop of this bitmap) ----
    $page = New-Object System.Drawing.Bitmap([int][Math]::Ceiling($pageW * $scale), [int][Math]::Ceiling($pageH * $scale))
    try {
        $g = [System.Drawing.Graphics]::FromImage($page)
        try {
            $g.SmoothingMode = Get-VidEnum ([System.Drawing.Drawing2D.SmoothingMode]) 'AntiAlias'
            $g.TextRenderingHint = Get-VidEnum ([System.Drawing.Text.TextRenderingHint]) 'AntiAlias'
            $g.Clear([System.Drawing.Color]::White)
            $alC = Get-VidEnum ([System.Drawing.StringAlignment]) 'Center'
            $alN = Get-VidEnum ([System.Drawing.StringAlignment]) 'Near'
            $noWrap = Get-VidEnum ([System.Drawing.StringFormatFlags]) 'NoWrap'
            $sfC = [System.Drawing.StringFormat]::new()
            $sfC.Alignment = $alC
            $sfC.LineAlignment = $alC
            $sfC.FormatFlags = $noWrap
            $sfL = [System.Drawing.StringFormat]::new()
            $sfL.Alignment = $alN
            $sfL.LineAlignment = $alC
            $sfL.FormatFlags = $noWrap

            for ($ei = 0; $ei -lt $script:G.Edges.Count; $ei++) {
                $col = '#7F7F7F'; if ($script:G.Edges[$ei].Dashed) { $col = '#C55A11' }
                Add-VidPolyline $g $Layout.Routes[$ei].Pts $scale $col ([bool]$script:G.Edges[$ei].Dashed)
            }
            foreach ($key in @($script:G.Nodes.Keys)) {
                Add-VidBox $g $script:G.Nodes[$key] $pos[$key] $scale $sfC
            }

            # title, source, column headers (same coordinates as Write-DiagramPdf, top-down)
            Add-VidText $g $DiagramTitle (($MARGIN + 0.04) * $scale) ((0.425 * 72 + 5.2) * $px) 16 $true '#000000' (($pageW - 2 * $MARGIN) * $scale) $scale $sfC $sfL 'l'
            Add-VidText $g ("Source: $ConfName") (($MARGIN + 0.04) * $scale) ((0.7 * 72 + 2.6) * $px) 8 $false '#595959' (($pageW - 2 * $MARGIN) * $scale) $scale $sfC $sfL 'l'
            $heads = Get-ColumnHeaders
            foreach ($i in $Layout.Used) {
                Add-VidText $g $heads[$i] (($Layout.Xs[$i] + $Layout.ColW[$i] / 2) * $scale) ((($HEADER_H - 0.35 + 0.125) * 72 + 3.2) * $px) 10 $true '#404040' ($Layout.ColW[$i] * $scale) $scale $sfC $sfL 'c'
            }
        }
        finally { $g.Dispose() }
    }
    catch {
        $page.Dispose()
        Write-Warning "Could not draw the page - no video created ($($_.Exception.Message))."
        return $null
    }

    # ---- camera timeline: full page -> each stop (pan + dwell) -> full page ----
    if ($pageW / $pageH -gt $ar) { $fw = $pageW; $fh = $pageW / $ar } else { $fh = $pageH; $fw = $pageH * $ar }
    $pageRect = Get-VidClampRect (($pageW - $fw) / 2) (($pageH - $fh) / 2) $fw $fh $pageW $pageH $ar
    $rects = New-Object System.Collections.Generic.List[object]
    $rects.Add($pageRect)
    foreach ($s in @($stops)) {
        $p = $pos[$s]
        $rects.Add((Get-VidFocusRect $p.X $p.Y $p.W $p.H $pageW $pageH $ar))
    }
    $rects.Add($pageRect)
    $timeline = New-Object System.Collections.Generic.List[object]
    for ($si = 0; $si -lt $rects.Count; $si++) {
        if ($si -gt 0) {
            $a = $rects[$si - 1]; $b = $rects[$si]
            $dist = [Math]::Sqrt((($a[0] - $b[0]) * ($a[0] - $b[0])) + (($a[1] - $b[1]) * ($a[1] - $b[1]))) + [Math]::Abs($a[2] - $b[2])
            $timeline.Add(@{ Dur = [Math]::Min(1.5, [Math]::Max(0.75, $dist / 6.0)); Kind = 'pan'; A = $a; B = $b })
        }
        $dwell = 1.7
        if ($si -eq 0) { $dwell = 2.6 }
        if ($si -eq $rects.Count - 1) { $dwell = 3.0 }
        $timeline.Add(@{ Dur = $dwell; Kind = 'dwell'; A = $rects[$si]; B = $null })
    }

    # ---- ffmpeg: raw 1280x720 BGR frames on stdin (libx264 when available, mpeg4 otherwise) ----
    $codec = @('-c:v', 'mpeg4', '-q:v', '5')
    if ((& ffmpeg -hide_banner -encoders 2>$null) -match 'libx264') { $codec = @('-c:v', 'libx264', '-preset', 'medium', '-crf', '20') }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'ffmpeg'
    $psi.Arguments = (@('-y', '-hide_banner', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'bgr24',
            '-s', ('{0}x{1}' -f $outW, $outH), '-r', [string]$fps, '-i', '-') + $codec +
        @('-pix_fmt', 'yuv420p', '-movflags', '+faststart', ('"{0}"' -f $Path)) -join ' ')
    $psi.UseShellExecute = $false
    $psi.RedirectStandardInput = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    $frameBmp = New-Object System.Drawing.Bitmap($outW, $outH)
    $fg = [System.Drawing.Graphics]::FromImage($frameBmp)
    $fg.InterpolationMode = Get-VidEnum ([System.Drawing.Drawing2D.InterpolationMode]) 'HighQualityBilinear'
    $fg.PixelOffsetMode = Get-VidEnum ([System.Drawing.Drawing2D.PixelOffsetMode]) 'HighQuality'
    $unitPx = Get-VidEnum ([System.Drawing.GraphicsUnit]) 'Pixel'
    $lockRO = Get-VidEnum ([System.Drawing.Imaging.ImageLockMode]) 'ReadOnly'
    $fmt24 = Get-VidEnum ([System.Drawing.Imaging.PixelFormat]) 'Format24bppRgb'
    $frameBytes = New-Object byte[] ($outW * $outH * 3)
    $nFrames = 0
    $started = $false
    try {
        if (-not $proc.Start()) { throw 'ffmpeg could not be started.' }
        $started = $true
        foreach ($seg in $timeline) {
            $n = [Math]::Max(1, [int][Math]::Round($seg.Dur * $fps))
            for ($f = 0; $f -lt $n; $f++) {
                $t = $f / [Math]::Max(1, $n - 1)
                if ($seg.Kind -eq 'pan') {
                    $e = $t * $t * (3.0 - 2.0 * $t)
                    $cx = $seg.A[0] + ($seg.B[0] - $seg.A[0]) * $e
                    $cy = $seg.A[1] + ($seg.B[1] - $seg.A[1]) * $e
                    $cw = $seg.A[2] + ($seg.B[2] - $seg.A[2]) * $e
                    $ch = $seg.A[3] + ($seg.B[3] - $seg.A[3]) * $e
                }
                else {
                    $zoom = 1.0 - 0.04 * $t
                    $cx = $seg.A[0] + $seg.A[2] / 2; $cy = $seg.A[1] + $seg.A[3] / 2
                    $cw = $seg.A[2] * $zoom; $ch = $seg.A[3] * $zoom
                }
                $fg.DrawImage($page, [System.Drawing.Rectangle]::new(0, 0, $outW, $outH),
                    [float]($cx * $scale), [float]($cy * $scale), [float]($cw * $scale), [float]($ch * $scale),
                    $unitPx)
                $bd = $frameBmp.LockBits([System.Drawing.Rectangle]::new(0, 0, $outW, $outH), $lockRO, $fmt24)
                try { [System.Runtime.InteropServices.Marshal]::Copy($bd.Scan0, $frameBytes, 0, $frameBytes.Length) }
                finally { $frameBmp.UnlockBits($bd) }
                $proc.StandardInput.BaseStream.Write($frameBytes, 0, $frameBytes.Length)
                $nFrames++
            }
        }
        $proc.StandardInput.BaseStream.Close()
        if (-not $proc.WaitForExit(120000)) { $proc.Kill(); throw 'ffmpeg did not finish within 2 minutes.' }
        if ($proc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $Path)) {
            Write-Warning "ffmpeg failed (exit code $($proc.ExitCode)) - no video created."
            return $null
        }
        Write-Host ("Video: {0} ({1} frames, {2} s)" -f $Path, $nFrames, [Math]::Round($nFrames / $fps, 1))
        return $Path
    }
    catch {
        if ($started -and -not $proc.HasExited) { $proc.Kill() }
        Write-Warning "Video encoding failed - no video created ($($_.Exception.Message))."
        return $null
    }
    finally {
        $fg.Dispose(); $frameBmp.Dispose(); $page.Dispose()
        if ($proc) { $proc.Dispose() }
    }
}

# =========================================================================== #
# 5 ter. Markdown report (.md)
# =========================================================================== #

function Get-MdEsc {
    param([string]$Text)
    if (-not $Text) { return '' }
    return ($Text -replace '([\\`\[\]])', '\$1')
}

function Write-DiagramMd {
    # the same content as the diagram, in text form: an overview table, then one section per root
    # vserver with the traffic paths as a tree (same graph and node styles as the .vsdx / PDF writers)
    param([string]$Path, $Layout, [string]$DiagramTitle, [string]$ConfName)
    $nodes = $script:G.Nodes
    $pos = $Layout.Pos
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('# ' + (Get-MdEsc $DiagramTitle))
    [void]$sb.AppendLine()
    [void]$sb.AppendLine(('Source: `{0}` - {1} boxes, {2} links' -f $ConfName, $nodes.Count, $script:G.Edges.Count))
    [void]$sb.AppendLine()

    $heads = Get-ColumnHeaders
    $perCol = @{}
    foreach ($n in $nodes.Values) { $perCol[$n.Col] = 1 + $perCol[$n.Col] }
    [void]$sb.AppendLine('| Column | Boxes |')
    [void]$sb.AppendLine('|---|---:|')
    foreach ($col in @($perCol.Keys | Sort-Object)) {
        [void]$sb.AppendLine(('| {0} | {1} |' -f $heads[$col], $perCol[$col]))
    }

    $hasIn = @{}
    foreach ($e in $script:G.Edges) { $hasIn[[string]$e.B] = $true }
    $roots = @($nodes.Keys | Where-Object { -not $hasIn.ContainsKey([string]$_) } |
        Sort-Object { $pos[$_].Col }, { $pos[$_].Y }, { $pos[$_].X })
    $visited = @{}
    $walk = {
        param([string]$Id, [int]$Depth)
        if ($visited.ContainsKey($Id) -or $Depth -gt 24) { return }
        $visited[$Id] = $true
        $n = $nodes[$Id]
        $st = Get-NodeStyle $n
        $line = ('{0}- **{1}**' -f ('  ' * $Depth), (Get-MdEsc $n.Title))
        $details = @($st.Lines | ForEach-Object { Get-MdEsc ([string]$_) }) -join ' - '
        if ($details) { $line += " - $details" }
        [void]$sb.AppendLine($line)
        foreach ($s in @($script:G.Succ[$Id])) { & $walk $s ($Depth + 1) }
    }
    foreach ($r in $roots) {
        $n = $nodes[$r]
        [void]$sb.AppendLine()
        [void]$sb.AppendLine(('## ' + (Get-MdEsc $n.Title)))
        [void]$sb.AppendLine()
        $visited = @{}
        & $walk $r 0
    }
    [System.IO.File]::WriteAllText($Path, $sb.ToString())
}

# =========================================================================== #
# 6. GUI (Windows Forms): list every CS and LB vserver, click one -> its .vsdx
# =========================================================================== #

function Get-CsTargets {
    # LB vservers a CS vserver can send traffic to (policy bindings, CS actions, default target)
    param([string]$CsName)
    $res = New-Object System.Collections.Generic.List[string]
    $cs = $script:Conf.Css[$CsName]
    foreach ($b in $cs.Binds) {
        $t = $b.Target
        if (-not $t) {
            $pol = $script:Conf.CsPolicies[$b.Policy]
            if ($pol -and $pol.Action) {
                $act = $script:Conf.CsActions[$pol.Action]
                if ($act) { $t = $act.Target }
            }
        }
        if ($t -and -not $res.Contains($t)) { $res.Add($t) }
    }
    if ($cs.DefaultLb -and -not $res.Contains($cs.DefaultLb)) { $res.Add($cs.DefaultLb) }
    return , $res
}

$script:GwSummaryCache = @{}               # one full graph build per Gateway vserver, valid until the next conf load

function Get-GwSummary {
    # targets of a Gateway vserver (read from the graph that would be drawn) and the number of bindings
    param([string]$GwName)
    if ($script:GwSummaryCache.ContainsKey($GwName)) { return $script:GwSummaryCache[$GwName] }
    $null = New-Graph -CsFilter @() -IncludeAll $false -LbFilter @() -SkipCs $true -GwFilter @($GwName)
    $targets = New-Object System.Collections.Generic.List[string]
    $bindings = 0
    foreach ($n in $script:G.Nodes.Values) {
        if ($n.Col -eq $COL_POL) { $bindings++ }
        if ($n.Kind -eq 'tgt' -or ($n.Kind -eq 'gw' -and $n.Col -eq $COL_LB)) {
            $first = ''; if (@($n.Lines).Count) { $first = [string]@($n.Lines)[-1] }
            $targets.Add(($n.Title + ' ' + $first).Trim())
        }
    }
    $res = @{ Targets = ($targets -join '; '); Bindings = $bindings }
    $script:GwSummaryCache[$GwName] = $res
    return $res
}

function Get-VserverList {
    # one hashtable per CS / LB vserver: Type Name State Proto Addr Linked Detail
    $parents = @{}
    foreach ($csName in @($script:Conf.Css.Keys)) {
        foreach ($t in (Get-CsTargets $csName)) {
            if (-not $parents.ContainsKey($t)) { $parents[$t] = New-Object System.Collections.Generic.List[string] }
            if (-not $parents[$t].Contains($csName)) { $parents[$t].Add($csName) }
        }
    }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($csName in @($script:Conf.Css.Keys)) {
        $cs = $script:Conf.Css[$csName]
        $targets = Get-CsTargets $csName
        $list.Add(@{ Type = 'CS'; Name = $csName; State = $cs.State; Proto = $cs.Proto; Addr = (Get-Endpoint $cs)
                Linked = ($targets -join ', '); Detail = ("{0} policy binding(s)" -f $cs.Binds.Count) })
    }
    foreach ($lbName in @($script:Conf.Lbs.Keys)) {
        $lb = $script:Conf.Lbs[$lbName]
        $linked = '(direct - not behind a CS vserver)'
        if ($parents.ContainsKey($lbName)) { $linked = ($parents[$lbName] -join ', ') }
        $list.Add(@{ Type = 'LB'; Name = $lbName; State = $lb.State; Proto = $lb.Proto; Addr = (Get-Endpoint $lb)
                Linked = $linked; Detail = ($lb.Members -join ', ') })
    }
    foreach ($gwName in @($script:Conf.Gws.Keys)) {
        $gw = $script:Conf.Gws[$gwName]
        $sum = Get-GwSummary $gwName
        $list.Add(@{ Type = 'GW'; Name = $gwName; State = $gw.State; Proto = $gw.Proto; Addr = (Get-Endpoint $gw)
                Linked = $sum.Targets; Detail = ("{0} policy / binding(s)" -f $sum.Bindings) })
    }
    return , $list
}

function New-Ctl {
    param([string]$Type, [hashtable]$Props = @{})
    $ctl = New-Object ('System.Windows.Forms.' + $Type)
    foreach ($k in $Props.Keys) { $ctl.$k = $Props[$k] }
    return $ctl
}

function Show-GuiMessage {
    param([string]$Text, [string]$Icon = 'Information')
    [void][System.Windows.Forms.MessageBox]::Show($Text, 'NetScaler to Visio', 'OK', $Icon)
}

function Set-GuiStatus {
    param([string]$Text)
    $script:Ui.Status.Text = $Text
    [System.Windows.Forms.Application]::DoEvents()
}

function Update-GuiList {
    $ui = $script:Ui
    $needle = $ui.TxtFilter.Text.Trim()
    $ui.Busy = $true
    $ui.List.BeginUpdate()
    $ui.List.Items.Clear()
    $nCs = 0; $nLb = 0; $nGw = 0
    foreach ($d in $script:GuiItems) {
        if ($needle) {
            $hay = (@($d.Type, $d.Name, $d.Proto, $d.Addr, $d.Linked, $d.Detail) -join ' ')
            if ($hay.IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $item = New-Object System.Windows.Forms.ListViewItem([string]$d.Type)
        foreach ($txt in @($d.Name, $d.State, $d.Proto, $d.Addr, $d.Linked, $d.Detail)) { [void]$item.SubItems.Add([string]$txt) }
        $item.Tag = $d
        if ($d.Type -eq 'CS') { $item.Group = $ui.GrpCs; $nCs++ }
        elseif ($d.Type -eq 'GW') { $item.Group = $ui.GrpGw; $nGw++ }
        else { $item.Group = $ui.GrpLb; $nLb++ }
        if ($d.State -ne 'ENABLED') { $item.ForeColor = [System.Drawing.Color]::Firebrick }
        [void]$ui.List.Items.Add($item)
    }
    $ui.List.EndUpdate()
    $ui.Busy = $false
    Set-GuiStatus ("{0}: showing {1} CS, {2} LB and {3} Gateway vserver(s)." -f $script:ConfName, $nCs, $nLb, $nGw)
}

function Import-GuiConf {
    param([string]$Path)
    $ui = $script:Ui
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { Show-GuiMessage "File not found:`n$Path" 'Warning'; return }
    try {
        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $full = (Resolve-Path -LiteralPath $Path).ProviderPath
        $script:Conf = Read-NsConf $full
        $script:ConfName = [System.IO.Path]::GetFileName($full)
        $script:ConfFull = $full
        $ui.TxtConf.Text = $full
        if (-not $ui.TxtOut.Text) { $ui.TxtOut.Text = [System.IO.Path]::GetDirectoryName($full) }
        $script:GwSummaryCache = @{}
        $script:GuiItems = Get-VserverList
        Update-GuiList
        if ($script:GuiItems.Count -eq 0) { Show-GuiMessage 'No "add cs vserver" / "add lb vserver" found in this file.' 'Warning' }
    }
    catch { Show-GuiMessage ("Could not read the configuration:`n" + $_.Exception.Message) 'Error' }
    finally { $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

function Invoke-GuiGenerate {
    param($Items, [bool]$Combined = $false)
    $ui = $script:Ui
    $sel = @($Items)
    if ($sel.Count -eq 0) { Set-GuiStatus 'Select at least one vserver first.'; return }
    if (-not $script:Conf) { Set-GuiStatus 'Load an ns.conf first.'; return }
    $outDir = $ui.TxtOut.Text.Trim()
    if (-not $outDir) { $outDir = [System.IO.Path]::GetDirectoryName($script:ConfFull) }
    try {
        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        if (-not (Test-Path -LiteralPath $outDir -PathType Container)) { $null = New-Item -ItemType Directory -Path $outDir -Force }
        $details = [bool]$ui.ChkDetails.Checked
        $makeVsdx = [bool]$ui.ChkVsdx.Checked; $makePdf = [bool]$ui.ChkPdf.Checked
        $makeVideo = [bool]$ui.ChkVideo.Checked; $makeMd = [bool]$ui.ChkMd.Checked
        if (-not $makeVsdx -and -not $makePdf -and -not $makeVideo -and -not $makeMd) { Set-GuiStatus 'Tick at least one output: Visio (.vsdx), PDF, Markdown (.md) and / or video (MP4).'; return }
        $base = [System.IO.Path]::GetFileNameWithoutExtension($script:ConfName)
        $created = New-Object System.Collections.Generic.List[string]

        if ($Combined) {
            $csNames = @($sel | Where-Object { $_.Type -eq 'CS' } | ForEach-Object { $_.Name })
            $lbNames = @($sel | Where-Object { $_.Type -eq 'LB' } | ForEach-Object { $_.Name })
            $gwNames = @($sel | Where-Object { $_.Type -eq 'GW' } | ForEach-Object { $_.Name })
            $file = Join-Path $outDir ('{0}_selection_{1}.vsdx' -f $base, (Get-Date).ToString('yyyyMMdd_HHmmss', $Inv))
            foreach ($f in (Invoke-DiagramBuild -CsFilter $csNames -IncludeAll $false -LbFilter $lbNames -SkipCs ($csNames.Count -eq 0) `
                        -DiagramTitle 'Citrix NetScaler - selected virtual servers' -OutFile $file -Details $details -MakeVsdx $makeVsdx -MakePdf $makePdf `
                        -GwFilter $gwNames -MakeVideo $makeVideo -MakeMd $makeMd)) { $created.Add($f) }
        }
        else {
            foreach ($d in $sel) {
                $csNames = @(); $lbNames = @(); $gwNames = @()
                if ($d.Type -eq 'CS') { $csNames = @($d.Name); $ttl = "Citrix NetScaler - Content Switching vserver $($d.Name)" }
                elseif ($d.Type -eq 'GW') { $gwNames = @($d.Name); $ttl = "Citrix NetScaler - Gateway vserver $($d.Name)" }
                else { $lbNames = @($d.Name); $ttl = "Citrix NetScaler - Load Balancing vserver $($d.Name)" }
                $file = Join-Path $outDir ('{0}_{1}_{2}.vsdx' -f $base, $d.Type, (Get-SafeName $d.Name))
                foreach ($f in (Invoke-DiagramBuild -CsFilter $csNames -IncludeAll $false -LbFilter $lbNames -SkipCs ($csNames.Count -eq 0) `
                            -DiagramTitle $ttl -OutFile $file -Details $details -MakeVsdx $makeVsdx -MakePdf $makePdf `
                            -GwFilter $gwNames -MakeVideo $makeVideo -MakeMd $makeMd)) { $created.Add($f) }
            }
        }
        $ui.LastDir = $outDir
        if ($created.Count -eq 1) { Set-GuiStatus ("Created: " + $created[0]) }
        elseif ($created.Count -eq 2 -and $sel.Count -eq 1) { Set-GuiStatus ("Created: " + $created[0] + "  +  " + [System.IO.Path]::GetFileName($created[1])) }
        else { Set-GuiStatus ("Created {0} files in {1}" -f $created.Count, $outDir) }
        if ($ui.ChkOpen.Checked) {
            # open the Visio files, or the PDFs when no Visio file was asked for
            $toOpen = @($created | Where-Object { $_ -like '*.vsdx' })
            if ($toOpen.Count -eq 0) { $toOpen = @($created) }
            if ($toOpen.Count -le 3) { foreach ($f in $toOpen) { Start-Process -FilePath $f } }
            else { Set-GuiStatus ("Created {0} files in {1} (not opened automatically: more than 3)" -f $created.Count, $outDir) }
        }
    }
    catch { Show-GuiMessage ("Could not create the Visio file:`n" + $_.Exception.Message) 'Error' }
    finally { $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

function Show-Gui {
    param([string]$InitialConf, [string]$InitialOutDir, [bool]$InitialDetails, [bool]$InitialVsdx = $false, [bool]$InitialPdf = $false)

    if (-not ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)) {
        throw 'The GUI (-Gui) needs Windows: it is built with Windows Forms.'
    }
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $ui = @{ Busy = $false; InitialConf = $InitialConf; LastDir = '' }
    $script:Ui = $ui
    $script:GuiItems = @()

    $ui.Form = New-Ctl 'Form' @{ Text = 'NetScaler ns.conf -> Visio diagrams'; StartPosition = 'CenterScreen'
        Size = (New-Object System.Drawing.Size(1150, 720)); MinimumSize = (New-Object System.Drawing.Size(900, 540))
        Font = (New-Object System.Drawing.Font('Segoe UI', 9)) }

    # ---- layout: header block / list / buttons / status ----
    $main = New-Ctl 'TableLayoutPanel' @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 4 }
    [void]$main.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 158)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 46)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 28)))
    $ui.Form.Controls.Add($main)

    # ---- header: file / folder / filter / options ----
    $hdr = New-Ctl 'TableLayoutPanel' @{ Dock = 'Fill'; ColumnCount = 4; RowCount = 4 }
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Absolute', 100)))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Absolute', 90)))
    for ($r = 0; $r -lt 3; $r++) { [void]$hdr.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 31))) }
    [void]$hdr.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 62)))

    $ui.TxtConf = New-Ctl 'TextBox' @{ Anchor = 'Left,Right'; Text = $InitialConf }
    $ui.BtnBrowse = New-Ctl 'Button' @{ Text = 'Browse...'; Dock = 'Fill' }
    $ui.BtnLoad = New-Ctl 'Button' @{ Text = 'Load / reload'; Dock = 'Fill' }
    $ui.TxtOut = New-Ctl 'TextBox' @{ Anchor = 'Left,Right'; Text = $InitialOutDir }
    $ui.BtnOut = New-Ctl 'Button' @{ Text = 'Browse...'; Dock = 'Fill' }
    $ui.TxtFilter = New-Ctl 'TextBox' @{ Anchor = 'Left,Right' }
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'ns.conf file:'; AutoSize = $true; Anchor = 'Left' }), 0, 0)
    $hdr.Controls.Add($ui.TxtConf, 1, 0); $hdr.Controls.Add($ui.BtnBrowse, 2, 0); $hdr.Controls.Add($ui.BtnLoad, 3, 0)
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'Output folder:'; AutoSize = $true; Anchor = 'Left' }), 0, 1)
    $hdr.Controls.Add($ui.TxtOut, 1, 1); $hdr.Controls.Add($ui.BtnOut, 2, 1)
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'Filter:'; AutoSize = $true; Anchor = 'Left' }), 0, 2)
    $hdr.Controls.Add($ui.TxtFilter, 1, 2)

    $opts = New-Ctl 'FlowLayoutPanel' @{ Dock = 'Fill'; FlowDirection = 'LeftToRight'; WrapContents = $true }
    $ui.ChkClick = New-Ctl 'CheckBox' @{ Text = 'Create the file as soon as I click a vserver'; AutoSize = $true; Checked = $false }
    $ui.ChkDetails = New-Ctl 'CheckBox' @{ Text = 'Show LB details (method / persistence / backup / ports)'; AutoSize = $true; Checked = $InitialDetails }
    $ui.ChkOpen = New-Ctl 'CheckBox' @{ Text = 'Open after creation'; AutoSize = $true; Checked = $false }
    $ui.ChkVsdx = New-Ctl 'CheckBox' @{ Text = 'Create Visio file (.vsdx)'; AutoSize = $true; Checked = $InitialVsdx }
    $ui.ChkPdf = New-Ctl 'CheckBox' @{ Text = 'Create PDF'; AutoSize = $true; Checked = $InitialPdf }
    $ui.ChkMd = New-Ctl 'CheckBox' @{ Text = 'Create Markdown report (.md)'; AutoSize = $true; Checked = $false }
    $ui.ChkVideo = New-Ctl 'CheckBox' @{ Text = 'Create video (MP4, ffmpeg)'; AutoSize = $true; Checked = $false }
    $opts.Controls.Add($ui.ChkVsdx); $opts.Controls.Add($ui.ChkPdf); $opts.Controls.Add($ui.ChkMd); $opts.Controls.Add($ui.ChkVideo); $opts.Controls.Add($ui.ChkOpen)
    $opts.Controls.Add($ui.ChkClick); $opts.Controls.Add($ui.ChkDetails)
    $hdr.Controls.Add($opts, 0, 3)
    $hdr.SetColumnSpan($opts, 4)
    $main.Controls.Add($hdr, 0, 0)

    # ---- list ----
    $ui.List = New-Ctl 'ListView' @{ Dock = 'Fill'; View = 'Details'; FullRowSelect = $true; GridLines = $true
        HideSelection = $false; MultiSelect = $true; ShowGroups = $true }
    foreach ($col in @(@('Type', 50), @('Name', 190), @('State', 80), @('Protocol', 70), @('VIP : port', 170), @('Linked to', 260), @('Backends / policies', 520))) {
        [void]$ui.List.Columns.Add($col[0], $col[1])
    }
    $ui.GrpCs = New-Object System.Windows.Forms.ListViewGroup('Content switching virtual servers', 'Left')
    $ui.GrpLb = New-Object System.Windows.Forms.ListViewGroup('Load balancing virtual servers', 'Left')
    $ui.GrpGw = New-Object System.Windows.Forms.ListViewGroup('NetScaler Gateway (VPN) virtual servers', 'Left')
    [void]$ui.List.Groups.Add($ui.GrpCs)
    [void]$ui.List.Groups.Add($ui.GrpLb)
    [void]$ui.List.Groups.Add($ui.GrpGw)
    $main.Controls.Add($ui.List, 0, 1)

    # ---- buttons ----
    $bar = New-Ctl 'FlowLayoutPanel' @{ Dock = 'Fill'; FlowDirection = 'LeftToRight'; WrapContents = $false; Padding = (New-Object System.Windows.Forms.Padding(3, 6, 3, 3)) }
    $ui.BtnCreate = New-Ctl 'Button' @{ Text = 'Create Visio for selection (one file each)'; AutoSize = $true }
    $ui.BtnCombined = New-Ctl 'Button' @{ Text = 'Create ONE diagram for the selection'; AutoSize = $true }
    $ui.BtnFolder = New-Ctl 'Button' @{ Text = 'Open output folder'; AutoSize = $true }
    $bar.Controls.Add($ui.BtnCreate); $bar.Controls.Add($ui.BtnCombined); $bar.Controls.Add($ui.BtnFolder)
    $main.Controls.Add($bar, 0, 2)

    $ui.Status = New-Ctl 'Label' @{ Dock = 'Fill'; TextAlign = 'MiddleLeft'; Text = 'Choose an ns.conf file.' }
    $main.Controls.Add($ui.Status, 0, 3)

    # ---- events ----
    $ui.BtnBrowse.Add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = 'Select the NetScaler configuration (ns.conf)'
            $dlg.Filter = 'NetScaler configuration (ns.conf;*.conf)|ns.conf;*.conf|All files (*.*)|*.*'
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { Import-GuiConf $dlg.FileName }
        })
    $ui.BtnLoad.Add_Click({ Import-GuiConf $script:Ui.TxtConf.Text.Trim() })
    $ui.TxtConf.Add_KeyDown({
            param($sender, $e)
            if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.SuppressKeyPress = $true; Import-GuiConf $script:Ui.TxtConf.Text.Trim() }
        })
    $ui.BtnOut.Add_Click({
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = 'Folder where the .vsdx files are created'
            if ($script:Ui.TxtOut.Text) { $dlg.SelectedPath = $script:Ui.TxtOut.Text }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $script:Ui.TxtOut.Text = $dlg.SelectedPath }
        })
    $ui.TxtFilter.Add_TextChanged({ if ($script:GuiItems) { Update-GuiList } })
    $ui.ChkClick.Add_CheckedChanged({ $script:Ui.List.MultiSelect = (-not $script:Ui.ChkClick.Checked) })

    # click (single selection) -> create immediately
    $ui.List.Add_ItemSelectionChanged({
            param($sender, $e)
            $u = $script:Ui
            if ($e.IsSelected -and $u.ChkClick.Checked -and -not $u.Busy) { Invoke-GuiGenerate @($e.Item.Tag) $false }
        })
    # double click -> create (when "create on click" is off)
    $ui.List.Add_DoubleClick({
            $u = $script:Ui
            if (-not $u.ChkClick.Checked -and $u.List.SelectedItems.Count -gt 0) {
                Invoke-GuiGenerate @($u.List.SelectedItems | ForEach-Object { $_.Tag }) $false
            }
        })
    $ui.BtnCreate.Add_Click({
            $u = $script:Ui
            Invoke-GuiGenerate @($u.List.SelectedItems | ForEach-Object { $_.Tag }) $false
        })
    $ui.BtnCombined.Add_Click({
            $u = $script:Ui
            Invoke-GuiGenerate @($u.List.SelectedItems | ForEach-Object { $_.Tag }) $true
        })
    $ui.BtnFolder.Add_Click({
            $u = $script:Ui
            $dir = $u.TxtOut.Text.Trim()
            if ($dir -and (Test-Path -LiteralPath $dir -PathType Container)) { Start-Process -FilePath $dir }
            else { Set-GuiStatus 'The output folder does not exist yet.' }
        })
    $ui.Form.Add_Shown({
            $u = $script:Ui
            if ($u.InitialConf) { Import-GuiConf $u.InitialConf }
        })

    [void]$ui.Form.ShowDialog()
}

# =========================================================================== #
# 7. Main
# =========================================================================== #

if ($MyInvocation.InvocationName -eq '.') { return }      # dot-sourced: only load the functions

if ($Gui) {
    $startDir = ''
    if ($OutputPath) {
        $startDir = $OutputPath
        if ($startDir -match '\.vsdx$') { $startDir = Split-Path -Path $startDir -Parent }
    }
    Show-Gui -InitialConf $ConfPath -InitialOutDir $startDir -InitialDetails ([bool]$LbDetails) `
        -InitialVsdx ([bool]($Pdf -and -not $PdfOnly)) -InitialPdf ([bool]($Pdf -or $PdfOnly))
    return
}

if (-not (Test-Path -LiteralPath $ConfPath -PathType Leaf)) {
    throw "File not found: $ConfPath"
}

$script:Conf = Read-NsConf $ConfPath
$script:ConfName = [System.IO.Path]::GetFileName($ConfPath)

# "-LbVserver a,b" arrives as ONE string when the script is started with 'powershell -File' / from cmd.exe,
# so split on commas / semicolons as well
$CsVserver = @($CsVserver | ForEach-Object { $_ -split '[,;]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$LbVserver = @($LbVserver | ForEach-Object { $_ -split '[,;]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$GwVserver = @($GwVserver | ForEach-Object { $_ -split '[,;]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

if (($LbOnly -or $GwOnly) -and $CsVserver) { throw '-CsVserver cannot be combined with -LbOnly / -GwOnly.' }
if ($GwVserver) {
    $missingGw = @($GwVserver | Where-Object { -not $script:Conf.Gws.Contains($_) })
    if ($missingGw.Count -gt 0) { throw "Gateway (VPN) vserver(s) not found: $($missingGw -join ', ')" }
}
if ($GwOnly -and $script:Conf.Gws.Count -eq 0) { throw "No 'add vpn vserver' (NetScaler Gateway) found in the file." }
if ($LbVserver) {
    $missingLb = @($LbVserver | Where-Object { -not $script:Conf.Lbs.Contains($_) })
    if ($missingLb.Count -gt 0) { throw "LB vserver(s) not found: $($missingLb -join ', ')" }
}
if (-not $LbOnly -and -not $LbVserver -and -not $GwOnly -and -not $GwVserver -and $script:Conf.Css.Count -eq 0 -and -not $All) {
    throw "No 'add cs vserver' found in the file. Use -LbOnly (all LB vservers), -LbVserver <name>, -GwOnly (Gateway vservers) or -GwVserver <name>."
}
if (-not $PSBoundParameters.ContainsKey('Title')) {
    if ($GwOnly -and -not $LbOnly) { $Title = 'Citrix NetScaler - Gateway topology' }
    elseif ($LbOnly -and -not $GwOnly) { $Title = 'Citrix NetScaler - Load Balancing topology' }
}
if ($CsVserver) {
    $missing = @($CsVserver | Where-Object { -not $script:Conf.Css.Contains($_) })
    if ($missing.Count -gt 0) { throw "CS vserver(s) not found: $($missing -join ', ')" }
}

if (-not $OutputPath) {
    $full = (Resolve-Path -LiteralPath $ConfPath).ProviderPath
    $OutputPath = [System.IO.Path]::ChangeExtension($full, '.vsdx')
}
elseif (-not [System.IO.Path]::IsPathRooted($OutputPath)) {
    $OutputPath = Join-Path (Get-Location).ProviderPath $OutputPath
}

# output formats: .vsdx by default, -Pdf adds a PDF, -PdfOnly (or an -OutputPath ending in .pdf) writes only the PDF
$makePdf = [bool]($Pdf -or $PdfOnly)
$makeVsdx = -not [bool]$PdfOnly
$makeVideo = [bool]$Video
$makeMd = [bool]$Md
if ($OutputPath -match '\.pdf$') { $makePdf = $true; $makeVsdx = $false }
if ($OutputPath -match '\.mp4$') { $makeVideo = $true; $makeVsdx = $false; $makePdf = $false }
if ($OutputPath -match '\.md$') { $makeMd = $true; $makeVsdx = $false; $makePdf = $false; $makeVideo = $false }
$drawAllLb = ([bool]$All) -or ([bool]$LbOnly -and -not $LbVserver)
$drawAllGw = [bool]$GwOnly -and -not $GwVserver
$written = Invoke-DiagramBuild -CsFilter $CsVserver -IncludeAll $drawAllLb -LbFilter $LbVserver -SkipCs ([bool]($LbOnly -or $GwOnly)) `
    -DiagramTitle $Title -OutFile $OutputPath -Details ([bool]$LbDetails) -MakeVsdx $makeVsdx -MakePdf $makePdf `
    -GwFilter $GwVserver -IncludeAllGw $drawAllGw -MakeVideo $makeVideo -MakeMd $makeMd

# number of distinct nodes per kind, counted in one pass over the graph
$kindTitles = @{}
foreach ($n in $script:G.Nodes.Values) {
    if (-not $kindTitles.ContainsKey($n.Kind)) { $kindTitles[$n.Kind] = New-Object 'System.Collections.Generic.HashSet[string]' }
    [void]$kindTitles[$n.Kind].Add($n.Title)
}
$nKind = { param($k) if ($kindTitles.ContainsKey($k)) { $kindTitles[$k].Count } else { 0 } }
$summary = "{0} CS vservers, {1} policies, {2} LB vservers, {3} services/groups, {4} servers, {5} links" -f `
    (& $nKind 'cs'), (& $nKind 'pol'), (& $nKind 'lb'), (& $nKind 'svc'), (& $nKind 'srv'), $script:G.Edges.Count
if ((& $nKind 'gw') -gt 0) { $summary = ("{0} Gateway/authentication vservers, {1} targets, " -f (& $nKind 'gw'), (& $nKind 'tgt')) + $summary }
if ($written.Count -gt 0) { Write-Host ("Wrote {0}: {1}" -f ($written -join ' + '), $summary) } else { Write-Host ("Nothing written: " + $summary) }
