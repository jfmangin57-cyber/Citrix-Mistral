# =====================================================================
#  Export-NetScalerConfig.ps1
# ---------------------------------------------------------------------
#  Analyse un fichier ns.conf Citrix ADC / NetScaler et extrait :
#    - Les serveurs virtuels de Load Balancing    (add lb vserver)
#    - Les serveurs virtuels de Content Switching (add cs vserver)
#    - Les Citrix Gateway / VPN vServers          (add vpn vserver)
#    - Les services et service groups associes
#
#  Genere : rapport .md, document Word .docx (Open XML), .pdf et
#           diagramme Visio .vsdx (Open XML).
#
#  Une interface graphique (WinForms) est lancee par defaut.
#  Mode ligne de commande : -ConfigFile <chemin> [-OutputDir <dossier>]
#
#  Compatible Windows PowerShell 5.1 et PowerShell 7+
#  Aucune dependance externe obligatoire (Office non requis).
# =====================================================================
<#
.SYNOPSIS
    Extrait la configuration Load Balancing / Content Switching / Citrix Gateway
    d'un fichier ns.conf NetScaler et genere des rapports MD, DOCX, PDF et VSDX.

.EXAMPLE
    .\Export-NetScalerConfig.ps1
        (lance l'interface graphique)

.EXAMPLE
    .\Export-NetScalerConfig.ps1 -ConfigFile C:\conf\ns.conf -OutputDir C:\out -Formats md,docx,pdf,vsdx -NoGui
#>
param(
    [string]$ConfigFile,
    [string]$OutputDir,
    [string[]]$Formats = @('md', 'docx', 'pdf', 'vsdx', 'html'),
    [switch]$NoGui,
    [switch]$Gui
)

$ErrorActionPreference = 'Stop'
$script:LogBox = $null

# =====================================================================
#  LOG
# =====================================================================
function Write-Log {
    param([string]$Message, [switch]$Warn)
    $stamp = Get-Date -Format 'HH:mm:ss'
    if ($script:LogBox) {
        $script:LogBox.AppendText("[$stamp] $Message`r`n") | Out-Null
        $script:LogBox.SelectionStart = $script:LogBox.Text.Length
        $script:LogBox.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }
    if ($Warn) { Write-Host "[$stamp] $Message" -ForegroundColor Yellow }
    else       { Write-Host "[$stamp] $Message" }
}

# =====================================================================
#  HELPERS
# =====================================================================
function ConvertTo-XmlText([string]$s) {
    if ($null -eq $s) { return '' }
    return ($s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;'))
}

function ConvertTo-MdText([string]$s) {
    if ($null -eq $s) { return '' }
    return ($s.Replace('|', '\|').Replace("`n", ' ').Replace("`r", ''))
}

function Split-NsParams([string]$Text) {
    $h = @{}
    $rx = [regex]'-(?<k>[A-Za-z][A-Za-z0-9]*)\s+(?:"(?<v1>(?:[^"\\]|\\.)*)"|(?<v2>\S+))'
    foreach ($m in $rx.Matches($Text)) {
        $k = $m.Groups['k'].Value.ToLower()
        if ($m.Groups['v1'].Success) { $v = $m.Groups['v1'].Value.Replace('\"', '"') } else { $v = $m.Groups['v2'].Value }
        $h[$k] = $v
    }
    return $h
}

function New-OpenXmlZip([string]$Path, [hashtable]$Parts) {
    Add-Type -AssemblyName System.IO.Compression | Out-Null
    Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $fs  = [System.IO.File]::Create($Path)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($key in $Parts.Keys) {
            $entry = $zip.CreateEntry($key)
            $stream = $entry.Open()
            $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($Parts[$key])
            $writer.Dispose()
        }
    }
    finally { $zip.Dispose(); $fs.Dispose() }
}

# =====================================================================
#  PARSING ns.conf
# =====================================================================
function ConvertTo-NetScalerInventory {
    param([string]$ConfigPath)

    if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Fichier introuvable : $ConfigPath" }

    $inv = @{
        SourceFile         = (Resolve-Path -LiteralPath $ConfigPath).Path
        GeneratedOn        = Get-Date
        LbVservers         = [ordered]@{}
        CsVservers         = [ordered]@{}
        GatewayVservers    = [ordered]@{}
        Services           = [ordered]@{}
        ServiceGroups      = [ordered]@{}
        Servers            = [ordered]@{}
        CsActions          = [ordered]@{}
        CsPolicies         = [ordered]@{}
        VpnSessionPolicies = [ordered]@{}
        VpnSessionActions  = [ordered]@{}
    }

    $resolvedPath = (Resolve-Path -LiteralPath $ConfigPath).Path
    $rawLines = [System.IO.File]::ReadAllLines($resolvedPath)
    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($line in $rawLines) {
        $t = $line.TrimEnd()
        if ($t -match '\\$' -and $lines.Count -gt 0) {
            $lines[$lines.Count - 1] = $lines[$lines.Count - 1] + ' ' + $t.TrimEnd('\').Trim()
        }
        else { $lines.Add($t) }
    }

    foreach ($line in $lines) {
        if ($line -match '^\s*#' -or $line -match '^\s*$') { continue }

        # ---------------- Serveurs physiques ----------------
        if ($line -match '^\s*add\s+server\s+(?<name>\S+)\s+(?<ip>\d{1,3}(?:\.\d{1,3}){3})') {
            $inv.Servers[$Matches['name']] = $Matches['ip']
            continue
        }

        # ---------------- Services ----------------
        if ($line -match '^\s*add\s+service\s+(?<name>\S+)\s+(?<srv>\S+)\s+(?<type>\S+)(?<rest>.*)$') {
            $_n = $Matches['name']; $_srv = $Matches['srv']; $_t = $Matches['type']; $_rest = $Matches['rest']
            $p = Split-NsParams $_rest
            $port = ''
            $restTrim = $_rest.Trim()
            if ($restTrim) {
                $tokens = $restTrim -split '\s+'
                if ($tokens[0] -match '^\d+$') { $port = $tokens[0] }
            }
            $inv.Services[$_n] = @{
                Name = $_n; ServerOrIp = $_srv; Type = $_t
                Port = $port; State = if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { 'DISABLED' } else { 'ENABLED' }
                Comment = $p['comment']; BoundTo = [System.Collections.Generic.List[string]]::new()
            }
            continue
        }

        # ---------------- Service Groups ----------------
        if ($line -match '^\s*add\s+serviceGroup\s+(?<name>\S+)\s+(?<type>\S+)(?<rest>.*)$') {
            $p = Split-NsParams $Matches['rest']
            $inv.ServiceGroups[$Matches['name']] = @{
                Name = $Matches['name']; Type = $Matches['type']
                State = if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { 'DISABLED' } else { 'ENABLED' }
                Members = [System.Collections.Generic.List[string]]::new()
                BoundTo = [System.Collections.Generic.List[string]]::new()
            }
            continue
        }
        if ($line -match '^\s*bind\s+serviceGroup\s+(?<sg>\S+)\s+(?<member>\S+)(?<rest>.*)$') {
            $_sg = $Matches['sg']; $_mem = $Matches['member']; $_rest = $Matches['rest']
            if ($inv.ServiceGroups.Contains($_sg)) {
                $restTrim = $_rest.Trim()
                $port = ''
                if ($restTrim) {
                    $tokens = $restTrim -split '\s+'
                    if ($tokens[0] -match '^\d+$') { $port = $tokens[0] }
                }
                $m = $_mem; if ($port) { $m = "${m}:$port" }
                $inv.ServiceGroups[$_sg].Members.Add($m)
            }
            continue
        }

        # ---------------- LB vServers ----------------
        if ($line -match '^\s*add\s+lb\s+vserver\s+(?<name>\S+)\s+(?<type>\S+)\s+(?<ip>\S+)(?<rest>.*)$') {
            $_n = $Matches['name']; $_t = $Matches['type']; $_ip = $Matches['ip']
            $rest = $Matches['rest']; $port = ''
            $restTrim = $rest.Trim()
            if ($restTrim) {
                $tokens = $restTrim -split '\s+'
                if ($tokens[0] -match '^(\d+|\*)$') { $port = $tokens[0]; $rest = ' ' + ($tokens[1..($tokens.Count-1)] -join ' ') }
            }
            $p = Split-NsParams $rest
            $inv.LbVservers[$_n] = @{
                Name = $_n; Type = $_t; IP = $_ip; Port = $port
                State = if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { 'DISABLED' } else { 'ENABLED' }
                Comment = $p['comment']; Method = $p['lbmethod']; Persist = $p['persistencetype']
                Members = [System.Collections.Generic.List[string]]::new()
            }
            continue
        }
        if ($line -match '^\s*set\s+lb\s+vserver\s+(?<name>\S+)(?<rest>.*)$') {
            if ($inv.LbVservers.Contains($Matches['name'])) {
                $p = Split-NsParams $Matches['rest']
                $vs = $inv.LbVservers[$Matches['name']]
                if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { $vs.State = 'DISABLED' }
                if ($p['lbmethod']) { $vs.Method = $p['lbmethod'] }
                if ($p['persistencetype']) { $vs.Persist = $p['persistencetype'] }
                if ($p['comment']) { $vs.Comment = $p['comment'] }
            }
            continue
        }
        if ($line -match '^\s*bind\s+lb\s+vserver\s+(?<vs>\S+)(?<rest>.*)$') {
            $_vs = $Matches['vs']; $_rest = $Matches['rest']
            if ($inv.LbVservers.Contains($_vs)) {
                $rest = $_rest; $target = ''
                $p = Split-NsParams $rest
                if ($p['servicename']) { $target = $p['servicename'] }
                else {
                    $restTrim = $rest.Trim()
                    if ($restTrim) {
                        $tokens = $restTrim -split '\s+'
                        if (-not $tokens[0].StartsWith('-')) { $target = $tokens[0] }
                    }
                }
                if ($target -and -not $inv.LbVservers[$_vs].Members.Contains($target)) {
                    $inv.LbVservers[$_vs].Members.Add($target)
                }
            }
            continue
        }
        if ($line -match '^\s*unbind\s+lb\s+vserver\s+(?<vs>\S+)\s+(?<target>\S+)') {
            if ($inv.LbVservers.Contains($Matches['vs'])) {
                [void]$inv.LbVservers[$Matches['vs']].Members.Remove($Matches['target'])
            }
            continue
        }

        # ---------------- CS vServers ----------------
        if ($line -match '^\s*add\s+cs\s+vserver\s+(?<name>\S+)\s+(?<type>\S+)\s+(?<ip>\S+)(?<rest>.*)$') {
            $_n = $Matches['name']; $_t = $Matches['type']; $_ip = $Matches['ip']
            $rest = $Matches['rest']; $port = ''
            $restTrim = $rest.Trim()
            if ($restTrim) {
                $tokens = $restTrim -split '\s+'
                if ($tokens[0] -match '^(\d+|\*)$') { $port = $tokens[0]; $rest = ' ' + ($tokens[1..($tokens.Count-1)] -join ' ') }
            }
            $p = Split-NsParams $rest
            $inv.CsVservers[$_n] = @{
                Name = $_n; Type = $_t; IP = $_ip; Port = $port
                State = if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { 'DISABLED' } else { 'ENABLED' }
                Comment = $p['comment']; Targets = [System.Collections.Generic.List[string]]::new()
                Policies = [System.Collections.Generic.List[hashtable]]::new()
                DefaultLB = $p['defaultlbvserver']
            }
            continue
        }
        if ($line -match '^\s*set\s+cs\s+vserver\s+(?<name>\S+)(?<rest>.*)$') {
            if ($inv.CsVservers.Contains($Matches['name'])) {
                $p = Split-NsParams $Matches['rest']
                $vs = $inv.CsVservers[$Matches['name']]
                if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { $vs.State = 'DISABLED' }
                if ($p['targetlbvserver'] -and -not $vs.Targets.Contains($p['targetlbvserver'])) { $vs.Targets.Add($p['targetlbvserver']) }
                if ($p['defaultlbvserver']) { $vs.DefaultLB = $p['defaultlbvserver'] }
            }
            continue
        }
        if ($line -match '^\s*bind\s+cs\s+vserver\s+(?<vs>\S+)(?<rest>.*)$') {
            if ($inv.CsVservers.Contains($Matches['vs'])) {
                $p = Split-NsParams $Matches['rest']
                if ($p['policyname']) {
                    $inv.CsVservers[$Matches['vs']].Policies.Add(@{
                        Policy = $p['policyname']; Priority = $p['priority']; Type = $p['type']; Bindpoint = $p['bindpoint']
                    })
                }
                if ($p['targetlbvserver'] -and -not $inv.CsVservers[$Matches['vs']].Targets.Contains($p['targetlbvserver'])) {
                    $inv.CsVservers[$Matches['vs']].Targets.Add($p['targetlbvserver'])
                }
            }
            continue
        }

        # ---------------- CS actions / policies ----------------
        if ($line -match '^\s*add\s+cs\s+action\s+(?<name>\S+)(?<rest>.*)$') {
            $p = Split-NsParams $Matches['rest']
            $target = $p['targetlbvserver']; if (-not $target) { $target = $p['targetvserver'] }
            $inv.CsActions[$Matches['name']] = @{ Name = $Matches['name']; TargetLB = $target; Type = $p['type'] }
            continue
        }
        if ($line -match '^\s*add\s+cs\s+policy\s+(?<name>\S+)(?<rest>.*)$') {
            $p = Split-NsParams $Matches['rest']
            $inv.CsPolicies[$Matches['name']] = @{ Name = $Matches['name']; Rule = $p['rule']; Action = $p['action'] }
            continue
        }

        # ---------------- Gateway (VPN) vServers ----------------
        if ($line -match '^\s*add\s+vpn\s+vserver\s+(?<name>\S+)\s+(?<type>\S+)\s+(?<ip>\S+)(?<rest>.*)$') {
            $_n = $Matches['name']; $_t = $Matches['type']; $_ip = $Matches['ip']
            $rest = $Matches['rest']; $port = ''
            $restTrim = $rest.Trim()
            if ($restTrim) {
                $tokens = $restTrim -split '\s+'
                if ($tokens[0] -match '^(\d+|\*)$') { $port = $tokens[0]; $rest = ' ' + ($tokens[1..($tokens.Count-1)] -join ' ') }
            }
            $p = Split-NsParams $rest
            $inv.GatewayVservers[$_n] = @{
                Name = $_n; Type = $_t; IP = $_ip; Port = $port
                State = if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { 'DISABLED' } else { 'ENABLED' }
                Comment = $p['comment']; Fqdn = $p['fqdn']
                SessionPolicies = [System.Collections.Generic.List[hashtable]]::new()
                AuthPolicies    = [System.Collections.Generic.List[hashtable]]::new()
                UrlPolicies     = [System.Collections.Generic.List[hashtable]]::new()
                TrafficPolicies = [System.Collections.Generic.List[hashtable]]::new()
                StaServers      = [System.Collections.Generic.List[string]]::new()
                PortalTheme     = ''
            }
            continue
        }
        if ($line -match '^\s*set\s+vpn\s+vserver\s+(?<name>\S+)(?<rest>.*)$') {
            if ($inv.GatewayVservers.Contains($Matches['name'])) {
                $p = Split-NsParams $Matches['rest']
                $gw = $inv.GatewayVservers[$Matches['name']]
                if ($p['state'] -and $p['state'].ToUpper() -eq 'DISABLED') { $gw.State = 'DISABLED' }
                if ($p['fqdn']) { $gw.Fqdn = $p['fqdn'] }
                if ($p['portaltheme']) { $gw.PortalTheme = $p['portaltheme'] }
            }
            continue
        }
        if ($line -match '^\s*bind\s+vpn\s+vserver\s+(?<vs>\S+)(?<rest>.*)$') {
            if ($inv.GatewayVservers.Contains($Matches['vs'])) {
                $gw = $inv.GatewayVservers[$Matches['vs']]
                $p = Split-NsParams $Matches['rest']
                if ($p['sessionpolicy']) { $gw.SessionPolicies.Add(@{ Name = $p['sessionpolicy']; Priority = $p['priority'] }) }
                if ($p['policy'])        { $gw.AuthPolicies.Add(@{ Name = $p['policy']; Priority = $p['priority']; Type = $p['type'] }) }
                if ($p['urlpolicy'])     { $gw.UrlPolicies.Add(@{ Name = $p['urlpolicy']; Priority = $p['priority'] }) }
                if ($p['trafficpolicy']) { $gw.TrafficPolicies.Add(@{ Name = $p['trafficpolicy']; Priority = $p['priority'] }) }
                if ($p['staserver'])     { $gw.StaServers.Add($p['staserver']) }
                if ($p['portaltheme'])   { $gw.PortalTheme = $p['portaltheme'] }
            }
            continue
        }

        # ---------------- VPN policies / actions (detail) ----------------
        if ($line -match '^\s*add\s+vpn\s+sessionPolicy\s+(?<name>\S+)(?<rest>.*)$') {
            $_n = $Matches['name']; $_rest = $Matches['rest']
            $p = Split-NsParams $_rest
            $_rule = $p['rule']; $_act = $p['action']
            if (-not $_rule -and $_rest -match '^\s*"((?:[^"\\]|\\.)*)"\s+(?<act>\S+)') {
                $_rule = $Matches[1].Replace('\"', '"'); $_act = $Matches['act']
            }
            $inv.VpnSessionPolicies[$_n] = @{ Name = $_n; Rule = $_rule; Action = $_act }
            continue
        }
        if ($line -match '^\s*add\s+vpn\s+sessionAction\s+(?<name>\S+)(?<rest>.*)$') {
            $inv.VpnSessionActions[$Matches['name']] = @{ Name = $Matches['name']; Raw = $Matches['rest'].Trim() }
            continue
        }
        if ($line -match '^\s*add\s+vpn\s+trafficPolicy\s+(?<name>\S+)(?<rest>.*)$') {
            $p = Split-NsParams $Matches['rest']
            $inv.VpnSessionPolicies["traffic/$($Matches['name'])"] = @{ Name = $Matches['name']; Rule = $p['rule']; Action = $p['action'] }
            continue
        }
    }

    # ---- Resolution IP des services (via add server) ----
    foreach ($svc in $inv.Services.Values) {
        if ($inv.Servers.Contains($svc.ServerOrIp)) { $svc.IP = $inv.Servers[$svc.ServerOrIp] }
        else { $svc.IP = $svc.ServerOrIp }
    }

    # ---- Association membres LB -> services / service groups ----
    foreach ($vs in $inv.LbVservers.Values) {
        $resolved = [System.Collections.Generic.List[string]]::new()
        foreach ($m in $vs.Members) {
            $label = $m
            if ($inv.Services.Contains($m))          { $label = "$m (Service)";      $inv.Services[$m].BoundTo.Add($vs.Name) }
            elseif ($inv.ServiceGroups.Contains($m)) { $label = "$m (ServiceGroup)"; $inv.ServiceGroups[$m].BoundTo.Add($vs.Name) }
            $resolved.Add($label)
        }
        $vs.ResolvedMembers = $resolved
    }

    # ---- CS : resolution des cibles via actions/policies ----
    foreach ($vs in $inv.CsVservers.Values) {
        foreach ($pb in $vs.Policies) {
            $pol = $inv.CsPolicies[$pb.Policy]
            if ($pol) {
                $pb.Rule = $pol.Rule; $pb.Action = $pol.Action
                $act = $inv.CsActions[$pol.Action]
                if ($act -and $act.TargetLB -and -not $vs.Targets.Contains($act.TargetLB)) { $vs.Targets.Add($act.TargetLB) }
            }
        }
    }

    return $inv
}

# =====================================================================
#  CONSTRUCTION DU RAPPORT (modele unique -> MD / HTML / DOCX / PDF)
# =====================================================================
function New-ReportModel {
    param($Inventory)

    $b = New-Object System.Collections.Generic.List[object]
    $inv = $Inventory
    $gen = $inv.GeneratedOn.ToString('dd/MM/yyyy HH:mm')

    $b.Add([pscustomobject]@{ Type = 'H1'; Text = 'Rapport de configuration Citrix NetScaler' })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = "Fichier source : $($inv.SourceFile)" })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = "Genere le : $gen" })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = ("Resume : {0} LB vServer(s) | {1} CS vServer(s) | {2} Gateway (VPN) vServer(s) | {3} Service(s) | {4} Service Group(s)" -f $inv.LbVservers.Count, $inv.CsVservers.Count, $inv.GatewayVservers.Count, $inv.Services.Count, $inv.ServiceGroups.Count) })

    # ---------------- 1. Load Balancing ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '1. Serveurs virtuels de Load Balancing' })
    if ($inv.LbVservers.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun serveur virtuel de load balancing trouve.' })
    }
    else {
        $rows = @()
        foreach ($vs in $inv.LbVservers.Values) {
            $rows += ,@($vs.Name, $vs.Type, $vs.IP, $(if ($vs.Port) { $vs.Port } else { '-' }), $vs.State, $(if ($vs.Method) { $vs.Method } else { '-' }), ($vs.ResolvedMembers -join ', '))
        }
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Nom', 'Type', 'IP', 'Port', 'Etat', 'Methode LB', 'Services / Groupes lies'); Rows = $rows })
    }

    # ---------------- 2. Content Switching ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '2. Serveurs virtuels de Content Switching' })
    if ($inv.CsVservers.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun serveur virtuel de content switching trouve.' })
    }
    else {
        $rows = @()
        foreach ($vs in $inv.CsVservers.Values) {
            $tgt = @(); if ($vs.DefaultLB) { $tgt += "$($vs.DefaultLB) (defaut)" }; $tgt += $vs.Targets
            $rows += ,@($vs.Name, $vs.Type, $vs.IP, $(if ($vs.Port) { $vs.Port } else { '-' }), $vs.State, ($tgt -join ', '))
        }
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Nom', 'Type', 'IP', 'Port', 'Etat', 'LB cible(s)'); Rows = $rows })

        $polRows = @()
        foreach ($vs in $inv.CsVservers.Values) {
            foreach ($pb in $vs.Policies) {
                $polRows += ,@($vs.Name, $pb.Policy, $(if ($pb.Rule) { $pb.Rule } else { '-' }), $(if ($pb.Action) { $pb.Action } else { '-' }), $(if ($pb.Priority) { $pb.Priority } else { '-' }))
            }
        }
        if ($polRows.Count -gt 0) {
            $b.Add([pscustomobject]@{ Type = 'H3'; Text = '2.1 Politiques CS liees' })
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('vServer CS', 'Politique', 'Regle', 'Action', 'Priorite'); Rows = $polRows })
        }
    }

    # ---------------- 3. Citrix Gateway ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '3. Citrix Gateway (VPN)' })
    if ($inv.GatewayVservers.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun serveur virtuel Gateway (VPN) trouve.' })
    }
    else {
        $rows = @()
        foreach ($gw in $inv.GatewayVservers.Values) {
            $rows += ,@($gw.Name, $gw.Type, $gw.IP, $(if ($gw.Port) { $gw.Port } else { '-' }), $gw.State, $(if ($gw.Fqdn) { $gw.Fqdn } else { '-' }))
        }
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Nom', 'Type', 'IP', 'Port', 'Etat', 'FQDN'); Rows = $rows })

        $detRows = @()
        foreach ($gw in $inv.GatewayVservers.Values) {
            foreach ($sp in $gw.SessionPolicies)  { $detRows += ,@($gw.Name, 'Politique de session', $sp.Name, $(if ($sp.Priority) { $sp.Priority } else { '-' })) }
            foreach ($ap in $gw.AuthPolicies)     { $detRows += ,@($gw.Name, 'Politique d authentification', $ap.Name, $(if ($ap.Priority) { $ap.Priority } else { '-' })) }
            foreach ($up in $gw.UrlPolicies)      { $detRows += ,@($gw.Name, 'Politique URL (bookmarks)', $up.Name, $(if ($up.Priority) { $up.Priority } else { '-' })) }
            foreach ($tp in $gw.TrafficPolicies)  { $detRows += ,@($gw.Name, 'Politique de trafic (ICA)', $tp.Name, $(if ($tp.Priority) { $tp.Priority } else { '-' })) }
            foreach ($sta in $gw.StaServers)      { $detRows += ,@($gw.Name, 'Serveur STA', $sta, '-') }
            if ($gw.PortalTheme)                  { $detRows += ,@($gw.Name, 'Theme portail', $gw.PortalTheme, '-') }
        }
        if ($detRows.Count -gt 0) {
            $b.Add([pscustomobject]@{ Type = 'H3'; Text = '3.1 Liaisons Gateway' })
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('vServer Gateway', 'Element', 'Nom / Valeur', 'Priorite'); Rows = $detRows })
        }

        $actRows = @()
        foreach ($sp in $inv.VpnSessionPolicies.Values) {
            $detail = ''
            if ($sp.Action -and $inv.VpnSessionActions.Contains($sp.Action)) { $detail = $inv.VpnSessionActions[$sp.Action].Raw }
            $actRows += ,@($sp.Name, $(if ($sp.Action) { $sp.Action } else { '-' }), $(if ($detail) { $detail } else { '-' }))
        }
        if ($actRows.Count -gt 0) {
            $b.Add([pscustomobject]@{ Type = 'H3'; Text = '3.2 Actions de session VPN' })
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Politique', 'Action', 'Parametres'); Rows = $actRows })
        }
    }

    # ---------------- 4. Services ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '4. Services' })
    if ($inv.Services.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun service trouve.' })
    }
    else {
        $rows = @()
        foreach ($svc in $inv.Services.Values) {
            $rows += ,@($svc.Name, $svc.IP, $svc.Type, $(if ($svc.Port) { $svc.Port } else { '-' }), $svc.State, ($svc.BoundTo -join ', '))
        }
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Nom', 'IP', 'Type', 'Port', 'Etat', 'Lie au(x) LB'); Rows = $rows })
    }

    # ---------------- 5. Service Groups ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '5. Service Groups' })
    if ($inv.ServiceGroups.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun service group trouve.' })
    }
    else {
        $rows = @()
        foreach ($sg in $inv.ServiceGroups.Values) {
            $rows += ,@($sg.Name, $sg.Type, $sg.State, ($sg.Members -join ', '), ($sg.BoundTo -join ', '))
        }
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Nom', 'Type', 'Etat', 'Membres', 'Lie au(x) LB'); Rows = $rows })
    }

    return $b
}

# =====================================================================
#  EXPORT MARKDOWN
# =====================================================================
function Export-MdReport {
    param($Blocks, [string]$Path)
    $sb = New-Object System.Text.StringBuilder
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1'    { [void]$sb.AppendLine("# $($blk.Text)"); [void]$sb.AppendLine() }
            'H2'    { [void]$sb.AppendLine("## $($blk.Text)"); [void]$sb.AppendLine() }
            'H3'    { [void]$sb.AppendLine("### $($blk.Text)"); [void]$sb.AppendLine() }
            'P'     { [void]$sb.AppendLine((ConvertTo-MdText $blk.Text)); [void]$sb.AppendLine() }
            'Table' {
                $headers = $blk.Headers | ForEach-Object { ConvertTo-MdText $_ }
                [void]$sb.AppendLine('| ' + ($headers -join ' | ') + ' |')
                [void]$sb.AppendLine('|' + (($headers | ForEach-Object { '---' }) -join '|') + '|')
                foreach ($r in $blk.Rows) {
                    [void]$sb.AppendLine('| ' + (($r | ForEach-Object { ConvertTo-MdText ([string]$_) }) -join ' | ') + ' |')
                }
                [void]$sb.AppendLine()
            }
        }
    }
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    Write-Log "Markdown genere : $Path"
}

# =====================================================================
#  EXPORT HTML (utilise pour le PDF via navigateur headless)
# =====================================================================
function Export-HtmlReport {
    param($Blocks, [string]$Path)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="fr"><head><meta charset="utf-8"><title>Rapport NetScaler</title>')
    [void]$sb.AppendLine(@'
<style>
body { font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; }
h1 { color: #1a3c6e; font-size: 22px; border-bottom: 2px solid #1a3c6e; padding-bottom: 6px; }
h2 { color: #1a3c6e; font-size: 17px; margin-top: 26px; }
h3 { color: #2e5f9e; font-size: 14px; }
p  { font-size: 11px; color: #444; }
table { border-collapse: collapse; width: 100%; margin: 8px 0 18px 0; }
th { background: #1a3c6e; color: #fff; font-size: 10px; text-align: left; padding: 5px 7px; }
td { border: 1px solid #c9d4e4; font-size: 10px; padding: 4px 7px; }
tr:nth-child(even) td { background: #eef2f8; }
</style></head><body>
'@)
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1'    { [void]$sb.AppendLine("<h1>$(ConvertTo-XmlText $blk.Text)</h1>") }
            'H2'    { [void]$sb.AppendLine("<h2>$(ConvertTo-XmlText $blk.Text)</h2>") }
            'H3'    { [void]$sb.AppendLine("<h3>$(ConvertTo-XmlText $blk.Text)</h3>") }
            'P'     { [void]$sb.AppendLine("<p>$(ConvertTo-XmlText $blk.Text)</p>") }
            'Table' {
                [void]$sb.AppendLine('<table><thead><tr>')
                foreach ($h in $blk.Headers) { [void]$sb.AppendLine("<th>$(ConvertTo-XmlText $h)</th>") }
                [void]$sb.AppendLine('</tr></thead><tbody>')
                foreach ($r in $blk.Rows) {
                    [void]$sb.AppendLine('<tr>')
                    foreach ($c in $r) { [void]$sb.AppendLine("<td>$(ConvertTo-XmlText ([string]$c))</td>") }
                    [void]$sb.AppendLine('</tr>')
                }
                [void]$sb.AppendLine('</tbody></table>')
            }
        }
    }
    [void]$sb.AppendLine('</body></html>')
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

# =====================================================================
#  EXPORT DOCX (Word Open XML, sans dependance Office)
# =====================================================================
function ConvertTo-DocxParagraph {
    param([string]$Text, [int]$HalfPoints = 20, [switch]$Bold, [string]$Color = '')
    $rpr = ''
    if ($Bold) { $rpr += '<w:b/>' }
    if ($Color) { $rpr += "<w:color w:val=`"$Color`"/>" }
    $rpr += "<w:sz w:val=`"$HalfPoints`"/><w:szCs w:val=`"$HalfPoints`"/>"
    return "<w:p><w:pPr><w:spacing w:before=`"120`" w:after=`"60`"/></w:pPr><w:r><w:rPr>$rpr</w:rPr><w:t xml:space=`"preserve`">$(ConvertTo-XmlText $Text)</w:t></w:r></w:p>"
}

function ConvertTo-DocxTable {
    param([string[]]$Headers, $Rows)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>' +
        '<w:top w:val="single" w:sz="4" w:color="C9D4E4"/><w:left w:val="single" w:sz="4" w:color="C9D4E4"/>' +
        '<w:bottom w:val="single" w:sz="4" w:color="C9D4E4"/><w:right w:val="single" w:sz="4" w:color="C9D4E4"/>' +
        '<w:insideH w:val="single" w:sz="4" w:color="C9D4E4"/><w:insideV w:val="single" w:sz="4" w:color="C9D4E4"/>' +
        '</w:tblBorders></w:tblPr><w:tblGrid>')
    $colW = [math]::Floor(9360 / [math]::Max($Headers.Count, 1))
    for ($i = 0; $i -lt $Headers.Count; $i++) { [void]$sb.Append("<w:gridCol w:w=`"$colW`"/>") }
    [void]$sb.Append('</w:tblGrid>')
    [void]$sb.Append('<w:tr><w:trPr><w:tblHeader/></w:trPr>')
    foreach ($h in $Headers) {
        [void]$sb.Append("<w:tc><w:tcPr><w:shd w:val=`"clear`" w:fill=`"1A3C6E`"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val=`"FFFFFF`"/><w:sz w:val=`"18`"/></w:rPr><w:t xml:space=`"preserve`">$(ConvertTo-XmlText $h)</w:t></w:r></w:p></w:tc>")
    }
    [void]$sb.Append('</w:tr>')
    foreach ($r in $Rows) {
        [void]$sb.Append('<w:tr>')
        foreach ($c in $r) {
            [void]$sb.Append("<w:tc><w:p><w:r><w:rPr><w:sz w:val=`"18`"/></w:rPr><w:t xml:space=`"preserve`">$(ConvertTo-XmlText ([string]$c))</w:t></w:r></w:p></w:tc>")
        }
        [void]$sb.Append('</w:tr>')
    }
    [void]$sb.Append('</w:tbl>')
    return $sb.ToString()
}

function Export-DocxReport {
    param($Blocks, [string]$Path)
    $body = New-Object System.Text.StringBuilder
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 36 -Bold -Color '1A3C6E')) }
            'H2' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 28 -Bold -Color '1A3C6E')) }
            'H3' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 24 -Bold -Color '2E5F9E')) }
            'P'  { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 20)) }
            'Table' { [void]$body.Append((ConvertTo-DocxTable -Headers $blk.Headers -Rows $blk.Rows)) }
        }
    }
    $sectPr = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
    $document = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        "<w:body>$($body.ToString())$sectPr</w:body></w:document>"

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
        '</Types>'

    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'

    $wordRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'

    $now = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>Rapport NetScaler</dc:title><dc:creator>Export-NetScalerConfig</dc:creator>' +
        "<dcterms:created xsi:type=`"dcterms:W3CDTF`">$now</dcterms:created></cp:coreProperties>"

    $app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
        '<Application>Export-NetScalerConfig.ps1</Application></Properties>'

    New-OpenXmlZip -Path $Path -Parts @{
        '[Content_Types].xml'          = $contentTypes
        '_rels/.rels'                  = $rootRels
        'word/document.xml'            = $document
        'word/_rels/document.xml.rels' = $wordRels
        'docProps/core.xml'            = $core
        'docProps/app.xml'             = $app
    }
    Write-Log "Document Word genere : $Path"
}

# =====================================================================
#  EXPORT PDF
# =====================================================================
function ConvertTo-PdfLines {
    param($Blocks)
    $lines = New-Object System.Collections.Generic.List[object]
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1' { $lines.Add([pscustomobject]@{ Text = $blk.Text; Bold = $true;  Size = 15 }) }
            'H2' { $lines.Add([pscustomobject]@{ Text = $blk.Text; Bold = $true;  Size = 12.5 }) }
            'H3' { $lines.Add([pscustomobject]@{ Text = $blk.Text; Bold = $true;  Size = 11 }) }
            'P'  { $lines.Add([pscustomobject]@{ Text = $blk.Text; Bold = $false; Size = 9.5 }) }
            'Table' {
                $lines.Add([pscustomobject]@{ Text = ($blk.Headers -join ' | '); Bold = $true; Size = 9 })
                foreach ($r in $blk.Rows) {
                    $txt = ($r -join ' | ')
                    while ($txt.Length -gt 165) {
                        $cut = $txt.Substring(0, 165)
                        $idx = $cut.LastIndexOf(' ')
                        if ($idx -lt 40) { $idx = 165 }
                        $lines.Add([pscustomobject]@{ Text = ('    ' + $txt.Substring(0, $idx)); Bold = $false; Size = 9 })
                        $txt = '    ' + $txt.Substring($idx).TrimStart()
                    }
                    $lines.Add([pscustomobject]@{ Text = ('    ' + $txt); Bold = $false; Size = 9 })
                }
                $lines.Add([pscustomobject]@{ Text = ''; Bold = $false; Size = 6 })
            }
        }
    }
    return $lines
}

function New-SimplePdf {
    param($Lines, [string]$Path)

    function ConvertTo-AsciiPdf([string]$s) {
        if ($null -eq $s) { return '' }
        $s = $s -replace '[^\x20-\x7E]', '?'
        return $s.Replace('\', '\\').Replace('(', '\(').Replace(')', '\)')
    }
    function PdfNum([double]$v) { return $v.ToString([System.Globalization.CultureInfo]::InvariantCulture) }

    $pageW = 595; $pageH = 842; $margin = 52
    $pages = New-Object System.Collections.Generic.List[object]
    $cur = New-Object System.Collections.Generic.List[object]
    $y = $pageH - $margin
    foreach ($l in $Lines) {
        $leading = [math]::Ceiling($l.Size * 1.5)
        if (($y - $leading) -lt $margin -and $cur.Count -gt 0) {
            $pages.Add($cur); $cur = New-Object System.Collections.Generic.List[object]; $y = $pageH - $margin
        }
        $cur.Add([pscustomobject]@{ X = $margin; Y = $y; Text = $l.Text; Bold = $l.Bold; Size = $l.Size })
        $y -= $leading
    }
    if ($cur.Count -gt 0) { $pages.Add($cur) }

    $pdf = New-Object System.Text.StringBuilder
    $offsets = New-Object System.Collections.Generic.List[int]
    $nPages = $pages.Count

    [void]$pdf.Append("%PDF-1.4`n")
    $offsets.Add($pdf.Length)
    [void]$pdf.Append("1 0 obj`n<< /Type /Catalog /Pages 2 0 R >>`nendobj`n")
    $kids = @()
    for ($i = 0; $i -lt $nPages; $i++) { $kids += ("{0} 0 R" -f (5 + 2 * $i)) }
    $offsets.Add($pdf.Length)
    [void]$pdf.Append("2 0 obj`n<< /Type /Pages /Kids [$($kids -join ' ')] /Count $nPages >>`nendobj`n")
    $offsets.Add($pdf.Length)
    [void]$pdf.Append("3 0 obj`n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`nendobj`n")
    $offsets.Add($pdf.Length)
    [void]$pdf.Append("4 0 obj`n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>`nendobj`n")

    for ($i = 0; $i -lt $nPages; $i++) {
        $pageObj = 5 + 2 * $i; $contObj = $pageObj + 1
        $ops = New-Object System.Text.StringBuilder
        foreach ($l in $pages[$i]) {
            if ($l.Text -eq '') { continue }
            $font = if ($l.Bold) { 'F2' } else { 'F1' }
            $t = ConvertTo-AsciiPdf $l.Text
            [void]$ops.Append("BT /$font $(PdfNum $l.Size) Tf $(PdfNum $l.X) $(PdfNum $l.Y) Td ($t) Tj ET`n")
        }
        $stream = $ops.ToString()
        $offsets.Add($pdf.Length)
        [void]$pdf.Append("$pageObj 0 obj`n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 $pageW $pageH] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents $contObj 0 R >>`nendobj`n")
        $offsets.Add($pdf.Length)
        [void]$pdf.Append("$contObj 0 obj`n<< /Length $($stream.Length) >>`nstream`n$stream`nendstream`nendobj`n")
    }

    $xrefPos = $pdf.Length
    [void]$pdf.Append("xref`n0 $($nPages * 2 + 5)`n")
    [void]$pdf.Append("0000000000 65535 f`n")
    foreach ($o in $offsets) { [void]$pdf.Append(("{0:D10} 00000 n`n" -f $o)) }
    [void]$pdf.Append("trailer`n<< /Size $($nPages * 2 + 5) /Root 1 0 R >>`nstartxref`n$xrefPos`n%%EOF")

    [System.IO.File]::WriteAllText($Path, $pdf.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

function Convert-DocxToPdf-WordCom {
    param([string]$DocxPath, [string]$PdfPath)
    $word = $null
    try { $word = New-Object -ComObject Word.Application } catch { return $false }
    try {
        $word.Visible = $false
        $doc = $word.Documents.Open($DocxPath, $false, $true)
        $doc.ExportAsFixedFormat($PdfPath, 17)
        $doc.Close($false)
        return (Test-Path -LiteralPath $PdfPath)
    }
    catch { return $false }
    finally {
        try { $word.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
}

function Convert-HtmlToPdf-HeadlessBrowser {
    param([string]$HtmlPath, [string]$PdfPath)
    $candidates = @(
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
        "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
        "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
        "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
    )
    $browser = $candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
    if (-not $browser) { return $false }
    $url = 'file:///' + ($HtmlPath.Replace('\', '/').Replace(' ', '%20'))
    & $browser --headless --disable-gpu --no-pdf-header-footer "--print-to-pdf=$PdfPath" $url 2>$null | Out-Null
    Start-Sleep -Milliseconds 800
    return (Test-Path -LiteralPath $PdfPath)
}

function Export-PdfReport {
    param($Blocks, [string]$Path, [string]$TempDir)

    if ($script:LastDocxPath -and (Test-Path -LiteralPath $script:LastDocxPath) -and
        (Convert-DocxToPdf-WordCom -DocxPath $script:LastDocxPath -PdfPath $Path)) {
        Write-Log "PDF genere via Word (COM) : $Path"
        return
    }
    $htmlPath = Join-Path $TempDir ([System.IO.Path]::GetFileNameWithoutExtension($Path) + '.tmp.html')
    Export-HtmlReport -Blocks $Blocks -Path $htmlPath
    if (Convert-HtmlToPdf-HeadlessBrowser -HtmlPath $htmlPath -PdfPath $Path) {
        Write-Log "PDF genere via navigateur headless : $Path"
        Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
        return
    }
    $lines = ConvertTo-PdfLines -Blocks $Blocks
    New-SimplePdf -Lines $lines -Path $Path
    Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
    Write-Log "PDF genere (texte integre, sans Word/Edge) : $Path"
}

# =====================================================================
#  EXPORT VSDX (Visio Open XML, sans dependance Office)
# =====================================================================
function Export-VisioDiagram {
    param($Inventory, [string]$Path)

    $ns = 'http://schemas.microsoft.com/office/visio/2012/main'
    $inv = $Inventory

    function Vsx([double]$v) { return $v.ToString('R', [System.Globalization.CultureInfo]::InvariantCulture) }

    $script:vsShapeId = 0
    $script:vsShapes  = New-Object System.Collections.Generic.List[object]

    function Add-RectShape([double]$X, [double]$YTop, [double]$W, [double]$H, [string]$Fill, [string[]]$TextLines, [double]$FontPt, [switch]$Bold) {
        $script:vsShapeId++
        $script:vsShapes.Add([pscustomobject]@{
            Kind = 'Rect'; ID = $script:vsShapeId; X = $X; YTop = $YTop; W = $W; H = $H
            Fill = $Fill; Text = ($TextLines -join "`n"); Font = $FontPt; Bold = [bool]$Bold
        })
    }
    function Add-LineShape([double]$X1, [double]$Y1Top, [double]$X2, [double]$Y2Top) {
        $script:vsShapeId++
        $script:vsShapes.Add([pscustomobject]@{
            Kind = 'Line'; ID = $script:vsShapeId; X1 = $X1; Y1Top = $Y1Top; X2 = $X2; Y2Top = $Y2Top
        })
    }

    $boxW = 4.4; $mainH = 0.62; $subH = 0.38; $subGap = 0.10; $vGap = 0.45; $hGap = 0.55
    $colW = $boxW + $hGap; $cols = 3; $left = 0.5; $titleH = 0.45
    $contentW = $left + $cols * $colW - $hGap + $left - 0.5
    $script:vsY = 0.5

    $fillTitle = '#1a3c6e'; $fillLb = '#dbe5f1'; $fillCs = '#e2efda'; $fillGw = '#fff2cc'; $fillSub = '#f2f2f2'

    function Add-Section([string]$Title, [string]$FillMain, $Entries) {
        Add-RectShape -X 0.5 -YTop $script:vsY -W ($colW * $cols - $hGap) -H $titleH -Fill $fillTitle -TextLines @($Title) -FontPt 12 -Bold
        $script:vsY += $titleH + $vGap
        $col = 0; $rowStartY = $script:vsY; $rowBottom = $script:vsY
        foreach ($e in $Entries) {
            if ($col -ge $cols) {
                $col = 0; $script:vsY = $rowBottom + $vGap; $rowStartY = $script:vsY; $rowBottom = $script:vsY
            }
            $x = 0.5 + $col * $colW
            $cy = $script:vsY
            Add-RectShape -X $x -YTop $cy -W $boxW -H $mainH -Fill $FillMain -TextLines $e.Main -FontPt 8.5 -Bold
            $mainBottom = $cy + $mainH
            $sy = $mainBottom + $subGap
            foreach ($sub in $e.Subs) {
                Add-RectShape -X ($x + 0.35) -YTop $sy -W ($boxW - 0.7) -H $subH -Fill $fillSub -TextLines @($sub) -FontPt 7.5
                Add-LineShape -X1 ($x + $boxW / 2) -Y1Top $mainBottom -X2 ($x + $boxW / 2) -Y2Top $sy
                $sy += $subH + $subGap
            }
            $bottom = if ($e.Subs.Count -gt 0) { $sy } else { $mainBottom + $subGap }
            if ($bottom -gt $rowBottom) { $rowBottom = $bottom }
            $script:vsY = $rowStartY
            $col++
        }
        $script:vsY = $rowBottom + $vGap * 1.6
    }

    # ---- Titre general ----
    Add-RectShape -X 0.5 -YTop $script:vsY -W ($colW * $cols - $hGap) -H 0.55 -Fill $fillTitle `
        -TextLines @('Citrix NetScaler - Architecture LB / CS / Gateway', "Genere le $((Get-Date).ToString('dd/MM/yyyy HH:mm'))") -FontPt 13 -Bold
    $script:vsY += 0.55 + $vGap * 1.6

    # ---- Load Balancing ----
    $lbEntries = New-Object System.Collections.Generic.List[object]
    foreach ($vs in $inv.LbVservers.Values) {
        $subs = @($vs.ResolvedMembers)
        if ($subs.Count -eq 0) { $subs = @('(aucun service lie)') }
        $portTxt = if ($vs.Port) { $vs.Port } else { '-' }
        $stateTxt = if ($vs.State -eq 'DISABLED') { ' - DESACTIVE' } else { '' }
        $main = @($vs.Name, "$($vs.IP):$portTxt  [$($vs.Type)]$stateTxt")
        $lbEntries.Add([pscustomobject]@{ Main = $main; Subs = $subs })
    }
    Add-Section "LOAD BALANCING ($($inv.LbVservers.Count))" $fillLb $lbEntries

    # ---- Content Switching ----
    $csEntries = New-Object System.Collections.Generic.List[object]
    foreach ($vs in $inv.CsVservers.Values) {
        $subs = [System.Collections.Generic.List[string]]::new()
        foreach ($pb in $vs.Policies) { $subs.Add("$($pb.Policy) -> $($pb.Action)") }
        if ($vs.Targets.Count -gt 0) { foreach ($t in $vs.Targets) { $subs.Add("LB cible : $t") } }
        elseif ($vs.DefaultLB) { $subs.Add("LB defaut : $($vs.DefaultLB)") }
        if ($subs.Count -eq 0) { $subs.Add('(aucune liaison)') }
        $portTxt = if ($vs.Port) { $vs.Port } else { '-' }
        $stateTxt = if ($vs.State -eq 'DISABLED') { ' - DESACTIVE' } else { '' }
        $main = @($vs.Name, "$($vs.IP):$portTxt  [$($vs.Type)]$stateTxt")
        $csEntries.Add([pscustomobject]@{ Main = $main; Subs = $subs })
    }
    Add-Section "CONTENT SWITCHING ($($inv.CsVservers.Count))" $fillCs $csEntries

    # ---- Gateway ----
    $gwEntries = New-Object System.Collections.Generic.List[object]
    foreach ($gw in $inv.GatewayVservers.Values) {
        $subs = [System.Collections.Generic.List[string]]::new()
        foreach ($sp in $gw.SessionPolicies) { $subs.Add("Session : $($sp.Name)") }
        foreach ($ap in $gw.AuthPolicies)    { $subs.Add("Auth : $($ap.Name)") }
        foreach ($up in $gw.UrlPolicies)     { $subs.Add("URL : $($up.Name)") }
        foreach ($sta in $gw.StaServers)     { $subs.Add("STA : $sta") }
        if ($gw.PortalTheme) { $subs.Add("Theme : $($gw.PortalTheme)") }
        if ($subs.Count -eq 0) { $subs.Add('(aucune liaison)') }
        $portTxt = if ($gw.Port) { $gw.Port } else { '-' }
        $stateTxt = if ($gw.State -eq 'DISABLED') { ' - DESACTIVE' } else { '' }
        $fqdnTxt = ''; if ($gw.Fqdn) { $fqdnTxt = " - $($gw.Fqdn)" }
        $main = @($gw.Name, "$($gw.IP):$portTxt  [$($gw.Type)]$fqdnTxt$stateTxt")
        $gwEntries.Add([pscustomobject]@{ Main = $main; Subs = $subs })
    }
    Add-Section "CITRIX GATEWAY ($($inv.GatewayVservers.Count))" $fillGw $gwEntries

    # ---- Dimensions de page ----
    $pageH = [math]::Max(11, [math]::Ceiling($script:vsY + 0.5))
    $pageW = [math]::Max(11, [math]::Ceiling($contentW + 1))

    # ---- Generation du XML des formes ----
    $sb = New-Object System.Text.StringBuilder
    $pageHf = [double]$pageH
    foreach ($s in $script:vsShapes) {
        if ($s.Kind -eq 'Rect') {
            $pinY = Vsx ($pageHf - $s.YTop - $s.H / 2)
            $charStyle = if ($s.Bold) { '1' } else { '0' }
            $charSec = "<Section N='Character'><Row IX='0'><Cell N='Style' V='$charStyle'/><Cell N='Size' V='$(Vsx ($s.Font / 72))'/></Row></Section>"
            $txt = ConvertTo-XmlText $s.Text
            [void]$sb.Append(@"
<Shape ID='$($s.ID)' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>
<Cell N='PinX' V='$(Vsx ($s.X + $s.W / 2))'/><Cell N='PinY' V='$pinY'/>
<Cell N='Width' V='$(Vsx $s.W)'/><Cell N='Height' V='$(Vsx $s.H)'/>
<Cell N='LocPinX' V='$(Vsx ($s.W / 2))' F='Width*0.5'/><Cell N='LocPinY' V='$(Vsx ($s.H / 2))' F='Height*0.5'/>
<Cell N='Angle' V='0'/><Cell N='FlipX' V='0'/><Cell N='FlipY' V='0'/><Cell N='ResizeMode' V='0'/>
<Cell N='FillForegnd' V='$($s.Fill)'/><Cell N='FillPattern' V='1'/>
<Cell N='LineColor' V='#595959'/><Cell N='LineWeight' V='0.010416666666667'/>
$charSec
<Section N='Geometry' IX='0'><Cell N='NoFill' V='0'/><Cell N='NoLine' V='0'/><Cell N='NoShow' V='0'/><Cell N='NoSnap' V='0'/><Cell N='NoQuickDrag' V='0'/>
<Row T='MoveTo' IX='1'><Cell N='X' V='0' F='Width*0'/><Cell N='Y' V='0' F='Height*0'/></Row>
<Row T='LineTo' IX='2'><Cell N='X' V='1' F='Width*1'/><Cell N='Y' V='0' F='Height*0'/></Row>
<Row T='LineTo' IX='3'><Cell N='X' V='1' F='Width*1'/><Cell N='Y' V='1' F='Height*1'/></Row>
<Row T='LineTo' IX='4'><Cell N='X' V='0' F='Width*0'/><Cell N='Y' V='1' F='Height*1'/></Row>
<Row T='LineTo' IX='5'><Cell N='X' V='0' F='Width*0'/><Cell N='Y' V='0' F='Height*0'/></Row>
</Section>
<Text>$txt</Text>
</Shape>
"@)
        }
        else {
            $by = Vsx ($pageHf - $s.Y1Top); $ey = Vsx ($pageHf - $s.Y2Top)
            [void]$sb.Append(@"
<Shape ID='$($s.ID)' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>
<Cell N='BeginX' V='$(Vsx $s.X1)'/><Cell N='BeginY' V='$by'/>
<Cell N='EndX' V='$(Vsx $s.X2)'/><Cell N='EndY' V='$ey'/>
<Cell N='LineColor' V='#7f7f7f'/><Cell N='LineWeight' V='0.008333333333333'/>
<Section N='Geometry' IX='0'><Cell N='NoFill' V='1'/><Cell N='NoLine' V='0'/><Cell N='NoShow' V='0'/><Cell N='NoSnap' V='0'/><Cell N='NoQuickDrag' V='0'/>
<Row T='MoveTo' IX='1'><Cell N='X' V='0' F='Width*0'/><Cell N='Y' V='0' F='Height*0'/></Row>
<Row T='LineTo' IX='2'><Cell N='X' V='1' F='Width*1'/><Cell N='Y' V='1' F='Height*1'/></Row>
</Section>
</Shape>
"@)
        }
    }
    $pageContents = "<?xml version='1.0' encoding='utf-8' standalone='yes'?>" +
        "<PageContents xmlns='$ns' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>" +
        "<Shapes>$($sb.ToString())</Shapes></PageContents>"

    $pagesXml = "<?xml version='1.0' encoding='utf-8' standalone='yes'?>" +
        "<Pages xmlns='$ns' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>" +
        "<Page ID='0' Name='NetScaler' NameU='NetScaler' ViewScale='0.6' ViewCenterX='$(Vsx ($pageW / 2))' ViewCenterY='$(Vsx ($pageH / 2))'>" +
        "<PageSheet LineStyle='0' FillStyle='0' TextStyle='0'>" +
        "<Cell N='PageWidth' V='$(Vsx $pageW)'/><Cell N='PageHeight' V='$(Vsx $pageH)'/>" +
        "<Cell N='ShdwOffsetX' V='0.125'/><Cell N='ShdwOffsetY' V='-0.125'/>" +
        "<Cell N='PageScale' V='1' U='IN_F'/><Cell N='DrawingScale' V='1' U='IN_F'/>" +
        "<Cell N='DrawingSizeType' V='3'/><Cell N='DrawingScaleType' V='0'/>" +
        "</PageSheet><Rel r:id='rId1'/></Page></Pages>"

    $documentXml = "<?xml version='1.0' encoding='utf-8' standalone='yes'?>" +
        "<VisioDocument xmlns='$ns' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>" +
        "<DocumentSettings TopPage='0' DefaultTextStyle='0' DefaultLineStyle='0' DefaultFillStyle='0' DefaultGuideStyle='0'/>" +
        "</VisioDocument>"

    $windowsXml = "<?xml version='1.0' encoding='utf-8' standalone='yes'?>" +
        "<Windows xmlns='$ns' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>" +
        "<Window ID='0' WindowType='Drawing' ContainerType='Page' Page='0' ViewScale='-1'/></Windows>"

    $contentTypes = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
        "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>" +
        "<Default Extension='xml' ContentType='application/xml'/>" +
        "<Override PartName='/visio/document.xml' ContentType='application/vnd.ms-visio.drawing.main+xml'/>" +
        "<Override PartName='/visio/pages/pages.xml' ContentType='application/vnd.ms-visio.pages+xml'/>" +
        "<Override PartName='/visio/pages/page1.xml' ContentType='application/vnd.ms-visio.page+xml'/>" +
        "<Override PartName='/visio/windows.xml' ContentType='application/vnd.ms-visio.windows+xml'/>" +
        "<Override PartName='/docProps/core.xml' ContentType='application/vnd.openxmlformats-package.core-properties+xml'/>" +
        "<Override PartName='/docProps/app.xml' ContentType='application/vnd.openxmlformats-officedocument.extended-properties+xml'/>" +
        "</Types>"

    $rootRels = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
        "<Relationship Id='rId1' Type='http://schemas.microsoft.com/visio/2010/relationships/document' Target='visio/document.xml'/>" +
        "<Relationship Id='rId2' Type='http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties' Target='docProps/core.xml'/>" +
        "<Relationship Id='rId3' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties' Target='docProps/app.xml'/>" +
        "</Relationships>"

    $docRels = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
        "<Relationship Id='rId1' Type='http://schemas.microsoft.com/visio/2010/relationships/pages' Target='pages/pages.xml'/>" +
        "<Relationship Id='rId2' Type='http://schemas.microsoft.com/visio/2010/relationships/windows' Target='windows.xml'/>" +
        "</Relationships>"

    $pagesRels = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
        "<Relationship Id='rId1' Type='http://schemas.microsoft.com/visio/2010/relationships/page' Target='page1.xml'/>" +
        "</Relationships>"

    $now = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $core = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<cp:coreProperties xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' " +
        "xmlns:dc='http://purl.org/dc/elements/1.1/' xmlns:dcterms='http://purl.org/dc/terms/' " +
        "xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'>" +
        "<dc:title>Diagramme NetScaler</dc:title><dc:creator>Export-NetScalerConfig</dc:creator>" +
        "<dcterms:created xsi:type='dcterms:W3CDTF'>$now</dcterms:created></cp:coreProperties>"

    $app = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'>" +
        "<Application>Export-NetScalerConfig.ps1</Application></Properties>"

    New-OpenXmlZip -Path $Path -Parts @{
        '[Content_Types].xml'              = $contentTypes
        '_rels/.rels'                      = $rootRels
        'docProps/core.xml'                = $core
        'docProps/app.xml'                 = $app
        'visio/document.xml'               = $documentXml
        'visio/_rels/document.xml.rels'    = $docRels
        'visio/pages/pages.xml'            = $pagesXml
        'visio/pages/_rels/pages.xml.rels' = $pagesRels
        'visio/pages/page1.xml'            = $pageContents
        'visio/windows.xml'                = $windowsXml
    }
    Write-Log "Diagramme Visio genere : $Path"
}

# =====================================================================
#  ORCHESTRATION
# =====================================================================
function Invoke-Export {
    param(
        [string]$ConfigFile,
        [string]$OutputDir,
        [string[]]$Formats
    )

    if (-not $ConfigFile -or -not (Test-Path -LiteralPath $ConfigFile)) {
        throw "Fichier ns.conf introuvable : '$ConfigFile'"
    }
    if (-not $OutputDir) { $OutputDir = Split-Path -Parent (Resolve-Path -LiteralPath $ConfigFile).Path }
    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    }
    $OutputDir = (Resolve-Path -LiteralPath $OutputDir).Path
    $Formats = @($Formats | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.ToLower().Trim() } | Where-Object { $_ } | Select-Object -Unique)

    Write-Log "Analyse du fichier : $ConfigFile"
    $inv = ConvertTo-NetScalerInventory -ConfigPath $ConfigFile
    Write-Log ("Trouve : {0} LB, {1} CS, {2} Gateway, {3} services, {4} service groups" -f `
        $inv.LbVservers.Count, $inv.CsVservers.Count, $inv.GatewayVservers.Count, $inv.Services.Count, $inv.ServiceGroups.Count)

    $base = [System.IO.Path]::GetFileNameWithoutExtension($ConfigFile)
    $script:LastDocxPath = $null

    if ($Formats -contains 'md') {
        Export-MdReport -Blocks (New-ReportModel -Inventory $inv) -Path (Join-Path $OutputDir "$base`_rapport.md")
    }
    if ($Formats -contains 'html') {
        Export-InteractiveHtml -Inventory $inv -Path (Join-Path $OutputDir "$base`_rapport.html")
    }
    if ($Formats -contains 'docx') {
        $script:LastDocxPath = Join-Path $OutputDir "$base`_rapport.docx"
        Export-DocxReport -Blocks (New-ReportModel -Inventory $inv) -Path $script:LastDocxPath
    }
    if ($Formats -contains 'pdf') {
        Export-PdfReport -Blocks (New-ReportModel -Inventory $inv) -Path (Join-Path $OutputDir "$base`_rapport.pdf") -TempDir $OutputDir
    }
    if ($Formats -contains 'vsdx') {
        Export-VisioDiagram -Inventory $inv -Path (Join-Path $OutputDir "$base`_diagramme.vsdx")
    }

    Write-Log "Export termine dans : $OutputDir"
    return $OutputDir
}

# =====================================================================
#  INTERFACE GRAPHIQUE
# =====================================================================
function Show-MainGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'NetScaler - Export LB / CS / Gateway'
    $form.ClientSize = New-Object System.Drawing.Size(740, 520)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedSingle'
    $form.MaximizeBox = $false

    $font = New-Object System.Drawing.Font('Segoe UI', 9)

    $lbl1 = New-Object System.Windows.Forms.Label
    $lbl1.Text = 'Fichier ns.conf :'; $lbl1.Location = New-Object System.Drawing.Point(20, 18)
    $lbl1.AutoSize = $true; $lbl1.Font = $font
    $form.Controls.Add($lbl1)

    $txtConf = New-Object System.Windows.Forms.TextBox
    $txtConf.Location = New-Object System.Drawing.Point(20, 40); $txtConf.Size = New-Object System.Drawing.Size(570, 23)
    $txtConf.Font = $font
    $form.Controls.Add($txtConf)

    $btnConf = New-Object System.Windows.Forms.Button
    $btnConf.Text = 'Parcourir...'; $btnConf.Location = New-Object System.Drawing.Point(600, 38)
    $btnConf.Size = New-Object System.Drawing.Size(115, 26); $btnConf.Font = $font
    $form.Controls.Add($btnConf)

    $lbl2 = New-Object System.Windows.Forms.Label
    $lbl2.Text = 'Dossier de sortie :'; $lbl2.Location = New-Object System.Drawing.Point(20, 78)
    $lbl2.AutoSize = $true; $lbl2.Font = $font
    $form.Controls.Add($lbl2)

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Location = New-Object System.Drawing.Point(20, 100); $txtOut.Size = New-Object System.Drawing.Size(570, 23)
    $txtOut.Font = $font
    $form.Controls.Add($txtOut)

    $btnOut = New-Object System.Windows.Forms.Button
    $btnOut.Text = 'Parcourir...'; $btnOut.Location = New-Object System.Drawing.Point(600, 98)
    $btnOut.Size = New-Object System.Drawing.Size(115, 26); $btnOut.Font = $font
    $form.Controls.Add($btnOut)

    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = 'Formats de sortie'; $grp.Location = New-Object System.Drawing.Point(20, 138)
    $grp.Size = New-Object System.Drawing.Size(460, 84); $grp.Font = $font
    $form.Controls.Add($grp)

    $chkMd = New-Object System.Windows.Forms.CheckBox
    $chkMd.Text = 'Markdown (.md)'; $chkMd.Location = New-Object System.Drawing.Point(15, 24); $chkMd.AutoSize = $true; $chkMd.Checked = $true; $chkMd.Font = $font
    $chkDocx = New-Object System.Windows.Forms.CheckBox
    $chkDocx.Text = 'Word (.docx)'; $chkDocx.Location = New-Object System.Drawing.Point(140, 24); $chkDocx.AutoSize = $true; $chkDocx.Checked = $true; $chkDocx.Font = $font
    $chkPdf = New-Object System.Windows.Forms.CheckBox
    $chkPdf.Text = 'PDF (.pdf)'; $chkPdf.Location = New-Object System.Drawing.Point(250, 24); $chkPdf.AutoSize = $true; $chkPdf.Checked = $true; $chkPdf.Font = $font
    $chkVsdx = New-Object System.Windows.Forms.CheckBox
    $chkVsdx.Text = 'Visio (.vsdx)'; $chkVsdx.Location = New-Object System.Drawing.Point(345, 24); $chkVsdx.AutoSize = $true; $chkVsdx.Checked = $true; $chkVsdx.Font = $font
    $chkHtml = New-Object System.Windows.Forms.CheckBox
    $chkHtml.Text = 'Page HTML interactive (.html)'; $chkHtml.Location = New-Object System.Drawing.Point(15, 46); $chkHtml.AutoSize = $true; $chkHtml.Checked = $true; $chkHtml.Font = $font
    $grp.Controls.Add($chkMd); $grp.Controls.Add($chkDocx); $grp.Controls.Add($chkPdf); $grp.Controls.Add($chkVsdx); $grp.Controls.Add($chkHtml)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = 'Generer'; $btnRun.Location = New-Object System.Drawing.Point(500, 176)
    $btnRun.Size = New-Object System.Drawing.Size(215, 44)
    $btnRun.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btnRun.BackColor = [System.Drawing.Color]::FromArgb(26, 60, 110)
    $btnRun.ForeColor = [System.Drawing.Color]::White
    $form.Controls.Add($btnRun)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Text = 'Ouvrir le dossier'; $btnOpen.Location = New-Object System.Drawing.Point(20, 228)
    $btnOpen.Size = New-Object System.Drawing.Size(160, 30); $btnOpen.Font = $font; $btnOpen.Enabled = $false
    $form.Controls.Add($btnOpen)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(20, 270); $txtLog.Size = New-Object System.Drawing.Size(695, 232)
    $txtLog.Multiline = $true; $txtLog.ReadOnly = $true; $txtLog.ScrollBars = 'Vertical'
    $txtLog.Font = New-Object System.Drawing.Font('Consolas', 9)
    $form.Controls.Add($txtLog)

    $btnConf.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'NetScaler conf (*.conf;*.txt)|*.conf;*.txt|Tous les fichiers (*.*)|*.*'
        $dlg.Title = 'Selectionner le fichier ns.conf'
        if ($dlg.ShowDialog() -eq 'OK') {
            $txtConf.Text = $dlg.FileName
            if (-not $txtOut.Text) { $txtOut.Text = Split-Path -Parent $dlg.FileName }
        }
    })

    $btnOut.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Dossier de sortie des rapports'
        if ($dlg.ShowDialog() -eq 'OK') { $txtOut.Text = $dlg.SelectedPath }
    })

    $btnOpen.Add_Click({
        if (Test-Path -LiteralPath $txtOut.Text) { Start-Process explorer.exe "`"$($txtOut.Text)`"" }
    })

    $btnRun.Add_Click({
        try {
            if (-not $txtConf.Text -or -not (Test-Path -LiteralPath $txtConf.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('Veuillez selectionner un fichier ns.conf valide.', 'Erreur', 'OK', 'Warning')
                return
            }
            if (-not $txtOut.Text) { $txtOut.Text = Split-Path -Parent $txtConf.Text }
            $fmts = @()
            if ($chkMd.Checked)   { $fmts += 'md' }
            if ($chkDocx.Checked) { $fmts += 'docx' }
            if ($chkPdf.Checked)  { $fmts += 'pdf' }
            if ($chkVsdx.Checked) { $fmts += 'vsdx' }
            if ($chkHtml.Checked) { $fmts += 'html' }
            if ($fmts.Count -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show('Selectionnez au moins un format de sortie.', 'Erreur', 'OK', 'Warning')
                return
            }
            $btnRun.Enabled = $false
            $txtLog.Clear()
            $script:LogBox = $txtLog
            $form.Refresh()
            Invoke-Export -ConfigFile $txtConf.Text -OutputDir $txtOut.Text -Formats $fmts | Out-Null
            $btnOpen.Enabled = $true
            [void][System.Windows.Forms.MessageBox]::Show("Export termine avec succes.`nDossier : $($txtOut.Text)", 'Termine', 'OK', 'Information')
        }
        catch {
            Write-Log "ERREUR : $($_.Exception.Message)" -Warn
            [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Erreur', 'OK', 'Error')
        }
        finally {
            $btnRun.Enabled = $true
            $script:LogBox = $null
        }
    })

    $form.AcceptButton = $btnRun
    [void]$form.ShowDialog()
    $form.Dispose()
}

# =====================================================================
#  EXPORT HTML INTERACTIF
# =====================================================================
function New-NetScalerJsonData {
    param($Inventory)
    $inv = $Inventory

    $lb = @()
    foreach ($vs in $inv.LbVservers.Values) {
        $members = @()
        foreach ($m in $vs.Members) {
            $kind = 'Service'
            if ($inv.ServiceGroups.Contains($m)) { $kind = 'ServiceGroup' }
            $ip = ''; $port = ''; $sub = @()
            if ($kind -eq 'Service') { $ip = $inv.Services[$m].IP; $port = $inv.Services[$m].Port }
            else { $sub = @($inv.ServiceGroups[$m].Members) }
            $members += [ordered]@{ name = $m; kind = $kind; ip = $ip; port = $port; members = $sub }
        }
        $lb += [ordered]@{
            name = $vs.Name; type = $vs.Type; ip = $vs.IP; port = $vs.Port; state = $vs.State
            method = $vs.Method; persist = $vs.Persist; comment = $vs.Comment; members = $members
        }
    }

    $cs = @()
    foreach ($vs in $inv.CsVservers.Values) {
        $pols = @()
        foreach ($pb in $vs.Policies) {
            $pols += [ordered]@{ name = $pb.Policy; rule = $pb.Rule; action = $pb.Action; priority = $pb.Priority }
        }
        $cs += [ordered]@{
            name = $vs.Name; type = $vs.Type; ip = $vs.IP; port = $vs.Port; state = $vs.State
            defaultLB = $vs.DefaultLB; targets = @($vs.Targets); policies = $pols
        }
    }

    $gw = @()
    foreach ($g in $inv.GatewayVservers.Values) {
        $gw += [ordered]@{
            name = $g.Name; type = $g.Type; ip = $g.IP; port = $g.Port; state = $g.State; fqdn = $g.Fqdn
            sessionPolicies = @($g.SessionPolicies | ForEach-Object { $_.Name })
            authPolicies    = @($g.AuthPolicies | ForEach-Object { $_.Name })
            urlPolicies     = @($g.UrlPolicies | ForEach-Object { $_.Name })
            trafficPolicies = @($g.TrafficPolicies | ForEach-Object { $_.Name })
            staServers      = @($g.StaServers)
            portalTheme     = $g.PortalTheme
        }
    }

    $svc = @()
    foreach ($s in $inv.Services.Values) {
        $svc += [ordered]@{ name = $s.Name; ip = $s.IP; type = $s.Type; port = $s.Port; state = $s.State; boundTo = @($s.BoundTo) }
    }

    $sgs = @()
    foreach ($s in $inv.ServiceGroups.Values) {
        $sgs += [ordered]@{ name = $s.Name; type = $s.Type; state = $s.State; members = @($s.Members); boundTo = @($s.BoundTo) }
    }

    return [ordered]@{
        source    = $inv.SourceFile
        generated = $inv.GeneratedOn.ToString('dd/MM/yyyy HH:mm')
        lb        = $lb
        cs        = $cs
        gw        = $gw
        services  = $svc
        sgs       = $sgs
    }
}

function Export-InteractiveHtml {
    param($Inventory, [string]$Path)

    $data = New-NetScalerJsonData -Inventory $Inventory
    $json = ConvertTo-Json -InputObject ([pscustomobject]$data) -Depth 8 -Compress
    $json = $json.Replace('<', '\u003c')

    $srcName = [System.IO.Path]::GetFileName($Inventory.SourceFile)
    $dateStr = $Inventory.GeneratedOn.ToString('dd/MM/yyyy HH:mm')

    $template = @'
<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8">
<title>Rapport NetScaler - LB / CS / Gateway</title>
<style>
:root { --blue:#1a3c6e; --blue2:#2e5f9e; --bg:#f4f6fa; --card:#fff; --line:#d7dfeb; --muted:#6b7a90; }
* { box-sizing:border-box; }
body { font-family:'Segoe UI',Arial,sans-serif; margin:0; background:var(--bg); color:#22303f; }
header { background:var(--blue); color:#fff; padding:18px 28px 20px; }
header h1 { margin:0 0 4px; font-size:20px; }
header .meta { font-size:12px; opacity:.85; }
#search { margin-top:12px; width:min(520px,100%); padding:9px 14px; border:none; border-radius:6px; font-size:13px; outline:none; }
nav { display:flex; gap:6px; padding:12px 28px 0; flex-wrap:wrap; }
nav button { border:1px solid var(--line); background:#fff; padding:8px 16px; border-radius:6px 6px 0 0; cursor:pointer; font-size:13px; color:#22303f; border-bottom:none; }
nav button.active { background:var(--blue); color:#fff; border-color:var(--blue); font-weight:600; }
nav .count { background:#e8edf5; color:var(--blue); border-radius:8px; padding:1px 7px; margin-left:6px; font-size:11px; }
nav button.active .count { background:rgba(255,255,255,.25); color:#fff; }
main { padding:0 28px 40px; }
#noresult { display:none; margin-top:22px; color:var(--muted); font-style:italic; }
.grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(350px,1fr)); gap:14px; margin-top:14px; }
.card { background:var(--card); border:1px solid var(--line); border-radius:8px; box-shadow:0 1px 2px rgba(20,40,80,.06); overflow:hidden; align-self:start; }
.card > .head { padding:12px 14px; cursor:pointer; display:flex; flex-direction:column; gap:7px; }
.card > .head:hover { background:#f8fafd; }
.card .title { font-weight:600; font-size:14px; color:var(--blue); word-break:break-all; }
.badges { display:flex; flex-wrap:wrap; gap:5px; }
.badge { font-size:10.5px; padding:2px 8px; border-radius:10px; background:#e8edf5; color:#33465e; white-space:nowrap; }
.badge.off { background:#fdecea; color:#a3372c; }
.badge.on  { background:#e5f3ea; color:#1e6b40; }
.badge.kind-lb { background:#dbe5f1; color:#1a3c6e; font-weight:600; }
.badge.kind-cs { background:#e2efda; color:#3a6b2f; font-weight:600; }
.badge.kind-gw { background:#fff2cc; color:#7a5b00; font-weight:600; }
.card .body { padding:4px 14px 14px; display:none; border-top:1px solid var(--line); }
.card.open .body { display:block; }
.row { display:flex; gap:8px; font-size:12.5px; padding:3px 0; }
.row .k { min-width:130px; color:var(--muted); flex-shrink:0; }
.row .v { word-break:break-all; }
.chips { display:flex; flex-wrap:wrap; gap:5px; margin:4px 0; }
.chip { font-size:11px; background:#f1f4f9; border:1px solid var(--line); border-radius:5px; padding:2px 7px; word-break:break-all; }
.sub { font-size:11px; color:var(--muted); text-transform:uppercase; letter-spacing:.4px; margin:10px 0 2px; }
pre.rule { background:#f6f8fb; border:1px solid var(--line); border-radius:5px; padding:6px 8px; font-size:11px; font-family:Consolas,monospace; white-space:pre-wrap; word-break:break-all; margin:2px 0 8px; }
.none { color:var(--muted); font-size:11.5px; font-style:italic; margin:2px 0; }
.hint { color:var(--muted); font-size:11px; margin-top:14px; }
</style>
</head>
<body>
<header>
  <h1>Citrix NetScaler - Inventaire interactif</h1>
  <div class="meta">Source : __SRC__ &nbsp;|&nbsp; Genere le : __DATE__</div>
  <input id="search" type="search" placeholder="Rechercher un nom, une IP, une politique, une action..." autofocus>
</header>
<nav id="tabs"></nav>
<main>
  <div id="content"></div>
  <div id="noresult">Aucun element ne correspond a la recherche.</div>
  <div class="hint">Cliquez sur une carte pour afficher le detail. La recherche filtre tous les onglets.</div>
</main>
<script>
const DATA = __DATA__;
const esc = s => { if (s === null || s === undefined || s === '') return '-'; return String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); };
const ipPort = o => (o.ip ? o.ip + (o.port ? ':' + o.port : '') : '-');
const stateBadge = st => (st === 'DISABLED' ? '<span class="badge off">DISABLED</span>' : '<span class="badge on">ENABLED</span>');
const none = '<div class="none">Aucun</div>';
const chips = arr => (arr && arr.length) ? '<div class="chips">' + arr.map(c => '<span class="chip">' + esc(c) + '</span>').join('') + '</div>' : none;
function rows(pairs) {
  return pairs.filter(p => p[1] !== null && p[1] !== undefined && p[1] !== '').map(p => '<div class="row"><span class="k">' + esc(p[0]) + '</span><span class="v">' + esc(p[1]) + '</span></div>').join('');
}
function listBlock(label, arr) {
  if (!arr || !arr.length) return '';
  return '<div class="sub">' + esc(label) + ' (' + arr.length + ')</div>' + chips(arr);
}
const RENDER = {
  lb: v => ({
    badges: ['<span class="badge kind-lb">LB</span>', esc(v.type), esc(ipPort(v)), stateBadge(v.state), v.method ? '<span class="badge">' + esc(v.method) + '</span>' : '', v.persist ? '<span class="badge">' + esc(v.persist) + '</span>' : ''].filter(Boolean).join(''),
    body: rows([['Commentaire', v.comment]]) +
      '<div class="sub">Services / Groupes lies (' + (v.members ? v.members.length : 0) + ')</div>' +
      (v.members && v.members.length ? '<div class="chips">' + v.members.map(m => '<span class="chip">' + esc(m.name) + (m.kind === 'ServiceGroup' ? ' (SG)' : (m.ip ? ' &mdash; ' + esc(m.ip + (m.port ? ':' + m.port : '')) : '')) + '</span>').join('') + '</div>' : none) +
      (v.members ? v.members.filter(m => m.kind === 'ServiceGroup' && m.members && m.members.length).map(m => '<div class="sub">' + esc(m.name) + ' - membres</div>' + chips(m.members)).join('') : '')
  }),
  cs: v => {
    let b = rows([['LB defaut', v.defaultLB]]);
    if (v.targets && v.targets.length) b += '<div class="sub">LB cibles (' + v.targets.length + ')</div>' + chips(v.targets);
    if (v.policies && v.policies.length) {
      b += '<div class="sub">Politiques (' + v.policies.length + ')</div>';
      v.policies.forEach(p => {
        b += '<div class="row"><span class="k">' + esc(p.name) + (p.priority ? ' (prio ' + esc(p.priority) + ')' : '') + '</span><span class="v">' + esc(p.action || '-') + '</span></div>';
        if (p.rule) b += '<pre class="rule">' + esc(p.rule) + '</pre>';
      });
    }
    return { badges: ['<span class="badge kind-cs">CS</span>', esc(v.type), esc(ipPort(v)), stateBadge(v.state)].join(''), body: b };
  },
  gw: v => {
    let b = rows([['FQDN', v.fqdn], ['Theme portail', v.portalTheme]]);
    b += listBlock('Politiques de session', v.sessionPolicies);
    b += listBlock("Politiques d'authentification", v.authPolicies);
    b += listBlock('Politiques URL (bookmarks)', v.urlPolicies);
    b += listBlock('Politiques de trafic (ICA)', v.trafficPolicies);
    b += listBlock('Serveurs STA', v.staServers);
    return { badges: ['<span class="badge kind-gw">GATEWAY</span>', esc(v.type), esc(ipPort(v)), stateBadge(v.state)].join(''), body: b };
  },
  svc: v => ({ badges: ['<span class="badge">SERVICE</span>', esc(v.type), esc(ipPort(v)), stateBadge(v.state)].join(''), body: listBlock('Lie au(x) LB', v.boundTo) }),
  sg:  v => ({ badges: ['<span class="badge">SERVICE GROUP</span>', esc(v.type), stateBadge(v.state)].join(''), body: listBlock('Membres', v.members) + listBlock('Lie au(x) LB', v.boundTo) })
};
const TABS = [
  { id:'lb',  label:'Load Balancing',   items:DATA.lb || [] },
  { id:'cs',  label:'Content Switching', items:DATA.cs || [] },
  { id:'gw',  label:'Citrix Gateway',    items:DATA.gw || [] },
  { id:'svc', label:'Services',          items:DATA.services || [] },
  { id:'sg',  label:'Service Groups',    items:DATA.sgs || [] }
];
let active = TABS[0].id, query = '';
function matches(item) { if (!query) return true; return JSON.stringify(item).toLowerCase().indexOf(query) !== -1; }
function renderTabs() {
  document.getElementById('tabs').innerHTML = TABS.map(t => {
    const n = t.items.filter(matches).length;
    return '<button data-id="' + t.id + '" class="' + (t.id === active ? 'active' : '') + '">' + esc(t.label) + '<span class="count">' + n + '</span></button>';
  }).join('');
  document.querySelectorAll('#tabs button').forEach(b => b.addEventListener('click', () => { active = b.dataset.id; render(); }));
}
function card(item) {
  const r = RENDER[active](item);
  return '<div class="card"><div class="head"><div class="title">' + esc(item.name) + '</div><div class="badges">' + r.badges + '</div></div><div class="body">' + r.body + '</div></div>';
}
function render() {
  renderTabs();
  const t = TABS.find(x => x.id === active);
  const items = t.items.filter(matches);
  document.getElementById('content').innerHTML = items.length ? '<div class="grid">' + items.map(card).join('') + '</div>' : '';
  document.getElementById('noresult').style.display = items.length ? 'none' : 'block';
  document.querySelectorAll('.card > .head').forEach(h => h.addEventListener('click', () => h.parentElement.classList.toggle('open')));
}
document.getElementById('search').addEventListener('input', e => { query = e.target.value.trim().toLowerCase(); render(); });
render();
</script>
</body>
</html>
'@

    $html = $template.Replace('__DATA__', $json).Replace('__SRC__', (ConvertTo-XmlText $srcName)).Replace('__DATE__', $dateStr)
    [System.IO.File]::WriteAllText($Path, $html, (New-Object System.Text.UTF8Encoding($false)))
    Write-Log "Page HTML interactive generee : $Path"
}

# =====================================================================
#  POINT D'ENTREE
# =====================================================================
if ($Gui -or (-not $ConfigFile -and -not $NoGui)) {
    Show-MainGui
}
elseif ($ConfigFile) {
    Invoke-Export -ConfigFile $ConfigFile -OutputDir $OutputDir -Formats $Formats | Out-Null
}
else {
    Write-Host 'Usage : .\Export-NetScalerConfig.ps1 -ConfigFile <ns.conf> [-OutputDir <dossier>] [-Formats md,docx,pdf,vsdx] [-NoGui]'
    Write-Host '        .\Export-NetScalerConfig.ps1            (interface graphique)'
}
