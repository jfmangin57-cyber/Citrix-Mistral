<#
.SYNOPSIS
    Extract the configuration of a Citrix NetScaler (ADC) ns.conf into a Word (.docx)
    or Markdown (.md) report.

.DESCRIPTION
    Sections generated (empty sections are skipped):
      1  System & network   : hostname, version, features/modes, NSIP / SNIP / MIP / VIP addresses,
                              virtual-server addresses, default gateway & routes, VLANs, interfaces,
                              HA, cluster, DNS / NTP / SNMP / syslog / users
      2  Backend servers    : every "add server" with the services / service groups / LB vservers using it
      3  Services           : services, service groups, group members, custom monitors
      4  Load balancing     : LB vservers, LB -> backend -> server map, policy bindings
      5  Content switching  : CS vservers, actions, policies, bindings and the full
                              CS -> policy -> LB -> service -> server traffic-flow matrix
      6  Gateway & auth     : NetScaler Gateway (VPN) vservers and bindings, authentication objects
      7  SSL                : certificate keys, links, vserver / service bindings, profiles
      8  Policies           : rewrite / responder / compression / audit ... and global bindings
      9  GSLB               : sites, services, vservers
      Appendix A            : every remaining configuration object found (nothing is silently dropped)
      Appendix B            : command inventory (count per command type)

    The output format follows the extension of -OutputPath: .docx (default) produces a Word
    document, .md produces a Markdown file. The same sections and masking are used for both.

    Choose what goes into the document with -Sections (command line) or with the check boxes of the
    graphical interface (-Gui, Windows only).

    Passwords, shared secrets, SNMP community strings, etc. are masked unless -IncludeSecrets is used.
    No Word installation and no PowerShell modules are needed: the .docx package is written directly.
    Works on Windows PowerShell 5.1 and PowerShell 7+ (Windows, Linux, macOS).

.PARAMETER ConfPath
    Path to the ns.conf file.

.PARAMETER OutputPath
    Output .docx or .md path. Default: same folder / name as the ns.conf, extension .docx.
    An extension of .md selects the Markdown format, anything else .docx (Word).

.PARAMETER Title
    Report title.

.PARAMETER Sections
    What to include, as a list of section names (default: all). Names: Identity, Ips, Routes, Vlans, Ha,
    Mgmt, Servers, Services, Lb, Cs, Gw, Ssl, Policies, Gslb, OtherConfig, Inventory.
    Shortcuts: All, System (Identity..Mgmt), Traffic (Servers, Services, Lb, Cs), Gateway (= Gw), Policy.
    Example: -Sections Cs,Lb,Policies,Gw

.PARAMETER Gui
    Open the graphical interface (Windows only): pick the ns.conf, tick the sections to include
    (CS, LB, policies, Gateway, SSL, HA ...), click "Create report". ConfPath is optional in this mode;
    -OutputPath, -Title, -Sections and -IncludeSecrets preset the window.

.PARAMETER IncludeSecrets
    Do not mask passwords / community strings / shared secrets found in the file.

.EXAMPLE
    .\NsConf2Word.ps1 .\ns.conf

.EXAMPLE
    # only content switching, load balancing, policies and Gateway
    .\NsConf2Word.ps1 .\ns.conf -Sections Cs,Lb,Policies,Gw

.EXAMPLE
    # Markdown report instead of Word
    .\NsConf2Word.ps1 .\ns.conf -OutputPath .\ns.conf-report.md

.EXAMPLE
    # graphical interface with check boxes
    .\NsConf2Word.ps1 -Gui

.EXAMPLE
    .\NsConf2Word.ps1 .\ns.conf -OutputPath C:\temp\ns-prod-01.docx -Title "ns-prod-01 configuration"
#>
[CmdletBinding(DefaultParameterSetName = 'Cli')]
param(
    [Parameter(ParameterSetName = 'Cli', Mandatory = $true, Position = 0)]
    [Parameter(ParameterSetName = 'Gui', Position = 0)]
    [string]$ConfPath,
    [string]$OutputPath,
    [string]$Title = 'Citrix NetScaler - Configuration report',
    [string[]]$Sections,
    [switch]$IncludeSecrets,
    [Parameter(ParameterSetName = 'Gui', Mandatory = $true)][switch]$Gui
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:ShowSecrets = [bool]$IncludeSecrets
$script:IsMd = $false              # $true while a Markdown (.md) report is being built

# =========================================================================== #
# 1. Parsing
# =========================================================================== #

$K_VERBS = @('add', 'set', 'bind', 'enable', 'disable', 'link', 'import')
# namespaces whose objects are written as "<verb> <ns> <object> <name> ..." (3 words before the name)
$K_THREE = @('ns', 'lb', 'cs', 'ssl', 'vpn', 'authentication', 'authorization', 'aaa', 'ha', 'cluster', 'dns',
    'ntp', 'snmp', 'system', 'rewrite', 'responder', 'cmp', 'audit', 'gslb', 'appflow', 'appfw', 'tm', 'cache',
    'network', 'policy', 'filter', 'dos', 'bot', 'ipsec', 'lsn', 'transform', 'videooptimization', 'stream',
    'ica', 'rdp', 'db', 'feo', 'subscriber', 'pq', 'sc', 'qos', 'spillover', 'protocol', 'mps', 'lldp', 'lacp',
    'quic', 'traffic', 'urlfiltering', 'ulfd', 'wi', 'pcp', 'mgmt', 'basic', 'adm', 'reputation', 'rise', 'user')
$K_SECRETVAL = '(?i)passw|secret|passphrase|authkey|privpass|radkey|communityname|sessionkey|keyblob|serverkey|saltkey|clientsecret|certkeypass|pkcs12'
# objects whose positional arguments from index N on are secrets
$K_SECRETPOS = @{ 'add system user' = 1; 'set system user' = 1; 'add aaa user' = 1; 'set aaa user' = 1
    'add snmp community' = 0; 'set snmp community' = 0 }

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
    # -> @{ Pos = string[]; Opts = hashtable (lower-cased keys); Pairs = list of @{K;V} in file order }
    param([string[]]$Tokens)
    $pos = New-Object System.Collections.Generic.List[string]
    $pairs = New-Object System.Collections.Generic.List[object]
    $opts = @{}
    $i = 0
    $cnt = @($Tokens).Count
    while ($i -lt $cnt) {
        $tk = $Tokens[$i]
        if (Test-Flag $tk) {
            $key = $tk.Substring(1)
            if (($i + 1) -lt $cnt -and -not (Test-Flag $Tokens[$i + 1])) {
                $val = $Tokens[$i + 1]; $i += 2
                if ($key -ieq 'ifnum') {      # interface lists: -ifnum 1/3 1/4 LA/1
                    while ($i -lt $cnt -and $Tokens[$i] -match '^(\d+/\d+|\d+/\d+/\d+|LA/\d+|LO/\d+|CLA/\d+)$') { $val += ' ' + $Tokens[$i]; $i++ }
                }
            }
            else { $val = $true; $i += 1 }
            $opts[$key.ToLowerInvariant()] = $val
            $pairs.Add(@{ K = $key; V = $val })
        }
        else { $pos.Add($tk); $i += 1 }
    }
    return @{ Pos = $pos.ToArray(); Opts = $opts; Pairs = $pairs }
}

function Get-Slice {
    param([string[]]$Arr, [int]$From)
    if (@($Arr).Count -le $From) { return , @() }
    return , @($Arr[$From..(@($Arr).Count - 1)])
}

$script:Cmds = [ordered]@{}      # lower-case command key -> List of entries
$script:Disp = @{}               # lower-case command key -> display text
$script:Handled = New-Object 'System.Collections.Generic.HashSet[string]'
$script:NsVersion = ''
$script:LineCount = 0

function Read-NsConf {
    param([string]$Path)
    foreach ($raw in [System.IO.File]::ReadLines($Path)) {
        $line = $raw.Trim()
        if (-not $line) { continue }
        if ($line.StartsWith('#')) {
            if (-not $script:NsVersion -and $line -match '^#NS(\S+)\s+Build\s+(\S+)') {
                $script:NsVersion = 'NS' + $Matches[1] + ' build ' + $Matches[2]
            }
            continue
        }
        $t = ConvertTo-Tokens $line
        if ($t.Count -lt 2) { continue }
        $verb = $t[0].ToLowerInvariant()
        if ($K_VERBS -notcontains $verb) { continue }
        $nTok = 2
        if ($t.Count -ge 3 -and ($K_THREE -contains $t[1].ToLowerInvariant()) -and -not (Test-Flag $t[2])) { $nTok = 3 }
        $disp = ($t[0..($nTok - 1)] -join ' ')
        $key = $disp.ToLowerInvariant()
        $a = Split-Args (Get-Slice $t $nTok)
        if (-not $script:Cmds.Contains($key)) {
            $script:Cmds[$key] = New-Object System.Collections.Generic.List[object]
            $script:Disp[$key] = $disp
        }
        $script:Cmds[$key].Add(@{ Obj = $key; Pos = $a.Pos; Opts = $a.Opts; Pairs = $a.Pairs; Raw = $line })
        $script:LineCount++
    }
}

# ---- accessors ----------------------------------------------------------- #

function Get-E {
    # entries of a command key (marks the key as handled)
    param([string]$Obj)
    [void]$script:Handled.Add($Obj)
    if ($script:Cmds.Contains($Obj)) { return , [object[]]$script:Cmds[$Obj].ToArray() }
    return , [object[]]@()
}

function Get-P {
    param($Entry, [int]$Index)
    if (@($Entry.Pos).Count -gt $Index) { return [string]$Entry.Pos[$Index] }
    return ''
}

function Get-O {
    param($Entry, [string]$Key)
    $lk = $Key.ToLowerInvariant()
    if ($Entry.Opts.ContainsKey($lk)) {
        $v = $Entry.Opts[$lk]
        if ($v -is [bool]) { return 'yes' }
        return [string]$v
    }
    return ''
}

function Protect-Value {
    param([string]$Obj, [string]$LowerKey, [string]$Value)
    if ($script:ShowSecrets) { return $Value }
    if ($LowerKey -match $K_SECRETVAL) { return '********' }
    if ($LowerKey -eq 'key' -and $Obj -notmatch 'ssl') { return '********' }
    return $Value
}

function Get-OptText {
    # "key=value; key2" for all options (secrets masked), optionally skipping some keys
    param($Entry, [string[]]$Skip = @(), [string]$Sep = '; ')
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($pr in $Entry.Pairs) {
        $lk = ([string]$pr.K).ToLowerInvariant()
        if ($Skip -contains $lk) { continue }
        if ($pr.V -is [bool]) { $parts.Add([string]$pr.K) }
        else { $parts.Add([string]$pr.K + '=' + (Protect-Value $Entry.Obj $lk ([string]$pr.V))) }
    }
    return ($parts -join $Sep)
}

function Get-PosText {
    param($Entry, [int]$From = 0)
    $out = New-Object System.Collections.Generic.List[string]
    $secretFrom = -1
    if ($K_SECRETPOS.ContainsKey($Entry.Obj)) { $secretFrom = $K_SECRETPOS[$Entry.Obj] }
    for ($i = $From; $i -lt @($Entry.Pos).Count; $i++) {
        if ($secretFrom -ge 0 -and $i -ge $secretFrom -and -not $script:ShowSecrets) { $out.Add('********') }
        else { $out.Add([string]$Entry.Pos[$i]) }
    }
    return ($out -join ' ')
}

function Get-NameText {
    param($Entry)
    if ($K_SECRETPOS.ContainsKey($Entry.Obj) -and $K_SECRETPOS[$Entry.Obj] -eq 0 -and -not $script:ShowSecrets) { return '********' }
    return (Get-P $Entry 0)
}

function Get-Details {
    param($Entry, [int]$PosFrom = 1, [string[]]$Skip = @())
    $p = Get-PosText $Entry $PosFrom
    $o = Get-OptText $Entry $Skip
    if ($p -and $o) { return "$p`n$o" }
    return "$p$o"
}

function Get-Ep {
    param([string]$Ip, [string]$Port)
    if ($Ip -and $Port -and $Port -ne '0') { return "${Ip}:${Port}" }
    return $Ip
}

function Get-StateText {
    param($Entry)
    $s = Get-O $Entry 'state'
    if ($s) { return $s.ToUpperInvariant() }
    return 'ENABLED'
}

# =========================================================================== #
# 2. Word (OOXML) building blocks
# =========================================================================== #

$K_TEXTW = 15398            # A4 landscape, 0.5" margins: 16838 - 2*720 twips
$NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

$script:Front = New-Object System.Text.StringBuilder
$script:Main = New-Object System.Text.StringBuilder
$script:Out = $script:Main          # current target
$script:Toc = New-Object System.Collections.Generic.List[object]
$script:H1 = 0; $script:H2 = 0; $script:BmId = 0

function Format-Xml {
    param([string]$S)
    if ($null -eq $S) { return '' }
    $clean = [regex]::Replace($S, '[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}

function New-WRun {
    param([string]$Text, [bool]$Bold = $false, [bool]$Italic = $false, [string]$Color = '', [int]$Size = 0)
    $rpr = ''
    if ($Bold) { $rpr += '<w:b/><w:bCs/>' }
    if ($Italic) { $rpr += '<w:i/><w:iCs/>' }
    if ($Color) { $rpr += '<w:color w:val="' + $Color + '"/>' }
    if ($Size -gt 0) { $rpr += '<w:sz w:val="' + $Size + '"/><w:szCs w:val="' + $Size + '"/>' }
    if ($rpr) { $rpr = '<w:rPr>' + $rpr + '</w:rPr>' }
    $lines = $Text -split "`r?`n"
    $inner = ($lines | ForEach-Object { '<w:t xml:space="preserve">' + (Format-Xml $_) + '</w:t>' }) -join '<w:br/>'
    return '<w:r>' + $rpr + $inner + '</w:r>'
}

function Add-WPara {
    param([string]$Text, [string]$Style = '', [bool]$Bold = $false, [bool]$Italic = $false, [string]$Color = '', [int]$Size = 0)
    if ($script:IsMd) {
        if ($Style -eq 'Title') { [void]$script:Out.Append('# ' + $Text + "`n`n"); return }
        if ($Style -eq 'Subtitle') { [void]$script:Out.Append('*' + $Text + "*`n`n"); return }
        [void]$script:Out.Append($Text + "`n`n"); return
    }
    $ppr = ''
    if ($Style) { $ppr = '<w:pPr><w:pStyle w:val="' + $Style + '"/></w:pPr>' }
    [void]$script:Out.Append('<w:p>' + $ppr + (New-WRun $Text $Bold $Italic $Color $Size) + '</w:p>')
}

function Add-Note {
    param([string]$Text)
    if ($script:IsMd) { [void]$script:Out.Append('*' + $Text + "*`n`n"); return }
    Add-WPara -Text $Text -Style 'Note'
}

function Add-Heading {
    param([string]$Text, [int]$Level = 1)
    $label = $Text
    if ($Level -eq 1) { $script:H1++; $script:H2 = 0; $label = "$($script:H1). $Text" }
    elseif ($Level -eq 2) { $script:H2++; $label = "$($script:H1).$($script:H2) $Text" }
    if ($Level -le 2) {
        $script:BmId++
        $bm = "_Toc$($script:BmId)"
        $script:Toc.Add(@{ Level = $Level; Text = $label; Bm = $bm })
    }
    if ($script:IsMd) {
        [void]$script:Out.Append(('#' * ($Level + 1)) + ' ' + $label + "`n`n")
        return
    }
    $xml = ''
    if ($Level -le 2) {
        $xml = '<w:p><w:pPr><w:pStyle w:val="Heading' + $Level + '"/></w:pPr><w:bookmarkStart w:id="' + $script:BmId + '" w:name="' + $bm + '"/>' +
        (New-WRun $label) + '<w:bookmarkEnd w:id="' + $script:BmId + '"/></w:p>'
    }
    else {
        $xml = '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr>' + (New-WRun $label) + '</w:p>'
    }
    [void]$script:Out.Append($xml)
}

function Add-WTable {
    param([string[]]$Headers, $Rows, [double[]]$Widths, [string]$Empty = 'None configured.')
    if ($null -eq $Rows -or $Rows.Count -eq 0) { Add-Note $Empty; return }
    if ($script:IsMd) {
        $nCol = $Headers.Count
        $esc = { param($v) ([string]$v).Replace('|', '\|').Replace("`r", '').Replace("`n", '<br>') }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('| ' + (($Headers | ForEach-Object { & $esc $_ }) -join ' | ') + " |`n")
        [void]$sb.Append('|' + ((' --- |') * $nCol) + "`n")
        foreach ($row in $Rows) {
            $cells = @()
            for ($i = 0; $i -lt $nCol; $i++) {
                $txt = ''
                if ($i -lt @($row).Count -and $null -ne @($row)[$i]) { $txt = [string]@($row)[$i] }
                $cells += (& $esc $txt)
            }
            [void]$sb.Append('| ' + ($cells -join ' | ') + " |`n")
        }
        [void]$sb.Append("`n")
        [void]$script:Out.Append($sb.ToString())
        return
    }
    $nCol = $Headers.Count
    if (-not $Widths -or $Widths.Count -ne $nCol) { $Widths = @(1..$nCol | ForEach-Object { 1.0 }) }
    $sum = 0.0; foreach ($w in $Widths) { $sum += $w }
    $dxa = New-Object System.Collections.Generic.List[int]
    $used = 0
    for ($i = 0; $i -lt $nCol; $i++) {
        if ($i -eq $nCol - 1) { $v = $K_TEXTW - $used } else { $v = [int][Math]::Floor($Widths[$i] / $sum * $K_TEXTW) }
        $dxa.Add($v); $used += $v
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="' + $K_TEXTW + '" w:type="dxa"/>' +
        '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/></w:tblBorders>' +
        '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="30" w:type="dxa"/><w:left w:w="70" w:type="dxa"/>' +
        '<w:bottom w:w="30" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>')
    foreach ($d in $dxa) { [void]$sb.Append('<w:gridCol w:w="' + $d + '"/>') }
    [void]$sb.Append('</w:tblGrid>')

    # header row
    [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>')
    for ($i = 0; $i -lt $nCol; $i++) {
        [void]$sb.Append('<w:tc><w:tcPr><w:tcW w:w="' + $dxa[$i] + '" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr>' +
            '<w:p><w:pPr><w:pStyle w:val="TableText"/></w:pPr>' + (New-WRun $Headers[$i] $true $false 'FFFFFF') + '</w:p></w:tc>')
    }
    [void]$sb.Append('</w:tr>')

    $band = $false
    foreach ($row in $Rows) {
        $fill = 'FFFFFF'; if ($band) { $fill = 'F2F5FA' }
        $band = -not $band
        [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
        for ($i = 0; $i -lt $nCol; $i++) {
            $txt = ''
            if ($i -lt @($row).Count -and $null -ne @($row)[$i]) { $txt = [string]@($row)[$i] }
            [void]$sb.Append('<w:tc><w:tcPr><w:tcW w:w="' + $dxa[$i] + '" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="' + $fill + '"/></w:tcPr>' +
                '<w:p><w:pPr><w:pStyle w:val="TableText"/></w:pPr>' + (New-WRun $txt) + '</w:p></w:tc>')
        }
        [void]$sb.Append('</w:tr>')
    }
    [void]$sb.Append('</w:tbl><w:p><w:pPr><w:pStyle w:val="TableText"/></w:pPr></w:p>')
    [void]$script:Out.Append($sb.ToString())
}

function New-Rows { return , (New-Object System.Collections.Generic.List[object]) }

# =========================================================================== #
# 3. Model
# =========================================================================== #

function Get-ServerIp {
    param([string]$Token)
    if ($script:SrvMap.ContainsKey($Token)) {
        $ip = Get-P $script:SrvMap[$Token] 1
        if ($ip) { return $ip }
    }
    return $Token
}

function Get-ServerState {
    param([string]$Token)
    if ($script:SrvMap.ContainsKey($Token)) { return (Get-StateText $script:SrvMap[$Token]) }
    return 'ENABLED'
}

function Merge-State {
    param([string[]]$States)
    foreach ($s in $States) { if ($s -and $s -ne 'ENABLED') { return $s } }
    return 'ENABLED'
}

function Build-Model {
    $script:SrvMap = @{}; $script:SvcMap = @{}; $script:SgMap = @{}
    $script:SgMembers = @{}; $script:BackendMon = @{}
    $script:LbMap = @{}; $script:LbNames = New-Object System.Collections.Generic.List[string]
    $script:LbBackends = @{}; $script:LbPolBinds = @{}
    $script:CsMap = @{}; $script:CsNames = New-Object System.Collections.Generic.List[string]
    $script:CsRoutes = @{}; $script:CsDefault = @{}; $script:CsOtherBinds = New-Object System.Collections.Generic.List[object]
    $script:CsPol = @{}; $script:CsAct = @{}
    $script:ServerUsers = @{}

    foreach ($e in (Get-E 'add server')) { $script:SrvMap[(Get-P $e 0)] = $e }
    foreach ($e in (Get-E 'add service')) {
        $n = Get-P $e 0; $script:SvcMap[$n] = $e
        $st = Get-P $e 1
        if (-not $script:ServerUsers.ContainsKey($st)) { $script:ServerUsers[$st] = New-Object System.Collections.Generic.List[string] }
        $script:ServerUsers[$st].Add("service $n")
    }
    foreach ($e in (Get-E 'add servicegroup')) {
        $n = Get-P $e 0; $script:SgMap[$n] = $e
        $script:SgMembers[$n] = New-Object System.Collections.Generic.List[object]
    }
    foreach ($e in (Get-E 'bind servicegroup')) {
        $sg = Get-P $e 0
        if (-not $script:SgMembers.ContainsKey($sg)) { $script:SgMembers[$sg] = New-Object System.Collections.Generic.List[object] }
        if (@($e.Pos).Count -ge 2) {
            $srv = Get-P $e 1
            $script:SgMembers[$sg].Add(@{ Server = $srv; Port = (Get-P $e 2); Weight = (Get-O $e 'weight'); State = (Get-StateText $e) })
            if (-not $script:ServerUsers.ContainsKey($srv)) { $script:ServerUsers[$srv] = New-Object System.Collections.Generic.List[string] }
            if (-not $script:ServerUsers[$srv].Contains("service group $sg")) { $script:ServerUsers[$srv].Add("service group $sg") }
        }
        $mon = Get-O $e 'monitorname'
        if ($mon) {
            if (-not $script:BackendMon.ContainsKey($sg)) { $script:BackendMon[$sg] = New-Object System.Collections.Generic.List[string] }
            $script:BackendMon[$sg].Add($mon)
        }
    }
    foreach ($e in (Get-E 'bind service')) {
        $sv = Get-P $e 0; $mon = Get-O $e 'monitorname'
        if ($mon) {
            if (-not $script:BackendMon.ContainsKey($sv)) { $script:BackendMon[$sv] = New-Object System.Collections.Generic.List[string] }
            $script:BackendMon[$sv].Add($mon)
        }
    }

    foreach ($e in (Get-E 'add lb vserver')) {
        $n = Get-P $e 0; $script:LbMap[$n] = $e; $script:LbNames.Add($n)
        $script:LbBackends[$n] = New-Object System.Collections.Generic.List[string]
        $script:LbPolBinds[$n] = New-Object System.Collections.Generic.List[object]
    }
    foreach ($e in (Get-E 'bind lb vserver')) {
        $lb = Get-P $e 0
        if (-not $script:LbBackends.ContainsKey($lb)) {
            $script:LbBackends[$lb] = New-Object System.Collections.Generic.List[string]
            $script:LbPolBinds[$lb] = New-Object System.Collections.Generic.List[object]
        }
        if (Get-O $e 'policyname') { $script:LbPolBinds[$lb].Add($e) }
        elseif (@($e.Pos).Count -ge 2) { $script:LbBackends[$lb].Add((Get-P $e 1)) }
    }

    foreach ($e in (Get-E 'add cs action')) { $script:CsAct[(Get-P $e 0)] = $e }
    foreach ($e in (Get-E 'add cs policy')) { $script:CsPol[(Get-P $e 0)] = $e }
    foreach ($e in (Get-E 'add cs vserver')) {
        $n = Get-P $e 0; $script:CsMap[$n] = $e; $script:CsNames.Add($n)
        $script:CsRoutes[$n] = New-Object System.Collections.Generic.List[object]
        if (Get-O $e 'lbvserver') { $script:CsDefault[$n] = Get-O $e 'lbvserver' }
    }
    foreach ($e in (Get-E 'set cs vserver')) {
        $n = Get-P $e 0
        if (Get-O $e 'lbvserver') { $script:CsDefault[$n] = Get-O $e 'lbvserver' }
    }
    foreach ($e in (Get-E 'bind cs vserver')) {
        $cs = Get-P $e 0
        if (-not $script:CsRoutes.ContainsKey($cs)) { $script:CsRoutes[$cs] = New-Object System.Collections.Generic.List[object] }
        $pol = Get-O $e 'policyname'
        if ($pol) {
            if ($script:CsPol.ContainsKey($pol)) {
                $target = Get-O $e 'targetlbvserver'
                if (-not $target -and @($e.Pos).Count -ge 2) { $target = Get-P $e 1 }
                if (-not $target) {
                    $pe = $script:CsPol[$pol]
                    $act = Get-O $pe 'action'
                    if ($act -and $script:CsAct.ContainsKey($act)) {
                        $ae = $script:CsAct[$act]
                        $target = Get-O $ae 'targetlbvserver'
                        if (-not $target) { $target = Get-O $ae 'targetvserver' }
                    }
                }
                $script:CsRoutes[$cs].Add(@{ Policy = $pol; Priority = (Get-O $e 'priority'); Goto = (Get-O $e 'gotopriorityexpression'); Target = $target })
            }
            else { $script:CsOtherBinds.Add($e) }
        }
        else {
            $lbArg = ''
            if (@($e.Pos).Count -ge 2) { $lbArg = Get-P $e 1 } else { $lbArg = Get-O $e 'lbvserver' }
            if ($lbArg) { $script:CsDefault[$cs] = $lbArg }
        }
    }
}

function Set-ModelOrders {
    # hashtable iteration order is random per process: keep the order of the file instead
    $sgs = New-Object System.Collections.Generic.List[string]
    foreach ($e in (Get-E 'add servicegroup')) { $sgs.Add((Get-P $e 0)) }
    foreach ($k in @($script:SgMembers.Keys | Sort-Object)) { if (-not $sgs.Contains($k)) { $sgs.Add($k) } }
    $script:SgOrder = $sgs.ToArray()
    $lbs = New-Object System.Collections.Generic.List[string]
    foreach ($n in $script:LbNames) { $lbs.Add($n) }
    foreach ($k in @($script:LbBackends.Keys | Sort-Object)) { if (-not $lbs.Contains($k)) { $lbs.Add($k) } }
    $script:LbOrder = $lbs.ToArray()
}

function Get-BackendRows {
    # -> List of @{Kind; Server; Ip; Port; Weight; State} for a service / service group
    param([string]$Backend)
    $out = New-Object System.Collections.Generic.List[object]
    if ($script:SvcMap.ContainsKey($Backend)) {
        $s = $script:SvcMap[$Backend]
        $tok = Get-P $s 1
        $out.Add(@{ Kind = 'Service'; Server = $tok; Ip = (Get-ServerIp $tok); Port = (Get-P $s 3); Weight = ''
                State = (Merge-State @((Get-StateText $s), (Get-ServerState $tok))) })
    }
    elseif ($script:SgMembers.ContainsKey($Backend)) {
        foreach ($m in $script:SgMembers[$Backend]) {
            $out.Add(@{ Kind = 'Service group'; Server = $m.Server; Ip = (Get-ServerIp $m.Server); Port = $m.Port; Weight = $m.Weight
                    State = (Merge-State @($m.State, (Get-ServerState $m.Server))) })
        }
        if ($out.Count -eq 0) { $out.Add(@{ Kind = 'Service group'; Server = ''; Ip = ''; Port = ''; Weight = ''; State = '' }) }
    }
    else {
        $out.Add(@{ Kind = '(not defined)'; Server = ''; Ip = ''; Port = ''; Weight = ''; State = '' })
    }
    return , $out
}

function Get-VsAddr {
    param($Entry)
    return (Get-Ep (Get-P $Entry 2) (Get-P $Entry 3))
}

# =========================================================================== #
# 3b. Selectable sections
# =========================================================================== #

# Name -> Group / Label (check box) / Skip (regex of the command keys that belong to the section;
# when a section is not selected its commands are NOT dumped into "Appendix A - other configuration")
$K_SECTIONS = [ordered]@{
    Identity    = @{ Group = 'System and network'; Label = 'Identity, features and global settings'
        Skip = '^(set ns (config|hostname|param|tcpparam|httpparam)|(enable|disable) ns (feature|mode)|set lb parameter)$' }
    Ips         = @{ Group = 'System and network'; Label = 'IP addresses (NSIP / SNIP / MIP / VIP) and virtual-server VIPs'
        Skip = '^add ns ip6?$' }
    Routes      = @{ Group = 'System and network'; Label = 'Default gateway and static routes'
        Skip = '^add route6?$' }
    Vlans       = @{ Group = 'System and network'; Label = 'VLANs, interfaces and channels'
        Skip = '^((add|bind) vlan|(add|bind|set) channel|set interface)$' }
    Ha          = @{ Group = 'System and network'; Label = 'High availability and cluster'
        Skip = '^((add|set) ha node|(add|set|bind) cluster .+)$' }
    Mgmt        = @{ Group = 'System and network'; Label = 'DNS, NTP, SNMP, syslog and users'
        Skip = '^(add|set|bind|enable|disable) (dns|ntp|snmp|audit|system) ' }
    Servers     = @{ Group = 'Traffic management'; Label = 'Backend servers'
        Skip = '^(add|set) server$' }
    Services    = @{ Group = 'Traffic management'; Label = 'Services, service groups and monitors'
        Skip = '^((add|set|bind) (service|servicegroup)|(add|set|bind) lb monitor)$' }
    Lb          = @{ Group = 'Traffic management'; Label = 'Load balancing (LB vservers, LB > backend map)'
        Skip = '^(add|set|bind) lb (?!monitor|parameter)' }
    Cs          = @{ Group = 'Traffic management'; Label = 'Content switching (vservers, policies, traffic flow)'
        Skip = '^(add|set|bind) cs ' }
    Gw          = @{ Group = 'Security and other'; Label = 'NetScaler Gateway and authentication'
        Skip = '^(add|set|bind|enable) (vpn|authentication|aaa) ' }
    Ssl         = @{ Group = 'Security and other'; Label = 'SSL certificates and bindings'
        Skip = '^(add|set|bind|link|enable|disable) ssl ' }
    Policies    = @{ Group = 'Security and other'; Label = 'Policies, actions and global bindings (rewrite, responder, ...)'
        Skip = '^(add|set|bind|enable|disable) (rewrite|responder|cmp|appflow|authorization|appfw|tm|cache|filter|transform|policy|dos|bot|stream|feo|ica) | global$' }
    Gslb        = @{ Group = 'Security and other'; Label = 'GSLB'
        Skip = '^(add|set|bind|enable) gslb ' }
    OtherConfig = @{ Group = 'Appendices'; Label = 'Appendix A - every other configuration object'; Skip = '' }
    Inventory   = @{ Group = 'Appendices'; Label = 'Appendix B - command inventory (count per command type)'; Skip = '' }
}
$K_SYSNAMES = @('Identity', 'Ips', 'Routes', 'Vlans', 'Ha', 'Mgmt')
$script:Sel = @($K_SECTIONS.Keys)

function Test-Sel {
    param([string]$Name)
    return ($script:Sel -contains $Name)
}

function Skip-Section {
    # mark the commands of a section as handled without printing them
    param([string]$Name)
    $rx = $K_SECTIONS[$Name].Skip
    if (-not $rx) { return }
    foreach ($k in @($script:Cmds.Keys)) { if ($k -match $rx) { [void]$script:Handled.Add($k) } }
}

function Get-SectionCount {
    param([string]$Name)
    $rx = $K_SECTIONS[$Name].Skip
    if (-not $rx) { return -1 }
    $total = 0
    foreach ($k in @($script:Cmds.Keys)) { if ($k -match $rx) { $total += $script:Cmds[$k].Count } }
    return $total
}

function Resolve-Sections {
    # names / shortcuts -> canonical list of section names (canonical order). No names = everything.
    param([string[]]$Names)
    $all = @($K_SECTIONS.Keys)
    $names2 = @($Names | ForEach-Object { $_ -split '[,;]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($names2.Count -eq 0) { return , $all }
    $alias = @{
        all = $all; system = $K_SYSNAMES; traffic = @('Servers', 'Services', 'Lb', 'Cs'); gateway = @('Gw'); aaa = @('Gw')
        policy = @('Policies'); backend = @('Servers'); network = @('Ips', 'Routes', 'Vlans'); content = @('Cs'); switching = @('Cs')
    }
    $chosen = New-Object System.Collections.Generic.List[string]
    $bad = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names2) {
        $lk = $n.ToLowerInvariant()
        $hit = @($all | Where-Object { $_.ToLowerInvariant() -eq $lk })
        if ($hit.Count) { $chosen.Add($hit[0]) }
        elseif ($alias.ContainsKey($lk)) { foreach ($a in $alias[$lk]) { $chosen.Add($a) } }
        else { $bad.Add($n) }
    }
    if ($bad.Count) { throw ("Unknown section(s): " + ($bad -join ', ') + ". Valid names: " + ($all -join ', ') + ". Shortcuts: All, System, Traffic, Gateway, Policy.") }
    return , @($all | Where-Object { $chosen.Contains($_) })
}

# =========================================================================== #
# 4. Report sections
# =========================================================================== #

function Add-GenericGroup {
    # one small table per not-yet-handled command key that matches $Regex
    param([string]$Regex, [string]$NameHeader = 'Name', [int]$Level = 3)
    $keys = @($script:Cmds.Keys | Where-Object { $_ -match $Regex -and -not $script:Handled.Contains($_) })
    foreach ($k in $keys) {
        $entries = Get-E $k
        Add-Heading ("$($script:Disp[$k]) ($($entries.Count))") $Level
        $rows = New-Rows
        foreach ($e in $entries) {
            $rows.Add(@((Get-NameText $e), (Get-Details $e 1)))
        }
        Add-WTable @($NameHeader, 'Details') $rows @(2.5, 10)
    }
}

function Read-Identity {
    # hostname / NSIP are needed by the summary and by several sections, whatever is selected
    $nsip = ''; $mask = ''
    foreach ($e in (Get-E 'set ns config')) {
        if (Get-O $e 'ipaddress') { $nsip = Get-O $e 'ipaddress' }
        if (Get-O $e 'netmask') { $mask = Get-O $e 'netmask' }
    }
    $script:Nsip = $nsip; $script:NsMask = $mask
    $hn = ''
    foreach ($e in (Get-E 'set ns hostname')) { $hn = Get-P $e 0 }
    $script:Hostname = $hn
}

function Add-SystemSection {
    Add-Heading 'System and network' 1

    if (Test-Sel 'Identity') {
    # ---- identity ----
    Add-Heading 'Identity and global settings' 2
    $cfg = Get-E 'set ns config'
    $nsip = $script:Nsip; $mask = $script:NsMask; $hn = $script:Hostname
    $feat = New-Object System.Collections.Generic.List[string]
    foreach ($e in (Get-E 'enable ns feature')) { foreach ($p in $e.Pos) { $feat.Add($p) } }
    $featOff = New-Object System.Collections.Generic.List[string]
    foreach ($e in (Get-E 'disable ns feature')) { foreach ($p in $e.Pos) { $featOff.Add($p) } }
    $modes = New-Object System.Collections.Generic.List[string]
    foreach ($e in (Get-E 'enable ns mode')) { foreach ($p in $e.Pos) { $modes.Add($p) } }
    $modesOff = New-Object System.Collections.Generic.List[string]
    foreach ($e in (Get-E 'disable ns mode')) { foreach ($p in $e.Pos) { $modesOff.Add($p) } }
    $kv = New-Rows
    $kv.Add(@('Hostname', $hn))
    $kv.Add(@('Software version (from file header)', $script:NsVersion))
    $kv.Add(@('NetScaler IP (NSIP)', $nsip))
    $kv.Add(@('NSIP netmask', $mask))
    $kv.Add(@('Features enabled', ($feat -join ', ')))
    if ($featOff.Count) { $kv.Add(@('Features disabled', ($featOff -join ', '))) }
    $kv.Add(@('Modes enabled', ($modes -join ', ')))
    if ($modesOff.Count) { $kv.Add(@('Modes disabled', ($modesOff -join ', '))) }
    foreach ($e in $cfg) {
        $o = Get-OptText $e @('ipaddress', 'netmask')
        if ($o) { $kv.Add(@('set ns config', $o)) }
    }
    foreach ($e in (Get-E 'set ns param')) { $kv.Add(@('set ns param', (Get-OptText $e))) }
    foreach ($e in (Get-E 'set ns tcpparam')) { $kv.Add(@('set ns tcpParam', (Get-OptText $e))) }
    foreach ($e in (Get-E 'set ns httpparam')) { $kv.Add(@('set ns httpParam', (Get-OptText $e))) }
    foreach ($e in (Get-E 'set lb parameter')) { $kv.Add(@('set lb parameter', (Get-OptText $e))) }
    Add-WTable @('Setting', 'Value') $kv @(3, 10)

    }
    else { Skip-Section 'Identity' }

    if (Test-Sel 'Ips') {
    # ---- IP addresses ----
    $nsip = $script:Nsip; $mask = $script:NsMask
    Add-Heading 'NetScaler IP addresses (NSIP / SNIP / MIP / VIP)' 2
    $rows = New-Rows
    if ($nsip) { $rows.Add(@('NSIP', $nsip, $mask, 'Management IP of this node', '', '')) }
    $mgmtKeys = @('mgmtaccess', 'telnet', 'ssh', 'gui', 'snmp', 'ftp', 'restrictaccess', 'dynamicrouting')
    foreach ($e in (Get-E 'add ns ip')) {
        $type = Get-O $e 'type'; if (-not $type) { $type = 'SNIP' }
        $mg = New-Object System.Collections.Generic.List[string]
        foreach ($mk in $mgmtKeys) { $v = Get-O $e $mk; if ($v) { $mg.Add("$mk=$v") } }
        $rows.Add(@($type.ToUpperInvariant(), (Get-P $e 0), (Get-P $e 1), ($mg -join '; '), (Get-O $e 'vserver'),
                (Get-OptText $e (@('type', 'vserver') + $mgmtKeys))))
    }
    foreach ($e in (Get-E 'add ns ip6')) {
        $type = Get-O $e 'type'; if (-not $type) { $type = 'SNIP' }
        $rows.Add(@(($type.ToUpperInvariant() + ' (IPv6)'), (Get-P $e 0), '', '', (Get-O $e 'vserver'), (Get-OptText $e @('type', 'vserver'))))
    }
    Add-WTable @('Type', 'IP address', 'Netmask', 'Management access', 'vServer', 'Other options') $rows @(1.2, 2.2, 2.2, 4, 1.4, 4) 'No IP addresses found.'

    # ---- virtual server addresses ----
    Add-Heading 'Virtual server addresses (VIPs)' 2
    $rows = New-Rows
    $sets = @(
        @('Load balancing', 'add lb vserver'), @('Content switching', 'add cs vserver'),
        @('Gateway (VPN)', 'add vpn vserver'), @('Authentication (AAA)', 'add authentication vserver'),
        @('GSLB', 'add gslb vserver'), @('Cache redirection', 'add cr vserver'))
    foreach ($s in $sets) {
        foreach ($e in (Get-E $s[1])) {
            $rows.Add(@($s[0], (Get-P $e 0), (Get-P $e 2), (Get-P $e 3), (Get-P $e 1), (Get-StateText $e)))
        }
    }
    Add-WTable @('Virtual server type', 'Name', 'IP address', 'Port', 'Protocol', 'State') $rows @(3, 4, 3, 1.2, 1.5, 1.5)

    }
    else { Skip-Section 'Ips' }

    if (Test-Sel 'Routes') {
    # ---- routes ----
    Add-Heading 'Default gateway and static routes' 2
    $rows = New-Rows
    foreach ($e in (Get-E 'add route')) {
        $net = Get-P $e 0; $mk = Get-P $e 1
        $role = ''
        if ($net -eq '0.0.0.0' -and $mk -eq '0.0.0.0') { $role = 'DEFAULT GATEWAY' }
        $rows.Add(@($role, $net, $mk, (Get-P $e 2), (Get-O $e 'distance'), (Get-O $e 'cost'), (Get-OptText $e @('distance', 'cost'))))
    }
    foreach ($e in (Get-E 'add route6')) {
        $net = Get-P $e 0
        $role = ''; if ($net -eq '::/0') { $role = 'DEFAULT GATEWAY (IPv6)' }
        $rows.Add(@($role, $net, '', (Get-P $e 1), (Get-O $e 'distance'), (Get-O $e 'cost'), (Get-OptText $e @('distance', 'cost'))))
    }
    Add-WTable @('Role', 'Network', 'Netmask', 'Gateway', 'Distance', 'Cost', 'Other options') $rows @(2.2, 2.4, 2.4, 2.4, 1, 1, 3) 'No static routes / default gateway found.'

    }
    else { Skip-Section 'Routes' }

    if (Test-Sel 'Vlans') {
    # ---- VLANs ----
    $vlans = Get-E 'add vlan'
    $vbinds = Get-E 'bind vlan'
    if ($vlans.Count -or $vbinds.Count) {
        Add-Heading 'VLANs' 2
        $ids = New-Object System.Collections.Generic.List[string]
        $alias = @{}
        foreach ($e in $vlans) { $ids.Add((Get-P $e 0)); $alias[(Get-P $e 0)] = Get-O $e 'aliasname' }
        foreach ($e in $vbinds) { $v = Get-P $e 0; if (-not $ids.Contains($v)) { $ids.Add($v) } }
        $rows = New-Rows
        foreach ($id in $ids) {
            $ifs = New-Object System.Collections.Generic.List[string]
            $ips = New-Object System.Collections.Generic.List[string]
            foreach ($e in $vbinds) {
                if ((Get-P $e 0) -ne $id) { continue }
                if (Get-O $e 'ifnum') {
                    $tag = 'untagged'; if ($e.Opts.ContainsKey('tagged')) { $tag = 'tagged' }
                    $ifs.Add((Get-O $e 'ifnum') + " ($tag)")
                }
                if (Get-O $e 'ipaddress') { $ips.Add((Get-O $e 'ipaddress') + ' ' + (Get-P $e 1)) }
            }
            $rows.Add(@($id, $alias[$id], ($ifs -join "`n"), ($ips -join "`n")))
        }
        Add-WTable @('VLAN ID', 'Alias', 'Interfaces', 'Bound IP addresses') $rows @(1, 3, 5, 5)
    }

    # ---- interfaces / channels ----
    $ch = Get-E 'add channel'; $chb = Get-E 'bind channel'; $itf = Get-E 'set interface'
    if ($ch.Count -or $chb.Count -or $itf.Count) {
        Add-Heading 'Interfaces and channels' 2
        $rows = New-Rows
        foreach ($e in $ch) { $rows.Add(@('Channel', (Get-P $e 0), (Get-Details $e 1))) }
        foreach ($e in $chb) { $rows.Add(@('Channel binding', (Get-P $e 0), (Get-Details $e 1))) }
        foreach ($e in $itf) { $rows.Add(@('Interface', (Get-P $e 0), (Get-Details $e 1))) }
        Add-WTable @('Type', 'Name / ID', 'Settings') $rows @(2, 2, 10)
    }

    }
    else { Skip-Section 'Vlans' }

    if (Test-Sel 'Ha') {
    # ---- HA ----
    Add-Heading 'High availability (HA)' 2
    $peers = Get-E 'add ha node'; $local = Get-E 'set ha node'
    if ($peers.Count -eq 0 -and $local.Count -eq 0) {
        Add-Note 'No HA configuration found - the node appears to be standalone (or clustered).'
    }
    else {
        $rows = New-Rows
        foreach ($e in $peers) { $rows.Add(@('HA peer node', ('ID ' + (Get-P $e 0)), ('Peer NSIP ' + (Get-P $e 1)), (Get-OptText $e))) }
        foreach ($e in $local) { $rows.Add(@('Local HA settings', '', '', (Get-OptText $e))) }
        Add-WTable @('Item', 'Node', 'Address', 'Settings') $rows @(2.5, 1.5, 3, 8)
    }

    # ---- cluster ----
    $ci = Get-E 'add cluster instance'; $cn = Get-E 'add cluster node'
    if ($ci.Count -or $cn.Count) {
        Add-Heading 'Cluster' 2
        $rows = New-Rows
        foreach ($e in $ci) { $rows.Add(@('Cluster instance', (Get-P $e 0), (Get-OptText $e))) }
        foreach ($e in $cn) { $rows.Add(@('Cluster node', ('ID ' + (Get-P $e 0) + '  ' + (Get-P $e 1)), (Get-OptText $e))) }
        Add-WTable @('Item', 'ID / address', 'Settings') $rows @(2.5, 3, 9)
        Add-GenericGroup '^(set|bind) cluster '
    }

    }
    else { Skip-Section 'Ha' }

    if (Test-Sel 'Mgmt') {
    # ---- management services ----
    $mg = @($script:Cmds.Keys | Where-Object { $_ -match '^(add|set|bind|enable|disable) (dns|ntp|snmp|audit|system) ' -and -not $script:Handled.Contains($_) })
    if ($mg.Count) {
        Add-Heading 'Management services (DNS, NTP, SNMP, syslog, users)' 2
        Add-GenericGroup '^(add|set|bind|enable|disable) (dns|ntp|snmp|audit|system) '
    }
    }
    else { Skip-Section 'Mgmt' }
}

function Add-BackendServersSection {
    Add-Heading 'Backend servers' 1
    $rows = New-Rows
    foreach ($e in (Get-E 'add server')) {
        $n = Get-P $e 0
        $users = ''
        if ($script:ServerUsers.ContainsKey($n)) { $users = ($script:ServerUsers[$n] -join "`n") }
        $lbs = New-Object System.Collections.Generic.List[string]
        if ($script:ServerUsers.ContainsKey($n)) {
            foreach ($u in $script:ServerUsers[$n]) {
                $bn = $u -replace '^service group ', '' -replace '^service ', ''
                foreach ($lb in $script:LbOrder) {
                    if ($script:LbBackends[$lb].Contains($bn) -and -not $lbs.Contains($lb)) { $lbs.Add($lb) }
                }
            }
        }
        $rows.Add(@($n, (Get-P $e 1), (Get-StateText $e), (Get-O $e 'comment'), $users, ($lbs -join "`n"),
                (Get-OptText $e @('state', 'comment'))))
    }
    Add-WTable @('Server name', 'IP / FQDN', 'State', 'Comment', 'Used by (services / groups)', 'Behind LB vserver(s)', 'Other options') $rows @(2.2, 2.2, 1.2, 2.2, 3, 2.6, 2)
}

function Add-ServicesSection {
    Add-Heading 'Services, service groups and monitors' 1
    Add-Heading 'Services' 2
    $rows = New-Rows
    foreach ($e in (Get-E 'add service')) {
        $n = Get-P $e 0; $tok = Get-P $e 1
        $mon = ''; if ($script:BackendMon.ContainsKey($n)) { $mon = ($script:BackendMon[$n] -join ', ') }
        $rows.Add(@($n, $tok, (Get-ServerIp $tok), (Get-P $e 2), (Get-P $e 3), (Get-StateText $e), $mon, (Get-OptText $e @('state'))))
    }
    Add-WTable @('Service', 'Server', 'Server IP', 'Protocol', 'Port', 'State', 'Monitors', 'Other options') $rows @(2.4, 2, 2, 1.2, 1, 1.2, 2.2, 4) 'No standalone services configured (service groups only).'

    Add-Heading 'Service groups' 2
    $rows = New-Rows
    foreach ($e in (Get-E 'add servicegroup')) {
        $n = Get-P $e 0
        $mon = ''; if ($script:BackendMon.ContainsKey($n)) { $mon = ($script:BackendMon[$n] -join ', ') }
        $cnt = 0; if ($script:SgMembers.ContainsKey($n)) { $cnt = $script:SgMembers[$n].Count }
        $rows.Add(@($n, (Get-P $e 1), (Get-StateText $e), $cnt, $mon, (Get-OptText $e @('state'))))
    }
    Add-WTable @('Service group', 'Protocol', 'State', 'Members', 'Monitors', 'Other options') $rows @(3, 1.5, 1.4, 1.2, 3, 5) 'No service groups configured.'

    Add-Heading 'Service group members' 2
    $rows = New-Rows
    foreach ($sg in $script:SgOrder) {
        foreach ($m in $script:SgMembers[$sg]) {
            $rows.Add(@($sg, $m.Server, (Get-ServerIp $m.Server), $m.Port, $m.Weight, (Merge-State @($m.State, (Get-ServerState $m.Server)))))
        }
    }
    Add-WTable @('Service group', 'Server', 'Server IP', 'Port', 'Weight', 'State') $rows @(3, 2.5, 2.5, 1, 1, 1.5)

    $mons = Get-E 'add lb monitor'
    if ($mons.Count) {
        Add-Heading 'Custom monitors' 2
        $rows = New-Rows
        foreach ($e in $mons) {
            $n = Get-P $e 0
            $used = New-Object System.Collections.Generic.List[string]
            foreach ($k in @($script:BackendMon.Keys | Sort-Object)) { if ($script:BackendMon[$k].Contains($n)) { $used.Add($k) } }
            $rows.Add(@($n, (Get-P $e 1), (Get-OptText $e), ($used -join ', ')))
        }
        Add-WTable @('Monitor', 'Type', 'Settings', 'Bound to') $rows @(2.5, 1.5, 8, 3)
    }
    Add-GenericGroup '^(set|bind) lb monitor' 'Monitor'
}

function Add-LbSection {
    Add-Heading 'Load balancing' 1
    Add-Heading 'Load balancing virtual servers' 2
    $rows = New-Rows
    foreach ($n in $script:LbNames) {
        $e = $script:LbMap[$n]
        $meth = Get-O $e 'lbmethod'; if (-not $meth) { $meth = 'ROUNDROBIN (default)' }
        $pers = Get-O $e 'persistencetype'; if (-not $pers) { $pers = 'NONE' }
        if ((Get-O $e 'timeout') -and $pers -ne 'NONE') { $pers += ' (timeout ' + (Get-O $e 'timeout') + ')' }
        $fb = New-Object System.Collections.Generic.List[string]
        if (Get-O $e 'backupvserver') { $fb.Add('backup: ' + (Get-O $e 'backupvserver')) }
        if (Get-O $e 'redirecturl') { $fb.Add('redirect: ' + (Get-O $e 'redirecturl')) }
        $bk = ''
        if ($script:LbBackends.ContainsKey($n)) { $bk = ($script:LbBackends[$n] -join "`n") }
        $rows.Add(@($n, (Get-StateText $e), (Get-P $e 1), (Get-VsAddr $e), $meth, $pers, ($fb -join "`n"), $bk,
                (Get-OptText $e @('state', 'lbmethod', 'persistencetype', 'timeout', 'backupvserver', 'redirecturl'))))
    }
    Add-WTable @('LB vserver', 'State', 'Proto', 'VIP:port', 'Method', 'Persistence', 'Backup / redirect', 'Bound services / groups', 'Other options') $rows @(2.2, 1.2, 1, 2.4, 1.8, 2, 1.8, 2.4, 3) 'No LB virtual servers configured.'

    Add-Heading 'Load balancer to backend server map' 2
    $rows = New-Rows
    foreach ($n in $script:LbNames) {
        $e = $script:LbMap[$n]
        $vip = Get-VsAddr $e
        if ($script:LbBackends[$n].Count -eq 0) { $rows.Add(@($n, $vip, '(none bound)', '', '', '', '', '', '')); continue }
        foreach ($b in $script:LbBackends[$n]) {
            foreach ($r in (Get-BackendRows $b)) {
                $rows.Add(@($n, $vip, $b, $r.Kind, $r.Server, $r.Ip, $r.Port, $r.Weight, $r.State))
            }
        }
    }
    Add-WTable @('LB vserver', 'VIP:port', 'Service / group', 'Type', 'Server', 'Server IP', 'Port', 'Weight', 'State') $rows @(2.4, 2.6, 2.4, 1.5, 2, 2.2, 1, 1, 1.4)

    $rows = New-Rows
    foreach ($n in $script:LbOrder) {
        foreach ($e in $script:LbPolBinds[$n]) {
            $rows.Add(@($n, (Get-O $e 'policyname'), (Get-O $e 'priority'), (Get-O $e 'type'), (Get-O $e 'gotopriorityexpression'),
                    (Get-OptText $e @('policyname', 'priority', 'type', 'gotopriorityexpression'))))
        }
    }
    if ($rows.Count) {
        Add-Heading 'LB virtual server policy bindings' 2
        Add-WTable @('LB vserver', 'Policy', 'Priority', 'Type', 'Goto', 'Other') $rows @(3, 3, 1, 1.5, 2, 3)
    }
}

function Add-CsSection {
    Add-Heading 'Content switching' 1
    Add-Heading 'Content switching virtual servers' 2
    $rows = New-Rows
    foreach ($n in $script:CsNames) {
        $e = $script:CsMap[$n]
        $def = ''; if ($script:CsDefault.ContainsKey($n)) { $def = $script:CsDefault[$n] }
        $rows.Add(@($n, (Get-StateText $e), (Get-P $e 1), (Get-VsAddr $e), $def, $script:CsRoutes[$n].Count, (Get-OptText $e @('state', 'lbvserver'))))
    }
    Add-WTable @('CS vserver', 'State', 'Proto', 'VIP:port', 'Default LB target', 'Policy bindings', 'Other options') $rows @(2.5, 1.3, 1, 2.6, 2.5, 1.3, 4) 'No content switching virtual servers configured.'

    Add-Heading 'CS actions' 2
    $rows = New-Rows
    foreach ($e in (Get-E 'add cs action')) {
        $tg = Get-O $e 'targetlbvserver'; if (-not $tg) { $tg = Get-O $e 'targetvserver' }; if (-not $tg) { $tg = Get-O $e 'targetvserverexpr' }
        $rows.Add(@((Get-P $e 0), $tg, (Get-OptText $e @('targetlbvserver', 'targetvserver', 'targetvserverexpr'))))
    }
    Add-WTable @('Action', 'Target vserver', 'Other options') $rows @(3, 3, 8)

    Add-Heading 'CS policies' 2
    $rows = New-Rows
    foreach ($e in (Get-E 'add cs policy')) {
        $rule = Get-O $e 'rule'
        if (-not $rule -and (Get-O $e 'url')) { $rule = 'URL ' + (Get-O $e 'url') }
        if (-not $rule -and (Get-O $e 'domain')) { $rule = 'DOMAIN ' + (Get-O $e 'domain') }
        $rows.Add(@((Get-P $e 0), $rule, (Get-O $e 'action'), (Get-OptText $e @('rule', 'url', 'domain', 'action'))))
    }
    Add-WTable @('Policy', 'Rule / expression', 'Action', 'Other options') $rows @(2.5, 8, 2.5, 2)

    Add-Heading 'CS policy bindings (routing order)' 2
    $rows = New-Rows
    foreach ($n in $script:CsNames) {
        $sorted = @($script:CsRoutes[$n] | Sort-Object { if ($_.Priority -match '^\d+$') { [int64]$_.Priority } else { [int64]999999999 } })
        foreach ($r in $sorted) {
            $rule = ''; $act = ''
            if ($script:CsPol.ContainsKey($r.Policy)) { $rule = Get-O $script:CsPol[$r.Policy] 'rule'; $act = Get-O $script:CsPol[$r.Policy] 'action' }
            $rows.Add(@($n, $r.Priority, $r.Policy, $rule, $act, $r.Target, $r.Goto))
        }
        if ($script:CsDefault.ContainsKey($n)) { $rows.Add(@($n, '', '(default target)', '', '', $script:CsDefault[$n], '')) }
    }
    Add-WTable @('CS vserver', 'Priority', 'Policy', 'Rule', 'Action', 'Target LB vserver', 'Goto') $rows @(2.2, 1, 2.2, 6, 2, 2.4, 1.2)

    if ($script:CsOtherBinds.Count) {
        Add-Heading 'Other policies bound to CS vservers (rewrite / responder / ...)' 2
        $rows = New-Rows
        foreach ($e in $script:CsOtherBinds) {
            $rows.Add(@((Get-P $e 0), (Get-O $e 'policyname'), (Get-O $e 'priority'), (Get-O $e 'type'),
                    (Get-OptText $e @('policyname', 'priority', 'type'))))
        }
        Add-WTable @('CS vserver', 'Policy', 'Priority', 'Type', 'Other') $rows @(3, 3, 1, 1.5, 4)
    }

    Add-Heading 'Traffic flow: CS vserver > policy > LB vserver > service > backend server' 2
    $rows = New-Rows
    foreach ($n in $script:CsNames) {
        $cs = $script:CsMap[$n]
        $csAddr = (Get-P $cs 1) + ' ' + (Get-VsAddr $cs)
        $routes = New-Object System.Collections.Generic.List[object]
        $sorted = @($script:CsRoutes[$n] | Sort-Object { if ($_.Priority -match '^\d+$') { [int64]$_.Priority } else { [int64]999999999 } })
        foreach ($r in $sorted) {
            $rule = ''
            if ($script:CsPol.ContainsKey($r.Policy)) { $rule = Get-O $script:CsPol[$r.Policy] 'rule' }
            $routes.Add(@{ Policy = $r.Policy; Rule = $rule; Prio = $r.Priority; Target = $r.Target })
        }
        if ($script:CsDefault.ContainsKey($n)) { $routes.Add(@{ Policy = '(default)'; Rule = ''; Prio = ''; Target = $script:CsDefault[$n] }) }
        if ($routes.Count -eq 0) { $rows.Add(@($n, $csAddr, '', '', '', '', '', '', '', '', '')); continue }
        foreach ($r in $routes) {
            $lbName = $r.Target; $lbAddr = ''
            if ($lbName -and $script:LbMap.ContainsKey($lbName)) { $lbAddr = (Get-P $script:LbMap[$lbName] 1) + ' ' + (Get-VsAddr $script:LbMap[$lbName]) }
            $backs = @()
            if ($lbName -and $script:LbBackends.ContainsKey($lbName)) { $backs = @($script:LbBackends[$lbName]) }
            if ($backs.Count -eq 0) { $rows.Add(@($n, $csAddr, $r.Policy, $r.Rule, $r.Prio, $lbName, $lbAddr, '', '', '', '')); continue }
            foreach ($b in $backs) {
                foreach ($br in (Get-BackendRows $b)) {
                    $rows.Add(@($n, $csAddr, $r.Policy, $r.Rule, $r.Prio, $lbName, $lbAddr, $b, $br.Server,
                            (Get-Ep $br.Ip $br.Port), $br.State))
                }
            }
        }
    }
    Add-WTable @('CS vserver', 'CS address', 'CS policy', 'Rule', 'Prio', 'LB vserver', 'LB address', 'Service / group', 'Server', 'Server IP:port', 'State') $rows @(1.8, 2.2, 1.7, 3.6, 0.8, 1.8, 2.2, 1.9, 1.6, 2.2, 1.2)
    Add-GenericGroup '^(set|add) cs (?!vserver|policy|action)'
}

function Add-GatewaySection {
    $vpn = Get-E 'add vpn vserver'; $vb = Get-E 'bind vpn vserver'; $av = Get-E 'add authentication vserver'
    $hasOther = @($script:Cmds.Keys | Where-Object { $_ -match '^(add|set|bind|enable) (vpn|authentication|aaa) ' -and -not $script:Handled.Contains($_) }).Count
    if (-not ($vpn.Count -or $av.Count -or $hasOther)) { return }
    Add-Heading 'NetScaler Gateway and authentication' 1
    if ($vpn.Count) {
        Add-Heading 'Gateway (VPN) virtual servers' 2
        $rows = New-Rows
        foreach ($e in $vpn) { $rows.Add(@((Get-P $e 0), (Get-StateText $e), (Get-P $e 1), (Get-VsAddr $e), (Get-OptText $e @('state')))) }
        Add-WTable @('Gateway vserver', 'State', 'Proto', 'VIP:port', 'Options') $rows @(2.5, 1.3, 1, 2.8, 8)
        Add-Heading 'Gateway vserver bindings' 2
        $rows = New-Rows
        foreach ($e in (Get-E 'bind vpn vserver')) {
            $first = ''; if ($e.Pairs.Count) { $first = [string]$e.Pairs[0].K }
            $rows.Add(@((Get-P $e 0), $first, (Get-OptText $e)))
        }
        Add-WTable @('Gateway vserver', 'Binding type', 'Details') $rows @(2.5, 2.5, 10)
    }
    if ($av.Count) {
        Add-Heading 'Authentication virtual servers' 2
        $rows = New-Rows
        foreach ($e in $av) { $rows.Add(@((Get-P $e 0), (Get-StateText $e), (Get-P $e 1), (Get-VsAddr $e), (Get-OptText $e @('state')))) }
        Add-WTable @('AAA vserver', 'State', 'Proto', 'VIP:port', 'Options') $rows @(2.5, 1.3, 1, 2.8, 8)
        $rows = New-Rows
        foreach ($e in (Get-E 'bind authentication vserver')) {
            $first = ''; if ($e.Pairs.Count) { $first = [string]$e.Pairs[0].K }
            $rows.Add(@((Get-P $e 0), $first, (Get-OptText $e)))
        }
        if ($rows.Count) { Add-Heading 'Authentication vserver bindings' 3; Add-WTable @('AAA vserver', 'Binding type', 'Details') $rows @(2.5, 2.5, 10) }
    }
    Add-Heading 'Gateway and authentication objects' 2
    Add-GenericGroup '^(add|set|bind|enable) (vpn|authentication|aaa) '
}

function Add-SslSection {
    $ck = Get-E 'add ssl certkey'
    $has = $ck.Count -or @($script:Cmds.Keys | Where-Object { $_ -match ' ssl ' -and -not $script:Handled.Contains($_) }).Count -or $script:Cmds.Contains('bind ssl vserver')
    if (-not $has) { return }
    Add-Heading 'SSL certificates and bindings' 1
    Add-Heading 'Certificate keys' 2
    $rows = New-Rows
    foreach ($e in $ck) {
        $rows.Add(@((Get-P $e 0), (Get-O $e 'cert'), (Get-O $e 'key'), (Get-O $e 'expirymonitor'), (Get-O $e 'notificationperiod'),
                (Get-OptText $e @('cert', 'key', 'expirymonitor', 'notificationperiod'))))
    }
    Add-WTable @('Cert-key name', 'Certificate file', 'Key file', 'Expiry monitor', 'Notify (days)', 'Other') $rows @(2.5, 3.5, 3.5, 1.5, 1.2, 3)
    $rows = New-Rows
    foreach ($e in (Get-E 'link ssl certkey')) { $rows.Add(@((Get-P $e 0), (Get-P $e 1))) }
    if ($rows.Count) { Add-Heading 'Certificate chain links' 3; Add-WTable @('Certificate', 'Linked to CA certificate') $rows @(5, 5) }
    Add-Heading 'SSL bindings' 2
    $rows = New-Rows
    foreach ($s in @(@('vserver', 'bind ssl vserver'), @('service', 'bind ssl service'), @('service group', 'bind ssl servicegroup'))) {
        foreach ($e in (Get-E $s[1])) {
            $first = ''; if ($e.Pairs.Count) { $first = [string]$e.Pairs[0].K }
            $rows.Add(@($s[0], (Get-P $e 0), $first, (Get-OptText $e)))
        }
    }
    Add-WTable @('Entity type', 'Entity', 'Binding', 'Details') $rows @(1.8, 3, 2.5, 8)
    Add-GenericGroup '^(add|set|bind) ssl ' 'Name'
}

function Add-PolicySection {
    $rx = '^(add|set|bind|enable|disable) (rewrite|responder|cmp|appflow|authorization|appfw|tm|cache|filter|transform|policy|dos|bot|stream|feo|ica) '
    $keys = @($script:Cmds.Keys | Where-Object { $_ -match $rx -and -not $script:Handled.Contains($_) })
    $glob = @($script:Cmds.Keys | Where-Object { $_ -match ' global$' -and -not $script:Handled.Contains($_) })
    if (-not ($keys.Count -or $glob.Count)) { return }
    Add-Heading 'Policies, actions and global bindings' 1
    Add-GenericGroup $rx 'Name'
    $rows = New-Rows
    foreach ($k in $glob) {
        foreach ($e in (Get-E $k)) { $rows.Add(@($script:Disp[$k], (Get-P $e 0), (Get-Details $e 1))) }
    }
    if ($rows.Count) { Add-Heading 'Global bindings' 2; Add-WTable @('Binding', 'Policy', 'Details') $rows @(3.5, 3, 8) }
}

function Add-GslbSection {
    $keys = @($script:Cmds.Keys | Where-Object { $_ -match '^(add|set|bind|enable) gslb ' -and -not $script:Handled.Contains($_) })
    if (-not $keys.Count) { return }
    Add-Heading 'Global server load balancing (GSLB)' 1
    Add-GenericGroup '^(add|set|bind|enable) gslb ' 'Name'
}

function Add-Appendix {
    if (Test-Sel 'OtherConfig') {
        $rest = @($script:Cmds.Keys | Where-Object { -not $script:Handled.Contains($_) })
        if ($rest.Count) {
            Add-Heading 'Appendix A - Other configuration objects' 1
            Add-Note 'Every command type not covered by the sections above (and not deliberately left out) is listed here.'
            Add-GenericGroup '.' 'Name / first argument' 2
        }
    }
    if (Test-Sel 'Inventory') {
        Add-Heading 'Appendix B - Command inventory' 1
        $rows = New-Rows
        foreach ($k in ($script:Cmds.Keys | Sort-Object)) { $rows.Add(@($script:Disp[$k], $script:Cmds[$k].Count)) }
        Add-WTable @('Command', 'Occurrences') $rows @(8, 2)
    }
}

# =========================================================================== #
# 5. Front matter, package writing
# =========================================================================== #

function Build-Front {
    param([string]$ConfName)
    $script:Out = $script:Front
    Add-WPara $Title 'Title'
    $hn = $script:Hostname; if (-not $hn) { $hn = '(hostname not set in file)' }
    Add-WPara ("$hn  |  source: $ConfName  |  generated " + (Get-Date).ToString('yyyy-MM-dd HH:mm', $Inv)) 'Subtitle'

    $cnt = { param($k) if ($script:Cmds.Contains($k)) { $script:Cmds[$k].Count } else { 0 } }
    $snip = 0; $mip = 0; $vipIp = 0
    if ($script:Cmds.Contains('add ns ip')) {
        foreach ($e in $script:Cmds['add ns ip']) {
            $t = (Get-O $e 'type').ToUpperInvariant()
            if ($t -eq 'MIP') { $mip++ } elseif ($t -eq 'VIP') { $vipIp++ } elseif ($t -in @('', 'SNIP')) { $snip++ }
        }
    }
    $rows = New-Rows
    $rows.Add(@('Hostname', $script:Hostname, 'LB virtual servers', (& $cnt 'add lb vserver')))
    $rows.Add(@('Software version', $script:NsVersion, 'CS virtual servers', (& $cnt 'add cs vserver')))
    $rows.Add(@('NSIP', $script:Nsip, 'CS policies / actions', ('' + (& $cnt 'add cs policy') + ' / ' + (& $cnt 'add cs action'))))
    $rows.Add(@('SNIPs / MIPs / VIPs (add ns ip)', "$snip / $mip / $vipIp", 'Gateway (VPN) virtual servers', (& $cnt 'add vpn vserver')))
    $rows.Add(@('High availability', $(if ($script:Cmds.Contains('add ha node')) { 'Configured (HA pair)' } else { 'Not configured' }), 'Services / service groups', ('' + (& $cnt 'add service') + ' / ' + (& $cnt 'add servicegroup'))))
    $rows.Add(@('Static routes', (& $cnt 'add route'), 'Backend servers', (& $cnt 'add server')))
    $rows.Add(@('VLANs', (& $cnt 'add vlan'), 'Certificate keys', (& $cnt 'add ssl certkey')))
    $rows.Add(@('Configuration lines parsed', $script:LineCount, 'Custom monitors', (& $cnt 'add lb monitor')))
    Add-Heading 'Configuration summary' 3
    Add-WTable @('Item', 'Value', 'Item', 'Value') $rows @(4, 4, 4, 2)
    if (-not $script:ShowSecrets) { Add-Note 'Passwords, shared secrets and SNMP community strings are masked (use -IncludeSecrets to show them).' }
    if (@($script:Sel).Count -ge $K_SECTIONS.Count) { Add-Note 'Sections included: all.' }
    else { Add-Note ('Sections included: ' + ((@($script:Sel) | ForEach-Object { $K_SECTIONS[$_].Label }) -join '; ') + '.') }
    $script:Out = $script:Main
}

function Build-Contents {
    $sb = New-Object System.Text.StringBuilder
    if ($script:IsMd) {
        [void]$sb.Append("## Contents`n`n")
        foreach ($t in $script:Toc) {
            $ind = ''
            if ($t.Level -eq 2) { $ind = '  ' }
            [void]$sb.Append($ind + '- ' + $t.Text + "`n")
        }
        [void]$sb.Append("`n")
        return $sb.ToString()
    }
    [void]$sb.Append('<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr>' + (New-WRun 'Contents') + '</w:p>')
    foreach ($t in $script:Toc) {
        $ind = '<w:ind w:left="0"/>'; $bold = $true
        if ($t.Level -eq 2) { $ind = '<w:ind w:left="400"/>'; $bold = $false }
        $rpr = '<w:rPr>'
        if ($bold) { $rpr += '<w:b/>' }
        $rpr += '<w:color w:val="2F5597"/><w:u w:val="single"/></w:rPr>'
        [void]$sb.Append('<w:p><w:pPr><w:pStyle w:val="TocEntry"/>' + $ind + '</w:pPr><w:hyperlink w:anchor="' + $t.Bm + '" w:history="1"><w:r>' + $rpr +
            '<w:t xml:space="preserve">' + (Format-Xml $t.Text) + '</w:t></w:r></w:hyperlink></w:p>')
    }
    [void]$sb.Append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
    return $sb.ToString()
}

$STYLES_XML = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-GB" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="11"/><w:qFormat/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="2" w:color="1F3864"/></w:pBdr><w:spacing w:before="360" w:after="140"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5597"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:color w:val="404040"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="TableText"><w:name w:val="Table Text"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="15"/><w:szCs w:val="15"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Note"><w:name w:val="Note"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="120"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="7F7F7F"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="TocEntry"><w:name w:val="Toc Entry"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="30"/></w:pPr></w:style>
</w:styles>
'@

function Write-Md {
    param([string]$Path, [string]$BodyText)
    $enc = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $BodyText, $enc)
}

function Write-Docx {
    param([string]$Path, [string]$BodyXml, [string]$FooterText)
    $enc = New-Object System.Text.UTF8Encoding($false)
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"
    $now = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", $Inv)

    $contentTypes = $head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
    $rels = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
    $docRels = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'
    $settings = $head + '<w:settings xmlns:w="' + $NS_W + '"><w:defaultTabStop w:val="720"/><w:compat>' +
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
    $footer = $head + '<w:ftr xmlns:w="' + $NS_W + '"><w:p><w:pPr><w:jc w:val="right"/></w:pPr>' +
    '<w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t xml:space="preserve">' + (Format-Xml $FooterText) + '  |  Page </w:t></w:r>' +
    '<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>' +
    '<w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>' +
    '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>'
    $document = $head + '<w:document xmlns:w="' + $NS_W + '" xmlns:r="' + $NS_R + '"><w:body>' + $BodyXml +
    '<w:sectPr><w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
    '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>'
    $core = $head + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" ' +
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + (Format-Xml $Title) + '</dc:title><dc:creator>NsConf2Word</dc:creator>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified></cp:coreProperties>'
    $app = $head + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>NsConf2Word</Application></Properties>'

    $parts = [ordered]@{
        '[Content_Types].xml'        = $contentTypes
        '_rels/.rels'                = $rels
        'word/document.xml'          = $document
        'word/_rels/document.xml.rels' = $docRels
        'word/styles.xml'            = $STYLES_XML
        'word/settings.xml'          = $settings
        'word/footer1.xml'           = $footer
        'docProps/core.xml'          = $core
        'docProps/app.xml'           = $app
    }
    Add-Type -AssemblyName System.IO.Compression
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in @($parts.Keys)) {
                $entry = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
                $stream = $entry.Open()
                try { $bytes = $enc.GetBytes([string]$parts[$name]); $stream.Write($bytes, 0, $bytes.Length) }
                finally { $stream.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $fs.Dispose() }
}

# =========================================================================== #
# 6. Building a report (used by the command line and by the GUI)
# =========================================================================== #

function Import-NsConfFile {
    param([string]$Path)
    $script:Cmds = [ordered]@{}
    $script:Disp = @{}
    $script:LineCount = 0
    $script:NsVersion = ''
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    Read-NsConf $full
    if ($script:Cmds.Count -eq 0) { throw 'No NetScaler configuration commands found in the file.' }
    $script:ConfFull = $full
    $script:ConfName = [System.IO.Path]::GetFileName($full)
}

function Reset-Report {
    $script:Handled.Clear()
    $script:Front = New-Object System.Text.StringBuilder
    $script:Main = New-Object System.Text.StringBuilder
    $script:Out = $script:Main
    $script:Toc = New-Object System.Collections.Generic.List[object]
    $script:H1 = 0; $script:H2 = 0; $script:BmId = 0
}

function Invoke-ReportSections {
    $anySys = $false
    foreach ($n in $K_SYSNAMES) { if (Test-Sel $n) { $anySys = $true } }
    if ($anySys) { Add-SystemSection } else { foreach ($n in $K_SYSNAMES) { Skip-Section $n } }
    if (Test-Sel 'Servers') { Add-BackendServersSection } else { Skip-Section 'Servers' }
    if (Test-Sel 'Services') { Add-ServicesSection } else { Skip-Section 'Services' }
    if (Test-Sel 'Lb') { Add-LbSection } else { Skip-Section 'Lb' }
    if (Test-Sel 'Cs') { Add-CsSection } else { Skip-Section 'Cs' }
    if (Test-Sel 'Gw') { Add-GatewaySection } else { Skip-Section 'Gw' }
    if (Test-Sel 'Ssl') { Add-SslSection } else { Skip-Section 'Ssl' }
    if (Test-Sel 'Policies') { Add-PolicySection } else { Skip-Section 'Policies' }
    if (Test-Sel 'Gslb') { Add-GslbSection } else { Skip-Section 'Gslb' }
    Add-Appendix
}

function New-WordReport {
    # builds the document for the loaded configuration and the given sections; returns the path written
    # (if the target is locked, e.g. still open in Word, a time-stamped name is used instead)
    # the output format follows the extension of $OutFile: .md -> Markdown, anything else -> Word
    param([string[]]$SectionNames, [string]$OutFile, [string]$ReportTitle, [bool]$Secrets)
    $script:Title = $ReportTitle
    $script:ShowSecrets = $Secrets
    $script:Sel = @($SectionNames)
    $script:IsMd = ([System.IO.Path]::GetExtension($OutFile) -ieq '.md')
    Reset-Report
    Build-Model
    Set-ModelOrders
    Read-Identity
    Invoke-ReportSections
    Build-Front $script:ConfName
    $body = $script:Front.ToString() + (Build-Contents) + $script:Main.ToString()
    $hostLabel = $script:Hostname; if (-not $hostLabel) { $hostLabel = $script:ConfName }
    $footer = "$ReportTitle - $hostLabel"
    $dir = Split-Path -Path $OutFile -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir -PathType Container)) { $null = New-Item -ItemType Directory -Path $dir -Force }
    $target = $OutFile
    try {
        if ($script:IsMd) { Write-Md -Path $target -BodyText $body }
        else { Write-Docx -Path $target -BodyXml $body -FooterText $footer }
    }
    catch {
        if ($_.Exception.GetBaseException() -isnot [System.IO.IOException]) { throw }
        $ext = if ($script:IsMd) { '.md' } else { '.docx' }
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($OutFile)
        $target = Join-Path $dir ($stem + '_' + (Get-Date).ToString('HHmmss', $Inv) + $ext)
        Write-Warning "'$OutFile' is locked (open in Word?) - writing '$target' instead."
        if ($script:IsMd) { Write-Md -Path $target -BodyText $body }
        else { Write-Docx -Path $target -BodyXml $body -FooterText $footer }
    }
    return $target
}

# =========================================================================== #
# 7. GUI (Windows Forms): tick the sections, click "Create report"
# =========================================================================== #

function New-Ctl {
    param([string]$Type, [hashtable]$Props = @{})
    $ctl = New-Object ('System.Windows.Forms.' + $Type)
    foreach ($k in $Props.Keys) { $ctl.$k = $Props[$k] }
    return $ctl
}

function Show-GuiMessage {
    param([string]$Text, [string]$Icon = 'Information')
    [void][System.Windows.Forms.MessageBox]::Show($Text, 'NetScaler to Word', 'OK', $Icon)
}

function Set-GuiStatus {
    param([string]$Text)
    $script:Ui.Status.Text = $Text
    [System.Windows.Forms.Application]::DoEvents()
}

function Get-GuiSections {
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($n in @($K_SECTIONS.Keys)) { if ($script:Ui.Boxes[$n].Checked) { $names.Add($n) } }
    return , $names.ToArray()
}

function Set-GuiBoxes {
    param([string[]]$Checked)
    foreach ($n in @($K_SECTIONS.Keys)) { $script:Ui.Boxes[$n].Checked = ($Checked -contains $n) }
}

function Import-GuiConf {
    param([string]$Path)
    $ui = $script:Ui
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { Show-GuiMessage "File not found:`n$Path" 'Warning'; return }
    try {
        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Import-NsConfFile $Path
        $ui.LoadedPath = $script:ConfFull
        $ui.TxtConf.Text = $script:ConfFull
        if (-not $ui.TxtOut.Text) { $ui.TxtOut.Text = [System.IO.Path]::ChangeExtension($script:ConfFull, '.docx') }
        # show how much of the file belongs to each section
        foreach ($n in @($K_SECTIONS.Keys)) {
            $cnt = Get-SectionCount $n
            $cb = $ui.Boxes[$n]
            if ($cnt -lt 0) { $cb.Text = $K_SECTIONS[$n].Label; $cb.ForeColor = [System.Drawing.SystemColors]::ControlText }
            elseif ($cnt -eq 0) { $cb.Text = $K_SECTIONS[$n].Label + '   (nothing in this file)'; $cb.ForeColor = [System.Drawing.SystemColors]::GrayText }
            else { $cb.Text = $K_SECTIONS[$n].Label + "   ($cnt commands)"; $cb.ForeColor = [System.Drawing.SystemColors]::ControlText }
        }
        Set-GuiStatus ("Loaded {0}: {1} commands, {2} command types. Tick what to include, then create the report." -f $script:ConfName, $script:LineCount, $script:Cmds.Count)
    }
    catch { Show-GuiMessage ("Could not read the configuration:`n" + $_.Exception.Message) 'Error' }
    finally { $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

function Invoke-GuiCreate {
    $ui = $script:Ui
    try {
        $confPath = $ui.TxtConf.Text.Trim()
        if (-not $confPath -or -not (Test-Path -LiteralPath $confPath -PathType Leaf)) { Set-GuiStatus 'Choose an ns.conf file first.'; return }
        if ($ui.LoadedPath -ne (Resolve-Path -LiteralPath $confPath).ProviderPath) { Import-GuiConf $confPath }
        if (-not $script:Cmds -or $script:Cmds.Count -eq 0) { return }
        $sel = Get-GuiSections
        if ($sel.Count -eq 0) { Set-GuiStatus 'Tick at least one section.'; return }

        $out = $ui.TxtOut.Text.Trim()
        if (-not $out) { $out = [System.IO.Path]::ChangeExtension($script:ConfFull, '.docx') }
        elseif (Test-Path -LiteralPath $out -PathType Container) {
            $out = Join-Path $out ([System.IO.Path]::GetFileNameWithoutExtension($script:ConfName) + '.docx')
        }
        elseif ([System.IO.Path]::GetExtension($out) -notin @('.docx', '.md')) { $out = [System.IO.Path]::ChangeExtension($out, '.docx') }

        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Set-GuiStatus 'Creating the report...'
        $ttl = $ui.TxtTitle.Text.Trim(); if (-not $ttl) { $ttl = 'Citrix NetScaler - Configuration report' }
        $written = New-WordReport -SectionNames $sel -OutFile $out -ReportTitle $ttl -Secrets ([bool]$ui.ChkSecrets.Checked)
        Set-GuiStatus ("Created: {0}  ({1} section(s) ticked)" -f $written, $sel.Count)
        if ($ui.ChkOpen.Checked) { Start-Process -FilePath $written }
    }
    catch { Show-GuiMessage ("Could not create the report:`n" + $_.Exception.Message) 'Error' }
    finally { $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

function Show-Gui {
    param([string]$InitialConf, [string]$InitialOut, [string[]]$InitialSections, [string]$InitialTitle, [bool]$InitialSecrets)

    if (-not ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)) {
        throw 'The GUI (-Gui) needs Windows: it is built with Windows Forms.'
    }
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $ui = @{ Boxes = @{}; LoadedPath = '' }
    $script:Ui = $ui

    $ui.Form = New-Ctl 'Form' @{ Text = 'NetScaler ns.conf -> report (.docx / .md)'; StartPosition = 'CenterScreen'
        Size = (New-Object System.Drawing.Size(1060, 740)); MinimumSize = (New-Object System.Drawing.Size(760, 560))
        Font = (New-Object System.Drawing.Font('Segoe UI', 9)) }

    $main = New-Ctl 'TableLayoutPanel' @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 4 }
    [void]$main.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 100)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 46)))
    [void]$main.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 28)))
    $ui.Form.Controls.Add($main)

    # ---- header: file / output / title ----
    $hdr = New-Ctl 'TableLayoutPanel' @{ Dock = 'Fill'; ColumnCount = 4; RowCount = 3 }
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Absolute', 100)))
    [void]$hdr.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Absolute', 100)))
    for ($r = 0; $r -lt 3; $r++) { [void]$hdr.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 31))) }
    $ui.TxtConf = New-Ctl 'TextBox' @{ Anchor = 'Left,Right'; Text = $InitialConf }
    $ui.BtnBrowse = New-Ctl 'Button' @{ Text = 'Browse...'; Dock = 'Fill' }
    $ui.BtnLoad = New-Ctl 'Button' @{ Text = 'Load / reload'; Dock = 'Fill' }
    $ui.TxtOut = New-Ctl 'TextBox' @{ Anchor = 'Left,Right'; Text = $InitialOut }
    $ui.BtnOut = New-Ctl 'Button' @{ Text = 'Browse...'; Dock = 'Fill' }
    $ui.TxtTitle = New-Ctl 'TextBox' @{ Anchor = 'Left,Right'; Text = $InitialTitle }
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'ns.conf file:'; AutoSize = $true; Anchor = 'Left' }), 0, 0)
    $hdr.Controls.Add($ui.TxtConf, 1, 0); $hdr.Controls.Add($ui.BtnBrowse, 2, 0); $hdr.Controls.Add($ui.BtnLoad, 3, 0)
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'Output file:'; AutoSize = $true; Anchor = 'Left' }), 0, 1)
    $hdr.Controls.Add($ui.TxtOut, 1, 1); $hdr.Controls.Add($ui.BtnOut, 2, 1)
    $hdr.Controls.Add((New-Ctl 'Label' @{ Text = 'Title:'; AutoSize = $true; Anchor = 'Left' }), 0, 2)
    $hdr.Controls.Add($ui.TxtTitle, 1, 2)
    $main.Controls.Add($hdr, 0, 0)

    # ---- the check boxes, one group box per family of sections ----
    $flow = New-Ctl 'FlowLayoutPanel' @{ Dock = 'Fill'; FlowDirection = 'LeftToRight'; WrapContents = $true; AutoScroll = $true }
    $groups = [ordered]@{}
    foreach ($name in @($K_SECTIONS.Keys)) {
        $g = $K_SECTIONS[$name].Group
        if (-not $groups.Contains($g)) { $groups[$g] = New-Object System.Collections.Generic.List[string] }
        $groups[$g].Add($name)
    }
    foreach ($gName in @($groups.Keys)) {
        $items = $groups[$gName]
        $gb = New-Ctl 'GroupBox' @{ Text = $gName; Width = 500; Height = (34 + 26 * $items.Count); Margin = (New-Object System.Windows.Forms.Padding(8)) }
        $y = 22
        foreach ($name in $items) {
            $cb = New-Ctl 'CheckBox' @{ Text = $K_SECTIONS[$name].Label; AutoSize = $true; Checked = ($InitialSections -contains $name)
                Location = (New-Object System.Drawing.Point(14, $y)) }
            $gb.Controls.Add($cb)
            $ui.Boxes[$name] = $cb
            $y += 26
        }
        $flow.Controls.Add($gb)
    }
    $ob = New-Ctl 'GroupBox' @{ Text = 'Options'; Width = 500; Height = 86; Margin = (New-Object System.Windows.Forms.Padding(8)) }
    $ui.ChkOpen = New-Ctl 'CheckBox' @{ Text = 'Open the document after creation'; AutoSize = $true; Checked = $true; Location = (New-Object System.Drawing.Point(14, 22)) }
    $ui.ChkSecrets = New-Ctl 'CheckBox' @{ Text = 'Include secrets (passwords, SNMP communities ...) - not recommended'; AutoSize = $true; Checked = $InitialSecrets
        Location = (New-Object System.Drawing.Point(14, 48)) }
    $ob.Controls.Add($ui.ChkOpen); $ob.Controls.Add($ui.ChkSecrets)
    $flow.Controls.Add($ob)
    $main.Controls.Add($flow, 0, 1)

    # ---- buttons ----
    $bar = New-Ctl 'FlowLayoutPanel' @{ Dock = 'Fill'; FlowDirection = 'LeftToRight'; WrapContents = $false; Padding = (New-Object System.Windows.Forms.Padding(8, 6, 3, 3)) }
    $ui.BtnAll = New-Ctl 'Button' @{ Text = 'Select all'; AutoSize = $true }
    $ui.BtnNone = New-Ctl 'Button' @{ Text = 'Select none'; AutoSize = $true }
    $ui.BtnTraffic = New-Ctl 'Button' @{ Text = 'Traffic only (servers, services, LB, CS)'; AutoSize = $true }
    $ui.BtnCreate = New-Ctl 'Button' @{ Text = 'Create report'; AutoSize = $true }
    # bold variant of the form font: Font(Font, FontStyle) has a single matching overload (no ambiguity)
    $ui.BtnCreate.Font = New-Object System.Drawing.Font($ui.Form.Font, 'Bold')
    $bar.Controls.Add($ui.BtnAll); $bar.Controls.Add($ui.BtnNone); $bar.Controls.Add($ui.BtnTraffic); $bar.Controls.Add($ui.BtnCreate)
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
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.Title = 'Report file to create'
            $dlg.Filter = 'Word document (*.docx)|*.docx|Markdown report (*.md)|*.md'
            $dlg.DefaultExt = 'docx'
            if ($script:Ui.TxtOut.Text) { $dlg.FileName = $script:Ui.TxtOut.Text }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $script:Ui.TxtOut.Text = $dlg.FileName }
        })
    $ui.BtnAll.Add_Click({ Set-GuiBoxes @($K_SECTIONS.Keys) })
    $ui.BtnNone.Add_Click({ Set-GuiBoxes @() })
    $ui.BtnTraffic.Add_Click({ Set-GuiBoxes @('Servers', 'Services', 'Lb', 'Cs') })
    $ui.BtnCreate.Add_Click({ Invoke-GuiCreate })
    $ui.Form.Add_Shown({
            $u = $script:Ui
            if ($u.TxtConf.Text) { Import-GuiConf $u.TxtConf.Text.Trim() }
        })

    [void]$ui.Form.ShowDialog()
}

# =========================================================================== #
# 8. Main
# =========================================================================== #

if ($MyInvocation.InvocationName -eq '.') { return }      # dot-sourced: only load the functions

$sectionNames = Resolve-Sections $Sections

if ($Gui) {
    Show-Gui -InitialConf $ConfPath -InitialOut $OutputPath -InitialSections $sectionNames -InitialTitle $Title -InitialSecrets ([bool]$IncludeSecrets)
    return
}

if (-not (Test-Path -LiteralPath $ConfPath -PathType Leaf)) { throw "File not found: $ConfPath" }
Import-NsConfFile $ConfPath

if (-not $OutputPath) { $OutputPath = [System.IO.Path]::ChangeExtension($script:ConfFull, '.docx') }
elseif (-not [System.IO.Path]::IsPathRooted($OutputPath)) { $OutputPath = Join-Path (Get-Location).ProviderPath $OutputPath }

$written = New-WordReport -SectionNames $sectionNames -OutFile $OutputPath -ReportTitle $Title -Secrets ([bool]$IncludeSecrets)
Write-Host ("Wrote {0}: {1} commands parsed, {2} command types, {3} top-level sections" -f $written, $script:LineCount, $script:Cmds.Count, $script:H1)
