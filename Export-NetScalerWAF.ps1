# =====================================================================
#  Export-NetScalerWAF.ps1
# ---------------------------------------------------------------------
#  Analyse un fichier ns.conf Citrix ADC / NetScaler et extrait la partie
#  Web Application Firewall (WAF / AppFirewall) :
#    - Les profils      (add/set appfw profile + objets references)
#    - Les politiques   (add appfw policy : regle + profil)
#    - Les liaisons     (bind lb/cs vserver -policyName, bind appfw global)
#    - Les sous-liaisons (bind appfw profile -fieldFormat/-fieldType/...)
#
#  Interface graphique (WinForms) avec cases a cocher par profil :
#  on selectionne les profils a exporter, un apercu detaille chaque profil.
#
#  Genere pour les profils selectionnes :
#    - rapport .md / .html / .docx (Open XML) / .pdf (texte et tableaux)
#    - schema .vsdx (Open XML) et schema .pdf
#
#  Compatible Windows PowerShell 5.1 et PowerShell 7+
#  Aucune dependance externe obligatoire (Office non requis).
# =====================================================================
<#
.SYNOPSIS
    Extrait la configuration Web Application Firewall (WAF) d'un fichier
    ns.conf NetScaler : profils, politiques et liaisons. Interface
    graphique avec cases a cocher par profil, exports MD, HTML, DOCX,
    PDF et schema Visio VSDX + PDF.

.EXAMPLE
    .\Export-NetScalerWAF.ps1
        (lance l'interface graphique)

.EXAMPLE
    .\Export-NetScalerWAF.ps1 -ConfigFile C:\conf\ns.conf -OutputDir C:\out -Formats md,docx,pdf,html,vsdx,pdfschema -NoGui

.EXAMPLE
    .\Export-NetScalerWAF.ps1 -ConfigFile C:\conf\ns.conf -Profiles af_prod,af_test -NoGui
#>
param(
    [string]$ConfigFile,
    [string]$OutputDir,
    [string[]]$Formats = @('md', 'docx', 'pdf', 'vsdx', 'html', 'pdfschema'),
    [string[]]$Profiles,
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

function Split-NsParamsOrdered([string]$Text) {
    $h = [ordered]@{}
    $display = @{}
    $rx = [regex]'-(?<k>[A-Za-z][A-Za-z0-9]*)\s+(?:"(?<v1>(?:[^"\\]|\\.)*)"|(?<v2>\S+))'
    foreach ($m in $rx.Matches($Text)) {
        $k = $m.Groups['k'].Value.ToLower()
        if ($m.Groups['v1'].Success) { $v = $m.Groups['v1'].Value.Replace('\"', '"') } else { $v = $m.Groups['v2'].Value }
        if (-not $display.Contains($k)) { $display[$k] = $m.Groups['k'].Value }
        $h[$k] = $v
    }
    return @{ Params = $h; Display = $display }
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

function ConvertTo-PrioritySort([string]$Priority) {
    if ($Priority -match '^\d+$') { return [int]$Matches[0] }
    return 999999
}

function Limit-Text([string]$s, [int]$Max) {
    if ($null -eq $s) { return '' }
    if ($s.Length -le $Max) { return $s }
    return $s.Substring(0, $Max - 3) + '...'
}

# =====================================================================
#  PARSING ns.conf - PARTIE WAF (AppFirewall)
# =====================================================================
function ConvertTo-WafInventory {
    param([string]$ConfigPath)

    if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Fichier introuvable : $ConfigPath" }

    $inv = @{
        SourceFile  = (Resolve-Path -LiteralPath $ConfigPath).Path
        GeneratedOn = Get-Date
        Profiles    = [ordered]@{}
        Policies    = [ordered]@{}
        Bindings    = New-Object System.Collections.Generic.List[object]
        Objects     = [ordered]@{}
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

    function Ensure-WafProfile($inv, [string]$Name) {
        if (-not $inv.Profiles.Contains($Name)) {
            $inv.Profiles[$Name] = @{
                Name        = $Name
                Params      = [ordered]@{}
                Display     = [ordered]@{}
                RawLines    = New-Object System.Collections.Generic.List[string]
                SubBindings = New-Object System.Collections.Generic.List[object]
                Policies    = New-Object System.Collections.Generic.List[string]
                Bindings    = New-Object System.Collections.Generic.List[object]
            }
        }
        return $inv.Profiles[$Name]
    }

    function Merge-WafParams($Profile, $Parsed) {
        foreach ($key in $Parsed.Params.Keys) {
            if (-not $Profile.Display.Contains($key)) { $Profile.Display[$key] = $Parsed.Display[$key] }
            $Profile.Params[$key] = $Parsed.Params[$key]
        }
    }

    foreach ($line in $lines) {
        if ($line -match '^\s*#' -or $line -match '^\s*$') { continue }

        # ---------------- Profils WAF (passe 1) ----------------
        if ($line -match '^\s*add\s+appfw\s+profile\s+(?<name>\S+)(?<rest>.*)$') {
            $prof = Ensure-WafProfile $inv $Matches['name']
            $prof.RawLines.Add($line.Trim())
            $parsed = Split-NsParamsOrdered $Matches['rest']
            Merge-WafParams $prof $parsed
            continue
        }
        if ($line -match '^\s*set\s+appfw\s+profile\s+(?<name>\S+)(?<rest>.*)$') {
            $prof = Ensure-WafProfile $inv $Matches['name']
            $prof.RawLines.Add($line.Trim())
            $parsed = Split-NsParamsOrdered $Matches['rest']
            Merge-WafParams $prof $parsed
            continue
        }

        # ---------------- Politiques WAF (passe 1) ----------------
        if ($line -match '^\s*add\s+appfw\s+policy\s+(?<name>\S+)\s+(?:"(?<rule1>(?:[^"\\]|\\.)*)"|(?<rule2>\S+))\s+(?<prof>\S+)') {
            $_name = $Matches['name']; $_prof = $Matches['prof']
            $rule = ''
            if ($Matches.ContainsKey('rule1') -and $Matches['rule1']) { $rule = $Matches['rule1'].Replace('\"', '"') }
            elseif ($Matches.ContainsKey('rule2')) { $rule = $Matches['rule2'] }
            $inv.Policies[$_name] = @{ Name = $_name; Rule = $rule; Profile = $_prof; Raw = $line.Trim() }
            [void](Ensure-WafProfile $inv $_prof)
            $inv.Profiles[$_prof].RawLines.Add($line.Trim())
            continue
        }

        # ---------------- Objets WAF references (passe 1) ----------------
        if ($line -match '^\s*add\s+appfw\s+(?<type>signature|fieldFormat|fieldType|htmlErrorObject|xmlErrorObject|jsonErrorObject|commonsyntax)\s+(?<name>\S+)(?<rest>.*)$') {
            $_key = "$($Matches['type'])/$($Matches['name'])"
            $parsed = Split-NsParamsOrdered $Matches['rest']
            $inv.Objects[$_key] = @{
                Type = $Matches['type']; Name = $Matches['name']; Raw = $line.Trim(); Params = $parsed.Params
            }
            continue
        }

        # ---------------- jsonProfile / xmlProfile (passe 1) ----------------
        if ($line -match '^\s*add\s+appfw\s+(?<type>jsonProfile|xmlProfile)\s+(?<name>\S+)(?<rest>.*)$') {
            $_key = "$($Matches['type'])/$($Matches['name'])"
            $parsed = Split-NsParamsOrdered $Matches['rest']
            $inv.Objects[$_key] = @{
                Type = $Matches['type']; Name = $Matches['name']; Raw = $line.Trim(); Params = $parsed.Params
            }
            continue
        }
    }

    # ---------------- Liaisons (passe 2) ----------------
    foreach ($line in $lines) {
        if ($line -match '^\s*#' -or $line -match '^\s*$') { continue }

        if ($line -match '^\s*bind\s+lb\s+vserver\s+(?<vs>\S+)(?<rest>.*)$' -or
            $line -match '^\s*bind\s+cs\s+vserver\s+(?<vs>\S+)(?<rest>.*)$') {
            $_vs = $Matches['vs']; $_rest = $Matches['rest']
            $p = Split-NsParamsOrdered $_rest
            $pol = $p.Params['policyname']
            if ($pol -and $inv.Policies.Contains($pol)) {
                $kind = 'LB vServer'
                if ($line -match '^\s*bind\s+cs\s+vserver') { $kind = 'CS vServer' }
                $inv.Bindings.Add([pscustomobject]@{
                    Profile  = $inv.Policies[$pol].Profile
                    Policy   = $pol
                    VServer  = $_vs
                    Kind     = $kind
                    Priority = $p.Params['priority']
                    BindType = $p.Params['type']
                    Goto     = $p.Params['gotopriorityexpression']
                    Raw      = $line.Trim()
                })
            }
            continue
        }
        if ($line -match '^\s*bind\s+appfw\s+global\s+(?<rest>.*)$') {
            $p = Split-NsParamsOrdered $Matches['rest']
            $pol = $p.Params['policyname']
            if ($pol -and $inv.Policies.Contains($pol)) {
                $inv.Bindings.Add([pscustomobject]@{
                    Profile  = $inv.Policies[$pol].Profile
                    Policy   = $pol
                    VServer  = 'Global (appfw)'
                    Kind     = 'Global'
                    Priority = $p.Params['priority']
                    BindType = $p.Params['type']
                    Goto     = $p.Params['gotopriorityexpression']
                    Raw      = $line.Trim()
                })
            }
            continue
        }
        if ($line -match '^\s*bind\s+appfw\s+profile\s+(?<prof>\S+)(?<rest>.*)$') {
            $_profName = $Matches['prof']
            if ($inv.Profiles.Contains($_profName)) {
                $p = Split-NsParamsOrdered $Matches['rest']
                $inv.Profiles[$_profName].SubBindings.Add([pscustomobject]@{
                    Params = $p; Raw = $line.Trim()
                })
            }
            continue
        }
        if ($line -match '^\s*unbind\s+(?<kind>lb|cs)\s+vserver\s+(?<vs>\S+)\s+(?<rest>.*)$') {
            $p = Split-NsParamsOrdered $Matches['rest']
            $pol = $p.Params['policyname']
            if ($pol) {
                $kind = 'LB vServer'
                if ($Matches['kind'] -eq 'cs') { $kind = 'CS vServer' }
                $toRemove = @($inv.Bindings | Where-Object { $_.Policy -eq $pol -and $_.VServer -eq $Matches['vs'] -and $_.Kind -eq $kind })
                foreach ($b in $toRemove) { $inv.Bindings.Remove($b) | Out-Null }
            }
            continue
        }
    }

    # ---------------- Rattachement profils -> politiques / liaisons ----------------
    foreach ($pol in $inv.Policies.Values) {
        if ($inv.Profiles.Contains($pol.Profile) -and -not $inv.Profiles[$pol.Profile].Policies.Contains($pol.Name)) {
            $inv.Profiles[$pol.Profile].Policies.Add($pol.Name)
        }
    }
    foreach ($b in $inv.Bindings) {
        if ($inv.Profiles.Contains($b.Profile)) {
            $inv.Profiles[$b.Profile].Bindings.Add($b)
        }
    }
    foreach ($prof in $inv.Profiles.Values) {
        $sorted = @($prof.Bindings | Sort-Object { ConvertTo-PrioritySort $_.Priority })
        $prof.Bindings = New-Object System.Collections.Generic.List[object]
        foreach ($s in $sorted) { $prof.Bindings.Add($s) }
    }

    return $inv
}

# =====================================================================
#  SELECTION / APERCU
# =====================================================================
function Get-WafSelectedProfiles {
    param($Inventory, [string[]]$ProfileNames)

    $inv = $Inventory
    if (-not $ProfileNames -or $ProfileNames.Count -eq 0) {
        return @($inv.Profiles.Keys)
    }
    $selected = @()
    foreach ($name in $ProfileNames) {
        if ($inv.Profiles.Contains($name)) { $selected += $name }
        else { Write-Log "Profil WAF inconnu, ignore : $name" -Warn }
    }
    if ($selected.Count -eq 0) { return @($inv.Profiles.Keys) }
    return $selected
}

function Get-WafProfileDetailText {
    param($Inventory, [string]$ProfileName)
    $inv = $Inventory
    $prof = $inv.Profiles[$ProfileName]
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine("PROFIL WAF : $($prof.Name)")
    [void]$sb.AppendLine(('=' * 70))
    [void]$sb.AppendLine()
    [void]$sb.AppendLine('PARAMETRES :')
    if ($prof.Params.Count -eq 0) {
        [void]$sb.AppendLine('  (aucun parametre specifique - valeurs par defaut)')
    }
    else {
        foreach ($key in $prof.Params.Keys) {
            $d = $key
            if ($prof.Display.Contains($key)) { $d = $prof.Display[$key] }
            [void]$sb.AppendLine(("  -{0} = {1}" -f $d, $prof.Params[$key]))
        }
    }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("POLITIQUES ($($prof.Policies.Count)) :")
    if ($prof.Policies.Count -eq 0) {
        [void]$sb.AppendLine('  (aucune politique WAF rattachee)')
    }
    else {
        foreach ($polName in $prof.Policies) {
            $pol = $inv.Policies[$polName]
            [void]$sb.AppendLine("  $($pol.Name) : $($pol.Rule)")
        }
    }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("LIAISONS ($($prof.Bindings.Count)) :")
    if ($prof.Bindings.Count -eq 0) {
        [void]$sb.AppendLine('  (aucune liaison - politique non deployee)')
    }
    else {
        foreach ($b in $prof.Bindings) {
            $prio = $b.Priority; if (-not $prio) { $prio = '-' }
            $bt = $b.BindType;  if (-not $bt)   { $bt = 'REQUEST' }
            [void]$sb.AppendLine(("  {0} [{1}] - priorite {2} - {3}" -f $b.VServer, $b.Kind, $prio, $bt))
        }
    }
    if ($prof.SubBindings.Count -gt 0) {
        [void]$sb.AppendLine()
        [void]$sb.AppendLine("SOUS-LIAISONS DU PROFIL ($($prof.SubBindings.Count)) :")
        foreach ($sb2 in $prof.SubBindings) {
            [void]$sb.AppendLine("  $($sb2.Raw)")
        }
    }
    [void]$sb.AppendLine()
    [void]$sb.AppendLine('LIGNES DE CONFIGURATION :')
    foreach ($rl in $prof.RawLines) {
        [void]$sb.AppendLine("  $rl")
    }
    return $sb.ToString()
}

# =====================================================================
#  CONSTRUCTION DU RAPPORT (modele unique -> MD / HTML / DOCX / PDF)
# =====================================================================
function New-WafReportModel {
    param($Inventory, [string[]]$ProfileNames)

    $b = New-Object System.Collections.Generic.List[object]
    $inv = $Inventory
    $selected = Get-WafSelectedProfiles -Inventory $inv -ProfileNames $ProfileNames
    $gen = $inv.GeneratedOn.ToString('dd/MM/yyyy HH:mm')

    $nbPol = 0; $nbBind = 0
    foreach ($name in $selected) {
        $nbPol  += $inv.Profiles[$name].Policies.Count
        $nbBind += $inv.Profiles[$name].Bindings.Count
    }

    $b.Add([pscustomobject]@{ Type = 'H1'; Text = 'Rapport Web Application Firewall (WAF) Citrix NetScaler' })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = "Fichier source : $($inv.SourceFile)" })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = "Genere le : $gen" })
    $b.Add([pscustomobject]@{ Type = 'P'; Text = ("Selection : {0} profil(s) | {1} politique(s) | {2} liaison(s)" -f $selected.Count, $nbPol, $nbBind) })

    # ---------------- 1. Synthese des profils ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '1. Synthese des profils WAF' })
    $rows = @()
    foreach ($name in $selected) {
        $prof = $inv.Profiles[$name]
        $sig = '-'
        if ($prof.Params.Contains('signatures')) { $sig = $prof.Params['signatures'] }
        $rows += ,@($prof.Name, $prof.Policies.Count, $prof.Bindings.Count, $prof.SubBindings.Count, $sig)
    }
    $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Profil', 'Politiques', 'Liaisons', 'Sous-liaisons', 'Signatures'); Rows = $rows })

    # ---------------- 2. Politiques WAF ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '2. Politiques WAF' })
    $polRows = @()
    foreach ($name in $selected) {
        foreach ($polName in $inv.Profiles[$name].Policies) {
            $pol = $inv.Policies[$polName]
            $polRows += ,@($pol.Name, $pol.Profile, $(if ($pol.Rule) { $pol.Rule } else { '-' }))
        }
    }
    if ($polRows.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucune politique WAF rattachee aux profils selectionnes.' })
    }
    else {
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Politique', 'Profil', 'Regle'); Rows = $polRows })
    }

    # ---------------- 3. Liaisons des politiques ----------------
    $b.Add([pscustomobject]@{ Type = 'H2'; Text = '3. Liaisons des politiques WAF' })
    $bindRows = @()
    foreach ($name in $selected) {
        foreach ($bind in $inv.Profiles[$name].Bindings) {
            $prio = $bind.Priority; if (-not $prio) { $prio = '-' }
            $bt = $bind.BindType;  if (-not $bt)   { $bt = 'REQUEST' }
            $goto = $bind.Goto;    if (-not $goto) { $goto = '-' }
            $bindRows += ,@($bind.Profile, $bind.Policy, $bind.VServer, $bind.Kind, $prio, $bt, $goto)
        }
    }
    if ($bindRows.Count -eq 0) {
        $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucune liaison : les politiques WAF ne sont rattachees a aucun vServer.' })
    }
    else {
        $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Profil', 'Politique', 'vServer / Global', 'Type de point', 'Priorite', 'Bindpoint', 'Goto'); Rows = $bindRows })
    }

    # ---------------- 4. Detail par profil ----------------
    $section = 4
    foreach ($name in $selected) {
        $prof = $inv.Profiles[$name]
        $b.Add([pscustomobject]@{ Type = 'H2'; Text = "$section. Profil WAF : $($prof.Name)" })
        $sub = 1

        $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Parametres du profil" }); $sub++
        if ($prof.Params.Count -eq 0) {
            $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucun parametre specifique : le profil utilise les valeurs par defaut.' })
        }
        else {
            $prmRows = @()
            foreach ($key in $prof.Params.Keys) {
                $d = $key
                if ($prof.Display.Contains($key)) { $d = $prof.Display[$key] }
                $prmRows += ,@("-$d", $prof.Params[$key])
            }
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Parametre', 'Valeur'); Rows = $prmRows })
        }

        $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Politiques associees" }); $sub++
        if ($prof.Policies.Count -eq 0) {
            $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucune politique WAF rattachee a ce profil.' })
        }
        else {
            $pRows = @()
            foreach ($polName in $prof.Policies) {
                $pol = $inv.Policies[$polName]
                $pRows += ,@($pol.Name, $(if ($pol.Rule) { $pol.Rule } else { '-' }))
            }
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Politique', 'Regle'); Rows = $pRows })
        }

        $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Liaisons des politiques" }); $sub++
        if ($prof.Bindings.Count -eq 0) {
            $b.Add([pscustomobject]@{ Type = 'P'; Text = 'Aucune liaison : la politique n est pas deployee sur un vServer.' })
        }
        else {
            $bRows = @()
            foreach ($bind in $prof.Bindings) {
                $prio = $bind.Priority; if (-not $prio) { $prio = '-' }
                $bt = $bind.BindType;  if (-not $bt)   { $bt = 'REQUEST' }
                $goto = $bind.Goto;    if (-not $goto) { $goto = '-' }
                $bRows += ,@($bind.VServer, $bind.Kind, $prio, $bt, $goto)
            }
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('vServer / Global', 'Type de point', 'Priorite', 'Bindpoint', 'Goto'); Rows = $bRows })
        }

        if ($prof.SubBindings.Count -gt 0) {
            $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Sous-liaisons du profil (bind appfw profile)" }); $sub++
            $sbRows = @()
            foreach ($subBind in $prof.SubBindings) {
                $keys = @()
                foreach ($k in $subBind.Params.Params.Keys) {
                    $d = $k
                    if ($subBind.Params.Display.Contains($k)) { $d = $subBind.Params.Display[$k] }
                    $keys += "-$d $($subBind.Params.Params[$k])"
                }
                $sbRows += ,@(($keys -join ' '), $subBind.Raw)
            }
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Parametres', 'Ligne de configuration'); Rows = $sbRows })
        }

        $refRows = @()
        foreach ($key in $prof.Params.Keys) {
            $val = [string]$prof.Params[$key]
            $objKey = $inv.Objects.Keys | Where-Object { $_ -like "*/$val" } | Select-Object -First 1
            if ($objKey) {
                $o = $inv.Objects[$objKey]
                $refRows += ,@("-$key", $o.Type, $o.Name)
            }
        }
        if ($refRows.Count -gt 0) {
            $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Objets references" }); $sub++
            $b.Add([pscustomobject]@{ Type = 'Table'; Headers = @('Parametre', 'Type d objet', 'Nom'); Rows = $refRows })
        }

        $b.Add([pscustomobject]@{ Type = 'H3'; Text = "$section.$sub Lignes de configuration brutes" })
        foreach ($rl in $prof.RawLines) {
            $b.Add([pscustomobject]@{ Type = 'P'; Text = $rl })
        }
        $section++
    }

    return $b
}

# =====================================================================
#  EXPORT MARKDOWN
# =====================================================================
function Export-WafMdReport {
    param($Blocks, [string]$Path)
    $sb = New-Object System.Text.StringBuilder
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1'    { [void]$sb.AppendLine("# $($blk.Text)"); [void]$sb.AppendLine() }
            'H2'    { [void]$sb.AppendLine("## $($blk.Text)"); [void]$sb.AppendLine() }
            'H3'    { [void]$sb.AppendLine("### $($blk.Text)"); [void]$sb.AppendLine() }
            'P'     { [void]$sb.AppendLine('`' + (ConvertTo-MdText $blk.Text) + '`'); [void]$sb.AppendLine() }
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
#  EXPORT HTML (utilise aussi pour le PDF via navigateur headless)
# =====================================================================
function Export-WafHtmlReport {
    param($Blocks, [string]$Path, [string]$SvgHtml = '', [string]$Title = 'Rapport WAF NetScaler')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine("<html lang=`"fr`"><head><meta charset=`"utf-8`"><title>$(ConvertTo-XmlText $Title)</title>")
    [void]$sb.AppendLine(@'
<style>
body { font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; }
h1 { color: #1a3c6e; font-size: 22px; border-bottom: 2px solid #1a3c6e; padding-bottom: 6px; }
h2 { color: #1a3c6e; font-size: 17px; margin-top: 26px; }
h3 { color: #2e5f9e; font-size: 14px; }
p  { font-size: 11px; color: #444; margin: 3px 0; font-family: Consolas, monospace; }
table { border-collapse: collapse; width: 100%; margin: 8px 0 18px 0; }
th { background: #1a3c6e; color: #fff; font-size: 10px; text-align: left; padding: 5px 7px; }
td { border: 1px solid #c9d4e4; font-size: 10px; padding: 4px 7px; }
tr:nth-child(even) td { background: #eef2f8; }
.schema { margin: 10px 0 20px 0; }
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
    if ($SvgHtml) {
        [void]$sb.AppendLine('<h2>Schema des profils WAF</h2>')
        [void]$sb.AppendLine("<div class=`"schema`">$SvgHtml</div>")
    }
    [void]$sb.AppendLine('</body></html>')
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

# =====================================================================
#  EXPORT DOCX (Word Open XML, sans dependance Office)
# =====================================================================
function ConvertTo-DocxParagraph {
    param([string]$Text, [int]$HalfPoints = 20, [switch]$Bold, [string]$Color = '', [switch]$Monospace)
    $rpr = ''
    if ($Bold) { $rpr += '<w:b/>' }
    if ($Color) { $rpr += "<w:color w:val=`"$Color`"/>" }
    if ($Monospace) { $rpr += '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>' }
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

function Export-WafDocxReport {
    param($Blocks, [string]$Path)
    $body = New-Object System.Text.StringBuilder
    foreach ($blk in $Blocks) {
        switch ($blk.Type) {
            'H1' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 34 -Bold -Color '1A3C6E')) }
            'H2' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 28 -Bold -Color '1A3C6E')) }
            'H3' { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 24 -Bold -Color '2E5F9E')) }
            'P'  { [void]$body.Append((ConvertTo-DocxParagraph $blk.Text -HalfPoints 18 -Monospace)) }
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
        '<dc:title>Rapport WAF NetScaler</dc:title><dc:creator>Export-NetScalerWAF</dc:creator>' +
        "<dcterms:created xsi:type=`"dcterms:W3CDTF`">$now</dcterms:created></cp:coreProperties>"

    $app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
        '<Application>Export-NetScalerWAF.ps1</Application></Properties>'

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
#  PDF INTEGRE (generateur de secours, sans Word ni navigateur)
# =====================================================================
function ConvertTo-WafPdfLines {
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
        $lSize = [double]$l.Size
        $leading = [math]::Ceiling($lSize * 1.5)
        if (($y - $leading) -lt $margin -and $cur.Count -gt 0) {
            $pages.Add($cur); $cur = New-Object System.Collections.Generic.List[object]; $y = $pageH - $margin
        }
        $cur.Add([pscustomobject]@{ X = $margin; Y = $y; Text = $l.Text; Bold = $l.Bold; Size = $lSize })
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

function Export-WafPdfReport {
    param($Blocks, [string]$Path, [string]$TempDir, [string]$SvgHtml = '')
    $htmlPath = Join-Path $TempDir ([System.IO.Path]::GetFileNameWithoutExtension($Path) + '.tmp.html')
    Export-WafHtmlReport -Blocks $Blocks -Path $htmlPath -SvgHtml $SvgHtml
    if (Convert-HtmlToPdf-HeadlessBrowser -HtmlPath $htmlPath -PdfPath $Path) {
        Write-Log "PDF genere via navigateur headless : $Path"
        Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
        return
    }
    $lines = ConvertTo-WafPdfLines -Blocks $Blocks
    New-SimplePdf -Lines $lines -Path $Path
    Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
    Write-Log "PDF genere (texte integre, sans Edge/Chrome) : $Path"
}

# =====================================================================
#  SCHEMA : DISPOSITION COMMUNE (VSDX / SVG / PDF de secours)
# =====================================================================
function New-WafSchemaLayout {
    param($Inventory, [string[]]$ProfileNames)

    $inv = $Inventory
    $selected = Get-WafSelectedProfiles -Inventory $inv -ProfileNames $ProfileNames

    $shapes = New-Object System.Collections.Generic.List[object]
    $script:wafShapeId = 0

    function Add-Rect([double]$X, [double]$YTop, [double]$W, [double]$H, [string]$Fill, [string[]]$TextLines, [double]$FontPt, [switch]$Bold) {
        $script:wafShapeId++
        $shapes.Add([pscustomobject]@{
            Kind = 'Rect'; ID = $script:wafShapeId; X = $X; YTop = $YTop; W = $W; H = $H
            Fill = $Fill; TextLines = $TextLines; Font = $FontPt; Bold = [bool]$Bold
        })
    }
    function Add-Line([double]$X1, [double]$Y1Top, [double]$X2, [double]$Y2Top) {
        $script:wafShapeId++
        $shapes.Add([pscustomobject]@{
            Kind = 'Line'; ID = $script:wafShapeId; X1 = $X1; Y1Top = $Y1Top; X2 = $X2; Y2Top = $Y2Top
        })
    }

    $boxW = 4.4; $mainH = 0.62; $subH = 0.38; $subGap = 0.10; $vGap = 0.45; $hGap = 0.55
    $colW = $boxW + $hGap; $cols = 3
    $titleH = 0.55
    $script:wafY = 0.4

    Add-Rect -X 0.5 -YTop $script:wafY -W ($colW * $cols - $hGap) -H $titleH -Fill '#1a3c6e' `
        -TextLines @('Web Application Firewall (WAF) - Profils / Politiques / Liaisons', "$($selected.Count) profil(s) selectionne(s) - genere le $((Get-Date).ToString('dd/MM/yyyy HH:mm'))") -FontPt 13 -Bold
    $script:wafY += $titleH + $vGap * 1.4

    $col = 0
    $rowBottom = $script:wafY
    $rowStartY = $script:wafY

    foreach ($name in $selected) {
        $prof = $inv.Profiles[$name]
        if ($col -ge $cols) {
            $col = 0
            $script:wafY = $rowBottom + $vGap
            $rowStartY = $script:wafY
            $rowBottom = $script:wafY
        }
        $x = 0.5 + $col * $colW
        $cy = $script:wafY
        $mainText = @($prof.Name, "$($prof.Policies.Count) politique(s) / $($prof.Bindings.Count) liaison(s)")
        Add-Rect -X $x -YTop $cy -W $boxW -H $mainH -Fill '#dbe5f1' -TextLines $mainText -FontPt 9 -Bold
        $mainBottom = $cy + $mainH

        $subs = New-Object System.Collections.Generic.List[string]
        $boundPolicies = @{}
        foreach ($b in $prof.Bindings) {
            $boundPolicies[$b.Policy] = $true
            $prio = $b.Priority; if (-not $prio) { $prio = '-' }
            $subs.Add((Limit-Text "$($b.Policy) -> $($b.VServer) (prio $prio)" 58))
        }
        foreach ($polName in $prof.Policies) {
            if (-not $boundPolicies.ContainsKey($polName)) {
                $subs.Add((Limit-Text "$polName (non liee)" 58))
            }
        }
        if ($subs.Count -eq 0) { $subs.Add('(aucune politique / liaison)') }

        $sy = $mainBottom + $subGap
        foreach ($sub in $subs) {
            Add-Rect -X ($x + 0.35) -YTop $sy -W ($boxW - 0.7) -H $subH -Fill '#f2f2f2' -TextLines @($sub) -FontPt 7.5
            Add-Line -X1 ($x + $boxW / 2) -Y1Top $mainBottom -X2 ($x + $boxW / 2) -Y2Top $sy
            $sy += $subH + $subGap
        }
        $bottom = $sy
        if ($bottom -gt $rowBottom) { $rowBottom = $bottom }
        $script:wafY = $rowStartY
        $col++
    }
    $script:wafY = $rowBottom + 0.5

    $pageH = [math]::Max(11, [math]::Ceiling($script:wafY + 0.5))
    $pageW = [math]::Max(11, [math]::Ceiling((0.5 + $cols * $colW - $hGap + 0.5) + 1))

    return @{ Shapes = $shapes; PageW = $pageW; PageH = $pageH }
}

function ConvertTo-WafSvg {
    param($Layout)

    $scale = 96
    $w = [math]::Ceiling($Layout.PageW * $scale)
    $h = [math]::Ceiling($Layout.PageH * $scale)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("<svg xmlns=`"http://www.w3.org/2000/svg`" width=`"$w`" height=`"$h`" viewBox=`"0 0 $w $h`" style=`"background:#ffffff`">")

    foreach ($s in $Layout.Shapes) {
        $sx = [double]$s.X; $syT = [double]$s.YTop; $sw = [double]$s.W; $sh = [double]$s.H
        $sFont = [double]$s.Font
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        if ($s.Kind -eq 'Rect') {
            $x = $sx * $scale; $y = $syT * $scale; $bw = $sw * $scale; $bh = $sh * $scale
            [void]$sb.AppendLine("<rect x=`"$($x.ToString($inv))`" y=`"$($y.ToString($inv))`" width=`"$($bw.ToString($inv))`" height=`"$($bh.ToString($inv))`" fill=`"$($s.Fill)`" stroke=`"#595959`" stroke-width=`"1`" rx=`"3`"/>")
            $lh = $sFont * 1.35
            $total = $s.TextLines.Count * $lh
            $ty = ($syT + $sh / 2) * $scale - $total / 2 + $lh * 0.8
            $weight = 'normal'
            if ($s.Bold) { $weight = 'bold' }
            [void]$sb.AppendLine("<text text-anchor=`"middle`" font-family=`"Segoe UI,Arial,sans-serif`" font-size=`"$($sFont * 96 / 72)`" font-weight=`"$weight`" fill=`"#1f2a3a`">")
            foreach ($tl in $s.TextLines) {
                [void]$sb.AppendLine("<tspan x=`"$((($x + $bw / 2)).ToString($inv))`" y=`"$($ty.ToString($inv))`">$(ConvertTo-XmlText $tl)</tspan>")
                $ty += $lh
            }
            [void]$sb.AppendLine('</text>')
        }
        else {
            $x1 = [double]$s.X1; $y1 = [double]$s.Y1Top; $x2 = [double]$s.X2; $y2 = [double]$s.Y2Top
            [void]$sb.AppendLine("<line x1=`"$(( $x1 * $scale ).ToString($inv))`" y1=`"$(( $y1 * $scale ).ToString($inv))`" x2=`"$(( $x2 * $scale ).ToString($inv))`" y2=`"$(( $y2 * $scale ).ToString($inv))`" stroke=`"#7f7f7f`" stroke-width=`"1`"/>")
        }
    }
    [void]$sb.AppendLine('</svg>')
    return $sb.ToString()
}

# =====================================================================
#  EXPORT VSDX (Visio Open XML, sans dependance Office)
# =====================================================================
function Export-WafVisioDiagram {
    param($Layout, [string]$Path)

    $ns = 'http://schemas.microsoft.com/office/visio/2012/main'

    function Vsx([double]$v) { return $v.ToString('R', [System.Globalization.CultureInfo]::InvariantCulture) }

    $pageHf = [double]$Layout.PageH
    $sb = New-Object System.Text.StringBuilder
    foreach ($s in $Layout.Shapes) {
        $sX = [double]$s.X; $sYTop = [double]$s.YTop; $sW = [double]$s.W; $sH = [double]$s.H; $sFont = [double]$s.Font
        if ($s.Kind -eq 'Rect') {
            $pinY = Vsx ($pageHf - $sYTop - $sH / 2)
            $charStyle = if ($s.Bold) { '1' } else { '0' }
            $charSec = "<Section N='Character'><Row IX='0'><Cell N='Style' V='$charStyle'/><Cell N='Size' V='$(Vsx ($sFont / 72))'/></Row></Section>"
            $txt = ConvertTo-XmlText ($s.TextLines -join "`n")
            [void]$sb.Append(@"
<Shape ID='$($s.ID)' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>
<Cell N='PinX' V='$(Vsx ($sX + $sW / 2))'/><Cell N='PinY' V='$pinY'/>
<Cell N='Width' V='$(Vsx $sW)'/><Cell N='Height' V='$(Vsx $sH)'/>
<Cell N='LocPinX' V='$(Vsx ($sW / 2))' F='Width*0.5'/><Cell N='LocPinY' V='$(Vsx ($sH / 2))' F='Height*0.5'/>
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
            $sX1 = [double]$s.X1; $sY1Top = [double]$s.Y1Top; $sX2 = [double]$s.X2; $sY2Top = [double]$s.Y2Top
            $by = Vsx ($pageHf - $sY1Top); $ey = Vsx ($pageHf - $sY2Top)
            [void]$sb.Append(@"
<Shape ID='$($s.ID)' Type='Shape' LineStyle='0' FillStyle='0' TextStyle='0'>
<Cell N='BeginX' V='$(Vsx $sX1)'/><Cell N='BeginY' V='$by'/>
<Cell N='EndX' V='$(Vsx $sX2)'/><Cell N='EndY' V='$ey'/>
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

    $pageW = $Layout.PageW; $pageH = $Layout.PageH
    $pagesXml = "<?xml version='1.0' encoding='utf-8' standalone='yes'?>" +
        "<Pages xmlns='$ns' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>" +
        "<Page ID='0' Name='WAF' NameU='WAF' ViewScale='0.6' ViewCenterX='$(Vsx ($pageW / 2))' ViewCenterY='$(Vsx ($pageH / 2))'>" +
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
        "<dc:title>Schema WAF NetScaler</dc:title><dc:creator>Export-NetScalerWAF</dc:creator>" +
        "<dcterms:created xsi:type='dcterms:W3CDTF'>$now</dcterms:created></cp:coreProperties>"

    $app = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>" +
        "<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'>" +
        "<Application>Export-NetScalerWAF.ps1</Application></Properties>"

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
#  EXPORT SCHEMA PDF
# =====================================================================
function Export-WafSchemaPdf {
    param($Layout, $Inventory, [string[]]$ProfileNames, [string]$Path, [string]$TempDir)

    $svg = ConvertTo-WafSvg -Layout $Layout
    $htmlPath = Join-Path $TempDir ([System.IO.Path]::GetFileNameWithoutExtension($Path) + '.tmp.html')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8"><title>Schema WAF NetScaler</title>')
    [void]$sb.AppendLine('<style>body { font-family: Segoe UI, Arial, sans-serif; margin: 16px; } h1 { color:#1a3c6e; font-size:18px; }</style></head><body>')
    [void]$sb.AppendLine('<h1>Citrix NetScaler - Schema Web Application Firewall</h1>')
    [void]$sb.AppendLine($svg)
    [void]$sb.AppendLine('</body></html>')
    [System.IO.File]::WriteAllText($htmlPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))

    if (Convert-HtmlToPdf-HeadlessBrowser -HtmlPath $htmlPath -PdfPath $Path) {
        Write-Log "Schema PDF genere via navigateur headless : $Path"
        Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
        return
    }

    $inv = $Inventory
    $selected = Get-WafSelectedProfiles -Inventory $inv -ProfileNames $ProfileNames
    $lines = New-Object System.Collections.Generic.List[object]
    $lines.Add([pscustomobject]@{ Text = 'Citrix NetScaler - Schema Web Application Firewall'; Bold = $true; Size = 14 })
    $lines.Add([pscustomobject]@{ Text = ''; Bold = $false; Size = 8 })
    foreach ($name in $selected) {
        $prof = $inv.Profiles[$name]
        $lines.Add([pscustomobject]@{ Text = "PROFIL : $($prof.Name)  [$($prof.Policies.Count) politique(s) / $($prof.Bindings.Count) liaison(s)]"; Bold = $true; Size = 11 })
        if ($prof.Bindings.Count -eq 0 -and $prof.Policies.Count -eq 0) {
            $lines.Add([pscustomobject]@{ Text = '   + (aucune politique / liaison)'; Bold = $false; Size = 9 })
        }
        else {
            $bound = @{}
            foreach ($b in $prof.Bindings) {
                $bound[$b.Policy] = $true
                $prio = $b.Priority; if (-not $prio) { $prio = '-' }
                $lines.Add([pscustomobject]@{ Text = "   + $($b.Policy) -> $($b.VServer) (prio $prio)"; Bold = $false; Size = 9 })
            }
            foreach ($polName in $prof.Policies) {
                if (-not $bound.ContainsKey($polName)) {
                    $lines.Add([pscustomobject]@{ Text = "   + $polName (non liee)"; Bold = $false; Size = 9 })
                }
            }
        }
        $lines.Add([pscustomobject]@{ Text = ''; Bold = $false; Size = 6 })
    }
    New-SimplePdf -Lines $lines -Path $Path
    Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue
    Write-Log "Schema PDF genere (texte integre, sans Edge/Chrome) : $Path"
}

# =====================================================================
#  ORCHESTRATION
# =====================================================================
function Invoke-WafExport {
    param(
        [string]$ConfigFile,
        [string]$OutputDir,
        [string[]]$Formats,
        [string[]]$ProfileNames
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
    $inv = ConvertTo-WafInventory -ConfigPath $ConfigFile
    Write-Log ("Trouve : {0} profil(s) WAF, {1} politique(s), {2} liaison(s)" -f $inv.Profiles.Count, $inv.Policies.Count, $inv.Bindings.Count)

    $selected = Get-WafSelectedProfiles -Inventory $inv -ProfileNames $ProfileNames
    Write-Log ("Profils selectionnes : {0}" -f ($selected -join ', '))

    $base = [System.IO.Path]::GetFileNameWithoutExtension($ConfigFile)
    $blocks = $null
    $layout = $null
    $svg = ''

    if ($Formats -contains 'md') {
        if (-not $blocks) { $blocks = New-WafReportModel -Inventory $inv -ProfileNames $selected }
        Export-WafMdReport -Blocks $blocks -Path (Join-Path $OutputDir "$base`_waf_rapport.md")
    }
    if (($Formats -contains 'html') -or ($Formats -contains 'pdf') -or ($Formats -contains 'vsdx') -or ($Formats -contains 'pdfschema')) {
        $layout = New-WafSchemaLayout -Inventory $inv -ProfileNames $selected
        $svg = ConvertTo-WafSvg -Layout $layout
    }
    if ($Formats -contains 'html') {
        if (-not $blocks) { $blocks = New-WafReportModel -Inventory $inv -ProfileNames $selected }
        Export-WafHtmlReport -Blocks $blocks -Path (Join-Path $OutputDir "$base`_waf_rapport.html") -SvgHtml $svg
        Write-Log "Page HTML generee : $(Join-Path $OutputDir "$base`_waf_rapport.html")"
    }
    if ($Formats -contains 'docx') {
        if (-not $blocks) { $blocks = New-WafReportModel -Inventory $inv -ProfileNames $selected }
        Export-WafDocxReport -Blocks $blocks -Path (Join-Path $OutputDir "$base`_waf_rapport.docx")
    }
    if ($Formats -contains 'pdf') {
        if (-not $blocks) { $blocks = New-WafReportModel -Inventory $inv -ProfileNames $selected }
        Export-WafPdfReport -Blocks $blocks -Path (Join-Path $OutputDir "$base`_waf_rapport.pdf") -TempDir $OutputDir -SvgHtml $svg
    }
    if ($Formats -contains 'vsdx') {
        Export-WafVisioDiagram -Layout $layout -Path (Join-Path $OutputDir "$base`_waf_schema.vsdx")
    }
    if ($Formats -contains 'pdfschema') {
        Export-WafSchemaPdf -Layout $layout -Inventory $inv -ProfileNames $selected -Path (Join-Path $OutputDir "$base`_waf_schema.pdf") -TempDir $OutputDir
    }

    Write-Log "Export termine dans : $OutputDir"
    return $OutputDir
}

# =====================================================================
#  INTERFACE GRAPHIQUE
# =====================================================================
function Show-WafGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $script:WafInventory = $null

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'NetScaler - Web Application Firewall (WAF)'
    $form.ClientSize = New-Object System.Drawing.Size(780, 742)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedSingle'
    $form.MaximizeBox = $false

    $font = New-Object System.Drawing.Font('Segoe UI', 9)

    $lbl1 = New-Object System.Windows.Forms.Label
    $lbl1.Text = 'Fichier ns.conf :'; $lbl1.Location = New-Object System.Drawing.Point(20, 18)
    $lbl1.AutoSize = $true; $lbl1.Font = $font
    $form.Controls.Add($lbl1)

    $txtConf = New-Object System.Windows.Forms.TextBox
    $txtConf.Location = New-Object System.Drawing.Point(20, 40); $txtConf.Size = New-Object System.Drawing.Size(610, 23)
    $txtConf.Font = $font
    $form.Controls.Add($txtConf)

    $btnConf = New-Object System.Windows.Forms.Button
    $btnConf.Text = 'Parcourir...'; $btnConf.Location = New-Object System.Drawing.Point(640, 38)
    $btnConf.Size = New-Object System.Drawing.Size(115, 26); $btnConf.Font = $font
    $form.Controls.Add($btnConf)

    $lbl2 = New-Object System.Windows.Forms.Label
    $lbl2.Text = 'Dossier de sortie :'; $lbl2.Location = New-Object System.Drawing.Point(20, 78)
    $lbl2.AutoSize = $true; $lbl2.Font = $font
    $form.Controls.Add($lbl2)

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Location = New-Object System.Drawing.Point(20, 100); $txtOut.Size = New-Object System.Drawing.Size(610, 23)
    $txtOut.Font = $font
    $form.Controls.Add($txtOut)

    $btnOut = New-Object System.Windows.Forms.Button
    $btnOut.Text = 'Parcourir...'; $btnOut.Location = New-Object System.Drawing.Point(640, 98)
    $btnOut.Size = New-Object System.Drawing.Size(115, 26); $btnOut.Font = $font
    $form.Controls.Add($btnOut)

    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = 'Formats de sortie'; $grp.Location = New-Object System.Drawing.Point(20, 136)
    $grp.Size = New-Object System.Drawing.Size(470, 84); $grp.Font = $font
    $form.Controls.Add($grp)

    $chkMd = New-Object System.Windows.Forms.CheckBox
    $chkMd.Text = 'Markdown (.md)'; $chkMd.Location = New-Object System.Drawing.Point(15, 24); $chkMd.AutoSize = $true; $chkMd.Checked = $true; $chkMd.Font = $font
    $chkDocx = New-Object System.Windows.Forms.CheckBox
    $chkDocx.Text = 'Word (.docx)'; $chkDocx.Location = New-Object System.Drawing.Point(140, 24); $chkDocx.AutoSize = $true; $chkDocx.Checked = $true; $chkDocx.Font = $font
    $chkPdf = New-Object System.Windows.Forms.CheckBox
    $chkPdf.Text = 'PDF rapport (.pdf)'; $chkPdf.Location = New-Object System.Drawing.Point(250, 24); $chkPdf.AutoSize = $true; $chkPdf.Checked = $true; $chkPdf.Font = $font
    $chkVsdx = New-Object System.Windows.Forms.CheckBox
    $chkVsdx.Text = 'Visio (.vsdx)'; $chkVsdx.Location = New-Object System.Drawing.Point(380, 24); $chkVsdx.AutoSize = $true; $chkVsdx.Checked = $true; $chkVsdx.Font = $font
    $chkHtml = New-Object System.Windows.Forms.CheckBox
    $chkHtml.Text = 'Page HTML (.html)'; $chkHtml.Location = New-Object System.Drawing.Point(15, 48); $chkHtml.AutoSize = $true; $chkHtml.Checked = $true; $chkHtml.Font = $font
    $chkPdfSch = New-Object System.Windows.Forms.CheckBox
    $chkPdfSch.Text = 'Schema PDF (.pdf)'; $chkPdfSch.Location = New-Object System.Drawing.Point(140, 48); $chkPdfSch.AutoSize = $true; $chkPdfSch.Checked = $true; $chkPdfSch.Font = $font
    $grp.Controls.Add($chkMd); $grp.Controls.Add($chkDocx); $grp.Controls.Add($chkPdf)
    $grp.Controls.Add($chkVsdx); $grp.Controls.Add($chkHtml); $grp.Controls.Add($chkPdfSch)

    $lblTree = New-Object System.Windows.Forms.Label
    $lblTree.Text = 'Profils WAF (cochez les profils a exporter) :'; $lblTree.Location = New-Object System.Drawing.Point(20, 230)
    $lblTree.AutoSize = $true; $lblTree.Font = $font
    $form.Controls.Add($lblTree)

    $tree = New-Object System.Windows.Forms.TreeView
    $tree.Location = New-Object System.Drawing.Point(20, 250); $tree.Size = New-Object System.Drawing.Size(400, 250)
    $tree.CheckBoxes = $true; $tree.Font = $font
    $form.Controls.Add($tree)

    $lblPrev = New-Object System.Windows.Forms.Label
    $lblPrev.Text = 'Apercu du profil selectionne :'; $lblPrev.Location = New-Object System.Drawing.Point(440, 230)
    $lblPrev.AutoSize = $true; $lblPrev.Font = $font
    $form.Controls.Add($lblPrev)

    $txtPrev = New-Object System.Windows.Forms.TextBox
    $txtPrev.Location = New-Object System.Drawing.Point(440, 250); $txtPrev.Size = New-Object System.Drawing.Size(315, 250)
    $txtPrev.Multiline = $true; $txtPrev.ReadOnly = $true; $txtPrev.ScrollBars = 'Both'
    $txtPrev.WordWrap = $false
    $txtPrev.Font = New-Object System.Drawing.Font('Consolas', 8)
    $form.Controls.Add($txtPrev)

    $btnCheckAll = New-Object System.Windows.Forms.Button
    $btnCheckAll.Text = 'Tout cocher'; $btnCheckAll.Location = New-Object System.Drawing.Point(20, 510)
    $btnCheckAll.Size = New-Object System.Drawing.Size(110, 28); $btnCheckAll.Font = $font; $btnCheckAll.Enabled = $false
    $form.Controls.Add($btnCheckAll)

    $btnUncheckAll = New-Object System.Windows.Forms.Button
    $btnUncheckAll.Text = 'Tout decocher'; $btnUncheckAll.Location = New-Object System.Drawing.Point(140, 510)
    $btnUncheckAll.Size = New-Object System.Drawing.Size(110, 28); $btnUncheckAll.Font = $font; $btnUncheckAll.Enabled = $false
    $form.Controls.Add($btnUncheckAll)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Text = 'Ouvrir le dossier'; $btnOpen.Location = New-Object System.Drawing.Point(270, 510)
    $btnOpen.Size = New-Object System.Drawing.Size(150, 28); $btnOpen.Font = $font; $btnOpen.Enabled = $false
    $form.Controls.Add($btnOpen)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = 'Generer'; $btnRun.Location = New-Object System.Drawing.Point(535, 506)
    $btnRun.Size = New-Object System.Drawing.Size(220, 36)
    $btnRun.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btnRun.BackColor = [System.Drawing.Color]::FromArgb(26, 60, 110)
    $btnRun.ForeColor = [System.Drawing.Color]::White
    $form.Controls.Add($btnRun)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(20, 550); $txtLog.Size = New-Object System.Drawing.Size(735, 178)
    $txtLog.Multiline = $true; $txtLog.ReadOnly = $true; $txtLog.ScrollBars = 'Vertical'
    $txtLog.Font = New-Object System.Drawing.Font('Consolas', 9)
    $form.Controls.Add($txtLog)

    function Populate-WafTree {
        $tree.Nodes.Clear()
        $txtPrev.Clear()
        if (-not $script:WafInventory -or $script:WafInventory.Profiles.Count -eq 0) {
            [void]$tree.Nodes.Add('(aucun profil WAF trouve dans ce fichier)')
            $btnCheckAll.Enabled = $false
            $btnUncheckAll.Enabled = $false
            return
        }
        foreach ($name in $script:WafInventory.Profiles.Keys) {
            $prof = $script:WafInventory.Profiles[$name]
            $node = New-Object System.Windows.Forms.TreeNode
            $node.Text = "$name  ($($prof.Policies.Count) pol. / $($prof.Bindings.Count) liaisons)"
            $node.Name = $name
            $node.Checked = $true
            foreach ($polName in $prof.Policies) {
                $pol = $script:WafInventory.Policies[$polName]
                [void]$node.Nodes.Add((Limit-Text "Politique : $polName - $($pol.Rule)" 90))
            }
            foreach ($b in $prof.Bindings) {
                $prio = $b.Priority; if (-not $prio) { $prio = '-' }
                [void]$node.Nodes.Add("Liaison : $($b.VServer) [$($b.Kind)] - prio $prio")
            }
            if ($node.Nodes.Count -eq 0) {
                [void]$node.Nodes.Add('(aucune politique / liaison)')
            }
            [void]$tree.Nodes.Add($node)
            $node.Expand()
        }
        $btnCheckAll.Enabled = $true
        $btnUncheckAll.Enabled = $true
    }

    function Load-WafConfig([string]$Path) {
        $script:WafInventory = ConvertTo-WafInventory -ConfigPath $Path
        Write-Log ("Configuration chargee : {0} profil(s) WAF, {1} politique(s), {2} liaison(s)" -f `
            $script:WafInventory.Profiles.Count, $script:WafInventory.Policies.Count, $script:WafInventory.Bindings.Count)
        Populate-WafTree
    }

    $btnConf.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'NetScaler conf (*.conf;*.txt)|*.conf;*.txt|Tous les fichiers (*.*)|*.*'
        $dlg.Title = 'Selectionner le fichier ns.conf'
        if ($dlg.ShowDialog() -eq 'OK') {
            $txtConf.Text = $dlg.FileName
            if (-not $txtOut.Text) { $txtOut.Text = Split-Path -Parent $dlg.FileName }
            try { Load-WafConfig $dlg.FileName }
            catch { Write-Log "ERREUR : $($_.Exception.Message)" -Warn }
        }
    })

    $btnOut.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Dossier de sortie des rapports WAF'
        if ($dlg.ShowDialog() -eq 'OK') { $txtOut.Text = $dlg.SelectedPath }
    })

    $btnOpen.Add_Click({
        if (Test-Path -LiteralPath $txtOut.Text) { Start-Process explorer.exe "`"$($txtOut.Text)`"" }
    })

    $btnCheckAll.Add_Click({
        foreach ($n in $tree.Nodes) { $n.Checked = $true }
    })

    $btnUncheckAll.Add_Click({
        foreach ($n in $tree.Nodes) { $n.Checked = $false }
    })

    $tree.Add_AfterCheck({
        param($sender, $e)
        if ($e.Node.Name -and $script:WafInventory -and $script:WafInventory.Profiles.Contains($e.Node.Name)) {
            foreach ($child in $e.Node.Nodes) { $child.Checked = $e.Node.Checked }
        }
    })

    $tree.Add_AfterSelect({
        param($sender, $e)
        if ($e.Node.Name -and $script:WafInventory -and $script:WafInventory.Profiles.Contains($e.Node.Name)) {
            $txtPrev.Text = Get-WafProfileDetailText -Inventory $script:WafInventory -ProfileName $e.Node.Name
            $txtPrev.SelectionStart = 0
        }
    })

    $btnRun.Add_Click({
        try {
            if (-not $txtConf.Text -or -not (Test-Path -LiteralPath $txtConf.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('Veuillez selectionner un fichier ns.conf valide.', 'Erreur', 'OK', 'Warning')
                return
            }
            if (-not $script:WafInventory) {
                Load-WafConfig $txtConf.Text
            }
            $checked = @()
            foreach ($n in $tree.Nodes) { if ($n.Checked -and $n.Name) { $checked += $n.Name } }
            if ($checked.Count -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show('Cochez au moins un profil WAF a exporter.', 'Erreur', 'OK', 'Warning')
                return
            }
            if (-not $txtOut.Text) { $txtOut.Text = Split-Path -Parent $txtConf.Text }
            $fmts = @()
            if ($chkMd.Checked)     { $fmts += 'md' }
            if ($chkDocx.Checked)   { $fmts += 'docx' }
            if ($chkPdf.Checked)    { $fmts += 'pdf' }
            if ($chkVsdx.Checked)   { $fmts += 'vsdx' }
            if ($chkHtml.Checked)   { $fmts += 'html' }
            if ($chkPdfSch.Checked) { $fmts += 'pdfschema' }
            if ($fmts.Count -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show('Selectionnez au moins un format de sortie.', 'Erreur', 'OK', 'Warning')
                return
            }
            $btnRun.Enabled = $false
            $txtLog.Clear()
            $script:LogBox = $txtLog
            $form.Refresh()
            Invoke-WafExport -ConfigFile $txtConf.Text -OutputDir $txtOut.Text -Formats $fmts -ProfileNames $checked | Out-Null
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
    if ($ConfigFile -and (Test-Path -LiteralPath $ConfigFile)) {
        $txtConf.Text = $ConfigFile
        if (-not $txtOut.Text) { $txtOut.Text = Split-Path -Parent $ConfigFile }
        try { Load-WafConfig $ConfigFile } catch { Write-Log "ERREUR : $($_.Exception.Message)" -Warn }
    }
    [void]$form.ShowDialog()
    $form.Dispose()
}

# =====================================================================
#  POINT D'ENTREE
# =====================================================================
if ($Gui -or (-not $ConfigFile -and -not $NoGui)) {
    Show-WafGui
}
elseif ($ConfigFile) {
    Invoke-WafExport -ConfigFile $ConfigFile -OutputDir $OutputDir -Formats $Formats -ProfileNames $Profiles | Out-Null
}
else {
    Write-Host 'Usage : .\Export-NetScalerWAF.ps1 -ConfigFile <ns.conf> [-OutputDir <dossier>] [-Formats md,docx,pdf,html,vsdx,pdfschema] [-Profiles p1,p2] [-NoGui]'
    Write-Host '        .\Export-NetScalerWAF.ps1            (interface graphique)'
}
