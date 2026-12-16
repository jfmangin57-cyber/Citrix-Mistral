# Export-NetScalerConfig.ps1

Script PowerShell qui analyse un fichier `ns.conf` Citrix ADC / NetScaler et extrait :

- **Load Balancing** : `add/set/bind/unbind lb vserver`, méthodes, persistance, services et service groups liés
- **Content Switching** : `add/set/bind cs vserver`, actions, politiques (règles + actions), LB cibles
- **Citrix Gateway (VPN)** : `add/set/bind vpn vserver`, politiques de session, d'authentification, URL, trafic, serveurs STA, thème portail
- **Services / Service Groups** : avec résolution IP via `add server` et rattachement aux LB

Un second script, `Export-NetScalerWAF.ps1`, est dédié à la partie **Web Application Firewall** (voir plus bas).

## Formats de sortie

| Format | Fichier | Méthode |
|--------|---------|---------|
| Markdown | `<conf>_rapport.md` | natif |
| Word | `<conf>_rapport.docx` | Open XML (aucune dépendance Office) |
| PDF | `<conf>_rapport.pdf` | 1) Word COM si installé, 2) Edge/Chrome headless, 3) générateur PDF intégré |
| Page HTML | `<conf>_rapport.html` | page autonome interactive (onglets LB / CS / Gateway / Services / Service Groups, recherche, cartes détaillées) |
| Visio | `<conf>_diagramme.vsdx` | Open XML (aucune dépendance Office) |

## Utilisation

### Interface graphique (par défaut)

```powershell
.\Export-NetScalerConfig.ps1
```

Double-clic ou lancement sans argument : une fenêtre permet de choisir le fichier `ns.conf`,
le dossier de sortie et les formats à générer.

### Ligne de commande

```powershell
.\Export-NetScalerConfig.ps1 -ConfigFile C:\conf\ns.conf -OutputDir C:\out -Formats md,html,docx,pdf,vsdx -NoGui
```

Paramètres :

- `-ConfigFile <chemin>` : fichier ns.conf (active le mode CLI)
- `-OutputDir <dossier>` : dossier de sortie (défaut : dossier du ns.conf)
- `-Formats md,html,docx,pdf,vsdx` : formats souhaités (défaut : tous)
- `-NoGui` : force le mode CLI
- `-Gui` : force l'interface graphique

Compatible **Windows PowerShell 5.1** et **PowerShell 7+**. Aucun module externe requis.

---

# Export-NetScalerWAF.ps1

Script PowerShell dédié à la partie **Web Application Firewall (WAF / AppFirewall)** d'un `ns.conf` Citrix ADC / NetScaler. Il extrait :

- **Profils WAF** : `add/set appfw profile` (paramètres fusionnés add + set), objets référencés (`signature`, `htmlErrorObject`, `jsonProfile`, `xmlProfile`, ...)
- **Politiques WAF** : `add appfw policy` (règle + profil associé)
- **Liaisons** : `bind lb vserver` / `bind cs vserver` `-policyName` (avec priorité, bindpoint, goto), `bind appfw global`, sous-liaisons `bind appfw profile` (fieldFormat, fieldType, ...), avec prise en compte des `unbind`

## Interface graphique

```powershell
.\Export-NetScalerWAF.ps1
```

L'interface liste tous les **Profils → Politiques → Liaisons** sous forme d'arbre à cases à cocher :
on coche les profils à exporter, un panneau d'aperçu affiche la configuration complète du profil
sélectionné (paramètres, politiques, liaisons, lignes brutes). Boutons *Tout cocher / Tout décocher*.

## Formats de sortie (pour les profils cochés)

| Format | Fichier | Méthode |
|--------|---------|---------|
| Markdown | `<conf>_waf_rapport.md` | natif (tableaux) |
| Word | `<conf>_waf_rapport.docx` | Open XML (aucune dépendance Office) |
| PDF rapport | `<conf>_waf_rapport.pdf` | 1) Edge/Chrome headless, 2) générateur PDF intégré |
| Page HTML | `<conf>_waf_rapport.html` | tableaux + schéma SVG des profils |
| Visio | `<conf>_waf_schema.vsdx` | Open XML (aucune dépendance Office) |
| Schéma PDF | `<conf>_waf_schema.pdf` | schéma Profil → Politique → vServer |

Le contenu du rapport est identique dans tous les formats : synthèse des profils, politiques WAF,
liaisons détaillées, puis une section complète par profil (paramètres, politiques associées,
liaisons, sous-liaisons, objets référencés, lignes de configuration brutes).

## Ligne de commande

```powershell
.\Export-NetScalerWAF.ps1 -ConfigFile C:\conf\ns.conf -OutputDir C:\out -Formats md,html,docx,pdf,vsdx,pdfschema -NoGui
.\Export-NetScalerWAF.ps1 -ConfigFile C:\conf\ns.conf -Profiles af_prod,af_test -NoGui
```

Paramètres :

- `-ConfigFile <chemin>` : fichier ns.conf (active le mode CLI)
- `-OutputDir <dossier>` : dossier de sortie (défaut : dossier du ns.conf)
- `-Formats md,html,docx,pdf,vsdx,pdfschema` : formats souhaités (défaut : tous)
- `-Profiles p1,p2` : restreint l'export aux profils nommés
- `-NoGui` / `-Gui` : mode CLI ou interface graphique forcée

Compatible **Windows PowerShell 5.1** et **PowerShell 7+**. Aucun module externe requis.
