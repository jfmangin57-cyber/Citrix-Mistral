# Export-NetScalerConfig.ps1

Script PowerShell qui analyse un fichier `ns.conf` Citrix ADC / NetScaler et extrait :

- **Load Balancing** : `add/set/bind/unbind lb vserver`, méthodes, persistance, services et service groups liés
- **Content Switching** : `add/set/bind cs vserver`, actions, politiques (règles + actions), LB cibles
- **Citrix Gateway (VPN)** : `add/set/bind vpn vserver`, politiques de session, d'authentification, URL, trafic, serveurs STA, thème portail
- **Services / Service Groups** : avec résolution IP via `add server` et rattachement aux LB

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
