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

---

# New-CitrixInfrastructureSchema.ps1

Assistant PowerShell (mode **GUI par défaut**) qui génère un schéma interactif d'infrastructure Citrix CVAD au format HTML :

1. **Étape 1** : sélection des briques — nombre de Delivery Controllers, StoreFront, NetScaler DMZ / LAN, PVS, WEM, Session Recording, serveurs SQL, serveurs de fichiers FSLogix, et emplacement du serveur de licences (Citrix LAS + RDS CAL + KMS sur le même serveur ou non).
2. **Étape 2** : revue dynamique des boîtes générées — hostname / IP pour chaque serveur, **NSIP / SNIP / VIP** pour les NetScaler, **port TCP (défaut 1433) et nom d'instance** pour les SQL.
3. **Génération** : page HTML autonome interactive (zones, cartes par appliance, badges de flux cliquables, filtres de trafic, matrice de ports pare-feu / base de données).

## Utilisation

### Interface graphique (par défaut)

```powershell
.\New-CitrixInfrastructureSchema.ps1
```

### Ligne de commande

```powershell
.\New-CitrixInfrastructureSchema.ps1 -NoGui -DeliveryControllers 4 -StoreFrontServers 2 -NetScalerDmz 2 -NetScalerLan 2 -PvsServers 4 -WemServers 1 -RecordingServers 1 -SqlServers 2 -FileServers 2 -OutFile C:\out\schema.html
```

Paramètres : `-DeliveryControllers`, `-StoreFrontServers`, `-NetScalerDmz`, `-NetScalerLan`, `-LicenseSplit` (RDS CAL / KMS séparés), `-PvsServers`, `-WemServers`, `-RecordingServers`, `-SqlServers`, `-FileServers`, `-BaseIp`, `-OutFile`, `-NoGui`.

Compatible **Windows PowerShell 5.1** (GUI WinForms) et **PowerShell 7+** (mode `-NoGui`). Aucun module externe requis.
