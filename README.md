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

## NsConf2Visio.ps1

Second script autonome : construit un diagramme **Visio (.vsdx)** et/ou **PDF** à partir d'un `ns.conf`, colonne par colonne :

`CS vserver → CS policy / action → LB vserver → Service / Service group → Back-end server`

- Dessin direct des LB (`-LbOnly`, `-LbVserver`) et des **NetScaler Gateway** (`-GwOnly`, `-GwVserver` : politiques, STA, StoreFront, serveurs d'authentification, profils)
- Interface graphique (`-Gui`) : clic sur un vserver → diagramme immédiat
- Aucune dépendance : le paquet `.vsdx` (zip + XML) et le PDF sont écrits directement ; Windows PowerShell 5.1 et PowerShell 7+ (Windows, Linux, macOS)

```powershell
.\NsConf2Visio.ps1 .\ns.conf                 # diagramme CS complet (.vsdx)
.\NsConf2Visio.ps1 .\ns.conf -Pdf            # + PDF
.\NsConf2Visio.ps1 .\ns.conf -GwOnly -PdfOnly
.\NsConf2Visio.ps1 .\ns.conf -LbOnly -LbDetails
.\NsConf2Visio.ps1 .\ns.conf -Video          # + visite animée de la topologie en MP4
.\NsConf2Visio.ps1 -Gui
```

- **Visite animée (`-Video`)** : produit aussi un **MP4 16:9** — la caméra part de la page complète, puis se déplace de boîte en boîte le long du chemin de trafic principal (vserver CS → politique → LB vserver → service / group → serveur back-end, plus le vserver de backup) avant de dézoomer. Nécessite Windows et `ffmpeg` dans le PATH ; sans eux, un avertissement est affiché et les autres sorties sont quand même créées.
- **Rapport Markdown (`-Md` ou `-OutputPath *.md`)** : le même contenu que le diagramme sous forme de texte — un tableau récapitulatif, puis une section par vserver CS / Gateway / LB avec les chemins de trafic en arbre (politiques, LB, services, serveurs back-end, états).

### Démo animée

![Tour animé de la topologie](samples/nsconf2visio_tour.gif)

Vidéo complète : [samples/nsconf2visio_tour.mp4](samples/nsconf2visio_tour.mp4) — la caméra part du vserver CS, traverse les politiques, le LB vserver, le service group et les serveurs back-end, puis montre le vserver de backup. Générée depuis le PDF produit par le script avec `samples/make_tour_video.py` (n'importe quel diagramme peut être re-tourné de la même façon).
