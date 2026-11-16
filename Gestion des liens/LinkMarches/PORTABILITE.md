# Portabilité - Application déplaçable

## Vue d'ensemble

L'application **LinkMarches** est maintenant **portable** : vous pouvez la déplacer n'importe où sans modification de configuration.

---

## Architecture portable

### Avant (chemins absolus)
```powershell
$global:CONFIG_OutputDir = "d:\W\Iveco\LinkMarches\output"
$global:CONFIG_LogFile = "d:\W\Iveco\LinkMarches\logs\execution.log"
```
❌ Si on déplace le dossier, les chemins ne fonctionnent plus

### Après (chemins relatifs)
```powershell
$global:CONFIG_AppDir = "..."  # Détecté automatiquement
$global:CONFIG_OutputDir = Join-Path $global:CONFIG_AppDir "output"
$global:CONFIG_LogFile = Join-Path $global:CONFIG_AppDir "logs\execution.log"
```
✅ Fonctionne peu importe où l'application est déplacée

---

## Fonctionnement

### 1. Détection du dossier d'application
```powershell
# Dans config.ps1
$global:CONFIG_AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
```
- Détecte le dossier où se trouve `config.ps1`
- Fonctionne automatiquement, peu importe le chemin

### 2. Chemins construits dynamiquement
```powershell
$global:CONFIG_OutputDir = Join-Path $global:CONFIG_AppDir "output"
# Si CONFIG_AppDir = "C:\App\LinkMarches"
# Alors CONFIG_OutputDir = "C:\App\LinkMarches\output"
```

### 3. Chargement sécurisé dans RUN.ps1
```powershell
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$configPath = Join-Path $scriptDir "config.ps1"
& $configPath
```
- RUN.ps1 trouve config.ps1 dans le même dossier
- Fonctionne peu importe où se trouve RUN.ps1

---

## Exemples de déplacement

### Configuration 1 : Dossier local
```
C:\Applications\LinkMarches\
├── RUN.ps1
├── Collect-Links.ps1
├── config.ps1
├── output/
└── logs/
```
**Lancer :** `C:\Applications\LinkMarches\RUN.ps1`

### Configuration 2 : Dossier réseau
```
\\serveur\partage\outils\LinkMarches\
├── RUN.ps1
├── Collect-Links.ps1
├── config.ps1
├── output/
└── logs/
```
**Lancer :** `\\serveur\partage\outils\LinkMarches\RUN.ps1`

### Configuration 3 : Dossier temporaire
```
D:\Temp\LinkMarches\
├── RUN.ps1
├── Collect-Links.ps1
├── config.ps1
├── output/
└── logs/
```
**Lancer :** `D:\Temp\LinkMarches\RUN.ps1`

✅ **Tous les chemins fonctionnent sans modification !**

---

## Structure relative recommandée

```
LinkMarches/
├── RUN.ps1                    (point d'entrée)
├── Collect-Links.ps1          (script principal)
├── config.ps1                 (configuration portable)
├── CreerLiensRecapLink.bas    (macros VBA)
│
├── output/                    (résultats)
│   ├── RecapLink.csv
│   └── ListeLink.csv
│
└── logs/                       (journal)
    └── execution.log
```

**Règle :** Les dossiers `output/` et `logs/` doivent toujours être **au même niveau** que `config.ps1`

---

## Seul élément à adapter

Le **seul** chemin qui dépend de votre environnement est :

```powershell
$global:CONFIG_RootPath = "D:\W\Iveco\serveur"
```

**À modifier selon :**
- Votre serveur Iveco local ou réseau
- Le chemin exact où se trouvent les affaires

**Exemples :**
```powershell
# Serveur local
$global:CONFIG_RootPath = "D:\W\Iveco\serveur"

# Serveur réseau
$global:CONFIG_RootPath = "\\serveur_iveco\donnees\serveur"

# Disque externe
$global:CONFIG_RootPath = "E:\Iveco\serveur"
```

---

## Déploiement

### Déployer l'application

1. **Copier le dossier complet :**
   ```bash
   xcopy "C:\LinkMarches" "D:\Outils\LinkMarches" /E /I
   ```

2. **Modifier CONFIG_RootPath dans config.ps1** selon votre serveur

3. **Exécuter :**
   ```powershell
   D:\Outils\LinkMarches\RUN.ps1
   ```

✅ Aucune autre modification nécessaire !

---

## Vérification des chemins

Au démarrage, le script affiche :

```
[CONFIG] Dossier application : C:\Applications\LinkMarches
[CONFIG] Output : C:\Applications\LinkMarches\output
[CONFIG] Logs : C:\Applications\LinkMarches\logs\execution.log
```

**Vérifiez que ces chemins sont corrects.**

---

## Avantages

✅ **Portabilité** : Déplacer dans n'importe quel dossier  
✅ **Simplicité** : Pas de configuration complexe  
✅ **Robustesse** : Chemins calculés dynamiquement  
✅ **Maintenance** : Un seul paramètre à adapter (CONFIG_RootPath)  

---

## Limitations et notes

⚠️ **Les dossiers doivent exister :**
```powershell
# Avant de lancer, vérifier que ces dossiers existent :
# - LinkMarches/output
# - LinkMarches/logs
```

✅ **Les créer si nécessaire :**
```powershell
New-Item -Path "output" -ItemType Directory -Force
New-Item -Path "logs" -ItemType Directory -Force
```

⚠️ **CONFIG_RootPath doit toujours être fourni :**
Ce chemin est spécifique à votre serveur, il ne peut pas être relatif.
