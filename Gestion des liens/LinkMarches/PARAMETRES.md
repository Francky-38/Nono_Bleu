# Paramètres et Configuration avancée

## Paramètres du script principal

### `Collect-Links.ps1`

```powershell
.\Collect-Links.ps1 -RootPath <string> -OutputDir <string> -Verbose <bool>
```

### Paramètres

#### 1. `-RootPath` (par défaut : "D:\W\Iveco\serveur")
**Type** : `string`

**Description** : Chemin racine de l'arborescence à scanner

**Exemples** :
```powershell
# Utiliser le chemin par défaut
.\Collect-Links.ps1

# Chemin personnalisé
.\Collect-Links.ps1 -RootPath "D:\autre\chemin"

# Chemin avec espaces
.\Collect-Links.ps1 -RootPath "C:\Program Files\Iveco\serveur"
```

**Validation** :
- Le chemin doit exister
- Le script vériffe et arrête si le chemin n'existe pas

---

#### 2. `-OutputDir` (par défaut : "d:\W\Iveco\LinkMarches\output")
**Type** : `string`

**Description** : Dossier de destination des fichiers CSV

**Exemples** :
```powershell
# Utiliser le dossier par défaut
.\Collect-Links.ps1

# Chemin personnalisé
.\Collect-Links.ps1 -OutputDir "D:\resultats"

# Dossier réseau (attention : peut être plus lent)
.\Collect-Links.ps1 -OutputDir "\\serveur\partage\output"
```

**Comportement** :
- Si le dossier n'existe pas, il est créé automatiquement
- Les fichiers existants sont écrasés (version ultérieure)

---

#### 3. `-Verbose` (par défaut : $true)
**Type** : `bool`

**Description** : Afficher les logs en console en temps réel

**Exemples** :
```powershell
# Affichage complet (par défaut)
.\Collect-Links.ps1 -Verbose $true

# Mode silencieux (logs en fichier uniquement)
.\Collect-Links.ps1 -Verbose $false

# Notation PowerShell
.\Collect-Links.ps1 -Verbose:$false
```

**Cas d'usage** :
- `-Verbose $true` : Suivi en direct, idéal pour les tests
- `-Verbose $false` : Exécution de fond, scripts automatisés

---

## Configuration globale

### Fichier `config.ps1`

Ce fichier permet de centraliser la configuration, mais n'est actuellement **pas utilisé** par le script (réservé pour versions futures).

**Contenu** :
```powershell
$config = @{
    RootPath        = "D:\W\Iveco\serveur"
    OutputDir       = "d:\W\Iveco\LinkMarches\output"
    LogFile         = "d:\W\Iveco\LinkMarches\logs\execution.log"
    CsvRecap        = "RecapLink.csv"
    CsvDetail       = "ListeLink.csv"
    IncludeExtensions = @("*")
    RecurseSubfolders = $true
    Encoding        = "UTF-8"
    Delimiter       = ";"
}
```

---

## Cas d'usage avancés

### 1. Exécution sur un chemin alternative
```powershell
.\Collect-Links.ps1 `
    -RootPath "D:\W\Iveco\serveur_backup" `
    -OutputDir "d:\resultats_backup"
```

### 2. Exécution silencieuse avec logs en fichier
```powershell
.\Collect-Links.ps1 -Verbose $false > $null
```

### 3. Redirection des logs vers un fichier personnalisé
```powershell
.\Collect-Links.ps1 | Tee-Object -FilePath "D:\custom_log.txt"
```

### 4. Exécution programmée (Task Scheduler)

**Créer une tâche planifiée** :
```powershell
$trigger = New-ScheduledTaskTrigger -Daily -At "2:00 AM"
$action = New-ScheduledTaskAction -Execute "powershell.exe" `
    -Argument "-NoProfile -ExecutionPolicy Bypass -File d:\W\Iveco\LinkMarches\RUN.ps1"
Register-ScheduledTask -TaskName "LinkMarches-Daily" `
    -Trigger $trigger -Action $action
```

### 5. Capture des logs dans une variable
```powershell
$output = & .\Collect-Links.ps1 -Verbose $true
$output | Out-File "D:\captured_logs.txt"
```

---

## Variables d'environnement

Le script utilise actuellement des chemins en dur. Voici comment les adapter à votre environnement :

### Option 1 : Paramètres en ligne de commande
```powershell
.\Collect-Links.ps1 `
    -RootPath $env:IVECO_ROOT `
    -OutputDir $env:LINKMARCHES_OUTPUT
```

### Option 2 : Variables d'environnement système
```powershell
# Définir les variables (une seule fois)
[Environment]::SetEnvironmentVariable("IVECO_ROOT", "D:\W\Iveco\serveur", "User")
[Environment]::SetEnvironmentVariable("LINKMARCHES_OUTPUT", "d:\W\Iveco\LinkMarches\output", "User")

# Utiliser dans le script (nécessite redémarrage PowerShell)
.\Collect-Links.ps1 -RootPath $env:IVECO_ROOT -OutputDir $env:LINKMARCHES_OUTPUT
```

---

## Performance et optimisation

### Temps d'exécution estimé
- Dépend du nombre d'affaires et de fichiers .lnk
- Affaires : ~10-50 dossiers de 20XXXXXXX
- Liens : ~0-5 par affaire en moyenne

**Cas test** :
- 45 affaires, 250 liens
- Temps : ~5-15 secondes

### Optimisation possible (versions futures)
- Cache des affaires (si re-scan fréquent)
- Parallélisation du scan (PowerShell 7+)
- Filtre par extension de fichier lié
- Filtre par profondeur maximale

---

## Debugging et dépannage avancé

### Mode verbose maximum
```powershell
$DebugPreference = "Continue"
$VerbosePreference = "Continue"
.\Collect-Links.ps1 -Verbose $true -Debug
```

### Vérifier l'intégrité d'un .lnk
```powershell
$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortCut("D:\chemin\vers\lien.lnk")
$shortcut.TargetPath  # Affiche la cible
$shortcut.WorkingDirectory  # Dossier de travail
```

### Vérifier les permissions
```powershell
# Tester la lecture du répertoire racine
Get-ChildItem "D:\W\Iveco\serveur" | Measure-Object

# Tester la création d'un fichier dans output
"test" | Out-File "d:\W\Iveco\LinkMarches\output\test.txt"
```

---

## Versions futures

Plan d'amélioration :
- [ ] Support du format .xml pour ListeLink
- [ ] Configuration par fichier .json
- [ ] Import/export Excel direct (sans VBA)
- [ ] Graphique de dépendances
- [ ] Détection des cycles (affaires qui se pointent l'une vers l'autre)
- [ ] Support des junctions (symlink)
- [ ] Historique des exécutions

