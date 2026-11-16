# Documentations des fonctions - Collect-Links.ps1

## Vue d'ensemble

Le script PowerShell est organisé en plusieurs fonctions :

```
Main
├── Initialize-Project
├── Get-AllAffaires
│   └── Is-ValidAffaire (vérifie le format 20XXXXXXX)
├── Build-LinkDatabase
│   └── Scan-LinksInAffaire
│       └── Get-LinkTargetPath (extrait la cible d'un .lnk)
├── Export-RecapLink
└── Export-ListeLink
```

## Détail des fonctions

### `Write-Log`
```powershell
Write-Log -Message "Message" -Level "INFO"
```
**Rôle** : Écrire des messages en console et dans le fichier log
**Paramètres** :
- `Message` : Message à écrire
- `Level` : Niveau (INFO, WARNING, ERROR)

**Niveaux disponibles** :
- `INFO` : Information standard
- `WARNING` : Attention, non critique
- `ERROR` : Erreur, à vérifier

---

### `Is-ValidAffaire`
```powershell
Is-ValidAffaire -FolderName "Affaire_20240001"
```
**Rôle** : Vérifier si un nom de dossier contient une référence "20XXXXXXX"

**Logique** :
- Cherche le pattern : `20\d{7}` (20 + 7 chiffres = 9 chiffres total)
- Retourne `$true` si trouvé, `$false` sinon

**Exemple** :
```powershell
Is-ValidAffaire "Affaire_20240001"     # → $true
Is-ValidAffaire "2024001"              # → $false (que 7 chiffres)
Is-ValidAffaire "Affaire_2024001"      # → $false (ne commence pas par 20)
Is-ValidAffaire "Projet_20240001_v2"   # → $true
```

---

### `Get-AllAffaires`
```powershell
$affaires = Get-AllAffaires -RootPath "D:\W\Iveco\serveur"
```
**Rôle** : Récupérer tous les dossiers d'affaires valides

**Processus** :
1. Récupère tous les dossiers récursivement
2. Filtre les dossiers avec "20XXXXXXX" dans le nom
3. Retourne un tableau d'objets DirectoryInfo

**Sortie** :
```powershell
@(
    [DirectoryInfo] { Name = "Affaire_20240001", FullName = "D:\W\Iveco\serveur\Affaire_20240001" },
    [DirectoryInfo] { Name = "Affaire_20240002", FullName = "D:\W\Iveco\serveur\Affaire_20240002" }
)
```

---

### `Get-LinkTargetPath`
```powershell
$target = Get-LinkTargetPath -LnkPath "D:\...\lien.lnk"
```
**Rôle** : Extraire la cible d'un fichier raccourci .lnk

**Technique** : Utilise COM (WScript.Shell) pour lire les propriétés du raccourci

**Sortie** : 
- Chemin cible du raccourci (ex: `D:\W\Iveco\serveur\Affaire_20240002\...`)
- `$null` si erreur (raccourci cassé, permissions insuffisantes, etc.)

**Exemple d'utilisation** :
```powershell
$target = Get-LinkTargetPath "C:\lien_vers_doc.lnk"
# $target = "D:\W\Iveco\serveur\Affaire_20240002\documents\important.docx"
```

---

### `Scan-LinksInAffaire`
```powershell
$links = Scan-LinksInAffaire -AffairePath "D:\...\Affaire_20240001" `
                              -AffaireName "Affaire_20240001" `
                              -AffairesDict @{ "Affaire_20240001" = "D:\..." }
```
**Rôle** : Scanner tous les .lnk d'une affaire et identifier les liens inter-affaires

**Processus** :
1. Trouve tous les fichiers `.lnk` récursivement
2. Pour chaque .lnk, extrait la cible
3. Vérifie si la cible est dans une autre affaire connue
4. Enregistre le lien si c'est inter-affaires

**Sortie** : Tableau de liens trouvés
```powershell
@(
    @{
        Address        = "D:\...\lien.lnk"
        LinkedPath     = "D:\...\Affaire_20240002\..."
        TargetAffaire  = "Affaire_20240002"
    },
    @{
        Address        = "D:\...\autre_lien.lnk"
        LinkedPath     = "D:\...\Affaire_20240003\..."
        TargetAffaire  = "Affaire_20240003"
    }
)
```

---

### `Build-LinkDatabase`
```powershell
$database = Build-LinkDatabase -Affaires $affaires
```
**Rôle** : Construire la base de données 3D contenant tous les liens

**Structure** :
```powershell
@{
    "Affaire_20240001" = @{
        "Affaire_20240002" = @(
            @{ Address = "...", LinkedPath = "..." },
            @{ Address = "...", LinkedPath = "..." }  # Plusieurs liens possibles
        ),
        "Affaire_20240003" = @(
            @{ Address = "...", LinkedPath = "..." }
        )
    },
    "Affaire_20240002" = @{
        "Affaire_20240001" = @(
            @{ Address = "...", LinkedPath = "..." }
        )
    }
}
```

**Logique** :
1. Crée une clé pour chaque affaire source
2. Crée une sous-clé pour chaque affaire cible
3. Stocke un tableau des liens inter-affaires

---

### `Export-RecapLink`
```powershell
Export-RecapLink -Database $database -OutputPath "d:\W\Iveco\LinkMarches\output"
```
**Rôle** : Exporter la matrice 2D en CSV

**Format de sortie** :
```csv
;Affaire_20240001;Affaire_20240002;Affaire_20240003
Affaire_20240001;0;2;1
Affaire_20240002;1;0;0
Affaire_20240003;0;0;0
```

**Logique** :
- Lignes = affaires sources
- Colonnes = affaires cibles
- Valeurs = nombre de liens (compté via `.Count`)
- Diagonale = 0 (pas d'auto-liens)
- Délimiteur = `;` (semicolon)
- Encodage = UTF-8

---

### `Export-ListeLink`
```powershell
Export-ListeLink -Database $database -OutputPath "d:\W\Iveco\LinkMarches\output"
```
**Rôle** : Exporter le détail de chaque lien en CSV

**Format de sortie** :
```csv
X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié
0;1;Affaire_20240001;Affaire_20240002;D:\...\lien1.lnk;D:\...\target1
0;1;Affaire_20240001;Affaire_20240002;D:\...\lien2.lnk;D:\...\target2
0;2;Affaire_20240001;Affaire_20240003;D:\...\lien3.lnk;D:\...\target3
1;0;Affaire_20240002;Affaire_20240001;D:\...\lien4.lnk;D:\...\target4
```

**Colonnes** :
- `X` : Index ligne (0-based) de l'affaire source
- `Y` : Index colonne (0-based) de l'affaire cible
- `Affaire_X` : Nom de l'affaire source
- `Affaire_Y` : Nom de l'affaire cible
- `Adresse_Lien` : Chemin du fichier .lnk (source)
- `Chemin_Fichier_Lié` : Cible du raccourci

**Logique** :
1. Parcourt chaque affaire source (X)
2. Parcourt chaque affaire cible (Y)
3. Pour chaque lien trouvé, ajoute une ligne

---

## Flux d'exécution principal

```
┌─ Initialize-Project
│  └─ Crée les dossiers output et logs
│
├─ Get-AllAffaires
│  └─ Récupère tous les dossiers 20XXXXXXX
│
├─ Build-LinkDatabase
│  └─ Pour chaque affaire :
│     └─ Scan-LinksInAffaire
│        └─ Cherche tous les .lnk
│           └─ Get-LinkTargetPath pour chaque
│              └─ Vérifie si c'est inter-affaires
│
├─ Export-RecapLink
│  └─ Génère la matrice CSV
│
└─ Export-ListeLink
   └─ Génère le détail CSV
```

## Gestion des erreurs

Chaque fonction a un bloc `try-catch` :
- **Try** : Exécute la logique
- **Catch** : Log l'erreur avec `Write-Log ... "ERROR"`
- **Continuation** : Le script continue malgré les erreurs (sauf erreur critique en main)

Les erreurs non-bloquantes (ex: raccourci cassé) sont loggées mais n'arrêtent pas l'exécution.

