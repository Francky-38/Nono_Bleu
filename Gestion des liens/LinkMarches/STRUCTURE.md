# Structure des données - LinkMarches

## Exemple d'exécution

### 1. Arborescence d'entrée
```
D:\W\Iveco\serveur\
├── Affaire_2024001\          (20240001 détecté)
│   ├── documents\
│   │   ├── file.docx
│   │   └── lien_vers_2024002.lnk  → D:\W\Iveco\serveur\Affaire_2024002\...
│   └── archives\
│       └── lien_vers_2024003.lnk  → D:\W\Iveco\serveur\Affaire_2024003\...
│
├── Affaire_2024002\          (20240002 détecté)
│   └── lien_vers_2024001.lnk  → D:\W\Iveco\serveur\Affaire_2024001\...
│
└── Affaire_2024003\          (20240003 détecté)
    └── ...
```

### 2. Base de données construite
```powershell
$database = @{
    "Affaire_2024001" = @{
        "Affaire_2024002" = @(
            @{ Address = "D:\...\lien_vers_2024002.lnk"; LinkedPath = "D:\...\Affaire_2024002\..." }
        ),
        "Affaire_2024003" = @(
            @{ Address = "D:\...\lien_vers_2024003.lnk"; LinkedPath = "D:\...\Affaire_2024003\..." }
        )
    },
    "Affaire_2024002" = @{
        "Affaire_2024001" = @(
            @{ Address = "D:\...\lien_vers_2024001.lnk"; LinkedPath = "D:\...\Affaire_2024001\..." }
        )
    },
    "Affaire_2024003" = @{}
}
```

### 3. RecapLink.csv (matrice 2D)
```csv
;Affaire_2024001;Affaire_2024002;Affaire_2024003
Affaire_2024001;0;1;1
Affaire_2024002;1;0;0
Affaire_2024003;0;0;0
```

**Format :**
- Lignes = affaires sources
- Colonnes = affaires cibles
- Valeurs = nombre de liens

### 4. ListeLink.csv (détail de chaque lien)
```csv
X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié
0;1;Affaire_2024001;Affaire_2024002;D:\W\Iveco\serveur\Affaire_2024001\documents\lien_vers_2024002.lnk;D:\W\Iveco\serveur\Affaire_2024002\...
0;2;Affaire_2024001;Affaire_2024003;D:\W\Iveco\serveur\Affaire_2024001\archives\lien_vers_2024003.lnk;D:\W\Iveco\serveur\Affaire_2024003\...
1;0;Affaire_2024002;Affaire_2024001;D:\W\Iveco\serveur\Affaire_2024002\lien_vers_2024001.lnk;D:\W\Iveco\serveur\Affaire_2024001\...
```

**Colonnes :**
- `X` : index ligne de l'affaire source
- `Y` : index colonne de l'affaire cible
- `Affaire_X` : nom de l'affaire source
- `Affaire_Y` : nom de l'affaire cible
- `Adresse_Lien` : chemin complet du fichier .lnk
- `Chemin_Fichier_Lié` : chemin vers lequel pointe le .lnk

## Notes

- Les affaires sont identifiées par un dossier contenant "20XXXXXXX" (9 chiffres commençant par 20)
- Tous les sous-dossiers sont explorés récursivement
- Seuls les liens inter-affaires sont enregistrés
- Les fichiers .lnk pointant en dehors des affaires sont ignorés
