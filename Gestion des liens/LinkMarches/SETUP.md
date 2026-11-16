# Guide de démarrage - LinkMarches

## Installation et utilisation

### 1. Structure du projet
```
d:\W\Iveco\LinkMarches\
├── README.md                (Documentation générale)
├── STRUCTURE.md             (Structure des données)
├── SETUP.md                 (Ce fichier)
├── Collect-Links.ps1        (Script principal)
├── config.ps1               (Configuration)
├── RUN.ps1                  (Lanceur)
├── output/                  (Fichiers générés)
│   ├── RecapLink.csv
│   └── ListeLink.csv
└── logs/                    (Fichiers de log)
    └── execution.log
```

### 2. Exécution du script

#### Méthode 1 : Avec le lanceur (recommandé)
```powershell
cd "d:\W\Iveco\LinkMarches"
.\RUN.ps1
```

#### Méthode 2 : Directement
```powershell
.\Collect-Links.ps1 -RootPath "D:\W\Iveco\serveur" -OutputDir "d:\W\Iveco\LinkMarches\output" -Verbose $true
```

#### Méthode 3 : Chemin personnalisé
```powershell
.\Collect-Links.ps1 -RootPath "D:\autre\chemin" -OutputDir "D:\autre\output"
```

### 3. Prérequis

- **PowerShell 5.0+** (inclus dans Windows 10/11)
- **COM Object WScript.Shell** (toujours disponible sur Windows)
- **Accès en lecture** au dossier "D:\W\Iveco\serveur"

### 4. Résultats attendus

Après exécution, vous obtiendrez :

1. **RecapLink.csv** : Matrice de relations entre affaires
   ```
   ;Affaire_20240001;Affaire_20240002;...
   Affaire_20240001;0;2;1;...
   Affaire_20240002;1;0;3;...
   ...
   ```

2. **ListeLink.csv** : Détail de chaque lien
   ```
   X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié
   0;1;Affaire_20240001;Affaire_20240002;D:\...\lien.lnk;D:\...\target
   ...
   ```

3. **execution.log** : Journal détaillé de l'exécution
   ```
   [2026-02-27 10:30:45] [INFO] ===== DÉMARRAGE DU SCRIPT =====
   [2026-02-27 10:30:45] [INFO] Affaires trouvées : 45
   [2026-02-27 10:30:45] [INFO] - Affaire_20240001
   ...
   ```

### 5. Interprétation des fichiers CSV

#### RecapLink.csv
- **Lignes** : Affaires sources (qui contiennent les liens)
- **Colonnes** : Affaires cibles (vers lesquelles pointent les liens)
- **Valeurs** : Nombre de liens directs de source vers cible
- **Diagonale** : Toujours 0 (pas de lien vers soi-même)

Exemple : Si Affaire_20240001 contient 2 liens vers Affaire_20240002, 
la cellule [20240001, 20240002] = 2

#### ListeLink.csv
- **X, Y** : Coordonnées dans la matrice (0-based)
- **Affaire_X, Affaire_Y** : Noms explicites des affaires
- **Adresse_Lien** : Chemin complet du fichier .lnk source
- **Chemin_Fichier_Lié** : Cible du raccourci (où le .lnk pointe)

### 6. Dépannage

#### Aucune affaire trouvée
- Vérifier que le chemin "D:\W\Iveco\serveur" existe
- Vérifier que les affaires contiennent "20XXXXXXX" dans leur nom
- Vérifier les permissions d'accès au dossier

#### Logs vides
- Vérifier que le dossier `logs` est créé
- Vérifier les permissions d'écriture sur `d:\W\Iveco\LinkMarches`

#### Raccourcis non détectés
- Vérifier que les fichiers .lnk existent réellement
- Vérifier que les cibles des .lnk existent (sinon le .lnk peut être cassé)
- Vérifier les permissions de lecture sur les fichiers .lnk

### 7. Prochaines étapes

Une fois les CSV générés, vous pourrez :
1. **Importer dans Excel** pour l'analyse visuelle
2. **Créer des graphiques** de flux de liens
3. **Exécuter la mise en forme VBA** (étape 2 du projet)
4. **Analyser les dépendances** entre affaires

