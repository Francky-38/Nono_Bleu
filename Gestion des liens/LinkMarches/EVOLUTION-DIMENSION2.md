# Évolution - Deuxième Dimension Dynamique

## Vue d'ensemble

La **deuxième dimension** de la base de données a été améliorée pour gérer intelligemment trois catégories de liens :

1. **Liens rompus** (itération 1)
2. **Liens extérieurs** (itération 2)
3. **Affaires dynamiques** (itérations 3+)

---

## Structure de la deuxième dimension

### Réserves spéciales (priorité)

```
__LIENS_ROMPUS
├─ Liens dont la cible n'existe pas
├─ Raccourcis .lnk cassés
└─ Exemple : lien vers "D:\archive_supprimee\fichier.pdf" (path inexistant)

__LIENS_EXTERIEURS
├─ Liens vers des chemins existants SANS numéro d'affaire 20XXXXXXX
├─ Peut être : dossiers partagés, documents externes, etc.
└─ Exemple : lien vers "C:\Shared\Policies\document.docx"
```

### Affaires dynamiques (créées au fur et à mesure)

```
AFFAIRE_20240001
├─ Créée si un lien pointe vers un chemin contenant "20240001"
└─ Créée même si cette affaire n'existe pas dans le répertoire scanné

AFFAIRE_20240002, AFFAIRE_20240003, ...
└─ Ajoutées dynamiquement selon les liens trouvés
```

---

## Logique de classification des liens

```
┌─ Lien trouvé (fichier .lnk)
│
├─ Extraire la cible
│  └─ FAIL ? → __LIENS_ROMPUS
│
├─ Vérifier si cible existe
│  └─ N'existe pas ? → __LIENS_ROMPUS
│
├─ Chercher pattern 20\d{7} dans le chemin
│  ├─ Trouvé ?
│  │  ├─ Affaire existe dans la base ? → AFFAIRE_20240001
│  │  └─ Affaire n'existe pas ? → AFFAIRE_20240001 (créée dynamiquement)
│  └─ Pas trouvé ? → __LIENS_EXTERIEURS
```

---

## Exemple d'exécution

### Arborescence du serveur

```
D:\W\Iveco\serveur\
├── Affaire_20240001/
│   ├── docs/
│   │   └── lien_valide.lnk → D:\W\Iveco\serveur\Affaire_20240002\contrats\accord.pdf
│   ├── archives/
│   │   └── lien_rompu.lnk → D:\archive_ancienne\fichier.pdf (N'EXISTE PAS)
│   └── references/
│       └── lien_externe.lnk → C:\Shared\Policies\guideline.docx
│
├── Affaire_20240002/
│   └── retour_vers_1.lnk → D:\W\Iveco\serveur\Affaire_20240001\docs\...
│
├── Affaire_20240003/
│   └── vers_inconnu.lnk → D:\W\Iveco\serveur\Affaire_20240005\docs\...
│
└── Affaire_20240099/
    └── (aucun lien)
```

### Résultat

**Base de données construite** :

```powershell
$database = @{
    "Affaire_20240001" = @{
        "__LIENS_ROMPUS" = @(
            @{ Address = "D:\...\lien_rompu.lnk"; Type = "BROKEN"; LinkedPath = "D:\archive_ancienne\fichier.pdf" }
        ),
        "__LIENS_EXTERIEURS" = @(
            @{ Address = "D:\...\lien_externe.lnk"; Type = "EXTERNAL"; LinkedPath = "C:\Shared\...\guideline.docx" }
        ),
        "Affaire_20240002" = @(
            @{ Address = "D:\...\lien_valide.lnk"; Type = "AFFAIRE"; LinkedPath = "D:\...\accord.pdf" }
        )
    },
    "Affaire_20240002" = @{
        "__LIENS_ROMPUS" = @(),
        "__LIENS_EXTERIEURS" = @(),
        "Affaire_20240001" = @(
            @{ Address = "D:\...\retour_vers_1.lnk"; Type = "AFFAIRE"; LinkedPath = "D:\...\..." }
        )
    },
    "Affaire_20240003" = @{
        "__LIENS_ROMPUS" = @(),
        "__LIENS_EXTERIEURS" = @(),
        "AFFAIRE_20240005" = @(
            @{ Address = "D:\...\vers_inconnu.lnk"; Type = "AFFAIRE_UNKNOWN"; LinkedPath = "D:\...\..." }
        )
    },
    "Affaire_20240099" = @{
        "__LIENS_ROMPUS" = @(),
        "__LIENS_EXTERIEURS" = @()
    }
}
```

---

## Fichiers CSV générés

### RecapLink.csv

```csv
;__LIENS_ROMPUS;__LIENS_EXTERIEURS;Affaire_20240001;Affaire_20240002;AFFAIRE_20240005
Affaire_20240001;1;1;0;1;0
Affaire_20240002;0;0;1;0;0
Affaire_20240003;0;0;0;0;1
Affaire_20240099;0;0;0;0;0
```

**Lecture** :
- **Ligne 1 (Affaire_20240001)** :
  - 1 lien rompu
  - 1 lien extérieur
  - 0 self-link
  - 1 lien vers Affaire_20240002
  - 0 lien vers AFFAIRE_20240005

- **Ligne 3 (Affaire_20240003)** :
  - 0 lien rompu
  - 0 lien extérieur
  - 0 lien vers Affaire_20240001
  - 0 lien vers Affaire_20240002
  - 1 lien vers AFFAIRE_20240005 (affaire non enregistrée)

### ListeLink.csv

```csv
X;Y;Affaire_X;Affaire_Y;Type_Lien;Adresse_Lien;Chemin_Fichier_Lié
0;0;Affaire_20240001;__LIENS_ROMPUS;BROKEN;D:\W\...\lien_rompu.lnk;D:\archive_ancienne\fichier.pdf
0;1;Affaire_20240001;__LIENS_EXTERIEURS;EXTERNAL;D:\W\...\lien_externe.lnk;C:\Shared\Policies\guideline.docx
0;3;Affaire_20240001;Affaire_20240002;AFFAIRE;D:\W\...\lien_valide.lnk;D:\W\...\accord.pdf
1;3;Affaire_20240002;Affaire_20240001;AFFAIRE;D:\W\...\retour_vers_1.lnk;D:\W\...\...
2;4;Affaire_20240003;AFFAIRE_20240005;AFFAIRE_UNKNOWN;D:\W\...\vers_inconnu.lnk;D:\W\...\...
```

**Colonnes** :
- `X, Y` : Coordonnées dans la matrice
- `Type_Lien` : Type de lien (BROKEN, EXTERNAL, AFFAIRE, AFFAIRE_UNKNOWN)
- `Affaire_X, Y` : Noms explicites

---

## Types de liens

| Type | Signification | Exemple |
|------|---------------|---------|
| `BROKEN` | Cible n'existe pas | Lien vers dossier supprimé |
| `EXTERNAL` | Cible existe mais pas d'affaire 20XXXXXXX | Lien vers dossier partagé |
| `AFFAIRE` | Affaire trouvée et enregistrée | Lien vers Affaire_20240002 |
| `AFFAIRE_UNKNOWN` | Numéro affaire trouvé, affaire non enregistrée | Lien vers AFFAIRE_20240005 |

---

## Utilité de cette structure

### Détection des anomalies
- **Liens rompus** : Identifier les raccourcis cassés à corriger
- **Liens externes** : Identifier les dépendances en dehors du serveur Iveco
- **Affaires inconnues** : Identifier des affaires qui n'existent pas localement

### Analyse de connectivité
- Voir quelles affaires pointent vers des ressources externes
- Identifier les dépendances cachées
- Détecter les erreurs de configuration de liens

### Maintenance
- Corriger les liens rompus
- Documenter les dépendances externes
- Mettre à jour les références à des affaires externes

---

## Nouvelle fonction : Classify-Link

```powershell
function Classify-Link {
    param(
        [string]$TargetPath,
        [hashtable]$AffairesDict
    )
    # Retourne @{ Type = "BROKEN|EXTERNAL|AFFAIRE|AFFAIRE_UNKNOWN"; Value = "nom ou numéro" }
}
```

**Logique** :
1. Vérifier si cible existe
2. Si oui, chercher numéro 20XXXXXXX
3. Si trouvé, vérifier si affaire existe
4. Classer en conséquence

---

## Nouvelle fonction : Extract-AffaireNumber

```powershell
function Extract-AffaireNumber {
    param([string]$Path)
    # Cherche et retourne 20\d{7} (9 chiffres)
    # Exemple : "D:\W\Iveco\serveur\Affaire_20240005\docs\..." → "20240005"
}
```

---

## Avantages de cette approche

✅ **Flexibilité** : Affaires cibles créées dynamiquement  
✅ **Robustesse** : Gère les liens cassés et externes  
✅ **Visibilité** : Type de lien explicite dans les CSV  
✅ **Maintenance** : Facile d'identifier les problèmes  
✅ **Extensibilité** : Facile d'ajouter d'autres types  

---

## Points d'attention

⚠️ **AFFAIRE_UNKNOWN**
- Créée si pattern 20XXXXXXX trouvé mais affaire n'existe pas
- Peut indiquer une affaire supprimée ou mal enregistrée
- À investiguer lors de la vérification des données

⚠️ **__LIENS_ROMPUS**
- Les raccourcis cassés ne sont pas lus (cible inaccessible)
- Doivent être vérifiés et corrigés

⚠️ **Ordre des colonnes**
- Réserves d'abord (__LIENS_ROMPUS, __LIENS_EXTERIEURS)
- Puis affaires en ordre alphabétique
- Important pour la cohérence entre exécutions

---

## Exemple de cas d'usage

### Scénario : Audit des dépendances

1. **Exécuter le script**
   ```
   .\RUN.ps1
   ```

2. **Analyser RecapLink.csv**
   - Colonnes __LIENS_ROMPUS : Combien d'affaires ont des liens cassés ?
   - Colonnes __LIENS_EXTERIEURS : Dépendances externes identifiées ?

3. **Analyser ListeLink.csv**
   - Filtrer sur Type_Lien = "BROKEN" : Quels liens cassés corriger ?
   - Filtrer sur Type_Lien = "EXTERNAL" : Quels dossiers partagés ?
   - Filtrer sur Type_Lien = "AFFAIRE_UNKNOWN" : Affaires manquantes ?

4. **Actions correctives**
   - Réparer les liens cassés
   - Documenter les dépendances externes
   - Enregistrer les affaires manquantes

---

## Logs détaillés

Le script log maintenant le type de lien trouvé :

```
[INFO] Scan de l'affaire : Affaire_20240001
[INFO]   Raccourcis trouvés dans Affaire_20240001 : 3
[WARNING]   LIEN ROMPU : Affaire_20240001 -> __LIENS_ROMPUS
[INFO]   Lien extérieur : Affaire_20240001 -> EXTERNE
[INFO]   Lien trouvé : Affaire_20240001 -> Affaire_20240002
[INFO] Scan de l'affaire : Affaire_20240003
[INFO]   Raccourcis trouvés dans Affaire_20240003 : 1
[INFO]   Lien vers affaire non enregistrée : Affaire_20240003 -> AFFAIRE_20240005
```

---

## Statistiques

À la fin de l'exécution :

```
[INFO] Affaires source : 45
[INFO] Affaires cible : 12
```

**Affaires source** : Affaires trouvées localement  
**Affaires cible** : Affaires trouvées dans les liens (y compris inconnues)

