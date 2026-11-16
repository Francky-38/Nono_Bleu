# Projet LinkMarches

**Cartographier automatiquement les liens entre affaires dans l'arborescence serveur Iveco.**

## Vue d'ensemble

Ce projet a pour objectif de créer une **base de données 3D des liens** existants entre les affaires stockées dans "D:\W\Iveco\serveur". 

### Le problème
- Arborescence complexe avec plusieurs niveaux
- Liens entre affaires sous forme de raccourcis (.lnk)
- Nécessité de comprendre les dépendances entre affaires

### La solution
1. **Script PowerShell** : Scanner automatique des liens
2. **Fichiers CSV** : Export structuré en deux perspectives
3. **VBA Excel** : Mise en forme pour analyse visuelle

---

## Étapes du projet

### ✅ Étape 1 : Script PowerShell (EN COURS)

**Fichier** : `Collect-Links.ps1`

**Fonction** : 
- Scanner l'arborescence complète de "D:\W\Iveco\serveur"
- Identifier les affaires (dossiers contenant "20XXXXXXX")
- Trouver tous les raccourcis .lnk
- Détecter les liens inter-affaires
- Construire une base de données 3D
- Exporter en CSV

**Sortie** : 
- `RecapLink.csv` : Matrice 2D des relations
- `ListeLink.csv` : Détail de chaque lien
- `execution.log` : Journal d'exécution

### 📋 Étape 2 : VBA Excel (À VENIR)

**Fichier** : `Format-Links.xlsm`

**Fonction** : 
- Importer les CSV générés
- Formater pour visualisation
- Créer des graphiques de dépendances
- Analyser les chaînes de liens

---

## Fichiers générés

### RecapLink.csv
Matrice de relation affaires-affaires

```
;Affaire_20240001;Affaire_20240002;Affaire_20240003
Affaire_20240001;0;2;1
Affaire_20240002;1;0;0
Affaire_20240003;0;0;0
```

**Format** :
- Lignes = affaires sources (contiennent les liens)
- Colonnes = affaires cibles (vers lesquelles pointent les liens)
- Valeurs = nombre de liens directs
- Diagonale = 0 (pas d'auto-liens)

### ListeLink.csv
Détail complet de chaque lien

```
X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié
0;1;Affaire_20240001;Affaire_20240002;D:\...\lien.lnk;D:\...\target
```

**Colonnes** :
- `X, Y` : Coordonnées dans la matrice
- `Affaire_X, Y` : Noms explicites
- `Adresse_Lien` : Chemin du fichier .lnk source
- `Chemin_Fichier_Lié` : Cible du raccourci

---

## Structure du projet

```
d:\W\Iveco\LinkMarches\
├── README.md                    (Ce fichier - Vue d'ensemble)
├── SETUP.md                     (Guide de démarrage)
├── STRUCTURE.md                 (Structure des données - exemples)
├── FONCTIONS.md                 (Documentations techniques)
│
├── Collect-Links.ps1            (Script principal)
├── config.ps1                   (Configuration)
├── RUN.ps1                      (Lanceur)
│
├── output/                      (Fichiers générés)
│   ├── RecapLink.csv
│   └── ListeLink.csv
│
└── logs/                        (Fichiers de log)
    └── execution.log
```

---

## Démarrage rapide

### 1. Lancer le script
```powershell
cd "d:\W\Iveco\LinkMarches"
.\RUN.ps1
```

### 2. Consulter les résultats
```
output/RecapLink.csv    → Matrice des relations
output/ListeLink.csv    → Détail des liens
logs/execution.log      → Journal d'exécution
```

### 3. Analyser les données
- Ouvrir dans Excel pour visualisation
- Identifier les affaires fortement liées
- Préparer l'étape VBA

---

## Documentation

| Document | Contenu |
|----------|---------|
| **SETUP.md** | Installation, lancement, résultats attendus, dépannage |
| **STRUCTURE.md** | Exemples de structures, cas d'usage |
| **FONCTIONS.md** | Détail technique de chaque fonction PowerShell |
| **README.md** | Ce fichier - Vue d'ensemble générale |

---

## Caractéristiques techniques

- **Langage** : PowerShell 5.0+
- **Affaires** : Identifiées par pattern `20\d{7}` (9 chiffres commençant par 20)
- **Liens** : Raccourcis Windows (.lnk)
- **Profondeur** : Récursion complète dans tous les sous-dossiers
- **Output** : UTF-8 CSV avec délimiteur `;`
- **Logging** : Console + fichier `execution.log`

---

## Prochaines étapes

1. ✅ **Exécution du script PowerShell**
2. ✅ **Vérification des CSV générés**
3. 📋 **Création du fichier VBA Excel**
4. 📋 **Mise en forme et analyse**
5. 📋 **Documentation des résultats**

---

## Support

En cas de problème :
1. Vérifier `logs/execution.log`
2. Consulter la section "Dépannage" dans `SETUP.md`
3. Vérifier les permissions d'accès aux dossiers
4. Vérifier que les affaires contiennent "20XXXXXXX"
