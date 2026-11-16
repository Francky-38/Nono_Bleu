# Utilisation du fichier config.ps1

## Vue d'ensemble

Le fichier `config.ps1` centralise tous les paramètres de configuration du projet. Il est chargé automatiquement au démarrage.

---

## Variables disponibles

### Chemins

```powershell
$global:CONFIG_RootPath = "D:\W\Iveco\serveur"
```
**Description** : Chemin racine contenant les affaires  
**Type** : `string`  
**Modifiable** : Oui (adapter au chemin de votre serveur)  
**Exemple** : `"\\serveur\partage\Iveco\serveur"`

```powershell
$global:CONFIG_OutputDir = "d:\W\Iveco\LinkMarches\output"
```
**Description** : Dossier de destination des fichiers CSV  
**Type** : `string`  
**Modifiable** : Oui  
**Exemple** : `"D:\resultats\LinkMarches"`

```powershell
$global:CONFIG_LogFile = "d:\W\Iveco\LinkMarches\logs\execution.log"
```
**Description** : Fichier journal de l'exécution  
**Type** : `string`  
**Modifiable** : Oui  

### Fichiers de sortie

```powershell
$global:CONFIG_CsvRecap = "RecapLink.csv"
$global:CONFIG_CsvDetail = "ListeLink.csv"
```
**Description** : Noms des fichiers CSV générés  
**Type** : `string`  
**Modifiable** : Oui (si vous voulez renommer les fichiers)  

### Options de scan

```powershell
$global:CONFIG_IncludeExtensions = @("*.lnk")
```
**Description** : Extensions de fichier à scanner  
**Type** : `array`  
**Modifiable** : Oui  
**Exemples** :
```powershell
@("*.lnk")                    # Seulement les raccourcis
@("*.lnk", "*.url")           # Raccourcis et fichiers URL
@("*.lnk", "*.url", "*.txt")  # Étendre à d'autres formats
```

```powershell
$global:CONFIG_RecurseSubfolders = $true
```
**Description** : Explorer tous les sous-dossiers  
**Type** : `bool`  
**Modifiable** : Oui  
**Valeurs** : `$true` (défaut) ou `$false`

### Format de sortie

```powershell
$global:CONFIG_Encoding = "UTF-8"
```
**Description** : Encodage des fichiers CSV  
**Type** : `string`  
**Modifiable** : Oui  
**Options** :
- `"UTF-8"` (défaut, compatible Excel)
- `"UTF-16"`
- `"ASCII"`
- `"Default"`

```powershell
$global:CONFIG_Delimiter = ";"
```
**Description** : Caractère séparateur des colonnes CSV  
**Type** : `string`  
**Modifiable** : Oui  
**Options** :
- `";"` (défaut, Excel français)
- `","` (Excel anglais)
- `TAB` (tabulation)

---

## Comment modifier la configuration

### Méthode 1 : Éditer config.ps1 (recommandé)

1. Ouvrir `config.ps1` dans un éditeur
2. Modifier les valeurs :
   ```powershell
   $global:CONFIG_RootPath = "\\serveur\partage\Iveco\serveur"
   $global:CONFIG_OutputDir = "D:\mes_resultats"
   ```
3. Sauvegarder
4. Relancer le script

### Méthode 2 : Paramètres de RUN.ps1 (surcharge temporaire)

```powershell
# Utiliser un chemin différent sans modifier config.ps1
.\RUN.ps1 -RootPath "D:\autre\serveur" -OutputDir "D:\autre\output"
```

**Note** : Les paramètres de ligne de commande surpassent les valeurs de config.ps1

### Méthode 3 : Modification directe en PowerShell (session temporaire)

```powershell
# Avant de lancer le script
$global:CONFIG_RootPath = "D:\test"
$global:CONFIG_Delimiter = ","
& .\RUN.ps1
```

---

## Flux de chargement

```
RUN.ps1
  ├─ Charge config.ps1
  ├─ Utilise les variables CONFIG_*
  └─ Lance Collect-Links.ps1
     ├─ Vérifie si CONFIG_* déjà chargé
     ├─ Sinon, charge config.ps1
     └─ Utilise CONFIG_Encoding et CONFIG_Delimiter
```

---

## Affichage de la configuration

Au démarrage, le script affiche :

```
[INFO] Chargement de la configuration...
[CONFIG] Configuration chargée depuis config.ps1

========== PARAMÈTRES ==========
Chemin racine    : D:\W\Iveco\serveur
Dossier output   : d:\W\Iveco\LinkMarches\output
Mode verbose     : True
Encodage         : UTF-8
Délimiteur       : ;
================================
```

---

## Cas d'usage courants

### Serveur réseau (chemin UNC)

```powershell
$global:CONFIG_RootPath = "\\serveur_iveco\donnees\Iveco\serveur"
$global:CONFIG_OutputDir = "D:\sync_locale\output"
```

### Excel anglais (séparateur virgule)

```powershell
$global:CONFIG_Delimiter = ","
$global:CONFIG_Encoding = "UTF-8"  # Excel 2016+ lit UTF-8
```

### Encodage spécifique (Excel ancien)

```powershell
$global:CONFIG_Encoding = "Default"  # Utilise l'encodage système
```

### Noms de fichiers personnalisés

```powershell
$global:CONFIG_CsvRecap = "Matrice_Affaires.csv"
$global:CONFIG_CsvDetail = "Detail_Tous_Liens.csv"
```

---

## Dépannage

### "Configuration non trouvée"
→ Vérifier que `config.ps1` existe dans le même dossier que `RUN.ps1`

### Les modifications ne sont pas prises en compte
→ Fermer le PowerShell et le relancer (variables globales sont en mémoire)

### Erreur d'encodage dans Excel
→ Vérifier que l'encodage est supporté par votre version d'Excel
→ Essayer `UTF-8` ou `Default`

---

## Bonnes pratiques

✅ **À faire :**
- Sauvegarder une copie de `config.ps1` avant de le modifier
- Ajouter des commentaires pour les modifications custom
- Valider les chemins avant de lancer (utiliser `Test-Path`)

❌ **À éviter :**
- Ne pas supprimer les variables (le script en a besoin)
- Ne pas utiliser de caractères spéciaux dans les délimiteurs
- Ne pas oublier les guillemets autour des chemins avec espaces
