# Amélioration - Détection stricte des liens rompus

## Problèmes identifiés

### 1. Faux BROKEN : Fichiers avec caractères spéciaux
**Cas :** `202500201_5803602712.png` existe mais marqué BROKEN
**Raison :** Accès au fichier échoue (permissions, caractères spéciaux)
**Solution :** Être plus tolérant si le parent existe

### 2. Faux EXTERNAL : Extensions manquantes
**Cas :** Lien vers `REPERTOIRE FRACEX.xls` mais seul `REPERTOIRE FRACEX.xlsm` existe
**Raison :** L'ancienne logique trouvait le parent et supposait valide
**Solution :** Vérifier l'existence EXACTE du fichier

## Nouvelle logique de `Test-LinkTarget`

```
1. Essayer Test-Path -LiteralPath (précis, caractères spéciaux)
   ├─ Si true → VALIDE ✓
   └─ Si false → continuer
   
2. Essayer FileInfo .NET (fichiers longs)
   ├─ Si exists → VALIDE ✓
   └─ Si false → continuer
   
3. Essayer DirectoryInfo .NET (dossiers)
   ├─ Si exists → VALIDE ✓
   └─ Si false → continuer
   
4. Vérifier le parent + chercher fichiers similaires
   ├─ Si parent n'existe pas → ROMPU ✗
   ├─ Si fichier trouvé avec extension différente → ROMPU ✗ (stricte)
   ├─ Si aucun fichier trouvé → ROMPU ✗
   └─ Sinon : continuer
   
5. Résultat par défaut → ROMPU ✗
```

## Comparaison avant/après

### Cas 1 : PNG avec caractères spéciaux
```
Avant : BROKEN (erreur d'accès → false)
Après : VALIDE (Test-Path -LiteralPath trouve le fichier)
```

### Cas 2 : Extension manquante
```
Avant : EXTERNAL (parent existe → true)
Après : BROKEN (fichier .xls exact n'existe pas)
```

### Cas 3 : Extension différente détectée
```
Avant : EXTERNAL (parent existe → true)
Après : BROKEN avec log :
         "Attention : fichier similar trouvé (extension différente)"
         "Cherché : REPERTOIRE FRACEX.xls"
         "Trouvé : REPERTOIRE FRACEX.xlsm"
```

## Bénéfices

✅ **Plus strict** : Exige l'extension exacte  
✅ **Plus robuste** : Gère caractères spéciaux  
✅ **Diagnostique** : Log les extensions manquantes  
✅ **Moins de faux positifs** : BROKEN vs EXTERNAL distinction claire  

## Logging amélioré

Quand une extension différente est trouvée :
```
[WARNING] Attention : fichier similar trouvé (extension différente)
[WARNING] Cherché : X:\...\REPERTOIRE FRACEX.xls
[WARNING] Trouvé : X:\...\REPERTOIRE FRACEX.xlsm
```

Cela vous permet d'identifier rapidement les fichiers avec la mauvaise extension.

## Résultat attendu

Avec ces changements :
- ✅ PNG accessible → AFFAIRE (pas BROKEN)
- ✅ Extension .xls manquante → BROKEN (pas EXTERNAL)
- ✅ Les vraies extensions cassées sont loggées pour correction
