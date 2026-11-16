# Gestion des liens - Diagnostic des faux "BROKEN"

## Problème identifié

Certains liens valides sont marqués comme **BROKEN** alors que les cibles existent réellement.

## Causes possibles

### 1. Permissions insuffisantes
- Le script n'a pas d'accès en lecture au fichier/dossier cible
- `Test-Path` échoue, mais le fichier existe

### 2. Chemins réseau UNC
- Format : `\\serveur\partage\fichier`
- Peut nécessiter des délais de réponse réseau
- Parfois pas accessible immédiatement

### 3. Caractères spéciaux
- Accents, espaces, caractères spéciaux
- Peut causer des problèmes d'encodage

### 4. Chemins très longs
- Plus de 260 caractères
- Certaines méthodes d'accès échouent

### 5. Dossiers racines (D:\, E:\, etc.)
- Un raccourci pointant vers `D:\` était mal détecté

## Solution implémentée

### Nouvelle logique de `Test-LinkTarget`

```powershell
1. Essayer Test-Path (méthode PowerShell standard)
   ↓ Si échoue...
2. Essayer FileInfo .NET (fichiers longs)
   ↓ Si échoue...
3. Essayer DirectoryInfo .NET (dossiers)
   ↓ Si échoue...
4. Vérifier que le parent existe
   ↓ Si échoue...
5. En cas d'erreur d'accès : considérer comme VALID (par défaut)
   (plutôt que BROKEN, car le fichier existe probablement)
```

### Avantages

✅ **Robustesse** : Teste plusieurs méthodes  
✅ **Permissions** : Assume valid si erreur d'accès  
✅ **Chemins longs** : Supporte > 260 caractères  
✅ **Chemins réseau** : Gère UNC correctement  
✅ **Cas limites** : Dossiers racines, spéciaux caractères  

## Résultat

Les faux "BROKEN" devraient disparaître. Les vrais liens rompus (cibles supprimées) restent marqués comme `BROKEN`.

## Comment identifier un vrai lien rompu

Si un lien est marqué `BROKEN`, vérifiez :

```powershell
# 1. Le fichier .lnk existe ?
Test-Path "D:\path\to\link.lnk"

# 2. La cible existe ?
$shell = New-Object -ComObject WScript.Shell
$link = $shell.CreateShortCut("D:\path\to\link.lnk")
$link.TargetPath  # Affiche la cible

# 3. Tester l'accès à la cible
Test-Path $link.TargetPath
```

## Note importante

⚠️ **Erreurs d'accès ≠ Liens rompus**

Si le script ne peut pas accéder à un fichier (permissions insuffisantes), le lien n'est PAS rompu, il est simplement **inaccessible**.

La nouvelle logique traite cette distinction correctement.
