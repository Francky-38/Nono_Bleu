# cleaner_export

Application PowerShell pour nettoyer un fichier Excel (.xlsx) à 20 colonnes.

**Prérequis :** aucun (lecture/écriture OpenXML en mémoire, sans Excel COM).

## Pipeline (performance)

1. Chargement du `.xlsx` **en mémoire** (lecture binaire unique)
2. Extraction de la 1re feuille (OpenXML)
3. Traitement en mémoire
4. Écriture du `.xlsx` résultat

## Problème traité

Parfois, une ligne apparaît en double : les **19 premières colonnes** sont identiques, mais la **20e colonne** diffère. Dans ce cas, l'une des deux lignes a la 20e colonne **vide** — c'est cette ligne qui doit être supprimée.

## Interface graphique

Double-cliquez sur `Launch-Gui.bat` ou lancez :

```powershell
.\Show-CsvDedupGui.ps1
```

L'interface permet de :
- sélectionner le fichier Excel source (1re feuille)
- choisir entre remplacer le fichier (avec sauvegarde `.bak`) ou créer un nouveau fichier
- prévisualiser les lignes à supprimer
- lancer le traitement et consulter le journal

## Utilisation en ligne de commande

```powershell
# Aperçu sans modification
.\Remove-CsvDuplicateBlankLines.ps1 -InputPath "C:\chemin\vers\fichier.xlsx" -WhatIf

# Nettoyage avec remplacement du fichier (sauvegarde .bak automatique)
.\Remove-CsvDuplicateBlankLines.ps1 -InputPath "C:\chemin\vers\fichier.xlsx"

# Écrire dans un nouveau fichier
.\Remove-CsvDuplicateBlankLines.ps1 -InputPath "export.xlsx" -OutputPath "export_clean.xlsx"
```

## Paramètres

| Paramètre | Description | Défaut |
|-----------|-------------|--------|
| `InputPath` | Fichier Excel source (obligatoire) | — |
| `OutputPath` | Fichier de sortie | Remplace la source |
| `HasHeader` | Première ligne = en-tête (conservée) | Activé |
| `WhatIf` | Affiche les suppressions sans écrire | — |

## Comportement

- La **première feuille** du classeur est traitée.
- Formats supportés : **.xlsx / .xlsm** (pas les anciens .xls).
- La **première ligne (en-tête)** est toujours conservée et exclue du traitement.
- Les lignes sont regroupées par leurs **19 premières colonnes**.
- Si un groupe contient plusieurs lignes et qu'au moins une a la 20e colonne remplie, **toutes les lignes avec la 20e colonne vide** du groupe sont supprimées.
- Les doublons où **aucune** ou **toutes** les 20e colonnes sont vides ne sont pas modifiés (avertissement).
