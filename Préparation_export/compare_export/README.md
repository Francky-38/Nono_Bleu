# compare_export

Application PowerShell portable pour comparer deux versions d'une nomenclature (V1 et V2) au format **Excel (.xlsx)** et produire un fichier de sortie basé sur la V2.

**Prérequis :** aucun (lecture/écriture OpenXML en mémoire, sans Excel COM).

## Pipeline (performance)

1. Chargement des `.xlsx` V1 et V2 **en mémoire**
2. Comparaison **en mémoire**
3. Écriture du `.xlsx` résultat

La fusion de deux fichiers et le **Clean-Fic** sont faits en amont par **boost_export**. L’IHM compare un fichier V1 et un fichier V2.

La case **archive** (logo classeurs, à droite de Fichier V1, décochée par défaut) permet de fournir un V1 au format **`.csv`**. Décochée : V1 est un fichier Excel, comme aujourd’hui.

Le CSV n’a pas le même arrangement de colonnes. Le mapping est dans `_CONFIG\compare.ps1` :

- **ArchiveKeyMap** : unicité `+1` / `-1` (couples Excel / CSV). `Match = $false` : recopié (ex. `-1` col. 13 ← CSV 16) mais **hors** unicité
- **ArchiveQuantityMap** : écarts de quantité (Excel 14 / CSV 17 par défaut)
- **ArchiveSectionMap** : colonne Section obligatoire (Excel 1 / CSV 5 par défaut)
- **ArchiveCsvDelimiter** : `auto` (tabulation ou `;`), ou forcer `tab` / `;`
- **ArchiveCleanStep1KeyCsv** / **ArchiveCleanDiffColumnCsv** : doublons 5,6,13,14,7,10,11,12,8 avec colonne 23 différente → 1 ligne
- **ArchiveCleanStep3KeyCsv** : après vidage col. 23, doublons 5,6,13,14,7,10,11,12,8 → 1 ligne, somme col. 17

Le CSV archive est lu en **UTF-8**, **UTF-16 LE/BE** (BOM) ou ANSI.

Les lignes **sans Section** sont ignorées : colonne Excel **1** dès la lecture des `.xlsx` (V1/V2), colonne CSV **5** pour l’archive. En mode archive, un Clean CSV est ensuite appliqué (col. 23 différente, vidage col. 23, somme col. 17).

## Résultat produit

Les lignes entièrement vides (colonnes 1 à 19) sont ignorées à l’import, après le mapping archive, et à l’écriture du résultat.

Le fichier de sortie contient **23 colonnes** :
- colonnes 1 à 21 : données de la V2 (ou de la V1 pour les lignes supprimées en V2), y compris 20 et 21
- la colonne **20 SecPos** est recalculée sur toutes les lignes (V1 .xlsx, V1 archive CSV, V2) : section (col. 1) + `_` + poste (col. 2) sur 2 chiffres (`8834` et `4` → `8834_04`)
- les doublons de **colonne 20 différente** (mêmes colonnes 1, 2, 3, 4, 5, 7, 9, 10, 12) sont réduits à une ligne sur V1 .xlsx et V2, comme l'étape 1 du Clean-Fic de boost_export (V1 non passé par boost_export). boost_export garde ces opérations.
- colonne 22 : **PM**
- colonne 23 : **Qt1**

## Colonne PM

| Valeur | Signification |
|--------|---------------|
| *(vide)* | Ligne identique entre V1 et V2 |
| `+1` | Ligne présente en V2 mais absente en V1 |
| `-1` | Ligne présente en V1 mais absente en V2 |

## Colonne Qt1

- Vide si les quantités de la **colonne 14** sont identiques entre V1 et V2 (texte identique, ou nombres égaux avec `.` ou `,`)
- Contient la **quantité V1** (colonne 14) uniquement si elle diffère de la quantité V2
- Vide pour les lignes `+1` et `-1`
- En mode archive, la quantité V1 vient de la **colonne 17 du CSV**, projetée en colonne 14 (`ArchiveQuantityMap`)

## Fichiers source

Chaque fichier d'entrée (.xlsx, **1re feuille**) comporte **21 colonnes** lues :
- colonnes 1 à 19 : données nomenclature
- colonne **14** : quantité (utilisée pour Qt1)
- colonnes **20** et **21** : conservées en sortie (lien / complément boost)

L’interface compare **un fichier V1** et **un fichier V2**. Pour concaténer deux fichiers, utiliser **boost_export** avant.

## Critères de comparaison

Deux lignes sont considérées identiques si les colonnes **1, 2, 3, 4, 5, 7, 9, 11 et 12** sont égales. Les valeurs **numériques** (CSV archive ou Excel) sont comparées comme des nombres : `4`, `4,0`, `4.0` et `04` sont la même clé. Le texte non numérique reste comparé tel quel.

En mode archive, l’unicité `+1` / `-1` utilise les colonnes Excel **1, 2, 3, 4, 5, 7, 9 et 12** (CSV 5, 6, 13, 14, 7, 10, 11 et 8). L’Opé codifiée (**10/12**) et la paire **13/16** sont recopiées sur les `-1` mais n’entrent pas dans la clé.

## Tri final

Le résultat est trié par les colonnes **1, 2, 3, 4, 5 et 11**.

## Interface graphique

```powershell
.\Show-NomenclatureCompareGui.ps1
```

Ou double-clic sur `Launch-Gui.bat`.

## Ligne de commande

```powershell
.\Compare-Nomenclature.ps1 -V1Path "v1.xlsx" -V2Path "v2.xlsx" -OutputPath "resultat.xlsx"

.\Compare-Nomenclature.ps1 -V1Path "v1a.xlsx","v1b.xlsx" -V2Path "v2a.xlsx","v2b.xlsx" -OutputPath "resultat.xlsx"
```

Paramètres : `-HasHeader`, `-WhatIf`, `-V1Archive` (V1 est un `.csv` archive ; mapping `_CONFIG\compare.ps1`).

Le Clean-Fic n’est plus proposé dans l’IHM : il est déjà appliqué par **boost_export**. La ligne de commande conserve `-CleanFic` si besoin.
