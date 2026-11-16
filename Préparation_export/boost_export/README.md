# boost_export

Génère un fichier d'export à partir d'un ou deux fichiers **V1**. La colonne 21 est remplie depuis `_DATA\SOPT.zip` (plus de fichiers SOP Excel).

**Prérequis :** aucun (lecture/écriture OpenXML en mémoire, sans Excel COM).

## Pipeline

1. Concaténation éventuelle de **V1** et **V1 (2)**
2. **Clean-Fic** éventuel, dans cet ordre :
   1. doublons sur les colonnes **1, 2, 3, 4, 5, 7, 9, 10, 12** avec une **colonne 20 différente** : une seule ligne conservée (valeur col. 20 indifférente)
   2. **vidage** de la colonne 20
   3. doublons restants sur les mêmes colonnes : une seule ligne, **somme** des quantités (colonne 14)
3. Colonne **20** remplie avec `colonne1_colonne2` (colonne 2 sur 2 chiffres : `8834` + `4` → `8834_04`)
4. Colonne **21** remplie depuis `_DATA\SOPT.zip` via le Cycle (colonne 5). Le choix d'indice utilise la **date d'application**.

## Valeur SOP (colonne 21)

Le fichier `.xlsx` stocke la forme OpenXML `HYPERLINK` (virgule). Excel français l’affiche `LIEN_HYPERTEXTE` (point-virgule). Stocker `LIEN_HYPERTEXTE` dans le XML fait réparer le fichier et perdre la formule.

Le type de fichier se lit dans le **nom de fichier du 1er paramètre** (chemin), jamais dans le texte affiché du 2e argument. Les `,` à l'intérieur des guillemets sont remplacés par des `.`.

- Pas de formule `LIEN_HYPERTEXTE` / `HYPERLINK` : cellule vide.
- Fichier autre que `.pdf` : formule ramenée en `HYPERLINK` (virgules de nom de fichier corrigées).

```
=HYPERLINK("https://ifrann01wbcp02v/Fichier/SOPT/24AHS02105_002,xlsm","24AHS02105_002,xlsm")
→
=HYPERLINK("https://ifrann01wbcp02v/Fichier/SOPT/24AHS02105_002.xlsm","24AHS02105_002.xlsm")
```

- Fichier `.pdf` : le 1er paramètre devient `https://ifrann01wbcp02v/Fichier/SOPT/` + les 13 derniers caractères du nom (sans extension), avec un `_` avant les 3 derniers, et l'extension `.pptx`.

Si la case **Compléter col. 21 via SOPT.zip** est cochée (défaut) et que la jointure SOP ne trouve rien, le Cycle (colonne 5 V1) est cherché dans `_DATA\SOPT.zip`. Pour un même SOP : la dernière version (indice le plus haut) dont la date d'application est inférieure ou égale à aujourd'hui. S'il n'y en a pas : la date future la plus proche, sinon le dernier indice, sinon la SOP sans date ni indice. Une référence suit la même règle (`5803078019` → le PPTX retenu). Formule reconstruite :

```
=HYPERLINK("https://ifrann01wbcp02v/Fichier/SOPT/25SOP05015_001.pptx","25SOP05015_001.pptx")
```

```
=HYPERLINK("https://ifrann01wbcp02v/Fichier/SOPT/Decoupage/Rep26SOP02020002/fic26SOP02020002.pdf","26SOP02020_002.pptx")
→
=HYPERLINK("https://ifrann01wbcp02v/Fichier/SOPT/26SOP02020_002.pptx","26SOP02020_002.pptx")
```

## Configuration

Fichier `_CONFIG\compil.ps1` (variantes Maison / Iveco) :

| Clé | Défaut | Signification |
|-----|--------|----------------|
| `SopIndexColumn` | 6 | Colonne d'index dans le fichier SOP |
| `SopValueColumn` | 21 | Colonne de la formule / du lien dans le fichier SOP |

L'index V1 reste la colonne **5**. La colonne **20** est reconstruite (`col1_col2`, titre `SecPos`). La sortie SOP est la colonne **21** (titre `SOP`).

## Interface

Double-clic sur `Launch-Gui.bat`, ou depuis IHM_NONO : **boost_export**.
