# Pré_compo

Construit des fichiers `.pptx` dans un **sous-dossier du dossier parent** choisi, à partir :

1. d'une **base RefServeur** (`RefServeur_EG.zip` / `_NG` / `_L`)
2. d'un **export Excel** (sortie boost_export `.xlsx`, colonne `SecPos`)
3. d'un **poste de sortie** (`_DATA\postes.json`)

Les PPTX sont écrits dans `{dossier parent}\{Dossier du poste}`. `MAQUETTE.pptx` est cherchée dans le dossier parent, puis dans les dossiers au-dessus.

Filtres, dans l'ordre :

1. **Export** : lignes dont **SecPos** est une section du poste, et dont la colonne **S/HS** (colonne 4) vaut `HS` / `H`. Les pièces **S** (série) sont ignorées. La référence pièce est la colonne 12.
2. **Base RefServeur** : uniquement les fichiers dont le dossier (`Poste`) correspond au champ **Dossier** du poste.
3. **Sélection** : parmi ces fichiers, on retient les pages **hors série** qui couvrent le plus de pièces HS de l'export. Les fichiers de **même nom** (éventuellement préfixés `_`) peuvent combiner leurs pages. Une même référence n'est gardée que sur une page, autant que possible. En cas d'égalité, on garde le fichier le **plus récent** (`DateModification`).
4. **Pages série** : une fois un fichier choisi, ses pages qui ne contiennent **que** des pièces S sont aussi conservées si l'une de ces pièces figure dans l'export (filtre SecPos).

## Postes (`_DATA\postes.json`)

Chaque entrée a une ligne, un poste, ses sections, le dossier et le chemin. Le filtre RefServeur utilise le dossier.

## Critère base (dossier du poste)

| Poste | Dossier RefServeur retenu |
|-------|---------------------------|
| `8834_P08` | `008834_0002  0032 0033 0051 Poste 8 + …` |
| `8834_P12` | `008834_0006 Poste 12` |
| `8834_PASSERELLE` | `008834_ 0041 … Prepa racks + Passerelle` |

Les pages conservées sont celles dont une référence figure dans l'export. Si l'export cite le SOP (colonne `SOP`) et qu'aucune référence ne matche, toutes les pages du SOP sont prises.

## Lancement

```bat
Launch-Gui.bat
```

ou depuis l'IHM_NONO (groupe **Manip PP**).
