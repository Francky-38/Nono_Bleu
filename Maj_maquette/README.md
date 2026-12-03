# maj_maquette

Application PowerShell portable pour **remasteriser** des fichiers `.pptx` à partir d'une maquette, **sans PowerPoint**.

Le fichier PPTX est traité comme une archive ZIP : extraction, import de slides, mise à jour des relations, recompression.

## Utilisation principale

### Interface graphique

Double-clic sur `Launch-Gui.bat` ou :

```powershell
.\Show-PptxDuplicatorGui.ps1
```

L'interface demande un **dossier racine** contenant :

1. **`MAQUETTE.pptx`** — modèle (masque `Masque_mdl`, disposition `Disposition_mdl`). Si PowerPoint a renommé le masque et qu’il n’y en a qu’un, il est utilisé quand même.
2. **Des sous-dossiers** — chacun peut contenir des fichiers `.pptx`

Pour chaque fichier `.pptx` trouvé dans les sous-dossiers :

- toutes ses pages sont importées dans la maquette
- le fichier est **remplacé sur place** (même nom)
- les champs `titre` et `section` du masque sont remplis selon le nom du fichier

Structure attendue :

```
MonProjet/
  MAQUETTE.pptx
  DossierA/
    P1 Rapport.pptx
  DossierB/
    PASSERELLE Synthèse.pptx
```

### Ligne de commande (dossier)

```powershell
.\Compile-PptxFolder.ps1 -RootFolder "C:\Presentations\MonProjet"
```

### Ligne de commande (compilation manuelle)

Compilation ciblée d'un fichier de sortie à partir d'un modèle et de sources choisies :

```powershell
.\Compile-PptxSlides.ps1 `
    -TemplatePath "modele.pptx" `
    -Source1Path "partie1.pptx" -Source1Page 1 `
    -Source2Path "partie2.pptx" -Source2Page 2 `
    -Source3Path "partie3.pptx" -Source3Page 3 `
    -Source4Path "partie4.pptx" -Source4Page 1 `
    -OutputPath "P1 compile.pptx"
```

### Duplication simple (outil initial)

```powershell
.\Add-PptxSlides.ps1 -InputPath "modele.pptx" -OutputPath "modele_etendu.pptx" -AdditionalSlides 10
```

## Nom de fichier et masque

Le nom du fichier (sans `.pptx`) alimente les champs du masque :

| Format | **titre** | **section** |
|--------|-----------|-------------|
| `P1 Mon titre`, `_P2 Mon titre` ou `__P3 Mon titre` | texte après le numéro | `Poste 1`, `Poste 2`, etc. |
| `PASSERELLE` | *(vide)* | `PASSERELLE` |
| `PASSERELLE Mon texte` | `Mon texte` | `PASSERELLE` |
| `CFA` | *(vide)* | `CFA` |
| `CFA Mon texte` | `Mon texte` | `CFA` |

## Fonctionnement

1. Extraction de `MAQUETTE.pptx`
2. Suppression des slides du modèle
3. Import de toutes les pages du fichier source
4. Mise à jour des manifestes XML et des propriétés
5. Remplacement du fichier source

Le fichier est recompressé au format OpenXML (chemins `/`, `[Content_Types].xml` en tête). Les pages de notes réutilisent le masque de notes de la maquette.

## Portabilité

Copiez le dossier complet (`Launch-Gui.bat`, scripts, `lib\`) où vous voulez. PowerShell 5.1+ sous Windows suffit.
