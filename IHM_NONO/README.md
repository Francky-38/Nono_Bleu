# IHM_NONO

Interface globale de lancement des outils **Nono_bleu**.

## Lancement

```bat
Launch-Gui.bat
```

ou depuis la racine `Nono_bleu` :

```bat
_IHM_NONO.bat
```

## Outils (ordre d'affichage)

1. Configuration profils (`Show-ConfigProfileGui`)
2. Drainer
3. Suivi commandes
4. boost_export *(groupe Préparation_export)*
5. compare_export *(groupe Préparation_export)*
6. Manip PP — `Maj_maquette` et `Pré_compo` cote a cote. Pré_compo construit des PPTX (base RefServeur + export CSV + critere du dossier)
7. DataDoc — onglets **EG** / **NG** / **Local** (couleurs `FormBackColor` de `_CONFIG\datadoc_*.ps1`) : Search LiveText, Search References (Compare Ref SOP EG / NG / Local se trouvent dans l'application de test, onglet "Compare Ref SOP")
8. Histo_PP, Mes_AHK et Maj_Plani — en bas, cote a cote, sans titre de groupe. Histo_PP journalise le presse-papiers (`_DATA\EXPORTS\HistoPP.csv`, bouton or = en cours). Mes_AHK lance `MyAutoHK\Mes_AHK.ahk` (AutoHotkey v2 requis) ; le bouton passe en or au premier clic et y reste jusqu'a la fermeture de l'IHM, tout en relancant le script a chaque clic. Maj_Plani fait de meme : il genere `Plani_prod.html` a l'emplacement `OutputPath` de `_CONFIG\plani_prod.ps1` (variantes Maison / Iveco, chemin absolu possible hors du projet), a partir de `_DATA`. Le bouton ouvre `Plani_prod\Maj_Plani_IHM.ps1` (fenetre et journal) ; les operations sont dans `Plani_prod\Maj_Plani.ps1`, script brut utilisable seul en console. L'icone `IconPlani.png`, dans le dossier IHM_NONO, est a droite de Maj_Plani et ouvre ce fichier.

Chaque bouton ouvre l'outil dans un processus séparé ; le lanceur reste ouvert.
Si AutoHotkey n'est pas installé, Mes_AHK affiche un message d'avertissement.

## Version

Le titre de la fenêtre lit le dernier numéro de `Nono_bleu\Versions.txt` (ex. `IHM-NONO -V07`).
Ajouter une ligne `Vxx - description` en bas du fichier pour tracer une évolution.
