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

## Profil de configuration au lancement

Au lancement, l'IHM lit `_CONFIG\profils_utilisateurs.ps1` (nom d'utilisateur Windows -> profil `Maison` ou `Iveco`). Pour `francky` : `_nono_bleu.ps1` doit etre identique a `_nono_bleu - Maison.ps1` ; pour `F88109A` : identique a `_nono_bleu - Iveco.ps1`. Si ce n'est pas le cas, la Configuration est lancee en arriere plan, sans fenetre (`Show-ConfigProfileGui.ps1 -Profile <profil>`), ce qui met a jour tous les fichiers `_CONFIG` sans suffixe. Un autre utilisateur n'est pas controle. Un message n'apparait que si la mise a jour echoue.

## Outils (ordre d'affichage)

1. Configuration profils (`Show-ConfigProfileGui`), suivi du logo carnet `IconNotes.png` (ouvre **Notes NONO**, `Notes\Show-NotesGui.ps1`, voir son README : liste de points enregistres dans `_DATA\notes_nono.json`), du logo lunettes (`Lunette\lunette-fond-transparent.png`) puis du logo `IconPlanif.png` (calendrier et sablier). Un clic sur les lunettes ouvre **Lunette** (`Lunette\Show-LunetteGui.ps1`, voir son README) : rappel visuel, une seule instance, fermee avec l'IHM. Un clic sur le calendrier ouvre le **Planificateur** (Planificateur\Show-PlanificateurGui.ps1, voir son README), lance aussi reduit au demarrage de l'IHM et ferme avec elle ; il execute Drainer Commandes a 7h30 et Maj_Plani a 8h00 et 14h00, sans le Planificateur de taches Windows
2. Drainer
3. Suivi commandes
4. boost_export *(groupe Préparation_export)*
5. compare_export *(groupe Préparation_export)*
6. Manip PP — `Maj_maquette` et `Pré_compo` cote a cote. Pré_compo construit des PPTX (base RefServeur + export CSV + critere du dossier)
7. DataDoc — onglets **EG** / **NG** / **Local** (couleurs `FormBackColor` de `_CONFIG\datadoc_*.ps1`) : Search LiveText, Search References (Compare Ref SOP EG / NG / Local se trouvent dans l'application de test, onglet "Compare Ref SOP")
8. Histo_PP, Mes_AHK et Maj_Plani — en bas, cote a cote, sans titre de groupe. Histo_PP journalise le presse-papiers (`_DATA\EXPORTS\HistoPP.csv`, bouton or = en cours). Mes_AHK lance `MyAutoHK\Mes_AHK.ahk` (AutoHotkey v2 requis) ; le bouton passe en or au premier clic et y reste jusqu'a la fermeture de l'IHM, tout en relancant le script a chaque clic. Maj_Plani fait de meme : il genere `Plani_prod.html` a l'emplacement `OutputPath` de `_CONFIG\plani_prod.ps1` (variantes Maison / Iveco, chemin absolu possible hors du projet), a partir de `_DATA`. Le bouton ouvre `Plani_prod\Maj_Plani_IHM.ps1` (fenetre et journal) : on y regle la periode des SOP (Entree EL de J - n a J + m, enregistree dans `SopDepuisJ` / `SopJusquaJ` de `_CONFIG\plani_prod.ps1` et de la variante du profil actif seulement), et une case 3D (decochée par défaut, `Vue3D` dans le même profil) qui ajoute dans l'onglet Pilot et les onglets de ligne (EL0, NG0, EG0) une vue Three.js du bus : rotation à la souris, clic sur une porte pour l'ouvrir ou la fermer), puis on clique sur « Construire Plani_prod » ; lance par le Planificateur (`-AutoClose`), la construction demarre seule avec les valeurs de _CONFIG ; l'icone Plani_prod a droite de Construire ferme la fenetre et ouvre Plani_prod.html ; les operations sont dans `Plani_prod\Maj_Plani.ps1`, script brut utilisable seul en console. L'icone `IconPlani.png`, dans le dossier IHM_NONO, est a droite de Maj_Plani et ouvre ce fichier.

Chaque bouton ouvre l'outil dans un processus séparé ; le lanceur reste ouvert.
Si AutoHotkey n'est pas installé, Mes_AHK affiche un message d'avertissement.

## Version

Le titre de la fenêtre lit le plus grand numéro de `Nono_bleu\Versions.txt` (fichier écrit de la version la plus récente à la plus ancienne : la dernière modification est en première ligne) (ex. `IHM-NONO -V07`).
Ajouter une ligne `Vxx - description` en bas du fichier pour tracer une évolution.
