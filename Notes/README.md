# Notes NONO

Petite application de prise de notes : une liste de points.

## Lancement

Un clic sur le logo carnet d'IHM_NONO, entre le bouton **Configuration profils** et le logo Lunette, ouvre `Notes\Show-NotesGui.ps1` (logo : `IHM_NONO\IconNotes.png`, detoure).

Il n'y a qu'une seule instance : relancer ramene la fenetre existante. Quand IHM_NONO se ferme, Notes se ferme aussi (`-ParentPid`).

## Utilisation

- Saisir un point dans la zone du haut puis **Ajouter** (ou Entree) : il s'ajoute en bas de la liste avec la date et l'heure.
- **Modifier** (ou double-clic, ou Entree sur la ligne) : le texte revient dans la zone de saisie ; Entree ou **Enregistrer** valide, Echap annule.
- **Supprimer** (ou touche Suppr) : suppression apres confirmation.
- **Monter** / **Descendre** : change l'ordre des points.

## Donnees

Les points sont enregistres a chaque changement dans `_DATA\notes_nono.json`, au format `{ "Points": [ { "Date": "jj/mm/aaaa hh:mm", "Texte": "..." } ] }`, et relus au lancement. Si le fichier est illisible, il est conserve sous `notes_nono.json.illisible-<horodatage>` et la liste repart vide.