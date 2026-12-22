# Lunette

Rappel visuel : une paire de lunettes apparait a l'ecran a intervalle regulier.

## Lancement

Un clic sur le logo lunettes d'IHM_NONO, entre le bouton **Configuration profils** et le logo du Planificateur, ouvre `Lunette\Show-LunetteGui.ps1`.

Il n'y a qu'une seule instance : relancer ramene la fenetre existante. Quand IHM_NONO se ferme, Lunette se ferme aussi (`-ParentPid`).

## Reglages

- **Frequence** : intervalle entre deux affichages, en minutes (20 par defaut).
- **Duree apres clic** : compte a rebours avant disparition, en secondes (20 par defaut).
- **Demarrer** / **Arreter** : lance ou coupe les affichages. Arreter ferme aussi les lunettes si elles sont a l'ecran.
- **Tester** : affiche les lunettes tout de suite.

Les reglages sont enregistres dans `_DATA\lunette_etat.json` (non versionne) et relus au prochain lancement.

## Affichage

A chaque affichage, une image est choisie au hasard dans `Lunette\images\*.png`, sans reprendre deux fois de suite la meme s'il y en a au moins deux. S'il n'y a aucune image, le logo `lunette-fond-transparent.png` est utilise.

Les lunettes apparaissent a une position aleatoire de l'ecran principal (zone de travail, hors barre des taches), avec une marge de 8 pixels et la place reservee au compte a rebours : elles ne sortent jamais de l'ecran. Les lunettes sont dessinees dans une fenetre a transparence alpha 32 bits. Elles restent a l'ecran jusqu'au clic gauche, qui demarre le compte a rebours (`20 s`, `19 s`, ...). A la fin, elles disparaissent et, si l'affichage est en marche, la frequence repart pour le prochain rappel.

Le bouton `×`, le clic droit et la touche Echap ferment les lunettes sans lancer le decompte. La frequence repart alors normalement.

Le logo d'origine est `lunette.png`. `lunette-fond-transparent.png` est la meme image avec le fond blanc rendu transparent, pour le bouton IHM_NONO et comme image de secours.
