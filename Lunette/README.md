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

Les lunettes restent a l'ecran jusqu'au clic. Le clic demarre le compte a rebours (`20 s`, `19 s`, ...). A la fin, elles disparaissent et, si l'affichage est en marche, la frequence repart pour le prochain rappel.

Le logo d'origine est `lunette.png`. `lunette-fond-transparent.png` est la meme image avec le fond blanc rendu transparent, pour le bouton et la fenetre d'affichage.
