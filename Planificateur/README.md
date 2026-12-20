# Planificateur NONO

Lance des programmes à des jours et heures donnés, **sans le Planificateur de tâches Windows** : la planification tourne dans une application ouverte pendant la journée (IHM_NONO la lance et la ferme avec elle).

## Utilisation

- Au démarrage d'IHM_NONO, le Planificateur est lancé réduit dans la barre des tâches (`DemarrageAvecIhm` dans `_CONFIG\planificateur.ps1`). Un clic sur le logo calendrier/sablier d'IHM_NONO (à droite de « Configuration profils ») ouvre sa fenêtre.
- Il n'y a qu'une seule instance : relancer ramène la fenêtre existante.
- **Réduire la fenêtre, ne pas la fermer** : fermée, la planification s'arrête (une confirmation est demandée ; si une tâche tourne, la fermeture attend sa fin).
- Quand IHM_NONO est fermée, le Planificateur s'arrête de lui-même (après la tâche en cours s'il y en a une).
- La fenêtre liste les tâches (case à cocher = activée / désactivée, mémorisé), le prochain lancement, le dernier lancement et son résultat. « Lancer maintenant » exécute la tâche sélectionnée sans attendre.

## Planification

Fichier `_CONFIG\planificateur.ps1` (commun aux profils Maison / Iveco, rechargé automatiquement quand il est modifié) : pour chaque tâche, `Jours` (`'Tous'` ou `Lun`…`Dim`), `Heures` (`'HH:mm'`), `Script` et `Arguments`.

Tâches initiales :

| Tâche | Jours | Heures | Script |
|---|---|---|---|
| Drainer - Commandes | tous les jours | 07:30 | `_ROBOTS\drainer\Build-CommandeDatabase.ps1 -Force` |
| Maj_Plani | tous les jours | 08:00 et 14:00 | `Plani_prod\Maj_Plani_IHM.ps1 -AutoClose` |
| Drainer - SOPT | tous les lundis | 07:45 | `_ROBOTS\drainer\Build-SoptDatabase.ps1 -Force` |
| Drainer - EG | tous les lundis | 07:45 | `_ROBOTS\drainer\Build-RefServeurDatabase.ps1 -Profile EG -Force` |
| Drainer - NG | tous les lundis | 07:45 | `_ROBOTS\drainer\Build-RefServeurDatabase.ps1 -Profile NG -Force` |

- Une seule tâche tourne à la fois ; les autres attendent (le Drainer de 07:30 est donc terminé avant Maj_Plani de 08:00).
- **Rattrapage** : si le Planificateur démarre après l'heure prévue, la tâche est lancée quand même si le retard est inférieur à `RattrapageMinutes` (60 par défaut). Chaque créneau n'est lancé qu'une fois, même si IHM_NONO est relancée (`_DATA\planificateur_etat.json`, non versionné).
- **Résultat** : `OK`, `Avertissements (code N)` (codes `AvertissementCodes`, ex. code 2 du Drainer), `Echec (code N)`, `Echec : fin normale non confirmée` (ligne `SuccesTexte` absente, utilisée pour Maj_Plani : « Termine. ») ou `Echec : durée maximale dépassée` (`DureeMaxMinutes`, la tâche est alors arrêtée).
- Le programme est exécuté dans un processus `powershell.exe` sans fenêtre ; sa sortie s'affiche dans le journal de la fenêtre et est écrite dans `_DATA\Planificateur\<tâche>_<date>_<heure>.log` (journaux de plus de 30 jours supprimés au démarrage ; `Planificateur_<date>.log` pour le journal du planificateur).
- Maj_Plani : `Maj_Plani_IHM.ps1 -AutoClose` fait la même chose que le bouton d'IHM_NONO (copie vers le projet Plani_prod autonome puis génération du HTML) avec une fenêtre invisible, et se ferme à la fin.

## Limites

- Les lancements n'ont lieu que si la session Windows est ouverte et que IHM_NONO (donc le Planificateur) tourne.
- Le Drainer lit le fichier CID protégé avec Excel et le compte connecté (voir `_ROBOTS\drainer\README.md`).