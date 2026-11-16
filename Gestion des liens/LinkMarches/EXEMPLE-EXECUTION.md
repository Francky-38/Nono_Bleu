# Exemple d'exécution du script

## Affichage en console lors de l'exécution

```
========== CONFIGURATION ==========
Chemin racine    : D:\W\Iveco\serveur
Dossier output   : d:\W\Iveco\LinkMarches\output
Mode verbose     : True
===================================

[2026-02-27 10:30:45] [INFO] ===== DÉMARRAGE DU SCRIPT =====
[2026-02-27 10:30:45] [INFO] Chemin racine : D:\W\Iveco\serveur
[2026-02-27 10:30:45] [INFO] Dossier output : d:\W\Iveco\LinkMarches\output
[2026-02-27 10:30:45] [INFO] Initialisation du projet...
[2026-02-27 10:30:45] [INFO] Dossier output créé : d:\W\Iveco\LinkMarches\output
[2026-02-27 10:30:45] [INFO] Récupération de la liste des affaires...
[2026-02-27 10:30:47] [INFO] Affaires trouvées : 45
[2026-02-27 10:30:47] [INFO]   - Affaire_20240001
[2026-02-27 10:30:47] [INFO]   - Affaire_20240002
[2026-02-27 10:30:47] [INFO]   - Affaire_20240003
[2026-02-27 10:30:47] [INFO]   - Affaire_20240004
[2026-02-27 10:30:47] [INFO]   - ... (41 autres affaires)
[2026-02-27 10:30:47] [INFO] Construction de la base de liens...
[2026-02-27 10:30:47] [INFO] Scan de l'affaire : Affaire_20240001
[2026-02-27 10:30:47] [INFO]   Raccourcis trouvés dans Affaire_20240001 : 5
[2026-02-27 10:30:47] [INFO]     Lien trouvé : Affaire_20240001 -> Affaire_20240002
[2026-02-27 10:30:47] [INFO]     Lien trouvé : Affaire_20240001 -> Affaire_20240003
[2026-02-27 10:30:47] [INFO]     Lien trouvé : Affaire_20240001 -> Affaire_20240005
[2026-02-27 10:30:48] [INFO] Scan de l'affaire : Affaire_20240002
[2026-02-27 10:30:48] [INFO]   Raccourcis trouvés dans Affaire_20240002 : 2
[2026-02-27 10:30:48] [INFO]     Lien trouvé : Affaire_20240002 -> Affaire_20240001
[2026-02-27 10:30:48] [INFO] Scan de l'affaire : Affaire_20240003
[2026-02-27 10:30:48] [INFO]   Raccourcis trouvés dans Affaire_20240003 : 0
... (42 autres affaires)
[2026-02-27 10:31:15] [INFO] Génération de RecapLink.csv...
[2026-02-27 10:31:15] [INFO] RecapLink.csv créé : d:\W\Iveco\LinkMarches\output\RecapLink.csv
[2026-02-27 10:31:15] [INFO] Génération de ListeLink.csv...
[2026-02-27 10:31:15] [INFO] ListeLink.csv créé : d:\W\Iveco\LinkMarches\output\ListeLink.csv
[2026-02-27 10:31:15] [INFO] ===== SCRIPT TERMINÉ AVEC SUCCÈS =====
[2026-02-27 10:31:15] [INFO] Durée d'exécution : 30.15 secondes

✓ Exécution terminée
Consultez les fichiers de sortie dans : d:\W\Iveco\LinkMarches\output
```

---

## Fichiers générés : RecapLink.csv

### Contenu du fichier
```csv
;Affaire_20240001;Affaire_20240002;Affaire_20240003;Affaire_20240004;Affaire_20240005
Affaire_20240001;0;3;2;0;1
Affaire_20240002;2;0;1;0;0
Affaire_20240003;0;1;0;2;0
Affaire_20240004;0;0;1;0;3
Affaire_20240005;1;0;0;2;0
```

### Interprétation
- **Affaire_20240001** contient :
  - 3 liens vers Affaire_20240002
  - 2 liens vers Affaire_20240003
  - 1 lien vers Affaire_20240005

- **Affaire_20240002** contient :
  - 2 liens vers Affaire_20240001
  - 1 lien vers Affaire_20240003

- **Affaire_20240005** contient :
  - 1 lien vers Affaire_20240001
  - 2 liens vers Affaire_20240004

### Observation
- La matrice n'est **pas symétrique** : les liens sont directionnels
- Si A→B a 3 liens, B→A peut avoir 0, 2 ou 5 liens (indépendant)

---

## Fichiers générés : ListeLink.csv

### Contenu du fichier
```csv
X;Y;Affaire_X;Affaire_Y;Adresse_Lien;Chemin_Fichier_Lié
0;1;Affaire_20240001;Affaire_20240002;D:\W\Iveco\serveur\Affaire_20240001\docs\lien_20240002_v1.lnk;D:\W\Iveco\serveur\Affaire_20240002\contrats\accord_2024.pdf
0;1;Affaire_20240001;Affaire_20240002;D:\W\Iveco\serveur\Affaire_20240001\docs\lien_20240002_v2.lnk;D:\W\Iveco\serveur\Affaire_20240002\archives\historique.xlsx
0;1;Affaire_20240001;Affaire_20240002;D:\W\Iveco\serveur\Affaire_20240001\references\ref_20240002.lnk;D:\W\Iveco\serveur\Affaire_20240002\
0;2;Affaire_20240001;Affaire_20240003;D:\W\Iveco\serveur\Affaire_20240001\liens\point_20240003.lnk;D:\W\Iveco\serveur\Affaire_20240003\documents\
0;4;Affaire_20240001;Affaire_20240005;D:\W\Iveco\serveur\Affaire_20240001\archives\lien_20240005.lnk;D:\W\Iveco\serveur\Affaire_20240005\contrats\
1;0;Affaire_20240002;Affaire_20240001;D:\W\Iveco\serveur\Affaire_20240002\retours\lien_20240001.lnk;D:\W\Iveco\serveur\Affaire_20240001\contrats\
1;0;Affaire_20240002;Affaire_20240001;D:\W\Iveco\serveur\Affaire_20240002\archives\ref_20240001.lnk;D:\W\Iveco\serveur\Affaire_20240001\archives\
1;2;Affaire_20240002;Affaire_20240003;D:\W\Iveco\serveur\Affaire_20240002\liens\point_20240003.lnk;D:\W\Iveco\serveur\Affaire_20240003\
... (plus de lignes)
```

### Détail des colonnes

| Colonne | Affaire_20240001→Affaire_20240002, Lien 1 |
|---------|-------------------------------------------|
| X | 0 (index de Affaire_20240001) |
| Y | 1 (index de Affaire_20240002) |
| Affaire_X | Affaire_20240001 |
| Affaire_Y | Affaire_20240002 |
| Adresse_Lien | D:\W\Iveco\serveur\Affaire_20240001\docs\lien_20240002_v1.lnk |
| Chemin_Fichier_Lié | D:\W\Iveco\serveur\Affaire_20240002\contrats\accord_2024.pdf |

### Points clés
- **Une ligne = Un lien**
- Les trois liens Affaire_20240001→Affaire_20240002 ont X=0, Y=1
- Les X et Y permettent de croiser avec la matrice RecapLink
- Le Chemin_Fichier_Lié peut pointer vers n'importe quel type de fichier

---

## Fichiers générés : execution.log

### Contenu du fichier
```
[2026-02-27 10:30:45] [INFO] ===== DÉMARRAGE DU SCRIPT =====
[2026-02-27 10:30:45] [INFO] Chemin racine : D:\W\Iveco\serveur
[2026-02-27 10:30:45] [INFO] Dossier output : d:\W\Iveco\LinkMarches\output
[2026-02-27 10:30:45] [INFO] Initialisation du projet...
[2026-02-27 10:30:45] [INFO] Dossier output créé : d:\W\Iveco\LinkMarches\output
[2026-02-27 10:30:45] [INFO] Récupération de la liste des affaires...
[2026-02-27 10:30:47] [INFO] Affaires trouvées : 45
[2026-02-27 10:30:47] [INFO]   - Affaire_20240001
[2026-02-27 10:30:47] [INFO]   - Affaire_20240002
[2026-02-27 10:30:47] [INFO]   - Affaire_20240003
... (complet enregistrement de tous les événements)
[2026-02-27 10:31:15] [INFO] ===== SCRIPT TERMINÉ AVEC SUCCÈS =====
[2026-02-27 10:31:15] [INFO] Durée d'exécution : 30.15 secondes
```

### Utilité
- Audit complet de l'exécution
- Troubleshooting en cas de problème
- Historique des affaires trouvées
- Détection des erreurs non-bloquantes

---

## Analyse des résultats

### Avec les données d'exemple

**RecapLink.csv montre** :
```
Affaire_20240001 : très connectée (3 vers 20240002, 2 vers 20240003, 1 vers 20240005)
Affaire_20240002 : peu connectée (2 vers 20240001, 1 vers 20240003)
Affaire_20240003 : modérément connectée (1 vers 20240002, 2 vers 20240004)
Affaire_20240004 : peu connectée (1 vers 20240003, 3 vers 20240005)
Affaire_20240005 : peu connectée (1 vers 20240001, 2 vers 20240004)
```

**Points à analyser** :
- Affaire_20240001 est un "hub" (beaucoup de liens sortants)
- Affaire_20240003 reçoit des liens de plusieurs autres (importante/centralisée)
- Affaire_20240005 a peu de connexions (peut-être nouvelle ou isolée)
- Cycles : 20240001→20240002→20240001 (dépendance circulaire)

### Prochaines étapes (VBA Excel)
1. Importer ces CSV dans Excel
2. Créer une visualisation graphique
3. Identifier les chaînes critiques
4. Détecter les anomalies (dépendances circulaires)
5. Générer des rapports pour la gestion de projet

---

## Notes

- **Durée d'exécution** : Environ 30 secondes pour 45 affaires
- **Taille des fichiers** : 
  - RecapLink.csv : 2-5 KB (matrice N×N)
  - ListeLink.csv : 10-50 KB (détail de tous les liens)
  - execution.log : 20-100 KB (selon verbosité)

- **Reproductibilité** : À chaque exécution, les résultats doivent être identiques
  (sauf si la structure du serveur a changé)

