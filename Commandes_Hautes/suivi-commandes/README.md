# suivi-commandes

Application PowerShell pour **consulter** la base des commandes SAP (recherche, comparaison, similarité, export).

## Base de données

La base `commandes-db.zip` est produite par le robot **Drainer** et stockée dans :

`C:\Users\franc\Projects\Nono_bleu\_DATA\commandes-db.zip`

Pour générer / mettre à jour la base :

```bat
C:\Users\franc\Projects\Nono_bleu\_ROBOTS\drainer\Launch-Gui.bat
```

## Lancement

```powershell
.\Launch-Gui.bat
```

ou

```powershell
.\Show-CommandeDatabaseGui.ps1
```

## Fonctions

- Recherche par VAN, VP, RMV ou numéro de commande (le suffixe `SA` est ajouté automatiquement s'il n'y a aucun résultat). Le RMV (8 chiffres comme un VAN, lu dans le PDF de synthèse SAP par le Drainer) est cherché en plus du VAN : une saisie de 8 chiffres affiche les commandes du VAN puis celles dont le RMV est identique.
- Comparaison de 2 commandes
- Similarité
- Recherche de composants
- Export CSV vers `_DATA\EXPORTS`

Cette application **ne régénère plus** la base : consultation uniquement.
