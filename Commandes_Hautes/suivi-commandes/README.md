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

- Recherche par VAN, VP ou numéro de commande (le suffixe `SA` est ajouté automatiquement s'il n'y a aucun résultat)
- Comparaison de 2 commandes
- Similarité
- Recherche de composants
- Export CSV vers `_DATA\EXPORTS`

Cette application **ne régénère plus** la base : consultation uniquement.
