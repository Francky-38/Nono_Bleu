# VBA - Nettoyage de l'onglet RecapLink

## Nouvelles procédures

### `AjouterColonneSommeRecapLink()`
**Fonction :** Insère une colonne D `__LIENS_INTERIEURS`  
**Contenu :** Somme de tous les liens pour chaque affaire (somme des colonnes E+)  
**Résultat :** Voir rapidement le total des liens sortants par affaire

**Exemple :**
```
Affaire_20240001 : 12 liens totaux
  - vers 20240002 : 3 liens
  - vers 20240003 : 5 liens  
  - vers 20240004 : 4 liens
__LIENS_INTERIEURS : 12
```

### `SupprimerColonnesVideRecapLink()`
**Fonction :** Supprime toutes les colonnes (à partir de D) qui ne contiennent que des zéros  
**Raison :** Améliore la lisibilité du tableau en enlevant les affaires sans liens  
**Ordre :** Parcourt de droite à gauche pour éviter les décalages d'indice

**Exemple :**
Avant suppression :
```
Affaire_20240001 | Affaire_20240002 | Affaire_20240003 | Affaire_20240004
       5         |        3         |        0         |        2
```

Après suppression (20240003 avait tous les zéros) :
```
Affaire_20240001 | Affaire_20240002 | Affaire_20240004
       5         |        3         |        2
```

### `FinaliserRecapLink()`
**Fonction :** Lance les deux opérations de nettoyage  
**Usage :** Appeler cette procédure à la fin du traitement

## Installation

### Option 1 : Ajouter au module existant
1. Alt+F11 → Ouvrir l'éditeur VBA
2. Localiser le module "CreerLiensRecapLink"
3. Copier les trois nouvelles procédures à la fin

### Option 2 : Créer un nouveau module
1. Alt+F11 → Ouvrir l'éditeur VBA
2. Menu Insertion > Module
3. Copier le contenu de `NettoyageRecapLink.bas`

## Utilisation

### Après les autres macros
```vba
CreerTousLesLiens  ' Exécute liens + formatage
FinaliserRecapLink ' Nettoie et finalise
```

### Ou indépendamment
```vba
AjouterColonneSommeRecapLink  ' Ajouter la colonne somme
SupprimerColonnesVideRecapLink ' Supprimer les colonnes vides
```

## Flux recommandé

```
RecapLink.csv importé
↓
CreerTousLesLiens (liens + formatage)
↓
FinaliserRecapLink (nettoyage)
  ├─ AjouterColonneSommeRecapLink
  └─ SupprimerColonnesVideRecapLink
↓
RecapLink finalisé et lisible
```

## Résultat final

Avant nettoyage :
```
|    | __LIENS_ROMPUS | __LIENS_EXTERIEURS | 20240001 | 20240002 | 20240003 | 20240004 | 20240005
----|-----------------|-------------------|----------|----------|----------|----------|----------
201 |      0          |        1           |    3     |    2     |    0     |    1     |    0
202 |      1          |        0           |    5     |    0     |    0     |    0     |    2
203 |      0          |        0           |    0     |    0     |    0     |    0     |    0
```

Après nettoyage :
```
|    | __LIENS_INTERIEURS | __LIENS_ROMPUS | __LIENS_EXTERIEURS | 20240001 | 20240002 | 20240004 | 20240005
----|-------------------|-----------------|-------------------|----------|----------|----------|----------
201 |        6           |      0          |        1           |    3     |    2     |    1     |    0
202 |        7           |      1          |        0           |    5     |    0     |    0     |    2
203 |        0           |      0          |        0           |    0     |    0     |    0     |    0
```

## Notes

- La colonne D `__LIENS_INTERIEURS` donne une vue synthétique des connexions
- Les colonnes vides (affaires sans liens) sont supprimées automatiquement
- L'ordre des colonnes reste cohérent (réserves, puis affaires)
- Les formules n'affectent pas les liens créés précédemment

## Dépannage

**Erreur : "Colonne introuvable"**
→ Vérifier que RecapLink a bien des colonnes D+

**Erreur : "Objet requis"**
→ Vérifier que l'onglet "RecapLink" existe

**Colonne __LIENS_INTERIEURS vide**
→ Vérifier que les données dans les colonnes E+ sont numériques
