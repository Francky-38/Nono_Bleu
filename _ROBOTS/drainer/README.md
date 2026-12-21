# Drainer — ramassage multi-sources

Robot PowerShell qui regroupe les ramasses de données :

| Onglet | Config (`Nono_bleu\_CONFIG`) | Sortie |
|--------|------------------------------|--------|
| **Commandes** | `commandes.ps1` | `_DATA\commandes-db.zip` |
| **RefServeur EG** | `datadoc_EG.ps1` | `_DATA\RefServeur_EG.zip` |
| **RefServeur NG** | `datadoc_NG.ps1` | `_DATA\RefServeur_NG.zip` |
| **RefServeur Locale** | `datadoc_L.ps1` | `_DATA\RefServeur_L.zip` |
| **SOPT** | `sopt.ps1` | `_DATA\SOPT.zip` |

## Onglet Commandes : fichiers lus

- **Fichier pilotage** (`PilotagePath`) : suiveur de marché, RA BE, Assistant BE, Entrée EL. Une commande du pilotage qui a une date d'Entrée EL et qui n'est pas dans la base est ajoutée : client, VP et VAN viennent d'`ExportClient.csv`, comme pour les dossiers méthodes et les commandes CID. Suiveur, RA BE, Assistant BE et Entrée EL viennent de la ligne du pilotage. Sans ligne dans le CSV, la commande n'est pas ajoutée et le journal le signale.
- **ExportClient.csv** (`ExportClientPath`) : colonnes séparées par une tabulation (fichier réel) ou par un point-virgule. Le séparateur est détecté à la lecture. Colonne 1 = VAN, colonne 4 = client, colonne 6 = VP, colonne 8 = n° de commande (le suffixe `SA` peut être dans la colonne suivante).
- **Fichier CID** (`CidPath`, `SUIVI des CID 2026 .xlsm`, espace avant `.xlsm`), onglet `Elec` : colonne A = **RM_Elec** (champ `RmElec`, repris dans le détail de suivi-commandes et dans les tableaux de Plani_prod), colonne C = n° de commande (sans SA, espaces et séparateurs acceptés). Si l'**Entrée EL** est vide après lecture du pilotage, elle est complétée avec le **lundi** de la semaine de passage donnée par la colonne G (année) et la colonne H (semaine ISO). Une commande avec cette semaine est aussi gardée dans l'onglet Pilot même hors du filtre Entrée EL (J-60). Si elle n'est pas dans la base, ses informations viennent d'`ExportClient.csv`, comme pour les dossiers méthodes. Les commandes hors base dont la date d'entrée (lundi de la semaine G/H) est antérieure à aujourd'hui - 21 jours ne sont pas ramassées (celles déjà en base gardent leur RM_Elec). Les lignes du CID dont l'Entrée EL (lundi de la semaine G/H) est antérieure à J-90 sont ignorées (ni RM_Elec, ni ajout). Si le fichier CID est protégé (chiffré, accessible seulement avec le compte de la station, donc plus une archive ZIP lisible), il est lu par **Excel en lecture seule** avec le compte connecté ; Excel doit donc être installé et la ramasse lancée depuis une session ayant accès au fichier.

- **PDF de synthese SAP** (dossier `Cde Sap, Ctus` de chaque affaire, fichier `<affaire ou commande>SA-NN.pdf`) : pour chaque commande, le PDF d'indice NN le plus eleve est lu (page SYNTHESE COMMANDE, texte du PDF, sans outil externe) et la valeur a droite de **RMV** est stockee dans le champ `Rmv`, repris dans le detail de suivi-commandes et la fiche des tableaux de Plani_prod. Les commandes ajoutees depuis le pilotage, le CID ou les dossiers methodes n'ont pas de PDF : RMV vide. Le journal indique le nombre de RMV renseignes, de PDF sans RMV et de commandes sans PDF.

- **Plans BE** (fichier `.xlsm` du dossier de l'affaire portant le n° de commande, onglet `Synthèse`, sans Excel) : pour chaque commande ayant un ou plusieurs plans, la ramasse (racine et racine large) stocke les couples **FT / n° de plan** dans le champ `Plans` de la commande. Les FT recherchées sont dans `_CONFIG\commandes.ps1` (`FtListe`) ; liste vide ou absente : plans non recherchés. Pas de fichier BE dans le dossier de l'affaire : aucun traitement (les sous-dossiers ne sont pas parcourus, et le fichier n'est jamais cherché dans `Cde Sap, Ctus`). Les couples sont repris dans le détail de suivi-commandes (après Path BE et Path méthodes) et dans le cadre Suivi de Plani_prod. Une base ancienne n'a pas de plans tant que le Drainer Commandes n'a pas été relancé. Le journal indique le nombre de commandes avec plans, de fichiers BE lus et d'erreurs.

## Lancement

```bat
Launch-Gui.bat
```

ou

```bat
_ROBOTS\_drainer.bat
```

```powershell
.\Show-DrainerGui.ps1
.\Show-DrainerGui.ps1 -StartTab RefServeur_EG
.\Show-DrainerGui.ps1 -StartTab RefServeur_NG
.\Show-DrainerGui.ps1 -StartTab RefServeur_L
.\Show-DrainerGui.ps1 -StartTab SOPT
```

## CLI

```powershell
.\Build-CommandeDatabase.ps1 -Force
.\Build-RefServeurDatabase.ps1 -Profile EG -Force
.\Build-RefServeurDatabase.ps1 -Profile NG -Force
.\Build-RefServeurDatabase.ps1 -Profile Locale -Force
.\Build-SoptDatabase.ps1 -Force
.\Build-SoptDatabase.ps1 -Force -KeepEmptySops
```

## Structure

```
drainer/
  Show-DrainerGui.ps1
  Build-CommandeDatabase.ps1
  Build-RefServeurDatabase.ps1
  Build-SoptDatabase.ps1
  lib/
    RefServeurCore.ps1
    SoptDrainerCore.ps1
```

Configs : `Nono_bleu\_CONFIG\`

## Dépendances

- `Commandes_Hautes\suivi-commandes\lib\CommandeCore.ps1` — commandes
- `lib\RefServeurCore.ps1` — extraction PPTX RefServeur
- `lib\SoptDrainerCore.ps1` — extraction SOPT (`ppt/slideMasters/slideMaster1.xml`, fichier par fichier)

## Consommateurs

- **suivi-commandes** — `commandes-db.zip`
- **Recherche_ref-SOP\DataDoc** — `RefServeur_EG.zip` / `RefServeur_NG.zip` / `RefServeur_L.zip`
- **SOPT** — `_DATA\SOPT.zip` (colonnes **SOP**, **Reference**, **Date d'application**). Source **Fichier CSV** (defaut) : KY en majuscules, separateurs et ET remplaces par |, references de moins de 4 caracteres ignorees, fichier `N° SOP` + `_` + Indice sur 3 chiffres + `.pptx`, date = colonne Date d'application. Source **Dossier / URL** : references de `slideMaster1.xml`, date = veille du ramassage. Par SOP : toutes les dates d'application du jour et futures, plus la plus recente strictement avant aujourd'hui. Si la SOP n'a aucune date (ramasse URL) : dernier indice `*_NNN`, puis la colonne date vaut la veille du ramassage. SOP sans reference ignorees sauf case **Garder les SOP sans reference** / `-KeepEmptySops`.
- **SOPT CSV** — bouton **Exporter CSV** : lit `SOPT.zip` et ecrit `_DATA\EXPORTS\SOPT.csv` (`SOP;Reference;Date d'application`) ; meme filtre versions et lignes vides.
- **RefServeur auteurs** — bouton **Exporter les Auteurs** (onglets EG / NG / Locale) : lit la base ZIP et ecrit `_DATA\EXPORTS\RefServeur_*_Auteurs.csv` (colonne Auteur, uniques)
