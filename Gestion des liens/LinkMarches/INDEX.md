# 📑 Index complet - Projet LinkMarches

## 🎯 Fichiers de démarrage

| Fichier | Objectif | Pour qui |
|---------|----------|----------|
| **RUN.ps1** | Lanceur du script principal | Utilisateur final |
| **README.md** | Vue d'ensemble du projet | Tous |
| **SETUP.md** | Guide d'installation et démarrage | Administrateur |

---

## 📚 Documentation générale

| Fichier | Contenu | Difficulté |
|---------|---------|-----------|
| **STRUCTURE.md** | Exemples de structures de données | ⭐ Facile |
| **PARAMETRES.md** | Configuration avancée et cas d'usage | ⭐⭐ Moyen |
| **FONCTIONS.md** | Détail technique de chaque fonction | ⭐⭐⭐ Avancé |

---

## 💻 Fichiers de code

| Fichier | Rôle |
|---------|------|
| **Collect-Links.ps1** | Script principal (9 fonctions) |
| **config.ps1** | Configuration (réservée futures versions) |
| **TEST-Validation.ps1** | Tests de validation |
| **RUN.ps1** | Lanceur avec paramètres par défaut |

---

## 📂 Structure du projet

```
d:\W\Iveco\LinkMarches/
│
├─ 📄 Fichiers racine
│  ├─ README.md              ← COMMENCER ICI
│  ├─ INDEX.md               (Ce fichier)
│  ├─ SETUP.md
│  ├─ STRUCTURE.md
│  ├─ FONCTIONS.md
│  └─ PARAMETRES.md
│
├─ 💻 Scripts PowerShell
│  ├─ Collect-Links.ps1      (Script principal)
│  ├─ RUN.ps1                (Lanceur)
│  ├─ config.ps1             (Configuration)
│  └─ TEST-Validation.ps1    (Tests)
│
├─ 📊 Dossiers de données
│  ├─ output/                (CSV générés)
│  │  ├─ RecapLink.csv
│  │  └─ ListeLink.csv
│  └─ logs/                  (Fichiers de log)
│     └─ execution.log
```

---

## 🚀 Guide rapide de démarrage

### 1️⃣ Première utilisation
```bash
# Aller au dossier du projet
cd "d:\W\Iveco\LinkMarches"

# Lancer le script
.\RUN.ps1

# Consulter les résultats
output\RecapLink.csv    # Matrice des relations
output\ListeLink.csv    # Détail des liens
logs\execution.log      # Journal
```

### 2️⃣ Consulter la documentation
```bash
# Vue d'ensemble
type README.md

# Installation détaillée
type SETUP.md

# Détails techniques
type FONCTIONS.md
```

### 3️⃣ Exécution personnalisée
```powershell
# Avec paramètres custom
.\Collect-Links.ps1 -RootPath "D:\autre\chemin" -OutputDir "D:\autre\output"

# Voir PARAMETRES.md pour tous les options
```

---

## 🎓 Guide de lecture recommandé

### Pour les utilisateurs finaux
1. **README.md** → Vue d'ensemble (5 min)
2. **SETUP.md** → Guide de démarrage (5 min)
3. **Lancer RUN.ps1** (1-2 min)
4. **Analyser les CSV générés** (10+ min)

### Pour les administrateurs
1. **README.md** → Vue d'ensemble (5 min)
2. **SETUP.md** → Installation (10 min)
3. **PARAMETRES.md** → Configuration avancée (10 min)
4. **Configurer une exécution programmée** (20 min)

### Pour les développeurs
1. **README.md** → Vue d'ensemble (5 min)
2. **FONCTIONS.md** → Architecture (20 min)
3. **STRUCTURE.md** → Format des données (10 min)
4. **Collect-Links.ps1** → Code source (30+ min)
5. **TEST-Validation.ps1** → Tests (10 min)

---

## 🔑 Points clés à retenir

### Le script PowerShell...
✅ Identifie affaires par `20XXXXXXX` dans le nom du dossier  
✅ Scan tous les fichiers `.lnk` récursivement  
✅ Détecte les liens inter-affaires automatiquement  
✅ Génère 2 fichiers CSV + 1 fichier log  
✅ Gère les erreurs sans interruption  

### Les fichiers de sortie...
✅ **RecapLink.csv** : Matrice de synthèse  
✅ **ListeLink.csv** : Détail de chaque lien  
✅ **execution.log** : Journal complet  

### Configuration...
✅ Paramétrables en ligne de commande  
✅ Chemins par défaut inclus  
✅ UTF-8 + délimiteur `;`  

---

## 🛠️ Dépannage rapide

| Problème | Solution | Docs |
|----------|----------|------|
| Aucune affaire trouvée | Vérifier pattern 20XXXXXXX | SETUP.md |
| Erreur de permissions | Vérifier accès au dossier | SETUP.md |
| Logs vides | Vérifier dossier logs créé | SETUP.md |
| Raccourcis non détectés | Vérifier existence des .lnk | SETUP.md |
| Besoin de paramètres custom | Voir PARAMETRES.md | PARAMETRES.md |

---

## 📈 Progression du projet

**Étape 1 - PowerShell** (✅ EN COURS)
- [x] Identification des affaires
- [x] Scan des raccourcis
- [x] Détection inter-affaires
- [x] Construction DB 3D
- [x] Export CSV
- [x] Logging
- [ ] Tests en production

**Étape 2 - VBA Excel** (📋 PLANIFIÉ)
- [ ] Fichier Excel template
- [ ] Macros d'import CSV
- [ ] Formatage automatique
- [ ] Graphiques de dépendances
- [ ] Analyse de complexité

---

## 📞 Besoin d'aide ?

1. **Consulter la doc** : Voir le tableau "Guide de lecture" ci-dessus
2. **Vérifier les logs** : `logs/execution.log`
3. **Tester la validation** : `.\TEST-Validation.ps1`
4. **Lire SETUP.md** : Section "Dépannage"

---

## 📝 Versions et historique

**Version actuelle** : 1.0.0 (Première version)

**Prochaines versions** :
- 1.1.0 : Support XML
- 1.2.0 : Excel direct
- 2.0.0 : Graphiques

---

**Dernière mise à jour** : 27 février 2026

**Créateur** : Assistant Cursor

**État** : ✅ Prêt pour exécution
