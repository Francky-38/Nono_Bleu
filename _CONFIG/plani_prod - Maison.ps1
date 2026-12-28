# Configuration Plani_prod — profil Maison
# Emplacement : Nono_bleu\_CONFIG (copier vers plani_prod.ps1 pour activer)
# OutputPath : dossier, ou chemin complet du fichier .html.
# Le chemin peut etre en dehors de Nono_bleu.
# TractionDir : dossier des classeurs dont le nom finit par EG0, EL0 ou NG0.
# Chaque classeur alimente _DATA\Traction EG0.csv, Traction EL0.csv ou Traction NG0.csv.
# LiaisonPath : classeur des points Q & A. Colonne A = date de la demande, B = commande, I = probleme, K = demandeur, N = responsable, O = date de resolution, R = solution.

# PlaniProdDir : projet autonome Plani_prod. Au clic sur Maj_Plani, plani_prod.ps1, Auteurs.csv, modele.json, commandes-db.zip et postes.json y sont copies (memes sous-dossiers).

# PlansDir : dossier des plans. Dans Plani_prod, chaque n° de plan du cadre Suivi est un lien qui ouvre <PlansDir>\<n° de plan>.tif. Vide : pas de lien.

# DemandePlansDir : a chaque generation de Plani_prod, un fichier texte <aaaa-mm-jj_hh-mm-ss>.txt (un n° de plan par ligne, seulement les plans des commandes affichees dans la page) y est ecrit. Vide : pas de fichier.

# SopDepuisJ / SopJusquaJ : periode (date d'Entree EL) des commandes de Pilot dont les SOP (PowerPoint) sont relevees : de J - SopDepuisJ a J + SopJusquaJ (jours, 0 = le jour meme).
# Les commandes des plannings de ligne (EL0, NG0, EG0) sont toujours relevees. Ces valeurs se reglent aussi dans la fenetre Maj_Plani.

$Config = @{
    OutputPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ PREPA DU W\Plani_prod.html'
    TractionDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\MEC_ANNY'
    PlaniProdDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ PREPA DU W\Plani_prod'
    PlansDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ PREPA DU W\Plani_prod\_PLANS'
    DemandePlansDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Donnée sur poste\Dev\Demande de plans'
    LiaisonPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données intranet\test_liaison.xlsm'
    SopDepuisJ = 7
    SopJusquaJ = 14
    Vue3D = $true
}

$Config
