# Configuration Plani_prod — profil Maison
# Emplacement : Nono_bleu\_CONFIG (copier vers plani_prod.ps1 pour activer)
# OutputPath : dossier, ou chemin complet du fichier .html.
# Le chemin peut etre en dehors de Nono_bleu.
# TractionDir : dossier des classeurs dont le nom finit par EG0, EL0 ou NG0.
# Chaque classeur alimente _DATA\Traction EG0.csv, Traction EL0.csv ou Traction NG0.csv.
# LiaisonPath : classeur des points Q & A. Colonne A = date de la demande, B = commande, I = probleme, K = demandeur, N = responsable, O = date de resolution, R = solution.

# PlaniProdDir : projet autonome Plani_prod. Au clic sur Maj_Plani, plani_prod.ps1, Auteurs.csv, modele.json, commandes-db.zip et postes.json y sont copies (memes sous-dossiers).

$Config = @{
    OutputPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ PREPA DU W\Plani_prod.html'
    TractionDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\MEC_ANNY'
    PlaniProdDir = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ PREPA DU W\Plani_prod'
    LiaisonPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données intranet\test_liaison.xlsm'
}

$Config
