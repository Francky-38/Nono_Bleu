# Configuration Plani_prod — profil Iveco
# Emplacement : Nono_bleu\_CONFIG (copier vers plani_prod.ps1 pour activer)
# OutputPath : dossier, ou chemin complet du fichier .html.
# Le chemin peut etre en dehors de Nono_bleu.
# TractionDir : dossier des classeurs dont le nom finit par EG0, EL0 ou NG0.
# Chaque classeur alimente _DATA\Traction EG0.csv, Traction EL0.csv ou Traction NG0.csv.
# Dossier poste Iveco a remplacer si les classeurs ne sont pas ceux de test.
# LiaisonPath : classeur des points Q & A. Colonne B = commande, I = probleme, R = solution.

# PlansDir : dossier des plans. Dans Plani_prod, chaque n° de plan du cadre Suivi est un lien qui ouvre <PlansDir>\<n° de plan>.tif. Vide : pas de lien.

# DemandePlansDir : a chaque generation de Plani_prod, un fichier texte <aaaa-mm-jj_hh-mm-ss>.txt (un n° de plan par ligne, seulement les plans des commandes affichees dans la page) y est ecrit. Vide : pas de fichier.

# SopDepuisJ / SopJusquaJ : periode (date d'Entree EL) des commandes de Pilot dont les SOP (PowerPoint) sont relevees : de J - SopDepuisJ a J + SopJusquaJ (jours, 0 = le jour meme).
# Les commandes des plannings de ligne (EL0, NG0, EG0) sont toujours relevees. Ces valeurs se reglent aussi dans la fenetre Maj_Plani.

$Config = @{
    OutputPath = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ PREPA DU W\Plani_prod.html'
    TractionDir = 'X:\PUBLIC\FAB\MEC_ANNY'
    PlaniProdDir = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ PREPA DU W\Plani_prod'
    PlansDir = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ PREPA DU W\Plani_prod\_PLANS'
    DemandePlansDir = 'C:\Users\F88109A\OneDrive - Iveco Group\Documents\Dev\Demande de plans'
                LiaisonPath = 'https://ivecogroup.sharepoint.com/sites/TableaudeliaisonEPMBEHS2/Shared Documents/EPM_BE/Tableau de liaison EPM & BE HS.xlsm'
    SopDepuisJ = 7
    SopJusquaJ = 14
}
 
$Config
