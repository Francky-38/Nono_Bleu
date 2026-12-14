# Configuration compare_export — mapping archive CSV
# Colonnes 1-based. Xlsx = colonnes du fichier Excel (V2 / sortie).
# Csv = colonnes du fichier archive V1 (.csv).
# ArchiveKeyMap : unicite pour +1 / -1
# ArchiveQuantityMap : comparaison des quantites (colonne 14 Excel / 17 CSV)

$Config = @{
    ArchiveKeyMap = @(
        @{ Xlsx = 1;  Csv = 5 }
        @{ Xlsx = 2;  Csv = 6 }
        @{ Xlsx = 3;  Csv = 13 }
        @{ Xlsx = 4;  Csv = 14 }
        @{ Xlsx = 5;  Csv = 7 }
        @{ Xlsx = 7;  Csv = 10 }
        @{ Xlsx = 9;  Csv = 11 }
        @{ Xlsx = 10; Csv = 12; Match = $false }  # Ope codifiee : recopie, hors unicite Excel/CSV
        @{ Xlsx = 12; Csv = 8 }
        @{ Xlsx = 13; Csv = 16; Match = $false }  # recopie -1 (CSV 16 -> Excel 13), hors unicite
    )
    ArchiveQuantityMap = @{
        Xlsx = 14
        Csv  = 17
    }
    # Section obligatoire : lignes sans cette colonne ignorees
    ArchiveSectionMap = @{
        Xlsx = 1
        Csv  = 5
    }
    # auto = tabulation ou ; selon le fichier. Forcer : tab | ;
    ArchiveCsvDelimiter = 'auto'
    # Clean archive CSV (colonnes 1-based), analogue au Clean-Fic boost
    ArchiveCleanStep1KeyCsv = @(5, 6, 13, 14, 7, 10, 11, 12, 8)
    ArchiveCleanStep3KeyCsv = @(5, 6, 13, 14, 7, 10, 11, 12, 8)
    ArchiveCleanDiffColumnCsv = 23
    EvolPlanModelPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Donnée sur poste\Dev\EvolPlans V3.xlsm'
}

$Config
