Attribute VB_Name = "CreerLiensRecapLink"
' ===== VBA - Création des liens RecapLink vers ListeLink =====
' À insérer dans un module VBA du fichier Excel
' Fichier : LinkMarches.xlsx (ou votre fichier avec onglets RecapLink et ListeLink)
'
' Usage : Exécuter CreerLiensRecapLink depuis l'éditeur VBA (F5) ou via un bouton

Option Explicit

Public Sub CreerLiensRecapLink()
    '
    ' Crée des liens hypertextes dans l'onglet RecapLink :
    ' - Pour chaque cellule avec quantité > 0
    ' - Lie vers l'onglet ListeLink, colonne A, première ligne des liens correspondants
    '
    Dim wsRecap As Worksheet
    Dim wsListe As Worksheet
    Dim lastRowRecap As Long
    Dim lastColRecap As Long
    Dim lastRowListe As Long
    Dim i As Long
    Dim j As Long
    Dim sourceAffaire As String
    Dim targetAffaire As String
    Dim countVal As Variant
    Dim listeRow As Long
    Dim found As Boolean
    
    On Error GoTo ErrHandler
    
    Set wsRecap = ThisWorkbook.Worksheets("RecapLink")
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    
    lastRowRecap = wsRecap.Cells(wsRecap.Rows.Count, 1).End(xlUp).Row
    lastColRecap = wsRecap.Cells(1, wsRecap.Columns.Count).End(xlToLeft).Column
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    ' Parcourir les cellules de quantité (sauf en-têtes)
    For i = 2 To lastRowRecap
        sourceAffaire = CStr(wsRecap.Cells(i, 1).Value)
        For j = 2 To lastColRecap
            countVal = wsRecap.Cells(i, j).Value
            If IsNumeric(countVal) And CLng(countVal) > 0 Then
                targetAffaire = CStr(wsRecap.Cells(1, j).Value)
                
                ' Rechercher la première ligne correspondante dans ListeLink
                ' Colonne C = Affaire_X, Colonne D = Affaire_Y
                found = False
                For listeRow = 2 To lastRowListe
                    If CStr(wsListe.Cells(listeRow, 3).Value) = sourceAffaire And _
                       CStr(wsListe.Cells(listeRow, 4).Value) = targetAffaire Then
                        found = True
                        Exit For
                    End If
                Next listeRow
                
                If found Then
                    ' Supprimer l'ancien lien éventuel s'il existe
                    On Error Resume Next
                    wsRecap.Cells(i, j).Hyperlinks.Delete
                    On Error GoTo ErrHandler
                    ' Créer le lien vers ListeLink colonne A, ligne trouvée
                    wsRecap.Hyperlinks.Add _
                        Anchor:=wsRecap.Cells(i, j), _
                        Address:="", _
                        SubAddress:="'ListeLink'!A" & listeRow, _
                        TextToDisplay:=CStr(countVal)
                End If
            End If
        Next j
    Next i
    
    MsgBox "Liens créés avec succès.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description & vbCrLf & "Ligne " & Erl, vbCritical
End Sub


Public Sub SupprimerLiensRecapLink()
    '
    ' Supprime tous les liens hypertextes dans les cellules de quantité (RecapLink)
    '
    Dim wsRecap As Worksheet
    Dim lastRowRecap As Long
    Dim lastColRecap As Long
    Dim i As Long
    Dim j As Long
    
    On Error GoTo ErrHandler
    
    Set wsRecap = ThisWorkbook.Worksheets("RecapLink")
    lastRowRecap = wsRecap.Cells(wsRecap.Rows.Count, 1).End(xlUp).Row
    lastColRecap = wsRecap.Cells(1, wsRecap.Columns.Count).End(xlToLeft).Column
    
    For i = 2 To lastRowRecap
        For j = 2 To lastColRecap
            On Error Resume Next
            wsRecap.Cells(i, j).Hyperlinks.Delete
            On Error GoTo ErrHandler
        Next j
    Next i
    
    MsgBox "Liens supprimés.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub CreerLiensListeLink()
    '
    ' Crée des liens hypertextes dans l'onglet ListeLink, colonne 1 (A) :
    ' - Chaque cellule de la colonne A (valeur X) pointe vers la cellule correspondante dans RecapLink
    ' - La cellule RecapLink est déterminée par X (ligne) et Y (colonne)
    '
    Dim wsRecap As Worksheet
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    Dim xVal As Long
    Dim yVal As Long
    Dim recapRow As Long
    Dim recapCol As Long
    Dim recapAddr As String
    
    On Error GoTo ErrHandler
    
    Set wsRecap = ThisWorkbook.Worksheets("RecapLink")
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    ' Parcourir les lignes de ListeLink (sauf en-tête)
    For i = 2 To lastRowListe
        xVal = CLng(wsListe.Cells(i, 1).Value)
        yVal = CLng(wsListe.Cells(i, 2).Value)
        
        ' Cellule correspondante dans RecapLink : ligne X+2, colonne Y+2
        recapRow = xVal + 2
        recapCol = yVal + 2
        recapAddr = "'RecapLink'!" & wsRecap.Cells(recapRow, recapCol).Address(False, False)
        
        ' Supprimer l'ancien lien éventuel
        On Error Resume Next
        wsListe.Cells(i, 1).Hyperlinks.Delete
        On Error GoTo ErrHandler
        
        ' Créer le lien vers RecapLink
        wsListe.Hyperlinks.Add _
            Anchor:=wsListe.Cells(i, 1), _
            Address:="", _
            SubAddress:=recapAddr, _
            TextToDisplay:=CStr(xVal)
    Next i
    
    MsgBox "Liens ListeLink créés avec succès.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub SupprimerLiensListeLink()
    '
    ' Supprime tous les liens hypertextes dans la colonne 1 de ListeLink
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRowListe
        On Error Resume Next
        wsListe.Cells(i, 1).Hyperlinks.Delete
        On Error GoTo ErrHandler
    Next i
    
    MsgBox "Liens ListeLink supprimés.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub CreerLiensFichiersLnk()
    '
    ' Crée des liens hypertextes dans l'onglet ListeLink, colonne F (Adresse_Lien) :
    ' - Chaque cellule pointe vers le dossier contenant le fichier .lnk
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    Dim cheminLnk As String
    Dim dossierParent As String
    Dim pos As Long
    
    On Error GoTo ErrHandler
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRowListe
        cheminLnk = Trim(CStr(wsListe.Cells(i, 6).Value))
        If Len(cheminLnk) > 0 Then
            ' Extraire le dossier contenant le .lnk
            pos = InStrRev(cheminLnk, "\")
            If pos > 1 Then
                dossierParent = Left(cheminLnk, pos - 1)
            Else
                dossierParent = cheminLnk
            End If
            
            On Error Resume Next
            wsListe.Cells(i, 6).Hyperlinks.Delete
            On Error GoTo ErrHandler
            
            wsListe.Hyperlinks.Add _
                Anchor:=wsListe.Cells(i, 6), _
                Address:=dossierParent, _
                SubAddress:="", _
                TextToDisplay:=cheminLnk
        End If
    Next i
    
    MsgBox "Liens vers les fichiers .lnk créés avec succès.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub CreerLiensDossiersCibles()
    '
    ' Crée des liens hypertextes dans l'onglet ListeLink, colonne G (Chemin_Fichier_Lié) :
    ' - Chaque cellule pointe vers le dossier contenant le fichier lié
    ' - Sauf pour __LIENS_ROMPUS (liens cassés)
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    Dim cheminCible As String
    Dim affaireY As String
    Dim dossierParent As String
    Dim pos As Long
    
    On Error GoTo ErrHandler
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRowListe
        affaireY = Trim(CStr(wsListe.Cells(i, 4).Value))
        If affaireY <> "__LIENS_ROMPUS" Then
            cheminCible = Trim(CStr(wsListe.Cells(i, 7).Value))
            If Len(cheminCible) > 0 Then
                ' Extraire le dossier contenant le fichier lié
                pos = InStrRev(cheminCible, "\")
                If pos > 1 Then
                    dossierParent = Left(cheminCible, pos - 1)
                Else
                    dossierParent = cheminCible
                End If
                
                On Error Resume Next
                wsListe.Cells(i, 7).Hyperlinks.Delete
                On Error GoTo ErrHandler
                
                wsListe.Hyperlinks.Add _
                    Anchor:=wsListe.Cells(i, 7), _
                    Address:=dossierParent, _
                    SubAddress:="", _
                    TextToDisplay:=cheminCible
            End If
        End If
    Next i
    
    MsgBox "Liens vers les dossiers cibles créés avec succès.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub SupprimerLiensDossiersCibles()
    '
    ' Supprime tous les liens hypertextes dans la colonne G de ListeLink
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRowListe
        On Error Resume Next
        wsListe.Cells(i, 7).Hyperlinks.Delete
        On Error GoTo ErrHandler
    Next i
    
    MsgBox "Liens dossiers cibles supprimés.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub SupprimerLiensFichiersLnk()
    '
    ' Supprime tous les liens hypertextes dans la colonne F de ListeLink
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRowListe
        On Error Resume Next
        wsListe.Cells(i, 6).Hyperlinks.Delete
        On Error GoTo ErrHandler
    Next i
    
    MsgBox "Liens fichiers .lnk supprimés.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub FormaterLignesListeLink()
    '
    ' Met en couleur le fond des lignes ListeLink (colonnes A à G) :
    ' Alternance blanc / gris clair à chaque changement de paquet (Affaire_X, Affaire_Y)
    '
    Dim wsListe As Worksheet
    Dim lastRowListe As Long
    Dim i As Long
    Dim affaireX As String
    Dim affaireY As String
    Dim affaireXPrev As String
    Dim affaireYPrev As String
    Dim useGray As Boolean
    Dim coulBlanc As Long
    Dim coulGris As Long
    
    On Error GoTo ErrHandler
    
    coulBlanc = RGB(255, 255, 255)
    coulGris = RGB(240, 240, 240)
    
    Set wsListe = ThisWorkbook.Worksheets("ListeLink")
    lastRowListe = wsListe.Cells(wsListe.Rows.Count, 1).End(xlUp).Row
    
    affaireXPrev = ""
    affaireYPrev = ""
    useGray = True   ' Premier paquet en blanc (Not True = False)
    
    For i = 2 To lastRowListe
        affaireX = Trim(CStr(wsListe.Cells(i, 3).Value))
        affaireY = Trim(CStr(wsListe.Cells(i, 4).Value))
        
        ' Changement de paquet ?
        If affaireX <> affaireXPrev Or affaireY <> affaireYPrev Then
            useGray = Not useGray
            affaireXPrev = affaireX
            affaireYPrev = affaireY
        End If
        
        If useGray Then
            wsListe.Range(wsListe.Cells(i, 1), wsListe.Cells(i, 7)).Interior.Color = coulGris
        Else
            wsListe.Range(wsListe.Cells(i, 1), wsListe.Cells(i, 7)).Interior.Color = coulBlanc
        End If
    Next i
    
    MsgBox "Formatage des lignes effectué.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub CreerTousLesLiens()
    '
    ' Exécute toutes les procédures de création de liens
    '
    CreerLiensRecapLink
    CreerLiensListeLink
    CreerLiensFichiersLnk
    CreerLiensDossiersCibles
    FormaterLignesListeLink
End Sub


