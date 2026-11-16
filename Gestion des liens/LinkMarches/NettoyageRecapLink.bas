Attribute VB_Name = "NettoyageRecapLink"
' ===== VBA - Nettoyage et finalisation de l'onglet RecapLink =====
' A ajouter au module existant CreerLiensRecapLink.bas
' Ou creer un nouveau module avec ce code
'
' Deux operations :
' 1. Ajouter une colonne D "__LIENS_INTERIEURS" avec la somme des liens
' 2. Supprimer les colonnes vides (toutes les valeurs = 0)

Option Explicit

Public Sub AjouterColonneSommeRecapLink()
    '
    ' Insere une colonne D "__LIENS_INTERIEURS" avec la somme de tous les liens
    ' (somme des colonnes E et suivantes)
    '
    Dim wsRecap As Worksheet
    Dim lastRowRecap As Long
    Dim lastColRecap As Long
    Dim i As Long
    Dim j As Long
    Dim somme As Long
    
    On Error GoTo ErrHandler
    
    Set wsRecap = ThisWorkbook.Worksheets("RecapLink")
    lastRowRecap = wsRecap.Cells(wsRecap.Rows.Count, 1).End(xlUp).Row
    lastColRecap = wsRecap.Cells(1, wsRecap.Columns.Count).End(xlToLeft).Column
    
    ' Inserer une colonne a la position D
    wsRecap.Columns("D").Insert Shift:=xlToRight
    
    ' En-tete
    wsRecap.Cells(1, 4) = "__LIENS_INTERIEURS"
    
    ' Pour chaque ligne (sauf en-tete), calculer la somme
    For i = 2 To lastRowRecap
        somme = 0
        ' Sommer de la colonne E jusqu'a la derniere colonne
        For j = 5 To lastColRecap + 1
            On Error Resume Next
            somme = somme + CLng(wsRecap.Cells(i, j).Value)
            On Error GoTo ErrHandler
        Next j
        wsRecap.Cells(i, 4) = somme
    Next i
    
    MsgBox "Colonne __LIENS_INTERIEURS ajoutee avec succes.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub SupprimerColonnesVideRecapLink()
    '
    ' Supprime toutes les colonnes (a partir de D inclus) qui n'ont que des zeros
    ' Les colonnes vides reduisent la lisibilite du tableau
    '
    Dim wsRecap As Worksheet
    Dim lastRowRecap As Long
    Dim lastColRecap As Long
    Dim j As Long
    Dim i As Long
    Dim toutZero As Boolean
    Dim compteur As Long
    
    On Error GoTo ErrHandler
    
    Set wsRecap = ThisWorkbook.Worksheets("RecapLink")
    compteur = 0
    
    lastRowRecap = wsRecap.Cells(wsRecap.Rows.Count, 1).End(xlUp).Row
    
    ' Parcourir les colonnes de droite a gauche (pour ne pas decaler)
    Dim colActuelle As Long
    colActuelle = wsRecap.Cells(1, wsRecap.Columns.Count).End(xlToLeft).Column
    
    Do While colActuelle >= 4
        toutZero = True
        
        ' Verifier si toute la colonne (sauf en-tete) est a 0
        For i = 2 To lastRowRecap
            If CLng(wsRecap.Cells(i, colActuelle).Value) <> 0 Then
                toutZero = False
                Exit For
            End If
        Next i
        
        ' Si la colonne n'a que des zeros, la supprimer
        If toutZero Then
            wsRecap.Columns(colActuelle).Delete
            compteur = compteur + 1
        End If
        
        colActuelle = colActuelle - 1
    Loop
    
    If compteur > 0 Then
        MsgBox compteur & " colonne(s) vide(s) supprimee(s).", vbInformation
    Else
        MsgBox "Aucune colonne vide a supprimer.", vbInformation
    End If
    Exit Sub

ErrHandler:
    MsgBox "Erreur : " & Err.Description, vbCritical
End Sub


Public Sub FinaliserRecapLink()
    '
    ' Finalise l'onglet RecapLink :
    ' 1. Ajoute la colonne __LIENS_INTERIEURS (somme des liens)
    ' 2. Supprime les colonnes vides
    '
    AjouterColonneSommeRecapLink
    SupprimerColonnesVideRecapLink
    MsgBox "Finalisation de RecapLink terminee.", vbInformation
End Sub
