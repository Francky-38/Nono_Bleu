Attribute VB_Name = "ModuleSearchSop"
' Recherche SOP depuis Excel : meme script que le bouton Rechercher.
' PowerShell reste ouvert : Excel ne le relance pas a chaque recherche.
'
' SearchSopAndOpen "12345"
' SearchSopAndOpen "12345", "BUS"

Option Explicit

Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000

Public Const SOP_SCRIPT As String = "C:\Users\franc\Projects\Nono_bleu\Recherche_ref-SOP\DataDoc\Scripts\SearchGui-References.ps1"
Public Const SOP_CONFIG As String = "C:\Users\franc\Projects\Nono_bleu\_CONFIG\datadoc_L.ps1"

Public Function SearchSopFirstLink(ByVal Reference As String, Optional ByVal Market As String = "") As String
    Dim requestId As String
    Dim output As String
    Dim parts() As String
    Dim scriptPath As String
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    If Len(Trim$(Reference)) = 0 Then
        Err.Raise vbObjectError + 1, "SearchSopFirstLink", "Reference vide"
    End If

    On Error GoTo Fail
    RestoreExcelUi
    Application.StatusBar = "Recherche SOP..."
    Application.CutCopyMode = False

    Randomize

    scriptPath = ResolveSopScript()
    If Len(scriptPath) = 0 Then
        Err.Raise vbObjectError + 2, "SearchSopFirstLink", _
            "Script introuvable. Modifiez SOP_SCRIPT dans ModuleSearchSop."
    End If

    EnsureSopListener scriptPath

    requestId = CStr(Int((1000000 * Rnd()) + 1)) & "-" & Format$(Now, "hhnnss")
    WriteSopRequest requestId, Reference, Market
    output = WaitSopResult(180)

    If output = "" Then
        Err.Raise vbObjectError + 3, "SearchSopFirstLink", _
            "Pas de reponse PowerShell. Fermez toutes les fenetres PowerShell, relancez depuis Excel, et attendez 'Pret pour Excel'."
    End If

    parts = Split(output, vbTab)
    If UBound(parts) >= 0 Then
        If UCase$(parts(0)) = "NOTFOUND" Then
            SearchSopFirstLink = ""
            GoTo Cleanup
        End If
        If UCase$(parts(0)) = "ERROR" Then
            If UBound(parts) >= 1 Then
                Err.Raise vbObjectError + 4, "SearchSopFirstLink", parts(1)
            Else
                Err.Raise vbObjectError + 4, "SearchSopFirstLink", output
            End If
        End If
        If UCase$(parts(0)) = "OK" And UBound(parts) >= 2 Then
            SearchSopFirstLink = parts(1) & vbTab & parts(2)
            GoTo Cleanup
        End If
    End If

    Err.Raise vbObjectError + 5, "SearchSopFirstLink", "Sortie inattendue : " & output

Cleanup:
    RestoreExcelUi
    Exit Function
Fail:
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    RestoreExcelUi
    Err.Raise errNum, errSrc, errDesc
End Function

Public Sub SearchSopAndOpen(ByVal Reference As String, Optional ByVal Market As String = "")
    Dim link As String
    Dim parts() As String
    Dim filePath As String
    Dim pageNumber As Long

    link = SearchSopFirstLink(Reference, Market)
    RestoreExcelUi
    If Len(link) = 0 Then
        MsgBox "Aucun resultat pour : " & Reference, vbInformation, "Recherche SOP"
        Exit Sub
    End If

    parts = Split(link, vbTab)
    filePath = parts(0)
    pageNumber = CLng(parts(1))
    LaunchPptVbs filePath, pageNumber
End Sub

Private Sub LaunchPptVbs(ByVal filePath As String, ByVal pageNumber As Long)
    Dim fso As Object
    Dim ts As Object
    Dim vbsPath As String
    Dim escaped As String

    If Len(filePath) = 0 Then Exit Sub
    If Not FileExists(filePath) Then
        MsgBox "Fichier introuvable : " & filePath, vbExclamation, "Recherche SOP"
        Exit Sub
    End If

    escaped = Replace(filePath, """", "")
    vbsPath = Environ$("TEMP") & "\sop-open-ppt.vbs"
    DeleteIfExists vbsPath

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(vbsPath, True, False)
    ts.WriteLine "On Error Resume Next"
    ts.WriteLine "Dim ppt, pres, n"
    ts.WriteLine "n = " & CStr(pageNumber)
    ts.WriteLine "Set ppt = CreateObject(""PowerPoint.Application"")"
    ts.WriteLine "ppt.Visible = True"
    ts.WriteLine "Set pres = ppt.Presentations.Open(""" & escaped & """)"
    ts.WriteLine "WScript.Sleep 800"
    ts.WriteLine "If n > 0 Then ppt.ActiveWindow.View.GotoSlide n"
    ts.Close

    CreateObject("WScript.Shell").Run "wscript.exe //nologo """ & vbsPath & """", 1, False
End Sub

Private Sub EnsureSopListener(ByVal scriptPath As String)
    Dim cmd As String

    If ListenerAlive() Then
        Exit Sub
    End If

    DeleteIfExists SopFile("sop-excel-ready.txt")
    DeleteIfExists SopFile("sop-excel-in.txt")
    DeleteIfExists SopFile("sop-excel-out.txt")

    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & scriptPath & """ -ConfigPath """ & SOP_CONFIG & """ -Listen"
    CreateObject("WScript.Shell").Run cmd, 1, False
End Sub

Private Function ListenerAlive() As Boolean
    Dim content As String
    Dim lines() As String
    Dim pid As Long
    Dim h As LongPtr

    If Not FileExists(SopFile("sop-excel-ready.txt")) Then
        ListenerAlive = False
        Exit Function
    End If

    content = ReadFileText(SopFile("sop-excel-ready.txt"))
    lines = Split(Replace(content, vbCrLf, vbLf), vbLf)
    If UBound(lines) < 1 Then
        ListenerAlive = False
        Exit Function
    End If

    On Error GoTo Fail
    pid = CLng(Trim$(lines(1)))
    If pid <= 0 Then
        ListenerAlive = False
        Exit Function
    End If

    h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    If h <> 0 Then
        ListenerAlive = True
        CloseHandle h
    Else
        ListenerAlive = False
    End If
    Exit Function
Fail:
    ListenerAlive = False
End Function

Private Function SopFile(ByVal fileName As String) As String
    Dim fso As Object
    Dim scriptPath As String
    Dim dataDir As String

    scriptPath = ResolveSopScript()
    If Len(scriptPath) = 0 Then
        SopFile = Environ$("TEMP") & "\" & fileName
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    dataDir = fso.GetParentFolderName(fso.GetParentFolderName(scriptPath))
    SopFile = dataDir & "\" & fileName
End Function

Private Sub WriteSopRequest(ByVal requestId As String, ByVal Reference As String, ByVal Market As String)
    Dim fso As Object
    Dim ts As Object
    Dim requestFile As String
    Dim tempFile As String

    requestFile = SopFile("sop-excel-in.txt")
    tempFile = SopFile("sop-excel-in.tmp")
    DeleteIfExists SopFile("sop-excel-out.txt")
    DeleteIfExists requestFile
    DeleteIfExists tempFile

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(tempFile, True, False)
    ts.WriteLine requestId
    ts.WriteLine Replace(Reference, vbCrLf, " ")
    ts.WriteLine Replace(Market, vbCrLf, " ")
    ts.WriteLine "SEARCH"
    ts.Close

    fso.MoveFile tempFile, requestFile
End Sub

Private Function WaitSopResult(ByVal timeoutSec As Long) As String
    Dim resultFile As String
    Dim started As Double
    Dim content As String
    Dim lines() As String
    Dim i As Long
    Dim line As String

    resultFile = SopFile("sop-excel-out.txt")
    started = Timer

    Do
        If FileExists(resultFile) Then
            content = ReadFileText(resultFile)
            If Len(content) > 0 Then
                lines = Split(Replace(content, vbCrLf, vbLf), vbLf)
                For i = LBound(lines) To UBound(lines)
                    line = Trim$(lines(i))
                    If UCase$(Left$(line, 3)) = "OK" Or UCase$(line) = "NOTFOUND" Or UCase$(Left$(line, 5)) = "ERROR" Then
                        WaitSopResult = line
                        Exit Function
                    End If
                Next
            End If
        End If

        Application.Cursor = xlDefault
        Application.StatusBar = "Recherche SOP..."
        WaitABit 0.25
        If ElapsedSec(started) > timeoutSec Then
            WaitSopResult = ""
            Exit Function
        End If
    Loop
End Function

Private Function ElapsedSec(ByVal started As Double) As Double
    Dim nowT As Double
    nowT = Timer
    If nowT >= started Then
        ElapsedSec = nowT - started
    Else
        ElapsedSec = (86400# - started) + nowT
    End If
End Function

Private Sub WaitABit(ByVal seconds As Double)
    Dim started As Double
    started = Timer
    Do While ElapsedSec(started) < seconds
        Application.CutCopyMode = False
        Application.Cursor = xlDefault
        DoEvents
    Loop
    Application.CutCopyMode = False
End Sub

Private Sub RestoreExcelUi()
    On Error Resume Next
    Application.CutCopyMode = False
    Application.Cursor = xlDefault
    Application.Interactive = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    On Error GoTo 0
End Sub

Private Function ResolveSopScript() As String
    Dim candidates(1 To 8) As String
    Dim i As Long
    Dim envScript As String
    Dim envRoot As String
    Dim bookPath As String

    envScript = Trim$(Environ$("SOP_SCRIPT"))
    envRoot = Trim$(Environ$("SOP_DATADOC"))
    bookPath = ""
    On Error Resume Next
    bookPath = ThisWorkbook.Path
    On Error GoTo 0

    candidates(1) = envScript
    If Len(envRoot) > 0 Then
        candidates(2) = envRoot & "\Scripts\SearchGui-References.ps1"
    Else
        candidates(2) = ""
    End If
    If Len(bookPath) > 0 Then
        candidates(3) = bookPath & "\DataDoc\Scripts\SearchGui-References.ps1"
        candidates(4) = bookPath & "\Scripts\SearchGui-References.ps1"
        candidates(5) = bookPath & "\SearchGui-References.ps1"
        candidates(6) = bookPath & "\..\DataDoc\Scripts\SearchGui-References.ps1"
    Else
        candidates(3) = ""
        candidates(4) = ""
        candidates(5) = ""
        candidates(6) = ""
    End If
    candidates(7) = SOP_SCRIPT
    candidates(8) = ""

    For i = 1 To 7
        If Len(candidates(i)) > 0 Then
            If FileExists(candidates(i)) Then
                ResolveSopScript = candidates(i)
                Exit Function
            End If
        End If
    Next
End Function

Private Function FileExists(ByVal filePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(filePath)
End Function

Private Sub DeleteIfExists(ByVal filePath As String)
    On Error Resume Next
    If FileExists(filePath) Then
        Kill filePath
    End If
    On Error GoTo 0
End Sub

Private Function ReadFileText(ByVal filePath As String) As String
    Dim fso As Object
    Dim ts As Object

    On Error GoTo Fail
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(filePath) Then
        ReadFileText = ""
        Exit Function
    End If
    Set ts = fso.OpenTextFile(filePath, 1, False)
    If ts.AtEndOfStream Then
        ReadFileText = ""
    Else
        ReadFileText = ts.ReadAll
    End If
    ts.Close
    Exit Function
Fail:
    ReadFileText = ""
End Function
