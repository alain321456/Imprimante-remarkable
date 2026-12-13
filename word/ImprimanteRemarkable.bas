Attribute VB_Name = "ImprimanteRemarkable"
' Imprimante reMarkable : envoie le document Word actif sur la reMarkable, avec une étiquette « numéro · initiales » là où il y a des
' commentaires et, après chaque page commentée, une page qui liste ces commentaires l'un au-dessus de l'autre.
' 1. passe en Page sans marques (aucune bulle, aucune couleur de suivi), 2. relève la page et la position de chaque
' commentaire, 3. exporte le PDF dans le même état, 4. rétablit l'affichage, 5. lance Python (sans console) qui marque
' le PDF et l'envoie. Installé dans Normal.dotm par installer.ps1 (__RACINE__ y est remplacé par le dossier du projet).
Option Explicit

Private Const RACINE As String = "__RACINE__"

Public Sub ImprimerVersRemarkable()
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, win As Window
    Set doc = ActiveDocument
    Set win = doc.ActiveWindow

    Dim oldType As Long, oldMarkup As Long, oldRevView As Long, gotFilter As Boolean
    oldType = win.View.Type
    On Error GoTo Echec

    Dim job As String
    job = Environ$("LOCALAPPDATA") & "\ImprimanteRemarkable\travail\" & Format(Now, "yyyymmdd-hhnnss")
    CreerDossier job

    On Error Resume Next
    oldMarkup = win.View.RevisionsFilter.Markup
    oldRevView = win.View.RevisionsFilter.View
    gotFilter = (Err.Number = 0)
    Err.Clear
    On Error GoTo Echec

    Application.StatusBar = "Imprimante reMarkable : préparation..."
    win.View.Type = wdPrintView
    If gotFilter Then
        win.View.RevisionsFilter.Markup = wdRevisionsMarkupNone
        win.View.RevisionsFilter.View = wdRevisionsViewFinal
    End If
    doc.Repaginate

    EcrireUtf8 job & "\commentaires.json", JsonCommentaires(doc, win)

    Application.StatusBar = "Imprimante reMarkable : export PDF..."
    doc.ExportAsFixedFormat OutputFileName:=job & "\document.pdf", ExportFormat:=wdExportFormatPDF, _
        OpenAfterExport:=False, OptimizeFor:=wdExportOptimizeForPrint, Range:=wdExportAllDocument, _
        Item:=wdExportDocumentContent, IncludeDocProps:=False, KeepIRM:=True, _
        CreateBookmarks:=wdExportCreateNoBookmarks, DocStructureTags:=True, BitmapMissingFonts:=True, _
        UseISO19005_1:=False

    Retablir win, oldType, gotFilter, oldMarkup, oldRevView
    Application.StatusBar = "Imprimante reMarkable : envoi en cours (une fenêtre confirmera l'envoi)..."
    Shell """" & RACINE & "\.venv\Scripts\pythonw.exe"" """ & RACINE & "\imprimer.pyw"" --job """ & job & """", vbHide
    Exit Sub

Echec:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    Retablir win, oldType, gotFilter, oldMarkup, oldRevView
    Application.StatusBar = False
    MsgBox "Envoi vers la reMarkable impossible : " & msg, vbExclamation, "Imprimante reMarkable"
End Sub

Private Sub Retablir(win As Window, oldType As Long, gotFilter As Boolean, oldMarkup As Long, oldRevView As Long)
    On Error Resume Next
    If gotFilter Then
        win.View.RevisionsFilter.Markup = oldMarkup
        win.View.RevisionsFilter.View = oldRevView
    End If
    win.View.Type = oldType
End Sub

Private Function JsonCommentaires(doc As Document, win As Window) As String
    Dim parts() As String, i As Long, j As Long, n As Long
    Dim c As Comment, sc As Range, anc As Comment, parent As Long, done As Boolean
    n = doc.Comments.Count
    ReDim parts(0 To IIf(n > 0, n - 1, 0))
    For i = 1 To n
        Application.StatusBar = "Imprimante reMarkable : commentaire " & i & " sur " & n
        Set c = doc.Comments(i)
        Set sc = c.Scope
        parent = 0
        Set anc = Nothing
        On Error Resume Next
        Set anc = c.Ancestor          ' Word 2013+ : réponse -> commentaire d'origine
        done = False
        done = c.Done
        On Error GoTo 0
        If Not anc Is Nothing Then
            For j = 1 To i - 1
                If doc.Comments(j).Range.Start = anc.Range.Start Then parent = j: Exit For
            Next j
        End If
        Dim debut As String, fin As String
        debut = Position(doc.Range(sc.Start, sc.Start), win)
        If sc.End > sc.Start Then
            fin = Position(doc.Range(sc.End - 1, sc.End - 1), win)
        Else
            fin = debut
        End If
        parts(i - 1) = "{""n"":" & i & ",""parent"":" & parent & _
            ",""author"":" & JS(c.Author) & _
            ",""initial"":" & JS(c.Initial) & _
            ",""date"":" & JS(Format(c.Date, "yyyy-mm-dd") & "T" & Format(c.Date, "hh:nn:ss")) & _
            ",""text"":" & JS(c.Range.Text) & _
            ",""scope"":" & JS(Left$(sc.Text, 400)) & _
            ",""done"":" & IIf(done, "true", "false") & _
            ",""start"":" & debut & ",""end"":" & fin & "}"
    Next i
    JsonCommentaires = "{""document"":" & JS(doc.Name) & ",""comments"":[" & _
        IIf(n > 0, Join(parts, "," & vbLf), "") & "]}"
End Function

' Page physique et position (points depuis le coin haut gauche de la page) d'un point du texte ; -1 si Word ne sait pas.
Private Function Position(r As Range, win As Window) As String
    Dim pg As Long, x As Single, y As Single, sz As Single
    On Error Resume Next
    pg = r.Information(wdActiveEndPageNumber)
    x = r.Information(wdHorizontalPositionRelativeToPage)
    y = r.Information(wdVerticalPositionRelativeToPage)
    If x < 0 Or y < 0 Then          ' hors écran : Word doit d'abord afficher l'endroit
        win.ScrollIntoView r, True
        DoEvents
        x = r.Information(wdHorizontalPositionRelativeToPage)
        y = r.Information(wdVerticalPositionRelativeToPage)
    End If
    sz = r.Font.Size
    If sz <= 0 Or sz > 400 Then sz = 11
    If Err.Number <> 0 Then pg = -1: x = -1: y = -1
    On Error GoTo 0
    Position = "{""page"":" & pg & ",""x"":" & Num(x) & ",""y"":" & Num(y) & ",""size"":" & Num(sz) & "}"
End Function

Private Function Num(v As Single) As String
    Num = Trim$(Str$(Round(v, 2)))   ' Str$ : toujours un point décimal, quelle que soit la langue de Windows
    If Left$(Num, 1) = "." Then Num = "0" & Num
    If Left$(Num, 2) = "-." Then Num = "-0" & Mid$(Num, 2)
End Function

Private Function JS(ByVal s As String) As String
    Dim i As Long, code As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 34: out = out & "\"""
            Case 92: out = out & "\\"
            Case 10, 11, 13: out = out & "\n"
            Case 9: out = out & "\t"
            Case Is < 32                      ' marques internes de Word (commentaire, champ...) : ignorées
            Case Else: out = out & ch
        End Select
    Next i
    JS = """" & out & """"
End Function

Private Sub EcrireUtf8(chemin As String, texte As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText texte
    st.SaveToFile chemin, 2
    st.Close
End Sub

Private Sub CreerDossier(chemin As String)
    ' FileSystemObject : Dir() ne voit pas les dossiers cachés (AppData), ce qui faisait échouer MkDir (erreur 75)
    Dim fso As Object, parts() As String, i As Long, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    parts = Split(chemin, "\")
    p = parts(0)
    For i = 1 To UBound(parts)
        p = p & "\" & parts(i)
        If Not fso.FolderExists(p) Then fso.CreateFolder p
    Next i
End Sub
