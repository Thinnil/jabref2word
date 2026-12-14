#Requires -RunAsAdministrator
$ErrorActionPreference = "Stop"

# 1. Close Word so the template can be written cleanly
Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2

# 2. Locate or ask for your live JabRef .bib file
$bibPath = [System.Environment]::GetEnvironmentVariable("BIBFILE", "User")
if ([string]::IsNullOrWhiteSpace($bibPath) -or -not (Test-Path $bibPath)) {
    $bibPath = (Read-Host "Enter full path to your JabRef .bib file (e.g. C:\References\library.bib)").Trim('"')
}
if (-not (Test-Path $bibPath)) {
    throw "File not found: $bibPath"
}
[System.Environment]::SetEnvironmentVariable("BIBFILE", $bibPath, "User")

# 3. Prepare Word STARTUP folder & remove legacy Bibtex4Word if present
$startupDir = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
New-Item -ItemType Directory -Path $startupDir -Force | Out-Null
Remove-Item (Join-Path $startupDir "bibtex4word.dot") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $startupDir "JabRefLiveCite.dotm") -Force -ErrorAction SilentlyContinue

$dotmPath = Join-Path $startupDir "JabRef2Word.dotm"
Remove-Item $dotmPath -Force -ErrorAction SilentlyContinue

# 4. Build JabRef2Word.dotm via Word COM
$word = New-Object -ComObject Word.Application
$word.Visible = $false

try {
    $doc = $word.Documents.Add()
    try {
        $vbProj = $doc.VBProject
    } catch {
        throw "Word blocked VBA access. Open Word -> File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> check 'Trust access to the VBA project object model', close Word, and run this script again."
    }

    # --- Standard Module: Parser, Shortcuts, Citation & Bibliography Engine ---
    $mod = $vbProj.VBComponents.Add(1) # vbext_ct_StdModule
    $mod.Name = "JabRef2WordEngine"
    $modCode = @'
Option Explicit

Public Sub AutoExec()
    On Error Resume Next
    CustomizationContext = ThisDocument
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:="ShowJabRefSearch", KeyCode:=BuildKeyCode(wdKeyAlt, wdKeyC)
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:="BuildJabRefBibliography", KeyCode:=BuildKeyCode(wdKeyAlt, wdKeyB)
End Sub

Public Function GetBibPath(Optional ByVal forcePrompt As Boolean = False) As String
    Dim p As String
    p = Environ("BIBFILE")
    If forcePrompt Or p = "" Or Dir(p) = "" Then
        With Application.FileDialog(msoFileDialogFilePicker)
            .Title = "Select your live JabRef .bib file"
            .Filters.Clear
            .Filters.Add "BibTeX Files", "*.bib"
            If .Show = -1 Then
                p = .SelectedItems(1)
                CreateObject("WScript.Shell").Environment("User")("BIBFILE") = p
            End If
        End With
    End If
    GetBibPath = p
End Function

Public Function LoadBibEntries(ByVal bibPath As String) As Collection
    Dim col As New Collection
    If bibPath = "" Or Dir(bibPath) = "" Then
        Set LoadBibEntries = col
        Exit Function
    End If

    Dim stm As Object, txt As String
    Set stm = CreateObject("ADODB.Stream")
    stm.Charset = "UTF-8"
    stm.Open
    stm.LoadFromFile bibPath
    txt = stm.ReadText(-1)
    stm.Close

    ' Normalize line endings so both Windows (CRLF) and Unix (LF) .bib files parse cleanly
    txt = vbLf & Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)

    Dim blocks() As String, i As Long
    blocks = Split(txt, vbLf & "@")
    For i = 1 To UBound(blocks)
        Dim raw As String
        raw = Trim(blocks(i))
        Dim bracePos As Long, commaPos As Long
        bracePos = InStr(raw, "{")
        commaPos = InStr(raw, ",")
        If bracePos > 0 And commaPos > bracePos Then
            Dim entryType As String, citeKey As String
            entryType = LCase(Trim(Left(raw, bracePos - 1)))
            If entryType <> "comment" And entryType <> "preamble" And entryType <> "string" Then
                citeKey = Trim(Mid(raw, bracePos + 1, commaPos - bracePos - 1))
                Dim item(0 To 4) As String
                item(0) = citeKey
                item(1) = CleanTex(ExtractField(raw, "author"))
                item(2) = CleanTex(ExtractField(raw, "year"))
                item(3) = CleanTex(ExtractField(raw, "title"))
                item(4) = CleanTex(ExtractField(raw, "journal"))
                If item(4) = "" Then item(4) = CleanTex(ExtractField(raw, "booktitle"))
                col.Add item
            End If
        End If
    Next i
    Set LoadBibEntries = col
End Function

Private Function ExtractField(ByVal entry As String, ByVal fieldName As String) As String
    Dim lc As String, pos As Long, eqPos As Long, startCh As String
    lc = LCase(entry)
    pos = InStr(1, lc, vbLf & fieldName)
    If pos = 0 Then pos = InStr(1, lc, " " & fieldName)
    If pos = 0 Then pos = InStr(1, lc, vbTab & fieldName)
    If pos = 0 Then Exit Function

    eqPos = InStr(pos, entry, "=")
    If eqPos = 0 Then Exit Function

    Dim idx As Long, ch As String
    idx = eqPos + 1
    Do While idx <= Len(entry)
        ch = Mid(entry, idx, 1)
        If ch <> " " And ch <> vbTab And ch <> vbLf Then Exit Do
        idx = idx + 1
    Loop
    If idx > Len(entry) Then Exit Function

    startCh = Mid(entry, idx, 1)
    If startCh = "{" Then
        Dim depth As Long, j As Long
        depth = 0
        For j = idx To Len(entry)
            ch = Mid(entry, j, 1)
            If ch = "{" Then depth = depth + 1
            If ch = "}" Then depth = depth - 1
            If depth = 0 Then
                ExtractField = Mid(entry, idx + 1, j - idx - 1)
                Exit Function
            End If
        Next j
    ElseIf startCh = """" Then
        Dim endQ As Long
        endQ = InStr(idx + 1, entry, """")
        If endQ > idx Then ExtractField = Mid(entry, idx + 1, endQ - idx - 1)
    Else
        Dim endC As Long
        endC = InStr(idx, entry, ",")
        If endC > idx Then ExtractField = Trim(Mid(entry, idx, endC - idx))
    End If
End Function

Private Function CleanTex(ByVal s As String) As String
    s = Replace(s, "{", "")
    s = Replace(s, "}", "")
    s = Replace(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanTex = Trim(s)
End Function

Public Sub ShowJabRefSearch()
    frmCiteSearch.Show
End Sub

Public Sub InsertCitationTag(ByVal citeKey As String, ByVal authorStr As String, ByVal yearStr As String)
    Dim lastName As String, firstAuthor As String
    firstAuthor = Split(authorStr, " and ")(0)
    If InStr(firstAuthor, ",") > 0 Then
        lastName = Trim(Split(firstAuthor, ",")(0))
    Else
        Dim parts() As String
        parts = Split(Trim(firstAuthor), " ")
        If UBound(parts) >= 0 Then lastName = parts(UBound(parts))
    End If
    If InStr(authorStr, " and ") > 0 Then lastName = lastName & " et al."
    If lastName = "" Then lastName = citeKey

    Dim cc As ContentControl
    Set cc = ActiveDocument.ContentControls.Add(wdContentControlText, Selection.Range)
    cc.Title = "JabRefCite"
    cc.Tag = citeKey
    If yearStr <> "" Then
        cc.Range.Text = "(" & lastName & ", " & yearStr & ")"
    Else
        cc.Range.Text = "(" & lastName & ")"
    End If
    cc.LockContents = False
    Selection.MoveRight Unit:=wdCharacter, Count:=1
End Sub

Public Sub BuildJabRefBibliography()
    Dim bibPath As String
    bibPath = GetBibPath(False)
    If bibPath = "" Then Exit Sub

    Dim entries As Collection, item As Variant
    Set entries = LoadBibEntries(bibPath)

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    For Each item In entries
        dict(item(0)) = item
    Next item

    Dim usedKeys As New Collection, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Dim cc As ContentControl
    For Each cc In ActiveDocument.ContentControls
        If cc.Title = "JabRefCite" And cc.Tag <> "" Then
            If Not seen.Exists(cc.Tag) Then
                seen.Add cc.Tag, True
                usedKeys.Add cc.Tag
            End If
        End If
    Next cc

    If usedKeys.Count = 0 Then
        MsgBox "No JabRef citations found in this document.", vbInformation, "JabRef2Word"
        Exit Sub
    End If

    Dim k As Variant, lineOut As String
    Selection.TypeParagraph
    Selection.Style = ActiveDocument.Styles(wdStyleHeading2)
    Selection.TypeText "References"
    Selection.TypeParagraph
    Selection.Style = ActiveDocument.Styles(wdStyleNormal)

    For Each k In usedKeys
        If dict.Exists(CStr(k)) Then
            item = dict(CStr(k))
            lineOut = item(1) & " (" & item(2) & "). " & item(3) & "."
            If item(4) <> "" Then lineOut = lineOut & " " & item(4) & "."
            Selection.TypeText lineOut
            Selection.TypeParagraph
        End If
    Next k
End Sub
'@
    $mod.CodeModule.AddFromString($modCode)

    # --- UserForm: Live Type-Ahead Search Popup ---
    $frm = $vbProj.VBComponents.Add(3) # vbext_ct_MSForm
    $frm.Name = "frmCiteSearch"
    $frm.Properties.Item("Caption").Value = "JabRef2Word — Live Citation Search"
    $frm.Properties.Item("Width").Value = 500
    $frm.Properties.Item("Height").Value = 290

    $txtBox = $frm.Designer.Controls.Add("Forms.TextBox.1", "txtSearch")
    $txtBox.Left = 12; $txtBox.Top = 12; $txtBox.Width = 464; $txtBox.Height = 24
    $txtBox.Font.Size = 11

    $lstBox = $frm.Designer.Controls.Add("Forms.ListBox.1", "lstResults")
    $lstBox.Left = 12; $lstBox.Top = 44; $lstBox.Width = 464; $lstBox.Height = 174
    $lstBox.Font.Size = 10
    $lstBox.ColumnCount = 4
    $lstBox.ColumnWidths = "95 pt;130 pt;38 pt;195 pt"

    $btnBib = $frm.Designer.Controls.Add("Forms.CommandButton.1", "btnBib")
    $btnBib.Left = 12; $btnBib.Top = 226; $btnBib.Width = 100; $btnBib.Height = 26
    $btnBib.Caption = "Change .bib..."

    $btnCancel = $frm.Designer.Controls.Add("Forms.CommandButton.1", "btnCancel")
    $btnCancel.Left = 288; $btnCancel.Top = 226; $btnCancel.Width = 90; $btnCancel.Height = 26
    $btnCancel.Caption = "Cancel (Esc)"
    $btnCancel.Cancel = $true

    $btnInsert = $frm.Designer.Controls.Add("Forms.CommandButton.1", "btnInsert")
    $btnInsert.Left = 386; $btnInsert.Top = 226; $btnInsert.Width = 90; $btnInsert.Height = 26
    $btnInsert.Caption = "Insert (Enter)"
    $btnInsert.Default = $true

    $frmCode = @'
Option Explicit
Private AllEntries As Collection

Private Sub UserForm_Initialize()
    ReloadLibrary False
    txtSearch.SetFocus
End Sub

Private Sub ReloadLibrary(ByVal forcePrompt As Boolean)
    Dim p As String
    p = GetBibPath(forcePrompt)
    Set AllEntries = LoadBibEntries(p)
    FilterList txtSearch.Text
End Sub

Private Sub txtSearch_Change()
    FilterList txtSearch.Text
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown And lstResults.ListCount > 0 Then
        lstResults.SetFocus
        If lstResults.ListIndex < 0 Then lstResults.ListIndex = 0
    End If
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyUp And lstResults.ListIndex = 0 Then
        txtSearch.SetFocus
    End If
End Sub

Private Sub FilterList(ByVal q As String)
    lstResults.Clear
    Dim terms() As String, item As Variant, blob As String, t As Variant, matchAll As Boolean
    q = LCase(Trim(q))
    terms = Split(q, " ")

    For Each item In AllEntries
        blob = LCase(item(0) & " " & item(1) & " " & item(2) & " " & item(3) & " " & item(4))
        matchAll = True
        For Each t In terms
            If t <> "" And InStr(blob, CStr(t)) = 0 Then
                matchAll = False
                Exit For
            End If
        Next t
        If matchAll Then
            lstResults.AddItem item(0)
            lstResults.List(lstResults.ListCount - 1, 1) = item(1)
            lstResults.List(lstResults.ListCount - 1, 2) = item(2)
            lstResults.List(lstResults.ListCount - 1, 3) = item(3)
        End If
    Next item

    If lstResults.ListCount > 0 Then lstResults.ListIndex = 0
End Sub

Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    CommitSelection
End Sub

Private Sub btnInsert_Click()
    CommitSelection
End Sub

Private Sub btnBib_Click()
    ReloadLibrary True
    txtSearch.SetFocus
End Sub

Private Sub CommitSelection()
    If lstResults.ListIndex < 0 Then Exit Sub
    Dim idx As Long
    idx = lstResults.ListIndex
    InsertCitationTag lstResults.List(idx, 0), lstResults.List(idx, 1), lstResults.List(idx, 2)
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
'@
    $frm.CodeModule.AddFromString($frmCode)

    # Save as Macro-Enabled Word Template (.dotm)
    $doc.SaveAs2([ref]$dotmPath, [ref]13) # wdFormatXMLTemplateMacroEnabled = 13
    $doc.Close([ref]$false)
    Write-Host "Successfully installed JabRef2Word add-in at: $dotmPath" -ForegroundColor Green
    Write-Host "Open Word and press Alt+C to search/cite, or Alt+B to build your References list." -ForegroundColor Cyan
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
