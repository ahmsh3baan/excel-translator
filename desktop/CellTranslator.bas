Attribute VB_Name = "CellTranslator"
' =====================================================================
'  Cell Translator - Excel desktop add-in (Windows)
'
'  Translates the text in the selected cells and lets you undo it.
'  Lives on your computer: no website or hosting needed.
'  An internet connection is needed only while translating
'  (it uses the free MyMemory translation service).
'
'  Macros you can put on the ribbon:
'    TranslateSelection   - translate the selected cells
'    UndoTranslation      - put back the text from before the last translation
'    TranslatorSettings   - choose languages and where the result goes
'    SwapLanguages        - swap "From" and "To"
' =====================================================================
Option Explicit

Private Const APP_NAME As String = "CellTranslator"
Private Const TITLE As String = "Cell Translator"
Private Const CHUNK_LIMIT As Long = 450   ' the free service accepts up to 500 characters per request
Private Const MAX_UNDO As Long = 20       ' how many translations you can undo
Private Const MAX_CELLS As Long = 2000    ' safety limit per translation

' Each item: Array(worksheet, addresses(), oldContents(), blockAddress)
Private UndoStack As Collection


' ============================ BUTTONS ============================

Public Sub TranslateSelection()
    Dim fromLang As String, toLang As String, mode As String, email As String
    fromLang = GetSetting(APP_NAME, "Settings", "From", "en")
    toLang = GetSetting(APP_NAME, "Settings", "To", "ar")
    mode = GetSetting(APP_NAME, "Settings", "Mode", "replace")
    email = GetSetting(APP_NAME, "Settings", "Email", "")

    If LCase$(fromLang) = LCase$(toLang) Then
        MsgBox """From"" and ""To"" are the same language. Click Settings to change them.", vbExclamation, TITLE
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select some cells first.", vbExclamation, TITLE
        Exit Sub
    End If
    If Selection.Areas.Count > 1 Then
        MsgBox "Please select one block of cells, not several separate ones.", vbExclamation, TITLE
        Exit Sub
    End If

    ' Ignore the empty part of the selection (for example a whole column).
    Dim target As Range
    Set target = Application.Intersect(Selection, Selection.Worksheet.UsedRange)
    If target Is Nothing Then
        MsgBox "The selected cells are empty.", vbExclamation, TITLE
        Exit Sub
    End If
    If target.Cells.CountLarge > MAX_CELLS Then
        MsgBox "Please select " & MAX_CELLS & " cells or fewer.", vbExclamation, TITLE
        Exit Sub
    End If

    Dim dest As Range
    If mode = "right" Then
        If target.Column + 2 * target.Columns.Count - 1 > target.Worksheet.Columns.Count Then
            MsgBox "There is no room to the right of the selection.", vbExclamation, TITLE
            Exit Sub
        End If
        Set dest = target.Offset(0, target.Columns.Count)
    Else
        Set dest = target
    End If

    ' Collect the unique texts to translate.
    Dim cache As Object
    Set cache = CreateObject("Scripting.Dictionary")
    Dim r As Long, c As Long, cell As Range
    For r = 1 To target.Rows.Count
        For c = 1 To target.Columns.Count
            Set cell = target.Cells(r, c)
            If IsTranslatable(cell) Then
                If Not cache.Exists(cell.Value) Then cache.Add cell.Value, Empty
            End If
        Next c
    Next r
    If cache.Count = 0 Then
        MsgBox "No text found in the selected cells.", vbExclamation, TITLE
        Exit Sub
    End If

    On Error GoTo Failed
    Application.Cursor = xlWait

    ' Translate each unique text once.
    Dim k As Variant, done As Long
    For Each k In cache.Keys
        done = done + 1
        Application.StatusBar = "Translating " & done & " of " & cache.Count & "..."
        DoEvents
        cache(k) = TranslateText(CStr(k), fromLang, toLang, email)
    Next k

    ' Write the results, remembering the old contents for Undo.
    Application.ScreenUpdating = False
    Dim addrs() As String, olds() As String, n As Long, t As String, destCell As Range
    ReDim addrs(1 To target.Cells.CountLarge)
    ReDim olds(1 To target.Cells.CountLarge)
    For r = 1 To target.Rows.Count
        For c = 1 To target.Columns.Count
            Set cell = target.Cells(r, c)
            If IsTranslatable(cell) Then
                Set destCell = dest.Cells(r, c)
                n = n + 1
                addrs(n) = destCell.Address
                olds(n) = OldContent(destCell)
                t = cache(cell.Value)
                If t Like "[=+@-]*" Or IsNumeric(t) Then t = "'" & t   ' keep it as text
                destCell.Value = t
            End If
        Next c
    Next r
    ReDim Preserve addrs(1 To n)
    ReDim Preserve olds(1 To n)

    If UndoStack Is Nothing Then Set UndoStack = New Collection
    UndoStack.Add Array(dest.Worksheet, addrs, olds, dest.Address)
    If UndoStack.Count > MAX_UNDO Then UndoStack.Remove 1

    Cleanup
    ShowStatus "Translated " & cache.Count & " text(s) from " & fromLang & " to " & toLang & "."
    ' Lets Ctrl+Z (and Excel's Undo button) undo this translation too.
    Application.OnUndo "Undo Translate", "UndoTranslation"
    Exit Sub

Failed:
    Dim msg As String
    msg = Err.Description
    Cleanup
    MsgBox "Translation stopped:" & vbLf & vbLf & msg, vbExclamation, TITLE
End Sub


Public Sub UndoTranslation()
    If UndoStack Is Nothing Then Set UndoStack = New Collection
    If UndoStack.Count = 0 Then
        MsgBox "Nothing to undo.", vbInformation, TITLE
        Exit Sub
    End If

    Dim entry As Variant, ws As Worksheet, addrs As Variant, olds As Variant, i As Long
    entry = UndoStack(UndoStack.Count)

    On Error GoTo Failed
    Set ws = entry(0)
    addrs = entry(1)
    olds = entry(2)
    Application.ScreenUpdating = False
    For i = LBound(addrs) To UBound(addrs)
        ws.Range(addrs(i)).Formula = olds(i)
    Next i
    Application.ScreenUpdating = True
    UndoStack.Remove UndoStack.Count

    On Error Resume Next
    Application.Goto ws.Range(entry(3))
    On Error GoTo 0

    ShowStatus "Undone. " & UndoStack.Count & " more step(s) can be undone."
    If UndoStack.Count > 0 Then Application.OnUndo "Undo Translate", "UndoTranslation"
    Exit Sub

Failed:
    Dim msg As String
    msg = Err.Description
    Application.ScreenUpdating = True
    On Error Resume Next
    UndoStack.Remove UndoStack.Count   ' drop the step that can't be undone
    On Error GoTo 0
    MsgBox "Could not undo: " & msg & vbLf & vbLf & _
           "(Was that workbook or sheet closed or deleted?)", vbExclamation, TITLE
End Sub


Public Sub TranslatorSettings()
    Dim codes As String, s As String
    codes = "Common language codes:" & vbLf & _
            "en English     ar Arabic      fr French" & vbLf & _
            "es Spanish     de German      it Italian" & vbLf & _
            "pt Portuguese  nl Dutch       ru Russian" & vbLf & _
            "tr Turkish     fa Persian     ur Urdu" & vbLf & _
            "hi Hindi       bn Bengali     id Indonesian" & vbLf & _
            "zh-CN Chinese  ja Japanese    ko Korean" & vbLf & _
            "he Hebrew      el Greek       pl Polish" & vbLf & vbLf

    Dim fromLang As String, toLang As String, mode As String
    s = InputBox(codes & "Translate FROM (language code):", TITLE & " - Settings 1/4", _
                 GetSetting(APP_NAME, "Settings", "From", "en"))
    If StrPtr(s) = 0 Then Exit Sub            ' Cancel
    fromLang = CleanCode(s)
    If fromLang = "" Then MsgBox "That is not a valid language code.", vbExclamation, TITLE: Exit Sub

    s = InputBox(codes & "Translate TO (language code):", TITLE & " - Settings 2/4", _
                 GetSetting(APP_NAME, "Settings", "To", "ar"))
    If StrPtr(s) = 0 Then Exit Sub
    toLang = CleanCode(s)
    If toLang = "" Then MsgBox "That is not a valid language code.", vbExclamation, TITLE: Exit Sub

    mode = GetSetting(APP_NAME, "Settings", "Mode", "replace")
    s = InputBox("Where should the translation go?" & vbLf & vbLf & _
                 "1 = In the same cells (replace the text)" & vbLf & _
                 "2 = In the column to the right (keep the original)", _
                 TITLE & " - Settings 3/4", IIf(mode = "right", "2", "1"))
    If StrPtr(s) = 0 Then Exit Sub
    mode = IIf(Trim$(s) = "2", "right", "replace")

    s = InputBox("Optional: your email address." & vbLf & vbLf & _
                 "The free service allows about 5,000 characters a day." & vbLf & _
                 "With an email it allows about 50,000. It is sent only to the translation service." & vbLf & vbLf & _
                 "Leave empty if you don't want to use one.", _
                 TITLE & " - Settings 4/4", GetSetting(APP_NAME, "Settings", "Email", ""))
    If StrPtr(s) = 0 Then Exit Sub

    SaveSetting APP_NAME, "Settings", "From", fromLang
    SaveSetting APP_NAME, "Settings", "To", toLang
    SaveSetting APP_NAME, "Settings", "Mode", mode
    SaveSetting APP_NAME, "Settings", "Email", Trim$(s)

    MsgBox "Saved." & vbLf & vbLf & _
           "From: " & fromLang & vbLf & "To: " & toLang & vbLf & _
           "Result: " & IIf(mode = "right", "column to the right", "same cells"), vbInformation, TITLE
End Sub


Public Sub SwapLanguages()
    Dim fromLang As String, toLang As String
    fromLang = GetSetting(APP_NAME, "Settings", "From", "en")
    toLang = GetSetting(APP_NAME, "Settings", "To", "ar")
    SaveSetting APP_NAME, "Settings", "From", toLang
    SaveSetting APP_NAME, "Settings", "To", fromLang
    ShowStatus "Cell Translator now translates " & toLang & " -> " & fromLang & "."
    MsgBox "Now translating from " & toLang & " to " & fromLang & ".", vbInformation, TITLE
End Sub


' Used by ShowStatus to clear the status bar after a few seconds.
Public Sub CellTranslatorClearStatus()
    Application.StatusBar = False
End Sub


' ============================ HELPERS ============================

Private Function IsTranslatable(ByVal cell As Range) As Boolean
    If cell.HasFormula Then Exit Function                  ' keep formulas
    If VarType(cell.Value) <> vbString Then Exit Function  ' numbers, dates, errors
    If Len(Trim$(cell.Value)) = 0 Then Exit Function
    IsTranslatable = HasLetter(cell.Value)                 ' skip codes like "12-34"
End Function

Private Function HasLetter(ByVal s As String) As Boolean
    Dim i As Long, code As Long
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1)) And &HFFFF&
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or code > 127 Then
            HasLetter = True
            Exit Function
        End If
    Next i
End Function

' What to write back on Undo so the cell looks exactly as before.
Private Function OldContent(ByVal cell As Range) As String
    If cell.HasFormula Then
        OldContent = cell.Formula
    ElseIf VarType(cell.Value) = vbString Then
        If cell.PrefixCharacter = "'" Or IsNumeric(cell.Value) Or cell.Value Like "[=+@-]*" Then
            OldContent = "'" & cell.Value
        Else
            OldContent = cell.Value
        End If
    Else
        OldContent = cell.Formula
    End If
End Function

Private Function CleanCode(ByVal s As String) As String
    Dim i As Long, ch As String
    s = Trim$(s)
    If Len(s) < 2 Or Len(s) > 7 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch Like "[A-Za-z]" Or ch = "-") Then Exit Function
    Next i
    CleanCode = s
End Function

Private Sub Cleanup()
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
End Sub

Private Sub ShowStatus(ByVal msg As String)
    Application.StatusBar = msg
    On Error Resume Next
    Application.OnTime Now + TimeSerial(0, 0, 6), "'" & ThisWorkbook.Name & "'!CellTranslatorClearStatus"
End Sub


' ======================== TRANSLATION SERVICE ========================

' Translates text of any length by splitting it into pieces the service accepts.
Private Function TranslateText(ByVal text As String, ByVal fromLang As String, _
                               ByVal toLang As String, ByVal email As String) As String
    Dim core As String, lead As String, trail As String
    core = Trim$(text)
    lead = Left$(text, InStr(text, core) - 1)     ' keep leading/trailing spaces
    trail = Mid$(text, Len(lead) + Len(core) + 1)

    Dim result As String, piece As String, cut As Long
    Do While Len(core) > 0
        If Len(core) <= CHUNK_LIMIT Then
            piece = core
            core = ""
        Else
            cut = FindCut(core)
            piece = Left$(core, cut)
            core = LTrim$(Mid$(core, cut + 1))
        End If
        If Len(result) > 0 Then result = result & " "
        result = result & TranslateChunk(Trim$(piece), fromLang, toLang, email)
    Loop
    TranslateText = lead & result & trail
End Function

' Where to split a long text: at the end of a sentence if possible, else at a space.
Private Function FindCut(ByVal s As String) As Long
    Dim i As Long, ch As String
    For i = CHUNK_LIMIT To CHUNK_LIMIT \ 2 Step -1
        ch = Mid$(s, i, 1)
        If ch = "." Or ch = "!" Or ch = "?" Or ch = vbLf Then FindCut = i: Exit Function
    Next i
    For i = CHUNK_LIMIT To CHUNK_LIMIT \ 2 Step -1
        If Mid$(s, i, 1) = " " Then FindCut = i: Exit Function
    Next i
    FindCut = CHUNK_LIMIT
End Function

Private Function TranslateChunk(ByVal text As String, ByVal fromLang As String, _
                                ByVal toLang As String, ByVal email As String) As String
    Dim url As String
    url = "https://api.mymemory.translated.net/get?q=" & Application.WorksheetFunction.EncodeURL(text) & _
          "&langpair=" & fromLang & "%7C" & toLang
    If Len(email) > 0 Then url = url & "&de=" & Application.WorksheetFunction.EncodeURL(email)

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    On Error GoTo NoConnection
    http.Open "GET", url, False
    http.send
    On Error GoTo 0

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 513, APP_NAME, "The translation service answered with error " & http.Status & "."
    End If

    Dim body As String, status As String, translated As String
    body = http.responseText
    status = JsonValue(body, "responseStatus")
    If status <> "200" Then
        Err.Raise vbObjectError + 514, APP_NAME, JsonValue(body, "responseDetails")
    End If

    translated = HtmlDecode(JsonValue(body, "translatedText"))
    If UCase$(Left$(translated, 16)) = "MYMEMORY WARNING" Then
        Err.Raise vbObjectError + 515, APP_NAME, translated
    End If
    TranslateChunk = translated
    Exit Function

NoConnection:
    Err.Raise vbObjectError + 516, APP_NAME, _
        "Could not reach the translation service. Please check your internet connection."
End Function

' Reads one value from the service's JSON answer (enough for this simple format).
Private Function JsonValue(ByVal json As String, ByVal key As String) As String
    Dim p As Long, i As Long, ch As String, out As String
    p = InStr(1, json, """" & key & """", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(key) + 2, json, ":")
    If p = 0 Then Exit Function
    i = p + 1
    Do While Mid$(json, i, 1) = " "
        i = i + 1
    Loop

    If Mid$(json, i, 1) <> """" Then              ' a number, true/false or null
        Do While i <= Len(json)
            ch = Mid$(json, i, 1)
            If ch = "," Or ch = "}" Or ch = "]" Then Exit Do
            out = out & ch
            i = i + 1
        Loop
        JsonValue = Trim$(out)
        Exit Function
    End If

    i = i + 1                                     ' a text value
    Do While i <= Len(json)
        ch = Mid$(json, i, 1)
        If ch = """" Then Exit Do
        If ch = "\" Then
            i = i + 1
            ch = Mid$(json, i, 1)
            Select Case ch
                Case "n": out = out & vbLf
                Case "r": out = out & vbCr
                Case "t": out = out & vbTab
                Case "b", "f"
                    ' ignore
                Case "u"
                    out = out & ChrW(CLng("&H" & Mid$(json, i + 1, 4)) And &HFFFF&)
                    i = i + 4
                Case Else                         ' \"  \\  \/
                    out = out & ch
            End Select
        Else
            out = out & ch
        End If
        i = i + 1
    Loop
    JsonValue = out
End Function

' Turns things like &quot; and &#39; back into normal characters.
Private Function HtmlDecode(ByVal s As String) As String
    Dim p As Long, q As Long, ent As String, rep As String, code As Long
    p = InStr(s, "&")
    Do While p > 0
        rep = vbNullString
        q = InStr(p, s, ";")
        If q > p + 1 And q - p <= 9 Then
            ent = Mid$(s, p + 1, q - p - 1)
            Select Case LCase$(ent)
                Case "amp": rep = "&"
                Case "quot": rep = """"
                Case "apos": rep = "'"
                Case "lt": rep = "<"
                Case "gt": rep = ">"
                Case "nbsp": rep = " "
                Case Else
                    code = -1
                    If LCase$(Left$(ent, 2)) = "#x" Then
                        If IsHex(Mid$(ent, 3)) Then code = CLng("&H" & Mid$(ent, 3) & "&")
                    ElseIf Left$(ent, 1) = "#" Then
                        If IsDigits(Mid$(ent, 2)) Then code = CLng(Mid$(ent, 2))
                    End If
                    If code >= 0 And code <= 65535 Then rep = ChrW(code)
            End Select
        End If
        If Len(rep) > 0 Then
            s = Left$(s, p - 1) & rep & Mid$(s, q + 1)
            p = InStr(p + Len(rep), s, "&")
        Else
            p = InStr(p + 1, s, "&")
        End If
    Loop
    HtmlDecode = s
End Function

Private Function IsDigits(ByVal s As String) As Boolean
    If Len(s) = 0 Or Len(s) > 6 Then Exit Function
    IsDigits = Not (s Like "*[!0-9]*")
End Function

Private Function IsHex(ByVal s As String) As Boolean
    If Len(s) = 0 Or Len(s) > 5 Then Exit Function
    IsHex = Not (s Like "*[!0-9A-Fa-f]*")
End Function
