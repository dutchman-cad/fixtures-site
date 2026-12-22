Attribute VB_Name = "TempProbe"
Option Explicit
' TempProbe 2026.12.22.5. SolidWorks: Tools > Macro > New, save as C:\cadmpeg-repro\TempProbe.swp, File > Import File, pick
' this .bas. SolidWorks also makes an empty module of its own: open the one with this long text, click inside main, press Run.
' It makes one new part (a 10 mm block), saves it as C:\cadmpeg-repro\probe\TempProbe.SLDPRT, closes it, reads the saved file
' back (compressed parts included) and says PASS or FAIL for paths, and below that whether your user name is in the file. It opens,
' changes and deletes nothing else.
Private Const PROBE_FOLDER As String = "C:\cadmpeg-repro\probe"
Private Const PROBE_FILE As String = "C:\cadmpeg-repro\probe\TempProbe.SLDPRT"
Private Const PROBE_RESULT As String = "C:\cadmpeg-repro\probe\TempProbe-result.txt"
' Shown only when the file holds the name. Saving again writes it again.
Private Const NAME_NOTE As String = "Saving the file again does not remove it. A Windows account with a neutral name should keep it out; that is not tested."
Private app As Object
' PDF decode and inflate (in VBA, 2026.12.02.1): the deflate stream, its reading position and bit buffer, the output, and the two Huffman codes.
Private zlibIn() As Byte
Private zlibPos As Long
Private zlibEnd As Long
Private zlibBitBuf As Long
Private zlibBitCnt As Long
Private zlibOut() As Byte
Private zlibOutLen As Long
Private zlibLimit As Long
Private zlibLens(0 To 319) As Long
Private zlibLenCount(0 To 15) As Long
Private zlibLenSym(0 To 287) As Long
Private zlibDistCount(0 To 15) As Long
Private zlibDistSym(0 To 29) As Long
' The compressed parts still to read (with depth, name and the ranges that inflated), the masked places of a path hit,
' the names to look for, and the user-name result of the last file.
Private nativeQueue As Collection
Private nativeDepths As Collection
Private nativeLabels As Collection
Private nativeHoles As Collection
Private nativePlaces As String
Private nativeForm(0 To 31) As String
Private nativeCode(0 To 31, 0 To 767) As Long
Private nativeCodes(0 To 31) As Long
Private nativeOwn(0 To 31) As Boolean
Private nativeStated(0 To 31) As Boolean
Private nativeForms As Long
Private nativeKind As String
Private nativeHeldOwn As Boolean
Private nativeHeldStated As Boolean
Private nativeHeldIn As String

Public Sub main()
    Dim problem As String, templates As String, icon As Long, reason As String, verdict As String, shown As String, nameResult As String, temp As String, revision As String, channel As Integer
    On Error GoTo Failed
    Set app = Application.SldWorks
    revision = CStr(app.RevisionNumber())
    MakeFolder "C:\cadmpeg-repro"
    MakeFolder PROBE_FOLDER
    ' The templates come first: the user-name result shown below is the saved part's.
    templates = TemplateNotes()
    problem = SaveProbe()
    If Len(problem) > 0 Then
        verdict = "FAIL: the probe part was not made (" & problem & ")."
    Else
        reason = NativeFileReason(PROBE_FILE, Environ$("USERNAME"))
        If Len(reason) = 0 Then
            verdict = "PASS: no personal path in the saved part"
        Else
            verdict = "FAIL: the saved part holds " & reason & ". Do not upload files saved this way."
            If Len(templates) = 0 Then verdict = verdict & " Your default templates hold none."
        End If
        nameResult = vbCrLf & vbCrLf & "User name: " & NativeNameText()
        If nativeKind = "held" Then nameResult = nameResult & " " & NAME_NOTE
    End If
    temp = LCase$(Replace(Environ$("TEMP"), "/", "\"))
    If Right$(temp, 1) = "\" Then temp = Left$(temp, Len(temp) - 1)
    If temp = "c:\cadmpeg-repro\tmp" Then
        verdict = verdict & vbCrLf & vbCrLf & "TEMP points at C:\cadmpeg-repro\tmp (SolidWorks was started by the launcher)."
    Else
        verdict = verdict & vbCrLf & vbCrLf & "TEMP does NOT point at C:\cadmpeg-repro\tmp: close SolidWorks and start it with Start-SolidWorks-Clean.cmd."
    End If
    verdict = verdict & nameResult & templates & vbCrLf & vbCrLf & "TempProbe 2026.12.22.5, SolidWorks revision " & revision
    On Error Resume Next
    channel = FreeFile
    Open PROBE_RESULT For Output As #channel
    Print #channel, verdict
    Close #channel
    On Error GoTo 0
    icon = vbInformation
    If Left$(verdict, 4) = "FAIL" Or InStr(verdict, "NOT point") > 0 Then icon = vbExclamation
    ' A message box shows about 1,000 characters.
    shown = verdict
    If Len(shown) > 950 Then shown = Left$(shown, 850) & " ..." & vbCrLf & vbCrLf & "The whole text is in C:\cadmpeg-repro\probe\TempProbe-result.txt"
    MsgBox shown, icon, "TempProbe"
    Exit Sub
Failed:
    MsgBox "FAIL: TempProbe stopped with error " & CStr(Err.Number) & ". Nothing was checked." & vbCrLf & "TempProbe 2026.12.22.5", vbExclamation, "TempProbe"
End Sub

Private Function TemplateNotes() As String
    ' One line for each default template that holds a personal path (every new file made from it inherits the path) or a user name.
    ' It names the kind of template and shows a path with every name in it masked. The templates are only read.
    Dim i As Long, path As String, reason As String, notes As String, kind As String
    On Error Resume Next
    For i = 8 To 10
        path = "": reason = ""
        path = CStr(app.GetUserPreferenceStringValue(i))
        If Len(path) > 0 Then
            kind = Choose(i - 7, "part", "assembly", "drawing")
            nativeKind = ""
            If Len(Dir$(path)) > 0 Then reason = NativeFileReason(path, Environ$("USERNAME"))
            If Len(reason) > 0 Then notes = notes & vbCrLf & vbCrLf & "Your default " & kind & " template holds " & reason & ". New files made from it inherit that."
            If nativeKind = "held" Then notes = notes & vbCrLf & vbCrLf & "Your default " & kind & " template, user name: " & NativeNameText()
        End If
    Next i
    Err.Clear
    TemplateNotes = notes
End Function

Private Sub MakeFolder(ByVal path As String)
    On Error Resume Next
    MkDir path
    Err.Clear
End Sub

Private Function NewPartDocument() As Object
    ' The default part template, then the one SolidWorks names itself, then NewPart.
    Dim template As String, made As Object
    On Error Resume Next
    template = CStr(app.GetUserPreferenceStringValue(8))
    If Len(template) > 0 Then Set made = app.NewDocument(template, 0, 0, 0)
    If made Is Nothing Then
        template = CStr(app.GetDocumentTemplate(1, "", 0, 0, 0))
        If Len(template) > 0 Then Set made = app.NewDocument(template, 0, 0, 0)
    End If
    If made Is Nothing Then Set made = app.NewPart()
    Err.Clear
    Set NewPartDocument = made
End Function

Private Function SaveProbe() As String
    ' "" when the block was made and saved, else the step that did not work (never a path).
    Dim doc As Object, feature As Object, sketch As Object, made As Object, errors As Long, warnings As Long, saved As Boolean
    Dim oldInput As Boolean
    On Error GoTo Failed
    Set doc = NewPartDocument()
    If doc Is Nothing Then SaveProbe = "no part template": Exit Function
    oldInput = app.GetUserPreferenceToggle(10)
    app.SetUserPreferenceToggle 10, False
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefPlane" Then Exit Do
        Set feature = feature.GetNextFeature()
    Loop
    If feature Is Nothing Then SaveProbe = "no reference plane": GoTo Done
    feature.Select2 False, 0
    doc.SketchManager.InsertSketch True
    doc.SketchManager.CreateCenterRectangle 0, 0, 0, 0.005, 0.005, 0
    doc.SketchManager.InsertSketch True
    doc.ClearSelection2 True
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "ProfileFeature" Then Set sketch = feature
        Set feature = feature.GetNextFeature()
    Loop
    If sketch Is Nothing Then SaveProbe = "no sketch": GoTo Done
    sketch.Select2 False, 0
    Set made = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    If made Is Nothing Then SaveProbe = "the extrude failed": GoTo Done
    doc.SummaryInfo(2) = "Fixture Builder"
    doc.SummaryInfo(3) = ""
    doc.SummaryInfo(4) = ""
    saved = doc.Extension.SaveAs(PROBE_FILE, 0, 1, Nothing, errors, warnings)
    If Not saved Or errors <> 0 Then SaveProbe = "SaveAs error " & CStr(errors)
Done:
    On Error Resume Next
    app.SetUserPreferenceToggle 10, oldInput
    app.CloseDoc doc.GetTitle()
    Err.Clear
    Exit Function
Failed:
    SaveProbe = "error " & CStr(Err.Number)
    Resume Done
End Function

Private Function ZlibPow2(ByVal n As Long) As Long
    ZlibPow2 = CLng(2 ^ n)
End Function

Private Function ZlibBits(ByVal need As Long) As Long
    ' The next need bits of the deflate stream, least significant first (the same reading as zlib's puff.c).
    Dim value As Long
    value = zlibBitBuf
    Do While zlibBitCnt < need
        If zlibPos > zlibEnd Then Err.Raise 5, , "inflate: out of input"
        value = value Or (CLng(zlibIn(zlibPos)) * ZlibPow2(zlibBitCnt))
        zlibPos = zlibPos + 1
        zlibBitCnt = zlibBitCnt + 8
    Loop
    zlibBitBuf = value \ ZlibPow2(need)
    zlibBitCnt = zlibBitCnt - need
    ZlibBits = value And (ZlibPow2(need) - 1)
End Function

Private Sub ZlibPut(ByVal b As Long)
    If zlibOutLen >= zlibLimit Then Err.Raise 5, , "inflate: size"
    If zlibOutLen > UBound(zlibOut) Then ReDim Preserve zlibOut(0 To zlibOutLen * 2 + 1023)
    zlibOut(zlibOutLen) = CByte(b)
    zlibOutLen = zlibOutLen + 1
End Sub

Private Function ZlibBuild(ByRef count() As Long, ByRef symbol() As Long, ByVal start As Long, ByVal n As Long) As Long
    ' A canonical Huffman code from the lengths zlibLens(start ...): count per length, symbols in order. Returns the unused code space (0 = complete).
    Dim offs(0 To 15) As Long, i As Long, slack As Long
    For i = 0 To 15
        count(i) = 0
    Next i
    For i = 0 To n - 1
        count(zlibLens(start + i)) = count(zlibLens(start + i)) + 1
    Next i
    slack = 1
    For i = 1 To 15
        slack = slack * 2 - count(i)
        If slack < 0 Then Err.Raise 5, , "inflate: over-subscribed code"
    Next i
    offs(1) = 0
    For i = 1 To 14
        offs(i + 1) = offs(i) + count(i)
    Next i
    For i = 0 To n - 1
        If zlibLens(start + i) <> 0 Then
            symbol(offs(zlibLens(start + i))) = i
            offs(zlibLens(start + i)) = offs(zlibLens(start + i)) + 1
        End If
    Next i
    ZlibBuild = slack
End Function

Private Function ZlibDecode(ByRef count() As Long, ByRef symbol() As Long) As Long
    Dim code As Long, first As Long, idx As Long, length As Long, cnt As Long
    For length = 1 To 15
        code = code Or ZlibBits(1)
        cnt = count(length)
        If code - cnt < first Then
            ZlibDecode = symbol(idx + (code - first))
            Exit Function
        End If
        idx = idx + cnt
        first = (first + cnt) * 2
        code = code * 2
    Next length
    Err.Raise 5, , "inflate: bad code"
End Function

Private Sub ZlibCodes()
    Dim sym As Long, length As Long, dist As Long, k As Long
    Dim lenBase As Variant, lenExtra As Variant, distBase As Variant, distExtra As Variant
    lenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
    lenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
    distBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
    distExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
    Do
        sym = ZlibDecode(zlibLenCount, zlibLenSym)
        If sym < 256 Then
            ZlibPut sym
        ElseIf sym = 256 Then
            Exit Do
        Else
            sym = sym - 257
            If sym >= 29 Then Err.Raise 5, , "inflate: bad length symbol"
            length = CLng(lenBase(sym)) + ZlibBits(CLng(lenExtra(sym)))
            sym = ZlibDecode(zlibDistCount, zlibDistSym)
            If sym >= 30 Then Err.Raise 5, , "inflate: bad distance symbol"
            dist = CLng(distBase(sym)) + ZlibBits(CLng(distExtra(sym)))
            If dist > zlibOutLen Then Err.Raise 5, , "inflate: distance too far back"
            For k = 1 To length
                ZlibPut zlibOut(zlibOutLen - dist)
            Next k
        End If
    Loop
End Sub

Private Sub ZlibStored()
    Dim length As Long, k As Long
    zlibBitBuf = 0
    zlibBitCnt = 0
    If zlibPos + 3 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
    length = CLng(zlibIn(zlibPos)) + CLng(zlibIn(zlibPos + 1)) * 256&
    If (length Xor (CLng(zlibIn(zlibPos + 2)) + CLng(zlibIn(zlibPos + 3)) * 256&)) <> 65535 Then Err.Raise 5, , "inflate: stored block length"
    zlibPos = zlibPos + 4
    If zlibPos + length - 1 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
    For k = 1 To length
        ZlibPut zlibIn(zlibPos)
        zlibPos = zlibPos + 1
    Next k
End Sub

Private Sub ZlibFixed()
    Dim sym As Long
    For sym = 0 To 143
        zlibLens(sym) = 8
    Next sym
    For sym = 144 To 255
        zlibLens(sym) = 9
    Next sym
    For sym = 256 To 279
        zlibLens(sym) = 7
    Next sym
    For sym = 280 To 287
        zlibLens(sym) = 8
    Next sym
    ZlibBuild zlibLenCount, zlibLenSym, 0, 288
    For sym = 0 To 29
        zlibLens(sym) = 5
    Next sym
    ZlibBuild zlibDistCount, zlibDistSym, 0, 30
    ZlibCodes
End Sub

Private Sub ZlibDynamic()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, rep As Long, prev As Long, slack As Long, order As Variant
    order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
    nlen = ZlibBits(5) + 257
    ndist = ZlibBits(5) + 1
    ncode = ZlibBits(4) + 4
    If nlen > 286 Or ndist > 30 Then Err.Raise 5, , "inflate: too many codes"
    For idx = 0 To 18
        zlibLens(idx) = 0
    Next idx
    For idx = 0 To ncode - 1
        zlibLens(CLng(order(idx))) = ZlibBits(3)
    Next idx
    If ZlibBuild(zlibLenCount, zlibLenSym, 0, 19) <> 0 Then Err.Raise 5, , "inflate: incomplete code-length code"
    idx = 0
    Do While idx < nlen + ndist
        sym = ZlibDecode(zlibLenCount, zlibLenSym)
        If sym < 16 Then
            zlibLens(idx) = sym
            idx = idx + 1
        Else
            prev = 0
            If sym = 16 Then
                If idx = 0 Then Err.Raise 5, , "inflate: repeat with no previous length"
                prev = zlibLens(idx - 1)
                rep = 3 + ZlibBits(2)
            ElseIf sym = 17 Then
                rep = 3 + ZlibBits(3)
            Else
                rep = 11 + ZlibBits(7)
            End If
            If idx + rep > nlen + ndist Then Err.Raise 5, , "inflate: too many lengths"
            Do While rep > 0
                zlibLens(idx) = prev
                idx = idx + 1
                rep = rep - 1
            Loop
        End If
    Loop
    If zlibLens(256) = 0 Then Err.Raise 5, , "inflate: no end-of-block code"
    slack = ZlibBuild(zlibLenCount, zlibLenSym, 0, nlen)
    If slack <> 0 And nlen <> zlibLenCount(0) + zlibLenCount(1) Then Err.Raise 5, , "inflate: incomplete literal code"
    slack = ZlibBuild(zlibDistCount, zlibDistSym, nlen, ndist)
    If slack <> 0 And ndist <> zlibDistCount(0) + zlibDistCount(1) Then Err.Raise 5, , "inflate: incomplete distance code"
    ZlibCodes
End Sub

Private Sub ZlibInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long)
    ' Raw deflate from zlibIn(first .. last) into zlibOut(0 .. zlibOutLen - 1); raises on bad data or more than limit bytes out.
    Dim finalBlock As Long, kind As Long
    zlibPos = first
    zlibEnd = last
    zlibBitBuf = 0
    zlibBitCnt = 0
    zlibOutLen = 0
    zlibLimit = limit
    ReDim zlibOut(0 To 4095)
    Do
        finalBlock = ZlibBits(1)
        kind = ZlibBits(2)
        Select Case kind
            Case 0
                ZlibStored
            Case 1
                ZlibFixed
            Case 2
                ZlibDynamic
            Case Else
                Err.Raise 5, , "inflate: bad block type"
        End Select
    Loop While finalBlock = 0
End Sub

Private Function ZlibAdlerMatches(ByVal at As Long) As Boolean
    ' True when the Adler-32 of zlibOut equals the four big-endian bytes at zlibIn(at ...).
    Dim a As Long, b As Long, i As Long
    a = 1
    b = 0
    For i = 0 To zlibOutLen - 1
        a = (a + zlibOut(i)) Mod 65521
        b = (b + a) Mod 65521
    Next i
    ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))
End Function

' ---------------------------------------------------------------- personal paths inside saved SolidWorks files
' SolidWorks stamps its Windows TEMP folder and other paths into each native file, mostly in compressed parts. NativeFileReason reads a
' saved .sld* file, inflates every block frame, wrapped member and zlib stream it finds (streams inside streams too) and searches raw and
' inflated bytes, ASCII and UTF-16LE, for a Users\<name> folder that is not a shared one, and for OneDrive. "" is a PASS. A block that does
' not inflate, or a file in which nothing does, fails: this check never passes what it could not read. Same rules as the Python twin.
Private Function NativeUnit(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Long
    ' The character at a byte offset (wide 1: a byte, wide 2: a UTF-16LE unit), ASCII letters lower-cased; -1 past the end.
    Dim code As Long
    code = -1
    If at >= 0 And at + wide <= length Then
        code = data(at)
        If wide = 2 Then code = code + 256& * data(at + 1)
        If code >= 65 And code <= 90 Then code = code + 32
    End If
    NativeUnit = code
End Function

Private Function NativeWord(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal word As String) As Boolean
    Dim k As Long
    For k = 1 To Len(word)
        If NativeUnit(data, length, at + (k - 1) * wide, wide) <> AscW(Mid$(word, k, 1)) Then Exit Function
    Next k
    NativeWord = True
End Function

Private Function NativeSlash(ByVal code As Long) As Boolean
    NativeSlash = (code = 47 Or code = 92)
End Function

Private Function NativePersonalName(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Boolean
    ' at: just past "Users". True when a separator and then a folder name that is nobody's shared folder follow.
    Dim code As Long, folderName As String, ended As Boolean
    If Not NativeSlash(NativeUnit(data, length, at, wide)) Then Exit Function
    Do While NativeSlash(NativeUnit(data, length, at, wide))
        at = at + wide
    Loop
    Do While Len(folderName) < 64 And Not ended
        code = NativeUnit(data, length, at, wide)
        Select Case code
            Case -1, 0, 9, 10, 13, 34, 42, 47, 58, 60, 62, 63, 92, 124
                ended = True
            Case Else
                If code > 32767 Then code = code - 65536
                folderName = folderName & ChrW$(code)
                at = at + wide
        End Select
    Loop
    Do While Len(folderName) > 0
        If Right$(folderName, 1) <> " " And Right$(folderName, 1) <> "." Then Exit Do
        folderName = Left$(folderName, Len(folderName) - 1)
    Loop
    If Len(folderName) > 0 Then NativePersonalName = (folderName <> "public" And folderName <> "default" And folderName <> "all users" And folderName <> "shared")
End Function

Private Sub NativeFound(ByRef keys As String, ByVal key As String)
    If InStr(keys, "|" & key & "|") = 0 Then keys = keys & "|" & key & "|"
End Sub

Private Sub NativeOnce(ByRef list As String, ByVal item As String)
    ' Adds item to a list whose items each stand between two line feeds.
    If Len(list) = 0 Then list = vbLf
    If InStr(list, vbLf & item & vbLf) = 0 Then list = list & item & vbLf
End Sub

Private Function NativeListed(ByVal list As String, ByVal separator As String) As String
    ' The first 5 items of the list, and how many more there are.
    Dim items As Variant, i As Long, result As String
    If Len(list) < 3 Then Exit Function
    items = Split(Mid$(list, 2, Len(list) - 2), vbLf)
    For i = 0 To UBound(items)
        If i < 5 Then result = result & IIf(i > 0, separator, "") & items(i)
    Next i
    If UBound(items) >= 5 Then result = result & " (and " & CStr(UBound(items) + 1 - 5) & " more)"
    NativeListed = result
End Function

Private Function NativeMasked(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As String
    ' The path around a Users folder with every name in it masked: only its depth stays visible. at: the separator before "Users".
    Dim drive As Long, code As Long, i As Long, inside As Boolean, result As String
    drive = NativeUnit(data, length, at - 2 * wide, wide)
    result = "...\Users"
    If NativeUnit(data, length, at - wide, wide) = 58 And drive >= 97 And drive <= 122 Then result = Chr$(drive - 32) & ":\Users"
    at = at + 6 * wide
    For i = 1 To 260
        code = NativeUnit(data, length, at, wide)
        Select Case code
            Case 47, 92
                inside = False
            Case -1 To 31, 34, 42, 58, 60, 62, 63, 124
                Exit For
            Case Else
                If Not inside Then result = result & "\*****"
                inside = True
        End Select
        at = at + wide
    Next i
    NativeMasked = result
End Function

Private Sub NativeRules(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByRef places As String, ByVal label As String)
    Dim i As Long, wide As Long
    For i = 0 To length - 1
        Select Case data(i)
            Case 111, 79
                For wide = 1 To 2
                    If NativeWord(data, length, i, wide, "onedrive") Then
                        NativeFound keys, "onedrive"
                        NativeOnce places, label & ": ...OneDrive..."
                    End If
                Next wide
            Case 47, 92
                For wide = 1 To 2
                    If NativeSlash(NativeUnit(data, length, i, wide)) Then
                        If NativeWord(data, length, i + wide, wide, "users") Then
                            If NativePersonalName(data, length, i + 6 * wide, wide) Then
                                NativeFound keys, "users"
                                NativeOnce places, label & ": " & NativeMasked(data, length, i, wide)
                            End If
                        End If
                    End If
                Next wide
        End Select
    Next i
End Sub

Private Function NativeU32(ByRef data() As Byte, ByVal at As Long) As Double
    NativeU32 = data(at) + 256# * data(at + 1) + 65536# * data(at + 2) + 16777216# * data(at + 3)
End Function

Private Function NativeInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long, ByVal wrapped As Boolean) As Boolean
    ' A complete raw deflate (or, wrapped, zlib with its checksum) stream at zlibIn(first .. last): True leaves it in zlibOut.
    On Error GoTo Failed
    If wrapped Then
        If last - first < 6 Then Exit Function
        If (zlibIn(first) And 15) <> 8 Or (zlibIn(first) \ 16) > 7 Or ((zlibIn(first) * 256& + zlibIn(first + 1)) Mod 31) <> 0 Or (zlibIn(first + 1) And 32) <> 0 Then Exit Function
        ZlibInflate first + 2, last, limit
        If zlibPos + 3 > last Then Exit Function
        NativeInflate = ZlibAdlerMatches(zlibPos)
    Else
        ZlibInflate first, last, limit
        NativeInflate = True
    End If
    Exit Function
Failed:
    Err.Clear
    NativeInflate = False
End Function

Private Sub NativeKeep(ByVal depth As Long, ByVal label As String, ByVal holes As Collection, ByVal first As Long, ByVal after As Long)
    ' zlibOut goes on the queue. Its compressed bytes, first up to after, are a hole for the user-name search: it reads them inflated only.
    Dim kept() As Byte
    If zlibOutLen = 0 Then
        nativeQueue.Add Empty
    Else
        ReDim Preserve zlibOut(0 To zlibOutLen - 1)
        kept = zlibOut
        nativeQueue.Add kept
    End If
    nativeDepths.Add depth
    nativeLabels.Add label
    holes.Add first
    holes.Add after
End Sub

Private Function NativeFrameName(ByRef data() As Byte, ByVal first As Long, ByVal size As Long) As Boolean
    ' A block's stored name with its nibbles swapped back is printable ASCII: the frame is a real one.
    Dim i As Long, code As Long
    If size = 0 Then Exit Function
    For i = first To first + size - 1
        code = ((data(i) And 15) * 16) Or (data(i) \ 16)
        If code < 32 Or code >= 127 Then Exit Function
    Next i
    NativeFrameName = True
End Function

Private Function NativeLabel(ByVal parent As String, ByRef data() As Byte, ByVal first As Long, ByVal size As Long) As String
    ' What a compressed part is called in a message: the outermost named block it is in, in plain characters.
    Dim i As Long, code As Long, result As String
    If parent <> "the file itself" And parent <> "an unnamed compressed part" Then NativeLabel = parent: Exit Function
    If Not NativeFrameName(data, first, size) Then NativeLabel = "an unnamed compressed part": Exit Function
    For i = first To first + IIf(size > 60, 60, size) - 1
        code = ((data(i) And 15) * 16) Or (data(i) \ 16)
        Select Case code
            Case 48 To 57, 65 To 90, 97 To 122, 32, 95, 45, 46, 47, 43
                result = result & Chr$(code)
            Case Else
                result = result & "?"
        End Select
    Next i
    NativeLabel = result
End Function

Private Sub NativeStreams(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByVal holes As Collection, ByVal label As String, ByVal depth As Long)
    ' Every compressed part of data goes on the queue, one level deeper.
    Const CAP As Long = 67108864
    Dim i As Long, skipTo As Long, packed As Double, plain As Double, named As Double, start As Long, good As Boolean, cell As Boolean, entry As Boolean
    zlibIn = data
    For i = 0 To length - 6
        If data(i) = &H14 And i >= skipTo And i + 26 <= length Then
            If data(i + 1) = 0 And data(i + 2) = 6 And data(i + 3) = 0 And data(i + 4) = 8 And data(i + 5) = 0 Then
                packed = NativeU32(data, i + 14)
                plain = NativeU32(data, i + 18)
                named = NativeU32(data, i + 22)
                If packed > 0 And named < 1000 And plain <= CAP And i + 26 + named + packed <= length Then
                    start = i + 26 + CLng(named)
                    good = NativeInflate(start, start + CLng(packed) - 1, CLng(plain), False)
                    If good Then good = (zlibOutLen = plain)
                    If good Then
                        skipTo = start + CLng(packed)
                        NativeKeep depth + 1, NativeLabel(label, data, i + 26, CLng(named)), holes, start, skipTo
                    Else
                        ' A cache cell (+10 is twice +18, +14 half of it) and a directory entry (zeros at +10 and +18) share the marker.
                        cell = (plain > 0 And NativeU32(data, i + 10) = 2 * plain And packed = Int(plain / 2))
                        entry = (NativeU32(data, i + 10) = 0 And plain = 0)
                        If Not cell And Not entry Then
                            If NativeFrameName(data, i + 26, CLng(named)) Then NativeFound keys, "unreadable"
                        End If
                    End If
                End If
            End If
        ElseIf data(i) = &H23 And i + 24 <= length Then
            If data(i + 1) = &H1D And data(i + 2) = &HD5 And data(i + 3) = &H71 And data(i + 4) = &HDA And data(i + 5) = &H81 Then
                If data(i + 6) = &H48 And data(i + 7) = &HA2 And data(i + 8) = &HA8 And data(i + 9) = &H58 And data(i + 10) = &H98 Then
                    If data(i + 11) = &HB2 And data(i + 12) = &H1B And data(i + 13) = &H89 And data(i + 14) = &HEF And data(i + 15) = &H99 Then
                        plain = NativeU32(data, i + 16)
                        packed = NativeU32(data, i + 20)
                        If packed > 0 And packed <= length - i - 24 And plain > 0 And plain <= CAP Then
                            If NativeInflate(i + 24, i + 23 + CLng(packed), CLng(plain), True) Then
                                If zlibOutLen = plain Then NativeKeep depth + 1, NativeLabel(label, data, 0, 0), holes, i + 24, i + 24 + CLng(packed)
                            End If
                        End If
                    End If
                End If
            End If
        End If
        If data(i) = &H78 And i < length - 6 Then
            Select Case data(i + 1)
                Case &H1, &H5E, &H9C, &HDA
                    If NativeInflate(i, length - 1, CAP, True) Then
                        If zlibOutLen > 0 Then NativeKeep depth + 1, NativeLabel(label, data, 0, 0), holes, i, zlibPos + 4
                    End If
            End Select
        End If
    Next i
End Sub

Private Function NativeReasonText(ByVal keys As String) As String
    Dim result As String
    If InStr(keys, "|read|") > 0 Then result = result & "; the file could not be read"
    If InStr(keys, "|old|") > 0 Then result = result & "; an old file container this check cannot read"
    If InStr(keys, "|users|") > 0 Then result = result & "; a personal folder path (a Users\<name> folder)"
    If InStr(keys, "|onedrive|") > 0 Then result = result & "; a OneDrive folder path"
    If InStr(keys, "|unreadable|") > 0 Then result = result & "; a compressed part this check could not read"
    If InStr(keys, "|nostream|") > 0 Then result = result & "; no compressed part this check can read (an unknown file format)"
    If Len(result) > 0 Then result = Mid$(result, 3)
    NativeReasonText = result
End Function

' ---- The user name: a second check with its own result. Only a whole field counts, never a name inside a text or in chance bytes.
Private Function NativeChar(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByRef size As Long) As Long
    ' The character at a byte offset, UTF-8 (wide 1) or UTF-16LE (wide 2), and its size in bytes. -1 past the end, U+FFFD for bytes that are none.
    Dim code As Long, more As Long, i As Long
    size = wide
    NativeChar = -1
    If at < 0 Or at + wide > length Then Exit Function
    code = data(at)
    If wide = 2 Then
        code = code + 256& * data(at + 1)
        If code >= &HD800& And code <= &HDFFF& Then
            NativeChar = &HFFFD&
            If code > &HDBFF& Or at + 4 > length Then Exit Function
            more = data(at + 2) + 256& * data(at + 3)
            If more < &HDC00& Or more > &HDFFF& Then Exit Function
            size = 4
            code = &H10000 + (code - &HD800&) * 1024 + more - &HDC00&
        End If
    ElseIf code > 127 Then
        NativeChar = &HFFFD&
        If code < &HC2 Or code > &HF4 Then Exit Function
        more = 1 - (code >= &HE0) - (code >= &HF0)
        If at + more >= length Then Exit Function
        code = code And IIf(more = 1, 31, IIf(more = 2, 15, 7))
        For i = 1 To more
            If (data(at + i) And &HC0) <> &H80 Then Exit Function
            code = code * 64 + (data(at + i) And 63)
        Next i
        size = more + 1
    End If
    NativeChar = code
End Function

Private Function NativeChr(ByVal code As Long) As String
    If code > 65535 Then
        NativeChr = NativeChr(&HD800& + (code - &H10000) \ 1024) & NativeChr(&HDC00& + (code - &H10000) Mod 1024)
    ElseIf code > 32767 Then
        NativeChr = ChrW$(code - 65536)
    Else
        NativeChr = ChrW$(code)
    End If
End Function

Private Function NativeFold(ByVal code As Long) As Long
    ' A character in lower case.
    If code >= 128 And code <= 65535 Then
        code = AscW(LCase$(NativeChr(code))) And 65535
    ElseIf code >= 65 And code <= 90 Then
        code = code + 32
    End If
    NativeFold = code
End Function

Private Function NativeFolded(ByVal text As String) As String
    Dim i As Long, result As String
    For i = 1 To Len(text)
        result = result & NativeChr(NativeFold(AscW(Mid$(text, i, 1)) And 65535))
    Next i
    NativeFolded = result
End Function

Private Function NativeBlank(ByVal code As Long) As Boolean
    ' XML white space.
    NativeBlank = (code = 9 Or code = 10 Or code = 13 Or code = 32)
End Function

Private Function NativeTrim(ByVal text As String) As String
    Do While Len(text) > 0
        If Not NativeBlank(AscW(text)) Then Exit Do
        text = Mid$(text, 2)
    Loop
    Do While Len(text) > 0
        If Not NativeBlank(AscW(Right$(text, 1))) Then Exit Do
        text = Left$(text, Len(text) - 1)
    Loop
    NativeTrim = text
End Function

Private Function NativeSlice(ByRef data() As Byte, ByVal at As Long, ByVal after As Long, ByVal wide As Long, ByVal limit As Long) As String
    ' Up to limit characters from at, before after, stopped by a control character.
    Dim code As Long, size As Long, i As Long, result As String
    For i = 1 To limit
        code = NativeChar(data, after, at, wide, size)
        If code < 9 Then Exit For
        result = result & NativeChr(code)
        at = at + size
    Next i
    NativeSlice = result
End Function

Private Function NativeAttribute(ByVal tag As String, ByVal word As String) As String
    ' The quoted value behind word= in the text of an XML tag, or "".
    Dim at As Long, rest As String, mark As String, finish As Long
    at = InStr(1, LCase$(tag), word)
    Do While at > 0
        rest = NativeTrim(Mid$(tag, at + Len(word)))
        If Left$(rest, 1) = "=" Then
            rest = NativeTrim(Mid$(rest, 2))
            mark = Left$(rest, 1)
            If mark = """" Or mark = "'" Then
                finish = InStr(2, rest, mark)
                If finish > 0 Then NativeAttribute = Mid$(rest, 2, finish - 2): Exit Function
            End If
        End If
        at = InStr(at + 1, LCase$(tag), word)
    Loop
End Function

Private Function NativeStatedName(ByRef data() As Byte, ByVal length As Long, ByVal start As Long, ByVal after As Long, ByVal wide As Long, ByVal word As String) As String
    ' The value that belongs to a "last saved by" word at start in XML: an attribute, the element's text, or the next element's.
    Dim at As Long, code As Long, inText As Boolean, rest As String, closings As Long, tag As String, finish As Long, found As String
    at = start - wide
    Do
        code = NativeUnit(data, length, at, wide)
        If code = 60 Then Exit Do
        If code < 9 Or start - at > 400 * wide Then Exit Function
        If code = 62 Then inText = True
        at = at - wide
    Loop
    rest = NativeSlice(data, after, length, wide, 1024)
    If inText Then
        If Left$(rest, 2) <> "</" Then Exit Function
        closings = 1
    Else
        tag = NativeSlice(data, at + wide, start, wide, 400)
        finish = InStr(rest, ">")
        If Left$(tag, 1) = "/" Or finish = 0 Then Exit Function
        tag = tag & word & Left$(rest, finish - 1)
        found = NativeAttribute(tag, word)
        If Len(found) = 0 Then found = NativeAttribute(tag, "value")
        If Len(found) > 0 Or Right$(tag, 1) = "/" Then NativeStatedName = found: Exit Function
        rest = Mid$(rest, finish + 1)
    End If
    Do While InStr(rest, "<") > 0
        found = NativeTrim(Left$(rest, InStr(rest, "<") - 1))
        If Len(found) > 0 Then NativeStatedName = found: Exit Function
        rest = Mid$(rest, InStr(rest, "<") + 1)
        If Left$(rest, 1) = "/" Then
            closings = closings - 1
            If closings < 0 Then Exit Function
        End If
        If InStr(rest, ">") = 0 Then Exit Function
        rest = Mid$(rest, InStr(rest, ">") + 1)
    Loop
End Function

Private Sub NativeAddForm(ByVal folded As String, ByVal own As Boolean)
    Dim n As Long, i As Long, code As Long, more As Long
    For n = 0 To nativeForms - 1
        If nativeForm(n) = folded Then Exit For
    Next n
    If n = nativeForms Then
        If n > UBound(nativeForm) Or Len(folded) > 768 Then Exit Sub
        nativeForm(n) = folded
        nativeOwn(n) = False
        nativeStated(n) = False
        nativeCodes(n) = 0
        i = 1
        Do While i <= Len(folded)
            code = AscW(Mid$(folded, i, 1)) And 65535
            If code >= &HD800& And code <= &HDBFF& And i < Len(folded) Then
                more = AscW(Mid$(folded, i + 1, 1)) And 65535
                code = &H10000 + (code - &HD800&) * 1024 + more - &HDC00&
                i = i + 1
            End If
            nativeCode(n, nativeCodes(n)) = code
            nativeCodes(n) = nativeCodes(n) + 1
            i = i + 1
        Loop
        nativeForms = n + 1
    End If
    If own Then nativeOwn(n) = True Else nativeStated(n) = True
End Sub

Private Sub NativeAddName(ByVal text As String, ByVal own As Boolean)
    ' Adds a name to look for in each way XML can spell it. A neutral or impossible name is left out.
    Dim plain As String, folded As String, escaped As String, i As Long, code As Long
    text = NativeTrim(text)
    plain = Replace(Replace(Replace(Replace(Replace(text, "&lt;", "<"), "&gt;", ">"), "&quot;", """"), "&apos;", "'"), "&amp;", "&")
    folded = NativeFolded(plain)
    If Len(plain) = 0 Or Len(plain) > 128 Then Exit Sub
    ' A stated "SW-..." is the next property's name, not a person's.
    If Not own And Left$(folded, 3) = "sw-" Then Exit Sub
    If InStr("|user|admin|administrator|owner|public|default|fixture builder|builder|test|cad|solidworks|", "|" & folded & "|") > 0 Then Exit Sub
    For i = 1 To Len(plain)
        code = AscW(Mid$(plain, i, 1)) And 65535
        If code < 32 Or code = &HFFFD& Then Exit Sub
    Next i
    escaped = Replace(Replace(Replace(plain, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
    NativeAddForm folded, own
    NativeAddForm NativeFolded(text), own
    NativeAddForm NativeFolded(escaped), own
    NativeAddForm NativeFolded(Replace(escaped, "'", "&apos;")), own
End Sub

Private Sub NativeStatedNames(ByRef data() As Byte, ByVal length As Long)
    ' Adds the names these bytes state in lastModifiedBy and SW-Last Saved By.
    Dim i As Long, wide As Long, word As Variant
    For i = 0 To length - 1
        Select Case data(i)
            Case 76, 108, 83, 115
                For wide = 1 To 2
                    For Each word In Array("lastmodifiedby", "sw-last saved by", "sw-last_saved_by", "sw-lastsavedby")
                        If NativeWord(data, length, i, wide, CStr(word)) Then NativeAddName NativeStatedName(data, length, i, i + Len(word) * wide, wide, CStr(word)), False
                    Next word
                Next wide
        End Select
    Next i
End Sub

Private Function NativeSpace(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal direction As Long) As Long
    ' The first offset from at, in a direction, that is not XML white space.
    Do While NativeBlank(NativeUnit(data, length, at, wide))
        at = at + direction * wide
    Loop
    NativeSpace = at
End Function

Private Function NativeLetter(ByVal code As Long) As Boolean
    ' A character an XML name can end with.
    NativeLetter = ((code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or code = 45 Or code = 46 Or code = 95 Or code > 127)
End Function

Private Function NativeTagBefore(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Boolean
    ' at: a ">". True when it ends an opening XML tag.
    Dim back As Long, code As Long
    For back = 1 To 399
        code = NativeUnit(data, length, at - back * wide, wide)
        If code = 60 Then
            If back > 1 Then NativeTagBefore = NativeLetter(NativeUnit(data, length, at - (back - 1) * wide, wide))
            Exit Function
        End If
        If code < 9 Or code = 62 Then Exit Function
    Next back
End Function

Private Function NativePlainLeft(ByRef data() As Byte, ByVal at As Long) As Boolean
    ' What ends at this offset is no chance: the start of the data, a zero byte or a length-prefixed ASCII string.
    Dim size As Long
    If at <= 0 Then NativePlainLeft = True: Exit Function
    If data(at - 1) = 0 Then NativePlainLeft = True: Exit Function
    For size = 1 To 64
        If at - size - 1 < 0 Then Exit Function
        If data(at - size) < 32 Or data(at - size) >= 127 Then Exit Function
        If size > 2 And data(at - size - 1) = size Then NativePlainLeft = True: Exit Function
    Next size
End Function

Private Function NativePlainRight(ByRef data() As Byte, ByVal length As Long, ByVal at As Long) As Boolean
    ' What begins at this offset is no chance: the end of the data, a zero byte or a length-prefixed string.
    Dim size As Long, i As Long
    If at >= length Then NativePlainRight = True: Exit Function
    size = data(at)
    If size = 0 Then NativePlainRight = True: Exit Function
    If size = 255 And at + 3 <= length Then
        NativePlainRight = (data(at + 1) = 254 And data(at + 2) = 255)
        Exit Function
    End If
    If size < 3 Or size > 64 Or at + 1 + size > length Then Exit Function
    For i = at + 1 To at + size
        If data(i) < 32 Or data(i) >= 127 Then Exit Function
    Next i
    NativePlainRight = True
End Function

Private Function NativeField(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal after As Long, ByVal wide As Long) As Boolean
    ' The text at .. after, which equals a name, is a whole field: an XML element or attribute value, or a length-prefixed string.
    Dim before As Long, behind As Long, quote As Long, size As Long, prefix As Variant, stated As Double, score As Long, near As Long, finish As Long, k As Long, fits As Boolean
    before = NativeSpace(data, length, at - wide, wide, -1)
    behind = NativeSpace(data, length, after, wide, 1)
    If NativeUnit(data, length, before, wide) = 62 And NativeUnit(data, length, behind, wide) = 60 And NativeUnit(data, length, behind + wide, wide) = 47 Then
        If NativeTagBefore(data, length, before, wide) Then NativeField = True: Exit Function
    End If
    quote = NativeUnit(data, length, at - wide, wide)
    If (quote = 34 Or quote = 39) And NativeUnit(data, length, after, wide) = quote Then
        before = NativeSpace(data, length, at - 2 * wide, wide, -1)
        If NativeUnit(data, length, before, wide) = 61 Then
            If NativeLetter(NativeUnit(data, length, NativeSpace(data, length, before - wide, wide, -1), wide)) Then NativeField = True: Exit Function
        End If
    End If
    size = (after - at) \ wide
    If wide = 2 And at >= 4 Then
        If data(at - 4) = 255 And data(at - 3) = 254 And data(at - 2) = 255 And data(at - 1) = size Then NativeField = True: Exit Function
    End If
    If size < 2 Then Exit Function
    For Each prefix In Array(4, 2, 1)
        If at >= prefix Then
            stated = 0
            For k = 1 To prefix
                stated = stated * 256 + data(at - k)
            Next k
            score = 4 + 4 * prefix + (6 + wide) * size
            finish = after
            fits = (stated = size)
            If stated = size + 1 And NativeUnit(data, length, after, wide) = 0 Then
                ' The length counts the zero that ends the string.
                fits = True
                finish = after + wide
                score = score + 8
            End If
            If fits Then
                near = 0
                If NativePlainLeft(data, at - prefix) Then near = near + 1
                If NativePlainRight(data, length, finish) Then near = near + 1
                ' A one-byte length that is also a character of a text (a space, a line end) needs both neighbors.
                If prefix = 1 And near < 2 And (stated > 31 Or stated = 9 Or stated = 10 Or stated = 13) Then score = 0
                If score + 8 * near >= 36 Then NativeField = True: Exit Function
            End If
        End If
    Next prefix
End Function

Private Function NativeNameAt(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal n As Long) As Long
    ' The offset behind name n when it stands at this offset, in any letter case; else -1.
    Dim k As Long, size As Long
    NativeNameAt = -1
    For k = 0 To nativeCodes(n) - 1
        If NativeFold(NativeChar(data, length, at, wide, size)) <> nativeCode(n, k) Then Exit Function
        at = at + size
    Next k
    NativeNameAt = at
End Function

Private Sub NativeNameSearch(ByRef data() As Byte, ByVal length As Long, ByVal holes As Collection, ByVal label As String)
    ' Whole fields that equal a name, in the bytes outside the compressed parts that inflated.
    Dim starts(0 To 255) As Boolean, n As Long, wide As Long, i As Long, after As Long, h As Long, hole() As Long, edge As Variant, sample As Variant, code As Long
    For n = 0 To nativeForms - 1
        For Each sample In Array(NativeChr(nativeCode(n, 0)), UCase$(NativeChr(nativeCode(n, 0))))
            code = AscW(CStr(sample)) And 65535
            starts(code And 255) = True
            If code < 128 Then
                starts(code) = True
            ElseIf code < &H800 Then
                starts(&HC0 Or (code \ 64)) = True
            ElseIf code >= &HD800& And code <= &HDFFF& Then
                starts(&HF0 Or (nativeCode(n, 0) \ 262144)) = True
            Else
                starts(&HE0 Or (code \ 4096)) = True
            End If
        Next sample
    Next n
    ReDim hole(0 To holes.Count + 1)
    For Each edge In holes
        hole(h) = edge
        h = h + 1
    Next edge
    hole(h) = length
    hole(h + 1) = length
    h = 0
    Do While i < length
        Do While hole(h + 1) <= i
            h = h + 2
        Loop
        If i >= hole(h) Then
            i = hole(h + 1)
        Else
            If starts(data(i)) Then
                For n = 0 To nativeForms - 1
                    For wide = 1 To 2
                        after = NativeNameAt(data, length, i, wide, n)
                        If after > 0 Then
                            If NativeField(data, length, i, after, wide) Then
                                NativeOnce nativeHeldIn, label
                                If nativeOwn(n) Then nativeHeldOwn = True
                                If nativeStated(n) Then nativeHeldStated = True
                            End If
                        End If
                    Next wide
                Next n
            End If
            i = i + 1
        End If
    Loop
End Sub

Private Function NativeWordPart(ByVal character As String) As Boolean
    Dim code As Long
    If Len(character) = 0 Then Exit Function
    code = NativeFold(AscW(character) And 65535)
    NativeWordPart = ((code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or code > 127)
End Function

Private Function NativeHideNames(ByVal text As String) As String
    ' text with every name of the last file in it, as a word of its own, masked.
    Dim n As Long, at As Long, before As String, size As Long
    For n = 0 To nativeForms - 1
        size = Len(nativeForm(n))
        at = InStr(1, NativeFolded(text), nativeForm(n))
        Do While at > 0
            before = ""
            If at > 1 Then before = Mid$(text, at - 1, 1)
            If NativeWordPart(before) Or NativeWordPart(Mid$(text, at + size, 1)) Then
                at = at + 1
            Else
                text = Left$(text, at - 1) & "*****" & Mid$(text, at + size)
                at = at + 5
            End If
            at = InStr(at, NativeFolded(text), nativeForm(n))
        Loop
    Next n
    NativeHideNames = text
End Function

Private Function NativeHideList(ByVal list As String) As String
    Dim item As Variant, result As String
    If Len(list) < 3 Then Exit Function
    For Each item In Split(Mid$(list, 2, Len(list) - 2), vbLf)
        NativeOnce result, NativeHideNames(CStr(item))
    Next item
    NativeHideList = result
End Function

Private Function NativeNameText() As String
    ' The user-name result of the last file in plain words: which parts hold it, never the name.
    Dim result As String, places As Long
    Select Case nativeKind
        Case "held": result = "The file holds {who} ({saved}{places}). That's fine for yourself. If the name says who you are, don't publish the file."
        Case "unread": result = "The user name could not be checked in every part of the file. Treat the file as if it holds your name."
        Case "none": result = "No user name found: neither your Windows user name nor the name in ""last saved by"" is in the file as a field."
        Case "nothing": result = "No user name to look for: your Windows user name is a neutral one, such as user or admin, and the file states no other."
    End Select
    If Len(nativeHeldIn) > 1 Then places = UBound(Split(nativeHeldIn, vbLf)) - 1
    result = Replace(result, "{who}", IIf(nativeHeldOwn, "your Windows user name", "the user name of the person who saved it"))
    result = Replace(result, "{saved}", IIf(nativeHeldStated, "last saved by, in ", "in "))
    result = Replace(result, "{places}", CStr(places) & IIf(places = 1, " place", " places"))
    If places > 0 Then result = result & " Found in: " & NativeListed(nativeHeldIn, ", ") & "."
    NativeNameText = result
End Function

Private Function NativeFileReason(ByVal path As String, ByVal userName As String) As String
    ' Both checks of one saved file. The answer is the path check: "" for a PASS, else what the file holds and where, every name in a path
    ' masked. NativeNameText then says what the user-name check found.
    Dim data() As Byte, keys As String, size As Long, channel As Integer, holes As Collection, reason As String
    Dim at As Long, item As Variant, length As Long, depth As Long, streams As Long, label As String
    On Error GoTo Unread
    nativeKind = "unread"
    nativeHeldOwn = False
    nativeHeldStated = False
    nativeHeldIn = ""
    nativePlaces = ""
    nativeForms = 0
    ' Before the file is read: NativeHideNames then masks the name even when it cannot be.
    NativeAddName userName, True
    channel = FreeFile
    Open path For Binary Access Read As #channel
    size = LOF(channel)
    If size = 0 Then GoTo Unread
    ReDim data(0 To size - 1)
    Get #channel, 1, data
    Close #channel
    channel = 0
    If size >= 8 Then
        If data(0) = &HD0 And data(1) = &HCF And data(2) = &H11 And data(3) = &HE0 And data(4) = &HA1 And data(5) = &HB1 And data(6) = &H1A And data(7) = &HE1 Then NativeFound keys, "old"
    End If
    Set nativeQueue = New Collection
    Set nativeDepths = New Collection
    Set nativeLabels = New Collection
    Set nativeHoles = New Collection
    nativeQueue.Add data
    nativeDepths.Add 0
    nativeLabels.Add "the file itself"
    at = 1
    Do While at <= nativeQueue.Count
        item = nativeQueue.Item(at)
        depth = nativeDepths.Item(at)
        label = nativeLabels.Item(at)
        Set holes = New Collection
        If Not IsEmpty(item) Then
            data = item
            length = UBound(data) + 1
            NativeRules data, length, keys, nativePlaces, label
            NativeStatedNames data, length
            If depth < 3 Then NativeStreams data, length, keys, holes, label, depth
        End If
        nativeHoles.Add holes
        at = at + 1
    Loop
    streams = nativeQueue.Count - 1
    If streams = 0 And InStr(keys, "|old|") = 0 Then NativeFound keys, "nostream"
    ' The names the file states are known only now: a second pass looks for them.
    If nativeForms > 0 Then
        For at = 1 To nativeQueue.Count
            item = nativeQueue.Item(at)
            If Not IsEmpty(item) Then
                data = item
                label = nativeLabels.Item(at)
                Set holes = nativeHoles.Item(at)
                NativeNameSearch data, UBound(data) + 1, holes, label
            End If
        Next at
    End If
    nativePlaces = NativeHideList(nativePlaces)
    nativeHeldIn = NativeHideList(nativeHeldIn)
    If Len(nativeHeldIn) > 0 Then
        nativeKind = "held"
    ElseIf InStr(keys, "|old|") + InStr(keys, "|unreadable|") + InStr(keys, "|nostream|") = 0 Then
        nativeKind = IIf(nativeForms > 0, "none", "nothing")
    End If
    reason = NativeReasonText(keys)
    If Len(nativePlaces) > 0 Then reason = reason & ". Found in " & NativeListed(nativePlaces, "; ")
    NativeFileReason = reason
    NativeForget
    Exit Function
Unread:
    On Error Resume Next
    If channel <> 0 Then Close #channel
    Err.Clear
    nativeKind = "unread"
    nativeHeldIn = ""
    NativeFileReason = NativeReasonText("|read|")
    NativeForget
End Function

Private Sub NativeForget()
    ' The file's bytes leave the memory.
    Set nativeQueue = Nothing
    Set nativeDepths = Nothing
    Set nativeLabels = Nothing
    Set nativeHoles = Nothing
    Erase zlibIn
    Erase zlibOut
End Sub

Private Function NativeTempPersonal(ByVal temp As String) As Boolean
    ' TEMP is under a person's folder or OneDrive: every file this SolidWorks saves would fail the scan.
    Dim data() As Byte, keys As String, places As String
    If Len(temp) = 0 Then Exit Function
    data = temp
    NativeRules data, UBound(data) + 1, keys, places, ""
    NativeTempPersonal = (Len(keys) > 0)
End Function
