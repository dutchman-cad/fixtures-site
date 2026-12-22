Attribute VB_Name = "TempProbe"
Option Explicit
' TempProbe 2026.12.22.4. SolidWorks: Tools > Macro > New, save as C:\cadmpeg-repro\TempProbe.swp, File > Import File, pick
' this .bas. SolidWorks also makes an empty module of its own: open the one with this long text, click inside main, press Run.
' It makes one new part (a 10 mm block), saves it as C:\cadmpeg-repro\probe\TempProbe.SLDPRT, closes it, reads the saved file
' back (compressed parts included) and says PASS or FAIL. It opens, changes and deletes nothing else.
Private Const PROBE_FOLDER As String = "C:\cadmpeg-repro\probe"
Private Const PROBE_FILE As String = "C:\cadmpeg-repro\probe\TempProbe.SLDPRT"
Private Const PROBE_RESULT As String = "C:\cadmpeg-repro\probe\TempProbe-result.txt"
Private Const NAME_NOTE As String = "Your Windows user name is NOT checked, and SolidWorks writes it into the file (last saved by). If it says who you are, do not publish the file."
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

Public Sub main()
    Dim problem As String, templates As String, icon As Long, reason As String, verdict As String, temp As String, revision As String, channel As Integer
    On Error GoTo Failed
    Set app = Application.SldWorks
    revision = CStr(app.RevisionNumber())
    MakeFolder "C:\cadmpeg-repro"
    MakeFolder PROBE_FOLDER
    templates = TemplateNotes()
    problem = SaveProbe()
    If Len(problem) > 0 Then
        verdict = "FAIL: the probe part was not made (" & problem & ")."
    Else
        reason = NativeFileReason(PROBE_FILE)
        If Len(reason) = 0 Then
            verdict = "PASS: no personal path in the saved part" & vbCrLf & vbCrLf & NAME_NOTE
        Else
            verdict = "FAIL: the saved part holds " & reason & ". Do not upload files saved this way."
            If Len(templates) = 0 Then verdict = verdict & " Your default templates hold none."
        End If
    End If
    verdict = verdict & templates
    temp = LCase$(Replace(Environ$("TEMP"), "/", "\"))
    If Right$(temp, 1) = "\" Then temp = Left$(temp, Len(temp) - 1)
    If temp = "c:\cadmpeg-repro\tmp" Then
        verdict = verdict & vbCrLf & vbCrLf & "TEMP points at C:\cadmpeg-repro\tmp (SolidWorks was started by the launcher)."
    Else
        verdict = verdict & vbCrLf & vbCrLf & "TEMP does NOT point at C:\cadmpeg-repro\tmp: close SolidWorks and start it with Start-SolidWorks-Clean.cmd."
    End If
    verdict = verdict & vbCrLf & "TempProbe 2026.12.22.4, SolidWorks revision " & revision
    On Error Resume Next
    channel = FreeFile
    Open PROBE_RESULT For Output As #channel
    Print #channel, verdict
    Close #channel
    On Error GoTo 0
    icon = vbInformation
    If Left$(verdict, 4) = "FAIL" Or InStr(verdict, "NOT point") > 0 Then icon = vbExclamation
    MsgBox verdict, icon, "TempProbe"
    Exit Sub
Failed:
    MsgBox "FAIL: TempProbe stopped with error " & CStr(Err.Number) & ". Nothing was checked." & vbCrLf & "TempProbe 2026.12.22.4", vbExclamation, "TempProbe"
End Sub

Private Function TemplateNotes() As String
    ' One line for each default template that holds a personal path: every new file made from it inherits the path.
    ' It names the kind of template, never the path. The templates are only read.
    Dim i As Long, path As String, reason As String, notes As String
    On Error Resume Next
    For i = 8 To 10
        path = "": reason = ""
        path = CStr(app.GetUserPreferenceStringValue(i))
        If Len(path) > 0 Then
            If Len(Dir$(path)) > 0 Then reason = NativeFileReason(path)
            If Len(reason) > 0 Then notes = notes & vbCrLf & vbCrLf & "Your default " & Choose(i - 7, "part", "assembly", "drawing") & " template holds " & reason & ". New files made from it inherit that."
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

Private Sub NativeRules(ByRef data() As Byte, ByVal length As Long, ByRef keys As String)
    Dim i As Long, wide As Long
    For i = 0 To length - 1
        Select Case data(i)
            Case 111, 79
                For wide = 1 To 2
                    If NativeWord(data, length, i, wide, "onedrive") Then NativeFound keys, "onedrive"
                Next wide
            Case 47, 92
                For wide = 1 To 2
                    If NativeSlash(NativeUnit(data, length, i, wide)) Then
                        If NativeWord(data, length, i + wide, wide, "users") Then
                            If NativePersonalName(data, length, i + 6 * wide, wide) Then NativeFound keys, "users"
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

Private Sub NativeKeep(ByVal queue As Collection, ByVal depths As Collection, ByVal depth As Long)
    Dim kept() As Byte
    If zlibOutLen = 0 Then
        queue.Add Empty
    Else
        ReDim Preserve zlibOut(0 To zlibOutLen - 1)
        kept = zlibOut
        queue.Add kept
    End If
    depths.Add depth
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

Private Sub NativeStreams(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByVal queue As Collection, ByVal depths As Collection, ByVal depth As Long)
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
                        NativeKeep queue, depths, depth + 1
                        skipTo = start + CLng(packed)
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
                                If zlibOutLen = plain Then NativeKeep queue, depths, depth + 1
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
                        If zlibOutLen > 0 Then NativeKeep queue, depths, depth + 1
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

Private Function NativeFileReason(ByVal path As String) As String
    ' "" for a PASS, else what the saved file holds (never the path or the name it holds).
    Dim data() As Byte, keys As String, size As Long, channel As Integer, queue As Collection, depths As Collection
    Dim at As Long, item As Variant, length As Long, depth As Long, streams As Long
    On Error GoTo Unread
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
    Set queue = New Collection
    Set depths = New Collection
    queue.Add data
    depths.Add 0
    at = 1
    Do While at <= queue.Count
        item = queue(at)
        depth = depths(at)
        If Not IsEmpty(item) Then
            data = item
            length = UBound(data) + 1
            NativeRules data, length, keys
            If depth < 3 Then NativeStreams data, length, keys, queue, depths, depth
        End If
        at = at + 1
    Loop
    streams = queue.Count - 1
    If streams = 0 And InStr(keys, "|old|") = 0 Then NativeFound keys, "nostream"
    NativeFileReason = NativeReasonText(keys)
    Exit Function
Unread:
    On Error Resume Next
    If channel <> 0 Then Close #channel
    Err.Clear
    NativeFileReason = NativeReasonText("|read|")
End Function

Private Function NativeTempPersonal(ByVal temp As String) As Boolean
    ' TEMP is under a person's folder or OneDrive: every file this SolidWorks saves would fail the scan.
    Dim data() As Byte, keys As String
    If Len(temp) = 0 Then Exit Function
    data = temp
    NativeRules data, UBound(data) + 1, keys
    NativeTempPersonal = (Len(keys) > 0)
End Function
