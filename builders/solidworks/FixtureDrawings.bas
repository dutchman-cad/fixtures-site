Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.12.22.4 (the drawings package). It opens the parts read-only and never writes into that folder.
' Privacy: the drawings go into a new folder in the builder's neutral output root (Public, Documents, FixtureBuilder), never beside a run in a personal
' folder, and the run folder it reads must itself be neutral, because a part keeps its own save path and a drawing keeps the part's. Same checks,
' notice, neutral summary fields, scrub and sweep as the builder (one text: PersonalPathReason, NoticeStep, PrivacyScrub, PrivacySweep).
' No PowerShell, no terminal: the zip is written by the macro itself.
Private Const swInputDimValOnCreate As Long = 10
Private Const swShowErrorsEveryRebuild As Long = 77
Private Const swWarnSaveUpdateErrors As Long = 329
Private Const swRebuildErrorAction As Long = 306
Private Const swContinueResponse_Stop As Long = 1
Private Const swDefaultTemplatePart As Long = 8
Private Const swDefaultTemplateAssembly As Long = 9
Private Const swDefaultTemplateDrawing As Long = 10
Private Const swFileLocationsDocumentTemplates As Long = 6
Private Const swDocASSEMBLY As Long = 2
Private Const swOpenDocOptions_Silent As Long = 1
Private Const swDocPART As Long = 1
Private Const swViewEntityType_Edge As Long = 1
Private Const swDxfVersion As Long = 0
Private Const swDxfFormat_R2000 As Long = 3
Private Const swViewEntityType_SilhouetteEdge As Long = 4
Private Const swDelete_Absorbed As Long = 2
Private Const swDetailingNoOptionSpecified As Long = 0
Private Const swOpenDocOptions_ReadOnly As Long = 2
Private Const swCustomInfoText As Long = 30
Private Const swCustomPropertyReplaceValue As Long = 2
Private Const swCustomInfoGetResult_NotPresent As Long = 1
Private Const swBomType_TopLevelOnly As Long = 2
Private Const swNumberingType_Detailed As Long = 1
Private Const swDetailingDimensionStandard As Long = 13
Private Const swUnitsLinear As Long = 47
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.12.22.4 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.12.22.4"
' The neutral value written into the summary fields SolidWorks lets a macro set (author, saved-by) before each save.
Private Const NEUTRAL_VALUE As String = "Fixture Builder"
' No PowerShell, no terminal: the zip is written by the macro itself.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder), a folder without a user name in it
' (created if missing). A folder inside a user profile or a OneDrive folder is refused: see PersonalPathReason. No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
' True brings the Desktop copy back.
Private Const COPY_ZIP_TO_DESKTOP As Boolean = False
' Time budget (2026.12.02.1): a recipe that has run this long is stopped at its next step (see BudgetCheck). VBA is single-threaded: a call that
' hangs inside SolidWorks cannot be interrupted, and the crash guard (inprogress.txt) still covers a hang that kills SolidWorks.
Private Const BUDGET_SECONDS As Long = 120
' Template search (2026.12.02.1): entries a recursive search of the template and SolidWorks folders may look at.
Private Const TEMPLATE_SEARCH_BUDGET As Long = 20000
Private app As Object
Private doc As Object
Private rbStatus(2 To 5) As String
Private sweepEncoding As String
Private sweepListFailed As Boolean
Private sweepAnsiSkipped As Boolean
Private sweepEmptied As String
Private sweepEmptiedCount As Long
Private privateRun As Boolean
Private privateKept As Boolean
Private pdfPrivateReason As String
Private nameHolds As Object
Private nameFound As Object
Private namesAllowed As Boolean
Private privateCount As Long
Private privateIds As String
Private privateStuck As String
Private scanTempDir As String
Private scanHelperStatus As String
Private scanTried As Boolean
Private pdfPhase As String
Private pdfSpots As String
Private pdfSpotScope As String
Private pdfFailure As String
Private root As String
Private currentFolder As String
Private components As Object
Private loadedDocs As Collection
Private stepLabel As String
Private currentIdentity As String
Private resultRows As String
Private swMajor As Long
Private apiInputs As String
Private callInputs As String
Private mitigations As Object
Private primaryFailures As Object
Private fallbackSuccesses As Object
' Time budget: when the current recipe started (Timer), whether the budget is running, and the message once it has run out (kept for the rest of the
' recipe, so a retry ladder that swallowed the stop is stopped again at its next step). overBudgetUnits: recipes that went over budget in earlier
' runs or parts on this SolidWorks version and build (overbudget.txt), skipped unless run mode full.
' Templates: the answer per kind (once per run), the notes made before the run folder exists, the folder they go to, and the neutral output root (where a
' template the macro makes is saved).
Private templateCache As Object
Private templateNotes As String
Private templateLogFolder As String
Private templateRoot As String
Private needKinds As String
Private budgetStart As Double
Private budgetOn As Boolean
Private budgetTripped As String
Private sendPath As String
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
Private Const NATIVE_FAIL_FILE As String = "personal-path-FAIL.txt"
Private nativeSeen As Object
Private nativeFailed As Long
Private pickView As Object
' Round 22: the entities of the current selection (up to four), so a coincident mate refused with an alignment error can be made again with the same entities
' selected again (mate-align-retry). pickCount is -1 once the selection holds something that cannot be selected again (a reference by name).
Private pickEntities(3) As Object
Private pickAppends(3) As Boolean
Private pickMarks(3) As Long
Private pickCount As Long
Private replayingPicks As Boolean
Private drawingInterface As Object
Private dimensionValue As Object
Private attemptOldErrors As Boolean
Private attemptErrorsSaved As Boolean
Private Const PACKAGE_TEXT_STEP As Double = 0.012
Private Const SECTION_MARGIN As Double = 0.01
Private Const SECTION_TOLERANCE As Double = 0.005
Private Const BOM_TEMPLATE As String = "bom-standard.sldbomtbt"
Private packageFolder As String
Private packageComponents As Variant
Private packageModelDoc As Object
Private packagePart As String
Private packageLow As Variant
Private packageHigh As Variant
Private packageViews As Object
Private packageRecords As Object
Private packageDrops As Object
Private packageSpaces As Object
Private packageOrder As String
Private packageDimCount As Long
Private packageValues() As Double
Private packageRatioN As Double
Private packageRatioD As Double
Private packageSheetW As Double
Private packageSheetH As Double
Private packageScalePending As Boolean
Private packageTitle As Object
Private packageSheetObject As Object

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim folder As String, target As String, outName As String, runFolder As String, i As Long, attempt As Long
    Dim fs As Object, oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    Dim finishText As String, zipMade As Boolean
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean, descendNote As String, personalNote As String, chosenFolder As String, hideNames As Boolean
169     On Error GoTo Fatal
170     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
173     target = PackageOutputRoot()
174     templateRoot = target
175     templateLogFolder = ""
176     templateNotes = ""
177     Set templateCache = CreateObject("Scripting.Dictionary")
178     If LCase$(EnvText("CADMPEG_PUBLIC_CC0")) = "1" And NativeTempPersonal(EnvText("TEMP")) Then
179         finalMessage = "Public run refused: personal TEMP. DO NOT UPLOAD. Start SolidWorks with Start-SolidWorks-Clean.cmd. Nothing was drawn."
180         GoTo Cleanup
    End If
182     finalMessage = PersonalPathReason(target)
183     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
    BudgetCheck
186     Set app = Application.SldWorks
187     Set fs = CreateObject("Scripting.FileSystemObject")
188     runFolder = PackageNewestRun(target)
189     If Not IsUnattended() Then
190         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
192     runFolder = Trim$(runFolder)
193     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
194         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
196     If Len(runFolder) = 0 Then
197         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
198         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
201     finalMessage = PackageRunFolderReason(runFolder)
202     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
205     If Not fs.FolderExists(runFolder) Then
206         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
207         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
210     chosenFolder = runFolder
211     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
212     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
213     If Len(descendNote) > 0 Then
214         finalMessage = PackageRunFolderReason(runFolder)
215         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
217         If Not hideNames Then
218             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
223     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
224     If Len(finalMessage) > 0 Then GoTo Cleanup
225     finalMessage = PackageTemplateRefusal()
226     If Len(finalMessage) > 0 Then GoTo Cleanup
227     finalMessage = PackageTemplateMissing()
228     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
230     noticeNote = NoticeStep(False)
231     If Len(noticeNote) = 0 Then
232         finalMessage = "Canceled at the user name notice. Nothing was drawn."
233         GoTo Cleanup
    End If
235     For i = 2 To 5
236         rbStatus(i) = ""
    Next i
238     sweepEmptied = ""
239     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
240     Set nameHolds = CreateObject("Scripting.Dictionary")
241     Set nameFound = CreateObject("Scripting.Dictionary")
242     namesAllowed = False
243     privateKept = False
244     privateCount = 0
245     privateIds = ""
246     privateStuck = ""
247     sweepEmptiedCount = 0
248     sweepListFailed = False
249     sweepAnsiSkipped = False
250     Set nativeSeen = Nothing
251     nativeFailed = 0
252     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
255     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
256     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
259     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
262     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
263     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
266     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
269     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
270     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
273     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
    BudgetCheck
276     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
277     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
280     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
    BudgetCheck
283     revision = app.RevisionNumber()
284     pieces = Split(revision, ".")
285     swMajor = CLng(pieces(0))
286     version = CStr(CLng(pieces(0)) + 1992)
287     build = "0"
288     If UBound(pieces) > 0 Then
289         build = pieces(1)
290         For i = 2 To UBound(pieces)
291             build = build & "-" & pieces(i)
        Next i
    End If
    ' The output folder is made when missing and must be writable (one small file made and deleted); if not, the run stops once with the fix.
295     finalMessage = PreflightOutput(fs, target)
296     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
298     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
301     folder = fs.BuildPath(target, outName)
302     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
305     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
306         attempt = attempt + 1
307         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
310         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
314     fs.CreateFolder folder
315     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
318     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
    BudgetCheck
321     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
322     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
323     TemplateFlush folder
324     PreflightRun folder, "drawing"
325     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
326     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
327     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
328     For i = 0 To PackageCount() - 1
329         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
332     NameFinish folder
333     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
334     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
336     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
337     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
338     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
340     swept = True
341     sweepNotes = PrivacySweep(folder)
342     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
343     zipMade = False
344     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
345     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
    BudgetCheck
348     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
349     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    ' Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the -private files,
    ' the drawings and the PDFs are never copied); the file the person must send is that copy, else the zip where it is.
352     sendPath = ""
353     If zipMade Then sendPath = PlaceOnDesktop(folder)
354     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), sendPath, zipMade, folder)
356     AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")
357     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
360     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
361     On Error Resume Next
362     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
363     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
364     Resume Cleanup
Cleanup:
366     On Error Resume Next
367     Err.Clear
368     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
370     If Len(folder) > 0 And Not swept Then
371         swept = True
372         sweepNotes = PrivacySweep(folder)
373         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
375     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
378     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
379     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
380     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
383     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
384     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
385     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
388     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
389     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
390     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
393     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
394     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
395     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
397     If Len(finalMessage) > 0 Then
        ' The run stopped: say so, that nothing is zipped or sent, and where the log is (the folder is in the neutral root, never a personal one).
399         If Len(folder) > 0 Then finalMessage = finalMessage & vbLf & "The run stopped; there is no file to attach. The log is FixtureDrawings.log in " & folder
400         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        ' Select the file to send (the Desktop copy, else the zip; the folder when no zip was made); its path is shown whole, the rest is scrubbed.
403         If Len(sendPath) > 0 Then
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
406             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
410             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
412         Err.Clear
413         MsgBox BoxText(finishText, sendPath), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
421     rootFolder = OUTPUT_FOLDER
422     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
423     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
424     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
430     If Not DriveRooted(runFolder) Then
431         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
439     note = ""
440     why = PersonalWhy(runFolder, True)
441     If Len(why) = 0 Then Exit Function
442     If IsUnattended() Then
443         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
445         note = "run folder: personal (" & why & "); drawing anyway on OK"
446         Exit Function
    Else
448         note = "run folder: personal (" & why & "); cancelled"
    End If
450     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
455     PackageCheckScope = "output folder and run folder"
456     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
462     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
    BudgetCheck
465     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
471     ReDim names(0 To PackageCount() - 1)
472     For i = 0 To PackageCount() - 1
473         fileName = PackageModel(i) & PackageExtension(i)
474         seen = False
475         For k = 0 To total - 1
476             If names(k) = fileName Then seen = True
        Next k
478         If Not seen Then
479             names(total) = fileName
480             total = total + 1
        End If
    Next i
483     ReDim Preserve names(0 To total - 1)
484     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
490     Set fs = CreateObject("Scripting.FileSystemObject")
491     names = PackageModelFiles()
492     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
    BudgetCheck
495         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
504     note = ""
505     PackageDescend = runFolder
506     If PackageHeldCount(runFolder) > 0 Then Exit Function
507     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
    BudgetCheck
510     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
    BudgetCheck
513     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
    BudgetCheck
517         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
518             matches = matches + 1
519             Set found = child
        End If
    Next child
522     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
525     If PackageHeldCount(found.Path) = 0 Then Exit Function
526     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
529     shownInner = found.Name
530     If hide Then
531         shownOwn = "(personal, name not logged)"
532         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
536     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
537         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
539         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
543     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
550     Set fs = CreateObject("Scripting.FileSystemObject")
551     names = PackageModelFiles()
552     For i = 0 To UBound(names)
553         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
    BudgetCheck
556         If fs.FileExists(folderPath & "\" & fileName) Then
557             heldCount = heldCount + 1
558             If Len(held) > 0 Then held = held & ", "
559             held = held & fileName
        End If
561         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
563     shown = held
564     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
567     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
570     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
571     folderNoun = " folders"
572     If folderCount = 1 Then folderNoun = " folder"
573     fileNoun = " other files"
574     If otherCount = 1 Then fileNoun = " other file"
575     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
581     On Error Resume Next
582     path = ResolveTemplate("drawing")
583     Err.Clear
584     On Error GoTo 0
585     If Len(path) > 0 Then
586         If Left$(path, 1) <> "<" Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
    End If
End Function

Private Function PackageTemplateMissing() As String
    ' "" or the message that stops the run at once: the drawing template is missing and SolidWorks' own new document cannot make one either.
    Dim path As String
593     needKinds = "drawing"
594     On Error Resume Next
595     path = ResolveTemplate("drawing")
596     If Err.Number <> 0 Then PackageTemplateMissing = Err.Description
597     Err.Clear
598     On Error GoTo 0
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
604     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
    BudgetCheck
607     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
    BudgetCheck
610     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
    BudgetCheck
613         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
614             If best Is Nothing Then
615                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
617                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
    BudgetCheck
623     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
628     Set fs = CreateObject("Scripting.FileSystemObject")
629     noun = "drawings"
630     If total = 1 Then noun = "drawing"
631     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
633     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
    BudgetCheck
636         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
639     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
640     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
641     If Len(privateStuck) > 0 Then
642         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf sweepListFailed Then
644         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf nativeFailed > 0 Then
646         FinishMessage = counts & vbLf & NativeFailLine()
647         If zipMade Then FinishMessage = FinishMessage & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
649         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send." & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade Then
651         FinishMessage = counts & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    Else
653         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
660     channel = FreeFile
661     Open folder & "\FixtureDrawings.log" For Append As #channel
662     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
665     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
674     On Error GoTo Failed
675     Set doc = Nothing
676     Set loadedDocs = Nothing
677     privateKept = False
678     attemptErrorsSaved = False
679     started = Timer
680     identity = PackageId(index)
681     currentIdentity = identity
682     currentFolder = folder
683     Set mitigations = CreateObject("Scripting.Dictionary")
684     Set primaryFailures = CreateObject("Scripting.Dictionary")
685     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
686     apiInputs = "": callInputs = ""
687     stepLabel = identity & ": preflight"
688     status = "failed"
689     files = "[]"
690     Set fs = CreateObject("Scripting.FileSystemObject")
691     Select Case PackageState(index)
        Case 1
693             status = "not_scripted"
694             message = PackageReason(index)
        Case Else
696             If major < 26 Then
697                 status = "not_scripted"
698                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
700                 status = "skipped"
701                 message = "the part file is not in this folder"
            Else
703                 AttemptPackage index, folder
704                 status = "ok"
705                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
706                 If privateRun Then
707                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
708                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
709                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
713     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
716     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
717     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
718     status = "failed"
719     files = "[]"
720     Resume Finished
Finished:
722     On Error GoTo CleanupFailed
723     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
    BudgetCheck
726         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
729         app.CloseDoc doc.GetTitle()
    End If
731     Set doc = Nothing
732     If Not loadedDocs Is Nothing Then
733         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
736             app.CloseDoc CStr(title)
        Next title
    End If
739     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
741     If status <> "ok" Then
742         removeFailed = PackageRemoveFiles(folder, identity)
743         If Len(removeFailed) > 0 Then
744             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
745             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
746             If Len(message) > 0 Then message = message & "; then "
747             message = message & "removing the files failed: " & removeFailed
748             files = "[]"
        End If
    End If
751     On Error GoTo ReportFailed
752     elapsed = Timer - started
753     If elapsed < 0 Then elapsed = elapsed + 86400#
754     PackageRow identity, status, message, files, version, build, elapsed
755     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
756     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
759     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
761     If Len(message) > 0 Then
762         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
764         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
766     status = "failed"
767     files = "[]"
768     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
771     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
775     privateCount = privateCount + 1
776     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
781     priorRows = resultRows
782     If Len(priorRows) > 0 Then priorRows = priorRows & ","
783     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
787     resultRows = priorRows & resultRow
788     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
794     Set fs = CreateObject("Scripting.FileSystemObject")
795     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
    BudgetCheck
798         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
    BudgetCheck
801         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
    BudgetCheck
804             If nameHolds.Exists(identity & CStr(extension)) Then
805                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
806                 GoTo KeepHeldFile
            End If
808             On Error Resume Next
809             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
    BudgetCheck
812             fs.DeleteFile path
813             If Err.Number <> 0 Then
814                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
815                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
816                 Err.Clear
            End If
818             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
829     identity = currentIdentity
830     Set loadedDocs = New Collection
831     Set fs = CreateObject("Scripting.FileSystemObject")
832     template = ResolveTemplate("drawing")
833     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
    BudgetCheck
836     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
837     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
838     Require model, "The drawing model could not be opened"
839     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
    BudgetCheck
842     loadedDocs.Add model.GetTitle()
843     Set doc = NewFromTemplate(template)
844     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
    BudgetCheck
847     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
850     attemptOldErrors = doc.ShowFeatureErrorDialog
851     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
854     doc.ShowFeatureErrorDialog = False
855     BuildPackage index
856     PackageFinish
857     BlankProperties
858     BuildPackageTitle index
859     native = identity & ".slddrw"
860     pdfFile = identity & ".pdf"
861     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
864     SaveFile fs.BuildPath(folder, native)
865     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
868     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
871     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
872     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
875     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
880     stepLabel = currentIdentity & ": " & kind & " file check"
881     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
    BudgetCheck
884     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
    BudgetCheck
887     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
    BudgetCheck
890     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
894     packagePart = packageFolder & "\" & partFile
895     packageComponents = Empty
896     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
897     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
898     Set packageViews = CreateObject("Scripting.Dictionary")
899     Set packageRecords = CreateObject("Scripting.Dictionary")
900     Set packageDrops = CreateObject("Scripting.Dictionary")
901     Set packageSpaces = CreateObject("Scripting.Dictionary")
902     Set packageTitle = CreateObject("Scripting.Dictionary")
903     packageOrder = ""
904     packageDimCount = 0
905     packageRatioN = 1#
906     packageRatioD = 1#
907     packageSheetW = 0.297
908     packageSheetH = 0.21
909     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
914     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
922     Set fs = CreateObject("Scripting.FileSystemObject")
923     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
    BudgetCheck
926     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
    BudgetCheck
929     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
    BudgetCheck
932     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
    BudgetCheck
935     found = fs.FileExists(candidate)
936     If Err.Number <> 0 Then
937         found = False
938         Err.Clear
    End If
940     On Error GoTo 0
941     If found Then
942         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
943             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
944             found = False
        End If
    End If
947     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
948     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
957     Set fs = CreateObject("Scripting.FileSystemObject")
958     Set baseView = packageViews("base")
959     x = fractionX * packageSheetW
960     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
    BudgetCheck
963     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
964     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
967     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
    BudgetCheck
970     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
973     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
    BudgetCheck
976     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
979     doc.ClearSelection2 True
980     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
981     Set tableAnnotation = bomResult
982     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
983     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
989     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
990     For i = 1 To Len(text)
991         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
993     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
999     text = Trim$(text)
1000     opens = InStr(text, "<")
1001     Do While opens > 0
1002         closes = InStr(opens, text, ">")
1003         If closes = 0 Then Exit Do
1004         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
1005         opens = InStr(text, "<")
    Loop
1007     text = LCase$(Trim$(text))
1008     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
1009     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
    BudgetCheck
1020     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
    BudgetCheck
1023     columnCount = CLng(tableAnnotation.ColumnCount)
1024     header = -1
1025     nameColumn = -1
1026     quantityColumn = -1
1027     For r = 0 To rowCount - 1
1028         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1031             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
1032             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
1033                 header = r
1034                 quantityColumn = c
            End If
        Next c
    Next r
1038     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
1039     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1042         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
1043         If Len(headerText) > 0 Then headerText = headerText & " | "
1044         headerText = headerText & cell
1045         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
1047     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
1048     count = rowCount - 1
1049     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
1050     ReDim names(count - 1)
1051     ReDim quantities(count - 1)
1052     ReDim used(count - 1)
1053     i = 0
1054     For r = 0 To rowCount - 1
1055         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1058             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1061             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
1062             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
1063             quantities(i) = CLng(quantityText)
1064             If Len(got) > 0 Then got = got & ", "
1065             got = got & names(i) & " " & CStr(quantities(i))
1066             i = i + 1
        End If
    Next r
1069     For k = 0 To UBound(rows)
1070         matched = False
1071         For i = 0 To count - 1
1072             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
1073                 used(i) = True
1074                 matched = True
1075                 Exit For
            End If
        Next i
1078         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
1080     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
1087     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
    BudgetCheck
1090     values = sheetObject.GetProperties2()
1091     If Err.Number <> 0 Then
1092         Err.Clear
1093         Exit Function
    End If
1095     On Error GoTo 0
1096     If Not IsArray(values) Then Exit Function
1097     first = LBound(values)
1098     If UBound(values) - first < 6 Then Exit Function
1099     same = False
1100     If UBound(values) - first >= 7 Then same = values(first + 7)
1101     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
1107     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1110     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1111     If found = wanted Then Exit Sub
1112     mitigation = "drawing-" & what & "-set"
1113     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
    BudgetCheck
1116     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1119     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1120     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
1121     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
1122     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
1127     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
    BudgetCheck
1130     Set sheetObject = drawingInterface.GetCurrentSheet()
1131     Require sheetObject, "The new drawing has no current sheet"
1132     Set packageSheetObject = sheetObject
1133     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
1134     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
1135     properties = PackageSheetProperties(sheetObject)
1136     If paper >= 0 Then
1137         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
1138         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
1139         If CLng(properties(0)) <> paper Then
1140             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
    BudgetCheck
1144             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
1145             properties = PackageSheetProperties(sheetObject)
1146             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
1147             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
1148             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
1151     If Not IsEmpty(properties) Then
1152         packageSheetW = CDbl(properties(5))
1153         packageSheetH = CDbl(properties(6))
    End If
1155     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
    BudgetCheck
1158     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1159     packageRatioN = numerator
1160     packageRatioD = denominator
1161     properties = PackageSheetProperties(sheetObject)
1162     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1164         RecordMitigation "drawing-sheet-scale-from-views", True, True
1165         packageScalePending = True
1166         text = "unknown"
    Else
1168         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1169         text = CStr(CBool(properties(4)))
    End If
1171     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1177     wanted = packageRatioN / packageRatioD
1178     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1181     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1183         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
    BudgetCheck
1186         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1189         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1192         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1193         If ownD = 0 Then
1194             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1196             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1199     If packageScalePending Then
1200         packageScalePending = False
1201         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1209     doc.ClearSelection2 True
1210     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1213     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1214     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1217     doc.ClearSelection2 True
1218     PackageCheckScale created, what, ownN, ownD
1219     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1224     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
    BudgetCheck
1230     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1233     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1236     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1237     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1240     doc.ClearSelection2 True
1241     PackageCheckScale created, what, 0#, 0#
1242     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1247     On Error Resume Next
1248     PackageViewAxis = ViewDrop(view)
1249     If Err.Number <> 0 Then
1250         PackageViewAxis = -1
1251         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1256     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
    BudgetCheck
1262     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1265     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1268     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
    BudgetCheck
1271     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1274     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
    BudgetCheck
1282     matrix = view.ModelToViewTransform.ArrayData
1283     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1287     If PackageViewAxis(view) <> axisIndex Then Exit Function
1288     If signValue <> 0 Then
1289         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1291     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1296     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1297     found = PackageViewAxis(created)
1298     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
    BudgetCheck
1302     matrix = created.ModelToViewTransform.ArrayData
1303     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1304     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1305     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1306     Set packageViews("base") = created
1307     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
    BudgetCheck
1310     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1315     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1316     found = PackageViewAxis(created)
1317     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1319         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1322         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1323         PackageDeleteView created
1324         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1325         found = PackageViewAxis(created)
1326         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1327         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1329     Set packageViews(direction) = created
1330     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1333     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1338     If numerator * packageRatioD <> denominator * packageRatioN Then
1339         ownN = numerator
1340         ownD = denominator
    End If
1342     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
    BudgetCheck
1345     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1346     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1347     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
    BudgetCheck
1350     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1356     On Error Resume Next
1357     Set PackageTryPlan = DimensionPlan(records, first, second)
1358     failureNumber = Err.Number
1359     failure = Err.Description
1360     Err.Clear
1361     On Error GoTo 0
1362     If failureNumber <> 0 Then
1363         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1364         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
    BudgetCheck
1373     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
    BudgetCheck
1376         If plan(k).Exists("rung") Then
1377             PackageRung = plan(k)("rung")
1378             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1386     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
    BudgetCheck
1389     Set display = view.GetFirstDisplayDimension5()
1390     Do While Not display Is Nothing
1391         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
    BudgetCheck
1394         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
    BudgetCheck
1398     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1399     failure = Err.Number
1400     Err.Clear
1401     On Error GoTo 0
1402     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
1409     index = packageDimCount
1410     packageDimCount = packageDimCount + 1
1411     If index = 0 Then
1412         ReDim packageValues(0)
    Else
1414         ReDim Preserve packageValues(index)
    End If
1416     packageValues(index) = valueMm
1417     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1418     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1419     labels = Split(packageOrder, ",")
1420     For k = 0 To UBound(labels)
1421         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1424         If Not packageRecords.Exists(key) Then
1425             Set activeView = packageViews(key)
1426             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1427             packageDrops(key) = drop
1428             packageSpaces(key) = spaceName
        End If
1430         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1431         If Not plan Is Nothing Then
1432             chosen = key
1433             Exit For
        End If
    Next k
1436     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1438         For k = 0 To UBound(labels)
1439             key = CStr(labels(k))
1440             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
    BudgetCheck
1443             If activeView.SetDisplayMode3(False, 1, False, False) Then
1444                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1445                 packageDrops(key) = drop
1446                 packageSpaces(key) = spaceName
1447                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1448                 If Not plan Is Nothing Then
1449                     chosen = key
1450                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1451                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1452                     Exit For
                End If
            End If
        Next k
    End If
1457     Set outlined = CreateObject("Scripting.Dictionary")
1458     If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
1462         For k = 0 To UBound(labels)
1463             key = CStr(labels(k))
1464             Set activeView = packageViews(key)
1465             Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
1466             found = 0
1467             For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1470                 If record.Exists("silhouette") Then found = found + 1
            Next record
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1474             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
1475             If found > 0 Then
1476                 Set onlyOutlines = New Collection
1477                 For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1480                     If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
1482                 Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
1483                 If Not plan Is Nothing Then
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1486                     If plan.Count = 1 Then
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1489                         If plan(1).Exists("silhouette") Then
1490                             chosen = key
1491                             silhouetteUsed = True
1492                             packageSpaces(key) = spaceName
1493                             RecordMitigation "drawing-dimension-silhouette-edge", True, True
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1496                             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
1497                             Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
1504     If Len(chosen) = 0 Then
1505         For k = 0 To UBound(labels)
1506             key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1509             If outlined.Exists(key) Then
1510                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
1512                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
1516     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1517     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
    BudgetCheck
1520     outline = activeView.GetOutline()
1521     rung = PackageRung(plan)
1522     If Len(rung) > 0 Then RecordMitigation rung, True, True
1523     On Error Resume Next
1524     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1525     failureNumber = Err.Number
1526     failure = Err.Description
1527     Err.Clear
1528     On Error GoTo 0
1529     If failureNumber <> 0 Then
1530         found = InStr(1, failure, "measured ", vbTextCompare)
1531         stopAt = 0
1532         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1534         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1535             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1537         Err.Raise failureNumber, , failure
    End If
1539     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1540     If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
1541     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1546         For k = 1 To plan.Count
1547             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1551         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1552         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1556     For k = 0 To plan.Count - 1
1557         If k > 0 Then text = text & " + "
1558         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1562     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1569     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1570     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1571     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1572     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1573     For a = 0 To 1
1574         For b = 0 To 1
1575             For c = 0 To 1
1576                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1577                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1581     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1587     first = LBound(matrix)
1588     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1589     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1590     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
End Function

Private Sub PackageSection(ByVal letter As String, ByVal cutAxis As Long, ByVal lineAxis As Long, ByVal vertical As Boolean, ByVal coordinate As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    ' A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
    ' ModelToViewTransform (model meters to sheet meters, scale and position included) and the line is extended past the view's outline.
    Dim source As Object, created As Object, segment As Object, sectionData As Object, matrix As Variant, outline As Variant
    Dim middle(2) As Double, endPoint(1) As Variant, point(2) As Double
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
    Dim firstX As Double, firstY As Double, secondX As Double, secondY As Double, placeX As Double, placeY As Double
    Dim i As Long, found As Long, side As Long, labelText As String, fitted As Variant, readText As String
    Dim sketchLine As Object, lineStart As Object, lineEnd As Object
1602     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
    BudgetCheck
1605     matrix = source.ModelToViewTransform.ArrayData
1606     For i = 0 To 2
1607         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
    BudgetCheck
1611     outline = source.GetOutline()
1612     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1613     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1614     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1615     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1616     If PackageBoxFits(matrix, outline) Then
1617         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1621         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
    BudgetCheck
1624         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1625         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1626         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1627         matrix = fitted
1628         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1630     For side = 0 To 1
1631         For i = 0 To 2
1632             point(i) = middle(i)
        Next i
1634         point(cutAxis) = coordinate * 0.001
1635         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1636         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1638     If vertical Then
1639         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1640         firstX = endPoint(0)(0)
1641         secondX = endPoint(0)(0)
1642         firstY = bottomEdge - SECTION_MARGIN
1643         secondY = topEdge + SECTION_MARGIN
    Else
1645         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1646         firstX = leftEdge - SECTION_MARGIN
1647         secondX = rightEdge + SECTION_MARGIN
1648         firstY = endPoint(0)(1)
1649         secondY = endPoint(0)(1)
    End If
1651     placeX = fractionX * packageSheetW
1652     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1655     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
    BudgetCheck
1658     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1661     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
    BudgetCheck
1664     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1665     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1667     readText = ""
1668     On Error Resume Next
1669     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
    BudgetCheck
1672     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
    BudgetCheck
1675     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
    BudgetCheck
1678     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1679     If Err.Number <> 0 Then
1680         readText = ""
1681         Err.Clear
    End If
1683     On Error GoTo 0
1684     If Len(readText) = 0 Then
1685         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1687         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1691     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1693         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1696         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
1699         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1702         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1703         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
    BudgetCheck
1707     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1708     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1711     doc.ClearSelection2 True
1712     PackageCheckScale created, "section", 0#, 0#
1713     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1716     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
    BudgetCheck
1719     Set sectionData = created.GetSection()
1720     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
    BudgetCheck
1723     labelText = CStr(sectionData.GetLabel())
1724     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1725     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1728     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1734     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1735     If Len(listing) = 0 Then listing = "no dimensions"
1736     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1742     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
    BudgetCheck
1745     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
    BudgetCheck
1748     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
    BudgetCheck
1751     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1752         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1754     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1760     shown = False
1761     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
    BudgetCheck
1764     Set titleBlock = packageSheetObject.TitleBlock
1765     If Err.Number <> 0 Then
1766         Err.Clear
1767         Set titleBlock = Nothing
    End If
1769     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
    BudgetCheck
1772         notes = titleBlock.GetNotes()
1773         If Err.Number <> 0 Then
1774             Err.Clear
1775             notes = Empty
        End If
    End If
1778     On Error GoTo 0
1779     If Not titleBlock Is Nothing Then
1780         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1783         For Each key In packageTitle.Keys
1784             found = False
1785             If IsArray(notes) Then
1786                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
    BudgetCheck
1789                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1792             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1797     For Each key In packageTitle.Keys
1798         If Len(names) > 0 Then names = names & ", "
1799         names = names & CStr(key)
    Next key
1801     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1803         RecordMitigation "title-block-property-only", True, True
1804         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1805         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1807         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1812     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1816     Select Case index
        Case 0: PackageId = "D10a"
        Case 1: PackageId = "D11a"
        Case 2: PackageId = "D12a"
        Case 3: PackageId = "D13a"
        Case 4: PackageId = "D14a"
        Case 5: PackageId = "D15a"
        Case 6: PackageId = "D16a"
        Case 7: PackageId = "D17a"
        Case 8: PackageId = "D18a"
        Case 9: PackageId = "D19a"
    End Select
End Function

Private Function PackageModel(ByVal index As Long) As String
1831     Select Case index
        Case 0: PackageModel = "F04a"
        Case 1: PackageModel = "D04a"
        Case 2: PackageModel = "D06a"
        Case 3: PackageModel = "P03a"
        Case 4: PackageModel = "P03b"
        Case 5: PackageModel = "P07a"
        Case 6: PackageModel = "P08a"
        Case 7: PackageModel = "P06a"
        Case 8: PackageModel = "P06b"
        Case 9: PackageModel = "F10a"
    End Select
End Function

Private Function PackageExtension(ByVal index As Long) As String
    ' the model's file extension: .sldasm for an assembly (a parts list is read back from its components), else .sldprt
1847     PackageExtension = ".sldprt"
1848     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1854     PackageDocType = swDocPART
1855     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1860     Select Case index
        Case 0: PackageState = 0
        Case 1: PackageState = 0
        Case 2: PackageState = 0
        Case 3: PackageState = 0
        Case 4: PackageState = 0
        Case 5: PackageState = 0
        Case 6: PackageState = 0
        Case 7: PackageState = 0
        Case 8: PackageState = 0
        Case 9: PackageState = 0
    End Select
End Function

Private Function PackageReason(ByVal index As Long) As String
1875     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1880     Select Case index
        Case 0: BuildPackage0
        Case 1: BuildPackage1
        Case 2: BuildPackage2
        Case 3: BuildPackage3
        Case 4: BuildPackage4
        Case 5: BuildPackage5
        Case 6: BuildPackage6
        Case 7: BuildPackage7
        Case 8: BuildPackage8
        Case 9: BuildPackage9
    End Select
End Sub

Private Sub BuildPackageTitle(ByVal index As Long)
1895     Select Case index
        Case 0: BuildPackageTitle0
        Case 1: BuildPackageTitle1
        Case 2: BuildPackageTitle2
        Case 3: BuildPackageTitle3
        Case 4: BuildPackageTitle4
        Case 5: BuildPackageTitle5
        Case 6: BuildPackageTitle6
        Case 7: BuildPackageTitle7
        Case 8: BuildPackageTitle8
        Case 9: BuildPackageTitle9
    End Select
End Sub

Private Sub BuildPackage0()
1910     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1911     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1912     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1913     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1914     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1915     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1916     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1917     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1918     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1919     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1920     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1921     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1925     PackageProperty "Title", "F04a drawing"
1926     PackageProperty "DrawnBy", "Fixture Builder"
1927     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1931     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1932     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1933     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1934     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1935     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1936     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1937     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1938     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1939     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1940     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1941     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1945     PackageProperty "Title", "D04a drawing"
1946     PackageProperty "DrawnBy", "Fixture Builder"
1947     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1951     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1952     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1953     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1954     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1955     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1956     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1957     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1958     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1959     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1960     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1961     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1962     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1966     PackageProperty "Title", "D06a drawing"
1967     PackageProperty "DrawnBy", "Fixture Builder"
1968     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1972     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1973     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1974     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1975     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1976     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1977     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1978     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1979     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1980     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1981     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1982     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1983     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1987     PackageProperty "Title", "P03a drawing"
1988     PackageProperty "DrawnBy", "Fixture Builder"
1989     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1993     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1994     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1995     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1996     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1997     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1998     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1999     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2000     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2001     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2002     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2003     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2004     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
2008     PackageProperty "Title", "P03b drawing"
2009     PackageProperty "DrawnBy", "Fixture Builder"
2010     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
2014     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
2015     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2016     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2017     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2018     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2019     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2020     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
2021     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
2022     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
2023     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
2024     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
2025     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
2026     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
2030     PackageProperty "Title", "P07a drawing"
2031     PackageProperty "DrawnBy", "Fixture Builder"
2032     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
2036     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
2037     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2038     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2039     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2040     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2041     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2042     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
2043     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
2044     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2045     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2046     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
2050     PackageProperty "Title", "P08a drawing"
2051     PackageProperty "DrawnBy", "Fixture Builder"
2052     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
2056     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2057     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2058     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2059     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2060     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2061     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2062     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2063     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2064     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2065     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
2066     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
2067     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
2071     PackageProperty "Title", "P06a drawing"
2072     PackageProperty "DrawnBy", "Fixture Builder"
2073     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
2077     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2078     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2079     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2080     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2081     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2082     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2083     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2084     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2085     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2086     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
2087     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
2088     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
2092     PackageProperty "Title", "P06b drawing"
2093     PackageProperty "DrawnBy", "Fixture Builder"
2094     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
2098     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
2099     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
2100     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2101     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2102     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2103     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2104     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2105     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
2106     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
2107     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2108     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
2109     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
2110     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
2114     PackageProperty "Title", "F10a drawing"
2115     PackageProperty "DrawnBy", "Fixture Builder"
2116     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
2122     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
    BudgetCheck
2129     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
    BudgetCheck
2132     parent = fs.GetParentFolderName(path)
2133     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
2136     fs.CreateFolder path
End Sub

' ---------------------------------------------------------------- personal-path check
' SolidWorks stores the full path of every file an assembly or a drawing references inside that file (a drawing also keeps its sheet
' format and template path), so an output folder or a template under the person's profile, a OneDrive folder or a folder named after
' them would put their user name into every file in the zip. Rules, in order, on the lower-cased path: inside %USERPROFILE%; a folder
' whose name is, or (for a user name of 3 or more characters that is not a common word) contains, %USERNAME%; a folder whose name
' contains "onedrive"; a folder under \Users\<name> (any drive, 8.3 short names included) where <name> is not Public.
' PersonalPathReason returns "" when the folder is neutral, else the refusal text, which never repeats the folder.
Private Function EnvText(ByVal variable As String) As String
    ' WScript.Shell reads the variable as UTF-16: Environ$ would turn a Cyrillic or CJK user name into "?" before any rule saw it.
    ' MYDOCUMENTS is the (possibly redirected) Documents folder, which has no environment variable.
    Dim value As String
2150     On Error Resume Next
2151     If variable = "MYDOCUMENTS" Then
2152         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
2154         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
2155         If value = "%" & variable & "%" Then value = ""
    End If
2157     If Err.Number <> 0 Then value = ""
2158     Err.Clear
2159     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
    ' SolidWorks started by Start-SolidWorks-Clean.cmd: everything goes under its neutral folder.
2165     If Left$(LCase$(Replace(EnvText("TEMP"), "/", "\")), 17) = "c:\cadmpeg-repro\" Then
2166         DefaultOutputRoot = "C:\cadmpeg-repro"
2167         Exit Function
    End If
2169     pub = Replace(EnvText("PUBLIC"), "/", "\")
2170     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
2171         pub = Left$(pub, Len(pub) - 1)
    Loop
2173     If Len(pub) = 0 Then
2174         result = "C:\FixtureBuilder"
    Else
2176         result = pub & "\Documents\FixtureBuilder"
    End If
2178     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
2182     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
2190     inside = (Len(user) >= 3)
2191     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
2192     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
2196     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
2202     If Len(needle) > 0 Then
2203         pos = InStr(1, text, needle, vbBinaryCompare)
2204         Do While pos > 0 And Not found
2205             before = ""
2206             after = ""
2207             If pos > 1 Then before = Mid$(text, pos - 1, 1)
2208             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
2209             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
2210             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
2213     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
2218     If Len(needle) > 0 Then hit = (part = needle)
2219     If Len(needle) > 0 And Not hit Then
2220         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
2222     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
2227     p = LCase$(Replace(Trim$(path), "/", "\"))
2228     Do While Len(p) > 0 And Right$(p, 1) = "\"
2229         p = Left$(p, Len(p) - 1)
    Loop
2231     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
2235     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
2240     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
2241     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
2245     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
2252     t = Trim$(path)
2253     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
2263     p = NormalPath(path)
2264     profile = NormalPath(EnvText("USERPROFILE"))
2265     names(0) = LCase$(EnvText("USERNAME"))
2266     names(1) = LeafOf(profile)
2267     machines(0) = LCase$(EnvText("COMPUTERNAME"))
2268     machines(1) = LCase$(EnvText("USERDOMAIN"))
2269     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
2270     roots(0) = NormalPath(EnvText("OneDrive"))
2271     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
2272     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
2273     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
2274     parts = Split(p, "\")
2275     If identity Then
2276         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
2278     If Len(why) = 0 And identity Then
2279         For k = 0 To 3
2280             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
2283     If Len(why) = 0 And identity Then
2284         For k = 0 To 1
2285             If Len(names(k)) > 0 Then
2286                 For i = 0 To UBound(parts)
2287                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2292     If Len(why) = 0 And identity Then
2293         For k = 0 To 2
2294             For i = 0 To UBound(parts)
2295                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2299     If Len(why) = 0 And identity Then
2300         For i = 0 To UBound(parts)
2301             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2304     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2305     If Len(why) = 0 Then
2306         For i = 0 To UBound(parts) - 1
2307             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2312     If Len(why) = 0 Then
2313         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2315     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2320     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2321     If Len(why) = 0 Then
2322         PersonalPathReason = ""
    Else
2324         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2330     why = PersonalWhy(path, True)
2331     If Len(why) = 0 Then
2332         PersonalTemplateReason = ""
    Else
2334         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2342     For i = 1 To Len(text)
2343         ch = Mid$(text, i, 1)
2344         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2345         result = result & ch
    Next i
2347     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2352     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2358     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2364     result = text
2365     If Len(needle) > 0 Then
2366         If NameInsideComponents(LCase$(needle)) Then
2367             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2368             result = regex.Replace(result, "$1" & marker)
        Else
2370             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2371             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2374     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2385     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2386     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2387     result = text
2388     Set regex = CreateObject("VBScript.RegExp")
2389     regex.Global = True
2390     regex.IgnoreCase = True
2391     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2392     result = regex.Replace(result, "$1<user>$2<path>")
2393     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2394     result = regex.Replace(result, "$1<user>")
2395     roots(0) = EnvText("USERPROFILE")
2396     roots(1) = EnvText("OneDrive")
2397     roots(2) = EnvText("OneDriveCommercial")
2398     roots(3) = EnvText("MYDOCUMENTS")
2399     roots(4) = EnvText("OneDriveConsumer")
2400     For k = 0 To 4
2401         If Len(roots(k)) > 0 Then
2402             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2403             result = regex.Replace(result, "<user>$1<path>")
2404             regex.Pattern = RootPattern(roots(k))
2405             result = regex.Replace(result, "<user>")
        End If
    Next k
2408     names(0) = EnvText("USERNAME")
2409     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2411     If Len(names(1)) > Len(names(0)) Then
2412         swap = names(0)
2413         names(0) = names(1)
2414         names(1) = swap
    End If
2416     machines(0) = EnvText("COMPUTERNAME")
2417     machines(1) = EnvText("USERDOMAIN")
2418     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2419     For k = 0 To 1
2420         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2422     For k = 0 To 2
2423         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2425     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2426     result = regex.Replace(result, "$1<share>")
2427     PrivacyScrub = result
End Function

Private Function BoxText(ByVal text As String, ByVal keepPath As String) As String
    ' The text of a finish box: everything goes through PrivacyScrub except the one path to the file to attach, which is shown whole because only
    ' this computer sees the box (the Desktop path carries the user name). Logs never use this: they get PrivacyScrub's text.
    Dim p As Long
2434     If Len(keepPath) > 0 Then p = InStr(1, text, keepPath, vbBinaryCompare)
2435     If p = 0 Then
2436         BoxText = PrivacyScrub(text)
    Else
2438         BoxText = PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))
    End If
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2444     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function PlaceOnDesktop(ByVal folder As String) As String
    ' The file the person must send. Called only for a zip that MakeZip made (the sweep, the personal-run rules and the -private handling all
    ' passed): that zip is copied to the Desktop, and the copy is the file; if the Desktop is missing or the copy fails, the zip stays where it is and
    ' is the file. The log says "copied to the Desktop" (no path) or why not. Nothing but the zip is ever copied.
    Dim copied As String, why As String
2452     PlaceOnDesktop = folder & ".zip"
2453     If Not COPY_ZIP_TO_DESKTOP Then
2454         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: off by setting; the zip stays in the output folder"
2455         Exit Function
    End If
2457     If CopyToDesktop(folder & ".zip", copied, why) Then
2458         PlaceOnDesktop = copied
2459         AppendLog folder, "setup", "desktop", 0, 0, "copied to the Desktop"
    Else
2461         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: not made (" & why & "); the zip stays in the output folder"
    End If
End Function

Private Function CopyToDesktop(ByVal zipPath As String, ByRef copied As String, ByRef why As String) As Boolean
    ' Copies the one checked zip to the Desktop as Windows resolves it (DesktopFolder). Never raises; why is "" or the reason, without a path.
    Dim fs As Object, desktop As String, target As String
2468     On Error GoTo Failed
2469     copied = ""
2470     why = ""
2471     If sweepListFailed Or Len(privateStuck) > 0 Or LCase$(Right$(zipPath, 4)) <> ".zip" Then
2472         why = "no checked zip to copy"
2473         Exit Function
    End If
2475     If Not ZipReady(zipPath) Then
2476         why = "no checked zip to copy"
2477         Exit Function
    End If
2479     desktop = DesktopFolder(why)
2480     If Len(desktop) = 0 Then
2481         why = "Windows names no Desktop folder"
2482         Exit Function
    End If
2484     Set fs = CreateObject("Scripting.FileSystemObject")
2485     If Not fs.FolderExists(desktop) Then
2486         why = "the Desktop folder is missing"
2487         Exit Function
    End If
2489     target = fs.BuildPath(desktop, fs.GetFileName(zipPath))
2490     fs.CopyFile zipPath, target, True
2491     If fs.FileExists(target) Then
2492         If fs.GetFile(target).Size = fs.GetFile(zipPath).Size Then
2493             copied = target
2494             CopyToDesktop = True
2495             Exit Function
        End If
    End If
2498     why = "the copy is not the same size"
2499     GoTo Partial
Failed:
2501     why = "error " & CStr(Err.Number) & ": " & PrivacyScrub(Err.Description)
2502     Err.Clear
Partial:
2504     On Error Resume Next
2505     If Len(target) > 0 Then
2506         If fs.FileExists(target) Then fs.DeleteFile target, True
    End If
2508     Err.Clear
End Function

Private Function DesktopFolder(ByRef why As String) As String
    ' The Desktop as Windows resolves it: WScript.Shell SpecialFolders("Desktop"), then Shell.Application's Desktop namespace when that is empty. Never a
    ' typed or USERPROFILE-built path. "" when neither answers.
    Dim found As String
2515     On Error Resume Next
2516     found = CStr(CreateObject("WScript.Shell").SpecialFolders("Desktop"))
2517     If Err.Number <> 0 Then
2518         found = ""
2519         Err.Clear
    End If
2521     If Len(Trim$(found)) = 0 Then
2522         found = CStr(CreateObject("Shell.Application").Namespace(0).Self.Path)
2523         If Err.Number <> 0 Then
2524             found = ""
2525             Err.Clear
        End If
    End If
2528     DesktopFolder = Trim$(found)
2529     Err.Clear
End Function

Private Function FinishLogText(ByVal text As String, ByVal attachPath As String, ByVal zipPath As String) As String
    ' The finish text for the log: the Desktop path is never written; <Desktop>\<zip name> stands in for it.
2534     FinishLogText = text
2535     If Len(attachPath) > 0 And attachPath <> zipPath Then FinishLogText = Replace(text, attachPath, "<Desktop>\" & CreateObject("Scripting.FileSystemObject").GetFileName(zipPath))
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2541     On Error Resume Next
2542     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
    BudgetCheck
2545     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
    BudgetCheck
2548     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2549     If Err.Number <> 0 Then ZipReady = False
2550     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the zip error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2556     On Error Resume Next
2557     Set fs = CreateObject("Scripting.FileSystemObject")
2558     If fs.FileExists(errorFile) Then
2559         Set stream = fs.OpenTextFile(errorFile, 1)
2560         text = stream.ReadAll
2561         stream.Close
    End If
2563     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2564     If Len(text) > 300 Then text = Left$(text, 300)
2565     If Len(text) = 0 Then text = "no error text"
2566     ZipErrorHead = PrivacyScrub(text)
2567     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2573     On Error Resume Next
2574     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2577     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2580     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2581     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2588     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
    BudgetCheck
2591     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
    BudgetCheck
2594     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2595     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2600     On Error GoTo Failed
2601     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2604     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2607         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2611     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2614         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
    BudgetCheck
2617         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2619     Exit Function
Failed:
2621     ScanTempInFolder = True
End Function

Private Function ZipInMacro(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' The zip, written by the macro itself (2026.12.02.1: no PowerShell anywhere): stored entries with CRC-32, the folder's own name as the top folder, as
    ' the earlier zip step made it. A failure is written to errorFile (ASCII, scrubbed). True only if WriteZip finished, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim fs As Object, channel As Integer, wrote As Boolean
2629     ZipRemoveOld folder
2630     Set fs = CreateObject("Scripting.FileSystemObject")
2631     On Error GoTo Failed
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2634     If fs.FileExists(folder & "\FixtureDrawings.log") Then
        Dim logText As String, logFile As Object
    stepLabel = currentIdentity & ": ZipInMacro OpenTextFile"
    BudgetCheck
2638         Set logFile = fs.OpenTextFile(folder & "\FixtureDrawings.log", 1)
    stepLabel = currentIdentity & ": ZipInMacro ReadAll"
    BudgetCheck
2641         logText = logFile.ReadAll
    stepLabel = currentIdentity & ": ZipInMacro Close"
    BudgetCheck
2644         logFile.Close
    stepLabel = currentIdentity & ": ZipInMacro CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2647         Set logFile = fs.CreateTextFile(folder & "\run.log", True)
    stepLabel = currentIdentity & ": ZipInMacro Write"
    BudgetCheck
2650         logFile.Write PrivacyScrub(Replace(logText, folder, fs.GetFileName(folder)))
    stepLabel = currentIdentity & ": ZipInMacro Close"
    BudgetCheck
2653         logFile.Close
    End If
2655     wrote = WriteZip(folder, folder & ".zip")
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2658     ZipInMacro = wrote And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
2659     Exit Function
Failed:
2661     On Error Resume Next
2662     Close
2663     channel = FreeFile
2664     Open errorFile For Output As #channel
2665     Print #channel, PrivacyScrub(Err.Description)
2666     Close #channel
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2669     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
2670     ZipInMacro = False
End Function

Private Sub ZipCollect(ByVal fs As Object, ByVal folder As String, ByVal prefix As String, ByRef names As Collection, ByRef paths As Collection)
    ' Every file under folder, in the order the folder lists them, with its name inside the zip (prefix + "/" + the path below the folder).
    Dim item As Object
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2678     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2681         names.Add prefix & "/" & item.Name
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2684         paths.Add item.Path
    Next item
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2688     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ZipCollect Path"
    BudgetCheck
2691         ZipCollect fs, item.Path, prefix & "/" & item.Name, names, paths
    Next item
End Sub

' Zip signatures in decimal: 67324752 = PK\3\4 local header, 33639248 = PK\1\2 central entry, 101010256 = PK\5\6 end record.
' CRC-32 polynomial -306674912 = EDB88320 hex. Entries are stored (method 0), version 20, no flags.
Private Function WriteZip(ByVal folder As String, ByVal targetZip As String) As Boolean
    Dim fs As Object, names As Collection, paths As Collection, zf As Integer, src As Integer, data() As Byte, nameBytes() As Byte
    Dim entryNames() As String, crcs() As Long, sizes() As Long, offsets() As Long, times() As Integer, dates() As Integer
    Dim n As Long, i As Long, size As Long, crc As Long, cdStart As Long, cdSize As Long, stamp As Date, leaf As String
2701     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": WriteZip GetFileName"
    BudgetCheck
2704     leaf = fs.GetFileName(folder)
2705     Set names = New Collection
2706     Set paths = New Collection
2707     ZipCollect fs, folder, leaf, names, paths
    stepLabel = currentIdentity & ": WriteZip Count"
    BudgetCheck
2710     n = names.Count
2711     If n = 0 Then Exit Function
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2714     If fs.FileExists(targetZip) Then fs.DeleteFile targetZip, True
2715     ReDim entryNames(0 To n - 1): ReDim crcs(0 To n - 1): ReDim sizes(0 To n - 1): ReDim offsets(0 To n - 1)
2716     ReDim times(0 To n - 1): ReDim dates(0 To n - 1)
2717     zf = FreeFile
2718     Open targetZip For Binary Access Write As #zf
2719     For i = 0 To n - 1
2720         entryNames(i) = CStr(names(i + 1))
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2723         size = fs.GetFile(CStr(paths(i + 1))).Size
2724         If size > 0 Then
2725             ReDim data(0 To size - 1)
2726             src = FreeFile
2727             Open CStr(paths(i + 1)) For Binary Access Read As #src
2728             Get #src, 1, data
2729             Close #src
        End If
2731         crc = Crc32(data, size)
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2734         stamp = fs.GetFile(CStr(paths(i + 1))).DateLastModified
2735         times(i) = DosTime(stamp)
2736         dates(i) = DosDate(stamp)
2737         crcs(i) = crc
2738         sizes(i) = size
2739         offsets(i) = Seek(zf) - 1
2740         nameBytes = ZipNameBytes(entryNames(i))
2741         PutL zf, 67324752
2742         PutI zf, 20: PutI zf, 0: PutI zf, 0
2743         PutI zf, times(i): PutI zf, dates(i)
2744         PutL zf, crc: PutL zf, size: PutL zf, size
2745         PutI zf, UBound(nameBytes) + 1: PutI zf, 0
2746         Put #zf, , nameBytes
2747         If size > 0 Then Put #zf, , data
2748         Erase data
    Next i
2750     cdStart = Seek(zf) - 1
2751     For i = 0 To n - 1
2752         nameBytes = ZipNameBytes(entryNames(i))
2753         PutL zf, 33639248
2754         PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0
2755         PutI zf, times(i): PutI zf, dates(i)
2756         PutL zf, crcs(i): PutL zf, sizes(i): PutL zf, sizes(i)
2757         PutI zf, UBound(nameBytes) + 1: PutI zf, 0: PutI zf, 0
2758         PutI zf, 0: PutI zf, 0: PutL zf, 0
2759         PutL zf, offsets(i)
2760         Put #zf, , nameBytes
    Next i
2762     cdSize = Seek(zf) - 1 - cdStart
2763     PutL zf, 101010256
2764     PutI zf, 0: PutI zf, 0: PutI zf, n: PutI zf, n
2765     PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0
2766     Close #zf
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2769     WriteZip = fs.FileExists(targetZip)
End Function

Private Function ZipNameBytes(ByVal text As String) As Variant
    ' The entry name as ASCII bytes (the names are our own: recipe ids, results.json, the log); anything else becomes a question mark.
    ' Returned As Variant (a Byte array inside): LibreOffice Basic, the CI compile gate, refuses an array return type.
    Dim bytes() As Byte, i As Long, code As Long
2776     ReDim bytes(0 To Len(text) - 1)
2777     For i = 1 To Len(text)
2778         code = AscW(Mid$(text, i, 1))
2779         If code < 32 Or code > 126 Then code = 63
2780         bytes(i - 1) = CByte(code)
    Next i
2782     ZipNameBytes = bytes
End Function

Private Sub PutL(ByVal channel As Integer, ByVal value As Long)
2786     Put #channel, , value
End Sub

Private Sub PutI(ByVal channel As Integer, ByVal value As Long)
    Dim v As Integer
2791     If value > 32767 Then value = value - 65536
2792     v = CInt(value)
2793     Put #channel, , v
End Sub

Private Function Crc32(ByRef data() As Byte, ByVal size As Long) As Long
2797     Static table(0 To 255) As Long, ready As Boolean
    Dim i As Long, j As Long, c As Long
2799     If Not ready Then
2800         For i = 0 To 255
2801             c = i
2802             For j = 0 To 7
2803                 If (c And 1) <> 0 Then
2804                     c = (((c And -2) \ 2) And 2147483647) Xor -306674912
                Else
2806                     c = ((c And -2) \ 2) And 2147483647
                End If
            Next j
2809             table(i) = c
        Next i
2811         ready = True
    End If
2813     c = -1
2814     For i = 0 To size - 1
2815         c = table((c Xor data(i)) And 255) Xor (((c And -256) \ 256) And 16777215)
    Next i
2817     Crc32 = Not c
End Function

Private Function DosTime(ByVal d As Date) As Integer
    Dim v As Long
2822     v = Hour(d) * 2048& + Minute(d) * 32& + Second(d) \ 2
2823     If v > 32767 Then v = v - 65536
2824     DosTime = CInt(v)
End Function

Private Function DosDate(ByVal d As Date) As Integer
    Dim v As Long
2829     v = (Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)
2830     If v > 32767 Then v = v - 65536
2831     DosDate = CInt(v)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2839     On Error GoTo Failed
2840     zipPath = folder & ".zip"
2841     Set fs = CreateObject("Scripting.FileSystemObject")
2842     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2845     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
    BudgetCheck
2848     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
    BudgetCheck
2851     stream.Close
2852     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2855     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2858     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2861     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
    BudgetCheck
2864     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2865     started = Now
2866     lastSize = -1
2867     Do While DateDiff("s", started, Now) < 120
2868         pause = Timer + 0.25
2869         Do While Timer >= pause - 0.25 And Timer < pause
2870             DoEvents
        Loop
2872         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
    BudgetCheck
2875         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2878         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
    BudgetCheck
2881             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2882             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2885                 If innerSpace.Items.Count >= wanted And size > 22 Then
2886                     If size = lastSize Then steady = steady + 1 Else steady = 0
2887                     If steady >= 8 Then
2888                         complete = True
2889                         Exit Do
                    End If
                End If
            End If
        End If
2894         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2897     ZipWithShell = complete And ZipReady(zipPath)
2898     Exit Function
Failed:
2900     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2906     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
    BudgetCheck
2909         If mitigations.Exists(CStr(itemName)) Then
2910             If Len(text) > 0 Then text = text & " "
2911             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2914     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2921     On Error GoTo unreadable
2922     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2925     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2928         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2931         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2935     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2938         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2940     PrivateRunExtra = names
2941     Exit Function
unreadable:
2943     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. The zip is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second try with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2952     zipPath = folder & ".zip"
2953     errorFile = folder & "-zip-error.txt"
2954     On Error Resume Next
2955     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (the in-macro zip and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2959     If ScanTempInFolder(folder) Then
2960         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2961         Exit Function
    End If
2963     If Len(privateStuck) > 0 Then Exit Function
    ' A saved SolidWorks file that holds a personal path: no zip.
2965     If Not NativeGate(folder) Then Exit Function
2966     If privateRun And Not namesAllowed Then
2967         extra = PrivateRunExtra(folder)
2968         If Len(extra) > 0 Then
2969             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2970             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2971             MakeZip = False
2972             Exit Function
        End If
    End If
2975     If ZipInMacro(folder, errorFile) Then MakeZip = True: Exit Function
2976     Err.Clear
2977     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2978     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
    BudgetCheck
2981     app.CloseAllDocuments True
2982     Err.Clear
2983     If ZipInMacro(folder, errorFile) Then
2984         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2985         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second try wrote the zip"
2986         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2987         MakeZip = True: Exit Function
    End If
2989     Err.Clear
2990     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2991     RecordMitigation "zip-shell-application", True, True
2992     If ZipWithShell(folder) Then
2993         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2994         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2995         MakeZip = True
    Else
2997         Err.Clear
2998         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
3000     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Sub InspectStep(ByVal path As String)
3004     Static checkedFolder As String
    Dim fs As Object, stream As Object, text As String, schema As String, start As Long, finish As Long
3006     On Error Resume Next
3007     If LCase$(Right$(path, 5)) <> ".step" Then Exit Sub
3008     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3011     If checkedFolder = fs.GetParentFolderName(path) Then Exit Sub
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3014     checkedFolder = fs.GetParentFolderName(path)
    stepLabel = currentIdentity & ": InspectStep OpenTextFile"
    BudgetCheck
3017     Set stream = fs.OpenTextFile(path, 1)
    stepLabel = currentIdentity & ": InspectStep Read"
    BudgetCheck
3020     text = stream.Read(2048)
    stepLabel = currentIdentity & ": InspectStep Close"
    BudgetCheck
3023     stream.Close
3024     start = InStr(1, text, "FILE_SCHEMA", vbTextCompare)
3025     schema = "unknown"
3026     If start > 0 Then
3027         start = InStr(start, text, "'") + 1
3028         finish = InStr(start, text, "'")
3029         If finish > start Then schema = Mid$(text, start, finish - start)
    End If
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3033     AppendLog fs.GetParentFolderName(path), "setup", "STEP header", 0, Err.Number, "STEP FILE_SCHEMA: " & schema
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3036     If schema = "CONFIG_CONTROL_DESIGN" Then AppendLog fs.GetParentFolderName(path), "setup", "STEP header", 0, 0, "STEP files are AP203; the setting did not take"
End Sub

Private Function BudgetElapsed() As Double
    ' Seconds since the recipe started, midnight-safe (Timer restarts at midnight).
    Dim seconds As Double
3042     seconds = Timer - budgetStart
3043     If seconds < 0 Then seconds = seconds + 86400#
3044     BudgetElapsed = seconds
End Function

Private Sub BudgetCheck()
    ' Called after every step label is set: a recipe that has run over BUDGET_SECONDS is stopped here. The message is kept, so the next step of the same
    ' recipe stops again if a retry ladder (On Error Resume Next) swallowed this one; no further candidates or retries get anywhere.
3050     If Not budgetOn Then Exit Sub
3051     If BudgetElapsed() <= BUDGET_SECONDS Then Exit Sub
3052     If Len(budgetTripped) = 0 Then budgetTripped = "time budget: over " & CStr(BUDGET_SECONDS) & " s at " & stepLabel
3053     Err.Raise vbObjectError + 513, , budgetTripped
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
3058     needle = """status"":" & Quote(status) & ",""error"""
3059     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
3065     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
3066     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
3071     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
3074     TryTopologySelect = topology.Select4(appendSelection, data)
3075     Exit Function
Failed:
3077     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
3082     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
3083     mitigations(itemName) = mitigations(itemName) + 1
3084     If primaryFailed Then
3085         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
3086         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
3087         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
3093     For Each itemName In mitigations.Keys
3094         If Len(entries) > 0 Then entries = entries & " "
3095         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
3096         If primaryFailures.Exists(itemName) Then
3097             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
3100     If Len(entries) = 0 Then entries = "none"
3101     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
3106     For Each itemName In mitigations.Keys
3107         If Len(entries) > 0 Then entries = entries & ","
3108         counts = "{""count"":" & CStr(mitigations(itemName))
3109         If primaryFailures.Exists(itemName) Then
3110             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
3112         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
3114     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
3119     Set fs = CreateObject("Scripting.FileSystemObject")
3120     If Len(tried) > 0 Then tried = tried & "; "
3121     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
    BudgetCheck
3124     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    ' The template for a kind, once per run (2026.12.02.1): a file path, or a stand-in that NewFromTemplate understands (<NewPart>, <NewAssembly>,
    ' <Empty>, <EmptyDrawing>). A kind with no template at all is cached too, so it is looked for once and says the same thing each time.
    Dim found As String
3131     If templateCache Is Nothing Then Set templateCache = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": ResolveTemplate Exists"
    BudgetCheck
3134     If templateCache.Exists(kind) Then
3135         found = CStr(templateCache(kind))
3136         If Left$(found, 1) = "!" Then Err.Raise 5, , Mid$(found, 2)
3137         ResolveTemplate = found
3138         Exit Function
    End If
3140     On Error GoTo Missing
3141     found = FindTemplate(kind)
3142     On Error GoTo 0
3143     templateCache(kind) = found
3144     ResolveTemplate = found
3145     Exit Function
Missing:
3147     templateCache(kind) = "!" & Err.Description
3148     Err.Raise 5, , Err.Description
End Function

Private Sub TemplateSay(ByVal text As String)
    ' What the template search did, for the log: written at once when the run folder exists, else kept until it does.
3153     If Len(templateLogFolder) > 0 Then
3154         AppendLog templateLogFolder, "setup", "template", 0, 0, text
    Else
3156         templateNotes = templateNotes & text & vbLf
    End If
End Sub

Private Sub TemplateFlush(ByVal folder As String)
    Dim noteText As Variant
3162     templateLogFolder = folder
3163     For Each noteText In Split(templateNotes, vbLf)
3164         If Len(CStr(noteText)) > 0 Then AppendLog folder, "setup", "template", 0, 0, CStr(noteText)
    Next noteText
3166     templateNotes = ""
End Sub

Private Function FindTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String, mode As Long
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String, roots As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Dim budget As Long, hit As String, firstAny As String
3174     Set fs = CreateObject("Scripting.FileSystemObject")
3175     Select Case kind
        Case "part"
3177             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot": mode = 1
        Case "assembly"
3179             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot": mode = 2
        Case "drawing"
3181             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot": mode = 3
    End Select
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3185     extension = fs.GetExtensionName(filename)
3186     If Len(override) > 0 Then
3187         candidate = TryTemplate(override, tried)
3188         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3191             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the override in the macro)"
3192             FindTemplate = candidate
3193             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3198     defaultTemplate = app.GetUserPreferenceStringValue(preference)
3199     If Len(defaultTemplate) > 0 Then
3200         candidate = TryTemplate(defaultTemplate, tried)
3201         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3204             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the default template)"
3205             FindTemplate = candidate
3206             Exit Function
        End If
    End If
3209     defaultTemplate = ""
3210     On Error Resume Next
    stepLabel = currentIdentity & ": FindTemplate GetDocumentTemplate"
    BudgetCheck
3213     defaultTemplate = app.GetDocumentTemplate(mode, "", 0, 0#, 0#)
3214     Err.Clear
3215     On Error GoTo 0
3216     If Len(tried) > 0 Then tried = tried & "; "
3217     tried = tried & "GetDocumentTemplate"
3218     If Len(defaultTemplate) > 0 Then
3219         candidate = TryTemplate(defaultTemplate, tried)
3220         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3223             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (GetDocumentTemplate)"
3224             FindTemplate = candidate
3225             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3230     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": FindTemplate GetExecutablePath"
    BudgetCheck
3233     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3236     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3239     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
3240     roots = folders
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3243     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
3244     For Each folder In Split(folders, ";")
3245         folder = Trim$(CStr(folder))
3246         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3249             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
3250             If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3253                 TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3254                 FindTemplate = candidate
3255                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3259             match = fs.BuildPath(folder, "*." & extension)
3260             If Len(tried) > 0 Then tried = tried & "; "
3261             tried = tried & match
    stepLabel = currentIdentity & ": FindTemplate FolderExists"
    BudgetCheck
3264             If fs.FolderExists(folder) Then
3265                 match = Dir$(match)
3266                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3269                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
3270                     If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3273                         TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3274                         FindTemplate = candidate
3275                         Exit Function
                    End If
3277                     match = Dir$()
                Loop
            End If
        End If
    Next folder
    ' Not in the usual places: a recursive, case-insensitive search (depth 8, 20000 entries) of the File Locations folders, every
    ' %ProgramData%\SOLIDWORKS* folder, %ProgramFiles%\SOLIDWORKS Corp and %PUBLIC%; the standard file name wins.
3284     roots = roots & ProgramRoots(fs)
3285     If Len(EnvText("PUBLIC")) > 0 Then roots = roots & ";" & EnvText("PUBLIC")
3286     budget = TEMPLATE_SEARCH_BUDGET
3287     For Each folder In Split(roots, ";")
3288         folder = Trim$(CStr(folder))
3289         If Len(folder) > 0 And Len(hit) = 0 And budget > 0 Then
3290             If Len(tried) > 0 Then tried = tried & "; "
3291             tried = tried & folder & " (and below)"
3292             hit = FindByExt(fs, CStr(folder), extension, filename, 0, budget, firstAny)
        End If
    Next folder
3295     If Len(hit) = 0 Then hit = firstAny
3296     If Len(hit) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3299         TemplateSay kind & " template: " & fs.GetFileName(hit) & " (found by searching below the template and SolidWorks folders)"
3300         FindTemplate = hit
3301         Exit Function
    End If
3303     TemplateSay kind & " template: none found (looked in: " & tried & "); trying SolidWorks' own new document"
3304     hit = BuiltInDocument(kind)
3305     If Len(hit) > 0 Then
3306         FindTemplate = hit
3307         Exit Function
    End If
3309     If kind = "part" Then
3310         hit = MadePartTemplate(fs)
3311         If Len(hit) > 0 Then
3312             FindTemplate = hit
3313             Exit Function
        End If
    End If
3316     Err.Raise 5, , "SolidWorks has no " & kind & " template installed: run the SolidWorks installer > Modify and add templates"
End Function

Private Function ProgramRoots(ByVal fs As Object) As String
    ' ";" + every %ProgramData%\SOLIDWORKS* folder and %ProgramFiles%\SOLIDWORKS Corp (where SolidWorks keeps what it ships).
    Dim data As String, sub1 As Object, files As String, list As String
3322     On Error Resume Next
3323     data = EnvText("PROGRAMDATA")
3324     If Len(data) > 0 Then
    stepLabel = currentIdentity & ": ProgramRoots FolderExists"
    BudgetCheck
3327         If fs.FolderExists(data) Then
    stepLabel = currentIdentity & ": ProgramRoots GetFolder"
    BudgetCheck
3330             For Each sub1 In fs.GetFolder(data).SubFolders
    stepLabel = currentIdentity & ": ProgramRoots Name"
    BudgetCheck
3333                 If UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then list = list & ";" & sub1.Path
            Next sub1
        End If
    End If
3337     files = EnvText("PROGRAMFILES")
3338     If Len(files) > 0 Then list = list & ";" & files & "\SOLIDWORKS Corp"
3339     Err.Clear
3340     ProgramRoots = list
End Function

Private Function FindByExt(ByVal fs As Object, ByVal path As String, ByVal ext As String, ByVal standard As String, ByVal depth As Long, ByRef budget As Long, ByRef firstAny As String) As String
    ' A recursive, case-insensitive search for *.ext (depth 8, a shared budget of entries): the file named standard wins wherever it is; else the first
    ' other one is left in firstAny.
    Dim fileItem As Object, dirItem As Object, hit As String
3347     On Error Resume Next
3348     If depth > 8 Or budget <= 0 Then Exit Function
    stepLabel = currentIdentity & ": FindByExt FolderExists"
    BudgetCheck
3351     If Not fs.FolderExists(path) Then Exit Function
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3354     For Each fileItem In fs.GetFolder(path).Files
3355         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt GetExtensionName"
    BudgetCheck
3358         If LCase$(fs.GetExtensionName(fileItem.Name)) = LCase$(ext) Then
    stepLabel = currentIdentity & ": FindByExt Name"
    BudgetCheck
3361             If LCase$(fileItem.Name) = LCase$(standard) Then
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3364                 FindByExt = fileItem.Path
3365                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3369             If Len(firstAny) = 0 Then firstAny = fileItem.Path
        End If
    Next fileItem
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3374     For Each dirItem In fs.GetFolder(path).SubFolders
3375         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3378         hit = FindByExt(fs, dirItem.Path, ext, standard, depth + 1, budget, firstAny)
3379         If Len(hit) > 0 Then
3380             FindByExt = hit
3381             Exit Function
        End If
3383         If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function NewFromTemplate(ByVal template As String) As Object
    ' ISldWorks.NewDocument for a resolved template: a file path, or one of SolidWorks' own built-in new-document calls.
3389     Select Case template
        Case "<NewPart>"
    stepLabel = currentIdentity & ": NewFromTemplate NewPart"
    BudgetCheck
3393             Set NewFromTemplate = app.NewPart()
        Case "<NewAssembly>"
    stepLabel = currentIdentity & ": NewFromTemplate NewAssembly"
    BudgetCheck
3397             Set NewFromTemplate = app.NewAssembly()
        Case "<Empty>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3401             Set NewFromTemplate = app.NewDocument("", 0, 0#, 0#)
        Case "<EmptyDrawing>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3405             Set NewFromTemplate = app.NewDocument("", 12, 0.2794, 0.4318)
        Case Else
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3409             Set NewFromTemplate = app.NewDocument(template, 0, 0#, 0#)
    End Select
End Function

Private Function BuiltInDocument(ByVal kind As String) As String
    ' No template file anywhere (Default Templates empty and greyed out, 2026-12-01): SolidWorks' own new-document calls, each checked with one test
    ' document that is closed again. "" when none makes a document.
    Dim names As Variant, itemName As Variant, test As Object
3417     Select Case kind
        Case "part"
3419             names = Array("<NewPart>", "<Empty>")
        Case "assembly"
3421             names = Array("<NewAssembly>", "<Empty>")
        Case Else
3423             names = Array("<EmptyDrawing>")
    End Select
3425     For Each itemName In names
3426         Set test = Nothing
3427         On Error Resume Next
3428         Set test = NewFromTemplate(CStr(itemName))
3429         If Err.Number <> 0 Then
3430             TemplateSay kind & " template: " & CStr(itemName) & " gave nothing (" & PrivacyScrub(Err.Description) & ")"
3431             Err.Clear
        End If
3433         On Error GoTo 0
3434         If Not test Is Nothing Then
3435             On Error Resume Next
    stepLabel = currentIdentity & ": BuiltInDocument CloseDoc"
    BudgetCheck
3438             app.CloseDoc test.GetTitle()
3439             Err.Clear
3440             On Error GoTo 0
3441             TemplateSay kind & " template: SolidWorks' own " & CStr(itemName) & " made one test document: used for every recipe"
3442             BuiltInDocument = CStr(itemName)
3443             Exit Function
        End If
    Next itemName
End Function

Private Function MadePartTemplate(ByVal fs As Object) As String
    ' Last route for a part: open a part that ships with SolidWorks read-only, delete every feature after the origin so no body is left, and save it as
    ' FixtureBuilder-Part.prtdot in a template folder under the neutral output root (never under the user's folder).
    Dim source As String, budget As Long, firstAny As String, roots As String, folder As Variant, part As Object, feature As Object
    Dim afterOrigin As Boolean, e As Long, w As Long, outFolder As String, outFile As String, bodies As Variant
3453     On Error Resume Next
3454     budget = 2 * TEMPLATE_SEARCH_BUDGET
3455     roots = ProgramRoots(fs)
3456     For Each folder In Split(roots, ";")
3457         If Len(CStr(folder)) > 0 And Len(firstAny) = 0 Then FindByExt fs, CStr(folder), "sldprt", "", 0, budget, firstAny
    Next folder
3459     source = firstAny
3460     If Len(source) = 0 Then
3461         TemplateSay "part template: no part shipped with SolidWorks was found to make a template from"
3462         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate OpenDoc6"
    BudgetCheck
3466     Set part = app.OpenDoc6(source, swDocPART, 3, "", e, w)
3467     If part Is Nothing Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3470         TemplateSay "part template: could not open " & fs.GetFileName(source) & " (error " & CStr(e) & ")"
3471         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate ClearSelection2"
    BudgetCheck
3475     part.ClearSelection2 True
    stepLabel = currentIdentity & ": MadePartTemplate FirstFeature"
    BudgetCheck
3478     Set feature = part.FirstFeature()
3479     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": MadePartTemplate Select2" & " " & apiInputs & " " & callInputs
    BudgetCheck
3482         If afterOrigin Then feature.Select2 True, -1
    stepLabel = currentIdentity & ": MadePartTemplate GetTypeName2"
    BudgetCheck
3485         If feature.GetTypeName2() = "OriginProfileFeature" Then afterOrigin = True
    stepLabel = currentIdentity & ": MadePartTemplate GetNextFeature"
    BudgetCheck
3488         Set feature = feature.GetNextFeature()
    Loop
    stepLabel = currentIdentity & ": MadePartTemplate DeleteSelection2"
    BudgetCheck
3492     If Not part.Extension.DeleteSelection2(3) Then part.EditDelete
3493     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate ForceRebuild3"
    BudgetCheck
3496     part.ForceRebuild3 False
    stepLabel = currentIdentity & ": MadePartTemplate GetBodies2"
    BudgetCheck
3499     bodies = part.GetBodies2(0, False)
3500     If Not IsEmpty(bodies) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3503         TemplateSay "part template: " & fs.GetFileName(source) & " still has a body after its features were deleted; not used"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3506         app.CloseDoc part.GetTitle()
3507         Exit Function
    End If
3509     outFolder = templateRoot & "\template"
3510     If Len(templateRoot) = 0 Or Len(PersonalWhy(outFolder, True)) > 0 Then
3511         TemplateSay "part template: no neutral folder to save the made template in"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3514         app.CloseDoc part.GetTitle()
3515         Exit Function
    End If
3517     EnsureFolder fs, outFolder
3518     outFile = outFolder & "\FixtureBuilder-Part.prtdot"
    stepLabel = currentIdentity & ": MadePartTemplate SaveAs"
    BudgetCheck
3521     If Not part.Extension.SaveAs(outFile, 0, 1, Nothing, e, w) Then outFile = ""
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3524     app.CloseDoc part.GetTitle()
3525     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate FileExists"
    BudgetCheck
3528     If Len(outFile) > 0 And fs.FileExists(outFile) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3531         TemplateSay "part template: made FixtureBuilder-Part.prtdot from " & fs.GetFileName(source) & " (features deleted, no body)"
3532         MadePartTemplate = outFile
    Else
3534         TemplateSay "part template: saving the made template failed (error " & CStr(e) & ")"
    End If
End Function

Private Function PreflightOutput(ByVal fs As Object, ByVal target As String) As String
    ' Before the run folder is made: the neutral output folder must be writable. "" when it is, else the message that stops the run once, with the fix.
    Dim failure As String, number As Long, channel As Integer
3541     On Error Resume Next
3542     EnsureFolder fs, target
3543     If Err.Number = 0 Then
3544         channel = FreeFile
3545         Open target & "\.fixture-write-test" For Output As #channel
3546         Print #channel, "x"
3547         Close #channel
    stepLabel = currentIdentity & ": PreflightOutput DeleteFile"
    BudgetCheck
3550         If Err.Number = 0 Then fs.DeleteFile target & "\.fixture-write-test", True
    End If
3552     If Err.Number <> 0 Then
3553         number = Err.Number
3554         failure = PrivacyScrub(Err.Description)
3555         Err.Clear
3556         PreflightOutput = "The output folder cannot be written (" & failure & ", error " & Hex$(number) & "). Fix: choose a folder this Windows account can write to " & _
            "(the launcher's settings, or OUTPUT_FOLDER at the top of the macro), but not one in your user profile or OneDrive. Nothing was built."
    End If
3559     Err.Clear
End Function

Private Function PreflightWritable(ByVal fs As Object, ByVal folder As String) As String
    ' "" when one small file can be made and deleted in folder, else "error <hex number> <text>".
    Dim channel As Integer
3565     On Error Resume Next
3566     channel = FreeFile
3567     Open folder & "\.fixture-write-test" For Output As #channel
3568     Print #channel, "x"
3569     Close #channel
    stepLabel = currentIdentity & ": PreflightWritable DeleteFile"
    BudgetCheck
3572     If Err.Number = 0 Then fs.DeleteFile folder & "\.fixture-write-test", True
3573     If Err.Number <> 0 Then PreflightWritable = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3574     Err.Clear
End Function

Private Sub PreflightSay(ByVal folder As String, ByVal itemName As String, ByVal failure As String)
    ' One `preflight` log line: ok, or the error with its number in hex.
3579     AppendLog folder, "preflight", "preflight", 0, 0, "preflight: " & itemName & ": " & IIf(Len(failure) = 0, "ok", failure)
End Sub

Private Sub PreflightRun(ByVal folder As String, ByVal kinds As String)
    ' The short check before the first recipe (about 5 s), one log line each: the templates resolve, one throw-away part is made and closed without
    ' saving, STEP AP214 is set, the output folder and the Desktop are writable. Anything wrong is logged and the recipes still run: a precondition that
    ' would fail every recipe (no template at all, an output folder that cannot be written) has already stopped the run.
    Dim kind As Variant, failure As String, test As Object, fs As Object, desk As String, why As String, stepActual As Long
3587     Set fs = CreateObject("Scripting.FileSystemObject")
3588     For Each kind In Array("part", "assembly", "drawing")
3589         If InStr(kinds, CStr(kind)) > 0 Then
3590             failure = ""
3591             On Error Resume Next
3592             ResolveTemplate CStr(kind)
3593             If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3594             Err.Clear
3595             On Error GoTo 0
3596             PreflightSay folder, CStr(kind) & " template", failure
        End If
    Next kind
3599     If InStr(kinds, "part") > 0 Then
3600         failure = ""
3601         On Error Resume Next
3602         Set test = NewFromTemplate(ResolveTemplate("part"))
3603         If Err.Number = 0 And test Is Nothing Then Err.Raise 5, , "no part was made"
    stepLabel = currentIdentity & ": PreflightRun CloseDoc"
    BudgetCheck
3606         If Err.Number = 0 Then app.CloseDoc test.GetTitle()
3607         If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3608         Err.Clear
3609         On Error GoTo 0
3610         PreflightSay folder, "throw-away part", failure
    End If
3612     If InStr(kinds, "part") > 0 Or InStr(kinds, "assembly") > 0 Then
3613         failure = ""
3614         stepActual = -1
3615         On Error Resume Next
    stepLabel = currentIdentity & ": PreflightRun GetUserPreferenceIntegerValue"
    BudgetCheck
3618         stepActual = app.GetUserPreferenceIntegerValue(78)
3619         AppendLog folder, "setup", "STEP AP", 0, 0, "STEP AP: wanted 214, SolidWorks reports " & CStr(stepActual)
3620         On Error GoTo 0
3621         If stepActual <> 214 And stepActual <> 242 Then failure = "error 5 STEP AP214 is not set (SolidWorks reports " & CStr(stepActual) & ")"
3622         PreflightSay folder, "STEP AP214", failure
    End If
3624     PreflightSay folder, "output folder", PreflightWritable(fs, folder)
3625     desk = DesktopFolder(why)
3626     If Len(desk) = 0 Then
3627         PreflightSay folder, "Desktop", "error 5 no Desktop folder: the zip will stay in the output folder"
    ElseIf Not fs.FolderExists(desk) Then
3629         PreflightSay folder, "Desktop", "error 5 the Desktop folder is missing: the zip will stay in the output folder"
    Else
3631         PreflightSay folder, "Desktop", PreflightWritable(fs, desk)
    End If
End Sub

Private Sub Require(ByVal value As Object, ByVal message As String)
3636     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
    BudgetCheck
3643     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
3644     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
3645     InspectStep path
3646     ExportGuard path
3647     NativeAfterSave path
3648     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
3653     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
    BudgetCheck
3656     ext = LCase$(fs.GetExtensionName(path))
3657     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
    BudgetCheck
3660     If Not fs.FileExists(path) Then Exit Sub
3661     On Error Resume Next
3662     If ext = "dxf" Then
3663         text = SweepRead(path)
3664         If Err.Number = 0 Then
3665             cleaned = PrivacyScrub(text)
3666             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
3669         problem = PdfGuard(path)
    End If
3671     If Err.Number <> 0 Then
3672         problem = "could not be checked"
3673         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
3675     Err.Clear
3676     On Error GoTo 0
3677     If Len(problem) > 0 Then
3678         If ext = "pdf" Then
3679             privateKept = True
3680             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
    BudgetCheck
3683             NameHold fs.GetFileName(path), problem
3684             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
3685             Exit Sub
        End If
3687         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
3688         stepLabel = currentIdentity & ": pdf privacy check"
3689         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
3694     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
3695     If nameHolds.Exists(leaf) Then
3696         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
3698         nameHolds(leaf) = reason
    End If
3700     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
3701     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
3702     If nameFound.Exists(leaf) Then
3703         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
3705         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
3711     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
    BudgetCheck
3714     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
    BudgetCheck
3717     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
    BudgetCheck
3720     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
    BudgetCheck
3723     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
    BudgetCheck
3726         word = CStr(item.SubMatches(1))
3727         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
3729     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
3730     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3731     For Each word In words
3732         If Len(CStr(word)) > 0 Then
3733             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
3734                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
3738     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
3743     Set seen = CreateObject("Scripting.Dictionary")
3744     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3745     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3746     For k = 0 To 4
3747         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
3748             If Not seen.Exists(CStr(words(k))) Then
3749                 seen.Add CStr(words(k)), True
3750                 If Len(result) > 0 Then result = result & ", "
3751                 result = result & CStr(words(k))
            End If
        End If
    Next k
3755     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
3761     Set seen = CreateObject("Scripting.Dictionary")
3762     For Each note In Split(reason, "; ")
3763         parts = Split(CStr(note), " held ", 2)
3764         where = parts(0): kinds = ""
3765         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
3766         Select Case where
        Case "/Author", "dc:creator": place = "in the PDF's author field"
        Case "/Title", "dc:title": place = "in the PDF's title field"
        Case "/Subject", "dc:description": place = "in the PDF's subject field"
        Case "/Keywords", "pdf:Keywords": place = "in the PDF's keywords field"
        Case "/Creator", "xmp:CreatorTool": place = "in the PDF's creator field"
        Case "/Producer", "pdf:Producer": place = "in the PDF's producer field"
        Case "inside a content stream": place = "printed inside the drawing"
        Case "run folder": place = "in the saved file path (your run folder)"
        Case Else: place = "elsewhere in the PDF"
        End Select
3777         labels = ""
3778         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
3779         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
3780         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
3781         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
3782         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
3783         joined = ""
3784         If Len(labels) > 0 Then
3785             values = Split(Mid$(labels, 2), "|")
3786             For k = 0 To UBound(values)
3787                 If k > 0 Then
3788                     If k = UBound(values) Then
3789                         joined = joined & " and "
                    Else
3791                         joined = joined & ", "
                    End If
                End If
3794                 joined = joined & values(k)
            Next k
        End If
3797         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
    BudgetCheck
3800         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
    BudgetCheck
3803             seen.Add place, True
3804             If Len(result) > 0 Then result = result & "; "
3805             result = result & place
        End If
    Next note
3808     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
3814     Set fs = CreateObject("Scripting.FileSystemObject")
3815     namesAllowed = False
3816     If nameHolds Is Nothing Then Exit Sub
3817     For Each key In nameHolds.Keys
3818         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
3819             activeCount = activeCount + 1
3820             If Len(CStr(nameFound(key))) > 0 Then
3821                 count = count + 1
3822                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
3826     If activeCount = 0 Then Exit Sub
3827     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
3829     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
3830     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
3831     namesAllowed = (answer = vbOK)
3832     listing = ""
3833     For Each key In nameHolds.Keys
3834         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
3836     If count > 0 Then
3837         If namesAllowed Then
3838             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
3840             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
3843     Set regex = CreateObject("VBScript.RegExp")
3844     regex.Global = True
3845     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
3846     Set rows = regex.Execute(resultRows)
3847     Set leafRx = CreateObject("VBScript.RegExp")
3848     leafRx.Global = True
3849     leafRx.Pattern = """([^""]+)"""
3850     For Each row In rows
3851         prefix = row.Value
3852         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
3853         held = False
3854         rowAllowed = namesAllowed
3855         reason = ""
3856         For Each leaf In leafRx.Execute(listing)
3857             key = CStr(leaf.SubMatches(0))
3858             If nameHolds.Exists(key) Then
3859                 held = True
3860                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
3861                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
3864         If held Then
3865             If rowAllowed Then
3866                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
3867                 RecordMitigation "name-allowed", False, True
3868                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
3869                 rowPos = InStr(resultRows, prefix)
3870                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
3871                 If mitigationPos > Len("""mitigations"":{") Then
3872                     tail = Mid$(resultRows, mitigationPos)
3873                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
3876                 On Error GoTo MoveFailed
3877                 Set moves = Nothing
3878                 target = folder & "-private"
3879                 If Not fs.FolderExists(target) Then fs.CreateFolder target
3880                 Set moves = CreateObject("Scripting.Dictionary")
3881                 updated = prefix
3882                 For Each leaf In leafRx.Execute(listing)
3883                     key = CStr(leaf.SubMatches(0))
3884                     destination = fs.BuildPath(target, CStr(key))
3885                     number = 2
3886                     Do While fs.FileExists(destination)
3887                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
3888                         number = number + 1
                    Loop
3890                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
3891                     moves.Add CStr(key), destination
3892                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
3894                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
3895                 resultRows = Replace(resultRows, prefix, updated)
3896                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
3897                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
3901         On Error GoTo 0
    Next row
3903     For Each key In nameHolds.Keys
3904         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
3905             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
3908     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
3909     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
3910     Exit Sub
MoveFailed:
3912     reason = Err.Description
3913     On Error Resume Next
3914     If Not moves Is Nothing Then
3915         For Each movedKey In moves.Keys
3916             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
3919     On Error GoTo 0
3920     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
3921     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
3922     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
3923     resultRows = Replace(resultRows, prefix, updated)
3924     tail = NameCleanupFailed(fs, folder, listing, leafRx)
3925     If Len(tail) = 0 Then tail = "private move failed"
3926     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
3927     Err.Clear
3928     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
3933     On Error Resume Next
3934     For Each leaf In leafRx.Execute(listing)
3935         key = CStr(leaf.SubMatches(0))
3936         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3937         If Err.Number <> 0 Then
3938             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3939             Err.Clear
        End If
    Next leaf
3942     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
3948     little = BytesAsLatin1(word, "unicode")
3949     For i = 1 To Len(little) - 1 Step 2
3950         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
3952     needle = AsciiLower(needle)
3953     If Len(needle) = 0 Then Exit Function
3954     pos = InStr(1, data, needle, vbBinaryCompare)
3955     Do While pos > 0
3956         before = ""
3957         after = ""
3958         If pos > 2 Then
3959             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
3961         If pos + Len(needle) < Len(data) Then
3962             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
3964         If wholeWord Then
3965             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
3967             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
3969         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
3975     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3976     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3977     scan = AsciiLower(data)
3978     For k = 0 To 4
3979         word = CStr(words(k))
3980         If Len(word) > 0 Then
3981             For Each f In Array(word, LCase$(word), UCase$(word))
3982                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
3983                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
3984                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
3994     invalid = False
3995     i = 1
3996     Do While i <= Len(value)
3997         ch = Mid$(value, i, 1)
3998         If ch = "&" Then
3999             finish = InStr(i + 1, value, ";")
4000             If finish = 0 Then GoTo InvalidReference
4001             token = Mid$(value, i + 1, finish - i - 1)
4002             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
4009                     radix = 10
4010                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
4011                     digits = Mid$(token, 2)
4012                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
4013                     If Len(digits) = 0 Then GoTo InvalidReference
4014                     code = 0
4015                     For k = 1 To Len(digits)
4016                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
4017                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
4018                         code = code * radix + digit
4019                         If code > 1114111 Then GoTo InvalidReference
                    Next k
4021                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
4022                     If code < 65536 Then
4023                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
4025                         code = code - 65536
4026                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
4028                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
4030             i = finish
        End If
4032         result = result & ch
4033         i = i + 1
    Loop
4035     PdfXmpDecoded = result
4036     Exit Function
InvalidReference:
4038     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
4043     i = 2
4044     Do While i < Len(value)
4045         c = Mid$(value, i, 1)
4046         If Left$(value, 1) = "<" Then
4047             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
4049             i = i + 1
4050             c = Mid$(value, i, 1)
4051             If c >= "0" And c <= "7" Then
4052                 code = 0
4053                 k = 0
4054                 Do While i < Len(value) And k < 3
4055                     c = Mid$(value, i, 1)
4056                     If c < "0" Or c > "7" Then Exit Do
4057                     code = code * 8 + CLng(c)
4058                     i = i + 1
4059                     k = k + 1
                Loop
4061                 result = result & ChrW(code And 255)
4062                 i = i - 1
            Else
4064                 If c = vbCr Or c = vbLf Then
4065                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
4067                     If c = "n" Then c = vbLf
4068                     If c = "r" Then c = vbCr
4069                     If c = "t" Then c = vbTab
4070                     If c = "b" Then c = ChrW(8)
4071                     If c = "f" Then c = ChrW(12)
4072                     result = result & c
                End If
            End If
        Else
4076             result = result & c
        End If
4078         i = i + 1
    Loop
4080     If Left$(value, 1) = "<" Then
4081         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
4082         For i = 1 To Len(digits) Step 2
4083             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
4086     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
4087         digits = ""
4088         For i = 3 To Len(result) - 1 Step 2
4089             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
4091         result = digits
    End If
4093     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
4098     start = InStrRev(Left$(data, pos), "stream" & vbLf)
4099     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4100     Do While start > 1
4101         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
4102         finish = start - 1
4103         start = InStrRev(Left$(data, finish), "stream" & vbLf)
4104         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
4106     If start > 0 Then
4107         finish = InStr(start, data, "endstream")
4108         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
4115     i = 1
4116     Do While i <= Len(itemName)
4117         code = Mid$(itemName, i + 1, 2)
4118         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
4119             result = result & ChrW(CLng("&H" & code))
4120             i = i + 3
        Else
4122             result = result & Mid$(itemName, i, 1)
4123             i = i + 1
        End If
    Loop
4126     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
4132     i = start
4133     Do While i <= limit
4134         c = Mid$(data, i, 1)
4135         If c = "\" Then
4136             i = i + 1
        ElseIf c = "(" Then
4138             depth = depth + 1
        ElseIf c = ")" Then
4140             depth = depth - 1
4141             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
4143         i = i + 1
    Loop
End Function

Private Function PdfDictionaryBefore(ByVal data As String, ByVal keyword As Long) As String
    ' The dictionary (nested ones included) that ends just before the "stream" keyword at keyword; "" when none does.
    Dim head As String, depth As Long, i As Long, pair As String
4150     head = RTrim$(Left$(data, keyword - 1))
4151     If Right$(head, 2) <> ">>" Then Exit Function
4152     depth = 1
4153     i = Len(head) - 2
4154     Do While i > 1 And depth > 0
4155         pair = Mid$(head, i - 1, 2)
4156         If pair = ">>" Then depth = depth + 1: i = i - 1
4157         If pair = "<<" Then depth = depth - 1: i = i - 1
4158         If depth > 0 Then i = i - 1
    Loop
4160     If depth <> 0 Then Exit Function
4161     PdfDictionaryBefore = Mid$(head, i)
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object
4166     If Not PdfInStream(data, pos) Then Exit Function
4167     start = InStrRev(Left$(data, pos), "stream")
4168     head = PdfDictionaryBefore(data, start)
4169     If Len(head) = 0 Then Exit Function
4170     head = PdfNameDecoded(head)
4171     Set regex = CreateObject("VBScript.RegExp")
4172     regex.Pattern = "/Type\s*/Metadata\b"
4173     If Not regex.Test(head) Then Exit Function
4174     regex.Pattern = "/Filter\b"
4175     If regex.Test(head) Then Exit Function
4176     PdfPlainMetadata = True
End Function

Private Function PdfClass(ByVal dictionary As String) As String
    ' "/Type /Page /Filter /FlateDecode" of a dictionary: only names from a short list of structural ones are ever written (any other is "/other"), never a value.
    Dim regex As Object, found As Object, typeName As String, filterName As String
4182     dictionary = PdfNameDecoded(dictionary)
4183     Set regex = CreateObject("VBScript.RegExp")
4184     regex.Pattern = "/Type\s*/([A-Za-z0-9]+)"
4185     Set found = regex.Execute(dictionary)
4186     If found.Count = 0 Then
4187         typeName = "no /Type"
    Else
4189         typeName = CStr(found(0).SubMatches(0))
4190         If InStr("|Metadata|ObjStm|XObject|Page|Pages|Catalog|Font|FontDescriptor|XRef|Annot|ExtGState|Pattern|Group|", "|" & typeName & "|") = 0 Then typeName = "other"
4191         typeName = "/Type /" & typeName
    End If
4193     regex.Pattern = "/Filter\s*\[?\s*/([A-Za-z0-9]+)"
4194     Set found = regex.Execute(dictionary)
4195     If found.Count = 0 Then
4196         filterName = "no /Filter"
    Else
4198         filterName = CStr(found(0).SubMatches(0))
4199         If InStr("|FlateDecode|ASCIIHexDecode|ASCII85Decode|LZWDecode|DCTDecode|", "|" & filterName & "|") = 0 Then filterName = "other"
4200         filterName = "/Filter /" & filterName
    End If
4202     PdfClass = typeName & " " & filterName
End Function

Private Function PdfSpot(ByVal data As String, ByVal pos As Long) As String
    ' Where a hit is, without the hit: its byte offset, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its /Type and /Filter;
    ' else the header, a cross-reference table or the trailer).
    Dim start As Long, dictionary As String, regex As Object, found As Object, last As Long, closeAt As Long, objectEnd As Long
4209     PdfSpot = IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "byte " & CStr(pos - 1) & " of " & CStr(Len(data))
4210     If Len(pdfSpotScope) > 0 Then Exit Function
4211     If PdfInStream(data, pos) Then
4212         start = InStrRev(Left$(data, pos), "stream" & vbLf)
4213         If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4214         If start = 0 Then
4215             PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
        Else
4217             dictionary = PdfDictionaryBefore(data, start)
4218             If Len(dictionary) = 0 Then
4219                 PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
            Else
4221                 PdfSpot = PdfSpot & ", in a stream, " & PdfClass(dictionary)
            End If
        End If
4224         Exit Function
    End If
4226     Set regex = CreateObject("VBScript.RegExp")
4227     regex.Global = True
4228     regex.Pattern = "\b\d+\s+\d+\s+obj\b"
4229     Set found = regex.Execute(Left$(data, pos))
4230     If found.Count = 0 Then
4231         PdfSpot = PdfSpot & ", before the first object (the header)"
4232         Exit Function
    End If
4234     last = found(found.Count - 1).FirstIndex + found(found.Count - 1).Length + 1
4235     closeAt = InStr(last, data, "endobj")
4236     If closeAt > 0 And closeAt < pos Then
4237         PdfSpot = PdfSpot & ", between objects (the cross-reference table or the trailer)"
4238         Exit Function
    End If
4240     objectEnd = last + 4096
4241     If closeAt > 0 And closeAt < objectEnd Then objectEnd = closeAt
4242     PdfSpot = PdfSpot & ", in an object, " & PdfClass(Mid$(data, last, objectEnd - last))
End Function

Private Function PdfKindRegion(ByVal data As String) As Long
    ' The 1-based position where the first name PdfKind finds in data ends: found by 768-byte window, then by halving the window (1 when none does or the data is over 256 KB).
    Dim start As Long, windowText As String, low As Long, high As Long, middle As Long
4248     PdfKindRegion = 1
4249     If Len(data) > 262144 Then Exit Function
4250     For start = 1 To Len(data) Step 512
4251         windowText = Mid$(data, start, 768)
4252         If Len(PdfKind(windowText)) > 0 Then
4253             low = 1
4254             high = Len(windowText)
4255             Do While low < high
4256                 middle = (low + high) \ 2
4257                 If Len(PdfKind(Left$(windowText, middle))) > 0 Then
4258                     high = middle
                Else
4260                     low = middle + 1
                End If
            Loop
4263             PdfKindRegion = start + low - 1
4264             Exit Function
        End If
    Next start
End Function

Private Sub PdfAddSpot(ByVal kind As String, ByVal data As String, ByVal pos As Long)
    ' Remember an unexplained ("elsewhere") hit: its kind and where it is. PdfLogSpots writes them once the decode helper has run, so each line says the helper's real status.
4271     pdfSpots = pdfSpots & kind & "|" & PdfSpot(data, pos) & vbLf
End Sub

Private Sub PdfLogSpots()
    Dim entry As Variant, cut As Long
4276     For Each entry In Split(pdfSpots, vbLf)
4277         If Len(CStr(entry)) > 0 Then
4278             cut = InStr(CStr(entry), "|")
4279             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus
        End If
    Next entry
4282     pdfSpots = ""
End Sub

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
4289     cleaned = data
4290     unsafe = False
4291     On Error GoTo PlanStopped
4292     pdfPhase = "string scan"
4293     Set regex = CreateObject("VBScript.RegExp")
4294     regex.Global = True
4295     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4296     Set streamSpans = regex.Execute(data)
4297     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
4298     Set found = regex.Execute(data)
4299     skipTo = 0
4300     For Each item In found
4301         If item.FirstIndex < skipTo Then GoTo StringDone
4302         value = CStr(item.SubMatches(2))
4303         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
4304         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
4306             literalLimit = Len(data)
4307             inRaw = False
4308             Do While streamAt < streamSpans.Count
4309                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
4310                 streamAt = streamAt + 1
            Loop
4312             If streamAt < streamSpans.Count Then
4313                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
4315             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
4316             If literalEnd = 0 Then
4317                 If inRaw Then
4318                     skipTo = literalLimit
4319                     GoTo StringDone
                End If
4321                 If Len(notes) > 0 Then notes = notes & "; "
4322                 kind = PdfKind(data)
4323                 If Len(kind) = 0 Then kind = "an unknown name kind"
4324                 notes = notes & "elsewhere held " & kind
4325                 PdfAddSpot kind, data, pos
4326                 unsafe = True
4327                 Exit For
            End If
4329             value = Mid$(data, pos, literalEnd - pos + 1)
4330             skipTo = literalEnd
        End If
4332         kind = PdfKind(PdfDecoded(value))
4333         If Len(kind) > 0 Then
4334             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
4335             where = "/" & keyName
4336             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
4337             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
4338             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
4339             If Len(notes) > 0 Then notes = notes & "; "
4340             notes = notes & where & " held " & kind
4341             If where = "elsewhere" Then PdfAddSpot kind, data, pos
4342             If where <> "inside a content stream" And where <> "elsewhere" Then
4343                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
4344                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
4345                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
4350     pdfPhase = "xmp scan"
4351     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
4352     Set packets = regex.Execute(data)
4353     For Each packet In packets
4354         regex.Pattern = "<[^>]*>|[^<]+"
4355         Set nodes = regex.Execute(packet.Value)
4356         field = "elsewhere"
4357         Set fieldStack = New Collection
4358         For Each node In nodes
4359             value = node.Value
4360             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
4361             If invalidReference Then
4362                 If Len(notes) > 0 Then notes = notes & "; "
4363                 notes = notes & "elsewhere held an unknown name kind"
4364                 PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1
4365                 unsafe = True
            End If
4367             If Left$(value, 1) = "<" Then
4368                 If Len(decodedKind) > 0 Then
4369                     If Len(notes) > 0 Then notes = notes & "; "
4370                     notes = notes & "elsewhere held " & decodedKind
4371                     PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1
4372                     unsafe = True
                End If
4374                 If Left$(value, 2) = "</" Then
4375                     field = "elsewhere"
4376                     If fieldStack.Count > 0 Then
4377                         field = CStr(fieldStack(fieldStack.Count))
4378                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
4381                     fieldStack.Add field
4382                     allowed = False
4383                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
4384                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
4385                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
4387                     If Not allowed Then
4388                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
4389                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
4393                 kind = decodedKind
4394                 If Len(kind) > 0 Then
4395                     pos = packet.FirstIndex + node.FirstIndex + 1
4396                     where = field
4397                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
4398                     If Len(notes) > 0 Then notes = notes & "; "
4399                     notes = notes & where & " held " & kind
4400                     If where = "elsewhere" Then PdfAddSpot kind, data, pos
4401                     If where = "elsewhere" Or where = "inside a content stream" Then
4402                         unsafe = True
                    Else
4404                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
4410     pdfPhase = "stream scan"
4411     outside = cleaned
4412     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4413     For Each item In regex.Execute(cleaned)
4414         kind = PdfKind(item.Value)
4415         If Len(kind) > 0 Then
4416             If Len(notes) > 0 Then notes = notes & "; "
4417             notes = notes & "inside a content stream held " & kind
4418             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
4419                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
4421                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
4423             unsafe = True
        End If
4425         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
4427     pdfPhase = "outside scan"
4428     kind = PdfKind(outside)
4429     If Len(kind) > 0 Then
4430         If Len(notes) > 0 Then notes = notes & "; "
4431         notes = notes & "elsewhere held " & kind
4432         PdfAddSpot kind, data, PdfKindRegion(outside)
4433         unsafe = True
    End If
4435     PdfPlan = notes
4436     Exit Function
PlanStopped:
    ' The check itself stopped (an error in the step named by pdfPhase): an unexplained hit, held, and the caller still runs the decode helper.
4439     pdfFailure = "the " & pdfPhase & " step stopped with error " & CStr(Err.Number) & " at line " & CStr(Erl) & " (" & CleanError(Err.Description) & ")"
4440     Err.Clear
4441     unsafe = True
4442     If Len(notes) > 0 Then notes = notes & "; "
4443     notes = notes & "elsewhere held an unknown name kind"
4444     pdfSpots = pdfSpots & "an unknown name kind|" & IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "the " & pdfPhase & " step stopped with error" & vbLf
4445     Resume PlanDone
PlanDone:
4447     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
4452     Set stream = CreateObject("ADODB.Stream")
4453     stream.Type = 2
4454     stream.Charset = "iso-8859-1"
4455     stream.Open
4456     stream.WriteText data
4457     stream.SaveToFile path, 2
4458     stream.Close
End Sub

Private Function ZlibPow2(ByVal n As Long) As Long
4462     ZlibPow2 = CLng(2 ^ n)
End Function

Private Function ZlibBits(ByVal need As Long) As Long
    ' The next need bits of the deflate stream, least significant first (the same reading as zlib's puff.c).
    Dim value As Long
4468     value = zlibBitBuf
4469     Do While zlibBitCnt < need
4470         If zlibPos > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4471         value = value Or (CLng(zlibIn(zlibPos)) * ZlibPow2(zlibBitCnt))
4472         zlibPos = zlibPos + 1
4473         zlibBitCnt = zlibBitCnt + 8
    Loop
4475     zlibBitBuf = value \ ZlibPow2(need)
4476     zlibBitCnt = zlibBitCnt - need
4477     ZlibBits = value And (ZlibPow2(need) - 1)
End Function

Private Sub ZlibPut(ByVal b As Long)
4481     If zlibOutLen >= zlibLimit Then Err.Raise 5, , "inflate: size"
4482     If zlibOutLen > UBound(zlibOut) Then ReDim Preserve zlibOut(0 To zlibOutLen * 2 + 1023)
4483     zlibOut(zlibOutLen) = CByte(b)
4484     zlibOutLen = zlibOutLen + 1
End Sub

Private Function ZlibBuild(ByRef count() As Long, ByRef symbol() As Long, ByVal start As Long, ByVal n As Long) As Long
    ' A canonical Huffman code from the lengths zlibLens(start ...): count per length, symbols in order. Returns the unused code space (0 = complete).
    Dim offs(0 To 15) As Long, i As Long, slack As Long
4490     For i = 0 To 15
4491         count(i) = 0
    Next i
4493     For i = 0 To n - 1
4494         count(zlibLens(start + i)) = count(zlibLens(start + i)) + 1
    Next i
4496     slack = 1
4497     For i = 1 To 15
4498         slack = slack * 2 - count(i)
4499         If slack < 0 Then Err.Raise 5, , "inflate: over-subscribed code"
    Next i
4501     offs(1) = 0
4502     For i = 1 To 14
4503         offs(i + 1) = offs(i) + count(i)
    Next i
4505     For i = 0 To n - 1
4506         If zlibLens(start + i) <> 0 Then
4507             symbol(offs(zlibLens(start + i))) = i
4508             offs(zlibLens(start + i)) = offs(zlibLens(start + i)) + 1
        End If
    Next i
4511     ZlibBuild = slack
End Function

Private Function ZlibDecode(ByRef count() As Long, ByRef symbol() As Long) As Long
    Dim code As Long, first As Long, idx As Long, length As Long, cnt As Long
4516     For length = 1 To 15
4517         code = code Or ZlibBits(1)
4518         cnt = count(length)
4519         If code - cnt < first Then
4520             ZlibDecode = symbol(idx + (code - first))
4521             Exit Function
        End If
4523         idx = idx + cnt
4524         first = (first + cnt) * 2
4525         code = code * 2
    Next length
4527     Err.Raise 5, , "inflate: bad code"
End Function

Private Sub ZlibCodes()
    Dim sym As Long, length As Long, dist As Long, k As Long
    Dim lenBase As Variant, lenExtra As Variant, distBase As Variant, distExtra As Variant
4533     lenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
4534     lenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
4535     distBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
4536     distExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
4537     Do
4538         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4539         If sym < 256 Then
4540             ZlibPut sym
        ElseIf sym = 256 Then
4542             Exit Do
        Else
4544             sym = sym - 257
4545             If sym >= 29 Then Err.Raise 5, , "inflate: bad length symbol"
4546             length = CLng(lenBase(sym)) + ZlibBits(CLng(lenExtra(sym)))
4547             sym = ZlibDecode(zlibDistCount, zlibDistSym)
4548             If sym >= 30 Then Err.Raise 5, , "inflate: bad distance symbol"
4549             dist = CLng(distBase(sym)) + ZlibBits(CLng(distExtra(sym)))
4550             If dist > zlibOutLen Then Err.Raise 5, , "inflate: distance too far back"
4551             For k = 1 To length
4552                 ZlibPut zlibOut(zlibOutLen - dist)
            Next k
        End If
    Loop
End Sub

Private Sub ZlibStored()
    Dim length As Long, k As Long
4560     zlibBitBuf = 0
4561     zlibBitCnt = 0
4562     If zlibPos + 3 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4563     length = CLng(zlibIn(zlibPos)) + CLng(zlibIn(zlibPos + 1)) * 256&
4564     If (length Xor (CLng(zlibIn(zlibPos + 2)) + CLng(zlibIn(zlibPos + 3)) * 256&)) <> 65535 Then Err.Raise 5, , "inflate: stored block length"
4565     zlibPos = zlibPos + 4
4566     If zlibPos + length - 1 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4567     For k = 1 To length
4568         ZlibPut zlibIn(zlibPos)
4569         zlibPos = zlibPos + 1
    Next k
End Sub

Private Sub ZlibFixed()
    Dim sym As Long
4575     For sym = 0 To 143
4576         zlibLens(sym) = 8
    Next sym
4578     For sym = 144 To 255
4579         zlibLens(sym) = 9
    Next sym
4581     For sym = 256 To 279
4582         zlibLens(sym) = 7
    Next sym
4584     For sym = 280 To 287
4585         zlibLens(sym) = 8
    Next sym
4587     ZlibBuild zlibLenCount, zlibLenSym, 0, 288
4588     For sym = 0 To 29
4589         zlibLens(sym) = 5
    Next sym
4591     ZlibBuild zlibDistCount, zlibDistSym, 0, 30
4592     ZlibCodes
End Sub

Private Sub ZlibDynamic()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, rep As Long, prev As Long, slack As Long, order As Variant
4597     order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
4598     nlen = ZlibBits(5) + 257
4599     ndist = ZlibBits(5) + 1
4600     ncode = ZlibBits(4) + 4
4601     If nlen > 286 Or ndist > 30 Then Err.Raise 5, , "inflate: too many codes"
4602     For idx = 0 To 18
4603         zlibLens(idx) = 0
    Next idx
4605     For idx = 0 To ncode - 1
4606         zlibLens(CLng(order(idx))) = ZlibBits(3)
    Next idx
4608     If ZlibBuild(zlibLenCount, zlibLenSym, 0, 19) <> 0 Then Err.Raise 5, , "inflate: incomplete code-length code"
4609     idx = 0
4610     Do While idx < nlen + ndist
4611         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4612         If sym < 16 Then
4613             zlibLens(idx) = sym
4614             idx = idx + 1
        Else
4616             prev = 0
4617             If sym = 16 Then
4618                 If idx = 0 Then Err.Raise 5, , "inflate: repeat with no previous length"
4619                 prev = zlibLens(idx - 1)
4620                 rep = 3 + ZlibBits(2)
            ElseIf sym = 17 Then
4622                 rep = 3 + ZlibBits(3)
            Else
4624                 rep = 11 + ZlibBits(7)
            End If
4626             If idx + rep > nlen + ndist Then Err.Raise 5, , "inflate: too many lengths"
4627             Do While rep > 0
4628                 zlibLens(idx) = prev
4629                 idx = idx + 1
4630                 rep = rep - 1
            Loop
        End If
    Loop
4634     If zlibLens(256) = 0 Then Err.Raise 5, , "inflate: no end-of-block code"
4635     slack = ZlibBuild(zlibLenCount, zlibLenSym, 0, nlen)
4636     If slack <> 0 And nlen <> zlibLenCount(0) + zlibLenCount(1) Then Err.Raise 5, , "inflate: incomplete literal code"
4637     slack = ZlibBuild(zlibDistCount, zlibDistSym, nlen, ndist)
4638     If slack <> 0 And ndist <> zlibDistCount(0) + zlibDistCount(1) Then Err.Raise 5, , "inflate: incomplete distance code"
4639     ZlibCodes
End Sub

Private Sub ZlibInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long)
    ' Raw deflate from zlibIn(first .. last) into zlibOut(0 .. zlibOutLen - 1); raises on bad data or more than limit bytes out.
    Dim finalBlock As Long, kind As Long
4645     zlibPos = first
4646     zlibEnd = last
4647     zlibBitBuf = 0
4648     zlibBitCnt = 0
4649     zlibOutLen = 0
4650     zlibLimit = limit
4651     ReDim zlibOut(0 To 4095)
4652     Do
4653         finalBlock = ZlibBits(1)
4654         kind = ZlibBits(2)
4655         Select Case kind
            Case 0
4657                 ZlibStored
            Case 1
4659                 ZlibFixed
            Case 2
4661                 ZlibDynamic
            Case Else
4663                 Err.Raise 5, , "inflate: bad block type"
        End Select
    Loop While finalBlock = 0
End Sub

Private Function ZlibAdlerMatches(ByVal at As Long) As Boolean
    ' True when the Adler-32 of zlibOut equals the four big-endian bytes at zlibIn(at ...).
    Dim a As Long, b As Long, i As Long
4671     a = 1
4672     b = 0
4673     For i = 0 To zlibOutLen - 1
4674         a = (a + zlibOut(i)) Mod 65521
4675         b = (b + a) Mod 65521
    Next i
4677     ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))
End Function

' ---------------------------------------------------------------- personal paths inside saved SolidWorks files
' SolidWorks stamps its Windows TEMP folder and other paths into each native file, mostly in compressed parts. NativeFileReason reads a
' saved .sld* file, inflates every block frame, wrapped member and zlib stream it finds (streams inside streams too) and searches raw and
' inflated bytes, ASCII and UTF-16LE, for a Users\<name> folder that is not a shared one, and for OneDrive. "" is a PASS. A block that does
' not inflate, or a file in which nothing does, fails: this check never passes what it could not read. Same rules as the Python twin.
Private Function NativeUnit(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Long
    ' The character at a byte offset (wide 1: a byte, wide 2: a UTF-16LE unit), ASCII letters lower-cased; -1 past the end.
    Dim code As Long
4688     code = -1
4689     If at >= 0 And at + wide <= length Then
4690         code = data(at)
4691         If wide = 2 Then code = code + 256& * data(at + 1)
4692         If code >= 65 And code <= 90 Then code = code + 32
    End If
4694     NativeUnit = code
End Function

Private Function NativeWord(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal word As String) As Boolean
    Dim k As Long
4699     For k = 1 To Len(word)
4700         If NativeUnit(data, length, at + (k - 1) * wide, wide) <> AscW(Mid$(word, k, 1)) Then Exit Function
    Next k
4702     NativeWord = True
End Function

Private Function NativeSlash(ByVal code As Long) As Boolean
4706     NativeSlash = (code = 47 Or code = 92)
End Function

Private Function NativePersonalName(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Boolean
    ' at: just past "Users". True when a separator and then a folder name that is nobody's shared folder follow.
    Dim code As Long, folderName As String, ended As Boolean
4712     If Not NativeSlash(NativeUnit(data, length, at, wide)) Then Exit Function
4713     Do While NativeSlash(NativeUnit(data, length, at, wide))
4714         at = at + wide
    Loop
4716     Do While Len(folderName) < 64 And Not ended
4717         code = NativeUnit(data, length, at, wide)
4718         Select Case code
            Case -1, 0, 9, 10, 13, 34, 42, 47, 58, 60, 62, 63, 92, 124
4720                 ended = True
            Case Else
4722                 If code > 32767 Then code = code - 65536
4723                 folderName = folderName & ChrW$(code)
4724                 at = at + wide
        End Select
    Loop
4727     Do While Len(folderName) > 0
4728         If Right$(folderName, 1) <> " " And Right$(folderName, 1) <> "." Then Exit Do
4729         folderName = Left$(folderName, Len(folderName) - 1)
    Loop
4731     If Len(folderName) > 0 Then NativePersonalName = (folderName <> "public" And folderName <> "default" And folderName <> "all users" And folderName <> "shared")
End Function

Private Sub NativeFound(ByRef keys As String, ByVal key As String)
4735     If InStr(keys, "|" & key & "|") = 0 Then keys = keys & "|" & key & "|"
End Sub

Private Sub NativeRules(ByRef data() As Byte, ByVal length As Long, ByRef keys As String)
    Dim i As Long, wide As Long
4740     For i = 0 To length - 1
4741         Select Case data(i)
            Case 111, 79
4743                 For wide = 1 To 2
4744                     If NativeWord(data, length, i, wide, "onedrive") Then NativeFound keys, "onedrive"
                Next wide
            Case 47, 92
4747                 For wide = 1 To 2
4748                     If NativeSlash(NativeUnit(data, length, i, wide)) Then
4749                         If NativeWord(data, length, i + wide, wide, "users") Then
4750                             If NativePersonalName(data, length, i + 6 * wide, wide) Then NativeFound keys, "users"
                        End If
                    End If
                Next wide
        End Select
    Next i
End Sub

Private Function NativeU32(ByRef data() As Byte, ByVal at As Long) As Double
4759     NativeU32 = data(at) + 256# * data(at + 1) + 65536# * data(at + 2) + 16777216# * data(at + 3)
End Function

Private Function NativeInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long, ByVal wrapped As Boolean) As Boolean
    ' A complete raw deflate (or, wrapped, zlib with its checksum) stream at zlibIn(first .. last): True leaves it in zlibOut.
4764     On Error GoTo Failed
4765     If wrapped Then
4766         If last - first < 6 Then Exit Function
4767         If (zlibIn(first) And 15) <> 8 Or (zlibIn(first) \ 16) > 7 Or ((zlibIn(first) * 256& + zlibIn(first + 1)) Mod 31) <> 0 Or (zlibIn(first + 1) And 32) <> 0 Then Exit Function
4768         ZlibInflate first + 2, last, limit
4769         If zlibPos + 3 > last Then Exit Function
4770         NativeInflate = ZlibAdlerMatches(zlibPos)
    Else
4772         ZlibInflate first, last, limit
4773         NativeInflate = True
    End If
4775     Exit Function
Failed:
4777     Err.Clear
4778     NativeInflate = False
End Function

Private Sub NativeKeep(ByVal queue As Collection, ByVal depths As Collection, ByVal depth As Long)
    Dim kept() As Byte
4783     If zlibOutLen = 0 Then
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4786         queue.Add Empty
    Else
4788         ReDim Preserve zlibOut(0 To zlibOutLen - 1)
4789         kept = zlibOut
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4792         queue.Add kept
    End If
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4796     depths.Add depth
End Sub

Private Function NativeFrameName(ByRef data() As Byte, ByVal first As Long, ByVal size As Long) As Boolean
    ' A block's stored name with its nibbles swapped back is printable ASCII: the frame is a real one.
    Dim i As Long, code As Long
4802     If size = 0 Then Exit Function
4803     For i = first To first + size - 1
4804         code = ((data(i) And 15) * 16) Or (data(i) \ 16)
4805         If code < 32 Or code >= 127 Then Exit Function
    Next i
4807     NativeFrameName = True
End Function

Private Sub NativeStreams(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByVal queue As Collection, ByVal depths As Collection, ByVal depth As Long)
    ' Every compressed part of data goes on the queue, one level deeper.
4812     Const CAP As Long = 67108864
    Dim i As Long, skipTo As Long, packed As Double, plain As Double, named As Double, start As Long, good As Boolean, cell As Boolean, entry As Boolean
4814     zlibIn = data
4815     For i = 0 To length - 6
4816         If data(i) = &H14 And i >= skipTo And i + 26 <= length Then
4817             If data(i + 1) = 0 And data(i + 2) = 6 And data(i + 3) = 0 And data(i + 4) = 8 And data(i + 5) = 0 Then
4818                 packed = NativeU32(data, i + 14)
4819                 plain = NativeU32(data, i + 18)
4820                 named = NativeU32(data, i + 22)
4821                 If packed > 0 And named < 1000 And plain <= CAP And i + 26 + named + packed <= length Then
4822                     start = i + 26 + CLng(named)
4823                     good = NativeInflate(start, start + CLng(packed) - 1, CLng(plain), False)
4824                     If good Then good = (zlibOutLen = plain)
4825                     If good Then
4826                         NativeKeep queue, depths, depth + 1
4827                         skipTo = start + CLng(packed)
                    Else
                        ' A cache cell (+10 is twice +18, +14 half of it) and a directory entry (zeros at +10 and +18) share the marker.
4830                         cell = (plain > 0 And NativeU32(data, i + 10) = 2 * plain And packed = Int(plain / 2))
4831                         entry = (NativeU32(data, i + 10) = 0 And plain = 0)
4832                         If Not cell And Not entry Then
4833                             If NativeFrameName(data, i + 26, CLng(named)) Then NativeFound keys, "unreadable"
                        End If
                    End If
                End If
            End If
        ElseIf data(i) = &H23 And i + 24 <= length Then
4839             If data(i + 1) = &H1D And data(i + 2) = &HD5 And data(i + 3) = &H71 And data(i + 4) = &HDA And data(i + 5) = &H81 Then
4840                 If data(i + 6) = &H48 And data(i + 7) = &HA2 And data(i + 8) = &HA8 And data(i + 9) = &H58 And data(i + 10) = &H98 Then
4841                     If data(i + 11) = &HB2 And data(i + 12) = &H1B And data(i + 13) = &H89 And data(i + 14) = &HEF And data(i + 15) = &H99 Then
4842                         plain = NativeU32(data, i + 16)
4843                         packed = NativeU32(data, i + 20)
4844                         If packed > 0 And packed <= length - i - 24 And plain > 0 And plain <= CAP Then
4845                             If NativeInflate(i + 24, i + 23 + CLng(packed), CLng(plain), True) Then
4846                                 If zlibOutLen = plain Then NativeKeep queue, depths, depth + 1
                            End If
                        End If
                    End If
                End If
            End If
        End If
4853         If data(i) = &H78 And i < length - 6 Then
4854             Select Case data(i + 1)
                Case &H1, &H5E, &H9C, &HDA
4856                     If NativeInflate(i, length - 1, CAP, True) Then
4857                         If zlibOutLen > 0 Then NativeKeep queue, depths, depth + 1
                    End If
            End Select
        End If
    Next i
End Sub

Private Function NativeReasonText(ByVal keys As String) As String
    Dim result As String
4866     If InStr(keys, "|read|") > 0 Then result = result & "; the file could not be read"
4867     If InStr(keys, "|old|") > 0 Then result = result & "; an old file container this check cannot read"
4868     If InStr(keys, "|users|") > 0 Then result = result & "; a personal folder path (a Users\<name> folder)"
4869     If InStr(keys, "|onedrive|") > 0 Then result = result & "; a OneDrive folder path"
4870     If InStr(keys, "|unreadable|") > 0 Then result = result & "; a compressed part this check could not read"
4871     If InStr(keys, "|nostream|") > 0 Then result = result & "; no compressed part this check can read (an unknown file format)"
4872     If Len(result) > 0 Then result = Mid$(result, 3)
4873     NativeReasonText = result
End Function

Private Function NativeFileReason(ByVal path As String) As String
    ' "" for a PASS, else what the saved file holds (never the path or the name it holds).
    Dim data() As Byte, keys As String, size As Long, channel As Integer, queue As Collection, depths As Collection
    Dim at As Long, item As Variant, length As Long, depth As Long, streams As Long
4880     On Error GoTo Unread
4881     channel = FreeFile
4882     Open path For Binary Access Read As #channel
4883     size = LOF(channel)
4884     If size = 0 Then GoTo Unread
4885     ReDim data(0 To size - 1)
4886     Get #channel, 1, data
4887     Close #channel
4888     channel = 0
4889     If size >= 8 Then
4890         If data(0) = &HD0 And data(1) = &HCF And data(2) = &H11 And data(3) = &HE0 And data(4) = &HA1 And data(5) = &HB1 And data(6) = &H1A And data(7) = &HE1 Then NativeFound keys, "old"
    End If
4892     Set queue = New Collection
4893     Set depths = New Collection
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
4896     queue.Add data
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
4899     depths.Add 0
4900     at = 1
    stepLabel = currentIdentity & ": NativeFileReason Count"
    BudgetCheck
4903     Do While at <= queue.Count
4904         item = queue(at)
4905         depth = depths(at)
4906         If Not IsEmpty(item) Then
4907             data = item
4908             length = UBound(data) + 1
4909             NativeRules data, length, keys
4910             If depth < 3 Then NativeStreams data, length, keys, queue, depths, depth
        End If
4912         at = at + 1
    Loop
    stepLabel = currentIdentity & ": NativeFileReason Count"
    BudgetCheck
4916     streams = queue.Count - 1
4917     If streams = 0 And InStr(keys, "|old|") = 0 Then NativeFound keys, "nostream"
4918     NativeFileReason = NativeReasonText(keys)
4919     Exit Function
Unread:
4921     On Error Resume Next
4922     If channel <> 0 Then Close #channel
4923     Err.Clear
4924     NativeFileReason = NativeReasonText("|read|")
End Function

Private Function NativeTempPersonal(ByVal temp As String) As Boolean
    ' TEMP is under a person's folder or OneDrive: every file this SolidWorks saves would fail the scan.
    Dim data() As Byte, keys As String
4930     If Len(temp) = 0 Then Exit Function
4931     data = temp
4932     NativeRules data, UBound(data) + 1, keys
4933     NativeTempPersonal = (Len(keys) > 0)
End Function

' ---------------------------------------------------------------- the builder's use of the scan
Private Function NativeSaved(ByVal path As String) As Boolean
    Dim ext As String
4939     ext = LCase$(Right$(path, 7))
4940     NativeSaved = (ext = ".sldprt" Or ext = ".sldasm" Or ext = ".slddrw")
End Function

Private Function NativeCheckedReason(ByVal path As String) As String
    ' A PASS is remembered per saved state of a file (path, size, time). Anything else is scanned again.
    Dim key As String, reason As String, stamp As Object
4946     If nativeSeen Is Nothing Then Set nativeSeen = CreateObject("Scripting.Dictionary")
4947     On Error Resume Next
    stepLabel = currentIdentity & ": NativeCheckedReason GetFile"
    BudgetCheck
4950     Set stamp = CreateObject("Scripting.FileSystemObject").GetFile(path)
    stepLabel = currentIdentity & ": NativeCheckedReason Size"
    BudgetCheck
4953     key = LCase$(path) & "|" & CStr(stamp.Size) & "|" & CStr(stamp.DateLastModified)
4954     If Err.Number <> 0 Then key = ""
4955     Err.Clear
4956     On Error GoTo 0
4957     If Len(key) > 0 Then
    stepLabel = currentIdentity & ": NativeCheckedReason Exists"
    BudgetCheck
4960         If nativeSeen.Exists(key) Then Exit Function
    End If
4962     reason = NativeFileReason(path)
4963     If Len(key) > 0 And Len(reason) = 0 Then nativeSeen(key) = True
4964     NativeCheckedReason = reason
End Function

Private Sub NativeAfterSave(ByVal path As String)
    Dim reason As String
4969     If Not NativeSaved(path) Then Exit Sub
4970     reason = NativeCheckedReason(path)
4971     If Len(reason) > 0 Then AppendLog currentFolder, currentIdentity, "personal path scan", 0, 0, "FAIL: " & Mid$(path, InStrRev(path, "\") + 1) & " holds " & reason
End Sub

Private Sub NativeFolderScan(ByVal fs As Object, ByVal folder As Object, ByVal root As String)
    Dim file As Object, child As Object, reason As String
    stepLabel = currentIdentity & ": NativeFolderScan Files"
    BudgetCheck
4978     For Each file In folder.Files
    stepLabel = currentIdentity & ": NativeFolderScan Name"
    BudgetCheck
4981         If NativeSaved(file.Name) And Left$(file.Name, 2) <> "~$" Then
    stepLabel = currentIdentity & ": NativeFolderScan Path"
    BudgetCheck
4984             reason = NativeCheckedReason(file.Path)
4985             If Len(reason) > 0 Then
4986                 nativeFailed = nativeFailed + 1
    stepLabel = currentIdentity & ": NativeFolderScan Name"
    BudgetCheck
4989                 AppendLog root, "setup", "personal path scan", 0, 0, "FAIL: " & file.Name & " holds " & reason & ". Private only, not publishable."
            End If
        End If
    Next file
    stepLabel = currentIdentity & ": NativeFolderScan SubFolders"
    BudgetCheck
4995     For Each child In folder.SubFolders
4996         NativeFolderScan fs, child, root
    Next child
End Sub

Private Function NativeGate(ByVal folder As String) As Boolean
    ' A scan failure marks the zip private only. An explicitly public run instead refuses the zip.
    ' The folder is marked so a later run builds its recipes again.
    Dim fs As Object, channel As Integer
5004     On Error GoTo Failed
5005     nativeFailed = 0
5006     If NativeTempPersonal(EnvText("TEMP")) Then nativeFailed = 1
5007     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": NativeGate GetFolder"
    BudgetCheck
5010     NativeFolderScan fs, fs.GetFolder(folder), folder
5011     If nativeFailed = 0 Then
5012         AppendLog folder, "setup", "personal path scan", 0, 0, "PASS: no personal path in the saved SolidWorks files (the Windows user name is not checked, and SolidWorks writes it into them)"
5013         NativeGate = True
5014         Exit Function
    End If
Mark:
5017     On Error Resume Next
5018     channel = FreeFile
5019     Open folder & "\" & NATIVE_FAIL_FILE For Output As #channel
5020     Print #channel, "The saved SolidWorks files hold a personal path: private only, not publishable."
5021     Close #channel
5022     Err.Clear
5023     WriteUtf8 folder & "\manifest.json", "{""private_only"":true}"
5024     If Err.Number = 0 Then NativeGate = (LCase$(EnvText("CADMPEG_PUBLIC_CC0")) <> "1")
5025     Exit Function
Failed:
5027     nativeFailed = nativeFailed + 1
5028     Err.Clear
5029     Resume Mark
End Function

Private Function NativeFailLine() As String
5033     If LCase$(EnvText("CADMPEG_PUBLIC_CC0")) <> "1" Then
5034         NativeFailLine = "WARNING: private only, not publishable."
5035         Exit Function
    End If
5037     NativeFailLine = "DO NOT UPLOAD: " & CStr(nativeFailed) & " saved SolidWorks file(s) failed the personal-path check, so no zip was made. " & _
        "Close SolidWorks, start it with Start-SolidWorks-Clean.cmd and run again. The log names the files."
End Function

Private Function PdfTrimEnd(ByVal text As String) As String
    Dim n As Long, code As Long
5043     n = Len(text)
5044     Do While n > 0
5045         code = AscW(Mid$(text, n, 1))
5046         If code > 32 And code <> 133 And code <> 160 Then Exit Do
5047         n = n - 1
    Loop
5049     PdfTrimEnd = Left$(text, n)
End Function

Private Function PdfNamesDecoded(ByVal dict As String) As String
    ' The dictionary with every #xx escape inside a name replaced by its character (a name may hide a word behind #xx).
    Dim names As Object, hexes As Object, m As Object, h As Object, tokenText As String, result As String, at As Long
5055     Set names = CreateObject("VBScript.RegExp")
5056     names.Global = True
5057     names.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*"
5058     Set hexes = CreateObject("VBScript.RegExp")
5059     hexes.Global = True
5060     hexes.Pattern = "#([0-9A-Fa-f]{2})"
5061     at = 1
5062     For Each m In names.Execute(dict)
5063         result = result & Mid$(dict, at, m.FirstIndex + 1 - at)
5064         tokenText = CStr(m.Value)
5065         For Each h In hexes.Execute(m.Value)
5066             tokenText = Replace(tokenText, CStr(h.Value), ChrW(CLng("&H" & CStr(h.SubMatches(0)))))
        Next h
5068         result = result & tokenText
5069         at = m.FirstIndex + m.Length + 1
    Next m
5071     PdfNamesDecoded = result & Mid$(dict, at)
End Function

Private Function PdfDecode(ByVal path As String, ByVal outputBase As String) As Boolean
    ' The PDF decode step, done in VBA (2026.12.02.1: no PowerShell): every stream's dictionary is read strictly (a name written with #xx, a missing or
    ' wrong /Length, a filter other than a single /FlateDecode, a predictor, a bad zlib header, data that does not inflate to its Adler-32 or is over
    ' 4 MB all fail closed), the FlateDecode streams are inflated and written to outputBase (content) and outputBase.metadata (/Type /Metadata), each
    ' followed by a newline, and outputBase.status says ok or held:unreadable. True only when it said ok.
    Dim text As String, bytes() As Byte, streams As Object, m As Object, prefix As String, dict As String, i As Long, depth As Long, pair As String
    Dim rxLength As Object, rxFilter As Object, rxFlate As Object, rxPredictor As Object, rxMeta As Object, rxName As Object, found As Object
    Dim start As Long, size As Long, endAt As Long, tail As String, cmf As Long, flg As Long, total As Long, started As Double, elapsed As Double
    Dim sink As Object, metaSink As Object, target As Object, newline(0 To 0) As Byte, channel As Integer, source As Long
5083     On Error GoTo Held
5084     started = Timer
5085     source = FreeFile
5086     Open path For Binary Access Read As #source
5087     ReDim bytes(0 To LOF(source) - 1)
5088     Get #source, 1, bytes
5089     Close #source
5090     source = 0
5091     text = ReadLatin1(path, 2147483647)
5092     Set sink = CreateObject("ADODB.Stream")
5093     sink.Type = 1
5094     sink.Open
5095     Set metaSink = CreateObject("ADODB.Stream")
5096     metaSink.Type = 1
5097     metaSink.Open
5098     newline(0) = 10
5099     zlibIn = bytes
5100     Set streams = CreateObject("VBScript.RegExp")
5101     streams.Global = True
5102     streams.Pattern = "\bstream(?:\r\n|\r|\n)"
5103     Set rxLength = CreateObject("VBScript.RegExp")
5104     rxLength.Pattern = "/Length\s+(\d+)\b(?!\s+\d+\s+R)"
5105     Set rxFilter = CreateObject("VBScript.RegExp")
5106     rxFilter.Pattern = "/Filter\b"
5107     Set rxFlate = CreateObject("VBScript.RegExp")
5108     rxFlate.Pattern = "/Filter\s*/FlateDecode\b"
5109     Set rxPredictor = CreateObject("VBScript.RegExp")
5110     rxPredictor.Pattern = "/Predictor\s+(\d+)"
5111     Set rxMeta = CreateObject("VBScript.RegExp")
5112     rxMeta.Pattern = "/Type\s*/Metadata\b"
5113     Set rxName = CreateObject("VBScript.RegExp")
5114     rxName.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*#"
5115     For Each m In streams.Execute(text)
5116         elapsed = Timer - started
5117         If elapsed < 0 Then elapsed = elapsed + 86400#
5118         If elapsed > 60 Then
5119             scanHelperStatus = "timeout"
5120             GoTo Held
        End If
5122         prefix = PdfTrimEnd(Left$(text, m.FirstIndex))
5123         If Right$(prefix, 2) <> ">>" Then GoTo Held
5124         depth = 1
5125         i = Len(prefix) - 2
5126         Do While i > 0 And depth > 0
5127             i = i - 1
5128             pair = Mid$(prefix, IIf(i - 1 > 0, i - 1, 0) + 1, 2)
5129             If pair = ">>" Then
5130                 depth = depth + 1
5131                 i = i - 1
            ElseIf pair = "<<" Then
5133                 depth = depth - 1
5134                 i = i - 1
            End If
        Loop
5137         If depth <> 0 Then GoTo Held
5138         dict = PdfNamesDecoded(Mid$(prefix, i + 1))
5139         If rxName.Test(dict) Then GoTo Held
5140         Set found = rxLength.Execute(dict)
5141         If found.Count = 0 Then GoTo Held
5142         start = m.FirstIndex + m.Length
5143         size = CLng(found(0).SubMatches(0))
5144         endAt = InStr(start + 1, text, "endstream") - 1
5145         If endAt < start + size Then GoTo Held
5146         tail = Mid$(text, start + size + 1, endAt - start - size)
5147         If tail <> "" And tail <> vbCr And tail <> vbLf And tail <> vbCrLf Then GoTo Held
5148         If rxFilter.Test(dict) Then
5149             If Not rxFlate.Test(dict) Then GoTo Held
5150             Set found = rxPredictor.Execute(dict)
5151             If found.Count > 0 Then
5152                 If CLng(found(0).SubMatches(0)) >= 2 Then GoTo Held
            End If
5154             If size < 8 Then GoTo Held
5155             cmf = bytes(start)
5156             flg = bytes(start + 1)
5157             If (cmf And 15) <> 8 Or (cmf \ 16) > 7 Or ((cmf * 256& + flg) Mod 31) <> 0 Or (flg And 32) <> 0 Then GoTo Held
5158             ZlibInflate start + 2, start + size - 5, 4194304
5159             If Not ZlibAdlerMatches(start + size - 4) Then GoTo Held
5160             total = total + zlibOutLen + 1
5161             If total > 4194304 Then GoTo Held
5162             Set target = sink
5163             If rxMeta.Test(dict) Then Set target = metaSink
5164             If zlibOutLen > 0 Then
5165                 ReDim Preserve zlibOut(0 To zlibOutLen - 1)
5166                 target.Write zlibOut
            End If
5168             target.Write newline
        End If
    Next m
5171     sink.SaveToFile outputBase, 2
5172     metaSink.SaveToFile outputBase & ".metadata", 2
5173     sink.Close
5174     metaSink.Close
5175     channel = FreeFile
5176     Open outputBase & ".status" For Output As #channel
5177     Print #channel, "ok"
5178     Close #channel
5179     PdfDecode = True
5180     Exit Function
Held:
5182     On Error Resume Next
5183     If source <> 0 Then Close #source
5184     sink.Close
5185     metaSink.Close
5186     channel = FreeFile
5187     Open outputBase & ".status" For Output As #channel
5188     Print #channel, "held:unreadable"
5189     Close #channel
5190     Err.Clear
5191     PdfDecode = False
End Function

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String
    Dim decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
5198     On Error GoTo Failed
5199     scanTried = True
5200     pdfPhase = "decode helper"
5201     Set fs = CreateObject("Scripting.FileSystemObject")
5202     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
5203     If Len(currentFolder) > 0 Then
5204         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
5206     fs.CreateFolder tempDir
5207     scanTempDir = tempDir
5208     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
    ' The decode is done by PdfDecode, in this macro (no helper program is started). A timeout (60 s) or any stream it cannot read holds the file.
5210     If Not PdfDecode(path, scanFile) Then
5211         If scanHelperStatus = "timeout" Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
5212         GoTo Held
    End If
5214     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
5215     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
5216     scanHelperStatus = "ok"
5217     For scanPass = 0 To 1
5218         scanPath = scanFile
5219         where = "inside a content stream"
5220         If scanPass = 1 Then
5221             scanPath = scanFile & ".metadata"
5222             where = "in compressed metadata"
        End If
5224         decoded = ReadLatin1(scanPath, 4194304)
5225         pdfSpotScope = "in the decoded " & IIf(scanPass = 1, "metadata", "content streams")
5226         notes = PdfPlan(decoded, cleaned, unsafe)
5227         pdfSpotScope = ""
5228         pdfPhase = "decode helper"
5229         kind = PdfKind(decoded)
5230         If Len(notes) > 0 Or Len(kind) > 0 Then
5231             If Len(kind) = 0 Then
5232                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
5233                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
5235                 If Len(kind) = 0 Then kind = PdfKind(data)
5236                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
5238             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
5239             If Len(notes) > 0 Then
5240                 For Each label In Split(notes, "; ")
5241                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
5243                 PdfStreams = PdfStreams & notes
            Else
5245                 PdfStreams = PdfStreams & where & " held " & kind
5246                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
5251     On Error Resume Next
5252     Set fs = CreateObject("Scripting.FileSystemObject")
5253     If Len(tempDir) > 0 Then
5254         ScanTempRemove tempDir
    End If
5256     If Err.Number <> 0 Then
5257         PdfStreams = "a compressed part it could not read held an unknown name kind"
5258         Err.Clear
    Else
5260         scanTempDir = ""
    End If
5262     On Error GoTo 0
5263     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
5264     Exit Function
Held:
5266     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
5267     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
5268     PdfStreams = "a compressed part it could not read held an unknown name kind"
5269     GoTo ScanCleanup
Failed:
5271     failureNumber = Err.Number: failureText = Err.Description
5272     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
    Dim failureNumber As Long, failureLine As Long, failureText As String
5278     stepLabel = currentIdentity & ": pdf privacy check"
5279     scanHelperStatus = "not run"
5280     scanTried = False
5281     pdfPhase = "read"
5282     pdfSpots = ""
5283     pdfSpotScope = ""
5284     pdfFailure = ""
5285     On Error GoTo Failed
5286     data = ReadLatin1(path, 4194304)
5287     pdfPhase = "check"
5288     notes = PdfPlan(data, cleaned, unsafe)
5289     remaining = PdfStreams(path, data)
5290     PdfLogSpots
5291     If Len(pdfFailure) > 0 Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf check stopped: " & pdfFailure & "; decode helper " & scanHelperStatus
5292     If Len(remaining) > 0 Then
5293         If Len(notes) > 0 Then
5294             For Each hit In Split(notes, "; ")
5295                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
5297             remaining = notes & "; " & remaining
        End If
5299         PdfGuard = remaining
5300         Exit Function
    End If
5302     If Len(notes) = 0 Then Exit Function
5303     For Each hit In Split(notes, "; ")
5304         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
5306     If unsafe Then
5307         PdfGuard = notes
5308         Exit Function
    End If
5310     pdfPhase = "write"
5311     PdfWrite path, cleaned
5312     data = ReadLatin1(path, 4194304)
5313     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
5314     remaining = PdfStreams(path, data)
5315     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = remaining: Exit Function
5316     pdfPhase = "re-check"
5317     remaining = PdfPlan(data, again, unsafe)
5318     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = notes & "; re-check found a hit": Exit Function
5319     For Each hit In Split(notes, "; ")
5320         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
5322     RecordMitigation "pdf-metadata-scrubbed", False, True
5323     Exit Function
Failed:
    ' The check stopped on an error. It says where (the step, the error number and the line), never a name; an unexplained hit stays held, and the decode helper
    ' still runs if it has not (an error before it must not leave a compressed part unread).
5327     failureLine = Erl
5328     failureNumber = Err.Number
5329     failureText = CleanError(Err.Description)
5330     Err.Clear
5331     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
5332     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error " & CStr(failureNumber) & " at line " & CStr(failureLine) & " (" & failureText & "); decode helper " & scanHelperStatus
5333     If Not scanTried And Len(data) > 0 Then
5334         On Error Resume Next
5335         remaining = PdfStreams(path, data)
5336         Err.Clear
5337         On Error GoTo 0
5338         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf decode helper run after the stop: " & scanHelperStatus
5339         If Len(remaining) > 0 Then notes = notes & "; " & remaining
    End If
5341     PdfLogSpots
5342     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
5343     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
5349     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
    BudgetCheck
5352     value = CStr(doc.SummaryInfo(field))
5353     If Err.Number <> 0 Then
5354         Err.Clear
5355         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
5357         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
5359         result = NEUTRAL_VALUE
    Else
5361         result = "set by SolidWorks (redacted)"
    End If
5363     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
5368     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
5374     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
5379     For field = 2 To 5
5380         status = SummaryStatus(field)
5381         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
5387     labels = Array("author", "keywords", "comment", "savedby")
5388     For field = 2 To 5
5389         status = rbStatus(field)
5390         If Len(status) = 0 Then status = "not read"
5391         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
5393     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
5399     If launched Then
5400         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
5402         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
5404         note = "user name notice: shown, answer OK"
    End If
5406     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
5411     Set stream = CreateObject("ADODB.Stream")
5412     stream.Type = 2
5413     stream.Charset = charset
5414     stream.Open
5415     stream.LoadFromFile path
5416     text = stream.ReadText
5417     stream.Close
5418     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
5424     Set stream = CreateObject("ADODB.Stream")
5425     stream.Type = 2
5426     stream.Charset = "utf-8"
5427     stream.Open
5428     stream.WriteText text
5429     stream.Position = 0
5430     stream.Type = 1
5431     stream.Position = 3
5432     again = stream.Read
5433     stream.Close
5434     same = (UBound(again) = UBound(bytes))
5435     If same Then
5436         For i = 0 To UBound(bytes)
5437             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
5440     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
5448     Set stream = CreateObject("ADODB.Stream")
5449     stream.Type = 1
5450     stream.Open
5451     stream.LoadFromFile path
5452     size = stream.Size
5453     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
5454     If size = 0 Then
5455         stream.Close
5456         sweepEncoding = "utf-8"
5457         SweepRead = ""
5458         Exit Function
    End If
5460     bytes = stream.Read
5461     stream.Close
5462     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
5463         sweepEncoding = "utf-16-le-bom"
5464         SweepRead = SweepText(path, "unicode")
5465         Exit Function
    End If
5467     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
5468         sweepEncoding = "utf-16-be-bom"
5469         SweepRead = SweepText(path, "unicodeFFFE")
5470         Exit Function
    End If
5472     If size >= 3 Then
5473         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
5474             sweepEncoding = "utf-8-bom"
5475             SweepRead = SweepText(path, "utf-8")
5476             Exit Function
        End If
    End If
5479     For i = 0 To UBound(bytes)
5480         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
5482     text = SweepText(path, "utf-8")
5483     If SweepReencodes(text, bytes) Then
5484         sweepEncoding = "utf-8"
5485         SweepRead = text
5486         Exit Function
    End If
5488     sweepEncoding = "ansi"
5489     channel = FreeFile
5490     Open path For Binary Access Read As #channel
5491     text = Space$(LOF(channel))
5492     Get #channel, , text
5493     Close #channel
5494     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
5500     Select Case sweepEncoding
        Case "utf-8"
5502             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
5504             Set stream = CreateObject("ADODB.Stream")
5505             stream.Type = 2
5506             If sweepEncoding = "utf-16-le-bom" Then
5507                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
5509                 stream.Charset = "unicodeFFFE"
            Else
5511                 stream.Charset = "utf-8"
            End If
5513             stream.Open
5514             stream.WriteText text
5515             stream.SaveToFile path, 2
5516             stream.Close
        Case Else
5518             Set fs = CreateObject("Scripting.FileSystemObject")
5519             If fs.FileExists(path) Then fs.DeleteFile path, True
5520             channel = FreeFile
5521             Open path For Binary Access Write As #channel
5522             Put #channel, , text
5523             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
5530     Set stream = CreateObject("ADODB.Stream")
5531     stream.Type = 2
5532     stream.Charset = "iso-8859-1"
5533     stream.Open
5534     stream.LoadFromFile path
5535     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
5536     text = stream.ReadText
5537     stream.Close
5538     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
5544     Set stream = CreateObject("ADODB.Stream")
5545     stream.Type = 2
5546     stream.Charset = charset
5547     stream.Open
5548     stream.WriteText text
5549     stream.Position = 0
5550     stream.Type = 1
5551     If charset = "utf-8" Then skip = 3
5552     If charset = "unicode" Then skip = 2
5553     stream.Position = skip
5554     If stream.Size > skip Then
5555         bytes = stream.Read
5556         For i = 0 To UBound(bytes)
5557             result = result & ChrW(bytes(i))
        Next i
    End If
5560     stream.Close
5561     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
5567     ok = True
5568     For i = 1 To Len(text)
5569         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
5571     If ok Then
5572         For i = 1 To Len(text)
5573             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
5576     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
5582     For code = 65 To 90
5583         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
5585     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
5593     unit = 1
5594     If wide Then unit = 2
5595     If Len(needle) > 0 Then
5596         pos = InStr(1, data, needle, vbBinaryCompare)
5597         Do While pos > 0 And Not found
5598             before = ""
5599             after = ""
5600             If pos > unit Then before = Mid$(data, pos - unit, 1)
5601             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
5602             If word Then
5603                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
5605                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
5607             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
5610     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
5618     data = AsciiLower(ReadLatin1(path, 4194304))
5619     words(0) = EnvText("USERNAME")
5620     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
5621     words(2) = EnvText("COMPUTERNAME")
5622     words(3) = EnvText("USERDOMAIN")
5623     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
5624     For k = 0 To 4
5625         word = words(k)
5626         If Len(word) > 0 Then
5627             isWord = NameInsideComponents(LCase$(word))
5628             forms(0) = word
5629             forms(1) = LCase$(word)
5630             forms(2) = UCase$(word)
5631             For f = 0 To 2
5632                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
5633                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
5634                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
5635                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
5637                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
5642     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5647     For attempt = 1 To 3
5648         If Not done Then
5649             On Error Resume Next
5650             Err.Clear
5651             If fs.FileExists(path) Then fs.DeleteFile path, True
5652             done = (Err.Number = 0 And Not fs.FileExists(path))
5653             Err.Clear
5654             On Error GoTo 0
        End If
    Next attempt
5657     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5662     For attempt = 1 To 3
5663         If Not done Then
5664             On Error Resume Next
5665             Err.Clear
5666             fs.CreateTextFile(path, True).Close
5667             done = (Err.Number = 0)
5668             Err.Clear
5669             On Error GoTo 0
        End If
    Next attempt
5672     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
5676     If Len(notes) > 0 Then notes = notes & " | "
5677     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
5686     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
5687     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
5688     why = "stray file, name found"
5689     On Error Resume Next
5690     hit = StrayHasNeedle(path)
5691     If Err.Number <> 0 Then
5692         hit = True
5693         why = "stray file, unreadable"
5694         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
5696     Err.Clear
5697     On Error GoTo 0
5698     If Not hit Then Exit Sub
5699     If SweepDelete(fs, path) Then
5700         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
5702         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
5704         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5705         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
5713     fileName = fs.GetFileName(path)
5714     ext = LCase$(fs.GetExtensionName(path))
5715     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
5716         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5717         SweepNote notes, "zip refused: scan temp in output folder"
5718         Exit Sub
    End If
5720     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
5721     If ext = "pdf" Then
5722         If Not nameHolds Is Nothing Then
5723             If nameHolds.Exists(fileName) Then
5724                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5725                 Exit Sub
            End If
        End If
    End If
5729     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
5730         If Not SweepDelete(fs, path) Then
5731             If SweepTruncate(fs, path) Then
5732                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
5734                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
5737         Exit Sub
    End If
5739     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
5740         SweepStray fs, path, fileName, ext, notes
5741         Exit Sub
    End If
5743     For attempt = 1 To 3
5744         If Not done Then
5745             On Error Resume Next
5746             Err.Clear
5747             text = SweepRead(path)
5748             If Err.Number = 0 Then
5749                 cleaned = PrivacyScrub(text)
5750                 If cleaned <> text Then SweepWrite path, cleaned
            End If
5752             done = (Err.Number = 0)
5753             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
5754             Err.Clear
5755             On Error GoTo 0
        End If
    Next attempt
5758     If done Then Exit Sub
5759     reason = "unreadable"
5760     If capped Then reason = "too large to check (over 4 MB)"
5761     sweepEmptiedCount = sweepEmptiedCount + 1
5762     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
5763     sweepEmptied = sweepEmptied & fileName
5764     If SweepTruncate(fs, path) Then
5765         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
5767         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
5769         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5770         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
5776     sweepListFailed = True
5777     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
5778     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
5783     On Error Resume Next
5784     Err.Clear
5785     Set here = fs.GetFolder(dirPath)
5786     If Err.Number = 0 Then Set children = here.Files
5787     If Err.Number = 0 Then
5788         For Each item In children
5789             list = list & item.Path & vbLf
        Next item
    End If
5792     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5793     entries = Split(list, vbLf)
5794     For i = 0 To UBound(entries)
5795         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
5797     list = ""
5798     If Not here Is Nothing Then Set children = here.SubFolders
5799     If Err.Number = 0 And Not here Is Nothing Then
5800         For Each item In children
5801             list = list & item.Path & vbLf
        Next item
    End If
5804     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5805     entries = Split(list, vbLf)
5806     For i = 0 To UBound(entries)
5807         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
5814     Set fs = CreateObject("Scripting.FileSystemObject")
5815     SweepFolder fs, folder, notes
5816     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
5817     If sweepAnsiSkipped Then
5818         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
5819         sweepAnsiSkipped = False
    End If
5821     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5830     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5833     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5836     doc.SummaryInfo(4) = ""
5837     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5840     doc.SummaryInfo(5) = NEUTRAL_VALUE
5841     Err.Clear
5842     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5845     Set manager = doc.Extension.CustomPropertyManager("")
5846     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5849         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5852         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
    BudgetCheck
5856     configs = doc.GetConfigurationNames()
5857     If Not IsEmpty(configs) Then
5858         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5861             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
5862             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5865                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5868                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
5876     text = Replace(text, "\", "\\")
5877     text = Replace(text, Chr$(34), "\" & Chr$(34))
5878     text = Replace(text, vbCr, "\r")
5879     text = Replace(text, vbLf, "\n")
5880     text = Replace(text, vbTab, "\t")
5881     For code = 0 To 31
5882         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
5884     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
5889     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
5890     Set regex = CreateObject("VBScript.RegExp")
5891     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
5895     text = PrivacyScrub(text)
5896     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
5897     text = regex.Replace(text, "<path>")
5898     regex.Pattern = "\\\\[^\s""']+"
5899     text = regex.Replace(text, "<path>")
5900     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
5901     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
5906     Set stream = CreateObject("ADODB.Stream")
5907     stream.Type = 2
5908     stream.Charset = "utf-8"
5909     stream.Open
5910     stream.WriteText text
5911     stream.Position = 0
5912     stream.Type = 1
5913     stream.Position = 3
5914     Set binaryStream = CreateObject("ADODB.Stream")
5915     binaryStream.Type = 1
5916     binaryStream.Open
5917     stream.CopyTo binaryStream
5918     binaryStream.SaveToFile path, 2
5919     binaryStream.Close
5920     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
5926     If Not replayingPicks Then RememberPick entity, appendSelection, mark
5927     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
    BudgetCheck
5930     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
    BudgetCheck
5933     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
    BudgetCheck
5937     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
    BudgetCheck
5940     If TypeOf entity Is SldWorks.SketchSegment Then
5941         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
5944         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
5946         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5951         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
5952         selected = TryTopologySelect(topology, appendSelection, data)
5953         afterSelect = before
5954         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5957             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
5958             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
5959             If Select4Grew(appendSelection, before, afterSelect) Then
5960                 RecordMitigation "select4-false-but-selected", True
5961                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
5962                 selected = True
            End If
        End If
5965         If Not selected Then
5966             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
    BudgetCheck
5969             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
5970                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
5972             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
5979     If Not appendSelection Then pickCount = 0
5980     If pickCount < 0 Then Exit Sub
5981     If pickCount > 3 Then
5982         pickCount = -1
5983         Exit Sub
    End If
5985     Set pickEntities(pickCount) = entity
5986     pickAppends(pickCount) = appendSelection
5987     pickMarks(pickCount) = mark
5988     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
5994     If appendSelection Then
5995         Select4Grew = (after = before + 1)
    Else
5997         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
6006     If Not appendSelection Then Exit Function
6007     RecordMitigation "multiselect2-append-count", True
6008     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
6009     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
6010     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
6011     If after <> before + 1 Then Exit Function
6012     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
6013     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
6019     If Not IsArray(matrix) Then Exit Function
6020     first = LBound(matrix)
6021     If UBound(matrix) - first < 12 Then Exit Function
6022     For i = 0 To 12
6023         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
6025     For i = 0 To 2
6026         For j = 0 To 2
6027             dot = 0#
6028             For k = 0 To 2
6029                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
6031             expected = 0#
6032             If i = j Then expected = 1#
6033             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
6036     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
6042     first = LBound(matrix)
6043     scaleFactor = CDbl(matrix(first + 12))
6044     For j = 0 To 2
6045         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
6047     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
6052     For i = LBound(values) To UBound(values)
6053         If i > LBound(values) Then text = text & ","
6054         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
6056     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
6060     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
    BudgetCheck
6071     matrix = view.ModelToViewTransform.ArrayData
6072     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
6073     first = LBound(matrix)
6074     For i = 0 To 5
6075         ones = 0
6076         zeros = 0
6077         For j = 0 To 2
6078             If i < 3 Then
6079                 value = CDbl(matrix(first + 3 * i + j))
            Else
6081                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
6083             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
6084             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
6086         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
6088     For i = 0 To 2
6089         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
6096     first = LBound(matrix)
6097     For j = 0 To 2
6098         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
6100     For i = 0 To 2
6101         For j = 0 To 2
6102             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
6105     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
6111     first = LBound(matrix)
6112     For i = 0 To 2
6113         For j = 0 To 2
6114             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
6117     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
6121     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
6129     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
6134     For i = 0 To 2
6135         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
6137     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
6143     stored = record(key)
6144     If convert = 0 Then
6145         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
6147         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
6154     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
    BudgetCheck
6157         Set curve = entity.GetCurve()
6158         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
    BudgetCheck
6161             If curve.IsLine() Then
6162                 Set record = CreateObject("Scripting.Dictionary")
6163                 record("kind") = "line"
6164                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
6167                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
6170                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
6173                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
    BudgetCheck
6177                 parameters = curve.CircleParams
6178                 Set record = CreateObject("Scripting.Dictionary")
6179                 record("kind") = "circle"
6180                 Set record("entity") = entity
6181                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
6183                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
6184                 record("radius") = CDbl(parameters(6))
6185                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
6188                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function TransformPoint(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' A point through IMathTransform.ArrayData (row-vector convention): (p x R) * scale + translation.
6196     TransformPoint = MatrixPoint(matrix, CDbl(point(0)), CDbl(point(1)), CDbl(point(2)))
End Function

Private Function TransformDirection(ByVal matrix As Variant, ByVal v As Variant) As Variant
    ' A direction (a circle's axis) through the rotation only.
    Dim first As Long, j As Long, result(2) As Double
6202     first = LBound(matrix)
6203     For j = 0 To 2
6204         result(j) = CDbl(v(0)) * CDbl(matrix(first + j)) + CDbl(v(1)) * CDbl(matrix(first + 3 + j)) + CDbl(v(2)) * CDbl(matrix(first + 6 + j))
    Next j
6206     TransformDirection = Array(result(0), result(1), result(2))
End Function

Private Function TransformIsIdentity(ByVal matrix As Variant) As Boolean
    Dim first As Long, i As Long, expected As Double
6211     first = LBound(matrix)
6212     For i = 0 To 12
6213         expected = 0#
6214         If i = 0 Or i = 4 Or i = 8 Or i = 12 Then expected = 1#
6215         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then Exit Function
    Next i
6217     TransformIsIdentity = True
End Function

Private Function TransformText(ByVal matrix As Variant) As String
    ' The translation in mm (and a note when the transform also turns or scales): the frame an edge list was read in, as logged.
    Dim first As Long, i As Long, expected As Double, turned As Boolean
6223     first = LBound(matrix)
6224     For i = 0 To 8
6225         expected = 0#
6226         If i = 0 Or i = 4 Or i = 8 Then expected = 1#
6227         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then turned = True
    Next i
6229     If Abs(CDbl(matrix(first + 12)) - 1#) > 0.000000001 Then turned = True
6230     TransformText = "(" & NumberList(Array(Round(CDbl(matrix(first + 9)) * 1000#, 6), Round(CDbl(matrix(first + 10)) * 1000#, 6), Round(CDbl(matrix(first + 11)) * 1000#, 6))) & ") mm" & IIf(turned, ", rotated or scaled", "")
End Function

Private Function ComponentTransform(ByVal component As Object) As Variant
    ' The component's real transform (IComponent2.Transform2, else GetTotalTransform(True)) as ArrayData, or Empty when neither reads or it is not a rotation.
    Dim data As Variant
6236     On Error Resume Next
    stepLabel = currentIdentity & ": ComponentTransform ArrayData"
    BudgetCheck
6239     data = component.Transform2.ArrayData
6240     If Err.Number <> 0 Or Not IsArray(data) Then
6241         Err.Clear
6242         data = Empty
    stepLabel = currentIdentity & ": ComponentTransform GetTotalTransform"
    BudgetCheck
6245         data = component.GetTotalTransform(True).ArrayData
    End If
6247     If Err.Number <> 0 Then
6248         Err.Clear
6249         data = Empty
    End If
6251     On Error GoTo 0
6252     If Not IsArray(data) Then Exit Function
6253     If Not MatrixUsable(data) Then Exit Function
6254     ComponentTransform = data
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal matrix As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once taken through `matrix`?
    Dim record As Object
6260     For Each record In mine
6261         If Not InsideBox(TransformPoint(matrix, record("p0")), box(1), box(2)) Then Exit Function
6262         If record("kind") = "line" Then
6263             If Not InsideBox(TransformPoint(matrix, record("p1")), box(1), box(2)) Then Exit Function
        End If
    Next record
6266     ComponentFits = True
End Function

Private Sub AddSilhouetteRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    ' IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not IEdge:
    ' GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and logged once.
    Dim entity As Variant, curve As Object, record As Object, isLine As Boolean, p0 As Variant, p1 As Variant, unreadable As Long, lastError As Long
6274     For Each entity In raw
6275         isLine = False
6276         On Error Resume Next
    stepLabel = currentIdentity & ": AddSilhouetteRecords GetCurve"
    BudgetCheck
6279         Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": AddSilhouetteRecords IsLine"
    BudgetCheck
6282         If Not curve Is Nothing Then isLine = curve.IsLine()
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
6285         p0 = entity.GetStartPoint().ArrayData
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
6288         p1 = entity.GetEndPoint().ArrayData
6289         If Err.Number <> 0 Then
6290             unreadable = unreadable + 1
6291             lastError = Err.Number
6292             isLine = False
        End If
6294         Err.Clear
6295         On Error GoTo 0
6296         If isLine Then
6297             Set record = CreateObject("Scripting.Dictionary")
6298             record("kind") = "line"
6299             Set record("entity") = entity
6300             record("p0") = Array(CDbl(p0(LBound(p0))), CDbl(p0(LBound(p0) + 1)), CDbl(p0(LBound(p0) + 2)))
6301             record("p1") = Array(CDbl(p1(LBound(p1))), CDbl(p1(LBound(p1) + 1)), CDbl(p1(LBound(p1) + 2)))
6302             record("silhouette") = True
    stepLabel = currentIdentity & ": AddSilhouetteRecords Add"
    BudgetCheck
6305             found.Add record
        End If
    Next entity
6308     If unreadable > 0 Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & CStr(unreadable) & " silhouette edge" & IIf(unreadable = 1, "", "s") & " could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error " & CStr(lastError) & ")"
End Sub

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
6313     If Len(own) = 0 Then Exit Function
6314     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
6315     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
6316     tail = Mid$(prefix, Len(own) + 2)
6317     If Len(tail) = 0 Then Exit Function
6318     For i = 1 To Len(tail)
6319         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
6321     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String, Optional ByVal silhouettes As Boolean = False)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. SolidWorks reports a component's edge points in the component's own (part) frame, so the component's real
    ' transform (Transform2, else GetTotalTransform; the plan's shift when neither reads) is tried first and the points taken as assembly coordinates only
    ' when it does not bring them into the box (mitigation drawing-assembly-edges-part-space when the transform was used); the frame used is logged with its
    ' translation in mm. When neither fits, the recipe fails naming the component. silhouettes: the straight silhouette edges are read too (records marked silhouette).
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object, outlines As Collection, outline As Collection
    Dim one As Collection, real As Variant, planned As Variant, matrix As Variant, frameText As String, planSource As String, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long, rawOutlines As Variant, axis As Variant
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
    BudgetCheck
6335     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
    BudgetCheck
6338     shown = view.GetVisibleComponents()
6339     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
6341     For Each component In shown
6342         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
6345         shownNames = shownNames & CStr(component.Name2)
6346         shownCount = shownCount + 1
    Next component
6348     If Not silhouettes Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
6349     seen = ","
6350     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
6353         label = CStr(component.Name2)
6354         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
6356         If InStr(label, "/") > 0 Then
6357             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
6359         size = Len(label)
6360         Do While size > 0
6361             If Mid$(label, size, 1) Like "#" Then
6362                 size = size - 1
            Else
6364                 Exit Do
            End If
        Loop
6367         If size > 0 And size < Len(label) Then
6368             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
6370         which = -1
6371         For k = 0 To UBound(components)
6372             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
6374         If which >= 0 Then
6375             box = components(which)
6376             label = CStr(components(which)(0))
6377             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
6380             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
6381             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
6382             Set mine = New Collection
6383             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
    BudgetCheck
6386             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
6387             real = ComponentTransform(component)
6388             planSource = "component transform "
6389             If IsArray(real) Then
6390                 planned = real
            Else
6392                 planSource = "planned placement "
6393                 planned = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, CDbl(box(3)(0)), CDbl(box(3)(1)), CDbl(box(3)(2)), 1#)
            End If
6395             moved = False
6396             matrix = Empty
6397             If Not TransformIsIdentity(planned) Then
6398                 If ComponentFits(mine, box, planned) Then
6399                     matrix = planned
6400                     moved = True
6401                     frameText = planSource & TransformText(planned)
                End If
            End If
6404             If Not IsArray(matrix) Then
6405                 matrix = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#)
6406                 frameText = "identity"
6407                 If Not TransformIsIdentity(planned) Then frameText = "identity (the " & planSource & TransformText(planned) & " did not bring the points into the box)"
6408                 If Not ComponentFits(mine, box, matrix) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
6410             If moved Then
6411                 RecordMitigation "drawing-assembly-edges-part-space", True, True
6412                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
6414             Set outlines = New Collection
6415             If silhouettes Then
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
6418                 rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)
6419                 If IsArray(rawOutlines) Then
6420                     Set outline = New Collection
6421                     AddSilhouetteRecords outline, rawOutlines
6422                     For Each record In outline
6423                         Set one = New Collection
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6426                         one.Add record
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6429                         If ComponentFits(one, box, matrix) Then outlines.Add record
                    Next record
                End If
            End If
6433             For Each record In outlines
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6436                 mine.Add record
            Next record
6438             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
6441                 record("askedComponent") = CStr(component.Name2)
6442                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
6443                 record("edgeFrame") = frameText
6444                 record("p0") = TransformPoint(matrix, record("p0"))
6445                 If record("kind") = "line" Then record("p1") = TransformPoint(matrix, record("p1"))
6446                 If record("kind") = "circle" Then
6447                     axis = TransformDirection(matrix, record("axis"))
6448                     record("axis") = axis
6449                     record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(axis(0)), CDbl(axis(1)), CDbl(axis(2)), CDbl(record("raw")(6)))
                End If
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6453                 found.Add record
            Next record
        End If
    Next component
6457     For k = 0 To UBound(components)
6458         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
6463     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, outlineTotal As Object, outlineSeen As Object, text As String, component As String, sampled As Long, isOutline As Boolean
6468     Set counts = CreateObject("Scripting.Dictionary")
6469     Set outlineTotal = CreateObject("Scripting.Dictionary")
6470     Set outlineSeen = CreateObject("Scripting.Dictionary")
6471     For Each record In records
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6474         If record.Exists("silhouette") Then
6475             component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6478             If Not outlineTotal.Exists(component) Then outlineTotal(component) = 0
6479             outlineTotal(component) = outlineTotal(component) + 1
        End If
    Next record
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
    BudgetCheck
6484     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
6485     For Each record In records
6486         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6489         isOutline = record.Exists("silhouette")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6492         If Not counts.Exists(component) Then
6493             counts(component) = 0
6494             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6498         If isOutline And Not outlineSeen.Exists(component) Then
6499             outlineSeen(component) = 0
6500             text = text & "; " & CStr(outlineTotal(component)) & " silhouette edges: "
        End If
6502         If sampled < 8 Then
6503             sampled = sampled + 1
6504             If isOutline Then
6505                 If outlineSeen(component) > 0 Then text = text & "; "
            ElseIf counts(component) > 0 Then
6507                 text = text & "; "
            End If
6509             text = text & DrawingMissPoint(record("model0"))
6510             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
6512         If isOutline Then
6513             outlineSeen(component) = outlineSeen(component) + 1
        Else
6515             counts(component) = counts(component) + 1
        End If
    Next record
6518     DrawingMiss = text
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String, Optional ByVal silhouettes As Boolean = False) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    ' silhouettes: the straight silhouette edges of the view (a cylinder's side outline across its axis) are read too, as line records marked silhouette.
    Dim matrix As Variant, raw As Variant, rawOutlines As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
    BudgetCheck
6530     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
    BudgetCheck
6533     matrix = view.ModelToViewTransform.ArrayData
6534     drop = ViewDrop(view)
6535     Set found = New Collection
6536     If IsArray(components) Then
6537         AddAssemblyEdges view, components, found, assemblyName, silhouettes
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6541         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
6542         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
6543         AddEdgeRecords found, raw
6544         If silhouettes Then
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6547             rawOutlines = view.GetVisibleEntities2(Nothing, swViewEntityType_SilhouetteEdge)
6548             If IsArray(rawOutlines) Then AddSilhouetteRecords found, rawOutlines
        End If
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
    BudgetCheck
6553     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
6554     chosen = -1
6555     For convert = 0 To 1
6556         ok = True
6557         For Each record In found
6558             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
6559             If record("kind") = "line" Then
6560                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
6563         If ok Then
6564             chosen = convert
6565             Exit For
        End If
    Next convert
6568     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
6569     spaceName = IIf(chosen = 0, "model", "view")
6570     For Each record In found
6571         record("model0") = RecordPoint(record, "p0", chosen, matrix)
6572         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
    BudgetCheck
6575         If Not record.Exists("edgeCount") Then
6576             record("edgeCount") = UBound(raw) - LBound(raw) + 1
6577             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
6578             record("askedComponent") = ""
        End If
6580         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
6581         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
6582         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
6585             axis = record("axis")
6586             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
6588             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
6589             If Abs(size - 1#) > 0.000001 Then
6590                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
6592                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
6594                 record("faceOn") = 0
            Else
6596                 record("faceOn") = -1
            End If
6598             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
6601     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
6607     For Each record In records
6608         If record("kind") = "line" Then
6609             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
6610                 Set PlanSingle = record
6611                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
6620     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
    BudgetCheck
6623     For Each key In record.Keys
6624         If IsObject(record(key)) Then
6625             Set copy(key) = record(key)
        Else
6627             copy(key) = record(key)
        End If
    Next key
6630     copy("rung") = rung
6631     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
6637     For Each record In records
6638         If record("kind") = "circle" Then
6639             If record("faceOn") = 1 Then
6640                 centre = record("a")
6641                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
6643                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
6644                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
6654     For Each record In records
6655         If record("kind") = "line" Then
6656             a = record("a")
6657             b = record("b")
6658             runX = b(0) - a(0)
6659             runY = b(1) - a(1)
6660             size = Sqr(runX * runX + runY * runY)
6661             If size > 0.000000001 Then
6662                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
6663                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
6664                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
6665                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
6666                         Set PlanLine = record
6667                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
6678     For Each record In records
6679         If record("kind") = "circle" Then
6680             If NearFlat(record("a"), point) Then
6681                 Set PlanReference = record
6682                 Exit Function
            End If
        End If
    Next record
6686     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
6693     For Each record In records
6694         If record("kind") = "circle" Then
6695             If record("faceOn") = 0 Then
6696                 centre = record("a")
6697                 axisFlat = record("flatAxis")
6698                 runX = point(0) - centre(0)
6699                 runY = point(1) - centre(1)
6700                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
6702                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
6703                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
6714     dx = second(0) - first(0)
6715     dy = second(1) - first(1)
6716     length = Sqr(dx * dx + dy * dy)
6717     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
6718     Set lineRecord = PlanSingle(records, first, second)
6719     If Not lineRecord Is Nothing Then
6720         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6723         DimensionPlan.Add lineRecord
6724         Exit Function
    End If
6726     Set one = PlanReference(records, first, dx / length, dy / length)
6727     Set two = PlanReference(records, second, dx / length, dy / length)
6728     If Not one Is Nothing And Not two Is Nothing Then
6729         If Not one Is two Then
6730             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6733             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6736             DimensionPlan.Add two
6737             Exit Function
        End If
    End If
6740     Set lineRecord = PlanDiameter(records, first, second, length)
6741     If Not lineRecord Is Nothing Then
6742         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6745         DimensionPlan.Add lineRecord
6746         Exit Function
    End If
6748     Set one = PlanRim(records, first, dx / length, dy / length)
6749     Set two = PlanRim(records, second, dx / length, dy / length)
6750     If one Is Nothing And two Is Nothing Then Exit Function
6751     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
6752     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
6753     If one Is Nothing Or two Is Nothing Then Exit Function
6754     If one("entity") Is two("entity") Then Exit Function
6755     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6758     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6761     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
6765     On Error GoTo Failed
6766     Pick entity, appendSelection, 0
6767     TryPick = True
6768     Exit Function
Failed:
6770     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String, picked As Boolean
6776     For Each record In plan
6777         If Len(kinds) > 0 Then kinds = kinds & "+"
6778         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
    BudgetCheck
6782     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
    BudgetCheck
6785     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6788     doc.ClearSelection2 True
6789     Set pickView = view
6790     i = 0
6791     For Each record In plan
6792         picked = False
    stepLabel = currentIdentity & ": AddDrawingDimension Exists"
    BudgetCheck
6795         If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)
6796         If Not picked Then
6797             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
    BudgetCheck
6800             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
6801             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
6803         i = i + 1
    Next record
6805     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
    BudgetCheck
6808     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
    BudgetCheck
6811     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
    BudgetCheck
6814     Set display = doc.AddDimension2(textX, textY, 0#)
6815     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
    BudgetCheck
6818     Set dimensionValue = display.GetDimension2(0)
6819     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
    BudgetCheck
6822     measured = dimensionValue.SystemValue / 0.001
6823     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6826     doc.ClearSelection2 True
6827     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
6833     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
    BudgetCheck
6836     Set view = drawingInterface.GetFirstView()
6837     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
    BudgetCheck
6840         Set display = view.GetFirstDisplayDimension5()
6841         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
    BudgetCheck
6844             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
6845             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
    BudgetCheck
6848             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6851             If seen.Exists(key) Then
6852                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
    BudgetCheck
6856                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
    BudgetCheck
6860             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
    BudgetCheck
6864         Set view = view.GetNextView()
    Loop
6866     For i = LBound(expected) To UBound(expected)
6867         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6870         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
6871         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
    BudgetCheck
6874             seen.Remove key
        Else
6876             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
    BudgetCheck
6881     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
6882     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6890     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6893     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
6894     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6897     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
6898     If Err.Number = 0 Then SaveFile path
6899     failureNumber = Err.Number
6900     failure = Err.Description
6901     failingStep = stepLabel
6902     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6905     app.SetUserPreferenceIntegerValue swDxfVersion, previous
6906     stepLabel = failingStep
6907     On Error GoTo 0
6908     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
6909     stepLabel = currentIdentity & ": DXF file check"
6910     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
    BudgetCheck
6913     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
    BudgetCheck
6916     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
    BudgetCheck
6919     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
