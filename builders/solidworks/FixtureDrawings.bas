Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.12.22.5 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.12.22.5 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.12.22.5"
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
Private Const NATIVE_FAIL_FILE As String = "personal-path-FAIL.txt"
Private nativeSeen As Object
Private nativeFailed As Long
' The user-name check over the saved files of this run.
Private nativeRunFiles As Long
Private nativeRunHeld As Long
Private nativeRunUnread As Long
Private nativeRunOwn As Boolean
Private nativeRunStated As Boolean
Private nativeRunIn As String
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
193     On Error GoTo Fatal
194     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
197     target = PackageOutputRoot()
198     templateRoot = target
199     templateLogFolder = ""
200     templateNotes = ""
201     Set templateCache = CreateObject("Scripting.Dictionary")
202     If LCase$(EnvText("CADMPEG_PUBLIC_CC0")) = "1" And NativeTempPersonal(EnvText("TEMP")) Then
203         finalMessage = "Public run refused: personal TEMP. DO NOT UPLOAD. Start SolidWorks with Start-SolidWorks-Clean.cmd. Nothing was drawn."
204         GoTo Cleanup
    End If
206     finalMessage = PersonalPathReason(target)
207     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
    BudgetCheck
210     Set app = Application.SldWorks
211     Set fs = CreateObject("Scripting.FileSystemObject")
212     runFolder = PackageNewestRun(target)
213     If Not IsUnattended() Then
214         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
216     runFolder = Trim$(runFolder)
217     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
218         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
220     If Len(runFolder) = 0 Then
221         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
222         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
225     finalMessage = PackageRunFolderReason(runFolder)
226     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
229     If Not fs.FolderExists(runFolder) Then
230         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
231         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
234     chosenFolder = runFolder
235     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
236     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
237     If Len(descendNote) > 0 Then
238         finalMessage = PackageRunFolderReason(runFolder)
239         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
241         If Not hideNames Then
242             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
247     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
248     If Len(finalMessage) > 0 Then GoTo Cleanup
249     finalMessage = PackageTemplateRefusal()
250     If Len(finalMessage) > 0 Then GoTo Cleanup
251     finalMessage = PackageTemplateMissing()
252     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
254     noticeNote = NoticeStep(False)
255     If Len(noticeNote) = 0 Then
256         finalMessage = "Canceled at the user name notice. Nothing was drawn."
257         GoTo Cleanup
    End If
259     For i = 2 To 5
260         rbStatus(i) = ""
    Next i
262     sweepEmptied = ""
263     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
264     Set nameHolds = CreateObject("Scripting.Dictionary")
265     Set nameFound = CreateObject("Scripting.Dictionary")
266     namesAllowed = False
267     privateKept = False
268     privateCount = 0
269     privateIds = ""
270     privateStuck = ""
271     sweepEmptiedCount = 0
272     sweepListFailed = False
273     sweepAnsiSkipped = False
274     Set nativeSeen = Nothing
275     nativeFailed = 0
276     NativeNameReset
277     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
280     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
281     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
284     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
287     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
288     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
291     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
294     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
295     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
298     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
    BudgetCheck
301     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
302     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
305     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
    BudgetCheck
308     revision = app.RevisionNumber()
309     pieces = Split(revision, ".")
310     swMajor = CLng(pieces(0))
311     version = CStr(CLng(pieces(0)) + 1992)
312     build = "0"
313     If UBound(pieces) > 0 Then
314         build = pieces(1)
315         For i = 2 To UBound(pieces)
316             build = build & "-" & pieces(i)
        Next i
    End If
    ' The output folder is made when missing and must be writable (one small file made and deleted); if not, the run stops once with the fix.
320     finalMessage = PreflightOutput(fs, target)
321     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
323     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
326     folder = fs.BuildPath(target, outName)
327     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
330     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
331         attempt = attempt + 1
332         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
335         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
339     fs.CreateFolder folder
340     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
343     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
    BudgetCheck
346     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
347     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
348     TemplateFlush folder
349     PreflightRun folder, "drawing"
350     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
351     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
352     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
353     For i = 0 To PackageCount() - 1
354         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
357     NameFinish folder
358     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
359     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
361     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
362     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
363     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
365     swept = True
366     sweepNotes = PrivacySweep(folder)
367     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
368     zipMade = False
369     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
370     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
    BudgetCheck
373     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
374     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    ' Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the -private files,
    ' the drawings and the PDFs are never copied); the file the person must send is that copy, else the zip where it is.
377     sendPath = ""
378     If zipMade Then sendPath = PlaceOnDesktop(folder)
379     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), sendPath, zipMade, folder)
381     AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")
382     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
385     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
386     On Error Resume Next
387     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
388     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
389     Resume Cleanup
Cleanup:
391     On Error Resume Next
392     Err.Clear
393     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
395     If Len(folder) > 0 And Not swept Then
396         swept = True
397         sweepNotes = PrivacySweep(folder)
398         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
400     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
403     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
404     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
405     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
408     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
409     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
410     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
413     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
414     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
415     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
418     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
419     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
420     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
422     If Len(finalMessage) > 0 Then
        ' The run stopped: say so, that nothing is zipped or sent, and where the log is (the folder is in the neutral root, never a personal one).
424         If Len(folder) > 0 Then finalMessage = finalMessage & vbLf & "The run stopped; there is no file to attach. The log is FixtureDrawings.log in " & folder
425         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        ' Select the file to send (the Desktop copy, else the zip; the folder when no zip was made); its path is shown whole, the rest is scrubbed.
428         If Len(sendPath) > 0 Then
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
431             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
435             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
437         Err.Clear
438         MsgBox BoxText(finishText, sendPath), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
446     rootFolder = OUTPUT_FOLDER
447     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
448     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
449     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
455     If Not DriveRooted(runFolder) Then
456         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
464     note = ""
465     why = PersonalWhy(runFolder, True)
466     If Len(why) = 0 Then Exit Function
467     If IsUnattended() Then
468         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
470         note = "run folder: personal (" & why & "); drawing anyway on OK"
471         Exit Function
    Else
473         note = "run folder: personal (" & why & "); cancelled"
    End If
475     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
480     PackageCheckScope = "output folder and run folder"
481     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
487     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
    BudgetCheck
490     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
496     ReDim names(0 To PackageCount() - 1)
497     For i = 0 To PackageCount() - 1
498         fileName = PackageModel(i) & PackageExtension(i)
499         seen = False
500         For k = 0 To total - 1
501             If names(k) = fileName Then seen = True
        Next k
503         If Not seen Then
504             names(total) = fileName
505             total = total + 1
        End If
    Next i
508     ReDim Preserve names(0 To total - 1)
509     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
515     Set fs = CreateObject("Scripting.FileSystemObject")
516     names = PackageModelFiles()
517     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
    BudgetCheck
520         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
529     note = ""
530     PackageDescend = runFolder
531     If PackageHeldCount(runFolder) > 0 Then Exit Function
532     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
    BudgetCheck
535     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
    BudgetCheck
538     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
    BudgetCheck
542         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
543             matches = matches + 1
544             Set found = child
        End If
    Next child
547     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
550     If PackageHeldCount(found.Path) = 0 Then Exit Function
551     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
554     shownInner = found.Name
555     If hide Then
556         shownOwn = "(personal, name not logged)"
557         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
561     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
562         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
564         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
568     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
575     Set fs = CreateObject("Scripting.FileSystemObject")
576     names = PackageModelFiles()
577     For i = 0 To UBound(names)
578         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
    BudgetCheck
581         If fs.FileExists(folderPath & "\" & fileName) Then
582             heldCount = heldCount + 1
583             If Len(held) > 0 Then held = held & ", "
584             held = held & fileName
        End If
586         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
588     shown = held
589     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
592     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
595     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
596     folderNoun = " folders"
597     If folderCount = 1 Then folderNoun = " folder"
598     fileNoun = " other files"
599     If otherCount = 1 Then fileNoun = " other file"
600     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
606     On Error Resume Next
607     path = ResolveTemplate("drawing")
608     Err.Clear
609     On Error GoTo 0
610     If Len(path) > 0 Then
611         If Left$(path, 1) <> "<" Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
    End If
End Function

Private Function PackageTemplateMissing() As String
    ' "" or the message that stops the run at once: the drawing template is missing and SolidWorks' own new document cannot make one either.
    Dim path As String
618     needKinds = "drawing"
619     On Error Resume Next
620     path = ResolveTemplate("drawing")
621     If Err.Number <> 0 Then PackageTemplateMissing = Err.Description
622     Err.Clear
623     On Error GoTo 0
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
629     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
    BudgetCheck
632     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
    BudgetCheck
635     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
    BudgetCheck
638         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
639             If best Is Nothing Then
640                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
642                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
    BudgetCheck
648     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
653     Set fs = CreateObject("Scripting.FileSystemObject")
654     noun = "drawings"
655     If total = 1 Then noun = "drawing"
656     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine() & NativeNameLine()
658     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
    BudgetCheck
661         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
664     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
665     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
666     If Len(privateStuck) > 0 Then
667         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf sweepListFailed Then
669         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf nativeFailed > 0 Then
671         FinishMessage = counts & vbLf & NativeFailLine()
672         If zipMade Then FinishMessage = FinishMessage & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
674         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send." & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade Then
676         FinishMessage = counts & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    Else
678         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
685     channel = FreeFile
686     Open folder & "\FixtureDrawings.log" For Append As #channel
687     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
690     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
699     On Error GoTo Failed
700     Set doc = Nothing
701     Set loadedDocs = Nothing
702     privateKept = False
703     attemptErrorsSaved = False
704     started = Timer
705     identity = PackageId(index)
706     currentIdentity = identity
707     currentFolder = folder
708     Set mitigations = CreateObject("Scripting.Dictionary")
709     Set primaryFailures = CreateObject("Scripting.Dictionary")
710     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
711     apiInputs = "": callInputs = ""
712     stepLabel = identity & ": preflight"
713     status = "failed"
714     files = "[]"
715     Set fs = CreateObject("Scripting.FileSystemObject")
716     Select Case PackageState(index)
        Case 1
718             status = "not_scripted"
719             message = PackageReason(index)
        Case Else
721             If major < 26 Then
722                 status = "not_scripted"
723                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
725                 status = "skipped"
726                 message = "the part file is not in this folder"
            Else
728                 AttemptPackage index, folder
729                 status = "ok"
730                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
731                 If privateRun Then
732                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
733                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
734                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
738     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
741     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
742     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
743     status = "failed"
744     files = "[]"
745     Resume Finished
Finished:
747     On Error GoTo CleanupFailed
748     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
    BudgetCheck
751         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
754         app.CloseDoc doc.GetTitle()
    End If
756     Set doc = Nothing
757     If Not loadedDocs Is Nothing Then
758         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
761             app.CloseDoc CStr(title)
        Next title
    End If
764     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
766     If status <> "ok" Then
767         removeFailed = PackageRemoveFiles(folder, identity)
768         If Len(removeFailed) > 0 Then
769             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
770             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
771             If Len(message) > 0 Then message = message & "; then "
772             message = message & "removing the files failed: " & removeFailed
773             files = "[]"
        End If
    End If
776     On Error GoTo ReportFailed
777     elapsed = Timer - started
778     If elapsed < 0 Then elapsed = elapsed + 86400#
779     PackageRow identity, status, message, files, version, build, elapsed
780     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
781     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
784     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
786     If Len(message) > 0 Then
787         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
789         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
791     status = "failed"
792     files = "[]"
793     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
796     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
800     privateCount = privateCount + 1
801     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
806     priorRows = resultRows
807     If Len(priorRows) > 0 Then priorRows = priorRows & ","
808     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
812     resultRows = priorRows & resultRow
813     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
819     Set fs = CreateObject("Scripting.FileSystemObject")
820     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
    BudgetCheck
823         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
    BudgetCheck
826         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
    BudgetCheck
829             If nameHolds.Exists(identity & CStr(extension)) Then
830                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
831                 GoTo KeepHeldFile
            End If
833             On Error Resume Next
834             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
    BudgetCheck
837             fs.DeleteFile path
838             If Err.Number <> 0 Then
839                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
840                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
841                 Err.Clear
            End If
843             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
854     identity = currentIdentity
855     Set loadedDocs = New Collection
856     Set fs = CreateObject("Scripting.FileSystemObject")
857     template = ResolveTemplate("drawing")
858     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
    BudgetCheck
861     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
862     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
863     Require model, "The drawing model could not be opened"
864     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
    BudgetCheck
867     loadedDocs.Add model.GetTitle()
868     Set doc = NewFromTemplate(template)
869     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
    BudgetCheck
872     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
875     attemptOldErrors = doc.ShowFeatureErrorDialog
876     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
879     doc.ShowFeatureErrorDialog = False
880     BuildPackage index
881     PackageFinish
882     BlankProperties
883     BuildPackageTitle index
884     native = identity & ".slddrw"
885     pdfFile = identity & ".pdf"
886     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
889     SaveFile fs.BuildPath(folder, native)
890     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
893     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
896     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
897     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
900     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
905     stepLabel = currentIdentity & ": " & kind & " file check"
906     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
    BudgetCheck
909     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
    BudgetCheck
912     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
    BudgetCheck
915     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
919     packagePart = packageFolder & "\" & partFile
920     packageComponents = Empty
921     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
922     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
923     Set packageViews = CreateObject("Scripting.Dictionary")
924     Set packageRecords = CreateObject("Scripting.Dictionary")
925     Set packageDrops = CreateObject("Scripting.Dictionary")
926     Set packageSpaces = CreateObject("Scripting.Dictionary")
927     Set packageTitle = CreateObject("Scripting.Dictionary")
928     packageOrder = ""
929     packageDimCount = 0
930     packageRatioN = 1#
931     packageRatioD = 1#
932     packageSheetW = 0.297
933     packageSheetH = 0.21
934     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
939     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
947     Set fs = CreateObject("Scripting.FileSystemObject")
948     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
    BudgetCheck
951     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
    BudgetCheck
954     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
    BudgetCheck
957     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
    BudgetCheck
960     found = fs.FileExists(candidate)
961     If Err.Number <> 0 Then
962         found = False
963         Err.Clear
    End If
965     On Error GoTo 0
966     If found Then
967         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
968             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
969             found = False
        End If
    End If
972     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
973     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
982     Set fs = CreateObject("Scripting.FileSystemObject")
983     Set baseView = packageViews("base")
984     x = fractionX * packageSheetW
985     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
    BudgetCheck
988     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
989     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
    BudgetCheck
995     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
998     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
    BudgetCheck
1001     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
1004     doc.ClearSelection2 True
1005     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
1006     Set tableAnnotation = bomResult
1007     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
1008     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
1014     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
1015     For i = 1 To Len(text)
1016         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
1018     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
1024     text = Trim$(text)
1025     opens = InStr(text, "<")
1026     Do While opens > 0
1027         closes = InStr(opens, text, ">")
1028         If closes = 0 Then Exit Do
1029         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
1030         opens = InStr(text, "<")
    Loop
1032     text = LCase$(Trim$(text))
1033     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
1034     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
    BudgetCheck
1045     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
    BudgetCheck
1048     columnCount = CLng(tableAnnotation.ColumnCount)
1049     header = -1
1050     nameColumn = -1
1051     quantityColumn = -1
1052     For r = 0 To rowCount - 1
1053         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1056             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
1057             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
1058                 header = r
1059                 quantityColumn = c
            End If
        Next c
    Next r
1063     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
1064     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1067         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
1068         If Len(headerText) > 0 Then headerText = headerText & " | "
1069         headerText = headerText & cell
1070         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
1072     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
1073     count = rowCount - 1
1074     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
1075     ReDim names(count - 1)
1076     ReDim quantities(count - 1)
1077     ReDim used(count - 1)
1078     i = 0
1079     For r = 0 To rowCount - 1
1080         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1083             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1086             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
1087             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
1088             quantities(i) = CLng(quantityText)
1089             If Len(got) > 0 Then got = got & ", "
1090             got = got & names(i) & " " & CStr(quantities(i))
1091             i = i + 1
        End If
    Next r
1094     For k = 0 To UBound(rows)
1095         matched = False
1096         For i = 0 To count - 1
1097             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
1098                 used(i) = True
1099                 matched = True
1100                 Exit For
            End If
        Next i
1103         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
1105     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
1112     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
    BudgetCheck
1115     values = sheetObject.GetProperties2()
1116     If Err.Number <> 0 Then
1117         Err.Clear
1118         Exit Function
    End If
1120     On Error GoTo 0
1121     If Not IsArray(values) Then Exit Function
1122     first = LBound(values)
1123     If UBound(values) - first < 6 Then Exit Function
1124     same = False
1125     If UBound(values) - first >= 7 Then same = values(first + 7)
1126     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
1132     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1135     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1136     If found = wanted Then Exit Sub
1137     mitigation = "drawing-" & what & "-set"
1138     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
    BudgetCheck
1141     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1144     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1145     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
1146     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
1147     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
1152     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
    BudgetCheck
1155     Set sheetObject = drawingInterface.GetCurrentSheet()
1156     Require sheetObject, "The new drawing has no current sheet"
1157     Set packageSheetObject = sheetObject
1158     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
1159     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
1160     properties = PackageSheetProperties(sheetObject)
1161     If paper >= 0 Then
1162         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
1163         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
1164         If CLng(properties(0)) <> paper Then
1165             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
    BudgetCheck
1169             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
1170             properties = PackageSheetProperties(sheetObject)
1171             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
1172             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
1173             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
1176     If Not IsEmpty(properties) Then
1177         packageSheetW = CDbl(properties(5))
1178         packageSheetH = CDbl(properties(6))
    End If
1180     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
    BudgetCheck
1183     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1184     packageRatioN = numerator
1185     packageRatioD = denominator
1186     properties = PackageSheetProperties(sheetObject)
1187     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1189         RecordMitigation "drawing-sheet-scale-from-views", True, True
1190         packageScalePending = True
1191         text = "unknown"
    Else
1193         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1194         text = CStr(CBool(properties(4)))
    End If
1196     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1202     wanted = packageRatioN / packageRatioD
1203     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1206     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1208         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
    BudgetCheck
1211         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1214         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1217         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1218         If ownD = 0 Then
1219             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1221             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1224     If packageScalePending Then
1225         packageScalePending = False
1226         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1234     doc.ClearSelection2 True
1235     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1238     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1239     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1242     doc.ClearSelection2 True
1243     PackageCheckScale created, what, ownN, ownD
1244     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1249     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1252     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
    BudgetCheck
1255     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1258     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1261     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1262     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1265     doc.ClearSelection2 True
1266     PackageCheckScale created, what, 0#, 0#
1267     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1272     On Error Resume Next
1273     PackageViewAxis = ViewDrop(view)
1274     If Err.Number <> 0 Then
1275         PackageViewAxis = -1
1276         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1281     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
    BudgetCheck
1287     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1290     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1293     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
    BudgetCheck
1296     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1299     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
    BudgetCheck
1307     matrix = view.ModelToViewTransform.ArrayData
1308     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1312     If PackageViewAxis(view) <> axisIndex Then Exit Function
1313     If signValue <> 0 Then
1314         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1316     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1321     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1322     found = PackageViewAxis(created)
1323     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
    BudgetCheck
1327     matrix = created.ModelToViewTransform.ArrayData
1328     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1329     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1330     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1331     Set packageViews("base") = created
1332     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
    BudgetCheck
1335     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1340     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1341     found = PackageViewAxis(created)
1342     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1344         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1347         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1348         PackageDeleteView created
1349         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1350         found = PackageViewAxis(created)
1351         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1352         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1354     Set packageViews(direction) = created
1355     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1358     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1363     If numerator * packageRatioD <> denominator * packageRatioN Then
1364         ownN = numerator
1365         ownD = denominator
    End If
1367     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
    BudgetCheck
1370     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1371     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1372     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
    BudgetCheck
1375     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1381     On Error Resume Next
1382     Set PackageTryPlan = DimensionPlan(records, first, second)
1383     failureNumber = Err.Number
1384     failure = Err.Description
1385     Err.Clear
1386     On Error GoTo 0
1387     If failureNumber <> 0 Then
1388         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1389         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
    BudgetCheck
1398     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
    BudgetCheck
1401         If plan(k).Exists("rung") Then
1402             PackageRung = plan(k)("rung")
1403             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1411     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
    BudgetCheck
1414     Set display = view.GetFirstDisplayDimension5()
1415     Do While Not display Is Nothing
1416         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
    BudgetCheck
1419         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
    BudgetCheck
1423     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1424     failure = Err.Number
1425     Err.Clear
1426     On Error GoTo 0
1427     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
1434     index = packageDimCount
1435     packageDimCount = packageDimCount + 1
1436     If index = 0 Then
1437         ReDim packageValues(0)
    Else
1439         ReDim Preserve packageValues(index)
    End If
1441     packageValues(index) = valueMm
1442     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1443     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1444     labels = Split(packageOrder, ",")
1445     For k = 0 To UBound(labels)
1446         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1449         If Not packageRecords.Exists(key) Then
1450             Set activeView = packageViews(key)
1451             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1452             packageDrops(key) = drop
1453             packageSpaces(key) = spaceName
        End If
1455         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1456         If Not plan Is Nothing Then
1457             chosen = key
1458             Exit For
        End If
    Next k
1461     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1463         For k = 0 To UBound(labels)
1464             key = CStr(labels(k))
1465             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
    BudgetCheck
1468             If activeView.SetDisplayMode3(False, 1, False, False) Then
1469                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1470                 packageDrops(key) = drop
1471                 packageSpaces(key) = spaceName
1472                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1473                 If Not plan Is Nothing Then
1474                     chosen = key
1475                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1476                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1477                     Exit For
                End If
            End If
        Next k
    End If
1482     Set outlined = CreateObject("Scripting.Dictionary")
1483     If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
1487         For k = 0 To UBound(labels)
1488             key = CStr(labels(k))
1489             Set activeView = packageViews(key)
1490             Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
1491             found = 0
1492             For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1495                 If record.Exists("silhouette") Then found = found + 1
            Next record
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1499             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
1500             If found > 0 Then
1501                 Set onlyOutlines = New Collection
1502                 For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1505                     If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
1507                 Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
1508                 If Not plan Is Nothing Then
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1511                     If plan.Count = 1 Then
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1514                         If plan(1).Exists("silhouette") Then
1515                             chosen = key
1516                             silhouetteUsed = True
1517                             packageSpaces(key) = spaceName
1518                             RecordMitigation "drawing-dimension-silhouette-edge", True, True
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1521                             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
1522                             Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
1529     If Len(chosen) = 0 Then
1530         For k = 0 To UBound(labels)
1531             key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1534             If outlined.Exists(key) Then
1535                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
1537                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
1541     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1542     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
    BudgetCheck
1545     outline = activeView.GetOutline()
1546     rung = PackageRung(plan)
1547     If Len(rung) > 0 Then RecordMitigation rung, True, True
1548     On Error Resume Next
1549     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1550     failureNumber = Err.Number
1551     failure = Err.Description
1552     Err.Clear
1553     On Error GoTo 0
1554     If failureNumber <> 0 Then
1555         found = InStr(1, failure, "measured ", vbTextCompare)
1556         stopAt = 0
1557         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1559         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1560             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1562         Err.Raise failureNumber, , failure
    End If
1564     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1565     If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
1566     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1571         For k = 1 To plan.Count
1572             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1576         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1577         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1581     For k = 0 To plan.Count - 1
1582         If k > 0 Then text = text & " + "
1583         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1587     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1594     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1595     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1596     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1597     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1598     For a = 0 To 1
1599         For b = 0 To 1
1600             For c = 0 To 1
1601                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1602                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1606     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1612     first = LBound(matrix)
1613     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1614     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1615     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1627     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
    BudgetCheck
1630     matrix = source.ModelToViewTransform.ArrayData
1631     For i = 0 To 2
1632         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
    BudgetCheck
1636     outline = source.GetOutline()
1637     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1638     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1639     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1640     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1641     If PackageBoxFits(matrix, outline) Then
1642         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1646         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
    BudgetCheck
1649         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1650         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1651         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1652         matrix = fitted
1653         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1655     For side = 0 To 1
1656         For i = 0 To 2
1657             point(i) = middle(i)
        Next i
1659         point(cutAxis) = coordinate * 0.001
1660         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1661         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1663     If vertical Then
1664         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1665         firstX = endPoint(0)(0)
1666         secondX = endPoint(0)(0)
1667         firstY = bottomEdge - SECTION_MARGIN
1668         secondY = topEdge + SECTION_MARGIN
    Else
1670         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1671         firstX = leftEdge - SECTION_MARGIN
1672         secondX = rightEdge + SECTION_MARGIN
1673         firstY = endPoint(0)(1)
1674         secondY = endPoint(0)(1)
    End If
1676     placeX = fractionX * packageSheetW
1677     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1680     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
    BudgetCheck
1683     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
    BudgetCheck
1689     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1690     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1692     readText = ""
1693     On Error Resume Next
1694     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
    BudgetCheck
1697     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
    BudgetCheck
1700     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
    BudgetCheck
1703     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1704     If Err.Number <> 0 Then
1705         readText = ""
1706         Err.Clear
    End If
1708     On Error GoTo 0
1709     If Len(readText) = 0 Then
1710         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1712         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1716     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1718         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1721         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
1724         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1727         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1728         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
    BudgetCheck
1732     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1733     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1736     doc.ClearSelection2 True
1737     PackageCheckScale created, "section", 0#, 0#
1738     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1741     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
    BudgetCheck
1744     Set sectionData = created.GetSection()
1745     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
    BudgetCheck
1748     labelText = CStr(sectionData.GetLabel())
1749     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1750     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1753     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1759     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1760     If Len(listing) = 0 Then listing = "no dimensions"
1761     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1767     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
    BudgetCheck
1770     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
    BudgetCheck
1773     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
    BudgetCheck
1776     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1777         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1779     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1785     shown = False
1786     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
    BudgetCheck
1789     Set titleBlock = packageSheetObject.TitleBlock
1790     If Err.Number <> 0 Then
1791         Err.Clear
1792         Set titleBlock = Nothing
    End If
1794     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
    BudgetCheck
1797         notes = titleBlock.GetNotes()
1798         If Err.Number <> 0 Then
1799             Err.Clear
1800             notes = Empty
        End If
    End If
1803     On Error GoTo 0
1804     If Not titleBlock Is Nothing Then
1805         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1808         For Each key In packageTitle.Keys
1809             found = False
1810             If IsArray(notes) Then
1811                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
    BudgetCheck
1814                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1817             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1822     For Each key In packageTitle.Keys
1823         If Len(names) > 0 Then names = names & ", "
1824         names = names & CStr(key)
    Next key
1826     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1828         RecordMitigation "title-block-property-only", True, True
1829         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1830         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1832         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1837     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1841     Select Case index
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
1856     Select Case index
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
1872     PackageExtension = ".sldprt"
1873     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1879     PackageDocType = swDocPART
1880     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1885     Select Case index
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
1900     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1905     Select Case index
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
1920     Select Case index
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
1935     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1936     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1937     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1938     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1939     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1940     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1941     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1942     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1943     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1944     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1945     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1946     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1950     PackageProperty "Title", "F04a drawing"
1951     PackageProperty "DrawnBy", "Fixture Builder"
1952     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1956     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1957     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1958     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1959     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1960     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1961     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1962     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1963     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1964     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1965     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1966     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1970     PackageProperty "Title", "D04a drawing"
1971     PackageProperty "DrawnBy", "Fixture Builder"
1972     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1976     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1977     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1978     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1979     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1980     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1981     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1982     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1983     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1984     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1985     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1986     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1987     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1991     PackageProperty "Title", "D06a drawing"
1992     PackageProperty "DrawnBy", "Fixture Builder"
1993     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1997     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1998     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1999     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2000     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2001     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2002     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2003     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2004     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2005     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2006     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2007     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2008     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
2012     PackageProperty "Title", "P03a drawing"
2013     PackageProperty "DrawnBy", "Fixture Builder"
2014     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
2018     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2019     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2020     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2021     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2022     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2023     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2024     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2025     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2026     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2027     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2028     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
2029     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
2033     PackageProperty "Title", "P03b drawing"
2034     PackageProperty "DrawnBy", "Fixture Builder"
2035     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
2039     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
2040     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2041     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2042     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2043     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2044     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2045     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
2046     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
2047     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
2048     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
2049     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
2050     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
2051     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
2055     PackageProperty "Title", "P07a drawing"
2056     PackageProperty "DrawnBy", "Fixture Builder"
2057     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
2061     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
2062     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2063     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2064     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2065     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2066     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2067     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
2068     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
2069     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2070     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2071     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
2075     PackageProperty "Title", "P08a drawing"
2076     PackageProperty "DrawnBy", "Fixture Builder"
2077     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
2081     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2082     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2083     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2084     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2085     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2086     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2087     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2088     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2089     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2090     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
2091     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
2092     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
2096     PackageProperty "Title", "P06a drawing"
2097     PackageProperty "DrawnBy", "Fixture Builder"
2098     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
2102     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2103     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2104     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2105     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2106     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2107     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2108     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2109     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2110     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2111     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
2112     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
2113     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
2117     PackageProperty "Title", "P06b drawing"
2118     PackageProperty "DrawnBy", "Fixture Builder"
2119     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
2123     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
2124     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
2125     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2126     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2127     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2128     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2129     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2130     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
2131     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
2132     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2133     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
2134     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
2135     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
2139     PackageProperty "Title", "F10a drawing"
2140     PackageProperty "DrawnBy", "Fixture Builder"
2141     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
2147     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
    BudgetCheck
2154     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
    BudgetCheck
2157     parent = fs.GetParentFolderName(path)
2158     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
2161     fs.CreateFolder path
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
2175     On Error Resume Next
2176     If variable = "MYDOCUMENTS" Then
2177         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
2179         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
2180         If value = "%" & variable & "%" Then value = ""
    End If
2182     If Err.Number <> 0 Then value = ""
2183     Err.Clear
2184     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
    ' SolidWorks started by Start-SolidWorks-Clean.cmd: everything goes under its neutral folder.
2190     If Left$(LCase$(Replace(EnvText("TEMP"), "/", "\")), 17) = "c:\cadmpeg-repro\" Then
2191         DefaultOutputRoot = "C:\cadmpeg-repro"
2192         Exit Function
    End If
2194     pub = Replace(EnvText("PUBLIC"), "/", "\")
2195     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
2196         pub = Left$(pub, Len(pub) - 1)
    Loop
2198     If Len(pub) = 0 Then
2199         result = "C:\FixtureBuilder"
    Else
2201         result = pub & "\Documents\FixtureBuilder"
    End If
2203     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
2207     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
2215     inside = (Len(user) >= 3)
2216     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
2217     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
2221     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
2227     If Len(needle) > 0 Then
2228         pos = InStr(1, text, needle, vbBinaryCompare)
2229         Do While pos > 0 And Not found
2230             before = ""
2231             after = ""
2232             If pos > 1 Then before = Mid$(text, pos - 1, 1)
2233             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
2234             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
2235             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
2238     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
2243     If Len(needle) > 0 Then hit = (part = needle)
2244     If Len(needle) > 0 And Not hit Then
2245         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
2247     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
2252     p = LCase$(Replace(Trim$(path), "/", "\"))
2253     Do While Len(p) > 0 And Right$(p, 1) = "\"
2254         p = Left$(p, Len(p) - 1)
    Loop
2256     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
2260     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
2265     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
2266     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
2270     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
2277     t = Trim$(path)
2278     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
2288     p = NormalPath(path)
2289     profile = NormalPath(EnvText("USERPROFILE"))
2290     names(0) = LCase$(EnvText("USERNAME"))
2291     names(1) = LeafOf(profile)
2292     machines(0) = LCase$(EnvText("COMPUTERNAME"))
2293     machines(1) = LCase$(EnvText("USERDOMAIN"))
2294     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
2295     roots(0) = NormalPath(EnvText("OneDrive"))
2296     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
2297     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
2298     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
2299     parts = Split(p, "\")
2300     If identity Then
2301         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
2303     If Len(why) = 0 And identity Then
2304         For k = 0 To 3
2305             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
2308     If Len(why) = 0 And identity Then
2309         For k = 0 To 1
2310             If Len(names(k)) > 0 Then
2311                 For i = 0 To UBound(parts)
2312                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2317     If Len(why) = 0 And identity Then
2318         For k = 0 To 2
2319             For i = 0 To UBound(parts)
2320                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2324     If Len(why) = 0 And identity Then
2325         For i = 0 To UBound(parts)
2326             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2329     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2330     If Len(why) = 0 Then
2331         For i = 0 To UBound(parts) - 1
2332             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2337     If Len(why) = 0 Then
2338         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2340     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2345     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2346     If Len(why) = 0 Then
2347         PersonalPathReason = ""
    Else
2349         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2355     why = PersonalWhy(path, True)
2356     If Len(why) = 0 Then
2357         PersonalTemplateReason = ""
    Else
2359         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2367     For i = 1 To Len(text)
2368         ch = Mid$(text, i, 1)
2369         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2370         result = result & ch
    Next i
2372     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2377     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2383     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2389     result = text
2390     If Len(needle) > 0 Then
2391         If NameInsideComponents(LCase$(needle)) Then
2392             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2393             result = regex.Replace(result, "$1" & marker)
        Else
2395             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2396             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2399     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2410     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2411     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2412     result = text
2413     Set regex = CreateObject("VBScript.RegExp")
2414     regex.Global = True
2415     regex.IgnoreCase = True
2416     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2417     result = regex.Replace(result, "$1<user>$2<path>")
2418     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2419     result = regex.Replace(result, "$1<user>")
2420     roots(0) = EnvText("USERPROFILE")
2421     roots(1) = EnvText("OneDrive")
2422     roots(2) = EnvText("OneDriveCommercial")
2423     roots(3) = EnvText("MYDOCUMENTS")
2424     roots(4) = EnvText("OneDriveConsumer")
2425     For k = 0 To 4
2426         If Len(roots(k)) > 0 Then
2427             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2428             result = regex.Replace(result, "<user>$1<path>")
2429             regex.Pattern = RootPattern(roots(k))
2430             result = regex.Replace(result, "<user>")
        End If
    Next k
2433     names(0) = EnvText("USERNAME")
2434     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2436     If Len(names(1)) > Len(names(0)) Then
2437         swap = names(0)
2438         names(0) = names(1)
2439         names(1) = swap
    End If
2441     machines(0) = EnvText("COMPUTERNAME")
2442     machines(1) = EnvText("USERDOMAIN")
2443     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2444     For k = 0 To 1
2445         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2447     For k = 0 To 2
2448         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2450     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2451     result = regex.Replace(result, "$1<share>")
2452     PrivacyScrub = result
End Function

Private Function BoxText(ByVal text As String, ByVal keepPath As String) As String
    ' The text of a finish box: everything goes through PrivacyScrub except the one path to the file to attach, which is shown whole because only
    ' this computer sees the box (the Desktop path carries the user name). Logs never use this: they get PrivacyScrub's text.
    Dim p As Long
2459     If Len(keepPath) > 0 Then p = InStr(1, text, keepPath, vbBinaryCompare)
2460     If p = 0 Then
2461         BoxText = PrivacyScrub(text)
    Else
2463         BoxText = PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))
    End If
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2469     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function PlaceOnDesktop(ByVal folder As String) As String
    ' The file the person must send. Called only for a zip that MakeZip made (the sweep, the personal-run rules and the -private handling all
    ' passed): that zip is copied to the Desktop, and the copy is the file; if the Desktop is missing or the copy fails, the zip stays where it is and
    ' is the file. The log says "copied to the Desktop" (no path) or why not. Nothing but the zip is ever copied.
    Dim copied As String, why As String
2477     PlaceOnDesktop = folder & ".zip"
2478     If Not COPY_ZIP_TO_DESKTOP Then
2479         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: off by setting; the zip stays in the output folder"
2480         Exit Function
    End If
2482     If CopyToDesktop(folder & ".zip", copied, why) Then
2483         PlaceOnDesktop = copied
2484         AppendLog folder, "setup", "desktop", 0, 0, "copied to the Desktop"
    Else
2486         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: not made (" & why & "); the zip stays in the output folder"
    End If
End Function

Private Function CopyToDesktop(ByVal zipPath As String, ByRef copied As String, ByRef why As String) As Boolean
    ' Copies the one checked zip to the Desktop as Windows resolves it (DesktopFolder). Never raises; why is "" or the reason, without a path.
    Dim fs As Object, desktop As String, target As String
2493     On Error GoTo Failed
2494     copied = ""
2495     why = ""
2496     If sweepListFailed Or Len(privateStuck) > 0 Or LCase$(Right$(zipPath, 4)) <> ".zip" Then
2497         why = "no checked zip to copy"
2498         Exit Function
    End If
2500     If Not ZipReady(zipPath) Then
2501         why = "no checked zip to copy"
2502         Exit Function
    End If
2504     desktop = DesktopFolder(why)
2505     If Len(desktop) = 0 Then
2506         why = "Windows names no Desktop folder"
2507         Exit Function
    End If
2509     Set fs = CreateObject("Scripting.FileSystemObject")
2510     If Not fs.FolderExists(desktop) Then
2511         why = "the Desktop folder is missing"
2512         Exit Function
    End If
2514     target = fs.BuildPath(desktop, fs.GetFileName(zipPath))
2515     fs.CopyFile zipPath, target, True
2516     If fs.FileExists(target) Then
2517         If fs.GetFile(target).Size = fs.GetFile(zipPath).Size Then
2518             copied = target
2519             CopyToDesktop = True
2520             Exit Function
        End If
    End If
2523     why = "the copy is not the same size"
2524     GoTo Partial
Failed:
2526     why = "error " & CStr(Err.Number) & ": " & PrivacyScrub(Err.Description)
2527     Err.Clear
Partial:
2529     On Error Resume Next
2530     If Len(target) > 0 Then
2531         If fs.FileExists(target) Then fs.DeleteFile target, True
    End If
2533     Err.Clear
End Function

Private Function DesktopFolder(ByRef why As String) As String
    ' The Desktop as Windows resolves it: WScript.Shell SpecialFolders("Desktop"), then Shell.Application's Desktop namespace when that is empty. Never a
    ' typed or USERPROFILE-built path. "" when neither answers.
    Dim found As String
2540     On Error Resume Next
2541     found = CStr(CreateObject("WScript.Shell").SpecialFolders("Desktop"))
2542     If Err.Number <> 0 Then
2543         found = ""
2544         Err.Clear
    End If
2546     If Len(Trim$(found)) = 0 Then
2547         found = CStr(CreateObject("Shell.Application").Namespace(0).Self.Path)
2548         If Err.Number <> 0 Then
2549             found = ""
2550             Err.Clear
        End If
    End If
2553     DesktopFolder = Trim$(found)
2554     Err.Clear
End Function

Private Function FinishLogText(ByVal text As String, ByVal attachPath As String, ByVal zipPath As String) As String
    ' The finish text for the log: the Desktop path is never written; <Desktop>\<zip name> stands in for it.
2559     FinishLogText = text
2560     If Len(attachPath) > 0 And attachPath <> zipPath Then FinishLogText = Replace(text, attachPath, "<Desktop>\" & CreateObject("Scripting.FileSystemObject").GetFileName(zipPath))
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2566     On Error Resume Next
2567     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
    BudgetCheck
2570     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
    BudgetCheck
2573     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2574     If Err.Number <> 0 Then ZipReady = False
2575     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the zip error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2581     On Error Resume Next
2582     Set fs = CreateObject("Scripting.FileSystemObject")
2583     If fs.FileExists(errorFile) Then
2584         Set stream = fs.OpenTextFile(errorFile, 1)
2585         text = stream.ReadAll
2586         stream.Close
    End If
2588     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2589     If Len(text) > 300 Then text = Left$(text, 300)
2590     If Len(text) = 0 Then text = "no error text"
2591     ZipErrorHead = PrivacyScrub(text)
2592     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2598     On Error Resume Next
2599     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2602     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2605     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2606     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2613     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
    BudgetCheck
2616     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
    BudgetCheck
2619     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2620     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2625     On Error GoTo Failed
2626     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2629     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2632         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2636     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2639         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
    BudgetCheck
2642         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2644     Exit Function
Failed:
2646     ScanTempInFolder = True
End Function

Private Function ZipInMacro(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' The zip, written by the macro itself (2026.12.02.1: no PowerShell anywhere): stored entries with CRC-32, the folder's own name as the top folder, as
    ' the earlier zip step made it. A failure is written to errorFile (ASCII, scrubbed). True only if WriteZip finished, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim fs As Object, channel As Integer, wrote As Boolean
2654     ZipRemoveOld folder
2655     Set fs = CreateObject("Scripting.FileSystemObject")
2656     On Error GoTo Failed
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2659     If fs.FileExists(folder & "\FixtureDrawings.log") Then
        Dim logText As String, logFile As Object
    stepLabel = currentIdentity & ": ZipInMacro OpenTextFile"
    BudgetCheck
2663         Set logFile = fs.OpenTextFile(folder & "\FixtureDrawings.log", 1)
    stepLabel = currentIdentity & ": ZipInMacro ReadAll"
    BudgetCheck
2666         logText = logFile.ReadAll
    stepLabel = currentIdentity & ": ZipInMacro Close"
    BudgetCheck
2669         logFile.Close
    stepLabel = currentIdentity & ": ZipInMacro CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2672         Set logFile = fs.CreateTextFile(folder & "\run.log", True)
    stepLabel = currentIdentity & ": ZipInMacro Write"
    BudgetCheck
2675         logFile.Write PrivacyScrub(Replace(logText, folder, fs.GetFileName(folder)))
    stepLabel = currentIdentity & ": ZipInMacro Close"
    BudgetCheck
2678         logFile.Close
    End If
2680     wrote = WriteZip(folder, folder & ".zip")
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2683     ZipInMacro = wrote And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
2684     Exit Function
Failed:
2686     On Error Resume Next
2687     Close
2688     channel = FreeFile
2689     Open errorFile For Output As #channel
2690     Print #channel, PrivacyScrub(Err.Description)
2691     Close #channel
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2694     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
2695     ZipInMacro = False
End Function

Private Sub ZipCollect(ByVal fs As Object, ByVal folder As String, ByVal prefix As String, ByRef names As Collection, ByRef paths As Collection)
    ' Every file under folder, in the order the folder lists them, with its name inside the zip (prefix + "/" + the path below the folder).
    Dim item As Object
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2703     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2706         names.Add prefix & "/" & item.Name
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2709         paths.Add item.Path
    Next item
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2713     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ZipCollect Path"
    BudgetCheck
2716         ZipCollect fs, item.Path, prefix & "/" & item.Name, names, paths
    Next item
End Sub

' Zip signatures in decimal: 67324752 = PK\3\4 local header, 33639248 = PK\1\2 central entry, 101010256 = PK\5\6 end record.
' CRC-32 polynomial -306674912 = EDB88320 hex. Entries are stored (method 0), version 20, no flags.
Private Function WriteZip(ByVal folder As String, ByVal targetZip As String) As Boolean
    Dim fs As Object, names As Collection, paths As Collection, zf As Integer, src As Integer, data() As Byte, nameBytes() As Byte
    Dim entryNames() As String, crcs() As Long, sizes() As Long, offsets() As Long, times() As Integer, dates() As Integer
    Dim n As Long, i As Long, size As Long, crc As Long, cdStart As Long, cdSize As Long, stamp As Date, leaf As String
2726     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": WriteZip GetFileName"
    BudgetCheck
2729     leaf = fs.GetFileName(folder)
2730     Set names = New Collection
2731     Set paths = New Collection
2732     ZipCollect fs, folder, leaf, names, paths
    stepLabel = currentIdentity & ": WriteZip Count"
    BudgetCheck
2735     n = names.Count
2736     If n = 0 Then Exit Function
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2739     If fs.FileExists(targetZip) Then fs.DeleteFile targetZip, True
2740     ReDim entryNames(0 To n - 1): ReDim crcs(0 To n - 1): ReDim sizes(0 To n - 1): ReDim offsets(0 To n - 1)
2741     ReDim times(0 To n - 1): ReDim dates(0 To n - 1)
2742     zf = FreeFile
2743     Open targetZip For Binary Access Write As #zf
2744     For i = 0 To n - 1
2745         entryNames(i) = CStr(names(i + 1))
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2748         size = fs.GetFile(CStr(paths(i + 1))).Size
2749         If size > 0 Then
2750             ReDim data(0 To size - 1)
2751             src = FreeFile
2752             Open CStr(paths(i + 1)) For Binary Access Read As #src
2753             Get #src, 1, data
2754             Close #src
        End If
2756         crc = Crc32(data, size)
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2759         stamp = fs.GetFile(CStr(paths(i + 1))).DateLastModified
2760         times(i) = DosTime(stamp)
2761         dates(i) = DosDate(stamp)
2762         crcs(i) = crc
2763         sizes(i) = size
2764         offsets(i) = Seek(zf) - 1
2765         nameBytes = ZipNameBytes(entryNames(i))
2766         PutL zf, 67324752
2767         PutI zf, 20: PutI zf, 0: PutI zf, 0
2768         PutI zf, times(i): PutI zf, dates(i)
2769         PutL zf, crc: PutL zf, size: PutL zf, size
2770         PutI zf, UBound(nameBytes) + 1: PutI zf, 0
2771         Put #zf, , nameBytes
2772         If size > 0 Then Put #zf, , data
2773         Erase data
    Next i
2775     cdStart = Seek(zf) - 1
2776     For i = 0 To n - 1
2777         nameBytes = ZipNameBytes(entryNames(i))
2778         PutL zf, 33639248
2779         PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0
2780         PutI zf, times(i): PutI zf, dates(i)
2781         PutL zf, crcs(i): PutL zf, sizes(i): PutL zf, sizes(i)
2782         PutI zf, UBound(nameBytes) + 1: PutI zf, 0: PutI zf, 0
2783         PutI zf, 0: PutI zf, 0: PutL zf, 0
2784         PutL zf, offsets(i)
2785         Put #zf, , nameBytes
    Next i
2787     cdSize = Seek(zf) - 1 - cdStart
2788     PutL zf, 101010256
2789     PutI zf, 0: PutI zf, 0: PutI zf, n: PutI zf, n
2790     PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0
2791     Close #zf
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2794     WriteZip = fs.FileExists(targetZip)
End Function

Private Function ZipNameBytes(ByVal text As String) As Variant
    ' The entry name as ASCII bytes (the names are our own: recipe ids, results.json, the log); anything else becomes a question mark.
    ' Returned As Variant (a Byte array inside): LibreOffice Basic, the CI compile gate, refuses an array return type.
    Dim bytes() As Byte, i As Long, code As Long
2801     ReDim bytes(0 To Len(text) - 1)
2802     For i = 1 To Len(text)
2803         code = AscW(Mid$(text, i, 1))
2804         If code < 32 Or code > 126 Then code = 63
2805         bytes(i - 1) = CByte(code)
    Next i
2807     ZipNameBytes = bytes
End Function

Private Sub PutL(ByVal channel As Integer, ByVal value As Long)
2811     Put #channel, , value
End Sub

Private Sub PutI(ByVal channel As Integer, ByVal value As Long)
    Dim v As Integer
2816     If value > 32767 Then value = value - 65536
2817     v = CInt(value)
2818     Put #channel, , v
End Sub

Private Function Crc32(ByRef data() As Byte, ByVal size As Long) As Long
2822     Static table(0 To 255) As Long, ready As Boolean
    Dim i As Long, j As Long, c As Long
2824     If Not ready Then
2825         For i = 0 To 255
2826             c = i
2827             For j = 0 To 7
2828                 If (c And 1) <> 0 Then
2829                     c = (((c And -2) \ 2) And 2147483647) Xor -306674912
                Else
2831                     c = ((c And -2) \ 2) And 2147483647
                End If
            Next j
2834             table(i) = c
        Next i
2836         ready = True
    End If
2838     c = -1
2839     For i = 0 To size - 1
2840         c = table((c Xor data(i)) And 255) Xor (((c And -256) \ 256) And 16777215)
    Next i
2842     Crc32 = Not c
End Function

Private Function DosTime(ByVal d As Date) As Integer
    Dim v As Long
2847     v = Hour(d) * 2048& + Minute(d) * 32& + Second(d) \ 2
2848     If v > 32767 Then v = v - 65536
2849     DosTime = CInt(v)
End Function

Private Function DosDate(ByVal d As Date) As Integer
    Dim v As Long
2854     v = (Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)
2855     If v > 32767 Then v = v - 65536
2856     DosDate = CInt(v)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2864     On Error GoTo Failed
2865     zipPath = folder & ".zip"
2866     Set fs = CreateObject("Scripting.FileSystemObject")
2867     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2870     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
    BudgetCheck
2873     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
    BudgetCheck
2876     stream.Close
2877     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2880     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2883     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2886     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
    BudgetCheck
2889     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2890     started = Now
2891     lastSize = -1
2892     Do While DateDiff("s", started, Now) < 120
2893         pause = Timer + 0.25
2894         Do While Timer >= pause - 0.25 And Timer < pause
2895             DoEvents
        Loop
2897         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
    BudgetCheck
2900         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2903         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
    BudgetCheck
2906             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2907             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2910                 If innerSpace.Items.Count >= wanted And size > 22 Then
2911                     If size = lastSize Then steady = steady + 1 Else steady = 0
2912                     If steady >= 8 Then
2913                         complete = True
2914                         Exit Do
                    End If
                End If
            End If
        End If
2919         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2922     ZipWithShell = complete And ZipReady(zipPath)
2923     Exit Function
Failed:
2925     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2931     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
    BudgetCheck
2934         If mitigations.Exists(CStr(itemName)) Then
2935             If Len(text) > 0 Then text = text & " "
2936             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2939     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2946     On Error GoTo unreadable
2947     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2950     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2953         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2956         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2960     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2963         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2965     PrivateRunExtra = names
2966     Exit Function
unreadable:
2968     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. The zip is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second try with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2977     zipPath = folder & ".zip"
2978     errorFile = folder & "-zip-error.txt"
2979     On Error Resume Next
2980     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (the in-macro zip and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2984     If ScanTempInFolder(folder) Then
2985         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2986         Exit Function
    End If
2988     If Len(privateStuck) > 0 Then Exit Function
    ' A saved SolidWorks file that holds a personal path: no zip.
2990     If Not NativeGate(folder) Then Exit Function
2991     If privateRun And Not namesAllowed Then
2992         extra = PrivateRunExtra(folder)
2993         If Len(extra) > 0 Then
2994             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2995             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2996             MakeZip = False
2997             Exit Function
        End If
    End If
3000     If ZipInMacro(folder, errorFile) Then MakeZip = True: Exit Function
3001     Err.Clear
3002     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
3003     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
    BudgetCheck
3006     app.CloseAllDocuments True
3007     Err.Clear
3008     If ZipInMacro(folder, errorFile) Then
3009         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
3010         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second try wrote the zip"
3011         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
3012         MakeZip = True: Exit Function
    End If
3014     Err.Clear
3015     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
3016     RecordMitigation "zip-shell-application", True, True
3017     If ZipWithShell(folder) Then
3018         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
3019         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
3020         MakeZip = True
    Else
3022         Err.Clear
3023         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
3025     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Sub InspectStep(ByVal path As String)
3029     Static checkedFolder As String
    Dim fs As Object, stream As Object, text As String, schema As String, start As Long, finish As Long
3031     On Error Resume Next
3032     If LCase$(Right$(path, 5)) <> ".step" Then Exit Sub
3033     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3036     If checkedFolder = fs.GetParentFolderName(path) Then Exit Sub
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3039     checkedFolder = fs.GetParentFolderName(path)
    stepLabel = currentIdentity & ": InspectStep OpenTextFile"
    BudgetCheck
3042     Set stream = fs.OpenTextFile(path, 1)
    stepLabel = currentIdentity & ": InspectStep Read"
    BudgetCheck
3045     text = stream.Read(2048)
    stepLabel = currentIdentity & ": InspectStep Close"
    BudgetCheck
3048     stream.Close
3049     start = InStr(1, text, "FILE_SCHEMA", vbTextCompare)
3050     schema = "unknown"
3051     If start > 0 Then
3052         start = InStr(start, text, "'") + 1
3053         finish = InStr(start, text, "'")
3054         If finish > start Then schema = Mid$(text, start, finish - start)
    End If
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3058     AppendLog fs.GetParentFolderName(path), "setup", "STEP header", 0, Err.Number, "STEP FILE_SCHEMA: " & schema
    stepLabel = currentIdentity & ": InspectStep GetParentFolderName"
    BudgetCheck
3061     If schema = "CONFIG_CONTROL_DESIGN" Then AppendLog fs.GetParentFolderName(path), "setup", "STEP header", 0, 0, "STEP files are AP203; the setting did not take"
End Sub

Private Function BudgetElapsed() As Double
    ' Seconds since the recipe started, midnight-safe (Timer restarts at midnight).
    Dim seconds As Double
3067     seconds = Timer - budgetStart
3068     If seconds < 0 Then seconds = seconds + 86400#
3069     BudgetElapsed = seconds
End Function

Private Sub BudgetCheck()
    ' Called after every step label is set: a recipe that has run over BUDGET_SECONDS is stopped here. The message is kept, so the next step of the same
    ' recipe stops again if a retry ladder (On Error Resume Next) swallowed this one; no further candidates or retries get anywhere.
3075     If Not budgetOn Then Exit Sub
3076     If BudgetElapsed() <= BUDGET_SECONDS Then Exit Sub
3077     If Len(budgetTripped) = 0 Then budgetTripped = "time budget: over " & CStr(BUDGET_SECONDS) & " s at " & stepLabel
3078     Err.Raise vbObjectError + 513, , budgetTripped
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
3083     needle = """status"":" & Quote(status) & ",""error"""
3084     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
3090     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
3091     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
3096     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
3099     TryTopologySelect = topology.Select4(appendSelection, data)
3100     Exit Function
Failed:
3102     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
3107     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
3108     mitigations(itemName) = mitigations(itemName) + 1
3109     If primaryFailed Then
3110         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
3111         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
3112         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
3118     For Each itemName In mitigations.Keys
3119         If Len(entries) > 0 Then entries = entries & " "
3120         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
3121         If primaryFailures.Exists(itemName) Then
3122             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
3125     If Len(entries) = 0 Then entries = "none"
3126     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
3131     For Each itemName In mitigations.Keys
3132         If Len(entries) > 0 Then entries = entries & ","
3133         counts = "{""count"":" & CStr(mitigations(itemName))
3134         If primaryFailures.Exists(itemName) Then
3135             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
3137         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
3139     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
3144     Set fs = CreateObject("Scripting.FileSystemObject")
3145     If Len(tried) > 0 Then tried = tried & "; "
3146     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
    BudgetCheck
3149     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    ' The template for a kind, once per run (2026.12.02.1): a file path, or a stand-in that NewFromTemplate understands (<NewPart>, <NewAssembly>,
    ' <Empty>, <EmptyDrawing>). A kind with no template at all is cached too, so it is looked for once and says the same thing each time.
    Dim found As String
3156     If templateCache Is Nothing Then Set templateCache = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": ResolveTemplate Exists"
    BudgetCheck
3159     If templateCache.Exists(kind) Then
3160         found = CStr(templateCache(kind))
3161         If Left$(found, 1) = "!" Then Err.Raise 5, , Mid$(found, 2)
3162         ResolveTemplate = found
3163         Exit Function
    End If
3165     On Error GoTo Missing
3166     found = FindTemplate(kind)
3167     On Error GoTo 0
3168     templateCache(kind) = found
3169     ResolveTemplate = found
3170     Exit Function
Missing:
3172     templateCache(kind) = "!" & Err.Description
3173     Err.Raise 5, , Err.Description
End Function

Private Sub TemplateSay(ByVal text As String)
    ' What the template search did, for the log: written at once when the run folder exists, else kept until it does.
3178     If Len(templateLogFolder) > 0 Then
3179         AppendLog templateLogFolder, "setup", "template", 0, 0, text
    Else
3181         templateNotes = templateNotes & text & vbLf
    End If
End Sub

Private Sub TemplateFlush(ByVal folder As String)
    Dim noteText As Variant
3187     templateLogFolder = folder
3188     For Each noteText In Split(templateNotes, vbLf)
3189         If Len(CStr(noteText)) > 0 Then AppendLog folder, "setup", "template", 0, 0, CStr(noteText)
    Next noteText
3191     templateNotes = ""
End Sub

Private Function FindTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String, mode As Long
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String, roots As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Dim budget As Long, hit As String, firstAny As String
3199     Set fs = CreateObject("Scripting.FileSystemObject")
3200     Select Case kind
        Case "part"
3202             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot": mode = 1
        Case "assembly"
3204             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot": mode = 2
        Case "drawing"
3206             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot": mode = 3
    End Select
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3210     extension = fs.GetExtensionName(filename)
3211     If Len(override) > 0 Then
3212         candidate = TryTemplate(override, tried)
3213         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3216             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the override in the macro)"
3217             FindTemplate = candidate
3218             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3223     defaultTemplate = app.GetUserPreferenceStringValue(preference)
3224     If Len(defaultTemplate) > 0 Then
3225         candidate = TryTemplate(defaultTemplate, tried)
3226         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3229             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the default template)"
3230             FindTemplate = candidate
3231             Exit Function
        End If
    End If
3234     defaultTemplate = ""
3235     On Error Resume Next
    stepLabel = currentIdentity & ": FindTemplate GetDocumentTemplate"
    BudgetCheck
3238     defaultTemplate = app.GetDocumentTemplate(mode, "", 0, 0#, 0#)
3239     Err.Clear
3240     On Error GoTo 0
3241     If Len(tried) > 0 Then tried = tried & "; "
3242     tried = tried & "GetDocumentTemplate"
3243     If Len(defaultTemplate) > 0 Then
3244         candidate = TryTemplate(defaultTemplate, tried)
3245         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3248             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (GetDocumentTemplate)"
3249             FindTemplate = candidate
3250             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3255     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": FindTemplate GetExecutablePath"
    BudgetCheck
3258     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3261     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3264     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
3265     roots = folders
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3268     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
3269     For Each folder In Split(folders, ";")
3270         folder = Trim$(CStr(folder))
3271         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3274             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
3275             If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3278                 TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3279                 FindTemplate = candidate
3280                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3284             match = fs.BuildPath(folder, "*." & extension)
3285             If Len(tried) > 0 Then tried = tried & "; "
3286             tried = tried & match
    stepLabel = currentIdentity & ": FindTemplate FolderExists"
    BudgetCheck
3289             If fs.FolderExists(folder) Then
3290                 match = Dir$(match)
3291                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3294                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
3295                     If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3298                         TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3299                         FindTemplate = candidate
3300                         Exit Function
                    End If
3302                     match = Dir$()
                Loop
            End If
        End If
    Next folder
    ' Not in the usual places: a recursive, case-insensitive search (depth 8, 20000 entries) of the File Locations folders, every
    ' %ProgramData%\SOLIDWORKS* folder, %ProgramFiles%\SOLIDWORKS Corp and %PUBLIC%; the standard file name wins.
3309     roots = roots & ProgramRoots(fs)
3310     If Len(EnvText("PUBLIC")) > 0 Then roots = roots & ";" & EnvText("PUBLIC")
3311     budget = TEMPLATE_SEARCH_BUDGET
3312     For Each folder In Split(roots, ";")
3313         folder = Trim$(CStr(folder))
3314         If Len(folder) > 0 And Len(hit) = 0 And budget > 0 Then
3315             If Len(tried) > 0 Then tried = tried & "; "
3316             tried = tried & folder & " (and below)"
3317             hit = FindByExt(fs, CStr(folder), extension, filename, 0, budget, firstAny)
        End If
    Next folder
3320     If Len(hit) = 0 Then hit = firstAny
3321     If Len(hit) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3324         TemplateSay kind & " template: " & fs.GetFileName(hit) & " (found by searching below the template and SolidWorks folders)"
3325         FindTemplate = hit
3326         Exit Function
    End If
3328     TemplateSay kind & " template: none found (looked in: " & tried & "); trying SolidWorks' own new document"
3329     hit = BuiltInDocument(kind)
3330     If Len(hit) > 0 Then
3331         FindTemplate = hit
3332         Exit Function
    End If
3334     If kind = "part" Then
3335         hit = MadePartTemplate(fs)
3336         If Len(hit) > 0 Then
3337             FindTemplate = hit
3338             Exit Function
        End If
    End If
3341     Err.Raise 5, , "SolidWorks has no " & kind & " template installed: run the SolidWorks installer > Modify and add templates"
End Function

Private Function ProgramRoots(ByVal fs As Object) As String
    ' ";" + every %ProgramData%\SOLIDWORKS* folder and %ProgramFiles%\SOLIDWORKS Corp (where SolidWorks keeps what it ships).
    Dim data As String, sub1 As Object, files As String, list As String
3347     On Error Resume Next
3348     data = EnvText("PROGRAMDATA")
3349     If Len(data) > 0 Then
    stepLabel = currentIdentity & ": ProgramRoots FolderExists"
    BudgetCheck
3352         If fs.FolderExists(data) Then
    stepLabel = currentIdentity & ": ProgramRoots GetFolder"
    BudgetCheck
3355             For Each sub1 In fs.GetFolder(data).SubFolders
    stepLabel = currentIdentity & ": ProgramRoots Name"
    BudgetCheck
3358                 If UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then list = list & ";" & sub1.Path
            Next sub1
        End If
    End If
3362     files = EnvText("PROGRAMFILES")
3363     If Len(files) > 0 Then list = list & ";" & files & "\SOLIDWORKS Corp"
3364     Err.Clear
3365     ProgramRoots = list
End Function

Private Function FindByExt(ByVal fs As Object, ByVal path As String, ByVal ext As String, ByVal standard As String, ByVal depth As Long, ByRef budget As Long, ByRef firstAny As String) As String
    ' A recursive, case-insensitive search for *.ext (depth 8, a shared budget of entries): the file named standard wins wherever it is; else the first
    ' other one is left in firstAny.
    Dim fileItem As Object, dirItem As Object, hit As String
3372     On Error Resume Next
3373     If depth > 8 Or budget <= 0 Then Exit Function
    stepLabel = currentIdentity & ": FindByExt FolderExists"
    BudgetCheck
3376     If Not fs.FolderExists(path) Then Exit Function
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3379     For Each fileItem In fs.GetFolder(path).Files
3380         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt GetExtensionName"
    BudgetCheck
3383         If LCase$(fs.GetExtensionName(fileItem.Name)) = LCase$(ext) Then
    stepLabel = currentIdentity & ": FindByExt Name"
    BudgetCheck
3386             If LCase$(fileItem.Name) = LCase$(standard) Then
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3389                 FindByExt = fileItem.Path
3390                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3394             If Len(firstAny) = 0 Then firstAny = fileItem.Path
        End If
    Next fileItem
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3399     For Each dirItem In fs.GetFolder(path).SubFolders
3400         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3403         hit = FindByExt(fs, dirItem.Path, ext, standard, depth + 1, budget, firstAny)
3404         If Len(hit) > 0 Then
3405             FindByExt = hit
3406             Exit Function
        End If
3408         If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function NewFromTemplate(ByVal template As String) As Object
    ' ISldWorks.NewDocument for a resolved template: a file path, or one of SolidWorks' own built-in new-document calls.
3414     Select Case template
        Case "<NewPart>"
    stepLabel = currentIdentity & ": NewFromTemplate NewPart"
    BudgetCheck
3418             Set NewFromTemplate = app.NewPart()
        Case "<NewAssembly>"
    stepLabel = currentIdentity & ": NewFromTemplate NewAssembly"
    BudgetCheck
3422             Set NewFromTemplate = app.NewAssembly()
        Case "<Empty>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3426             Set NewFromTemplate = app.NewDocument("", 0, 0#, 0#)
        Case "<EmptyDrawing>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3430             Set NewFromTemplate = app.NewDocument("", 12, 0.2794, 0.4318)
        Case Else
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3434             Set NewFromTemplate = app.NewDocument(template, 0, 0#, 0#)
    End Select
End Function

Private Function BuiltInDocument(ByVal kind As String) As String
    ' No template file anywhere (Default Templates empty and greyed out, 2026-12-01): SolidWorks' own new-document calls, each checked with one test
    ' document that is closed again. "" when none makes a document.
    Dim names As Variant, itemName As Variant, test As Object
3442     Select Case kind
        Case "part"
3444             names = Array("<NewPart>", "<Empty>")
        Case "assembly"
3446             names = Array("<NewAssembly>", "<Empty>")
        Case Else
3448             names = Array("<EmptyDrawing>")
    End Select
3450     For Each itemName In names
3451         Set test = Nothing
3452         On Error Resume Next
3453         Set test = NewFromTemplate(CStr(itemName))
3454         If Err.Number <> 0 Then
3455             TemplateSay kind & " template: " & CStr(itemName) & " gave nothing (" & PrivacyScrub(Err.Description) & ")"
3456             Err.Clear
        End If
3458         On Error GoTo 0
3459         If Not test Is Nothing Then
3460             On Error Resume Next
    stepLabel = currentIdentity & ": BuiltInDocument CloseDoc"
    BudgetCheck
3463             app.CloseDoc test.GetTitle()
3464             Err.Clear
3465             On Error GoTo 0
3466             TemplateSay kind & " template: SolidWorks' own " & CStr(itemName) & " made one test document: used for every recipe"
3467             BuiltInDocument = CStr(itemName)
3468             Exit Function
        End If
    Next itemName
End Function

Private Function MadePartTemplate(ByVal fs As Object) As String
    ' Last route for a part: open a part that ships with SolidWorks read-only, delete every feature after the origin so no body is left, and save it as
    ' FixtureBuilder-Part.prtdot in a template folder under the neutral output root (never under the user's folder).
    Dim source As String, budget As Long, firstAny As String, roots As String, folder As Variant, part As Object, feature As Object
    Dim afterOrigin As Boolean, e As Long, w As Long, outFolder As String, outFile As String, bodies As Variant
3478     On Error Resume Next
3479     budget = 2 * TEMPLATE_SEARCH_BUDGET
3480     roots = ProgramRoots(fs)
3481     For Each folder In Split(roots, ";")
3482         If Len(CStr(folder)) > 0 And Len(firstAny) = 0 Then FindByExt fs, CStr(folder), "sldprt", "", 0, budget, firstAny
    Next folder
3484     source = firstAny
3485     If Len(source) = 0 Then
3486         TemplateSay "part template: no part shipped with SolidWorks was found to make a template from"
3487         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate OpenDoc6"
    BudgetCheck
3491     Set part = app.OpenDoc6(source, swDocPART, 3, "", e, w)
3492     If part Is Nothing Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3495         TemplateSay "part template: could not open " & fs.GetFileName(source) & " (error " & CStr(e) & ")"
3496         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate ClearSelection2"
    BudgetCheck
3500     part.ClearSelection2 True
    stepLabel = currentIdentity & ": MadePartTemplate FirstFeature"
    BudgetCheck
3503     Set feature = part.FirstFeature()
3504     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": MadePartTemplate Select2" & " " & apiInputs & " " & callInputs
    BudgetCheck
3507         If afterOrigin Then feature.Select2 True, -1
    stepLabel = currentIdentity & ": MadePartTemplate GetTypeName2"
    BudgetCheck
3510         If feature.GetTypeName2() = "OriginProfileFeature" Then afterOrigin = True
    stepLabel = currentIdentity & ": MadePartTemplate GetNextFeature"
    BudgetCheck
3513         Set feature = feature.GetNextFeature()
    Loop
    stepLabel = currentIdentity & ": MadePartTemplate DeleteSelection2"
    BudgetCheck
3517     If Not part.Extension.DeleteSelection2(3) Then part.EditDelete
3518     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate ForceRebuild3"
    BudgetCheck
3521     part.ForceRebuild3 False
    stepLabel = currentIdentity & ": MadePartTemplate GetBodies2"
    BudgetCheck
3524     bodies = part.GetBodies2(0, False)
3525     If Not IsEmpty(bodies) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3528         TemplateSay "part template: " & fs.GetFileName(source) & " still has a body after its features were deleted; not used"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3531         app.CloseDoc part.GetTitle()
3532         Exit Function
    End If
3534     outFolder = templateRoot & "\template"
3535     If Len(templateRoot) = 0 Or Len(PersonalWhy(outFolder, True)) > 0 Then
3536         TemplateSay "part template: no neutral folder to save the made template in"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3539         app.CloseDoc part.GetTitle()
3540         Exit Function
    End If
3542     EnsureFolder fs, outFolder
3543     outFile = outFolder & "\FixtureBuilder-Part.prtdot"
    stepLabel = currentIdentity & ": MadePartTemplate SaveAs"
    BudgetCheck
3546     If Not part.Extension.SaveAs(outFile, 0, 1, Nothing, e, w) Then outFile = ""
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3549     app.CloseDoc part.GetTitle()
3550     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate FileExists"
    BudgetCheck
3553     If Len(outFile) > 0 And fs.FileExists(outFile) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3556         TemplateSay "part template: made FixtureBuilder-Part.prtdot from " & fs.GetFileName(source) & " (features deleted, no body)"
3557         MadePartTemplate = outFile
    Else
3559         TemplateSay "part template: saving the made template failed (error " & CStr(e) & ")"
    End If
End Function

Private Function PreflightOutput(ByVal fs As Object, ByVal target As String) As String
    ' Before the run folder is made: the neutral output folder must be writable. "" when it is, else the message that stops the run once, with the fix.
    Dim failure As String, number As Long, channel As Integer
3566     On Error Resume Next
3567     EnsureFolder fs, target
3568     If Err.Number = 0 Then
3569         channel = FreeFile
3570         Open target & "\.fixture-write-test" For Output As #channel
3571         Print #channel, "x"
3572         Close #channel
    stepLabel = currentIdentity & ": PreflightOutput DeleteFile"
    BudgetCheck
3575         If Err.Number = 0 Then fs.DeleteFile target & "\.fixture-write-test", True
    End If
3577     If Err.Number <> 0 Then
3578         number = Err.Number
3579         failure = PrivacyScrub(Err.Description)
3580         Err.Clear
3581         PreflightOutput = "The output folder cannot be written (" & failure & ", error " & Hex$(number) & "). Fix: choose a folder this Windows account can write to " & _
            "(the launcher's settings, or OUTPUT_FOLDER at the top of the macro), but not one in your user profile or OneDrive. Nothing was built."
    End If
3584     Err.Clear
End Function

Private Function PreflightWritable(ByVal fs As Object, ByVal folder As String) As String
    ' "" when one small file can be made and deleted in folder, else "error <hex number> <text>".
    Dim channel As Integer
3590     On Error Resume Next
3591     channel = FreeFile
3592     Open folder & "\.fixture-write-test" For Output As #channel
3593     Print #channel, "x"
3594     Close #channel
    stepLabel = currentIdentity & ": PreflightWritable DeleteFile"
    BudgetCheck
3597     If Err.Number = 0 Then fs.DeleteFile folder & "\.fixture-write-test", True
3598     If Err.Number <> 0 Then PreflightWritable = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3599     Err.Clear
End Function

Private Sub PreflightSay(ByVal folder As String, ByVal itemName As String, ByVal failure As String)
    ' One `preflight` log line: ok, or the error with its number in hex.
3604     AppendLog folder, "preflight", "preflight", 0, 0, "preflight: " & itemName & ": " & IIf(Len(failure) = 0, "ok", failure)
End Sub

Private Sub PreflightRun(ByVal folder As String, ByVal kinds As String)
    ' The short check before the first recipe (about 5 s), one log line each: the templates resolve, one throw-away part is made and closed without
    ' saving, STEP AP214 is set, the output folder and the Desktop are writable. Anything wrong is logged and the recipes still run: a precondition that
    ' would fail every recipe (no template at all, an output folder that cannot be written) has already stopped the run.
    Dim kind As Variant, failure As String, test As Object, fs As Object, desk As String, why As String, stepActual As Long
3612     Set fs = CreateObject("Scripting.FileSystemObject")
3613     For Each kind In Array("part", "assembly", "drawing")
3614         If InStr(kinds, CStr(kind)) > 0 Then
3615             failure = ""
3616             On Error Resume Next
3617             ResolveTemplate CStr(kind)
3618             If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3619             Err.Clear
3620             On Error GoTo 0
3621             PreflightSay folder, CStr(kind) & " template", failure
        End If
    Next kind
3624     If InStr(kinds, "part") > 0 Then
3625         failure = ""
3626         On Error Resume Next
3627         Set test = NewFromTemplate(ResolveTemplate("part"))
3628         If Err.Number = 0 And test Is Nothing Then Err.Raise 5, , "no part was made"
    stepLabel = currentIdentity & ": PreflightRun CloseDoc"
    BudgetCheck
3631         If Err.Number = 0 Then app.CloseDoc test.GetTitle()
3632         If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3633         Err.Clear
3634         On Error GoTo 0
3635         PreflightSay folder, "throw-away part", failure
    End If
3637     If InStr(kinds, "part") > 0 Or InStr(kinds, "assembly") > 0 Then
3638         failure = ""
3639         stepActual = -1
3640         On Error Resume Next
    stepLabel = currentIdentity & ": PreflightRun GetUserPreferenceIntegerValue"
    BudgetCheck
3643         stepActual = app.GetUserPreferenceIntegerValue(78)
3644         AppendLog folder, "setup", "STEP AP", 0, 0, "STEP AP: wanted 214, SolidWorks reports " & CStr(stepActual)
3645         On Error GoTo 0
3646         If stepActual <> 214 And stepActual <> 242 Then failure = "error 5 STEP AP214 is not set (SolidWorks reports " & CStr(stepActual) & ")"
3647         PreflightSay folder, "STEP AP214", failure
    End If
3649     PreflightSay folder, "output folder", PreflightWritable(fs, folder)
3650     desk = DesktopFolder(why)
3651     If Len(desk) = 0 Then
3652         PreflightSay folder, "Desktop", "error 5 no Desktop folder: the zip will stay in the output folder"
    ElseIf Not fs.FolderExists(desk) Then
3654         PreflightSay folder, "Desktop", "error 5 the Desktop folder is missing: the zip will stay in the output folder"
    Else
3656         PreflightSay folder, "Desktop", PreflightWritable(fs, desk)
    End If
End Sub

Private Sub Require(ByVal value As Object, ByVal message As String)
3661     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
    BudgetCheck
3668     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
3669     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
3670     InspectStep path
3671     ExportGuard path
3672     NativeAfterSave path
3673     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
3678     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
    BudgetCheck
3681     ext = LCase$(fs.GetExtensionName(path))
3682     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
    BudgetCheck
3685     If Not fs.FileExists(path) Then Exit Sub
3686     On Error Resume Next
3687     If ext = "dxf" Then
3688         text = SweepRead(path)
3689         If Err.Number = 0 Then
3690             cleaned = PrivacyScrub(text)
3691             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
3694         problem = PdfGuard(path)
    End If
3696     If Err.Number <> 0 Then
3697         problem = "could not be checked"
3698         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
3700     Err.Clear
3701     On Error GoTo 0
3702     If Len(problem) > 0 Then
3703         If ext = "pdf" Then
3704             privateKept = True
3705             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
    BudgetCheck
3708             NameHold fs.GetFileName(path), problem
3709             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
3710             Exit Sub
        End If
3712         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
3713         stepLabel = currentIdentity & ": pdf privacy check"
3714         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
3719     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
3720     If nameHolds.Exists(leaf) Then
3721         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
3723         nameHolds(leaf) = reason
    End If
3725     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
3726     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
3727     If nameFound.Exists(leaf) Then
3728         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
3730         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
3736     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
    BudgetCheck
3739     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
    BudgetCheck
3742     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
    BudgetCheck
3745     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
    BudgetCheck
3748     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
    BudgetCheck
3751         word = CStr(item.SubMatches(1))
3752         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
3754     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
3755     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3756     For Each word In words
3757         If Len(CStr(word)) > 0 Then
3758             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
3759                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
3763     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
3768     Set seen = CreateObject("Scripting.Dictionary")
3769     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3770     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3771     For k = 0 To 4
3772         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
3773             If Not seen.Exists(CStr(words(k))) Then
3774                 seen.Add CStr(words(k)), True
3775                 If Len(result) > 0 Then result = result & ", "
3776                 result = result & CStr(words(k))
            End If
        End If
    Next k
3780     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
3786     Set seen = CreateObject("Scripting.Dictionary")
3787     For Each note In Split(reason, "; ")
3788         parts = Split(CStr(note), " held ", 2)
3789         where = parts(0): kinds = ""
3790         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
3791         Select Case where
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
3802         labels = ""
3803         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
3804         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
3805         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
3806         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
3807         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
3808         joined = ""
3809         If Len(labels) > 0 Then
3810             values = Split(Mid$(labels, 2), "|")
3811             For k = 0 To UBound(values)
3812                 If k > 0 Then
3813                     If k = UBound(values) Then
3814                         joined = joined & " and "
                    Else
3816                         joined = joined & ", "
                    End If
                End If
3819                 joined = joined & values(k)
            Next k
        End If
3822         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
    BudgetCheck
3825         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
    BudgetCheck
3828             seen.Add place, True
3829             If Len(result) > 0 Then result = result & "; "
3830             result = result & place
        End If
    Next note
3833     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
3839     Set fs = CreateObject("Scripting.FileSystemObject")
3840     namesAllowed = False
3841     If nameHolds Is Nothing Then Exit Sub
3842     For Each key In nameHolds.Keys
3843         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
3844             activeCount = activeCount + 1
3845             If Len(CStr(nameFound(key))) > 0 Then
3846                 count = count + 1
3847                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
3851     If activeCount = 0 Then Exit Sub
3852     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
3854     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
3855     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
3856     namesAllowed = (answer = vbOK)
3857     listing = ""
3858     For Each key In nameHolds.Keys
3859         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
3861     If count > 0 Then
3862         If namesAllowed Then
3863             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
3865             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
3868     Set regex = CreateObject("VBScript.RegExp")
3869     regex.Global = True
3870     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
3871     Set rows = regex.Execute(resultRows)
3872     Set leafRx = CreateObject("VBScript.RegExp")
3873     leafRx.Global = True
3874     leafRx.Pattern = """([^""]+)"""
3875     For Each row In rows
3876         prefix = row.Value
3877         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
3878         held = False
3879         rowAllowed = namesAllowed
3880         reason = ""
3881         For Each leaf In leafRx.Execute(listing)
3882             key = CStr(leaf.SubMatches(0))
3883             If nameHolds.Exists(key) Then
3884                 held = True
3885                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
3886                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
3889         If held Then
3890             If rowAllowed Then
3891                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
3892                 RecordMitigation "name-allowed", False, True
3893                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
3894                 rowPos = InStr(resultRows, prefix)
3895                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
3896                 If mitigationPos > Len("""mitigations"":{") Then
3897                     tail = Mid$(resultRows, mitigationPos)
3898                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
3901                 On Error GoTo MoveFailed
3902                 Set moves = Nothing
3903                 target = folder & "-private"
3904                 If Not fs.FolderExists(target) Then fs.CreateFolder target
3905                 Set moves = CreateObject("Scripting.Dictionary")
3906                 updated = prefix
3907                 For Each leaf In leafRx.Execute(listing)
3908                     key = CStr(leaf.SubMatches(0))
3909                     destination = fs.BuildPath(target, CStr(key))
3910                     number = 2
3911                     Do While fs.FileExists(destination)
3912                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
3913                         number = number + 1
                    Loop
3915                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
3916                     moves.Add CStr(key), destination
3917                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
3919                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
3920                 resultRows = Replace(resultRows, prefix, updated)
3921                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
3922                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
3926         On Error GoTo 0
    Next row
3928     For Each key In nameHolds.Keys
3929         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
3930             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
3933     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
3934     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
3935     Exit Sub
MoveFailed:
3937     reason = Err.Description
3938     On Error Resume Next
3939     If Not moves Is Nothing Then
3940         For Each movedKey In moves.Keys
3941             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
3944     On Error GoTo 0
3945     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
3946     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
3947     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
3948     resultRows = Replace(resultRows, prefix, updated)
3949     tail = NameCleanupFailed(fs, folder, listing, leafRx)
3950     If Len(tail) = 0 Then tail = "private move failed"
3951     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
3952     Err.Clear
3953     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
3958     On Error Resume Next
3959     For Each leaf In leafRx.Execute(listing)
3960         key = CStr(leaf.SubMatches(0))
3961         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3962         If Err.Number <> 0 Then
3963             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3964             Err.Clear
        End If
    Next leaf
3967     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
3973     little = BytesAsLatin1(word, "unicode")
3974     For i = 1 To Len(little) - 1 Step 2
3975         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
3977     needle = AsciiLower(needle)
3978     If Len(needle) = 0 Then Exit Function
3979     pos = InStr(1, data, needle, vbBinaryCompare)
3980     Do While pos > 0
3981         before = ""
3982         after = ""
3983         If pos > 2 Then
3984             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
3986         If pos + Len(needle) < Len(data) Then
3987             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
3989         If wholeWord Then
3990             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
3992             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
3994         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
4000     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
4001     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
4002     scan = AsciiLower(data)
4003     For k = 0 To 4
4004         word = CStr(words(k))
4005         If Len(word) > 0 Then
4006             For Each f In Array(word, LCase$(word), UCase$(word))
4007                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
4008                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
4009                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
4019     invalid = False
4020     i = 1
4021     Do While i <= Len(value)
4022         ch = Mid$(value, i, 1)
4023         If ch = "&" Then
4024             finish = InStr(i + 1, value, ";")
4025             If finish = 0 Then GoTo InvalidReference
4026             token = Mid$(value, i + 1, finish - i - 1)
4027             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
4034                     radix = 10
4035                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
4036                     digits = Mid$(token, 2)
4037                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
4038                     If Len(digits) = 0 Then GoTo InvalidReference
4039                     code = 0
4040                     For k = 1 To Len(digits)
4041                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
4042                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
4043                         code = code * radix + digit
4044                         If code > 1114111 Then GoTo InvalidReference
                    Next k
4046                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
4047                     If code < 65536 Then
4048                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
4050                         code = code - 65536
4051                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
4053                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
4055             i = finish
        End If
4057         result = result & ch
4058         i = i + 1
    Loop
4060     PdfXmpDecoded = result
4061     Exit Function
InvalidReference:
4063     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
4068     i = 2
4069     Do While i < Len(value)
4070         c = Mid$(value, i, 1)
4071         If Left$(value, 1) = "<" Then
4072             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
4074             i = i + 1
4075             c = Mid$(value, i, 1)
4076             If c >= "0" And c <= "7" Then
4077                 code = 0
4078                 k = 0
4079                 Do While i < Len(value) And k < 3
4080                     c = Mid$(value, i, 1)
4081                     If c < "0" Or c > "7" Then Exit Do
4082                     code = code * 8 + CLng(c)
4083                     i = i + 1
4084                     k = k + 1
                Loop
4086                 result = result & ChrW(code And 255)
4087                 i = i - 1
            Else
4089                 If c = vbCr Or c = vbLf Then
4090                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
4092                     If c = "n" Then c = vbLf
4093                     If c = "r" Then c = vbCr
4094                     If c = "t" Then c = vbTab
4095                     If c = "b" Then c = ChrW(8)
4096                     If c = "f" Then c = ChrW(12)
4097                     result = result & c
                End If
            End If
        Else
4101             result = result & c
        End If
4103         i = i + 1
    Loop
4105     If Left$(value, 1) = "<" Then
4106         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
4107         For i = 1 To Len(digits) Step 2
4108             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
4111     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
4112         digits = ""
4113         For i = 3 To Len(result) - 1 Step 2
4114             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
4116         result = digits
    End If
4118     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
4123     start = InStrRev(Left$(data, pos), "stream" & vbLf)
4124     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4125     Do While start > 1
4126         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
4127         finish = start - 1
4128         start = InStrRev(Left$(data, finish), "stream" & vbLf)
4129         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
4131     If start > 0 Then
4132         finish = InStr(start, data, "endstream")
4133         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
4140     i = 1
4141     Do While i <= Len(itemName)
4142         code = Mid$(itemName, i + 1, 2)
4143         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
4144             result = result & ChrW(CLng("&H" & code))
4145             i = i + 3
        Else
4147             result = result & Mid$(itemName, i, 1)
4148             i = i + 1
        End If
    Loop
4151     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
4157     i = start
4158     Do While i <= limit
4159         c = Mid$(data, i, 1)
4160         If c = "\" Then
4161             i = i + 1
        ElseIf c = "(" Then
4163             depth = depth + 1
        ElseIf c = ")" Then
4165             depth = depth - 1
4166             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
4168         i = i + 1
    Loop
End Function

Private Function PdfDictionaryBefore(ByVal data As String, ByVal keyword As Long) As String
    ' The dictionary (nested ones included) that ends just before the "stream" keyword at keyword; "" when none does.
    Dim head As String, depth As Long, i As Long, pair As String
4175     head = RTrim$(Left$(data, keyword - 1))
4176     If Right$(head, 2) <> ">>" Then Exit Function
4177     depth = 1
4178     i = Len(head) - 2
4179     Do While i > 1 And depth > 0
4180         pair = Mid$(head, i - 1, 2)
4181         If pair = ">>" Then depth = depth + 1: i = i - 1
4182         If pair = "<<" Then depth = depth - 1: i = i - 1
4183         If depth > 0 Then i = i - 1
    Loop
4185     If depth <> 0 Then Exit Function
4186     PdfDictionaryBefore = Mid$(head, i)
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object
4191     If Not PdfInStream(data, pos) Then Exit Function
4192     start = InStrRev(Left$(data, pos), "stream")
4193     head = PdfDictionaryBefore(data, start)
4194     If Len(head) = 0 Then Exit Function
4195     head = PdfNameDecoded(head)
4196     Set regex = CreateObject("VBScript.RegExp")
4197     regex.Pattern = "/Type\s*/Metadata\b"
4198     If Not regex.Test(head) Then Exit Function
4199     regex.Pattern = "/Filter\b"
4200     If regex.Test(head) Then Exit Function
4201     PdfPlainMetadata = True
End Function

Private Function PdfClass(ByVal dictionary As String) As String
    ' "/Type /Page /Filter /FlateDecode" of a dictionary: only names from a short list of structural ones are ever written (any other is "/other"), never a value.
    Dim regex As Object, found As Object, typeName As String, filterName As String
4207     dictionary = PdfNameDecoded(dictionary)
4208     Set regex = CreateObject("VBScript.RegExp")
4209     regex.Pattern = "/Type\s*/([A-Za-z0-9]+)"
4210     Set found = regex.Execute(dictionary)
4211     If found.Count = 0 Then
4212         typeName = "no /Type"
    Else
4214         typeName = CStr(found(0).SubMatches(0))
4215         If InStr("|Metadata|ObjStm|XObject|Page|Pages|Catalog|Font|FontDescriptor|XRef|Annot|ExtGState|Pattern|Group|", "|" & typeName & "|") = 0 Then typeName = "other"
4216         typeName = "/Type /" & typeName
    End If
4218     regex.Pattern = "/Filter\s*\[?\s*/([A-Za-z0-9]+)"
4219     Set found = regex.Execute(dictionary)
4220     If found.Count = 0 Then
4221         filterName = "no /Filter"
    Else
4223         filterName = CStr(found(0).SubMatches(0))
4224         If InStr("|FlateDecode|ASCIIHexDecode|ASCII85Decode|LZWDecode|DCTDecode|", "|" & filterName & "|") = 0 Then filterName = "other"
4225         filterName = "/Filter /" & filterName
    End If
4227     PdfClass = typeName & " " & filterName
End Function

Private Function PdfSpot(ByVal data As String, ByVal pos As Long) As String
    ' Where a hit is, without the hit: its byte offset, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its /Type and /Filter;
    ' else the header, a cross-reference table or the trailer).
    Dim start As Long, dictionary As String, regex As Object, found As Object, last As Long, closeAt As Long, objectEnd As Long
4234     PdfSpot = IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "byte " & CStr(pos - 1) & " of " & CStr(Len(data))
4235     If Len(pdfSpotScope) > 0 Then Exit Function
4236     If PdfInStream(data, pos) Then
4237         start = InStrRev(Left$(data, pos), "stream" & vbLf)
4238         If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4239         If start = 0 Then
4240             PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
        Else
4242             dictionary = PdfDictionaryBefore(data, start)
4243             If Len(dictionary) = 0 Then
4244                 PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
            Else
4246                 PdfSpot = PdfSpot & ", in a stream, " & PdfClass(dictionary)
            End If
        End If
4249         Exit Function
    End If
4251     Set regex = CreateObject("VBScript.RegExp")
4252     regex.Global = True
4253     regex.Pattern = "\b\d+\s+\d+\s+obj\b"
4254     Set found = regex.Execute(Left$(data, pos))
4255     If found.Count = 0 Then
4256         PdfSpot = PdfSpot & ", before the first object (the header)"
4257         Exit Function
    End If
4259     last = found(found.Count - 1).FirstIndex + found(found.Count - 1).Length + 1
4260     closeAt = InStr(last, data, "endobj")
4261     If closeAt > 0 And closeAt < pos Then
4262         PdfSpot = PdfSpot & ", between objects (the cross-reference table or the trailer)"
4263         Exit Function
    End If
4265     objectEnd = last + 4096
4266     If closeAt > 0 And closeAt < objectEnd Then objectEnd = closeAt
4267     PdfSpot = PdfSpot & ", in an object, " & PdfClass(Mid$(data, last, objectEnd - last))
End Function

Private Function PdfKindRegion(ByVal data As String) As Long
    ' The 1-based position where the first name PdfKind finds in data ends: found by 768-byte window, then by halving the window (1 when none does or the data is over 256 KB).
    Dim start As Long, windowText As String, low As Long, high As Long, middle As Long
4273     PdfKindRegion = 1
4274     If Len(data) > 262144 Then Exit Function
4275     For start = 1 To Len(data) Step 512
4276         windowText = Mid$(data, start, 768)
4277         If Len(PdfKind(windowText)) > 0 Then
4278             low = 1
4279             high = Len(windowText)
4280             Do While low < high
4281                 middle = (low + high) \ 2
4282                 If Len(PdfKind(Left$(windowText, middle))) > 0 Then
4283                     high = middle
                Else
4285                     low = middle + 1
                End If
            Loop
4288             PdfKindRegion = start + low - 1
4289             Exit Function
        End If
    Next start
End Function

Private Sub PdfAddSpot(ByVal kind As String, ByVal data As String, ByVal pos As Long)
    ' Remember an unexplained ("elsewhere") hit: its kind and where it is. PdfLogSpots writes them once the decode helper has run, so each line says the helper's real status.
4296     pdfSpots = pdfSpots & kind & "|" & PdfSpot(data, pos) & vbLf
End Sub

Private Sub PdfLogSpots()
    Dim entry As Variant, cut As Long
4301     For Each entry In Split(pdfSpots, vbLf)
4302         If Len(CStr(entry)) > 0 Then
4303             cut = InStr(CStr(entry), "|")
4304             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus
        End If
    Next entry
4307     pdfSpots = ""
End Sub

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
4314     cleaned = data
4315     unsafe = False
4316     On Error GoTo PlanStopped
4317     pdfPhase = "string scan"
4318     Set regex = CreateObject("VBScript.RegExp")
4319     regex.Global = True
4320     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4321     Set streamSpans = regex.Execute(data)
4322     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
4323     Set found = regex.Execute(data)
4324     skipTo = 0
4325     For Each item In found
4326         If item.FirstIndex < skipTo Then GoTo StringDone
4327         value = CStr(item.SubMatches(2))
4328         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
4329         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
4331             literalLimit = Len(data)
4332             inRaw = False
4333             Do While streamAt < streamSpans.Count
4334                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
4335                 streamAt = streamAt + 1
            Loop
4337             If streamAt < streamSpans.Count Then
4338                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
4340             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
4341             If literalEnd = 0 Then
4342                 If inRaw Then
4343                     skipTo = literalLimit
4344                     GoTo StringDone
                End If
4346                 If Len(notes) > 0 Then notes = notes & "; "
4347                 kind = PdfKind(data)
4348                 If Len(kind) = 0 Then kind = "an unknown name kind"
4349                 notes = notes & "elsewhere held " & kind
4350                 PdfAddSpot kind, data, pos
4351                 unsafe = True
4352                 Exit For
            End If
4354             value = Mid$(data, pos, literalEnd - pos + 1)
4355             skipTo = literalEnd
        End If
4357         kind = PdfKind(PdfDecoded(value))
4358         If Len(kind) > 0 Then
4359             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
4360             where = "/" & keyName
4361             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
4362             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
4363             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
4364             If Len(notes) > 0 Then notes = notes & "; "
4365             notes = notes & where & " held " & kind
4366             If where = "elsewhere" Then PdfAddSpot kind, data, pos
4367             If where <> "inside a content stream" And where <> "elsewhere" Then
4368                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
4369                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
4370                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
4375     pdfPhase = "xmp scan"
4376     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
4377     Set packets = regex.Execute(data)
4378     For Each packet In packets
4379         regex.Pattern = "<[^>]*>|[^<]+"
4380         Set nodes = regex.Execute(packet.Value)
4381         field = "elsewhere"
4382         Set fieldStack = New Collection
4383         For Each node In nodes
4384             value = node.Value
4385             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
4386             If invalidReference Then
4387                 If Len(notes) > 0 Then notes = notes & "; "
4388                 notes = notes & "elsewhere held an unknown name kind"
4389                 PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1
4390                 unsafe = True
            End If
4392             If Left$(value, 1) = "<" Then
4393                 If Len(decodedKind) > 0 Then
4394                     If Len(notes) > 0 Then notes = notes & "; "
4395                     notes = notes & "elsewhere held " & decodedKind
4396                     PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1
4397                     unsafe = True
                End If
4399                 If Left$(value, 2) = "</" Then
4400                     field = "elsewhere"
4401                     If fieldStack.Count > 0 Then
4402                         field = CStr(fieldStack(fieldStack.Count))
4403                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
4406                     fieldStack.Add field
4407                     allowed = False
4408                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
4409                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
4410                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
4412                     If Not allowed Then
4413                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
4414                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
4418                 kind = decodedKind
4419                 If Len(kind) > 0 Then
4420                     pos = packet.FirstIndex + node.FirstIndex + 1
4421                     where = field
4422                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
4423                     If Len(notes) > 0 Then notes = notes & "; "
4424                     notes = notes & where & " held " & kind
4425                     If where = "elsewhere" Then PdfAddSpot kind, data, pos
4426                     If where = "elsewhere" Or where = "inside a content stream" Then
4427                         unsafe = True
                    Else
4429                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
4435     pdfPhase = "stream scan"
4436     outside = cleaned
4437     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4438     For Each item In regex.Execute(cleaned)
4439         kind = PdfKind(item.Value)
4440         If Len(kind) > 0 Then
4441             If Len(notes) > 0 Then notes = notes & "; "
4442             notes = notes & "inside a content stream held " & kind
4443             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
4444                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
4446                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
4448             unsafe = True
        End If
4450         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
4452     pdfPhase = "outside scan"
4453     kind = PdfKind(outside)
4454     If Len(kind) > 0 Then
4455         If Len(notes) > 0 Then notes = notes & "; "
4456         notes = notes & "elsewhere held " & kind
4457         PdfAddSpot kind, data, PdfKindRegion(outside)
4458         unsafe = True
    End If
4460     PdfPlan = notes
4461     Exit Function
PlanStopped:
    ' The check itself stopped (an error in the step named by pdfPhase): an unexplained hit, held, and the caller still runs the decode helper.
4464     pdfFailure = "the " & pdfPhase & " step stopped with error " & CStr(Err.Number) & " at line " & CStr(Erl) & " (" & CleanError(Err.Description) & ")"
4465     Err.Clear
4466     unsafe = True
4467     If Len(notes) > 0 Then notes = notes & "; "
4468     notes = notes & "elsewhere held an unknown name kind"
4469     pdfSpots = pdfSpots & "an unknown name kind|" & IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "the " & pdfPhase & " step stopped with error" & vbLf
4470     Resume PlanDone
PlanDone:
4472     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
4477     Set stream = CreateObject("ADODB.Stream")
4478     stream.Type = 2
4479     stream.Charset = "iso-8859-1"
4480     stream.Open
4481     stream.WriteText data
4482     stream.SaveToFile path, 2
4483     stream.Close
End Sub

Private Function ZlibPow2(ByVal n As Long) As Long
4487     ZlibPow2 = CLng(2 ^ n)
End Function

Private Function ZlibBits(ByVal need As Long) As Long
    ' The next need bits of the deflate stream, least significant first (the same reading as zlib's puff.c).
    Dim value As Long
4493     value = zlibBitBuf
4494     Do While zlibBitCnt < need
4495         If zlibPos > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4496         value = value Or (CLng(zlibIn(zlibPos)) * ZlibPow2(zlibBitCnt))
4497         zlibPos = zlibPos + 1
4498         zlibBitCnt = zlibBitCnt + 8
    Loop
4500     zlibBitBuf = value \ ZlibPow2(need)
4501     zlibBitCnt = zlibBitCnt - need
4502     ZlibBits = value And (ZlibPow2(need) - 1)
End Function

Private Sub ZlibPut(ByVal b As Long)
4506     If zlibOutLen >= zlibLimit Then Err.Raise 5, , "inflate: size"
4507     If zlibOutLen > UBound(zlibOut) Then ReDim Preserve zlibOut(0 To zlibOutLen * 2 + 1023)
4508     zlibOut(zlibOutLen) = CByte(b)
4509     zlibOutLen = zlibOutLen + 1
End Sub

Private Function ZlibBuild(ByRef count() As Long, ByRef symbol() As Long, ByVal start As Long, ByVal n As Long) As Long
    ' A canonical Huffman code from the lengths zlibLens(start ...): count per length, symbols in order. Returns the unused code space (0 = complete).
    Dim offs(0 To 15) As Long, i As Long, slack As Long
4515     For i = 0 To 15
4516         count(i) = 0
    Next i
4518     For i = 0 To n - 1
4519         count(zlibLens(start + i)) = count(zlibLens(start + i)) + 1
    Next i
4521     slack = 1
4522     For i = 1 To 15
4523         slack = slack * 2 - count(i)
4524         If slack < 0 Then Err.Raise 5, , "inflate: over-subscribed code"
    Next i
4526     offs(1) = 0
4527     For i = 1 To 14
4528         offs(i + 1) = offs(i) + count(i)
    Next i
4530     For i = 0 To n - 1
4531         If zlibLens(start + i) <> 0 Then
4532             symbol(offs(zlibLens(start + i))) = i
4533             offs(zlibLens(start + i)) = offs(zlibLens(start + i)) + 1
        End If
    Next i
4536     ZlibBuild = slack
End Function

Private Function ZlibDecode(ByRef count() As Long, ByRef symbol() As Long) As Long
    Dim code As Long, first As Long, idx As Long, length As Long, cnt As Long
4541     For length = 1 To 15
4542         code = code Or ZlibBits(1)
4543         cnt = count(length)
4544         If code - cnt < first Then
4545             ZlibDecode = symbol(idx + (code - first))
4546             Exit Function
        End If
4548         idx = idx + cnt
4549         first = (first + cnt) * 2
4550         code = code * 2
    Next length
4552     Err.Raise 5, , "inflate: bad code"
End Function

Private Sub ZlibCodes()
    Dim sym As Long, length As Long, dist As Long, k As Long
    Dim lenBase As Variant, lenExtra As Variant, distBase As Variant, distExtra As Variant
4558     lenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
4559     lenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
4560     distBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
4561     distExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
4562     Do
4563         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4564         If sym < 256 Then
4565             ZlibPut sym
        ElseIf sym = 256 Then
4567             Exit Do
        Else
4569             sym = sym - 257
4570             If sym >= 29 Then Err.Raise 5, , "inflate: bad length symbol"
4571             length = CLng(lenBase(sym)) + ZlibBits(CLng(lenExtra(sym)))
4572             sym = ZlibDecode(zlibDistCount, zlibDistSym)
4573             If sym >= 30 Then Err.Raise 5, , "inflate: bad distance symbol"
4574             dist = CLng(distBase(sym)) + ZlibBits(CLng(distExtra(sym)))
4575             If dist > zlibOutLen Then Err.Raise 5, , "inflate: distance too far back"
4576             For k = 1 To length
4577                 ZlibPut zlibOut(zlibOutLen - dist)
            Next k
        End If
    Loop
End Sub

Private Sub ZlibStored()
    Dim length As Long, k As Long
4585     zlibBitBuf = 0
4586     zlibBitCnt = 0
4587     If zlibPos + 3 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4588     length = CLng(zlibIn(zlibPos)) + CLng(zlibIn(zlibPos + 1)) * 256&
4589     If (length Xor (CLng(zlibIn(zlibPos + 2)) + CLng(zlibIn(zlibPos + 3)) * 256&)) <> 65535 Then Err.Raise 5, , "inflate: stored block length"
4590     zlibPos = zlibPos + 4
4591     If zlibPos + length - 1 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4592     For k = 1 To length
4593         ZlibPut zlibIn(zlibPos)
4594         zlibPos = zlibPos + 1
    Next k
End Sub

Private Sub ZlibFixed()
    Dim sym As Long
4600     For sym = 0 To 143
4601         zlibLens(sym) = 8
    Next sym
4603     For sym = 144 To 255
4604         zlibLens(sym) = 9
    Next sym
4606     For sym = 256 To 279
4607         zlibLens(sym) = 7
    Next sym
4609     For sym = 280 To 287
4610         zlibLens(sym) = 8
    Next sym
4612     ZlibBuild zlibLenCount, zlibLenSym, 0, 288
4613     For sym = 0 To 29
4614         zlibLens(sym) = 5
    Next sym
4616     ZlibBuild zlibDistCount, zlibDistSym, 0, 30
4617     ZlibCodes
End Sub

Private Sub ZlibDynamic()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, rep As Long, prev As Long, slack As Long, order As Variant
4622     order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
4623     nlen = ZlibBits(5) + 257
4624     ndist = ZlibBits(5) + 1
4625     ncode = ZlibBits(4) + 4
4626     If nlen > 286 Or ndist > 30 Then Err.Raise 5, , "inflate: too many codes"
4627     For idx = 0 To 18
4628         zlibLens(idx) = 0
    Next idx
4630     For idx = 0 To ncode - 1
4631         zlibLens(CLng(order(idx))) = ZlibBits(3)
    Next idx
4633     If ZlibBuild(zlibLenCount, zlibLenSym, 0, 19) <> 0 Then Err.Raise 5, , "inflate: incomplete code-length code"
4634     idx = 0
4635     Do While idx < nlen + ndist
4636         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4637         If sym < 16 Then
4638             zlibLens(idx) = sym
4639             idx = idx + 1
        Else
4641             prev = 0
4642             If sym = 16 Then
4643                 If idx = 0 Then Err.Raise 5, , "inflate: repeat with no previous length"
4644                 prev = zlibLens(idx - 1)
4645                 rep = 3 + ZlibBits(2)
            ElseIf sym = 17 Then
4647                 rep = 3 + ZlibBits(3)
            Else
4649                 rep = 11 + ZlibBits(7)
            End If
4651             If idx + rep > nlen + ndist Then Err.Raise 5, , "inflate: too many lengths"
4652             Do While rep > 0
4653                 zlibLens(idx) = prev
4654                 idx = idx + 1
4655                 rep = rep - 1
            Loop
        End If
    Loop
4659     If zlibLens(256) = 0 Then Err.Raise 5, , "inflate: no end-of-block code"
4660     slack = ZlibBuild(zlibLenCount, zlibLenSym, 0, nlen)
4661     If slack <> 0 And nlen <> zlibLenCount(0) + zlibLenCount(1) Then Err.Raise 5, , "inflate: incomplete literal code"
4662     slack = ZlibBuild(zlibDistCount, zlibDistSym, nlen, ndist)
4663     If slack <> 0 And ndist <> zlibDistCount(0) + zlibDistCount(1) Then Err.Raise 5, , "inflate: incomplete distance code"
4664     ZlibCodes
End Sub

Private Sub ZlibInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long)
    ' Raw deflate from zlibIn(first .. last) into zlibOut(0 .. zlibOutLen - 1); raises on bad data or more than limit bytes out.
    Dim finalBlock As Long, kind As Long
4670     zlibPos = first
4671     zlibEnd = last
4672     zlibBitBuf = 0
4673     zlibBitCnt = 0
4674     zlibOutLen = 0
4675     zlibLimit = limit
4676     ReDim zlibOut(0 To 4095)
4677     Do
4678         finalBlock = ZlibBits(1)
4679         kind = ZlibBits(2)
4680         Select Case kind
            Case 0
4682                 ZlibStored
            Case 1
4684                 ZlibFixed
            Case 2
4686                 ZlibDynamic
            Case Else
4688                 Err.Raise 5, , "inflate: bad block type"
        End Select
    Loop While finalBlock = 0
End Sub

Private Function ZlibAdlerMatches(ByVal at As Long) As Boolean
    ' True when the Adler-32 of zlibOut equals the four big-endian bytes at zlibIn(at ...).
    Dim a As Long, b As Long, i As Long
4696     a = 1
4697     b = 0
4698     For i = 0 To zlibOutLen - 1
4699         a = (a + zlibOut(i)) Mod 65521
4700         b = (b + a) Mod 65521
    Next i
4702     ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))
End Function

' ---------------------------------------------------------------- personal paths inside saved SolidWorks files
' SolidWorks stamps its Windows TEMP folder and other paths into each native file, mostly in compressed parts. NativeFileReason reads a
' saved .sld* file, inflates every block frame, wrapped member and zlib stream it finds (streams inside streams too) and searches raw and
' inflated bytes, ASCII and UTF-16LE, for a Users\<name> folder that is not a shared one, and for OneDrive. "" is a PASS. A block that does
' not inflate, or a file in which nothing does, fails: this check never passes what it could not read. Same rules as the Python twin.
Private Function NativeUnit(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Long
    ' The character at a byte offset (wide 1: a byte, wide 2: a UTF-16LE unit), ASCII letters lower-cased; -1 past the end.
    Dim code As Long
4713     code = -1
4714     If at >= 0 And at + wide <= length Then
4715         code = data(at)
4716         If wide = 2 Then code = code + 256& * data(at + 1)
4717         If code >= 65 And code <= 90 Then code = code + 32
    End If
4719     NativeUnit = code
End Function

Private Function NativeWord(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal word As String) As Boolean
    Dim k As Long
4724     For k = 1 To Len(word)
4725         If NativeUnit(data, length, at + (k - 1) * wide, wide) <> AscW(Mid$(word, k, 1)) Then Exit Function
    Next k
4727     NativeWord = True
End Function

Private Function NativeSlash(ByVal code As Long) As Boolean
4731     NativeSlash = (code = 47 Or code = 92)
End Function

Private Function NativePersonalName(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Boolean
    ' at: just past "Users". True when a separator and then a folder name that is nobody's shared folder follow.
    Dim code As Long, folderName As String, ended As Boolean
4737     If Not NativeSlash(NativeUnit(data, length, at, wide)) Then Exit Function
4738     Do While NativeSlash(NativeUnit(data, length, at, wide))
4739         at = at + wide
    Loop
4741     Do While Len(folderName) < 64 And Not ended
4742         code = NativeUnit(data, length, at, wide)
4743         Select Case code
            Case -1, 0, 9, 10, 13, 34, 42, 47, 58, 60, 62, 63, 92, 124
4745                 ended = True
            Case Else
4747                 If code > 32767 Then code = code - 65536
4748                 folderName = folderName & ChrW$(code)
4749                 at = at + wide
        End Select
    Loop
4752     Do While Len(folderName) > 0
4753         If Right$(folderName, 1) <> " " And Right$(folderName, 1) <> "." Then Exit Do
4754         folderName = Left$(folderName, Len(folderName) - 1)
    Loop
4756     If Len(folderName) > 0 Then NativePersonalName = (folderName <> "public" And folderName <> "default" And folderName <> "all users" And folderName <> "shared")
End Function

Private Sub NativeFound(ByRef keys As String, ByVal key As String)
4760     If InStr(keys, "|" & key & "|") = 0 Then keys = keys & "|" & key & "|"
End Sub

Private Sub NativeOnce(ByRef list As String, ByVal item As String)
    ' Adds item to a list whose items each stand between two line feeds.
4765     If Len(list) = 0 Then list = vbLf
4766     If InStr(list, vbLf & item & vbLf) = 0 Then list = list & item & vbLf
End Sub

Private Function NativeListed(ByVal list As String, ByVal separator As String) As String
    ' The first 5 items of the list, and how many more there are.
    Dim items As Variant, i As Long, result As String
4772     If Len(list) < 3 Then Exit Function
4773     items = Split(Mid$(list, 2, Len(list) - 2), vbLf)
4774     For i = 0 To UBound(items)
4775         If i < 5 Then result = result & IIf(i > 0, separator, "") & items(i)
    Next i
4777     If UBound(items) >= 5 Then result = result & " (and " & CStr(UBound(items) + 1 - 5) & " more)"
4778     NativeListed = result
End Function

Private Function NativeMasked(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As String
    ' The path around a Users folder with every name in it masked: only its depth stays visible. at: the separator before "Users".
    Dim drive As Long, code As Long, i As Long, inside As Boolean, result As String
4784     drive = NativeUnit(data, length, at - 2 * wide, wide)
4785     result = "...\Users"
4786     If NativeUnit(data, length, at - wide, wide) = 58 And drive >= 97 And drive <= 122 Then result = Chr$(drive - 32) & ":\Users"
4787     at = at + 6 * wide
4788     For i = 1 To 260
4789         code = NativeUnit(data, length, at, wide)
4790         Select Case code
            Case 47, 92
4792                 inside = False
            Case -1 To 31, 34, 42, 58, 60, 62, 63, 124
4794                 Exit For
            Case Else
4796                 If Not inside Then result = result & "\*****"
4797                 inside = True
        End Select
4799         at = at + wide
    Next i
4801     NativeMasked = result
End Function

Private Sub NativeRules(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByRef places As String, ByVal label As String)
    Dim i As Long, wide As Long
4806     For i = 0 To length - 1
4807         Select Case data(i)
            Case 111, 79
4809                 For wide = 1 To 2
4810                     If NativeWord(data, length, i, wide, "onedrive") Then
4811                         NativeFound keys, "onedrive"
4812                         NativeOnce places, label & ": ...OneDrive..."
                    End If
                Next wide
            Case 47, 92
4816                 For wide = 1 To 2
4817                     If NativeSlash(NativeUnit(data, length, i, wide)) Then
4818                         If NativeWord(data, length, i + wide, wide, "users") Then
4819                             If NativePersonalName(data, length, i + 6 * wide, wide) Then
4820                                 NativeFound keys, "users"
4821                                 NativeOnce places, label & ": " & NativeMasked(data, length, i, wide)
                            End If
                        End If
                    End If
                Next wide
        End Select
    Next i
End Sub

Private Function NativeU32(ByRef data() As Byte, ByVal at As Long) As Double
4831     NativeU32 = data(at) + 256# * data(at + 1) + 65536# * data(at + 2) + 16777216# * data(at + 3)
End Function

Private Function NativeInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long, ByVal wrapped As Boolean) As Boolean
    ' A complete raw deflate (or, wrapped, zlib with its checksum) stream at zlibIn(first .. last): True leaves it in zlibOut.
4836     On Error GoTo Failed
4837     If wrapped Then
4838         If last - first < 6 Then Exit Function
4839         If (zlibIn(first) And 15) <> 8 Or (zlibIn(first) \ 16) > 7 Or ((zlibIn(first) * 256& + zlibIn(first + 1)) Mod 31) <> 0 Or (zlibIn(first + 1) And 32) <> 0 Then Exit Function
4840         ZlibInflate first + 2, last, limit
4841         If zlibPos + 3 > last Then Exit Function
4842         NativeInflate = ZlibAdlerMatches(zlibPos)
    Else
4844         ZlibInflate first, last, limit
4845         NativeInflate = True
    End If
4847     Exit Function
Failed:
4849     Err.Clear
4850     NativeInflate = False
End Function

Private Sub NativeKeep(ByVal depth As Long, ByVal label As String, ByVal holes As Collection, ByVal first As Long, ByVal after As Long)
    ' zlibOut goes on the queue. Its compressed bytes, first up to after, are a hole for the user-name search: it reads them inflated only.
    Dim kept() As Byte
4856     If zlibOutLen = 0 Then
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4859         nativeQueue.Add Empty
    Else
4861         ReDim Preserve zlibOut(0 To zlibOutLen - 1)
4862         kept = zlibOut
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4865         nativeQueue.Add kept
    End If
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4869     nativeDepths.Add depth
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4872     nativeLabels.Add label
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4875     holes.Add first
    stepLabel = currentIdentity & ": NativeKeep Add"
    BudgetCheck
4878     holes.Add after
End Sub

Private Function NativeFrameName(ByRef data() As Byte, ByVal first As Long, ByVal size As Long) As Boolean
    ' A block's stored name with its nibbles swapped back is printable ASCII: the frame is a real one.
    Dim i As Long, code As Long
4884     If size = 0 Then Exit Function
4885     For i = first To first + size - 1
4886         code = ((data(i) And 15) * 16) Or (data(i) \ 16)
4887         If code < 32 Or code >= 127 Then Exit Function
    Next i
4889     NativeFrameName = True
End Function

Private Function NativeLabel(ByVal parent As String, ByRef data() As Byte, ByVal first As Long, ByVal size As Long) As String
    ' What a compressed part is called in a message: the outermost named block it is in, in plain characters.
    Dim i As Long, code As Long, result As String
4895     If parent <> "the file itself" And parent <> "an unnamed compressed part" Then NativeLabel = parent: Exit Function
4896     If Not NativeFrameName(data, first, size) Then NativeLabel = "an unnamed compressed part": Exit Function
4897     For i = first To first + IIf(size > 60, 60, size) - 1
4898         code = ((data(i) And 15) * 16) Or (data(i) \ 16)
4899         Select Case code
            Case 48 To 57, 65 To 90, 97 To 122, 32, 95, 45, 46, 47, 43
4901                 result = result & Chr$(code)
            Case Else
4903                 result = result & "?"
        End Select
    Next i
4906     NativeLabel = result
End Function

Private Sub NativeStreams(ByRef data() As Byte, ByVal length As Long, ByRef keys As String, ByVal holes As Collection, ByVal label As String, ByVal depth As Long)
    ' Every compressed part of data goes on the queue, one level deeper.
4911     Const CAP As Long = 67108864
    Dim i As Long, skipTo As Long, packed As Double, plain As Double, named As Double, start As Long, good As Boolean, cell As Boolean, entry As Boolean
4913     zlibIn = data
4914     For i = 0 To length - 6
4915         If data(i) = &H14 And i >= skipTo And i + 26 <= length Then
4916             If data(i + 1) = 0 And data(i + 2) = 6 And data(i + 3) = 0 And data(i + 4) = 8 And data(i + 5) = 0 Then
4917                 packed = NativeU32(data, i + 14)
4918                 plain = NativeU32(data, i + 18)
4919                 named = NativeU32(data, i + 22)
4920                 If packed > 0 And named < 1000 And plain <= CAP And i + 26 + named + packed <= length Then
4921                     start = i + 26 + CLng(named)
4922                     good = NativeInflate(start, start + CLng(packed) - 1, CLng(plain), False)
4923                     If good Then good = (zlibOutLen = plain)
4924                     If good Then
4925                         skipTo = start + CLng(packed)
4926                         NativeKeep depth + 1, NativeLabel(label, data, i + 26, CLng(named)), holes, start, skipTo
                    Else
                        ' A cache cell (+10 is twice +18, +14 half of it) and a directory entry (zeros at +10 and +18) share the marker.
4929                         cell = (plain > 0 And NativeU32(data, i + 10) = 2 * plain And packed = Int(plain / 2))
4930                         entry = (NativeU32(data, i + 10) = 0 And plain = 0)
4931                         If Not cell And Not entry Then
4932                             If NativeFrameName(data, i + 26, CLng(named)) Then NativeFound keys, "unreadable"
                        End If
                    End If
                End If
            End If
        ElseIf data(i) = &H23 And i + 24 <= length Then
4938             If data(i + 1) = &H1D And data(i + 2) = &HD5 And data(i + 3) = &H71 And data(i + 4) = &HDA And data(i + 5) = &H81 Then
4939                 If data(i + 6) = &H48 And data(i + 7) = &HA2 And data(i + 8) = &HA8 And data(i + 9) = &H58 And data(i + 10) = &H98 Then
4940                     If data(i + 11) = &HB2 And data(i + 12) = &H1B And data(i + 13) = &H89 And data(i + 14) = &HEF And data(i + 15) = &H99 Then
4941                         plain = NativeU32(data, i + 16)
4942                         packed = NativeU32(data, i + 20)
4943                         If packed > 0 And packed <= length - i - 24 And plain > 0 And plain <= CAP Then
4944                             If NativeInflate(i + 24, i + 23 + CLng(packed), CLng(plain), True) Then
4945                                 If zlibOutLen = plain Then NativeKeep depth + 1, NativeLabel(label, data, 0, 0), holes, i + 24, i + 24 + CLng(packed)
                            End If
                        End If
                    End If
                End If
            End If
        End If
4952         If data(i) = &H78 And i < length - 6 Then
4953             Select Case data(i + 1)
                Case &H1, &H5E, &H9C, &HDA
4955                     If NativeInflate(i, length - 1, CAP, True) Then
4956                         If zlibOutLen > 0 Then NativeKeep depth + 1, NativeLabel(label, data, 0, 0), holes, i, zlibPos + 4
                    End If
            End Select
        End If
    Next i
End Sub

Private Function NativeReasonText(ByVal keys As String) As String
    Dim result As String
4965     If InStr(keys, "|read|") > 0 Then result = result & "; the file could not be read"
4966     If InStr(keys, "|old|") > 0 Then result = result & "; an old file container this check cannot read"
4967     If InStr(keys, "|users|") > 0 Then result = result & "; a personal folder path (a Users\<name> folder)"
4968     If InStr(keys, "|onedrive|") > 0 Then result = result & "; a OneDrive folder path"
4969     If InStr(keys, "|unreadable|") > 0 Then result = result & "; a compressed part this check could not read"
4970     If InStr(keys, "|nostream|") > 0 Then result = result & "; no compressed part this check can read (an unknown file format)"
4971     If Len(result) > 0 Then result = Mid$(result, 3)
4972     NativeReasonText = result
End Function

' ---- The user name: a second check with its own result. Only a whole field counts, never a name inside a text or in chance bytes.
Private Function NativeChar(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByRef size As Long) As Long
    ' The character at a byte offset, UTF-8 (wide 1) or UTF-16LE (wide 2), and its size in bytes. -1 past the end, U+FFFD for bytes that are none.
    Dim code As Long, more As Long, i As Long
4979     size = wide
4980     NativeChar = -1
4981     If at < 0 Or at + wide > length Then Exit Function
4982     code = data(at)
4983     If wide = 2 Then
4984         code = code + 256& * data(at + 1)
4985         If code >= &HD800& And code <= &HDFFF& Then
4986             NativeChar = &HFFFD&
4987             If code > &HDBFF& Or at + 4 > length Then Exit Function
4988             more = data(at + 2) + 256& * data(at + 3)
4989             If more < &HDC00& Or more > &HDFFF& Then Exit Function
4990             size = 4
4991             code = &H10000 + (code - &HD800&) * 1024 + more - &HDC00&
        End If
    ElseIf code > 127 Then
4994         NativeChar = &HFFFD&
4995         If code < &HC2 Or code > &HF4 Then Exit Function
4996         more = 1 - (code >= &HE0) - (code >= &HF0)
4997         If at + more >= length Then Exit Function
4998         code = code And IIf(more = 1, 31, IIf(more = 2, 15, 7))
4999         For i = 1 To more
5000             If (data(at + i) And &HC0) <> &H80 Then Exit Function
5001             code = code * 64 + (data(at + i) And 63)
        Next i
5003         size = more + 1
    End If
5005     NativeChar = code
End Function

Private Function NativeChr(ByVal code As Long) As String
5009     If code > 65535 Then
5010         NativeChr = NativeChr(&HD800& + (code - &H10000) \ 1024) & NativeChr(&HDC00& + (code - &H10000) Mod 1024)
    ElseIf code > 32767 Then
5012         NativeChr = ChrW$(code - 65536)
    Else
5014         NativeChr = ChrW$(code)
    End If
End Function

Private Function NativeFold(ByVal code As Long) As Long
    ' A character in lower case.
5020     If code >= 128 And code <= 65535 Then
5021         code = AscW(LCase$(NativeChr(code))) And 65535
    ElseIf code >= 65 And code <= 90 Then
5023         code = code + 32
    End If
5025     NativeFold = code
End Function

Private Function NativeFolded(ByVal text As String) As String
    Dim i As Long, result As String
5030     For i = 1 To Len(text)
5031         result = result & NativeChr(NativeFold(AscW(Mid$(text, i, 1)) And 65535))
    Next i
5033     NativeFolded = result
End Function

Private Function NativeBlank(ByVal code As Long) As Boolean
    ' XML white space.
5038     NativeBlank = (code = 9 Or code = 10 Or code = 13 Or code = 32)
End Function

Private Function NativeTrim(ByVal text As String) As String
5042     Do While Len(text) > 0
5043         If Not NativeBlank(AscW(text)) Then Exit Do
5044         text = Mid$(text, 2)
    Loop
5046     Do While Len(text) > 0
5047         If Not NativeBlank(AscW(Right$(text, 1))) Then Exit Do
5048         text = Left$(text, Len(text) - 1)
    Loop
5050     NativeTrim = text
End Function

Private Function NativeSlice(ByRef data() As Byte, ByVal at As Long, ByVal after As Long, ByVal wide As Long, ByVal limit As Long) As String
    ' Up to limit characters from at, before after, stopped by a control character.
    Dim code As Long, size As Long, i As Long, result As String
5056     For i = 1 To limit
5057         code = NativeChar(data, after, at, wide, size)
5058         If code < 9 Then Exit For
5059         result = result & NativeChr(code)
5060         at = at + size
    Next i
5062     NativeSlice = result
End Function

Private Function NativeAttribute(ByVal tag As String, ByVal word As String) As String
    ' The quoted value behind word= in the text of an XML tag, or "".
    Dim at As Long, rest As String, mark As String, finish As Long
5068     at = InStr(1, LCase$(tag), word)
5069     Do While at > 0
5070         rest = NativeTrim(Mid$(tag, at + Len(word)))
5071         If Left$(rest, 1) = "=" Then
5072             rest = NativeTrim(Mid$(rest, 2))
5073             mark = Left$(rest, 1)
5074             If mark = """" Or mark = "'" Then
5075                 finish = InStr(2, rest, mark)
5076                 If finish > 0 Then NativeAttribute = Mid$(rest, 2, finish - 2): Exit Function
            End If
        End If
5079         at = InStr(at + 1, LCase$(tag), word)
    Loop
End Function

Private Function NativeStatedName(ByRef data() As Byte, ByVal length As Long, ByVal start As Long, ByVal after As Long, ByVal wide As Long, ByVal word As String) As String
    ' The value that belongs to a "last saved by" word at start in XML: an attribute, the element's text, or the next element's.
    Dim at As Long, code As Long, inText As Boolean, rest As String, closings As Long, tag As String, finish As Long, found As String
5086     at = start - wide
5087     Do
5088         code = NativeUnit(data, length, at, wide)
5089         If code = 60 Then Exit Do
5090         If code < 9 Or start - at > 400 * wide Then Exit Function
5091         If code = 62 Then inText = True
5092         at = at - wide
    Loop
5094     rest = NativeSlice(data, after, length, wide, 1024)
5095     If inText Then
5096         If Left$(rest, 2) <> "</" Then Exit Function
5097         closings = 1
    Else
5099         tag = NativeSlice(data, at + wide, start, wide, 400)
5100         finish = InStr(rest, ">")
5101         If Left$(tag, 1) = "/" Or finish = 0 Then Exit Function
5102         tag = tag & word & Left$(rest, finish - 1)
5103         found = NativeAttribute(tag, word)
5104         If Len(found) = 0 Then found = NativeAttribute(tag, "value")
5105         If Len(found) > 0 Or Right$(tag, 1) = "/" Then NativeStatedName = found: Exit Function
5106         rest = Mid$(rest, finish + 1)
    End If
5108     Do While InStr(rest, "<") > 0
5109         found = NativeTrim(Left$(rest, InStr(rest, "<") - 1))
5110         If Len(found) > 0 Then NativeStatedName = found: Exit Function
5111         rest = Mid$(rest, InStr(rest, "<") + 1)
5112         If Left$(rest, 1) = "/" Then
5113             closings = closings - 1
5114             If closings < 0 Then Exit Function
        End If
5116         If InStr(rest, ">") = 0 Then Exit Function
5117         rest = Mid$(rest, InStr(rest, ">") + 1)
    Loop
End Function

Private Sub NativeAddForm(ByVal folded As String, ByVal own As Boolean)
    Dim n As Long, i As Long, code As Long, more As Long
5123     For n = 0 To nativeForms - 1
5124         If nativeForm(n) = folded Then Exit For
    Next n
5126     If n = nativeForms Then
5127         If n > UBound(nativeForm) Or Len(folded) > 768 Then Exit Sub
5128         nativeForm(n) = folded
5129         nativeOwn(n) = False
5130         nativeStated(n) = False
5131         nativeCodes(n) = 0
5132         i = 1
5133         Do While i <= Len(folded)
5134             code = AscW(Mid$(folded, i, 1)) And 65535
5135             If code >= &HD800& And code <= &HDBFF& And i < Len(folded) Then
5136                 more = AscW(Mid$(folded, i + 1, 1)) And 65535
5137                 code = &H10000 + (code - &HD800&) * 1024 + more - &HDC00&
5138                 i = i + 1
            End If
5140             nativeCode(n, nativeCodes(n)) = code
5141             nativeCodes(n) = nativeCodes(n) + 1
5142             i = i + 1
        Loop
5144         nativeForms = n + 1
    End If
5146     If own Then nativeOwn(n) = True Else nativeStated(n) = True
End Sub

Private Sub NativeAddName(ByVal text As String, ByVal own As Boolean)
    ' Adds a name to look for in each way XML can spell it. A neutral or impossible name is left out.
    Dim plain As String, folded As String, escaped As String, i As Long, code As Long
5152     text = NativeTrim(text)
5153     plain = Replace(Replace(Replace(Replace(Replace(text, "&lt;", "<"), "&gt;", ">"), "&quot;", """"), "&apos;", "'"), "&amp;", "&")
5154     folded = NativeFolded(plain)
5155     If Len(plain) = 0 Or Len(plain) > 128 Then Exit Sub
    ' A stated "SW-..." is the next property's name, not a person's.
5157     If Not own And Left$(folded, 3) = "sw-" Then Exit Sub
5158     If InStr("|user|admin|administrator|owner|public|default|fixture builder|builder|test|cad|solidworks|", "|" & folded & "|") > 0 Then Exit Sub
5159     For i = 1 To Len(plain)
5160         code = AscW(Mid$(plain, i, 1)) And 65535
5161         If code < 32 Or code = &HFFFD& Then Exit Sub
    Next i
5163     escaped = Replace(Replace(Replace(plain, "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
5164     NativeAddForm folded, own
5165     NativeAddForm NativeFolded(text), own
5166     NativeAddForm NativeFolded(escaped), own
5167     NativeAddForm NativeFolded(Replace(escaped, "'", "&apos;")), own
End Sub

Private Sub NativeStatedNames(ByRef data() As Byte, ByVal length As Long)
    ' Adds the names these bytes state in lastModifiedBy and SW-Last Saved By.
    Dim i As Long, wide As Long, word As Variant
5173     For i = 0 To length - 1
5174         Select Case data(i)
            Case 76, 108, 83, 115
5176                 For wide = 1 To 2
5177                     For Each word In Array("lastmodifiedby", "sw-last saved by", "sw-last_saved_by", "sw-lastsavedby")
5178                         If NativeWord(data, length, i, wide, CStr(word)) Then NativeAddName NativeStatedName(data, length, i, i + Len(word) * wide, wide, CStr(word)), False
                    Next word
                Next wide
        End Select
    Next i
End Sub

Private Function NativeSpace(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal direction As Long) As Long
    ' The first offset from at, in a direction, that is not XML white space.
5187     Do While NativeBlank(NativeUnit(data, length, at, wide))
5188         at = at + direction * wide
    Loop
5190     NativeSpace = at
End Function

Private Function NativeLetter(ByVal code As Long) As Boolean
    ' A character an XML name can end with.
5195     NativeLetter = ((code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or code = 45 Or code = 46 Or code = 95 Or code > 127)
End Function

Private Function NativeTagBefore(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long) As Boolean
    ' at: a ">". True when it ends an opening XML tag.
    Dim back As Long, code As Long
5201     For back = 1 To 399
5202         code = NativeUnit(data, length, at - back * wide, wide)
5203         If code = 60 Then
5204             If back > 1 Then NativeTagBefore = NativeLetter(NativeUnit(data, length, at - (back - 1) * wide, wide))
5205             Exit Function
        End If
5207         If code < 9 Or code = 62 Then Exit Function
    Next back
End Function

Private Function NativePlainLeft(ByRef data() As Byte, ByVal at As Long) As Boolean
    ' What ends at this offset is no chance: the start of the data, a zero byte or a length-prefixed ASCII string.
    Dim size As Long
5214     If at <= 0 Then NativePlainLeft = True: Exit Function
5215     If data(at - 1) = 0 Then NativePlainLeft = True: Exit Function
5216     For size = 1 To 64
5217         If at - size - 1 < 0 Then Exit Function
5218         If data(at - size) < 32 Or data(at - size) >= 127 Then Exit Function
5219         If size > 2 And data(at - size - 1) = size Then NativePlainLeft = True: Exit Function
    Next size
End Function

Private Function NativePlainRight(ByRef data() As Byte, ByVal length As Long, ByVal at As Long) As Boolean
    ' What begins at this offset is no chance: the end of the data, a zero byte or a length-prefixed string.
    Dim size As Long, i As Long
5226     If at >= length Then NativePlainRight = True: Exit Function
5227     size = data(at)
5228     If size = 0 Then NativePlainRight = True: Exit Function
5229     If size = 255 And at + 3 <= length Then
5230         NativePlainRight = (data(at + 1) = 254 And data(at + 2) = 255)
5231         Exit Function
    End If
5233     If size < 3 Or size > 64 Or at + 1 + size > length Then Exit Function
5234     For i = at + 1 To at + size
5235         If data(i) < 32 Or data(i) >= 127 Then Exit Function
    Next i
5237     NativePlainRight = True
End Function

Private Function NativeField(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal after As Long, ByVal wide As Long) As Boolean
    ' The text at .. after, which equals a name, is a whole field: an XML element or attribute value, or a length-prefixed string.
    Dim before As Long, behind As Long, quote As Long, size As Long, prefix As Variant, stated As Double, score As Long, near As Long, finish As Long, k As Long, fits As Boolean
5243     before = NativeSpace(data, length, at - wide, wide, -1)
5244     behind = NativeSpace(data, length, after, wide, 1)
5245     If NativeUnit(data, length, before, wide) = 62 And NativeUnit(data, length, behind, wide) = 60 And NativeUnit(data, length, behind + wide, wide) = 47 Then
5246         If NativeTagBefore(data, length, before, wide) Then NativeField = True: Exit Function
    End If
5248     quote = NativeUnit(data, length, at - wide, wide)
5249     If (quote = 34 Or quote = 39) And NativeUnit(data, length, after, wide) = quote Then
5250         before = NativeSpace(data, length, at - 2 * wide, wide, -1)
5251         If NativeUnit(data, length, before, wide) = 61 Then
5252             If NativeLetter(NativeUnit(data, length, NativeSpace(data, length, before - wide, wide, -1), wide)) Then NativeField = True: Exit Function
        End If
    End If
5255     size = (after - at) \ wide
5256     If wide = 2 And at >= 4 Then
5257         If data(at - 4) = 255 And data(at - 3) = 254 And data(at - 2) = 255 And data(at - 1) = size Then NativeField = True: Exit Function
    End If
5259     If size < 2 Then Exit Function
5260     For Each prefix In Array(4, 2, 1)
5261         If at >= prefix Then
5262             stated = 0
5263             For k = 1 To prefix
5264                 stated = stated * 256 + data(at - k)
            Next k
5266             score = 4 + 4 * prefix + (6 + wide) * size
5267             finish = after
5268             fits = (stated = size)
5269             If stated = size + 1 And NativeUnit(data, length, after, wide) = 0 Then
                ' The length counts the zero that ends the string.
5271                 fits = True
5272                 finish = after + wide
5273                 score = score + 8
            End If
5275             If fits Then
5276                 near = 0
5277                 If NativePlainLeft(data, at - prefix) Then near = near + 1
5278                 If NativePlainRight(data, length, finish) Then near = near + 1
                ' A one-byte length that is also a character of a text (a space, a line end) needs both neighbors.
5280                 If prefix = 1 And near < 2 And (stated > 31 Or stated = 9 Or stated = 10 Or stated = 13) Then score = 0
5281                 If score + 8 * near >= 36 Then NativeField = True: Exit Function
            End If
        End If
    Next prefix
End Function

Private Function NativeNameAt(ByRef data() As Byte, ByVal length As Long, ByVal at As Long, ByVal wide As Long, ByVal n As Long) As Long
    ' The offset behind name n when it stands at this offset, in any letter case; else -1.
    Dim k As Long, size As Long
5290     NativeNameAt = -1
5291     For k = 0 To nativeCodes(n) - 1
5292         If NativeFold(NativeChar(data, length, at, wide, size)) <> nativeCode(n, k) Then Exit Function
5293         at = at + size
    Next k
5295     NativeNameAt = at
End Function

Private Sub NativeNameSearch(ByRef data() As Byte, ByVal length As Long, ByVal holes As Collection, ByVal label As String)
    ' Whole fields that equal a name, in the bytes outside the compressed parts that inflated.
    Dim starts(0 To 255) As Boolean, n As Long, wide As Long, i As Long, after As Long, h As Long, hole() As Long, edge As Variant, sample As Variant, code As Long
5301     For n = 0 To nativeForms - 1
5302         For Each sample In Array(NativeChr(nativeCode(n, 0)), UCase$(NativeChr(nativeCode(n, 0))))
5303             code = AscW(CStr(sample)) And 65535
5304             starts(code And 255) = True
5305             If code < 128 Then
5306                 starts(code) = True
            ElseIf code < &H800 Then
5308                 starts(&HC0 Or (code \ 64)) = True
            ElseIf code >= &HD800& And code <= &HDFFF& Then
5310                 starts(&HF0 Or (nativeCode(n, 0) \ 262144)) = True
            Else
5312                 starts(&HE0 Or (code \ 4096)) = True
            End If
        Next sample
    Next n
    stepLabel = currentIdentity & ": NativeNameSearch Count"
    BudgetCheck
5318     ReDim hole(0 To holes.Count + 1)
5319     For Each edge In holes
5320         hole(h) = edge
5321         h = h + 1
    Next edge
5323     hole(h) = length
5324     hole(h + 1) = length
5325     h = 0
5326     Do While i < length
5327         Do While hole(h + 1) <= i
5328             h = h + 2
        Loop
5330         If i >= hole(h) Then
5331             i = hole(h + 1)
        Else
5333             If starts(data(i)) Then
5334                 For n = 0 To nativeForms - 1
5335                     For wide = 1 To 2
5336                         after = NativeNameAt(data, length, i, wide, n)
5337                         If after > 0 Then
5338                             If NativeField(data, length, i, after, wide) Then
5339                                 NativeOnce nativeHeldIn, label
5340                                 If nativeOwn(n) Then nativeHeldOwn = True
5341                                 If nativeStated(n) Then nativeHeldStated = True
                            End If
                        End If
                    Next wide
                Next n
            End If
5347             i = i + 1
        End If
    Loop
End Sub

Private Function NativeWordPart(ByVal character As String) As Boolean
    Dim code As Long
5354     If Len(character) = 0 Then Exit Function
5355     code = NativeFold(AscW(character) And 65535)
5356     NativeWordPart = ((code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Or code > 127)
End Function

Private Function NativeHideNames(ByVal text As String) As String
    ' text with every name of the last file in it, as a word of its own, masked.
    Dim n As Long, at As Long, before As String, size As Long
5362     For n = 0 To nativeForms - 1
5363         size = Len(nativeForm(n))
5364         at = InStr(1, NativeFolded(text), nativeForm(n))
5365         Do While at > 0
5366             before = ""
5367             If at > 1 Then before = Mid$(text, at - 1, 1)
5368             If NativeWordPart(before) Or NativeWordPart(Mid$(text, at + size, 1)) Then
5369                 at = at + 1
            Else
5371                 text = Left$(text, at - 1) & "*****" & Mid$(text, at + size)
5372                 at = at + 5
            End If
5374             at = InStr(at, NativeFolded(text), nativeForm(n))
        Loop
    Next n
5377     NativeHideNames = text
End Function

Private Function NativeHideList(ByVal list As String) As String
    Dim item As Variant, result As String
5382     If Len(list) < 3 Then Exit Function
5383     For Each item In Split(Mid$(list, 2, Len(list) - 2), vbLf)
5384         NativeOnce result, NativeHideNames(CStr(item))
    Next item
5386     NativeHideList = result
End Function

Private Function NativeFileReason(ByVal path As String, ByVal userName As String) As String
    ' Both checks of one saved file. The answer is the path check: "" for a PASS, else what the file holds and where, every name in a path
    ' masked. NativeNameText then says what the user-name check found.
    Dim data() As Byte, keys As String, size As Long, channel As Integer, holes As Collection, reason As String
    Dim at As Long, item As Variant, length As Long, depth As Long, streams As Long, label As String
5394     On Error GoTo Unread
5395     nativeKind = "unread"
5396     nativeHeldOwn = False
5397     nativeHeldStated = False
5398     nativeHeldIn = ""
5399     nativePlaces = ""
5400     nativeForms = 0
    ' Before the file is read: NativeHideNames then masks the name even when it cannot be.
5402     NativeAddName userName, True
5403     channel = FreeFile
5404     Open path For Binary Access Read As #channel
5405     size = LOF(channel)
5406     If size = 0 Then GoTo Unread
5407     ReDim data(0 To size - 1)
5408     Get #channel, 1, data
5409     Close #channel
5410     channel = 0
5411     If size >= 8 Then
5412         If data(0) = &HD0 And data(1) = &HCF And data(2) = &H11 And data(3) = &HE0 And data(4) = &HA1 And data(5) = &HB1 And data(6) = &H1A And data(7) = &HE1 Then NativeFound keys, "old"
    End If
5414     Set nativeQueue = New Collection
5415     Set nativeDepths = New Collection
5416     Set nativeLabels = New Collection
5417     Set nativeHoles = New Collection
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
5420     nativeQueue.Add data
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
5423     nativeDepths.Add 0
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
5426     nativeLabels.Add "the file itself"
5427     at = 1
    stepLabel = currentIdentity & ": NativeFileReason Count"
    BudgetCheck
5430     Do While at <= nativeQueue.Count
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5433         item = nativeQueue.Item(at)
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5436         depth = nativeDepths.Item(at)
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5439         label = nativeLabels.Item(at)
5440         Set holes = New Collection
5441         If Not IsEmpty(item) Then
5442             data = item
5443             length = UBound(data) + 1
5444             NativeRules data, length, keys, nativePlaces, label
5445             NativeStatedNames data, length
5446             If depth < 3 Then NativeStreams data, length, keys, holes, label, depth
        End If
    stepLabel = currentIdentity & ": NativeFileReason Add"
    BudgetCheck
5450         nativeHoles.Add holes
5451         at = at + 1
    Loop
    stepLabel = currentIdentity & ": NativeFileReason Count"
    BudgetCheck
5455     streams = nativeQueue.Count - 1
5456     If streams = 0 And InStr(keys, "|old|") = 0 Then NativeFound keys, "nostream"
    ' The names the file states are known only now: a second pass looks for them.
5458     If nativeForms > 0 Then
    stepLabel = currentIdentity & ": NativeFileReason Count"
    BudgetCheck
5461         For at = 1 To nativeQueue.Count
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5464             item = nativeQueue.Item(at)
5465             If Not IsEmpty(item) Then
5466                 data = item
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5469                 label = nativeLabels.Item(at)
    stepLabel = currentIdentity & ": NativeFileReason Item"
    BudgetCheck
5472                 Set holes = nativeHoles.Item(at)
5473                 NativeNameSearch data, UBound(data) + 1, holes, label
            End If
        Next at
    End If
5477     nativePlaces = NativeHideList(nativePlaces)
5478     nativeHeldIn = NativeHideList(nativeHeldIn)
5479     If Len(nativeHeldIn) > 0 Then
5480         nativeKind = "held"
    ElseIf InStr(keys, "|old|") + InStr(keys, "|unreadable|") + InStr(keys, "|nostream|") = 0 Then
5482         nativeKind = IIf(nativeForms > 0, "none", "nothing")
    End If
5484     reason = NativeReasonText(keys)
5485     If Len(nativePlaces) > 0 Then reason = reason & ". Found in " & NativeListed(nativePlaces, "; ")
5486     NativeFileReason = reason
5487     NativeForget
5488     Exit Function
Unread:
5490     On Error Resume Next
5491     If channel <> 0 Then Close #channel
5492     Err.Clear
5493     nativeKind = "unread"
5494     nativeHeldIn = ""
5495     NativeFileReason = NativeReasonText("|read|")
5496     NativeForget
End Function

Private Sub NativeForget()
    ' The file's bytes leave the memory.
5501     Set nativeQueue = Nothing
5502     Set nativeDepths = Nothing
5503     Set nativeLabels = Nothing
5504     Set nativeHoles = Nothing
5505     Erase zlibIn
5506     Erase zlibOut
End Sub

Private Function NativeTempPersonal(ByVal temp As String) As Boolean
    ' TEMP is under a person's folder or OneDrive: every file this SolidWorks saves would fail the scan.
    Dim data() As Byte, keys As String, places As String
5512     If Len(temp) = 0 Then Exit Function
5513     data = temp
5514     NativeRules data, UBound(data) + 1, keys, places, ""
5515     NativeTempPersonal = (Len(keys) > 0)
End Function

' ---------------------------------------------------------------- the builder's use of the scan
Private Function NativeSaved(ByVal path As String) As Boolean
    Dim ext As String
5521     ext = LCase$(Right$(path, 7))
5522     NativeSaved = (ext = ".sldprt" Or ext = ".sldasm" Or ext = ".slddrw")
End Function

Private Function NativeCheckedReason(ByVal path As String) As String
    ' A PASS is remembered per saved state of a file (path, size, time), with its user-name result. Anything else is scanned again.
    Dim key As String, reason As String, stamp As Object, kept As Variant
5528     If nativeSeen Is Nothing Then Set nativeSeen = CreateObject("Scripting.Dictionary")
5529     On Error Resume Next
    stepLabel = currentIdentity & ": NativeCheckedReason GetFile"
    BudgetCheck
5532     Set stamp = CreateObject("Scripting.FileSystemObject").GetFile(path)
    stepLabel = currentIdentity & ": NativeCheckedReason Size"
    BudgetCheck
5535     key = LCase$(path) & "|" & CStr(stamp.Size) & "|" & CStr(stamp.DateLastModified)
5536     If Err.Number <> 0 Then key = ""
5537     Err.Clear
5538     On Error GoTo 0
5539     If Len(key) > 0 Then
    stepLabel = currentIdentity & ": NativeCheckedReason Exists"
    BudgetCheck
5542         If nativeSeen.Exists(key) Then
5543             kept = Split(nativeSeen(key), vbTab)
5544             nativeKind = kept(0)
5545             nativeHeldOwn = (kept(1) = "1")
5546             nativeHeldStated = (kept(2) = "1")
5547             nativeHeldIn = kept(3)
5548             Exit Function
        End If
    End If
5551     reason = NativeFileReason(path, EnvText("USERNAME"))
5552     If Len(key) > 0 And Len(reason) = 0 Then nativeSeen(key) = nativeKind & vbTab & IIf(nativeHeldOwn, "1", "0") & vbTab & IIf(nativeHeldStated, "1", "0") & vbTab & nativeHeldIn
5553     NativeCheckedReason = reason
End Function

Private Sub NativeAfterSave(ByVal path As String)
    Dim reason As String
5558     If Not NativeSaved(path) Then Exit Sub
5559     reason = NativeCheckedReason(path)
5560     If Len(reason) > 0 Then AppendLog currentFolder, currentIdentity, "personal path scan", 0, 0, "FAIL: " & Mid$(path, InStrRev(path, "\") + 1) & " holds " & reason
End Sub

Private Sub NativeFolderScan(ByVal fs As Object, ByVal folder As Object, ByVal root As String)
    Dim file As Object, child As Object, reason As String
    stepLabel = currentIdentity & ": NativeFolderScan Files"
    BudgetCheck
5567     For Each file In folder.Files
    stepLabel = currentIdentity & ": NativeFolderScan Name"
    BudgetCheck
5570         If NativeSaved(file.Name) And Left$(file.Name, 2) <> "~$" Then
    stepLabel = currentIdentity & ": NativeFolderScan Path"
    BudgetCheck
5573             reason = NativeCheckedReason(file.Path)
5574             NativeNameCount
5575             If Len(reason) > 0 Then
5576                 nativeFailed = nativeFailed + 1
    stepLabel = currentIdentity & ": NativeFolderScan Name"
    BudgetCheck
5579                 AppendLog root, "setup", "personal path scan", 0, 0, "FAIL: " & file.Name & " holds " & reason & ". Private only, not publishable."
            End If
        End If
    Next file
    stepLabel = currentIdentity & ": NativeFolderScan SubFolders"
    BudgetCheck
5585     For Each child In folder.SubFolders
5586         NativeFolderScan fs, child, root
    Next child
End Sub

Private Sub NativeNameCount()
    ' Adds the user-name result of the file just checked to the run's.
    Dim item As Variant
5593     nativeRunFiles = nativeRunFiles + 1
5594     If nativeKind = "unread" Then nativeRunUnread = nativeRunUnread + 1
5595     If nativeKind <> "held" Then Exit Sub
5596     nativeRunHeld = nativeRunHeld + 1
5597     If nativeHeldOwn Then nativeRunOwn = True
5598     If nativeHeldStated Then nativeRunStated = True
5599     For Each item In Split(Mid$(nativeHeldIn, 2, Len(nativeHeldIn) - 2), vbLf)
5600         NativeOnce nativeRunIn, CStr(item)
    Next item
End Sub

Private Function NativeRunHolds() As String
    ' "hold your Windows user name (last saved by)" for the files of this run that do; "" when none does.
5606     If nativeRunHeld > 0 Then NativeRunHolds = IIf(nativeRunHeld = 1, "holds ", "hold ") & IIf(nativeRunOwn, "your Windows user name", "the user name of the person who saved it") & IIf(nativeRunStated, " (last saved by)", "")
End Function

Private Function NativeNameLog() As String
    ' The user-name check of the whole run, for the log. It never changes what the run does.
    Dim result As String
5612     If nativeRunFiles = 0 Then
5613         NativeNameLog = "NOT CHECKED: no saved SolidWorks file"
5614         Exit Function
    End If
5616     If nativeRunHeld > 0 Then
5617         result = "FOUND: " & CStr(nativeRunHeld) & " of " & CStr(nativeRunFiles) & " saved SolidWorks file(s) " & NativeRunHolds() & ". That's fine for yourself. If the name says who you are, don't publish the files. Found in: " & NativeListed(nativeRunIn, ", ")
    ElseIf nativeRunUnread < nativeRunFiles Then
5619         result = "PASS: no user name found in " & CStr(nativeRunFiles - nativeRunUnread) & " saved SolidWorks file(s) (looked for: your Windows user name, unless it is a neutral one, and the names in last saved by)"
    End If
5621     If nativeRunUnread > 0 Then result = result & IIf(Len(result) > 0, ". ", "") & "NOT CHECKED: " & CStr(nativeRunUnread) & " file(s) could not be read in full"
5622     NativeNameLog = result
End Function

Private Function NativeNameLine() As String
    ' For the closing text of an explicitly public run whose files hold the name. A private run gets the log line only.
5627     If nativeRunHeld = 0 Or LCase$(EnvText("CADMPEG_PUBLIC_CC0")) <> "1" Then Exit Function
5628     NativeNameLine = vbLf & "WARNING: " & CStr(nativeRunHeld) & " saved SolidWorks file(s) " & NativeRunHolds() & ". If the name says who you are, don't publish the files."
End Function

Private Function NativeGate(ByVal folder As String) As Boolean
    ' A scan failure marks the zip private only. An explicitly public run instead refuses the zip.
    ' The folder is marked so a later run builds its recipes again.
    Dim fs As Object, channel As Integer, stopped As Boolean
5635     On Error GoTo Failed
5636     nativeFailed = 0
5637     NativeNameReset
5638     If NativeTempPersonal(EnvText("TEMP")) Then nativeFailed = 1
5639     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": NativeGate GetFolder"
    BudgetCheck
5642     NativeFolderScan fs, fs.GetFolder(folder), folder
5643     AppendLog folder, "setup", "user name check", 0, 0, NativeNameLog()
5644     If nativeFailed = 0 Then
5645         AppendLog folder, "setup", "personal path scan", 0, 0, "PASS: no personal path in the saved SolidWorks files"
5646         NativeGate = True
5647         Exit Function
    End If
Mark:
5650     On Error Resume Next
5651     If stopped Then AppendLog folder, "setup", "user name check", 0, 0, "NOT CHECKED: the check of the run folder stopped"
5652     channel = FreeFile
5653     Open folder & "\" & NATIVE_FAIL_FILE For Output As #channel
5654     Print #channel, "The saved SolidWorks files hold a personal path: private only, not publishable."
5655     Close #channel
5656     Err.Clear
5657     WriteUtf8 folder & "\manifest.json", "{""private_only"":true}"
5658     If Err.Number = 0 Then NativeGate = (LCase$(EnvText("CADMPEG_PUBLIC_CC0")) <> "1")
5659     Exit Function
Failed:
5661     nativeFailed = nativeFailed + 1
5662     stopped = True
5663     Err.Clear
5664     Resume Mark
End Function

Private Sub NativeNameReset()
5668     nativeRunFiles = 0
5669     nativeRunHeld = 0
5670     nativeRunUnread = 0
5671     nativeRunOwn = False
5672     nativeRunStated = False
5673     nativeRunIn = ""
End Sub

Private Function NativeFailLine() As String
5677     If LCase$(EnvText("CADMPEG_PUBLIC_CC0")) <> "1" Then
5678         NativeFailLine = "WARNING: private only, not publishable."
5679         Exit Function
    End If
5681     NativeFailLine = "DO NOT UPLOAD: " & CStr(nativeFailed) & " saved SolidWorks file(s) failed the personal-path check, so no zip was made. " & _
        "Close SolidWorks, start it with Start-SolidWorks-Clean.cmd and run again. The log names the files."
End Function

Private Function PdfTrimEnd(ByVal text As String) As String
    Dim n As Long, code As Long
5687     n = Len(text)
5688     Do While n > 0
5689         code = AscW(Mid$(text, n, 1))
5690         If code > 32 And code <> 133 And code <> 160 Then Exit Do
5691         n = n - 1
    Loop
5693     PdfTrimEnd = Left$(text, n)
End Function

Private Function PdfNamesDecoded(ByVal dict As String) As String
    ' The dictionary with every #xx escape inside a name replaced by its character (a name may hide a word behind #xx).
    Dim names As Object, hexes As Object, m As Object, h As Object, tokenText As String, result As String, at As Long
5699     Set names = CreateObject("VBScript.RegExp")
5700     names.Global = True
5701     names.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*"
5702     Set hexes = CreateObject("VBScript.RegExp")
5703     hexes.Global = True
5704     hexes.Pattern = "#([0-9A-Fa-f]{2})"
5705     at = 1
5706     For Each m In names.Execute(dict)
5707         result = result & Mid$(dict, at, m.FirstIndex + 1 - at)
5708         tokenText = CStr(m.Value)
5709         For Each h In hexes.Execute(m.Value)
5710             tokenText = Replace(tokenText, CStr(h.Value), ChrW(CLng("&H" & CStr(h.SubMatches(0)))))
        Next h
5712         result = result & tokenText
5713         at = m.FirstIndex + m.Length + 1
    Next m
5715     PdfNamesDecoded = result & Mid$(dict, at)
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
5727     On Error GoTo Held
5728     started = Timer
5729     source = FreeFile
5730     Open path For Binary Access Read As #source
5731     ReDim bytes(0 To LOF(source) - 1)
5732     Get #source, 1, bytes
5733     Close #source
5734     source = 0
5735     text = ReadLatin1(path, 2147483647)
5736     Set sink = CreateObject("ADODB.Stream")
5737     sink.Type = 1
5738     sink.Open
5739     Set metaSink = CreateObject("ADODB.Stream")
5740     metaSink.Type = 1
5741     metaSink.Open
5742     newline(0) = 10
5743     zlibIn = bytes
5744     Set streams = CreateObject("VBScript.RegExp")
5745     streams.Global = True
5746     streams.Pattern = "\bstream(?:\r\n|\r|\n)"
5747     Set rxLength = CreateObject("VBScript.RegExp")
5748     rxLength.Pattern = "/Length\s+(\d+)\b(?!\s+\d+\s+R)"
5749     Set rxFilter = CreateObject("VBScript.RegExp")
5750     rxFilter.Pattern = "/Filter\b"
5751     Set rxFlate = CreateObject("VBScript.RegExp")
5752     rxFlate.Pattern = "/Filter\s*/FlateDecode\b"
5753     Set rxPredictor = CreateObject("VBScript.RegExp")
5754     rxPredictor.Pattern = "/Predictor\s+(\d+)"
5755     Set rxMeta = CreateObject("VBScript.RegExp")
5756     rxMeta.Pattern = "/Type\s*/Metadata\b"
5757     Set rxName = CreateObject("VBScript.RegExp")
5758     rxName.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*#"
5759     For Each m In streams.Execute(text)
5760         elapsed = Timer - started
5761         If elapsed < 0 Then elapsed = elapsed + 86400#
5762         If elapsed > 60 Then
5763             scanHelperStatus = "timeout"
5764             GoTo Held
        End If
5766         prefix = PdfTrimEnd(Left$(text, m.FirstIndex))
5767         If Right$(prefix, 2) <> ">>" Then GoTo Held
5768         depth = 1
5769         i = Len(prefix) - 2
5770         Do While i > 0 And depth > 0
5771             i = i - 1
5772             pair = Mid$(prefix, IIf(i - 1 > 0, i - 1, 0) + 1, 2)
5773             If pair = ">>" Then
5774                 depth = depth + 1
5775                 i = i - 1
            ElseIf pair = "<<" Then
5777                 depth = depth - 1
5778                 i = i - 1
            End If
        Loop
5781         If depth <> 0 Then GoTo Held
5782         dict = PdfNamesDecoded(Mid$(prefix, i + 1))
5783         If rxName.Test(dict) Then GoTo Held
5784         Set found = rxLength.Execute(dict)
5785         If found.Count = 0 Then GoTo Held
5786         start = m.FirstIndex + m.Length
5787         size = CLng(found(0).SubMatches(0))
5788         endAt = InStr(start + 1, text, "endstream") - 1
5789         If endAt < start + size Then GoTo Held
5790         tail = Mid$(text, start + size + 1, endAt - start - size)
5791         If tail <> "" And tail <> vbCr And tail <> vbLf And tail <> vbCrLf Then GoTo Held
5792         If rxFilter.Test(dict) Then
5793             If Not rxFlate.Test(dict) Then GoTo Held
5794             Set found = rxPredictor.Execute(dict)
5795             If found.Count > 0 Then
5796                 If CLng(found(0).SubMatches(0)) >= 2 Then GoTo Held
            End If
5798             If size < 8 Then GoTo Held
5799             cmf = bytes(start)
5800             flg = bytes(start + 1)
5801             If (cmf And 15) <> 8 Or (cmf \ 16) > 7 Or ((cmf * 256& + flg) Mod 31) <> 0 Or (flg And 32) <> 0 Then GoTo Held
5802             ZlibInflate start + 2, start + size - 5, 4194304
5803             If Not ZlibAdlerMatches(start + size - 4) Then GoTo Held
5804             total = total + zlibOutLen + 1
5805             If total > 4194304 Then GoTo Held
5806             Set target = sink
5807             If rxMeta.Test(dict) Then Set target = metaSink
5808             If zlibOutLen > 0 Then
5809                 ReDim Preserve zlibOut(0 To zlibOutLen - 1)
5810                 target.Write zlibOut
            End If
5812             target.Write newline
        End If
    Next m
5815     sink.SaveToFile outputBase, 2
5816     metaSink.SaveToFile outputBase & ".metadata", 2
5817     sink.Close
5818     metaSink.Close
5819     channel = FreeFile
5820     Open outputBase & ".status" For Output As #channel
5821     Print #channel, "ok"
5822     Close #channel
5823     PdfDecode = True
5824     Exit Function
Held:
5826     On Error Resume Next
5827     If source <> 0 Then Close #source
5828     sink.Close
5829     metaSink.Close
5830     channel = FreeFile
5831     Open outputBase & ".status" For Output As #channel
5832     Print #channel, "held:unreadable"
5833     Close #channel
5834     Err.Clear
5835     PdfDecode = False
End Function

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String
    Dim decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
5842     On Error GoTo Failed
5843     scanTried = True
5844     pdfPhase = "decode helper"
5845     Set fs = CreateObject("Scripting.FileSystemObject")
5846     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
5847     If Len(currentFolder) > 0 Then
5848         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
5850     fs.CreateFolder tempDir
5851     scanTempDir = tempDir
5852     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
    ' The decode is done by PdfDecode, in this macro (no helper program is started). A timeout (60 s) or any stream it cannot read holds the file.
5854     If Not PdfDecode(path, scanFile) Then
5855         If scanHelperStatus = "timeout" Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
5856         GoTo Held
    End If
5858     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
5859     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
5860     scanHelperStatus = "ok"
5861     For scanPass = 0 To 1
5862         scanPath = scanFile
5863         where = "inside a content stream"
5864         If scanPass = 1 Then
5865             scanPath = scanFile & ".metadata"
5866             where = "in compressed metadata"
        End If
5868         decoded = ReadLatin1(scanPath, 4194304)
5869         pdfSpotScope = "in the decoded " & IIf(scanPass = 1, "metadata", "content streams")
5870         notes = PdfPlan(decoded, cleaned, unsafe)
5871         pdfSpotScope = ""
5872         pdfPhase = "decode helper"
5873         kind = PdfKind(decoded)
5874         If Len(notes) > 0 Or Len(kind) > 0 Then
5875             If Len(kind) = 0 Then
5876                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
5877                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
5879                 If Len(kind) = 0 Then kind = PdfKind(data)
5880                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
5882             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
5883             If Len(notes) > 0 Then
5884                 For Each label In Split(notes, "; ")
5885                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
5887                 PdfStreams = PdfStreams & notes
            Else
5889                 PdfStreams = PdfStreams & where & " held " & kind
5890                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
5895     On Error Resume Next
5896     Set fs = CreateObject("Scripting.FileSystemObject")
5897     If Len(tempDir) > 0 Then
5898         ScanTempRemove tempDir
    End If
5900     If Err.Number <> 0 Then
5901         PdfStreams = "a compressed part it could not read held an unknown name kind"
5902         Err.Clear
    Else
5904         scanTempDir = ""
    End If
5906     On Error GoTo 0
5907     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
5908     Exit Function
Held:
5910     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
5911     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
5912     PdfStreams = "a compressed part it could not read held an unknown name kind"
5913     GoTo ScanCleanup
Failed:
5915     failureNumber = Err.Number: failureText = Err.Description
5916     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
    Dim failureNumber As Long, failureLine As Long, failureText As String
5922     stepLabel = currentIdentity & ": pdf privacy check"
5923     scanHelperStatus = "not run"
5924     scanTried = False
5925     pdfPhase = "read"
5926     pdfSpots = ""
5927     pdfSpotScope = ""
5928     pdfFailure = ""
5929     On Error GoTo Failed
5930     data = ReadLatin1(path, 4194304)
5931     pdfPhase = "check"
5932     notes = PdfPlan(data, cleaned, unsafe)
5933     remaining = PdfStreams(path, data)
5934     PdfLogSpots
5935     If Len(pdfFailure) > 0 Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf check stopped: " & pdfFailure & "; decode helper " & scanHelperStatus
5936     If Len(remaining) > 0 Then
5937         If Len(notes) > 0 Then
5938             For Each hit In Split(notes, "; ")
5939                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
5941             remaining = notes & "; " & remaining
        End If
5943         PdfGuard = remaining
5944         Exit Function
    End If
5946     If Len(notes) = 0 Then Exit Function
5947     For Each hit In Split(notes, "; ")
5948         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
5950     If unsafe Then
5951         PdfGuard = notes
5952         Exit Function
    End If
5954     pdfPhase = "write"
5955     PdfWrite path, cleaned
5956     data = ReadLatin1(path, 4194304)
5957     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
5958     remaining = PdfStreams(path, data)
5959     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = remaining: Exit Function
5960     pdfPhase = "re-check"
5961     remaining = PdfPlan(data, again, unsafe)
5962     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = notes & "; re-check found a hit": Exit Function
5963     For Each hit In Split(notes, "; ")
5964         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
5966     RecordMitigation "pdf-metadata-scrubbed", False, True
5967     Exit Function
Failed:
    ' The check stopped on an error. It says where (the step, the error number and the line), never a name; an unexplained hit stays held, and the decode helper
    ' still runs if it has not (an error before it must not leave a compressed part unread).
5971     failureLine = Erl
5972     failureNumber = Err.Number
5973     failureText = CleanError(Err.Description)
5974     Err.Clear
5975     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
5976     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error " & CStr(failureNumber) & " at line " & CStr(failureLine) & " (" & failureText & "); decode helper " & scanHelperStatus
5977     If Not scanTried And Len(data) > 0 Then
5978         On Error Resume Next
5979         remaining = PdfStreams(path, data)
5980         Err.Clear
5981         On Error GoTo 0
5982         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf decode helper run after the stop: " & scanHelperStatus
5983         If Len(remaining) > 0 Then notes = notes & "; " & remaining
    End If
5985     PdfLogSpots
5986     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
5987     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
5993     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
    BudgetCheck
5996     value = CStr(doc.SummaryInfo(field))
5997     If Err.Number <> 0 Then
5998         Err.Clear
5999         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
6001         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
6003         result = NEUTRAL_VALUE
    Else
6005         result = "set by SolidWorks (redacted)"
    End If
6007     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
6012     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
6018     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
6023     For field = 2 To 5
6024         status = SummaryStatus(field)
6025         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
6031     labels = Array("author", "keywords", "comment", "savedby")
6032     For field = 2 To 5
6033         status = rbStatus(field)
6034         If Len(status) = 0 Then status = "not read"
6035         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
6037     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
6043     If launched Then
6044         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
6046         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
6048         note = "user name notice: shown, answer OK"
    End If
6050     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
6055     Set stream = CreateObject("ADODB.Stream")
6056     stream.Type = 2
6057     stream.Charset = charset
6058     stream.Open
6059     stream.LoadFromFile path
6060     text = stream.ReadText
6061     stream.Close
6062     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
6068     Set stream = CreateObject("ADODB.Stream")
6069     stream.Type = 2
6070     stream.Charset = "utf-8"
6071     stream.Open
6072     stream.WriteText text
6073     stream.Position = 0
6074     stream.Type = 1
6075     stream.Position = 3
6076     again = stream.Read
6077     stream.Close
6078     same = (UBound(again) = UBound(bytes))
6079     If same Then
6080         For i = 0 To UBound(bytes)
6081             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
6084     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
6092     Set stream = CreateObject("ADODB.Stream")
6093     stream.Type = 1
6094     stream.Open
6095     stream.LoadFromFile path
6096     size = stream.Size
6097     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
6098     If size = 0 Then
6099         stream.Close
6100         sweepEncoding = "utf-8"
6101         SweepRead = ""
6102         Exit Function
    End If
6104     bytes = stream.Read
6105     stream.Close
6106     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
6107         sweepEncoding = "utf-16-le-bom"
6108         SweepRead = SweepText(path, "unicode")
6109         Exit Function
    End If
6111     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
6112         sweepEncoding = "utf-16-be-bom"
6113         SweepRead = SweepText(path, "unicodeFFFE")
6114         Exit Function
    End If
6116     If size >= 3 Then
6117         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
6118             sweepEncoding = "utf-8-bom"
6119             SweepRead = SweepText(path, "utf-8")
6120             Exit Function
        End If
    End If
6123     For i = 0 To UBound(bytes)
6124         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
6126     text = SweepText(path, "utf-8")
6127     If SweepReencodes(text, bytes) Then
6128         sweepEncoding = "utf-8"
6129         SweepRead = text
6130         Exit Function
    End If
6132     sweepEncoding = "ansi"
6133     channel = FreeFile
6134     Open path For Binary Access Read As #channel
6135     text = Space$(LOF(channel))
6136     Get #channel, , text
6137     Close #channel
6138     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
6144     Select Case sweepEncoding
        Case "utf-8"
6146             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
6148             Set stream = CreateObject("ADODB.Stream")
6149             stream.Type = 2
6150             If sweepEncoding = "utf-16-le-bom" Then
6151                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
6153                 stream.Charset = "unicodeFFFE"
            Else
6155                 stream.Charset = "utf-8"
            End If
6157             stream.Open
6158             stream.WriteText text
6159             stream.SaveToFile path, 2
6160             stream.Close
        Case Else
6162             Set fs = CreateObject("Scripting.FileSystemObject")
6163             If fs.FileExists(path) Then fs.DeleteFile path, True
6164             channel = FreeFile
6165             Open path For Binary Access Write As #channel
6166             Put #channel, , text
6167             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
6174     Set stream = CreateObject("ADODB.Stream")
6175     stream.Type = 2
6176     stream.Charset = "iso-8859-1"
6177     stream.Open
6178     stream.LoadFromFile path
6179     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
6180     text = stream.ReadText
6181     stream.Close
6182     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
6188     Set stream = CreateObject("ADODB.Stream")
6189     stream.Type = 2
6190     stream.Charset = charset
6191     stream.Open
6192     stream.WriteText text
6193     stream.Position = 0
6194     stream.Type = 1
6195     If charset = "utf-8" Then skip = 3
6196     If charset = "unicode" Then skip = 2
6197     stream.Position = skip
6198     If stream.Size > skip Then
6199         bytes = stream.Read
6200         For i = 0 To UBound(bytes)
6201             result = result & ChrW(bytes(i))
        Next i
    End If
6204     stream.Close
6205     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
6211     ok = True
6212     For i = 1 To Len(text)
6213         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
6215     If ok Then
6216         For i = 1 To Len(text)
6217             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
6220     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
6226     For code = 65 To 90
6227         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
6229     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
6237     unit = 1
6238     If wide Then unit = 2
6239     If Len(needle) > 0 Then
6240         pos = InStr(1, data, needle, vbBinaryCompare)
6241         Do While pos > 0 And Not found
6242             before = ""
6243             after = ""
6244             If pos > unit Then before = Mid$(data, pos - unit, 1)
6245             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
6246             If word Then
6247                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
6249                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
6251             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
6254     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
6262     data = AsciiLower(ReadLatin1(path, 4194304))
6263     words(0) = EnvText("USERNAME")
6264     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
6265     words(2) = EnvText("COMPUTERNAME")
6266     words(3) = EnvText("USERDOMAIN")
6267     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
6268     For k = 0 To 4
6269         word = words(k)
6270         If Len(word) > 0 Then
6271             isWord = NameInsideComponents(LCase$(word))
6272             forms(0) = word
6273             forms(1) = LCase$(word)
6274             forms(2) = UCase$(word)
6275             For f = 0 To 2
6276                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
6277                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
6278                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
6279                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
6281                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
6286     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
6291     For attempt = 1 To 3
6292         If Not done Then
6293             On Error Resume Next
6294             Err.Clear
6295             If fs.FileExists(path) Then fs.DeleteFile path, True
6296             done = (Err.Number = 0 And Not fs.FileExists(path))
6297             Err.Clear
6298             On Error GoTo 0
        End If
    Next attempt
6301     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
6306     For attempt = 1 To 3
6307         If Not done Then
6308             On Error Resume Next
6309             Err.Clear
6310             fs.CreateTextFile(path, True).Close
6311             done = (Err.Number = 0)
6312             Err.Clear
6313             On Error GoTo 0
        End If
    Next attempt
6316     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
6320     If Len(notes) > 0 Then notes = notes & " | "
6321     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
6330     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
6331     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
6332     why = "stray file, name found"
6333     On Error Resume Next
6334     hit = StrayHasNeedle(path)
6335     If Err.Number <> 0 Then
6336         hit = True
6337         why = "stray file, unreadable"
6338         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
6340     Err.Clear
6341     On Error GoTo 0
6342     If Not hit Then Exit Sub
6343     If SweepDelete(fs, path) Then
6344         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
6346         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
6348         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
6349         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
6357     fileName = fs.GetFileName(path)
6358     ext = LCase$(fs.GetExtensionName(path))
6359     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
6360         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
6361         SweepNote notes, "zip refused: scan temp in output folder"
6362         Exit Sub
    End If
6364     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
6365     If ext = "pdf" Then
6366         If Not nameHolds Is Nothing Then
6367             If nameHolds.Exists(fileName) Then
6368                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
6369                 Exit Sub
            End If
        End If
    End If
6373     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
6374         If Not SweepDelete(fs, path) Then
6375             If SweepTruncate(fs, path) Then
6376                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
6378                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
6381         Exit Sub
    End If
6383     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
6384         SweepStray fs, path, fileName, ext, notes
6385         Exit Sub
    End If
6387     For attempt = 1 To 3
6388         If Not done Then
6389             On Error Resume Next
6390             Err.Clear
6391             text = SweepRead(path)
6392             If Err.Number = 0 Then
6393                 cleaned = PrivacyScrub(text)
6394                 If cleaned <> text Then SweepWrite path, cleaned
            End If
6396             done = (Err.Number = 0)
6397             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
6398             Err.Clear
6399             On Error GoTo 0
        End If
    Next attempt
6402     If done Then Exit Sub
6403     reason = "unreadable"
6404     If capped Then reason = "too large to check (over 4 MB)"
6405     sweepEmptiedCount = sweepEmptiedCount + 1
6406     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
6407     sweepEmptied = sweepEmptied & fileName
6408     If SweepTruncate(fs, path) Then
6409         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
6411         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
6413         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
6414         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
6420     sweepListFailed = True
6421     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
6422     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
6427     On Error Resume Next
6428     Err.Clear
6429     Set here = fs.GetFolder(dirPath)
6430     If Err.Number = 0 Then Set children = here.Files
6431     If Err.Number = 0 Then
6432         For Each item In children
6433             list = list & item.Path & vbLf
        Next item
    End If
6436     If Err.Number <> 0 Then SweepListFailure dirPath, notes
6437     entries = Split(list, vbLf)
6438     For i = 0 To UBound(entries)
6439         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
6441     list = ""
6442     If Not here Is Nothing Then Set children = here.SubFolders
6443     If Err.Number = 0 And Not here Is Nothing Then
6444         For Each item In children
6445             list = list & item.Path & vbLf
        Next item
    End If
6448     If Err.Number <> 0 Then SweepListFailure dirPath, notes
6449     entries = Split(list, vbLf)
6450     For i = 0 To UBound(entries)
6451         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
6458     Set fs = CreateObject("Scripting.FileSystemObject")
6459     SweepFolder fs, folder, notes
6460     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
6461     If sweepAnsiSkipped Then
6462         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
6463         sweepAnsiSkipped = False
    End If
6465     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
6474     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
6477     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
6480     doc.SummaryInfo(4) = ""
6481     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
6484     doc.SummaryInfo(5) = NEUTRAL_VALUE
6485     Err.Clear
6486     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
6489     Set manager = doc.Extension.CustomPropertyManager("")
6490     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
6493         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
6496         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
    BudgetCheck
6500     configs = doc.GetConfigurationNames()
6501     If Not IsEmpty(configs) Then
6502         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
6505             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
6506             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
6509                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
6512                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
6520     text = Replace(text, "\", "\\")
6521     text = Replace(text, Chr$(34), "\" & Chr$(34))
6522     text = Replace(text, vbCr, "\r")
6523     text = Replace(text, vbLf, "\n")
6524     text = Replace(text, vbTab, "\t")
6525     For code = 0 To 31
6526         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
6528     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
6533     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
6534     Set regex = CreateObject("VBScript.RegExp")
6535     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
6539     text = PrivacyScrub(text)
6540     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
6541     text = regex.Replace(text, "<path>")
6542     regex.Pattern = "\\\\[^\s""']+"
6543     text = regex.Replace(text, "<path>")
6544     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
6545     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
6550     Set stream = CreateObject("ADODB.Stream")
6551     stream.Type = 2
6552     stream.Charset = "utf-8"
6553     stream.Open
6554     stream.WriteText text
6555     stream.Position = 0
6556     stream.Type = 1
6557     stream.Position = 3
6558     Set binaryStream = CreateObject("ADODB.Stream")
6559     binaryStream.Type = 1
6560     binaryStream.Open
6561     stream.CopyTo binaryStream
6562     binaryStream.SaveToFile path, 2
6563     binaryStream.Close
6564     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
6570     If Not replayingPicks Then RememberPick entity, appendSelection, mark
6571     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
    BudgetCheck
6574     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
    BudgetCheck
6577     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
    BudgetCheck
6581     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
    BudgetCheck
6584     If TypeOf entity Is SldWorks.SketchSegment Then
6585         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
6588         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
6590         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
6595         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
6596         selected = TryTopologySelect(topology, appendSelection, data)
6597         afterSelect = before
6598         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
6601             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
6602             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
6603             If Select4Grew(appendSelection, before, afterSelect) Then
6604                 RecordMitigation "select4-false-but-selected", True
6605                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
6606                 selected = True
            End If
        End If
6609         If Not selected Then
6610             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
    BudgetCheck
6613             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
6614                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
6616             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
6623     If Not appendSelection Then pickCount = 0
6624     If pickCount < 0 Then Exit Sub
6625     If pickCount > 3 Then
6626         pickCount = -1
6627         Exit Sub
    End If
6629     Set pickEntities(pickCount) = entity
6630     pickAppends(pickCount) = appendSelection
6631     pickMarks(pickCount) = mark
6632     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
6638     If appendSelection Then
6639         Select4Grew = (after = before + 1)
    Else
6641         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
6650     If Not appendSelection Then Exit Function
6651     RecordMitigation "multiselect2-append-count", True
6652     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
6653     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
6654     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
6655     If after <> before + 1 Then Exit Function
6656     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
6657     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
6663     If Not IsArray(matrix) Then Exit Function
6664     first = LBound(matrix)
6665     If UBound(matrix) - first < 12 Then Exit Function
6666     For i = 0 To 12
6667         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
6669     For i = 0 To 2
6670         For j = 0 To 2
6671             dot = 0#
6672             For k = 0 To 2
6673                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
6675             expected = 0#
6676             If i = j Then expected = 1#
6677             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
6680     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
6686     first = LBound(matrix)
6687     scaleFactor = CDbl(matrix(first + 12))
6688     For j = 0 To 2
6689         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
6691     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
6696     For i = LBound(values) To UBound(values)
6697         If i > LBound(values) Then text = text & ","
6698         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
6700     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
6704     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
    BudgetCheck
6715     matrix = view.ModelToViewTransform.ArrayData
6716     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
6717     first = LBound(matrix)
6718     For i = 0 To 5
6719         ones = 0
6720         zeros = 0
6721         For j = 0 To 2
6722             If i < 3 Then
6723                 value = CDbl(matrix(first + 3 * i + j))
            Else
6725                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
6727             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
6728             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
6730         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
6732     For i = 0 To 2
6733         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
6740     first = LBound(matrix)
6741     For j = 0 To 2
6742         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
6744     For i = 0 To 2
6745         For j = 0 To 2
6746             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
6749     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
6755     first = LBound(matrix)
6756     For i = 0 To 2
6757         For j = 0 To 2
6758             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
6761     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
6765     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
6773     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
6778     For i = 0 To 2
6779         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
6781     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
6787     stored = record(key)
6788     If convert = 0 Then
6789         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
6791         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
6798     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
    BudgetCheck
6801         Set curve = entity.GetCurve()
6802         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
    BudgetCheck
6805             If curve.IsLine() Then
6806                 Set record = CreateObject("Scripting.Dictionary")
6807                 record("kind") = "line"
6808                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
6811                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
6814                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
6817                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
    BudgetCheck
6821                 parameters = curve.CircleParams
6822                 Set record = CreateObject("Scripting.Dictionary")
6823                 record("kind") = "circle"
6824                 Set record("entity") = entity
6825                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
6827                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
6828                 record("radius") = CDbl(parameters(6))
6829                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
6832                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function TransformPoint(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' A point through IMathTransform.ArrayData (row-vector convention): (p x R) * scale + translation.
6840     TransformPoint = MatrixPoint(matrix, CDbl(point(0)), CDbl(point(1)), CDbl(point(2)))
End Function

Private Function TransformDirection(ByVal matrix As Variant, ByVal v As Variant) As Variant
    ' A direction (a circle's axis) through the rotation only.
    Dim first As Long, j As Long, result(2) As Double
6846     first = LBound(matrix)
6847     For j = 0 To 2
6848         result(j) = CDbl(v(0)) * CDbl(matrix(first + j)) + CDbl(v(1)) * CDbl(matrix(first + 3 + j)) + CDbl(v(2)) * CDbl(matrix(first + 6 + j))
    Next j
6850     TransformDirection = Array(result(0), result(1), result(2))
End Function

Private Function TransformIsIdentity(ByVal matrix As Variant) As Boolean
    Dim first As Long, i As Long, expected As Double
6855     first = LBound(matrix)
6856     For i = 0 To 12
6857         expected = 0#
6858         If i = 0 Or i = 4 Or i = 8 Or i = 12 Then expected = 1#
6859         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then Exit Function
    Next i
6861     TransformIsIdentity = True
End Function

Private Function TransformText(ByVal matrix As Variant) As String
    ' The translation in mm (and a note when the transform also turns or scales): the frame an edge list was read in, as logged.
    Dim first As Long, i As Long, expected As Double, turned As Boolean
6867     first = LBound(matrix)
6868     For i = 0 To 8
6869         expected = 0#
6870         If i = 0 Or i = 4 Or i = 8 Then expected = 1#
6871         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then turned = True
    Next i
6873     If Abs(CDbl(matrix(first + 12)) - 1#) > 0.000000001 Then turned = True
6874     TransformText = "(" & NumberList(Array(Round(CDbl(matrix(first + 9)) * 1000#, 6), Round(CDbl(matrix(first + 10)) * 1000#, 6), Round(CDbl(matrix(first + 11)) * 1000#, 6))) & ") mm" & IIf(turned, ", rotated or scaled", "")
End Function

Private Function ComponentTransform(ByVal component As Object) As Variant
    ' The component's real transform (IComponent2.Transform2, else GetTotalTransform(True)) as ArrayData, or Empty when neither reads or it is not a rotation.
    Dim data As Variant
6880     On Error Resume Next
    stepLabel = currentIdentity & ": ComponentTransform ArrayData"
    BudgetCheck
6883     data = component.Transform2.ArrayData
6884     If Err.Number <> 0 Or Not IsArray(data) Then
6885         Err.Clear
6886         data = Empty
    stepLabel = currentIdentity & ": ComponentTransform GetTotalTransform"
    BudgetCheck
6889         data = component.GetTotalTransform(True).ArrayData
    End If
6891     If Err.Number <> 0 Then
6892         Err.Clear
6893         data = Empty
    End If
6895     On Error GoTo 0
6896     If Not IsArray(data) Then Exit Function
6897     If Not MatrixUsable(data) Then Exit Function
6898     ComponentTransform = data
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal matrix As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once taken through `matrix`?
    Dim record As Object
6904     For Each record In mine
6905         If Not InsideBox(TransformPoint(matrix, record("p0")), box(1), box(2)) Then Exit Function
6906         If record("kind") = "line" Then
6907             If Not InsideBox(TransformPoint(matrix, record("p1")), box(1), box(2)) Then Exit Function
        End If
    Next record
6910     ComponentFits = True
End Function

Private Sub AddSilhouetteRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    ' IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not IEdge:
    ' GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and logged once.
    Dim entity As Variant, curve As Object, record As Object, isLine As Boolean, p0 As Variant, p1 As Variant, unreadable As Long, lastError As Long
6918     For Each entity In raw
6919         isLine = False
6920         On Error Resume Next
    stepLabel = currentIdentity & ": AddSilhouetteRecords GetCurve"
    BudgetCheck
6923         Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": AddSilhouetteRecords IsLine"
    BudgetCheck
6926         If Not curve Is Nothing Then isLine = curve.IsLine()
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
6929         p0 = entity.GetStartPoint().ArrayData
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
6932         p1 = entity.GetEndPoint().ArrayData
6933         If Err.Number <> 0 Then
6934             unreadable = unreadable + 1
6935             lastError = Err.Number
6936             isLine = False
        End If
6938         Err.Clear
6939         On Error GoTo 0
6940         If isLine Then
6941             Set record = CreateObject("Scripting.Dictionary")
6942             record("kind") = "line"
6943             Set record("entity") = entity
6944             record("p0") = Array(CDbl(p0(LBound(p0))), CDbl(p0(LBound(p0) + 1)), CDbl(p0(LBound(p0) + 2)))
6945             record("p1") = Array(CDbl(p1(LBound(p1))), CDbl(p1(LBound(p1) + 1)), CDbl(p1(LBound(p1) + 2)))
6946             record("silhouette") = True
    stepLabel = currentIdentity & ": AddSilhouetteRecords Add"
    BudgetCheck
6949             found.Add record
        End If
    Next entity
6952     If unreadable > 0 Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & CStr(unreadable) & " silhouette edge" & IIf(unreadable = 1, "", "s") & " could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error " & CStr(lastError) & ")"
End Sub

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
6957     If Len(own) = 0 Then Exit Function
6958     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
6959     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
6960     tail = Mid$(prefix, Len(own) + 2)
6961     If Len(tail) = 0 Then Exit Function
6962     For i = 1 To Len(tail)
6963         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
6965     AssemblyOwnPrefix = True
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
6979     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
    BudgetCheck
6982     shown = view.GetVisibleComponents()
6983     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
6985     For Each component In shown
6986         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
6989         shownNames = shownNames & CStr(component.Name2)
6990         shownCount = shownCount + 1
    Next component
6992     If Not silhouettes Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
6993     seen = ","
6994     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
6997         label = CStr(component.Name2)
6998         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
7000         If InStr(label, "/") > 0 Then
7001             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
7003         size = Len(label)
7004         Do While size > 0
7005             If Mid$(label, size, 1) Like "#" Then
7006                 size = size - 1
            Else
7008                 Exit Do
            End If
        Loop
7011         If size > 0 And size < Len(label) Then
7012             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
7014         which = -1
7015         For k = 0 To UBound(components)
7016             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
7018         If which >= 0 Then
7019             box = components(which)
7020             label = CStr(components(which)(0))
7021             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
7024             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
7025             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
7026             Set mine = New Collection
7027             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
    BudgetCheck
7030             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
7031             real = ComponentTransform(component)
7032             planSource = "component transform "
7033             If IsArray(real) Then
7034                 planned = real
            Else
7036                 planSource = "planned placement "
7037                 planned = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, CDbl(box(3)(0)), CDbl(box(3)(1)), CDbl(box(3)(2)), 1#)
            End If
7039             moved = False
7040             matrix = Empty
7041             If Not TransformIsIdentity(planned) Then
7042                 If ComponentFits(mine, box, planned) Then
7043                     matrix = planned
7044                     moved = True
7045                     frameText = planSource & TransformText(planned)
                End If
            End If
7048             If Not IsArray(matrix) Then
7049                 matrix = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#)
7050                 frameText = "identity"
7051                 If Not TransformIsIdentity(planned) Then frameText = "identity (the " & planSource & TransformText(planned) & " did not bring the points into the box)"
7052                 If Not ComponentFits(mine, box, matrix) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
7054             If moved Then
7055                 RecordMitigation "drawing-assembly-edges-part-space", True, True
7056                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
7058             Set outlines = New Collection
7059             If silhouettes Then
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
7062                 rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)
7063                 If IsArray(rawOutlines) Then
7064                     Set outline = New Collection
7065                     AddSilhouetteRecords outline, rawOutlines
7066                     For Each record In outline
7067                         Set one = New Collection
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
7070                         one.Add record
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
7073                         If ComponentFits(one, box, matrix) Then outlines.Add record
                    Next record
                End If
            End If
7077             For Each record In outlines
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
7080                 mine.Add record
            Next record
7082             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
7085                 record("askedComponent") = CStr(component.Name2)
7086                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
7087                 record("edgeFrame") = frameText
7088                 record("p0") = TransformPoint(matrix, record("p0"))
7089                 If record("kind") = "line" Then record("p1") = TransformPoint(matrix, record("p1"))
7090                 If record("kind") = "circle" Then
7091                     axis = TransformDirection(matrix, record("axis"))
7092                     record("axis") = axis
7093                     record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(axis(0)), CDbl(axis(1)), CDbl(axis(2)), CDbl(record("raw")(6)))
                End If
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
7097                 found.Add record
            Next record
        End If
    Next component
7101     For k = 0 To UBound(components)
7102         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
7107     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, outlineTotal As Object, outlineSeen As Object, text As String, component As String, sampled As Long, isOutline As Boolean
7112     Set counts = CreateObject("Scripting.Dictionary")
7113     Set outlineTotal = CreateObject("Scripting.Dictionary")
7114     Set outlineSeen = CreateObject("Scripting.Dictionary")
7115     For Each record In records
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
7118         If record.Exists("silhouette") Then
7119             component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
7122             If Not outlineTotal.Exists(component) Then outlineTotal(component) = 0
7123             outlineTotal(component) = outlineTotal(component) + 1
        End If
    Next record
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
    BudgetCheck
7128     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
7129     For Each record In records
7130         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
7133         isOutline = record.Exists("silhouette")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
7136         If Not counts.Exists(component) Then
7137             counts(component) = 0
7138             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
7142         If isOutline And Not outlineSeen.Exists(component) Then
7143             outlineSeen(component) = 0
7144             text = text & "; " & CStr(outlineTotal(component)) & " silhouette edges: "
        End If
7146         If sampled < 8 Then
7147             sampled = sampled + 1
7148             If isOutline Then
7149                 If outlineSeen(component) > 0 Then text = text & "; "
            ElseIf counts(component) > 0 Then
7151                 text = text & "; "
            End If
7153             text = text & DrawingMissPoint(record("model0"))
7154             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
7156         If isOutline Then
7157             outlineSeen(component) = outlineSeen(component) + 1
        Else
7159             counts(component) = counts(component) + 1
        End If
    Next record
7162     DrawingMiss = text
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
7174     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
    BudgetCheck
7177     matrix = view.ModelToViewTransform.ArrayData
7178     drop = ViewDrop(view)
7179     Set found = New Collection
7180     If IsArray(components) Then
7181         AddAssemblyEdges view, components, found, assemblyName, silhouettes
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
7185         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
7186         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
7187         AddEdgeRecords found, raw
7188         If silhouettes Then
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
7191             rawOutlines = view.GetVisibleEntities2(Nothing, swViewEntityType_SilhouetteEdge)
7192             If IsArray(rawOutlines) Then AddSilhouetteRecords found, rawOutlines
        End If
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
    BudgetCheck
7197     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
7198     chosen = -1
7199     For convert = 0 To 1
7200         ok = True
7201         For Each record In found
7202             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
7203             If record("kind") = "line" Then
7204                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
7207         If ok Then
7208             chosen = convert
7209             Exit For
        End If
    Next convert
7212     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
7213     spaceName = IIf(chosen = 0, "model", "view")
7214     For Each record In found
7215         record("model0") = RecordPoint(record, "p0", chosen, matrix)
7216         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
    BudgetCheck
7219         If Not record.Exists("edgeCount") Then
7220             record("edgeCount") = UBound(raw) - LBound(raw) + 1
7221             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
7222             record("askedComponent") = ""
        End If
7224         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
7225         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
7226         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
7229             axis = record("axis")
7230             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
7232             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
7233             If Abs(size - 1#) > 0.000001 Then
7234                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
7236                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
7238                 record("faceOn") = 0
            Else
7240                 record("faceOn") = -1
            End If
7242             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
7245     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
7251     For Each record In records
7252         If record("kind") = "line" Then
7253             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
7254                 Set PlanSingle = record
7255                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
7264     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
    BudgetCheck
7267     For Each key In record.Keys
7268         If IsObject(record(key)) Then
7269             Set copy(key) = record(key)
        Else
7271             copy(key) = record(key)
        End If
    Next key
7274     copy("rung") = rung
7275     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
7281     For Each record In records
7282         If record("kind") = "circle" Then
7283             If record("faceOn") = 1 Then
7284                 centre = record("a")
7285                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
7287                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
7288                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
7298     For Each record In records
7299         If record("kind") = "line" Then
7300             a = record("a")
7301             b = record("b")
7302             runX = b(0) - a(0)
7303             runY = b(1) - a(1)
7304             size = Sqr(runX * runX + runY * runY)
7305             If size > 0.000000001 Then
7306                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
7307                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
7308                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
7309                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
7310                         Set PlanLine = record
7311                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
7322     For Each record In records
7323         If record("kind") = "circle" Then
7324             If NearFlat(record("a"), point) Then
7325                 Set PlanReference = record
7326                 Exit Function
            End If
        End If
    Next record
7330     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
7337     For Each record In records
7338         If record("kind") = "circle" Then
7339             If record("faceOn") = 0 Then
7340                 centre = record("a")
7341                 axisFlat = record("flatAxis")
7342                 runX = point(0) - centre(0)
7343                 runY = point(1) - centre(1)
7344                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
7346                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
7347                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
7358     dx = second(0) - first(0)
7359     dy = second(1) - first(1)
7360     length = Sqr(dx * dx + dy * dy)
7361     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
7362     Set lineRecord = PlanSingle(records, first, second)
7363     If Not lineRecord Is Nothing Then
7364         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7367         DimensionPlan.Add lineRecord
7368         Exit Function
    End If
7370     Set one = PlanReference(records, first, dx / length, dy / length)
7371     Set two = PlanReference(records, second, dx / length, dy / length)
7372     If Not one Is Nothing And Not two Is Nothing Then
7373         If Not one Is two Then
7374             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7377             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7380             DimensionPlan.Add two
7381             Exit Function
        End If
    End If
7384     Set lineRecord = PlanDiameter(records, first, second, length)
7385     If Not lineRecord Is Nothing Then
7386         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7389         DimensionPlan.Add lineRecord
7390         Exit Function
    End If
7392     Set one = PlanRim(records, first, dx / length, dy / length)
7393     Set two = PlanRim(records, second, dx / length, dy / length)
7394     If one Is Nothing And two Is Nothing Then Exit Function
7395     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
7396     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
7397     If one Is Nothing Or two Is Nothing Then Exit Function
7398     If one("entity") Is two("entity") Then Exit Function
7399     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7402     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
7405     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
7409     On Error GoTo Failed
7410     Pick entity, appendSelection, 0
7411     TryPick = True
7412     Exit Function
Failed:
7414     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String, picked As Boolean
7420     For Each record In plan
7421         If Len(kinds) > 0 Then kinds = kinds & "+"
7422         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
    BudgetCheck
7426     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
    BudgetCheck
7429     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
7432     doc.ClearSelection2 True
7433     Set pickView = view
7434     i = 0
7435     For Each record In plan
7436         picked = False
    stepLabel = currentIdentity & ": AddDrawingDimension Exists"
    BudgetCheck
7439         If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)
7440         If Not picked Then
7441             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
    BudgetCheck
7444             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
7445             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
7447         i = i + 1
    Next record
7449     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
    BudgetCheck
7452     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
    BudgetCheck
7455     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
    BudgetCheck
7458     Set display = doc.AddDimension2(textX, textY, 0#)
7459     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
    BudgetCheck
7462     Set dimensionValue = display.GetDimension2(0)
7463     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
    BudgetCheck
7466     measured = dimensionValue.SystemValue / 0.001
7467     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
7470     doc.ClearSelection2 True
7471     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
7477     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
    BudgetCheck
7480     Set view = drawingInterface.GetFirstView()
7481     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
    BudgetCheck
7484         Set display = view.GetFirstDisplayDimension5()
7485         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
    BudgetCheck
7488             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
7489             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
    BudgetCheck
7492             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
7495             If seen.Exists(key) Then
7496                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
    BudgetCheck
7500                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
    BudgetCheck
7504             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
    BudgetCheck
7508         Set view = view.GetNextView()
    Loop
7510     For i = LBound(expected) To UBound(expected)
7511         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
7514         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
7515         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
    BudgetCheck
7518             seen.Remove key
        Else
7520             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
    BudgetCheck
7525     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
7526     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
7534     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
7537     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
7538     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
7541     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
7542     If Err.Number = 0 Then SaveFile path
7543     failureNumber = Err.Number
7544     failure = Err.Description
7545     failingStep = stepLabel
7546     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
7549     app.SetUserPreferenceIntegerValue swDxfVersion, previous
7550     stepLabel = failingStep
7551     On Error GoTo 0
7552     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
7553     stepLabel = currentIdentity & ": DXF file check"
7554     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
    BudgetCheck
7557     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
    BudgetCheck
7560     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
    BudgetCheck
7563     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
