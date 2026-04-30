Attribute VB_Name = "AttendanceAuto"
'============================================================
'  ATTENDANCE INCONSISTENCIES — AUTO-DRAFT
'  Module: AttendanceAuto
'
'  Entry points (assign these to the Form Control buttons):
'     RunFullProcess       — green RUN button on Home sheet
'     ConfirmAndDraft      — orange CONFIRM & DRAFT button on Home sheet
'     OpenLogWorkbook      — quick-jump to InconsistencyLog.xlsx
'     OpenSettings         — quick-jump to the Settings sheet
'     SetGradeFilter       — dialog to set/clear grade filter for analysis
'     FilterPreviewByGrade — filter Preview sheet by year level
'     ClearGradeFilter     — remove grade filter (show all grades)
'     FilterLogByGrade     — filter InconsistencyLog.xlsx by year level
'     ResetPreview         — clear current preview without logging (undo wrong import)
'     UndoLastImport       — remove last confirmed import from InconsistencyLog
'
'  Architecture
'     1. Read settings from the Settings sheet (named ranges set_*)
'     2. Find newest Inconsistencies_*.xls in WatchFolder
'     3. Open it (Excel parses the HTML automatically)
'     4. Parse rows, extract flagged sessions (UA/UNJ/LC/LS)
'     5. Look up teacher emails from TeacherDirectory sheet
'     6. Render to Preview sheet for review
'     7. (User clicks CONFIRM & DRAFT)
'     8. For each row with Include = Y, group by teacher,
'        create one Outlook draft per teacher with a summary table
'     9. Append every flagged row to InconsistencyLog.xlsx
'    10. Refresh Dashboard (KPIs + top tables)
'    11. Move processed file to ArchiveFolder
'    12. Append a row to RunLog
'============================================================

Option Explicit

' ------------------------------------------------------------
'   PUBLIC ENTRY POINTS
' ------------------------------------------------------------

Public Sub RunFullProcess()
    Dim t0 As Double: t0 = Timer
    Dim sourcePath As String, srcWb As Workbook, parsed As Object
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    SetStatus "Running…", "—", "—", "—", "—", "—"

    sourcePath = FindLatestInconsistencyFile(GetSetting_("WatchFolder"))
    If sourcePath = vbNullString Then
        Err.Raise 9001, , "No file matching Inconsistencies_YYYYMMDD_HHMMSS found in WatchFolder. " & _
                          "Check the path on the Settings sheet."
    End If

    Set srcWb = Workbooks.Open(sourcePath, ReadOnly:=True)
    Set parsed = ParseSourceWorkbook(srcWb)
    srcWb.Close SaveChanges:=False

    If parsed("FlaggedCount") = 0 Then
        SetStatus "No flags found", Now, sourcePath, parsed("RowCount"), 0, 0
        AppendRunLog "OK_NO_FLAGS", sourcePath, parsed("RowCount"), 0, 0, 0, ""
        MsgBox "Parsed " & parsed("RowCount") & " students from " & vbCrLf & _
               sourcePath & vbCrLf & vbCrLf & _
               "No UA/UNJ/LC/LS flags found — nothing to draft.", vbInformation, "All clear"
        GoTo Cleanup
    End If

    RenderPreview parsed
    UpdateMissingTeachersSheet parsed

    SetStatus "Awaiting confirmation…", Now, sourcePath, parsed("RowCount"), _
              parsed("FlaggedCount"), 0
    ' Stash for the confirm step
    ThisWorkbook.Worksheets("Preview").Range("N1").Value = sourcePath
    ThisWorkbook.Worksheets("Preview").Range("N2").Value = Format(Now, "yyyy-mm-dd hh:nn:ss")
    ThisWorkbook.Worksheets("Preview").Range("N3").Value = parsed("RowCount")

    ThisWorkbook.Worksheets("Preview").Activate
    MsgBox parsed("FlaggedCount") & " inconsistencies flagged." & vbCrLf & vbCrLf & _
           "Review the Preview sheet — set Include = N for any rows you want to skip — " & _
           "then click CONFIRM & DRAFT on the Home sheet.", vbInformation, "Preview ready"

Cleanup:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Exit Sub

Fail:
    SetStatus "ERROR: " & Err.Description, Now, sourcePath, "—", "—", "—"
    AppendRunLog "ERR", sourcePath, 0, 0, 0, 0, Err.Description
    MsgBox "Error: " & Err.Description, vbCritical, "AutoBuildAndDraft"
    Resume Cleanup
End Sub


Public Sub ConfirmAndDraft()
    Dim sourcePath As String
    Dim flagged As Variant
    Dim included As Long, drafted As Long
    Dim missing As Long
    Dim isDryRun As Boolean

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    sourcePath = ThisWorkbook.Worksheets("Preview").Range("N1").Value
    If Len(sourcePath) = 0 Then
        MsgBox "No active preview. Click RUN first.", vbExclamation
        GoTo Cleanup
    End If

    isDryRun = (UCase(Trim(GetSetting_("DryRun"))) = "TRUE")
    flagged = ReadIncludedRowsFromPreview(included)

    If included = 0 Then
        MsgBox "No rows are marked Include = Y on the Preview sheet.", vbInformation
        GoTo Cleanup
    End If

    If Not isDryRun Then
        drafted = CreateOutlookDrafts(flagged, included)
    Else
        drafted = 0   'Dry run: skip Outlook
    End If

    AppendToInconsistencyLog flagged, included, sourcePath, (drafted > 0)
    RefreshDashboard
    missing = CountMissingTeachers()

    ' Move processed file to archive
    Dim archived As String
    archived = ArchiveSourceFile(sourcePath)

    SetStatus IIf(isDryRun, "DRY RUN OK", "OK"), Now, _
              IIf(archived <> "", archived, sourcePath), _
              ThisWorkbook.Worksheets("Preview").Range("N3").Value, _
              included, drafted

    AppendRunLog IIf(isDryRun, "DRY_RUN_OK", "OK"), _
                 sourcePath, ThisWorkbook.Worksheets("Preview").Range("N3").Value, _
                 included, drafted, missing, _
                 IIf(isDryRun, "DryRun=TRUE — no Outlook drafts created", _
                     "Drafts: " & drafted & " teachers")

    ' Clear preview
    ClearPreviewSheet

    ThisWorkbook.Worksheets("Home").Activate
    MsgBox IIf(isDryRun, "Dry run complete.", "Drafts created!") & vbCrLf & vbCrLf & _
           "  Flagged rows logged: " & included & vbCrLf & _
           "  Outlook drafts: " & drafted & vbCrLf & _
           IIf(missing > 0, "  Missing teacher emails: " & missing & " (see MissingTeachers sheet)", "") & vbCrLf & _
           IIf(archived <> "", "  Source file archived to: " & archived, ""), _
           vbInformation, "Done"

Cleanup:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub
Fail:
    AppendRunLog "ERR_CONFIRM", sourcePath, "?", "?", "?", "?", Err.Description
    MsgBox "Error during draft: " & Err.Description, vbCritical
    Resume Cleanup
End Sub


Public Sub OpenLogWorkbook()
    Dim p As String: p = GetSetting_("LogWorkbookPath")
    If Len(Dir(p)) = 0 Then
        MsgBox "Log workbook not found at:" & vbCrLf & p, vbExclamation
        Exit Sub
    End If
    Workbooks.Open p
End Sub

Public Sub OpenSettings()
    ThisWorkbook.Worksheets("Settings").Activate
End Sub

Public Sub SetGradeFilter()
    Dim current As String: current = GetSetting_("GradeFilter")
    Dim newVal As String
    newVal = Trim(InputBox( _
        "Enter year level(s) to filter analysis and Preview." & vbCrLf & _
        "Examples:  10   or   10,11,12   or   Year 10" & vbCrLf & _
        "Leave blank to analyse ALL grades.", _
        "Set Grade Filter", current))
    On Error Resume Next
    ThisWorkbook.Names("set_GradeFilter").RefersToRange.Value = newVal
    If Err.Number <> 0 Then
        MsgBox "Could not update set_GradeFilter." & vbCrLf & _
               "Add a named range 'set_GradeFilter' on the Settings sheet first.", _
               vbExclamation, "Missing named range"
        Err.Clear
    ElseIf Len(newVal) = 0 Then
        MsgBox "Grade filter cleared — all grades will be analysed.", vbInformation, "Filter cleared"
    Else
        MsgBox "Grade filter set to: " & newVal, vbInformation, "Filter set"
    End If
    On Error GoTo 0
End Sub

Public Sub ClearGradeFilter()
    On Error Resume Next
    ThisWorkbook.Names("set_GradeFilter").RefersToRange.Value = ""
    On Error GoTo 0
    MsgBox "Grade filter cleared — all grades will be analysed.", vbInformation, "Filter cleared"
End Sub

Public Sub FilterPreviewByGrade()
    Dim grade As String
    grade = Trim(InputBox("Enter year level to filter (e.g. 10, 11, 12)." & vbCrLf & _
                          "Leave blank to clear filter and show all rows.", "Filter Preview by Grade"))
    Dim p As Worksheet: Set p = ThisWorkbook.Worksheets("Preview")
    p.Activate
    If Len(grade) = 0 Then
        If p.AutoFilterMode Then p.AutoFilterMode = False
        Exit Sub
    End If
    If Not p.AutoFilterMode Then p.Range("A2:L2").AutoFilter
    p.Range("A2:L2").AutoFilter Field:=7, Criteria1:="*" & grade & "*"
End Sub

Public Sub FilterLogByGrade()
    Dim grade As String
    grade = Trim(InputBox("Enter year level to filter in InconsistencyLog (e.g. 10, 11, 12)." & vbCrLf & _
                          "Leave blank to clear the filter.", "Filter Log by Grade"))
    Dim logPath As String: logPath = GetSetting_("LogWorkbookPath")
    If Len(Dir(logPath)) = 0 Then
        MsgBox "Log workbook not found at:" & vbCrLf & logPath, vbExclamation
        Exit Sub
    End If
    Dim logWb As Workbook, wasOpen As Boolean
    Set logWb = TryGetOpenWorkbook(logPath, wasOpen)
    If logWb Is Nothing Then Set logWb = Workbooks.Open(logPath)
    Dim ws As Worksheet: Set ws = logWb.Worksheets("Log")
    ws.Activate
    If Len(grade) = 0 Then
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Else
        If Not ws.AutoFilterMode Then ws.Range("A1").AutoFilter
        ws.Range("A1").AutoFilter Field:=7, Criteria1:="*" & grade & "*"
    End If
    logWb.Windows(1).Visible = True
End Sub

Public Sub ResetPreview()
    Dim ans As Integer
    ans = MsgBox("Clear the current preview WITHOUT logging any data?" & vbCrLf & _
                 "Use this if you ran the wrong file by mistake." & vbCrLf & vbCrLf & _
                 "Are you sure?", vbYesNo + vbQuestion, "Reset Preview")
    If ans <> vbYes Then Exit Sub
    ClearPreviewSheet
    SetStatus "Reset by user", Now, "—", "—", "—", "—"
    AppendRunLog "RESET", "—", 0, 0, 0, 0, "Manual reset — preview cleared without logging"
    ThisWorkbook.Worksheets("Home").Activate
    MsgBox "Preview cleared. You can re-run with the correct file.", vbInformation, "Reset complete"
End Sub

Public Sub UndoLastImport()
    Dim rl As Worksheet: Set rl = ThisWorkbook.Worksheets("RunLog")
    Dim lr As Long: lr = rl.Cells(rl.Rows.count, 1).End(xlUp).Row

    Dim lastStamp As String, lastStatus As String, lastRow As Long
    Dim r As Long
    For r = lr To 2 Step -1
        lastStatus = CStr(rl.Cells(r, 2).Value)
        If lastStatus = "OK" Or lastStatus = "DRY_RUN_OK" Then
            lastStamp = CStr(rl.Cells(r, 1).Value)
            lastRow = r
            Exit For
        End If
    Next r

    If Len(lastStamp) = 0 Then
        MsgBox "No previous successful import found to undo.", vbInformation
        Exit Sub
    End If

    Dim ans As Integer
    ans = MsgBox("Remove all rows logged at:" & vbCrLf & lastStamp & vbCrLf & vbCrLf & _
                 "from InconsistencyLog? This cannot be reversed." & vbCrLf & vbCrLf & _
                 "Are you sure?", vbYesNo + vbExclamation, "Undo Last Import")
    If ans <> vbYes Then Exit Sub

    Dim logPath As String: logPath = GetSetting_("LogWorkbookPath")
    If Len(Dir(logPath)) = 0 Then
        MsgBox "Log workbook not found at: " & logPath, vbExclamation
        Exit Sub
    End If
    Dim logWb As Workbook, wasOpen As Boolean
    Set logWb = TryGetOpenWorkbook(logPath, wasOpen)
    If logWb Is Nothing Then Set logWb = Workbooks.Open(logPath)

    Dim ws As Worksheet: Set ws = logWb.Worksheets("Log")
    Dim tbl As ListObject
    On Error Resume Next: Set tbl = ws.ListObjects("InconsistencyLog"): On Error GoTo 0

    Dim deletedCount As Long: deletedCount = 0

    If Not tbl Is Nothing Then
        Dim candidates() As Long
        Dim cCount As Long: cCount = 0
        ReDim candidates(1 To tbl.ListRows.count)
        Dim listRow As ListRow
        Dim idx As Long: idx = 0
        For Each listRow In tbl.ListRows
            idx = idx + 1
            If CStr(listRow.Range.Cells(1, 1).Value) = lastStamp Then
                cCount = cCount + 1
                candidates(cCount) = idx
            End If
        Next listRow
        Dim di As Long
        For di = cCount To 1 Step -1
            tbl.ListRows(candidates(di)).Delete
            deletedCount = deletedCount + 1
        Next di
    Else
        Dim delRow As Long
        For delRow = ws.Cells(ws.Rows.count, 1).End(xlUp).Row To 2 Step -1
            If CStr(ws.Cells(delRow, 1).Value) = lastStamp Then
                ws.Rows(delRow).Delete
                deletedCount = deletedCount + 1
            End If
        Next delRow
    End If

    logWb.Save
    If Not wasOpen Then logWb.Close SaveChanges:=False

    rl.Cells(lastRow, 2).Value = "UNDONE"
    rl.Cells(lastRow, 2).Font.Color = RGB(255, 152, 0)
    rl.Cells(lastRow, 8).Value = CStr(rl.Cells(lastRow, 8).Value) & _
                                  " | UNDONE " & Format(Now, "yyyy-mm-dd hh:nn")

    RefreshDashboard
    MsgBox deletedCount & " row(s) removed from InconsistencyLog." & vbCrLf & _
           "Dashboard refreshed.", vbInformation, "Undo complete"
End Sub


' ------------------------------------------------------------
'   SETTINGS HELPERS
' ------------------------------------------------------------
Private Function GetSetting_(ByVal key As String) As String
    On Error Resume Next
    GetSetting_ = CStr(ThisWorkbook.Names("set_" & key).RefersToRange.Value)
    If Err.Number <> 0 Then GetSetting_ = ""
    On Error GoTo 0
End Function


' ------------------------------------------------------------
'   FILE DISCOVERY & ARCHIVE
' ------------------------------------------------------------
Private Function FindLatestInconsistencyFile(ByVal folder As String) As String
    '  Finds the file whose name contains the latest YYYYMMDD_HHMMSS stamp.
    '  Expected pattern: Inconsistencies_YYYYMMDD_HHMMSS[.ext]
    '  String comparison is sufficient because the stamp is already
    '  zero-padded and ordered from largest to smallest unit.
    Const PREFIX As String = "Inconsistencies_"   ' 16 characters
    Dim fName As String, latestName As String, latestStamp As String
    Dim baseName As String, stamp As String, dotPos As Long

    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    fName = Dir(folder & PREFIX & "*")
    Do While Len(fName) > 0
        ' Strip extension to isolate the bare filename
        baseName = fName
        dotPos = InStrRev(baseName, ".")
        If dotPos > 1 Then baseName = Left$(baseName, dotPos - 1)

        ' Pull the stamp that follows "Inconsistencies_"
        If Len(baseName) > Len(PREFIX) Then
            stamp = Mid$(baseName, Len(PREFIX) + 1)   ' e.g. "20260427_194438"
        Else
            stamp = ""
        End If

        ' Lexicographic comparison works perfectly for YYYYMMDD_HHMMSS
        If stamp > latestStamp Then
            latestStamp = stamp
            latestName = folder & fName
        End If
        fName = Dir
    Loop
    FindLatestInconsistencyFile = latestName
End Function

Private Function ArchiveSourceFile(ByVal sourcePath As String) As String
    Dim archive As String, fname As String, dst As String
    Dim fso As Object
    On Error Resume Next
    archive = GetSetting_("ArchiveFolder")
    If Right$(archive, 1) <> "\" Then archive = archive & "\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(archive) Then fso.CreateFolder archive
    fname = fso.GetFileName(sourcePath)
    dst = archive & fname
    If fso.FileExists(dst) Then fso.DeleteFile dst, True
    fso.MoveFile sourcePath, dst
    If Err.Number = 0 Then ArchiveSourceFile = dst
End Function


' ------------------------------------------------------------
'   PARSING THE SOURCE WORKBOOK
'   Returns a dictionary:
'     "RowCount"     — total student rows seen
'     "FlaggedCount" — total flagged session-cells
'     "Flagged"      — 2D array of flagged rows
'                       cols: ReportDate, Session, Code, StudentID,
'                             StudentName, YearHouse, ClassCode,
'                             TeacherCode, TeacherEmail, Room
'     "MissingTeachers" — Dictionary teachercode -> count
' ------------------------------------------------------------
Private Function ParseSourceWorkbook(ByVal srcWb As Workbook) As Object
    '  File structure (produced when Excel opens the HTML-as-XLS report):
    '  The <br> tags inside each session <td> become row breaks, so each
    '  student occupies BLOCK_SIZE rows.  Row offsets within a block:
    '    +0  Label row   : A=StudentID  B=Name  C=Year/Class  D=Date
    '                      E onwards = session labels ("House Class", "Session 1", …)
    '    +1  Attendance  : E onwards = attendance codes  (P, UA, UNJ, LC, LS, …)
    '    +2  Class       : E onwards = class codes        (e.g. HCL8G1, TFF081B)
    '    +3  Teacher     : E onwards = teacher codes      (e.g. LANEDA)
    '    +4  Room        : E onwards = room codes         (e.g. RC07)
    '
    '  Label rows are identified by a non-empty Student ID in col A AND the
    '  text "House Class" in col E.  All other rows (sub-rows, header rows)
    '  have blank col A or a different col-E value and are skipped.
    Const BLOCK_SIZE     As Long = 5   ' rows per student block
    Const COL_ID         As Long = 1   ' A — Student ID
    Const COL_NAME       As Long = 2   ' B — Student Name
    Const COL_YEAR       As Long = 3   ' C — Year/Class
    Const COL_DATE       As Long = 4   ' D — Date
    Const FIRST_SESS_COL As Long = 5   ' E — first session column

    Dim ws As Worksheet: Set ws = srcWb.Worksheets(1)
    Dim lastRow As Long, lastCol As Long, r As Long, c As Long

    lastRow = ws.Cells.Find("*", , , , xlByRows, xlPrevious).Row
    lastCol = ws.Cells.Find("*", , , , xlByColumns, xlPrevious).Column

    ' ── 1. Find the first student label row ──────────────────────────────
    Dim firstStudentRow As Long
    For r = 1 To lastRow
        If Len(Trim(CStr(ws.Cells(r, COL_ID).Value))) > 0 Then
            If InStr(1, CStr(ws.Cells(r, FIRST_SESS_COL).Value), "House Class", vbTextCompare) > 0 Then
                firstStudentRow = r
                Exit For
            End If
        End If
    Next r
    If firstStudentRow = 0 Then _
        Err.Raise 9002, , "Could not locate student data. " & _
                          "Expected col A = Student ID and col E = 'House Class'."

    ' ── 2. Discover session columns from the label row ───────────────────
    Dim sessCount As Long: sessCount = 0
    Dim sessionCols(1 To 10) As Long
    Dim sessionLabels(1 To 10) As String
    Dim lbl As String
    For c = FIRST_SESS_COL To lastCol
        lbl = Trim(CStr(ws.Cells(firstStudentRow, c).Value))
        If Len(lbl) > 0 Then
            sessCount = sessCount + 1
            sessionCols(sessCount) = c
            sessionLabels(sessCount) = lbl
        End If
    Next c
    If sessCount = 0 Then _
        Err.Raise 9004, , "No session columns found after col D. Check file structure."

    ' ── 3. Build flag-set and teacher-map lookups ─────────────────────────
    Dim flagSet As Object: Set flagSet = CreateObject("Scripting.Dictionary")
    flagSet.CompareMode = 1
    Dim codes As Variant: codes = Split(GetSetting_("FlagCodes"), ",")
    Dim k As Long
    For k = LBound(codes) To UBound(codes)
        Dim cd As String: cd = Trim(CStr(codes(k)))
        If Len(cd) > 0 Then flagSet(UCase$(cd)) = True
    Next k

    Dim td As Worksheet: Set td = ThisWorkbook.Worksheets("TeacherDirectory")
    Dim tdLast As Long: tdLast = td.Cells(td.Rows.count, 1).End(xlUp).Row
    Dim teacherMap As Object: Set teacherMap = CreateObject("Scripting.Dictionary")
    teacherMap.CompareMode = 1
    For r = 2 To tdLast
        If Len(td.Cells(r, 1).Value) > 0 Then
            teacherMap(UCase$(Trim(CStr(td.Cells(r, 1).Value)))) = CStr(td.Cells(r, 2).Value)
        End If
    Next r

    ' ── 3b. Grade filter ─────────────────────────────────────────────────────
    Dim gradeFilter As Object: Set gradeFilter = CreateObject("Scripting.Dictionary")
    gradeFilter.CompareMode = 1
    Dim gradeFilterStr As String: gradeFilterStr = Trim(GetSetting_("GradeFilter"))
    If Len(gradeFilterStr) > 0 Then
        Dim gCodes As Variant: gCodes = Split(gradeFilterStr, ",")
        Dim gk As Long
        For gk = LBound(gCodes) To UBound(gCodes)
            Dim gf As String: gf = ExtractYearLevel(Trim(CStr(gCodes(gk))))
            If Len(gf) > 0 Then gradeFilter(gf) = True
        Next gk
    End If

    ' ── 4. Iterate student blocks ─────────────────────────────────────────
    '  Scan every row from firstStudentRow onward.
    '  Process only label rows (col A non-empty); sub-rows have blank col A
    '  and are read directly via +1…+4 offsets from the label row.
    Dim flagged() As Variant
    Dim flagN As Long: flagN = 0
    ReDim flagged(1 To 10, 1 To Application.Max(1, (lastRow - firstStudentRow + 1) * sessCount))
    Dim missingDict As Object:    Set missingDict = CreateObject("Scripting.Dictionary")
    missingDict.CompareMode = 1
    Dim sampleClassDict As Object: Set sampleClassDict = CreateObject("Scripting.Dictionary")
    sampleClassDict.CompareMode = 1

    Dim totalRows As Long: totalRows = 0
    Dim sid As String, sname As String, yh As String, repDate As Variant
    Dim attCode As String, classCode As String, teacherCode As String, roomCode As String
    Dim tcUp As String, si As Long, colIdx As Long

    For r = firstStudentRow To lastRow
        ' Skip sub-rows — only label rows have a non-empty Student ID in col A
        If Len(Trim(CStr(ws.Cells(r, COL_ID).Value))) = 0 Then GoTo NextStudentRow
        ' Guard: all 4 sub-rows must exist within the sheet
        If r + BLOCK_SIZE - 1 > lastRow Then GoTo NextStudentRow

        totalRows = totalRows + 1
        sid     = CStr(ws.Cells(r, COL_ID).Value)
        sname   = CStr(ws.Cells(r, COL_NAME).Value)
        yh      = CStr(ws.Cells(r, COL_YEAR).Value)
        repDate = ws.Cells(r, COL_DATE).Value

        ' Skip student if grade filter is active and year level doesn't match
        If gradeFilter.count > 0 Then
            Dim studentYr As String: studentYr = ExtractYearLevel(yh)
            If Not gradeFilter.Exists(studentYr) Then GoTo NextStudentRow
        End If

        For si = 1 To sessCount
            colIdx  = sessionCols(si)
            attCode = Trim(CStr(ws.Cells(r + 1, colIdx).Value))   ' +1 = attendance row
            If Len(attCode) = 0 Then GoTo NextSess

            If flagSet.Exists(UCase$(attCode)) Then
                classCode   = Trim(CStr(ws.Cells(r + 2, colIdx).Value)) ' +2 = class
                teacherCode = Trim(CStr(ws.Cells(r + 3, colIdx).Value)) ' +3 = teacher
                roomCode    = Trim(CStr(ws.Cells(r + 4, colIdx).Value)) ' +4 = room

                flagN = flagN + 1
                flagged(1, flagN) = repDate
                flagged(2, flagN) = sessionLabels(si)
                flagged(3, flagN) = attCode
                flagged(4, flagN) = sid
                flagged(5, flagN) = sname
                flagged(6, flagN) = yh
                flagged(7, flagN) = classCode
                flagged(8, flagN) = teacherCode
                tcUp = UCase$(teacherCode)
                If Len(tcUp) > 0 Then
                    If teacherMap.Exists(tcUp) Then
                        flagged(9, flagN) = teacherMap(tcUp)
                    Else
                        flagged(9, flagN) = ""
                        If Not missingDict.Exists(tcUp) Then
                            missingDict(tcUp) = 0
                            sampleClassDict(tcUp) = classCode
                        End If
                        missingDict(tcUp) = missingDict(tcUp) + 1
                    End If
                End If
                flagged(10, flagN) = roomCode
            End If
NextSess:
        Next si

NextStudentRow:
    Next r

    ' ── 5. Package results ────────────────────────────────────────────────
    Dim result As Object: Set result = CreateObject("Scripting.Dictionary")
    result("RowCount")     = totalRows
    result("FlaggedCount") = flagN
    If flagN > 0 Then
        Dim trimmed() As Variant: ReDim trimmed(1 To 10, 1 To flagN)
        Dim ii As Long, jj As Long
        For ii = 1 To 10
            For jj = 1 To flagN
                trimmed(ii, jj) = flagged(ii, jj)
            Next jj
        Next ii
        result("Flagged") = trimmed
    End If
    Set result("MissingTeachers") = missingDict
    Set result("SampleClass")     = sampleClassDict
    Set ParseSourceWorkbook = result
End Function


' ------------------------------------------------------------
'   PREVIEW RENDERING & READBACK
' ------------------------------------------------------------
Private Sub RenderPreview(ByVal parsed As Object)
    Dim p As Worksheet: Set p = ThisWorkbook.Worksheets("Preview")
    Dim flagged As Variant
    flagged = parsed("Flagged")
    If IsEmpty(flagged) Then Exit Sub

    ' Clear previous data (keep banner row 1 + header row 2)
    Dim lastRow As Long
    lastRow = p.Cells(p.Rows.count, 2).End(xlUp).Row
    If lastRow > 2 Then p.Range("A3:L" & lastRow).ClearContents

    Dim n As Long: n = UBound(flagged, 2)
    Dim i As Long
    For i = 1 To n
        Dim r As Long: r = i + 2
        p.Cells(r, 1).Value = "Y"          'Include?
        p.Cells(r, 2).Value = flagged(1, i) 'Date
        p.Cells(r, 3).Value = flagged(2, i) 'Session
        p.Cells(r, 4).Value = flagged(3, i) 'Code
        p.Cells(r, 5).Value = flagged(4, i) 'StudentID
        p.Cells(r, 6).Value = flagged(5, i) 'StudentName
        p.Cells(r, 7).Value = flagged(6, i) 'YearHouse
        p.Cells(r, 8).Value = flagged(7, i) 'ClassCode
        p.Cells(r, 9).Value = flagged(8, i) 'TeacherCode
        p.Cells(r, 10).Value = flagged(9, i) 'TeacherEmail
        p.Cells(r, 11).Value = flagged(10, i) 'Room
        If Len(CStr(flagged(9, i))) = 0 Then
            p.Cells(r, 12).Value = "MISSING TEACHER EMAIL — fix on TeacherDirectory"
            p.Cells(r, 12).Font.Color = RGB(198, 40, 40)
        End If
    Next i

    ' Highlight banner row stays
    p.Range("A3:L" & (n + 2)).Borders.Color = RGB(220, 220, 220)
    p.Activate
End Sub

Private Function ReadIncludedRowsFromPreview(ByRef includedCount As Long) As Variant
    Dim p As Worksheet: Set p = ThisWorkbook.Worksheets("Preview")
    Dim lastRow As Long: lastRow = p.Cells(p.Rows.count, 6).End(xlUp).Row
    If lastRow < 3 Then
        includedCount = 0
        ReadIncludedRowsFromPreview = Empty
        Exit Function
    End If

    Dim out() As Variant: ReDim out(1 To 10, 1 To lastRow)
    Dim r As Long, n As Long
    For r = 3 To lastRow
        Dim inc As String: inc = UCase$(Trim(CStr(p.Cells(r, 1).Value)))
        If inc = "Y" Or inc = "YES" Or inc = "TRUE" Or inc = "1" Then
            n = n + 1
            out(1, n) = p.Cells(r, 2).Value
            out(2, n) = p.Cells(r, 3).Value
            out(3, n) = p.Cells(r, 4).Value
            out(4, n) = p.Cells(r, 5).Value
            out(5, n) = p.Cells(r, 6).Value
            out(6, n) = p.Cells(r, 7).Value
            out(7, n) = p.Cells(r, 8).Value
            out(8, n) = p.Cells(r, 9).Value
            out(9, n) = p.Cells(r, 10).Value
            out(10, n) = p.Cells(r, 11).Value
        End If
    Next r
    includedCount = n
    If n = 0 Then
        ReadIncludedRowsFromPreview = Empty
    Else
        Dim trimmed() As Variant: ReDim trimmed(1 To 10, 1 To n)
        Dim i As Long, j As Long
        For i = 1 To 10
            For j = 1 To n
                trimmed(i, j) = out(i, j)
            Next j
        Next i
        ReadIncludedRowsFromPreview = trimmed
    End If
End Function

Private Sub ClearPreviewSheet()
    Dim p As Worksheet: Set p = ThisWorkbook.Worksheets("Preview")
    Dim lastRow As Long: lastRow = p.Cells(p.Rows.count, 6).End(xlUp).Row
    If lastRow >= 3 Then p.Range("A3:L" & lastRow).Clear
    p.Range("N1:N3").ClearContents
End Sub


' ------------------------------------------------------------
'   OUTLOOK DRAFT CREATION
' ------------------------------------------------------------
Private Function CreateOutlookDrafts(ByVal flagged As Variant, ByVal n As Long) As Long
    Dim olApp As Object, olMail As Object
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If olApp Is Nothing Then
        MsgBox "Could not start Outlook. No drafts created.", vbExclamation
        CreateOutlookDrafts = 0
        Exit Function
    End If

    ' Group rows by teacher code
    Dim grp As Object: Set grp = CreateObject("Scripting.Dictionary")
    grp.CompareMode = 1
    Dim i As Long
    For i = 1 To n
        Dim tc As String: tc = CStr(flagged(8, i))
        If Len(tc) = 0 Then tc = "_UNKNOWN_"
        If Not grp.Exists(tc) Then Set grp(tc) = New Collection
        grp(tc).Add i
    Next i

    ' Build first-name lookup from TeacherDirectory col C
    Dim firstNameMap As Object: Set firstNameMap = CreateObject("Scripting.Dictionary")
    firstNameMap.CompareMode = 1
    Dim td As Worksheet: Set td = ThisWorkbook.Worksheets("TeacherDirectory")
    Dim tdLast As Long: tdLast = td.Cells(td.Rows.count, 1).End(xlUp).Row
    Dim r As Long
    For r = 2 To tdLast
        Dim codeVal As String: codeVal = UCase$(Trim(CStr(td.Cells(r, 1).Value)))
        If Len(codeVal) > 0 And Len(td.Cells(r, 3).Value) > 0 Then
            firstNameMap(codeVal) = Trim(CStr(td.Cells(r, 3).Value))
        End If
    Next r

    Dim signature As String, yourName As String, reportDate As String
    signature = GetSetting_("EmailSignature")
    yourName = GetSetting_("YourName")
    reportDate = Format(flagged(1, 1), "dd mmm yyyy")

    Dim draftsCreated As Long
    Dim key As Variant
    For Each key In grp.Keys
        Dim teacherCode As String: teacherCode = CStr(key)
        Dim coll As Collection: Set coll = grp(key)
        Dim toEmail As String: toEmail = CStr(flagged(9, coll(1)))
        If Len(toEmail) = 0 Then GoTo NextTeacher  'no email → skip silently (logged elsewhere)

        Dim firstName As String
        If firstNameMap.Exists(UCase$(teacherCode)) Then
            firstName = firstNameMap(UCase$(teacherCode))
        Else
            firstName = teacherCode
        End If

        Set olMail = olApp.CreateItem(0)
        With olMail
            .To = toEmail
            .Subject = "Follow-up: Attendance inconsistencies (UA/LC) – " & reportDate & " – " & teacherCode
            .HTMLBody = BuildEmailHTML(teacherCode, firstName, coll, flagged, yourName, signature)
            .Save  ' saves to Drafts
        End With
        draftsCreated = draftsCreated + 1
        Set olMail = Nothing
NextTeacher:
    Next key
    CreateOutlookDrafts = draftsCreated
End Function

Private Function BuildEmailHTML(ByVal teacherCode As String, ByVal teacherFirstName As String, _
                                 ByVal coll As Collection, ByVal flagged As Variant, _
                                 ByVal yourName As String, ByVal signature As String) As String
    Dim s As String
    Dim i As Variant, idx As Long

    s = "<div style='font-family:Calibri, Arial, sans-serif; font-size:11pt;'>" & _
        "<p>Hi " & teacherFirstName & ",</p>"

    ' Per-row paragraph (your existing wording)
    For Each i In coll
        idx = CLng(i)
        s = s & "<p>I'm following up on <b>" & flagged(5, idx) & "</b>'s attendance for <b>" & _
            flagged(7, idx) & "</b> on " & Format(flagged(1, idx), "dd/mm/yyyy") & ".<br>" & _
            "According to the roll you recorded them as <b>" & flagged(3, idx) & _
            "</b>, I'd like to confirm whether this record is accurate.<br>" & _
            "Could you please let me know if the attendance recorded for that lesson is correct?<br>" & _
            "If so, they were truant that lesson; could you please make sure to follow-up with " & _
            flagged(5, idx) & " — apply an appropriate consequence and contact home, " & _
            "and record both on OneSchool.<br>" & _
            "If not, could you amend the roll?</p>"
    Next i

    ' Summary table
    s = s & "<p><b>Summary of flagged instances</b></p>" & _
        "<table cellpadding='6' cellspacing='0' style='border-collapse:collapse; font-size:10pt;'>" & _
        "<tr style='background:#1F3A5F; color:white;'>" & _
        "<th>Student</th><th>Date</th><th>Session</th><th>Mark</th><th>Class</th><th>Year/House</th></tr>"
    Dim rowToggle As Long: rowToggle = 0
    For Each i In coll
        idx = CLng(i)
        rowToggle = 1 - rowToggle
        Dim bg As String: bg = IIf(rowToggle = 1, "#FAF6F0", "#FFFFFF")
        s = s & "<tr style='background:" & bg & ";'>" & _
            "<td>" & flagged(5, idx) & "</td>" & _
            "<td>" & Format(flagged(1, idx), "dd/mm/yyyy") & "</td>" & _
            "<td>" & flagged(2, idx) & "</td>" & _
            "<td><b>" & flagged(3, idx) & "</b></td>" & _
            "<td>" & flagged(7, idx) & "</td>" & _
            "<td>" & flagged(6, idx) & "</td>" & _
            "</tr>"
    Next i
    s = s & "</table>"

    ' Signature
    s = s & "<p>" & Replace(signature, vbLf, "<br>") & "</p></div>"
    BuildEmailHTML = s
End Function


' ------------------------------------------------------------
'   APPEND TO MASTER LOG
' ------------------------------------------------------------
Private Sub AppendToInconsistencyLog(ByVal flagged As Variant, ByVal n As Long, _
                                      ByVal sourcePath As String, ByVal draftsMade As Boolean)
    Dim logPath As String: logPath = GetSetting_("LogWorkbookPath")
    Dim logWb As Workbook
    Dim wasOpen As Boolean

    Set logWb = TryGetOpenWorkbook(logPath, wasOpen)
    If logWb Is Nothing Then
        If Len(Dir(logPath)) = 0 Then
            Err.Raise 9010, , "Log workbook missing: " & logPath
        End If
        Set logWb = Workbooks.Open(logPath)
    End If

    Dim ws As Worksheet: Set ws = logWb.Worksheets("Log")
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ws.ListObjects("InconsistencyLog")
    On Error GoTo 0

    Dim sourceName As String
    sourceName = Mid$(sourcePath, InStrRev(sourcePath, "\") + 1)

    Dim runStamp As String: runStamp = Format(Now, "yyyy-mm-dd hh:nn:ss")

    Dim i As Long
    For i = 1 To n
        Dim row As Range
        If Not tbl Is Nothing Then
            ' Append using ListObject for proper table behaviour
            Set row = tbl.ListRows.Add.Range
            row.Cells(1, 1).Value = runStamp                'RunTimestamp
            row.Cells(1, 2).Value = flagged(1, i)            'ReportDate
            row.Cells(1, 3).Value = flagged(2, i)            'Session
            row.Cells(1, 4).Value = flagged(3, i)            'Code
            row.Cells(1, 5).Value = flagged(4, i)            'StudentID
            row.Cells(1, 6).Value = flagged(5, i)            'StudentName
            row.Cells(1, 7).Value = flagged(6, i)            'YearHouse
            row.Cells(1, 8).Value = flagged(7, i)            'ClassCode
            row.Cells(1, 9).Value = flagged(8, i)            'TeacherCode
            row.Cells(1, 10).Value = flagged(9, i)           'TeacherEmail
            row.Cells(1, 11).Value = flagged(10, i)          'Room
            row.Cells(1, 12).Value = draftsMade              'DraftCreated
            row.Cells(1, 13).Value = sourceName              'SourceFile
        Else
            ' Fallback: append at last row
            Dim lr As Long: lr = ws.Cells(ws.Rows.count, 1).End(xlUp).Row + 1
            ws.Cells(lr, 1).Value = runStamp
            ws.Cells(lr, 2).Value = flagged(1, i)
            ws.Cells(lr, 3).Value = flagged(2, i)
            ws.Cells(lr, 4).Value = flagged(3, i)
            ws.Cells(lr, 5).Value = flagged(4, i)
            ws.Cells(lr, 6).Value = flagged(5, i)
            ws.Cells(lr, 7).Value = flagged(6, i)
            ws.Cells(lr, 8).Value = flagged(7, i)
            ws.Cells(lr, 9).Value = flagged(8, i)
            ws.Cells(lr, 10).Value = flagged(9, i)
            ws.Cells(lr, 11).Value = flagged(10, i)
            ws.Cells(lr, 12).Value = draftsMade
            ws.Cells(lr, 13).Value = sourceName
        End If
    Next i

    ' Strip placeholder blank row if present (from initial template build)
    StripBlankPlaceholderRow ws, tbl

    logWb.Save
    If Not wasOpen Then logWb.Close SaveChanges:=False
End Sub

Private Sub StripBlankPlaceholderRow(ByVal ws As Worksheet, ByVal tbl As ListObject)
    On Error Resume Next
    If Not tbl Is Nothing Then
        Dim lr As ListRow
        For Each lr In tbl.ListRows
            If WorksheetFunction.CountA(lr.Range) = 0 Then
                lr.Delete
                Exit Sub
            End If
        Next lr
    End If
End Sub

Private Function TryGetOpenWorkbook(ByVal pathOrName As String, ByRef wasOpen As Boolean) As Workbook
    Dim wb As Workbook
    Dim baseName As String
    baseName = Mid$(pathOrName, InStrRev(pathOrName, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, baseName, vbTextCompare) = 0 Then
            Set TryGetOpenWorkbook = wb
            wasOpen = True
            Exit Function
        End If
    Next wb
    wasOpen = False
End Function


' ------------------------------------------------------------
'   DASHBOARD REFRESH
' ------------------------------------------------------------
Public Sub RefreshDashboard()
    Dim logPath As String: logPath = GetSetting_("LogWorkbookPath")
    Dim logWb As Workbook, wasOpen As Boolean
    Set logWb = TryGetOpenWorkbook(logPath, wasOpen)
    If logWb Is Nothing Then
        If Len(Dir(logPath)) = 0 Then Exit Sub
        Set logWb = Workbooks.Open(logPath, ReadOnly:=True)
    End If

    Dim src As Worksheet: Set src = logWb.Worksheets("Log")
    Dim lr As Long: lr = src.Cells(src.Rows.count, 2).End(xlUp).Row
    Dim totalAll As Long: totalAll = Application.Max(0, lr - 1)

    Dim d As Worksheet: Set d = ThisWorkbook.Worksheets("Dashboard")

    ' === Compute ===
    Dim teacherCounts As Object: Set teacherCounts = CreateObject("Scripting.Dictionary")
    Dim studentCounts As Object: Set studentCounts = CreateObject("Scripting.Dictionary")
    Dim codeCounts As Object: Set codeCounts = CreateObject("Scripting.Dictionary")
    Dim teacherSet As Object: Set teacherSet = CreateObject("Scripting.Dictionary")
    Dim weekStart As Date: weekStart = Date - Weekday(Date, vbMonday) + 1
    Dim weekCount As Long
    Dim repeatThreshold As Long: repeatThreshold = CLng(Val(GetSetting_("RepeatThreshold")))
    Dim repeatWindow As Long: repeatWindow = CLng(Val(GetSetting_("RepeatWindowDays")))
    Dim windowStart As Date: windowStart = Date - repeatWindow
    Dim recentStudent As Object: Set recentStudent = CreateObject("Scripting.Dictionary")

    Dim r As Long
    For r = 2 To lr
        Dim repDate As Variant: repDate = src.Cells(r, 2).Value
        Dim code As String: code = CStr(src.Cells(r, 4).Value)
        Dim studentName As String: studentName = CStr(src.Cells(r, 6).Value)
        Dim teacher As String: teacher = CStr(src.Cells(r, 9).Value)

        If Len(teacher) > 0 Then
            If teacherCounts.Exists(teacher) Then
                teacherCounts(teacher) = teacherCounts(teacher) + 1
            Else
                teacherCounts(teacher) = 1
            End If
            teacherSet(teacher) = True
        End If
        If Len(studentName) > 0 Then
            If studentCounts.Exists(studentName) Then
                studentCounts(studentName) = studentCounts(studentName) + 1
            Else
                studentCounts(studentName) = 1
            End If
        End If
        If Len(code) > 0 Then
            If codeCounts.Exists(code) Then
                codeCounts(code) = codeCounts(code) + 1
            Else
                codeCounts(code) = 1
            End If
        End If

        If IsDate(repDate) Then
            If CDate(repDate) >= weekStart Then weekCount = weekCount + 1
            If CDate(repDate) >= windowStart Then
                If recentStudent.Exists(studentName) Then
                    recentStudent(studentName) = recentStudent(studentName) + 1
                Else
                    recentStudent(studentName) = 1
                End If
            End If
        End If
    Next r

    Dim repeatOffenders As Long
    Dim k As Variant
    For Each k In recentStudent.Keys
        If recentStudent(k) >= repeatThreshold Then repeatOffenders = repeatOffenders + 1
    Next k

    ' === Write KPIs ===
    d.Range("B6").MergeCells = False
    d.Range("E6").MergeCells = False
    d.Range("H6").MergeCells = False
    d.Range("K6").MergeCells = False
    d.Range("B6:D7").Merge: d.Range("B6").Value = totalAll
    d.Range("E6:G7").Merge: d.Range("E6").Value = weekCount
    d.Range("H6:J7").Merge: d.Range("H6").Value = repeatOffenders
    d.Range("K6:M7").Merge: d.Range("K6").Value = teacherSet.count

    ' === Top tables ===
    ClearRangePreservingFormat d, "B11:D40"
    ClearRangePreservingFormat d, "F11:H40"
    ClearRangePreservingFormat d, "J11:L40"

    WriteRanking d, "B11", "Teacher", "Flags", teacherCounts, 15
    WriteRanking d, "F11", "Student", "Flags", studentCounts, 15
    WriteRanking d, "J11", "Code", "Flags", codeCounts, 8

    ' === Refresh chart ===
    BuildOrRefreshChart d, codeCounts

    If Not wasOpen Then logWb.Close SaveChanges:=False
End Sub

Private Sub ClearRangePreservingFormat(ByVal ws As Worksheet, ByVal addr As String)
    ws.Range(addr).ClearContents
End Sub

Private Sub WriteRanking(ByVal ws As Worksheet, ByVal anchor As String, _
                          ByVal labelHdr As String, ByVal valueHdr As String, _
                          ByVal dict As Object, ByVal maxRows As Long)
    ws.Range(anchor).Value = labelHdr
    ws.Range(anchor).Offset(0, 1).Value = valueHdr
    ws.Range(anchor).Offset(0, 2).Value = "Bar"
    ws.Range(anchor & ":" & ws.Range(anchor).Offset(0, 2).Address).Font.Bold = True

    Dim arr() As Variant
    Dim n As Long: n = dict.count
    If n = 0 Then Exit Sub
    ReDim arr(1 To n, 1 To 2)
    Dim i As Long: i = 0
    Dim k As Variant
    For Each k In dict.Keys
        i = i + 1
        arr(i, 1) = k
        arr(i, 2) = dict(k)
    Next k
    ' Sort descending by count (simple bubble — small arrays)
    Dim a As Long, b As Long, tmpK As Variant, tmpV As Variant
    For a = 1 To n - 1
        For b = a + 1 To n
            If arr(b, 2) > arr(a, 2) Then
                tmpK = arr(a, 1): arr(a, 1) = arr(b, 1): arr(b, 1) = tmpK
                tmpV = arr(a, 2): arr(a, 2) = arr(b, 2): arr(b, 2) = tmpV
            End If
        Next b
    Next a

    Dim limit As Long: limit = Application.Min(maxRows, n)
    Dim maxV As Double: maxV = arr(1, 2)
    For i = 1 To limit
        ws.Range(anchor).Offset(i, 0).Value = arr(i, 1)
        ws.Range(anchor).Offset(i, 1).Value = arr(i, 2)
        ' Sparkline-like REPT bar in column 3
        Dim barLen As Long: barLen = CLng((arr(i, 2) / maxV) * 14)
        If barLen < 1 Then barLen = 1
        ws.Range(anchor).Offset(i, 2).Value = String(barLen, ChrW(9608))
        ws.Range(anchor).Offset(i, 2).Font.Color = RGB(42, 157, 143)
    Next i
End Sub

Private Sub BuildOrRefreshChart(ByVal d As Worksheet, ByVal codeCounts As Object)
    On Error Resume Next
    Dim ch As ChartObject
    For Each ch In d.ChartObjects
        ch.Delete
    Next ch
    On Error GoTo 0

    If codeCounts.count = 0 Then Exit Sub

    ' Chart from the J11 ranking
    Dim lastRow As Long: lastRow = d.Cells(d.Rows.count, 10).End(xlUp).Row
    If lastRow <= 11 Then Exit Sub

    Dim co As ChartObject
    Set co = d.ChartObjects.Add(Left:=d.Range("B22").Left, Top:=d.Range("B22").Top, _
                                 Width:=520, Height:=240)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=d.Range("J11:K" & lastRow)
        .HasTitle = True
        .ChartTitle.Text = "Flags by code"
        .ChartTitle.Font.Bold = True
        .HasLegend = False
    End With
End Sub


' ------------------------------------------------------------
'   MISSING TEACHERS SHEET
' ------------------------------------------------------------
Private Sub UpdateMissingTeachersSheet(ByVal parsed As Object)
    Dim mt As Worksheet: Set mt = ThisWorkbook.Worksheets("MissingTeachers")
    Dim missing As Object: Set missing = parsed("MissingTeachers")
    Dim sample As Object: Set sample = parsed("SampleClass")

    Dim lastRow As Long: lastRow = mt.Cells(mt.Rows.count, 1).End(xlUp).Row
    If lastRow > 1 Then mt.Range("A2:E" & lastRow).ClearContents

    If missing.count = 0 Then Exit Sub
    Dim r As Long: r = 2
    Dim k As Variant
    For Each k In missing.Keys
        mt.Cells(r, 1).Value = k
        mt.Cells(r, 2).Value = Format(Now, "yyyy-mm-dd")
        mt.Cells(r, 3).Value = missing(k)
        mt.Cells(r, 4).Value = sample(k)
        mt.Cells(r, 5).Value = "Add this code + email to TeacherDirectory sheet"
        r = r + 1
    Next k
End Sub

Private Function CountMissingTeachers() As Long
    Dim mt As Worksheet: Set mt = ThisWorkbook.Worksheets("MissingTeachers")
    Dim lastRow As Long: lastRow = mt.Cells(mt.Rows.count, 1).End(xlUp).Row
    CountMissingTeachers = Application.Max(0, lastRow - 1)
End Function


' ------------------------------------------------------------
'   STATUS & RUN-LOG HELPERS
' ------------------------------------------------------------
Private Sub SetStatus(ByVal result As String, ByVal whenVal As Variant, ByVal src As String, _
                       ByVal rows As Variant, ByVal flags As Variant, ByVal drafts As Variant)
    Dim h As Worksheet: Set h = ThisWorkbook.Worksheets("Home")
    h.Range("E12").Value = result
    h.Range("E13").Value = IIf(IsDate(whenVal), Format(whenVal, "ddd dd mmm yyyy hh:nn"), whenVal)
    h.Range("E14").Value = src
    h.Range("E15").Value = flags
    h.Range("E16").Value = drafts
    h.Range("E17").Value = CountMissingTeachers()
End Sub

Private Sub AppendRunLog(ByVal status As String, ByVal sourcePath As String, _
                          ByVal rows As Variant, ByVal flagged As Variant, _
                          ByVal drafts As Variant, ByVal missing As Variant, _
                          ByVal notes As String)
    Dim rl As Worksheet: Set rl = ThisWorkbook.Worksheets("RunLog")
    Dim lr As Long: lr = rl.Cells(rl.Rows.count, 1).End(xlUp).Row + 1
    rl.Cells(lr, 1).Value = Format(Now, "yyyy-mm-dd hh:nn:ss")
    rl.Cells(lr, 2).Value = status
    rl.Cells(lr, 3).Value = Mid$(sourcePath, InStrRev(sourcePath, "\") + 1)
    rl.Cells(lr, 4).Value = rows
    rl.Cells(lr, 5).Value = flagged
    rl.Cells(lr, 6).Value = drafts
    rl.Cells(lr, 7).Value = missing
    rl.Cells(lr, 8).Value = notes
    Select Case status
        Case "OK", "DRY_RUN_OK", "OK_NO_FLAGS"
            rl.Cells(lr, 2).Font.Color = RGB(46, 125, 50)
        Case Else
            rl.Cells(lr, 2).Font.Color = RGB(198, 40, 40)
    End Select
End Sub


' ------------------------------------------------------------
'   YEAR LEVEL HELPER
' ------------------------------------------------------------
Private Function ExtractYearLevel(ByVal yh As String) As String
    ' Pulls the first run of digits from strings like "10A", "Year 10 A", "Y10", "8"
    Dim i As Long, c As String, num As String
    num = ""
    For i = 1 To Len(yh)
        c = Mid$(yh, i, 1)
        If c >= "0" And c <= "9" Then
            num = num & c
        ElseIf Len(num) > 0 Then
            Exit For
        End If
    Next i
    ExtractYearLevel = num
End Function

