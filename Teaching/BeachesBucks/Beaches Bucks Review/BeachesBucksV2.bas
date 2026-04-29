Attribute VB_Name = "BeachesBucksV2"
Option Explicit

Private Const S_SETTINGS    As String = "Settings"
Private Const S_RAW         As String = "RawImport"
Private Const S_CLEAN       As String = "CleanedLog"
Private Const S_REVIEW      As String = "Review"
Private Const S_PREVIEW     As String = "Preview"
Private Const S_DIRECTORY   As String = "TeacherDirectory"
Private Const S_MASTER      As String = "MasterLog"
Private Const S_GRADE       As String = "GradeSummary"
Private Const S_LEADERBOARD As String = "Leaderboard"
Private Const S_ZERO        As String = "ZeroGivers"
Private Const S_MISSING     As String = "MissingTeachers"
Private Const S_SKIPPED     As String = "NonContactSkipped"
Private Const S_RUNLOG      As String = "RunLog"
Private Const S_DASHBOARD   As String = "Dashboard"

' =============================================================
' PUBLIC ENTRY POINTS
' =============================================================

Public Sub RunFullProcess()
    On Error GoTo ErrHandler
    Dim src As String
    src = GetNewestSourceFile()
    If Len(src) = 0 Then
        MsgBox "No Beaches Bucks log file found. Check Settings > WatchFolder.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ClearOutputSheets
    ImportCsvToRaw src
    ProcessRawLog src
    AutoFillGradesTaught
    BuildSummaries src
    BuildLeaderboard
    BuildZeroGivers
    BuildPreview
    BuildDashboardSummary

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    LogRun "Success", src, "Run complete. Review Preview, Leaderboard, ZeroGivers, MissingTeachers."
    MsgBox "Analysis complete." & vbCrLf & _
           "Check Preview and Leaderboard before clicking Confirm & Draft.", vbInformation
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    LogRun "Error", "", Err.Description
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

Public Sub ConfirmAndDraft()
    On Error GoTo ErrHandler
    If UCase$(Trim$(GetSetting("DryRun", "TRUE"))) = "TRUE" Then
        MsgBox "DryRun is TRUE — no Outlook drafts created. Set DryRun to FALSE when ready.", vbInformation
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(S_PREVIEW)
    Dim lastRow As Long
    lastRow = LastUsedRow(ws)
    If lastRow < 2 Then
        MsgBox "Preview is empty. Run the process first.", vbExclamation
        Exit Sub
    End If

    Dim olApp As Object
    Set olApp = CreateObject("Outlook.Application")

    Dim r As Long, count As Long
    For r = 2 To lastRow
        If UCase$(Trim$(CStr(ws.Cells(r, 1).Value))) = "Y" Then
            Dim emailAddr As String
            emailAddr = Trim$(CStr(ws.Cells(r, 8).Value))
            If Len(emailAddr) > 0 Then
                CreateDraft olApp, ws, r
                ws.Cells(r, 2).Value = "Drafted"
                count = count + 1
            Else
                ws.Cells(r, 2).Value = "Skipped - no email"
            End If
        End If
    Next r

    If UCase$(Trim$(GetSetting("ArchiveAfterRun", "FALSE"))) = "TRUE" Then ArchiveNewestSourceFile

    LogRun "Drafted", "", count & " draft(s) created."
    MsgBox count & " Outlook draft(s) created. Check Drafts folder before sending.", vbInformation
    Exit Sub
ErrHandler:
    LogRun "Draft error", "", Err.Description
    MsgBox "Draft error: " & Err.Description, vbCritical
End Sub

Public Sub RefreshDashboard()
    BuildDashboardSummary
    On Error Resume Next
    ThisWorkbook.Worksheets(S_DASHBOARD).Calculate
End Sub

Public Sub OpenSettings()
    ThisWorkbook.Worksheets(S_SETTINGS).Activate
End Sub

' Shows grade-filtered top 3 and zero givers on the Dashboard below row 15
Public Sub ShowGradeReport()
    Dim rawInput As String
    rawInput = Trim$(InputBox("Enter year level (e.g. 7, 8, Year 7):", "Grade Report"))
    If Len(rawInput) = 0 Then Exit Sub

    Dim targetGrade As String
    targetGrade = NormalizeGrade(rawInput)

    ' Aggregate all-time totals for this grade from MasterLog (col 5 = YearLevel)
    Dim wsMaster As Worksheet
    Set wsMaster = ThisWorkbook.Worksheets(S_MASTER)
    Dim totals As Object
    Set totals = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsMaster)
    For r = 2 To lastRow
        Dim yr As String
        yr = NormalizeGrade(Trim$(CStr(wsMaster.Cells(r, 5).Value)))
        If yr = targetGrade Then
            Dim tc As String
            tc = Trim$(CStr(wsMaster.Cells(r, 4).Value))
            If Len(tc) > 0 Then
                If Not totals.Exists(tc) Then totals.Add tc, 0#
                totals(tc) = totals(tc) + Val(wsMaster.Cells(r, 6).Value)
            End If
        End If
    Next r

    ' Get zero givers for this grade from the latest week in ZeroGivers
    Dim wsZero As Worksheet
    Set wsZero = ThisWorkbook.Worksheets(S_ZERO)
    Dim latestWk As String
    latestWk = GetLatestWeekLabel()

    Dim zeroNames As Object, zeroCodes As Object
    Set zeroNames = CreateObject("Scripting.Dictionary")
    Set zeroCodes = CreateObject("Scripting.Dictionary")
    lastRow = LastUsedRow(wsZero)
    For r = 2 To lastRow
        Dim wkLabel As String
        wkLabel = Trim$(CStr(wsZero.Cells(r, 1).Value))
        If Len(latestWk) = 0 Or wkLabel = latestWk Then
            Dim gt As String
            gt = Trim$(CStr(wsZero.Cells(r, 6).Value))
            If TeacherTeachesGrade(gt, targetGrade) Then
                Dim zCode As String
                zCode = Trim$(CStr(wsZero.Cells(r, 2).Value))
                If Len(zCode) > 0 And Not zeroCodes.Exists(zCode) Then
                    Dim zName As String
                    zName = Trim$(CStr(wsZero.Cells(r, 3).Value) & " " & CStr(wsZero.Cells(r, 4).Value))
                    zeroCodes.Add zCode, True
                    zeroNames.Add zCode, IIf(Len(Trim$(zName)) > 0, Trim$(zName), zCode)
                End If
            End If
        End If
    Next r

    ' Write report to Dashboard below row 15
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets(S_DASHBOARD)

    Dim lastDash As Long
    lastDash = LastUsedRow(wsDash)
    If lastDash >= 16 Then
        wsDash.Rows("16:" & lastDash).Clear
    End If

    Dim dRow As Long
    dRow = 16

    With wsDash.Cells(dRow, 1)
        .Value = "GRADE REPORT — Year " & targetGrade
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(31, 78, 121)
    End With
    dRow = dRow + 1

    ' Top 3 leaders (all-time cumulative)
    With wsDash.Cells(dRow, 1)
        .Value = "Top Teachers (All Time — Year " & targetGrade & ")"
        .Font.Bold = True
    End With
    dRow = dRow + 1

    If totals.Count = 0 Then
        wsDash.Cells(dRow, 1).Value = "No data found for Year " & targetGrade & "."
        dRow = dRow + 1
    Else
        Dim dirInfo As Object
        Set dirInfo = GetTeacherDirectoryRows()
        Dim sorted As Variant
        sorted = SortDictByValue(totals)
        Dim maxI As Long, i As Long
        maxI = IIf(UBound(sorted) >= 2, 2, UBound(sorted))
        For i = 0 To maxI
            Dim tCode As String
            tCode = CStr(sorted(i)(0))
            Dim tName As String
            tName = Trim$(DirField(dirInfo, tCode, "FirstName") & " " & DirField(dirInfo, tCode, "LastName"))
            If Len(Trim$(tName)) = 0 Then tName = tCode
            wsDash.Cells(dRow, 1).Value = i + 1
            wsDash.Cells(dRow, 2).Value = tName
            wsDash.Cells(dRow, 3).Value = sorted(i)(1) & " pts"
            Select Case i + 1
                Case 1: wsDash.Range(wsDash.Cells(dRow, 1), wsDash.Cells(dRow, 3)).Interior.Color = RGB(255, 215, 0)
                Case 2: wsDash.Range(wsDash.Cells(dRow, 1), wsDash.Cells(dRow, 3)).Interior.Color = RGB(192, 192, 192)
                Case 3: wsDash.Range(wsDash.Cells(dRow, 1), wsDash.Cells(dRow, 3)).Interior.Color = RGB(205, 127, 50)
            End Select
            dRow = dRow + 1
        Next i
    End If

    dRow = dRow + 1

    ' Zero givers for this grade (latest week or all-time if no week exists)
    Dim zeroHeading As String
    zeroHeading = "Zero Givers — Year " & targetGrade
    If Len(latestWk) > 0 Then zeroHeading = zeroHeading & " (" & latestWk & ")"
    With wsDash.Cells(dRow, 1)
        .Value = zeroHeading
        .Font.Bold = True
    End With
    dRow = dRow + 1

    If zeroNames.Count = 0 Then
        wsDash.Cells(dRow, 1).Value = "None — all Year " & targetGrade & " teachers gave Beaches Bucks!"
        dRow = dRow + 1
    Else
        Dim zk As Variant
        For Each zk In zeroNames.Keys
            wsDash.Cells(dRow, 1).Value = zeroNames(zk)
            wsDash.Cells(dRow, 2).Value = CStr(zk)
            wsDash.Range(wsDash.Cells(dRow, 1), wsDash.Cells(dRow, 2)).Interior.Color = RGB(255, 199, 206)
            dRow = dRow + 1
        Next zk
    End If

    wsDash.Columns("A:D").AutoFit
    wsDash.Activate
End Sub

' =============================================================
' CLEAR / IMPORT
' =============================================================

' MasterLog, ZeroGivers, Leaderboard, NonContactSkipped persist — excluded here
Private Sub ClearOutputSheets()
    Dim n As Variant
    For Each n In Array(S_RAW, S_CLEAN, S_REVIEW, S_PREVIEW, S_GRADE, S_MISSING)
        ClearSheet CStr(n)
    Next n
End Sub

Private Sub ClearSheet(ByVal shName As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(shName).Cells.Clear
End Sub

Private Sub ImportCsvToRaw(ByVal src As String)
    Workbooks.OpenText Filename:=src, DataType:=xlDelimited, Comma:=True, Local:=True
    ActiveWorkbook.Worksheets(1).UsedRange.Copy _
        Destination:=ThisWorkbook.Worksheets(S_RAW).Range("A1")
    ActiveWorkbook.Close SaveChanges:=False
    FormatHeader ThisWorkbook.Worksheets(S_RAW)
End Sub

' =============================================================
' PROCESS RAW -> CLEAN / REVIEW
' =============================================================

Private Sub ProcessRawLog(ByVal src As String)
    Dim wsRaw As Worksheet, wsClean As Worksheet, wsRev As Worksheet
    Set wsRaw   = ThisWorkbook.Worksheets(S_RAW)
    Set wsClean = ThisWorkbook.Worksheets(S_CLEAN)
    Set wsRev   = ThisWorkbook.Worksheets(S_REVIEW)

    Dim hdrs As Variant
    hdrs = Array("SourceFile", "UTCDate", "LocalDate", "SchoolTerm", "SchoolWeek", "WeekLabel", _
                 "StudentName", "StudentYear", "HouseClass", "ClassRaw", "ClassCount", _
                 "AssignedBy", "Points", "ReasonComment", "PN", "IDWeb", "DedupKey")
    WriteHeaders wsClean, hdrs
    WriteHeaders wsRev, AppendToArray(hdrs, "ReviewReason")

    Dim cDate As Long, cStudent As Long, cClass As Long, cBy As Long, cPts As Long
    Dim cReason As Long, cPN As Long, cIDWeb As Long
    cDate    = FindHeader(wsRaw, "Date")
    cStudent = FindHeader(wsRaw, "Student Name")
    cClass   = FindHeader(wsRaw, "Class")
    cBy      = FindHeader(wsRaw, "Assigned By")
    cPts     = FindHeader(wsRaw, "Points")
    cReason  = FindHeader(wsRaw, "Reason/Comment")
    cPN      = FindHeader(wsRaw, "PN")
    cIDWeb   = FindHeader(wsRaw, "IDWeb")

    If cDate = 0 Or cStudent = 0 Or cClass = 0 Or cBy = 0 Or cPts = 0 Then
        Err.Raise vbObjectError + 100, , _
            "Required CSV headers not found. Expected: Date, Student Name, Class, Assigned By, Points."
    End If

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    Dim filterGrade As String
    filterGrade = UCase$(Trim$(GetSetting("FilterGrade", "")))

    Dim lastRow As Long, lastCol As Long, r As Long
    lastRow = LastUsedRow(wsRaw)
    lastCol = LastUsedCol(wsRaw)

    Dim cleanRow As Long, revRow As Long
    cleanRow = 2
    revRow   = 2

    For r = 2 To lastRow
        Dim dKey As String
        dKey = BuildRowKey(wsRaw, r, lastCol)
        If Not seen.Exists(dKey) Then
            seen.Add dKey, True

            Dim utcTxt As String, localD As Date
            utcTxt = CStr(wsRaw.Cells(r, cDate).Value)
            localD = ParseISOToBrisbaneDate(utcTxt)

            Dim sName As String, sYear As String, hClass As String
            ParseStudent CStr(wsRaw.Cells(r, cStudent).Value), sName, sYear, hClass

            If Len(filterGrade) > 0 And Len(sYear) > 0 Then
                If UCase$(Trim$(sYear)) <> filterGrade Then GoTo NextRow
            End If

            Dim assignedBy As String, pts As Double
            assignedBy = Trim$(CStr(wsRaw.Cells(r, cBy).Value))
            pts        = Val(wsRaw.Cells(r, cPts).Value)

            Dim tgtWs As Worksheet, tgtRow As Long
            If pts < 0 Then
                Set tgtWs = wsRev
                tgtRow    = revRow
                revRow    = revRow + 1
            Else
                Set tgtWs = wsClean
                tgtRow    = cleanRow
                cleanRow  = cleanRow + 1
            End If

            tgtWs.Cells(tgtRow, 1).Value  = Dir(src)
            tgtWs.Cells(tgtRow, 2).Value  = utcTxt
            tgtWs.Cells(tgtRow, 3).Value  = localD
            tgtWs.Cells(tgtRow, 3).NumberFormat = "dd/mm/yyyy"
            tgtWs.Cells(tgtRow, 4).Value  = GetSchoolTerm(localD)
            tgtWs.Cells(tgtRow, 5).Value  = GetSchoolWeek(localD)
            tgtWs.Cells(tgtRow, 6).Value  = GetWeekLabel(localD)
            tgtWs.Cells(tgtRow, 7).Value  = sName
            tgtWs.Cells(tgtRow, 8).Value  = sYear
            tgtWs.Cells(tgtRow, 9).Value  = hClass
            tgtWs.Cells(tgtRow, 10).Value = CStr(wsRaw.Cells(r, cClass).Value)
            tgtWs.Cells(tgtRow, 11).Value = CountClasses(CStr(wsRaw.Cells(r, cClass).Value))
            tgtWs.Cells(tgtRow, 12).Value = assignedBy
            tgtWs.Cells(tgtRow, 13).Value = pts
            tgtWs.Cells(tgtRow, 14).Value = IIf(cReason > 0, CStr(wsRaw.Cells(r, cReason).Value), "")
            tgtWs.Cells(tgtRow, 15).Value = IIf(cPN > 0, wsRaw.Cells(r, cPN).Value, "")
            tgtWs.Cells(tgtRow, 16).Value = IIf(cIDWeb > 0, wsRaw.Cells(r, cIDWeb).Value, "")
            tgtWs.Cells(tgtRow, 17).Value = dKey
            If pts < 0 Then tgtWs.Cells(tgtRow, 18).Value = "Negative points — review required"
        End If
NextRow:
    Next r

    FormatHeader wsClean
    FormatHeader wsRev
End Sub

' =============================================================
' AUTO-FILL GRADES TAUGHT
' =============================================================

' Scans CleanedLog to detect which year levels each teacher gave bucks to.
' Merges detected grades with any manually entered grades in TeacherDirectory col H.
Private Sub AutoFillGradesTaught()
    Dim wsClean As Worksheet
    Set wsClean = ThisWorkbook.Worksheets(S_CLEAN)

    Dim gradeMap As Object
    Set gradeMap = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsClean)
    For r = 2 To lastRow
        Dim tc As String, yr As String
        tc = Trim$(CStr(wsClean.Cells(r, 12).Value))
        yr = Trim$(CStr(wsClean.Cells(r, 8).Value))
        If Len(tc) > 0 And Len(yr) > 0 Then
            If Not gradeMap.Exists(tc) Then
                Dim newSet As Object
                Set newSet = CreateObject("Scripting.Dictionary")
                gradeMap.Add tc, newSet
            End If
            Dim normYr As String
            normYr = NormalizeGrade(yr)
            If Len(normYr) > 0 And Not gradeMap(tc).Exists(normYr) Then
                gradeMap(tc).Add normYr, True
            End If
        End If
    Next r

    Dim wsDir As Worksheet
    Set wsDir = ThisWorkbook.Worksheets(S_DIRECTORY)
    lastRow = LastUsedRow(wsDir)
    For r = 2 To lastRow
        Dim code As String
        code = Trim$(CStr(wsDir.Cells(r, 2).Value))
        If Len(code) = 0 Or Not gradeMap.Exists(code) Then GoTo NextDirRow

        Dim merged As Object
        Set merged = CreateObject("Scripting.Dictionary")

        ' Preserve manually entered grades
        Dim existing As String
        existing = Trim$(CStr(wsDir.Cells(r, 8).Value))
        If Len(existing) > 0 Then
            Dim exParts As Variant, ep As Variant
            exParts = Split(existing, ",")
            For Each ep In exParts
                Dim en As String
                en = NormalizeGrade(Trim$(CStr(ep)))
                If Len(en) > 0 And Not merged.Exists(en) Then merged.Add en, True
            Next ep
        End If

        ' Merge in detected grades
        Dim g As Variant
        For Each g In gradeMap(code).Keys
            If Not merged.Exists(CStr(g)) Then merged.Add CStr(g), True
        Next g

        If merged.Count = 0 Then GoTo NextDirRow

        ' Sort numerically and join
        Dim gradeArr() As String
        ReDim gradeArr(0 To merged.Count - 1)
        Dim idx As Long
        idx = 0
        For Each g In merged.Keys
            gradeArr(idx) = CStr(g)
            idx = idx + 1
        Next g
        Dim ii As Long, jj As Long, tmp As String
        For ii = 0 To UBound(gradeArr) - 1
            For jj = ii + 1 To UBound(gradeArr)
                If Val(gradeArr(jj)) < Val(gradeArr(ii)) Then
                    tmp = gradeArr(ii)
                    gradeArr(ii) = gradeArr(jj)
                    gradeArr(jj) = tmp
                End If
            Next jj
        Next ii

        wsDir.Cells(r, 8).Value = Join(gradeArr, ", ")
NextDirRow:
    Next r
End Sub

' =============================================================
' SUMMARIES  — append mode, dedup by source filename
' =============================================================

Private Sub BuildSummaries(ByVal src As String)
    Dim wsClean As Worksheet, wsMaster As Worksheet
    Set wsClean  = ThisWorkbook.Worksheets(S_CLEAN)
    Set wsMaster = ThisWorkbook.Worksheets(S_MASTER)

    Dim masterHdrs As Variant
    masterHdrs = Array("RunTimestamp", "SourceFile", "WeekLabel", "TeacherCode", _
                        "YearLevel", "TotalPositivePoints", "RowsCount")
    EnsureHeaders wsMaster, masterHdrs

    ' Remove any existing rows for this source file before appending (safe re-run)
    DeleteRowsWhere wsMaster, 2, Dir(src)

    Dim d As Object, rowCnt As Object
    Set d      = CreateObject("Scripting.Dictionary")
    Set rowCnt = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsClean)

    For r = 2 To lastRow
        Dim pts As Double
        pts = Val(wsClean.Cells(r, 13).Value)
        If pts > 0 Then
            Dim key As String
            key = CStr(wsClean.Cells(r, 12).Value) & Chr(30) & _
                  CStr(wsClean.Cells(r, 8).Value)  & Chr(30) & _
                  CStr(wsClean.Cells(r, 6).Value)
            If Not d.Exists(key) Then
                d.Add key, 0#
                rowCnt.Add key, 0&
            End If
            d(key)      = d(key) + pts
            rowCnt(key) = rowCnt(key) + 1
        End If
    Next r

    Dim outRow As Long
    outRow = LastUsedRow(wsMaster) + 1
    Dim k As Variant, parts As Variant
    For Each k In d.Keys
        parts = Split(CStr(k), Chr(30))
        wsMaster.Cells(outRow, 1).Value = Now
        wsMaster.Cells(outRow, 2).Value = Dir(src)
        wsMaster.Cells(outRow, 3).Value = parts(2)
        wsMaster.Cells(outRow, 4).Value = parts(0)
        wsMaster.Cells(outRow, 5).Value = parts(1)
        wsMaster.Cells(outRow, 6).Value = d(k)
        wsMaster.Cells(outRow, 7).Value = rowCnt(k)
        outRow = outRow + 1
    Next k

    BuildGradeSummary
    BuildMissingTeachers
    FormatHeader wsMaster
End Sub

Private Sub BuildGradeSummary()
    Dim wsMaster As Worksheet, wsGrade As Worksheet
    Set wsMaster = ThisWorkbook.Worksheets(S_MASTER)
    Set wsGrade  = ThisWorkbook.Worksheets(S_GRADE)

    Dim combo As Object
    Set combo = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsMaster)
    For r = 2 To lastRow
        Dim key As String
        key = CStr(wsMaster.Cells(r, 3).Value) & Chr(30) & _
              CStr(wsMaster.Cells(r, 5).Value) & Chr(30) & _
              CStr(wsMaster.Cells(r, 4).Value)
        If Not combo.Exists(key) Then combo.Add key, 0#
        combo(key) = combo(key) + Val(wsMaster.Cells(r, 6).Value)
    Next r

    Dim groups As Object
    Set groups = CreateObject("Scripting.Dictionary")
    Dim k As Variant, parts As Variant, gKey As String
    For Each k In combo.Keys
        parts = Split(CStr(k), Chr(30))
        gKey  = parts(0) & Chr(30) & parts(1)
        If Not groups.Exists(gKey) Then
            Dim newGrp As Object
            Set newGrp = CreateObject("Scripting.Dictionary")
            groups.Add gKey, newGrp
        End If
        groups(gKey)(parts(2)) = combo(k)
    Next k

    WriteHeaders wsGrade, Array("WeekLabel", "YearLevel", "Rank", "TeacherCode", "TotalPositivePoints")
    Dim outRow As Long
    outRow = 2
    Dim g As Variant
    For Each g In groups.Keys
        parts = Split(CStr(g), Chr(30))
        Dim sorted As Variant
        sorted = SortDictByValue(groups(g))
        Dim i As Long
        For i = LBound(sorted) To UBound(sorted)
            wsGrade.Cells(outRow, 1).Value = parts(0)
            wsGrade.Cells(outRow, 2).Value = parts(1)
            wsGrade.Cells(outRow, 3).Value = i + 1
            wsGrade.Cells(outRow, 4).Value = sorted(i)(0)
            wsGrade.Cells(outRow, 5).Value = sorted(i)(1)
            outRow = outRow + 1
        Next i
    Next g
    FormatHeader wsGrade
End Sub

' =============================================================
' LEADERBOARD  — append mode, dedup by WeekLabel
' =============================================================

Private Sub BuildLeaderboard()
    Dim wsLead As Worksheet, wsClean As Worksheet
    Set wsLead  = ThisWorkbook.Worksheets(S_LEADERBOARD)
    Set wsClean = ThisWorkbook.Worksheets(S_CLEAN)

    Dim leaderHdrs As Variant
    leaderHdrs = Array("Scope", "WeekLabel", "Rank", "TeacherCode", "FirstName", _
                        "LastName", "TotalPositivePoints", "StudentsRewarded", "IsTopOverall")
    EnsureHeaders wsLead, leaderHdrs

    ' Remove rows for all weeks in this run before appending (safe re-run)
    Dim allWeeks As Object
    Set allWeeks = GetWeekLabelsFromCleaned()
    Dim wk As Variant
    For Each wk In allWeeks.Keys
        DeleteRowsWhere wsLead, 2, CStr(wk)
    Next wk

    Dim byOverall As Object, byGrade As Object
    Set byOverall = CreateObject("Scripting.Dictionary")
    Set byGrade   = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsClean)
    For r = 2 To lastRow
        Dim teacher As String, yr As String, wl As String, pts As Double
        teacher = CStr(wsClean.Cells(r, 12).Value)
        yr      = CStr(wsClean.Cells(r, 8).Value)
        wl      = CStr(wsClean.Cells(r, 6).Value)
        pts     = Val(wsClean.Cells(r, 13).Value)
        If pts > 0 And Len(teacher) > 0 Then
            Dim oKey As String, gKey As String
            oKey = wl & Chr(30) & teacher
            gKey = wl & Chr(30) & yr & Chr(30) & teacher
            If Not byOverall.Exists(oKey) Then byOverall.Add oKey, 0#
            If Not byGrade.Exists(gKey) Then byGrade.Add gKey, 0#
            byOverall(oKey) = byOverall(oKey) + pts
            byGrade(gKey)   = byGrade(gKey) + pts
        End If
    Next r

    Dim dirInfo As Object
    Set dirInfo = GetTeacherDirectoryRows()

    Dim weekGroups As Object
    Set weekGroups = CreateObject("Scripting.Dictionary")
    Dim k As Variant, parts As Variant
    For Each k In byOverall.Keys
        parts = Split(CStr(k), Chr(30))
        If Not weekGroups.Exists(parts(0)) Then
            Dim newWG As Object
            Set newWG = CreateObject("Scripting.Dictionary")
            weekGroups.Add parts(0), newWG
        End If
        weekGroups(parts(0))(parts(1)) = byOverall(k)
    Next k

    Dim gradeGroups As Object
    Set gradeGroups = CreateObject("Scripting.Dictionary")
    For Each k In byGrade.Keys
        parts = Split(CStr(k), Chr(30))
        Dim ggKey As String
        ggKey = parts(0) & Chr(30) & parts(1)
        If Not gradeGroups.Exists(ggKey) Then
            Dim newGG As Object
            Set newGG = CreateObject("Scripting.Dictionary")
            gradeGroups.Add ggKey, newGG
        End If
        gradeGroups(ggKey)(parts(2)) = byGrade(k)
    Next k

    Dim outRow As Long
    outRow = LastUsedRow(wsLead) + 1

    Dim w As Variant
    For Each w In weekGroups.Keys
        Dim sortedO As Variant
        sortedO = SortDictByValue(weekGroups(w))
        Dim i As Long, maxI As Long
        maxI = IIf(UBound(sortedO) >= 2, 2, UBound(sortedO))
        For i = 0 To maxI
            Dim tCode As String
            tCode = CStr(sortedO(i)(0))
            wsLead.Cells(outRow, 1).Value = "Overall"
            wsLead.Cells(outRow, 2).Value = CStr(w)
            wsLead.Cells(outRow, 3).Value = i + 1
            wsLead.Cells(outRow, 4).Value = tCode
            wsLead.Cells(outRow, 5).Value = DirField(dirInfo, tCode, "FirstName")
            wsLead.Cells(outRow, 6).Value = DirField(dirInfo, tCode, "LastName")
            wsLead.Cells(outRow, 7).Value = sortedO(i)(1)
            wsLead.Cells(outRow, 9).Value = "YES"
            outRow = outRow + 1
        Next i
    Next w

    Dim gg As Variant
    For Each gg In gradeGroups.Keys
        parts = Split(CStr(gg), Chr(30))
        Dim sortedG As Variant
        sortedG = SortDictByValue(gradeGroups(gg))
        maxI = IIf(UBound(sortedG) >= 2, 2, UBound(sortedG))
        For i = 0 To maxI
            tCode = CStr(sortedG(i)(0))
            wsLead.Cells(outRow, 1).Value = "Year " & parts(1)
            wsLead.Cells(outRow, 2).Value = parts(0)
            wsLead.Cells(outRow, 3).Value = i + 1
            wsLead.Cells(outRow, 4).Value = tCode
            wsLead.Cells(outRow, 5).Value = DirField(dirInfo, tCode, "FirstName")
            wsLead.Cells(outRow, 6).Value = DirField(dirInfo, tCode, "LastName")
            wsLead.Cells(outRow, 7).Value = sortedG(i)(1)
            wsLead.Cells(outRow, 9).Value = ""
            outRow = outRow + 1
        Next i
    Next gg

    FormatHeader wsLead
    ColorLeaderboardRows wsLead
End Sub

Private Sub ColorLeaderboardRows(ByVal ws As Worksheet)
    Dim lr As Long, r As Long
    lr = LastUsedRow(ws)
    If lr < 2 Then Exit Sub
    For r = 2 To lr
        Dim rk As Long
        rk = Val(ws.Cells(r, 3).Value)
        Select Case rk
            Case 1: ws.Range(ws.Cells(r, 1), ws.Cells(r, 9)).Interior.Color = RGB(255, 215, 0)
            Case 2: ws.Range(ws.Cells(r, 1), ws.Cells(r, 9)).Interior.Color = RGB(192, 192, 192)
            Case 3: ws.Range(ws.Cells(r, 1), ws.Cells(r, 9)).Interior.Color = RGB(205, 127, 50)
        End Select
    Next r
End Sub

' =============================================================
' ZERO GIVERS  — append mode, dedup by WeekLabel, tracks WeeksAtZero streak
' =============================================================

Private Sub BuildZeroGivers()
    Dim wsZero As Worksheet, wsClean As Worksheet
    Set wsZero  = ThisWorkbook.Worksheets(S_ZERO)
    Set wsClean = ThisWorkbook.Worksheets(S_CLEAN)

    Dim zeroHdrs As Variant
    zeroHdrs = Array("WeekLabel", "TeacherCode", "FirstName", "LastName", _
                     "Email", "GradesTaught", "WeeksAtZero", "ActionNeeded")
    EnsureHeaders wsZero, zeroHdrs

    Dim allWeeks As Object
    Set allWeeks = GetWeekLabelsFromCleaned()

    ' Remove rows for all weeks in this run before appending (safe re-run)
    Dim wk As Variant
    For Each wk In allWeeks.Keys
        DeleteRowsWhere wsZero, 1, CStr(wk)
    Next wk

    Dim gave As Object
    Set gave = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsClean)
    For r = 2 To lastRow
        Dim gk As String
        gk = CStr(wsClean.Cells(r, 12).Value) & Chr(30) & CStr(wsClean.Cells(r, 6).Value)
        If Not gave.Exists(gk) Then gave.Add gk, True
    Next r

    Dim dirInfo As Object
    Set dirInfo = GetTeacherDirectoryRows()

    Dim outRow As Long
    outRow = LastUsedRow(wsZero) + 1

    Dim code As Variant
    For Each code In dirInfo.Keys
        If UCase$(Trim$(dirInfo(code)("Contact"))) = "YES" Then
            For Each wk In allWeeks.Keys
                If Not gave.Exists(CStr(code) & Chr(30) & CStr(wk)) Then
                    ' Count prior zero-giver entries for this teacher to calculate streak
                    Dim weeksAtZero As Long
                    weeksAtZero = CountTeacherInSheet(wsZero, 2, CStr(code)) + 1

                    Dim actionNeeded As String
                    If weeksAtZero >= 3 Then
                        actionNeeded = "ACTION REQUIRED — " & weeksAtZero & " weeks at zero"
                    ElseIf weeksAtZero = 2 Then
                        actionNeeded = "Second week — follow up needed"
                    Else
                        actionNeeded = "Draft reminder email"
                    End If

                    wsZero.Cells(outRow, 1).Value = CStr(wk)
                    wsZero.Cells(outRow, 2).Value = CStr(code)
                    wsZero.Cells(outRow, 3).Value = dirInfo(code)("FirstName")
                    wsZero.Cells(outRow, 4).Value = dirInfo(code)("LastName")
                    wsZero.Cells(outRow, 5).Value = dirInfo(code)("Email")
                    wsZero.Cells(outRow, 6).Value = dirInfo(code)("GradesTaught")
                    wsZero.Cells(outRow, 7).Value = weeksAtZero
                    wsZero.Cells(outRow, 8).Value = actionNeeded
                    outRow = outRow + 1
                End If
            Next wk
        End If
    Next code

    FormatHeader wsZero

    Dim lr As Long
    lr = LastUsedRow(wsZero)
    If lr >= 2 Then
        wsZero.Range(wsZero.Cells(2, 1), wsZero.Cells(lr, 8)).Interior.Color = RGB(255, 199, 206)
    End If
End Sub

' =============================================================
' PREVIEW  — reminder rows (red) + optional recognition rows (green)
' NonContactSkipped persists as one row per teacher (RunsSkipped increments)
' =============================================================

Private Sub BuildPreview()
    Dim wsPreview As Worksheet, wsSkipped As Worksheet
    Set wsPreview = ThisWorkbook.Worksheets(S_PREVIEW)
    Set wsSkipped = ThisWorkbook.Worksheets(S_SKIPPED)

    WriteHeaders wsPreview, Array("Include?", "Drafted?", "EmailType", "WeekLabel", "TeacherCode", _
                                   "FirstName", "LastName", "Email", "GradesTaught", "TotalPoints", _
                                   "Threshold", "Subject", "BodyPreview")

    ' NonContactSkipped persists — ensure headers without clearing
    EnsureHeaders wsSkipped, Array("TeacherCode", "DisplayName", "GradesTaught", _
                                    "RunsSkipped", "ExclusionReason", "FirstSeen")

    Dim threshold As Double
    threshold = Val(GetSetting("MinimumWeeklyPoints", "1"))

    Dim sendRecognition As Boolean
    sendRecognition = (UCase$(Trim$(GetSetting("SendTopRecognition", "FALSE"))) = "TRUE")

    Dim dirInfo As Object
    Set dirInfo = GetTeacherDirectoryRows()
    Dim totals As Object
    Set totals = GetTeacherWeekTotals()
    Dim weekLabels As Object
    Set weekLabels = GetWeekLabelsFromCleaned()

    Dim top3 As Object
    Set top3 = CreateObject("Scripting.Dictionary")
    If sendRecognition Then
        Dim wsLead As Worksheet
        Set wsLead = ThisWorkbook.Worksheets(S_LEADERBOARD)
        Dim lr As Long, rr As Long
        lr = LastUsedRow(wsLead)
        For rr = 2 To lr
            If CStr(wsLead.Cells(rr, 1).Value) = "Overall" Then
                If Val(wsLead.Cells(rr, 3).Value) <= 3 Then
                    Dim t3k As String
                    t3k = CStr(wsLead.Cells(rr, 2).Value) & Chr(30) & CStr(wsLead.Cells(rr, 4).Value)
                    top3(t3k) = Val(wsLead.Cells(rr, 3).Value)
                End If
            End If
        Next rr
    End If

    Dim outRow As Long
    outRow = 2

    Dim code As Variant
    For Each code In dirInfo.Keys
        Dim contactFlag As String
        contactFlag = UCase$(Trim$(dirInfo(code)("Contact")))

        If contactFlag = "YES" Then
            Dim fn As String, ln As String, em As String, grades As String
            fn     = dirInfo(code)("FirstName")
            ln     = dirInfo(code)("LastName")
            em     = dirInfo(code)("Email")
            grades = dirInfo(code)("GradesTaught")

            Dim wk As Variant
            For Each wk In weekLabels.Keys
                Dim tKey As String
                tKey = CStr(code) & Chr(30) & CStr(wk)
                Dim totalPts As Double
                totalPts = IIf(totals.Exists(tKey), totals(tKey), 0)

                Dim recKey As String
                recKey = CStr(wk) & Chr(30) & CStr(code)

                If totalPts < threshold Then
                    Dim eType As String
                    eType = IIf(totalPts = 0, "Zero Reminder", "Low Reminder")
                    WritePreviewRow wsPreview, outRow, eType, CStr(wk), CStr(code), fn, ln, em, grades, totalPts, threshold
                    If totalPts = 0 Then
                        wsPreview.Range(wsPreview.Cells(outRow, 1), wsPreview.Cells(outRow, 13)).Interior.Color = RGB(255, 199, 206)
                    End If
                    outRow = outRow + 1

                ElseIf sendRecognition And top3.Exists(recKey) Then
                    WritePreviewRow wsPreview, outRow, "Top " & top3(recKey) & " Recognition", _
                        CStr(wk), CStr(code), fn, ln, em, grades, totalPts, threshold
                    wsPreview.Range(wsPreview.Cells(outRow, 1), wsPreview.Cells(outRow, 13)).Interior.Color = RGB(198, 239, 206)
                    outRow = outRow + 1
                End If
            Next wk

        Else
            ' Accumulate one row per teacher — increment RunsSkipped on repeat runs
            Dim existRow As Long
            existRow = FindRowByValue(wsSkipped, 1, CStr(code))
            If existRow > 0 Then
                wsSkipped.Cells(existRow, 3).Value = dirInfo(code)("GradesTaught")
                wsSkipped.Cells(existRow, 4).Value = Val(wsSkipped.Cells(existRow, 4).Value) + 1
            Else
                Dim skipRow As Long
                skipRow = LastUsedRow(wsSkipped) + 1
                wsSkipped.Cells(skipRow, 1).Value = CStr(code)
                wsSkipped.Cells(skipRow, 2).Value = dirInfo(code)("DisplayName")
                wsSkipped.Cells(skipRow, 3).Value = dirInfo(code)("GradesTaught")
                wsSkipped.Cells(skipRow, 4).Value = 1
                wsSkipped.Cells(skipRow, 5).Value = IIf(Len(dirInfo(code)("ExclusionReason")) > 0, _
                                                        dirInfo(code)("ExclusionReason"), "Contact? is not Yes")
                wsSkipped.Cells(skipRow, 6).Value = Format(Now, "dd/mm/yyyy")
            End If
        End If
    Next code

    FormatHeader wsPreview
    FormatHeader wsSkipped
End Sub

Private Sub WritePreviewRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal eType As String, _
    ByVal wkLabel As String, ByVal code As String, ByVal fn As String, ByVal ln As String, _
    ByVal em As String, ByVal grades As String, ByVal totalPts As Double, ByVal threshold As Double)
    ws.Cells(rowNum, 1).Value  = "Y"
    ws.Cells(rowNum, 2).Value  = ""
    ws.Cells(rowNum, 3).Value  = eType
    ws.Cells(rowNum, 4).Value  = wkLabel
    ws.Cells(rowNum, 5).Value  = code
    ws.Cells(rowNum, 6).Value  = fn
    ws.Cells(rowNum, 7).Value  = ln
    ws.Cells(rowNum, 8).Value  = em
    ws.Cells(rowNum, 9).Value  = grades
    ws.Cells(rowNum, 10).Value = totalPts
    ws.Cells(rowNum, 11).Value = threshold
    ws.Cells(rowNum, 12).Value = BuildSubject(eType, wkLabel)
    ws.Cells(rowNum, 13).Value = BuildBodyPlain(eType, fn, wkLabel, totalPts)
End Sub

' =============================================================
' EMAIL BUILDERS
' =============================================================

Private Function BuildSubject(ByVal eType As String, ByVal weekLabel As String) As String
    Dim prefix As String
    prefix = GetSetting("EmailSubjectPrefix", "Beaches Bucks")
    Select Case eType
        Case "Zero Reminder":    BuildSubject = prefix & " — Reminder: " & weekLabel
        Case "Low Reminder":     BuildSubject = prefix & " — Follow-up: " & weekLabel
        Case Else:               BuildSubject = prefix & " — Great work! " & weekLabel
    End Select
End Function

Private Function BuildBodyPlain(ByVal eType As String, ByVal fn As String, _
    ByVal weekLabel As String, ByVal total As Double) As String
    If Len(Trim$(fn)) = 0 Then fn = "there"
    Select Case eType
        Case "Zero Reminder"
            BuildBodyPlain = "Hi " & fn & "," & vbCrLf & vbCrLf & _
                "I noticed you haven't recorded any Beaches Bucks for " & weekLabel & ". " & _
                "This is just a friendly check-in — if you need help getting started or there's been a technical issue, I'm happy to assist." & _
                vbCrLf & vbCrLf & "Kind Regards," & vbCrLf & GetSetting("SenderName", "Hayden Worlein")
        Case "Low Reminder"
            BuildBodyPlain = "Hi " & fn & "," & vbCrLf & vbCrLf & _
                "Your Beaches Bucks total for " & weekLabel & " was " & total & ". " & _
                "This is a friendly reminder in case it slipped your mind — or if you need any support, I'm happy to help." & _
                vbCrLf & vbCrLf & "Kind Regards," & vbCrLf & GetSetting("SenderName", "Hayden Worlein")
        Case Else
            BuildBodyPlain = "Hi " & fn & "," & vbCrLf & vbCrLf & _
                "I just wanted to let you know — you were in the top 3 for Beaches Bucks this week (" & weekLabel & ") with " & total & " points. " & _
                "Thank you for the great work recognising students!" & _
                vbCrLf & vbCrLf & "Kind Regards," & vbCrLf & GetSetting("SenderName", "Hayden Worlein")
    End Select
End Function

Private Function BuildBodyHtml(ByVal eType As String, ByVal fn As String, _
    ByVal weekLabel As String, ByVal total As Double) As String
    If Len(Trim$(fn)) = 0 Then fn = "there"
    Select Case eType
        Case "Zero Reminder"
            BuildBodyHtml = "<p>Hi " & HtmlEncode(fn) & ",</p>" & _
                "<p>I noticed you haven&rsquo;t recorded any Beaches Bucks for <strong>" & HtmlEncode(weekLabel) & "</strong>. " & _
                "This is just a friendly check-in &mdash; if you need help getting started or there&rsquo;s been a technical issue, I&rsquo;m happy to assist.</p>" & _
                "<p>Kind Regards,<br>" & HtmlEncode(GetSetting("SenderName", "Hayden Worlein")) & "</p>"
        Case "Low Reminder"
            BuildBodyHtml = "<p>Hi " & HtmlEncode(fn) & ",</p>" & _
                "<p>Your Beaches Bucks total for <strong>" & HtmlEncode(weekLabel) & "</strong> was <strong>" & total & "</strong>. " & _
                "This is a friendly reminder in case it slipped your mind &mdash; or if you need any support, I&rsquo;m happy to help.</p>" & _
                "<p>Kind Regards,<br>" & HtmlEncode(GetSetting("SenderName", "Hayden Worlein")) & "</p>"
        Case Else
            BuildBodyHtml = "<p>Hi " & HtmlEncode(fn) & ",</p>" & _
                "<p>I just wanted to let you know &mdash; you were in the <strong>top 3</strong> for Beaches Bucks this week " & _
                "(<strong>" & HtmlEncode(weekLabel) & "</strong>) with <strong>" & total & " points</strong>. " & _
                "Thank you for the great work recognising students!</p>" & _
                "<p>Kind Regards,<br>" & HtmlEncode(GetSetting("SenderName", "Hayden Worlein")) & "</p>"
    End Select
End Function

Private Sub CreateDraft(ByVal olApp As Object, ByVal ws As Worksheet, ByVal rowNum As Long)
    Dim mail As Object
    Set mail = olApp.CreateItem(0)

    Dim eType As String, fn As String, wl As String, pts As Double
    eType = CStr(ws.Cells(rowNum, 3).Value)
    fn    = CStr(ws.Cells(rowNum, 6).Value)
    wl    = CStr(ws.Cells(rowNum, 4).Value)
    pts   = Val(ws.Cells(rowNum, 10).Value)

    mail.To      = CStr(ws.Cells(rowNum, 8).Value)
    mail.Subject = CStr(ws.Cells(rowNum, 12).Value)

    Dim htmlBody As String
    htmlBody = BuildBodyHtml(eType, fn, wl, pts)

    If UCase$(Trim$(GetSetting("UseOutlookDefaultSignature", "TRUE"))) = "TRUE" Then
        mail.Display
        mail.HTMLBody = htmlBody & mail.HTMLBody
        mail.Save
    Else
        mail.HTMLBody = htmlBody
        mail.Save
    End If
End Sub

' =============================================================
' MISSING TEACHERS
' =============================================================

Private Sub BuildMissingTeachers()
    Dim dirDict As Object
    Set dirDict = GetTeacherDirectoryDict()

    Dim wsClean As Worksheet, wsMissing As Worksheet
    Set wsClean   = ThisWorkbook.Worksheets(S_CLEAN)
    Set wsMissing = ThisWorkbook.Worksheets(S_MISSING)

    WriteHeaders wsMissing, Array("BeachesBucksCode", "FirstSeenSource", "FirstSeenWeek", _
                                   "TotalPositivePoints", "ActionNeeded")

    Dim totals As Object, firstWk As Object, firstSrc As Object
    Set totals   = CreateObject("Scripting.Dictionary")
    Set firstWk  = CreateObject("Scripting.Dictionary")
    Set firstSrc = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long, code As String
    lastRow = LastUsedRow(wsClean)
    For r = 2 To lastRow
        code = CStr(wsClean.Cells(r, 12).Value)
        If Len(code) > 0 And Not dirDict.Exists(code) Then
            If Not totals.Exists(code) Then
                totals.Add code, 0#
                firstWk.Add code, CStr(wsClean.Cells(r, 6).Value)
                firstSrc.Add code, CStr(wsClean.Cells(r, 1).Value)
            End If
            totals(code) = totals(code) + Val(wsClean.Cells(r, 13).Value)
        End If
    Next r

    Dim outRow As Long
    outRow = 2
    Dim k As Variant
    For Each k In totals.Keys
        wsMissing.Cells(outRow, 1).Value = k
        wsMissing.Cells(outRow, 2).Value = firstSrc(k)
        wsMissing.Cells(outRow, 3).Value = firstWk(k)
        wsMissing.Cells(outRow, 4).Value = totals(k)
        wsMissing.Cells(outRow, 5).Value = "Add to TeacherDirectory and set Contact? Yes or No"
        outRow = outRow + 1
    Next k
    FormatHeader wsMissing
End Sub

' =============================================================
' DASHBOARD  — rows 1-15 refreshed each run; row 16+ is grade report area
' =============================================================

Private Sub BuildDashboardSummary()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(S_DASHBOARD)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    ' Only clear the summary area — grade report below row 15 persists
    ws.Rows("1:15").Clear

    With ws.Range("A1")
        .Value = "Beaches Bucks Dashboard"
        .Font.Bold = True
        .Font.Size = 16
        .Font.Color = RGB(31, 78, 121)
    End With
    ws.Range("A2").Value = "Last refreshed: " & Format(Now, "dd/mm/yyyy hh:mm")

    Dim cleanRows As Long, zeroRows As Long, totalPts As Double
    cleanRows = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_CLEAN)) > 1, _
                    LastUsedRow(ThisWorkbook.Worksheets(S_CLEAN)) - 1, 0)
    zeroRows  = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_ZERO)) > 1, _
                    LastUsedRow(ThisWorkbook.Worksheets(S_ZERO)) - 1, 0)

    Dim wsClean As Worksheet
    Set wsClean = ThisWorkbook.Worksheets(S_CLEAN)
    Dim r As Long
    For r = 2 To LastUsedRow(wsClean)
        totalPts = totalPts + Val(wsClean.Cells(r, 13).Value)
    Next r

    ws.Range("A4").Value = "Total log rows (positive):"
    ws.Range("B4").Value = cleanRows
    ws.Range("A5").Value = "Total Beaches Bucks awarded:"
    ws.Range("B5").Value = totalPts
    ws.Range("A6").Value = "Zero-giver teacher-week count (all time):"
    ws.Range("B6").Value = zeroRows
    ws.Range("A7").Value = "Teachers in directory:"
    ws.Range("B7").Value = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_DIRECTORY)) > 1, _
                               LastUsedRow(ThisWorkbook.Worksheets(S_DIRECTORY)) - 1, 0)
    ws.Range("B4:B7").Font.Bold = True

    ws.Range("A9").Value = "TOP 3 OVERALL (this run)"
    ws.Range("A9").Font.Bold = True

    Dim wsLead As Worksheet
    Set wsLead = ThisWorkbook.Worksheets(S_LEADERBOARD)
    Dim dashRow As Long
    dashRow = 10
    ws.Cells(dashRow, 1).Value = "Rank"
    ws.Cells(dashRow, 2).Value = "Name"
    ws.Cells(dashRow, 3).Value = "Week"
    ws.Cells(dashRow, 4).Value = "Points"
    ws.Range(ws.Cells(dashRow, 1), ws.Cells(dashRow, 4)).Font.Bold = True
    dashRow = dashRow + 1

    Dim latestWk As String
    latestWk = GetLatestWeekLabel()

    Dim lr As Long, rr As Long
    lr = LastUsedRow(wsLead)
    For rr = 2 To lr
        If CStr(wsLead.Cells(rr, 1).Value) = "Overall" And _
           Val(wsLead.Cells(rr, 3).Value) <= 3 And _
           (Len(latestWk) = 0 Or CStr(wsLead.Cells(rr, 2).Value) = latestWk) Then
            Dim rk As Long
            rk = Val(wsLead.Cells(rr, 3).Value)
            ws.Cells(dashRow, 1).Value = rk
            ws.Cells(dashRow, 2).Value = Trim$(CStr(wsLead.Cells(rr, 5).Value) & " " & CStr(wsLead.Cells(rr, 6).Value))
            ws.Cells(dashRow, 3).Value = CStr(wsLead.Cells(rr, 2).Value)
            ws.Cells(dashRow, 4).Value = Val(wsLead.Cells(rr, 7).Value)
            Select Case rk
                Case 1: ws.Range(ws.Cells(dashRow, 1), ws.Cells(dashRow, 4)).Interior.Color = RGB(255, 215, 0)
                Case 2: ws.Range(ws.Cells(dashRow, 1), ws.Cells(dashRow, 4)).Interior.Color = RGB(192, 192, 192)
                Case 3: ws.Range(ws.Cells(dashRow, 1), ws.Cells(dashRow, 4)).Interior.Color = RGB(205, 127, 50)
            End Select
            dashRow = dashRow + 1
        End If
    Next rr

    ws.Columns("A:D").AutoFit
End Sub

' =============================================================
' HELPERS — directory, totals, week labels
' =============================================================

Private Function GetTeacherDirectoryDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet, lastRow As Long, r As Long, code As String
    Set ws = ThisWorkbook.Worksheets(S_DIRECTORY)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        code = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(code) > 0 Then d(code) = True
    Next r
    Set GetTeacherDirectoryDict = d
End Function

Private Function GetTeacherDirectoryRows() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet, lastRow As Long, r As Long, code As String
    Set ws = ThisWorkbook.Worksheets(S_DIRECTORY)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        code = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(code) > 0 Then
            Dim info As Object
            Set info = CreateObject("Scripting.Dictionary")
            info("Contact")         = Trim$(CStr(ws.Cells(r, 1).Value))
            info("FirstName")       = Trim$(CStr(ws.Cells(r, 4).Value))
            info("LastName")        = Trim$(CStr(ws.Cells(r, 5).Value))
            info("DisplayName")     = Trim$(CStr(ws.Cells(r, 6).Value))
            info("Email")           = Trim$(CStr(ws.Cells(r, 7).Value))
            info("GradesTaught")    = Trim$(CStr(ws.Cells(r, 8).Value))
            info("ExclusionReason") = Trim$(CStr(ws.Cells(r, 9).Value))
            If d.Exists(code) Then d.Remove code
            d.Add code, info
        End If
    Next r
    Set GetTeacherDirectoryRows = d
End Function

Private Function DirField(ByVal d As Object, ByVal code As String, ByVal field As String) As String
    If d.Exists(code) Then DirField = d(code)(field) Else DirField = ""
End Function

Private Function GetTeacherWeekTotals() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet, lastRow As Long, r As Long, key As String
    Set ws = ThisWorkbook.Worksheets(S_CLEAN)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        key = CStr(ws.Cells(r, 12).Value) & Chr(30) & CStr(ws.Cells(r, 6).Value)
        If Not d.Exists(key) Then d.Add key, 0#
        d(key) = d(key) + Val(ws.Cells(r, 13).Value)
    Next r
    Set GetTeacherWeekTotals = d
End Function

Private Function GetWeekLabelsFromCleaned() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet, lastRow As Long, r As Long, wl As String
    Set ws = ThisWorkbook.Worksheets(S_CLEAN)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        wl = CStr(ws.Cells(r, 6).Value)
        If Len(wl) > 0 And Not d.Exists(wl) Then d.Add wl, True
    Next r
    Set GetWeekLabelsFromCleaned = d
End Function

Private Function TotalForTeacher(ByVal code As String) As Double
    Dim ws As Worksheet, lastRow As Long, r As Long, total As Double
    Set ws = ThisWorkbook.Worksheets(S_CLEAN)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If CStr(ws.Cells(r, 12).Value) = code Then total = total + Val(ws.Cells(r, 13).Value)
    Next r
    TotalForTeacher = total
End Function

' Returns the WeekLabel from the most recent row of MasterLog
Private Function GetLatestWeekLabel() As String
    Dim ws As Worksheet, lastRow As Long
    Set ws = ThisWorkbook.Worksheets(S_MASTER)
    lastRow = LastUsedRow(ws)
    If lastRow < 2 Then GetLatestWeekLabel = "" Else GetLatestWeekLabel = CStr(ws.Cells(lastRow, 3).Value)
End Function

' =============================================================
' HELPERS — persistence (append / dedup)
' =============================================================

' Writes headers only if the sheet is empty (preserves existing data on persistent sheets)
Private Sub EnsureHeaders(ByVal ws As Worksheet, ByVal hdrs As Variant)
    If Trim$(CStr(ws.Cells(1, 1).Value)) <> "" Then Exit Sub
    Dim i As Long
    For i = LBound(hdrs) To UBound(hdrs)
        ws.Cells(1, i + 1).Value = hdrs(i)
    Next i
    FormatHeader ws
End Sub

' Deletes all data rows (bottom-up) where a column matches a value
Private Sub DeleteRowsWhere(ByVal ws As Worksheet, ByVal colNum As Long, ByVal matchValue As String)
    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(ws)
    For r = lastRow To 2 Step -1
        If Trim$(CStr(ws.Cells(r, colNum).Value)) = matchValue Then
            ws.Rows(r).Delete
        End If
    Next r
End Sub

' Returns the first data row (>=2) where a column matches a value, or 0 if not found
Private Function FindRowByValue(ByVal ws As Worksheet, ByVal colNum As Long, ByVal matchValue As String) As Long
    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, colNum).Value)) = matchValue Then
            FindRowByValue = r
            Exit Function
        End If
    Next r
    FindRowByValue = 0
End Function

' Counts data rows where a column matches a value
Private Function CountTeacherInSheet(ByVal ws As Worksheet, ByVal colNum As Long, ByVal matchValue As String) As Long
    Dim lastRow As Long, r As Long, cnt As Long
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, colNum).Value)) = matchValue Then cnt = cnt + 1
    Next r
    CountTeacherInSheet = cnt
End Function

' =============================================================
' HELPERS — grade normalisation
' =============================================================

' Strips "Year " / "yr " prefix, returns plain number string (e.g. "Year 7" -> "7")
Private Function NormalizeGrade(ByVal g As String) As String
    g = Trim$(g)
    If UCase$(Left$(g, 5)) = "YEAR " Then g = Trim$(Mid$(g, 6))
    If UCase$(Left$(g, 3)) = "YR " Then g = Trim$(Mid$(g, 4))
    NormalizeGrade = g
End Function

' Returns True if gradesTaught (comma-separated) contains targetGrade after normalisation
Private Function TeacherTeachesGrade(ByVal gradesTaught As String, ByVal targetGrade As String) As Boolean
    Dim parts As Variant, p As Variant
    parts = Split(gradesTaught, ",")
    For Each p In parts
        If NormalizeGrade(Trim$(CStr(p))) = targetGrade Then
            TeacherTeachesGrade = True
            Exit Function
        End If
    Next p
    TeacherTeachesGrade = False
End Function

' =============================================================
' HELPERS — dates, parsing, formatting
' =============================================================

Private Function GetSetting(ByVal key As String, Optional ByVal def As String = "") As String
    Dim ws As Worksheet, lastRow As Long, r As Long
    Set ws = ThisWorkbook.Worksheets(S_SETTINGS)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = key Then
            GetSetting = CStr(ws.Cells(r, 2).Value)
            Exit Function
        End If
    Next r
    GetSetting = def
End Function

Private Function GetNewestSourceFile() As String
    Dim folder As String, pattern As String
    folder  = GetSetting("WatchFolder", ThisWorkbook.Path)
    pattern = GetSetting("SourceFilePattern", "Beaches Bucks_Log_*.csv")
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    Dim f As String, newest As String, newestDate As Date
    f = Dir(folder & pattern)
    Do While Len(f) > 0
        If FileDateTime(folder & f) > newestDate Then
            newestDate = FileDateTime(folder & f)
            newest = folder & f
        End If
        f = Dir
    Loop
    GetNewestSourceFile = newest
End Function

Private Function ParseISOToBrisbaneDate(ByVal s As String) As Date
    On Error GoTo Fallback
    ParseISOToBrisbaneDate = DateSerial(CInt(Mid$(s, 1, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + _
                             TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2))) + _
                             TimeSerial(10, 0, 0)
    Exit Function
Fallback:
    On Error Resume Next
    ParseISOToBrisbaneDate = CDate(s)
End Function

Private Function GetSchoolTerm(ByVal d As Date) As String
    Dim dv As Date
    dv = DateValue(d)
    If dv >= CDate(GetSetting("Term2Start", "20/04/2026")) And dv <= CDate(GetSetting("Term2End", "26/06/2026")) Then
        GetSchoolTerm = "Term 2"
    ElseIf dv >= CDate(GetSetting("Term3Start", "13/07/2026")) And dv <= CDate(GetSetting("Term3End", "18/09/2026")) Then
        GetSchoolTerm = "Term 3"
    ElseIf dv >= CDate(GetSetting("Term4Start", "06/10/2026")) And dv <= CDate(GetSetting("Term4End", "11/12/2026")) Then
        GetSchoolTerm = "Term 4"
    Else
        GetSchoolTerm = "Outside Term"
    End If
End Function

Private Function GetSchoolWeek(ByVal d As Date) As Variant
    Dim dv As Date, startD As Date
    dv = DateValue(d)
    If dv >= CDate(GetSetting("Term2Start", "20/04/2026")) And dv <= CDate(GetSetting("Term2End", "26/06/2026")) Then
        startD = CDate(GetSetting("Term2Start", "20/04/2026"))
    ElseIf dv >= CDate(GetSetting("Term3Start", "13/07/2026")) And dv <= CDate(GetSetting("Term3End", "18/09/2026")) Then
        startD = CDate(GetSetting("Term3Start", "13/07/2026"))
    ElseIf dv >= CDate(GetSetting("Term4Start", "06/10/2026")) And dv <= CDate(GetSetting("Term4End", "11/12/2026")) Then
        startD = CDate(GetSetting("Term4Start", "06/10/2026"))
    Else
        GetSchoolWeek = ""
        Exit Function
    End If
    GetSchoolWeek = Int((dv - startD) / 7) + 1
End Function

Private Function GetWeekLabel(ByVal d As Date) As String
    Dim wk As Variant
    wk = GetSchoolWeek(d)
    If Len(CStr(wk)) = 0 Then GetWeekLabel = "Outside Term" Else GetWeekLabel = GetSchoolTerm(d) & ", Week " & wk
End Function

Private Sub ParseStudent(ByVal raw As String, ByRef sName As String, ByRef yr As String, ByRef hClass As String)
    sName  = raw
    yr     = ""
    hClass = ""
    Dim dp As Long, sp As Long
    dp = InStr(1, raw, " - ", vbTextCompare)
    sp = InStr(1, raw, " / ", vbTextCompare)
    If dp > 0 And sp > dp Then
        sName  = Trim$(Left$(raw, dp - 1))
        yr     = Trim$(Mid$(raw, dp + 3, sp - dp - 3))
        hClass = Trim$(Mid$(raw, sp + 3))
    End If
End Sub

Private Function CountClasses(ByVal raw As String) As Long
    If Len(Trim$(raw)) = 0 Then CountClasses = 0 Else CountClasses = UBound(Split(raw, ",")) + 1
End Function

Private Function BuildRowKey(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal lastCol As Long) As String
    Dim c As Long, parts() As String
    ReDim parts(1 To lastCol)
    For c = 1 To lastCol
        parts(c) = CStr(ws.Cells(rowNum, c).Value)
    Next c
    BuildRowKey = Join(parts, Chr(30))
End Function

Private Function FindHeader(ByVal ws As Worksheet, ByVal hdr As String) As Long
    Dim lastCol As Long, c As Long
    lastCol = LastUsedCol(ws)
    For c = 1 To lastCol
        If Trim$(CStr(ws.Cells(1, c).Value)) = hdr Then
            FindHeader = c
            Exit Function
        End If
    Next c
    FindHeader = 0
End Function

' Clears the sheet and writes headers — use only for transient sheets (Raw, Clean, etc.)
Private Sub WriteHeaders(ByVal ws As Worksheet, ByVal hdrs As Variant)
    ws.Cells.Clear
    Dim i As Long
    For i = LBound(hdrs) To UBound(hdrs)
        ws.Cells(1, i + 1).Value = hdrs(i)
    Next i
    FormatHeader ws
End Sub

Private Sub FormatHeader(ByVal ws As Worksheet)
    Dim lastCol As Long
    lastCol = LastUsedCol(ws)
    If lastCol = 0 Then Exit Sub
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    End With
    ws.Rows(1).AutoFilter
    ws.Columns.AutoFit
End Sub

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    On Error Resume Next
    Set c = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, _
                          LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If c Is Nothing Then LastUsedRow = 0 Else LastUsedRow = c.Row
End Function

Private Function LastUsedCol(ByVal ws As Worksheet) As Long
    Dim c As Range
    On Error Resume Next
    Set c = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, _
                          LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If c Is Nothing Then LastUsedCol = 0 Else LastUsedCol = c.Column
End Function

Private Function AppendToArray(ByVal arr As Variant, ByVal newVal As String) As Variant
    Dim i As Long, out() As Variant
    ReDim out(LBound(arr) To UBound(arr) + 1)
    For i = LBound(arr) To UBound(arr)
        out(i) = arr(i)
    Next i
    out(UBound(arr) + 1) = newVal
    AppendToArray = out
End Function

Private Function SortDictByValue(ByVal d As Object) As Variant
    If d.Count = 0 Then
        SortDictByValue = Array(Array("", 0))
        Exit Function
    End If
    Dim arr() As Variant, i As Long, j As Long, k As Variant, tmp As Variant
    ReDim arr(0 To d.Count - 1)
    i = 0
    For Each k In d.Keys
        arr(i) = Array(CStr(k), CDbl(d(k)))
        i = i + 1
    Next k
    For i = 0 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j)(1) > arr(i)(1) Then
                tmp    = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
    SortDictByValue = arr
End Function

Private Function HtmlEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    HtmlEncode = s
End Function

Private Sub ArchiveNewestSourceFile()
    Dim src As String, archDir As String, tgt As String
    src = GetNewestSourceFile()
    If Len(src) = 0 Then Exit Sub
    archDir = GetSetting("ArchiveFolder", ThisWorkbook.Path & "\Archive")
    If Right$(archDir, 1) <> "\" Then archDir = archDir & "\"
    If Dir(archDir, vbDirectory) = "" Then MkDir archDir
    tgt = archDir & Dir(src)
    If Dir(tgt) <> "" Then Kill tgt
    Name src As tgt
End Sub

Private Sub LogRun(ByVal status As String, ByVal src As String, ByVal msg As String)
    On Error Resume Next
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(S_RUNLOG)
    If ws.Cells(1, 1).Value = "" Then
        ws.Range("A1:H1").Value = Array("RunTimestamp", "Status", "SourceFile", "RawRows", _
                                        "CleanPositiveRows", "NegativeRows", "ZeroGiverCount", "Message")
        FormatHeader ws
    End If
    r = LastUsedRow(ws) + 1
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 2).Value = status
    ws.Cells(r, 3).Value = IIf(Len(src) > 0, Dir(src), "")
    ws.Cells(r, 4).Value = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_RAW)) > 1, _
                               LastUsedRow(ThisWorkbook.Worksheets(S_RAW)) - 1, 0)
    ws.Cells(r, 5).Value = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_CLEAN)) > 1, _
                               LastUsedRow(ThisWorkbook.Worksheets(S_CLEAN)) - 1, 0)
    ws.Cells(r, 6).Value = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_REVIEW)) > 1, _
                               LastUsedRow(ThisWorkbook.Worksheets(S_REVIEW)) - 1, 0)
    ws.Cells(r, 7).Value = IIf(LastUsedRow(ThisWorkbook.Worksheets(S_ZERO)) > 1, _
                               LastUsedRow(ThisWorkbook.Worksheets(S_ZERO)) - 1, 0)
    ws.Cells(r, 8).Value = msg
End Sub
