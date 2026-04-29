Attribute VB_Name = "BeachesBucksAuto"
Option Explicit

' ============================================================
' Beaches Bucks Automation
' Imports Beaches Bucks_Log_YYYYMMDD_HHMMSS.csv, collapses
' exact duplicate rows, excludes negative points from giving
' totals, calculates school week using 2026 term dates, and
' drafts Outlook reminders for active staff under threshold.
' ============================================================

Private Const SETTINGS_SHEET As String = "Settings"
Private Const RAW_SHEET As String = "RawImport"
Private Const CLEAN_SHEET As String = "CleanedLog"
Private Const REVIEW_SHEET As String = "Review"
Private Const PREVIEW_SHEET As String = "Preview"
Private Const DIRECTORY_SHEET As String = "TeacherDirectory"
Private Const MASTER_SHEET As String = "MasterLog"
Private Const GRADE_SHEET As String = "GradeSummary"
Private Const MISSING_SHEET As String = "MissingTeachers"
Private Const SKIPPED_SHEET As String = "NonContactSkipped"
Private Const RUNLOG_SHEET As String = "RunLog"

Public Sub RunFullProcess()
    On Error GoTo ErrHandler

    Dim sourcePath As String
    sourcePath = GetNewestSourceFile()
    If Len(sourcePath) = 0 Then
        MsgBox "No Beaches Bucks log file found. Check Settings > WatchFolder and SourceFilePattern.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ClearOutputSheets
    ImportCsvToRaw sourcePath
    ProcessRawLog sourcePath
    BuildSummaries sourcePath
    BuildPreview
    RefreshDashboard

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    LogRun "Success", sourcePath, "Run completed. Review Preview, MissingTeachers, NonContactSkipped and Review."
    MsgBox "Beaches Bucks analysis complete." & vbCrLf & _
           "Review the Preview sheet before clicking CONFIRM & DRAFT.", vbInformation
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    LogRun "Error", sourcePath, Err.Description
    MsgBox "Error during Beaches Bucks run: " & Err.Description, vbCritical
End Sub

Public Sub ConfirmAndDraft()
    On Error GoTo ErrHandler

    If UCase$(Trim$(GetSetting("DryRun", "TRUE"))) = "TRUE" Then
        MsgBox "DryRun is TRUE. No Outlook drafts were created. Set DryRun to FALSE when ready.", vbInformation
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(PREVIEW_SHEET)

    Dim lastRow As Long
    lastRow = LastUsedRow(ws)
    If lastRow < 2 Then
        MsgBox "Preview is empty. Run the process first.", vbExclamation
        Exit Sub
    End If

    Dim olApp As Object
    Set olApp = CreateObject("Outlook.Application")

    Dim r As Long, countDrafts As Long
    For r = 2 To lastRow
        If UCase$(Trim$(CStr(ws.Cells(r, 1).Value))) = "Y" Then
            If Len(Trim$(CStr(ws.Cells(r, 7).Value))) > 0 Then
                CreateReminderDraft olApp, ws, r
                ws.Cells(r, 2).Value = "Yes"
                countDrafts = countDrafts + 1
            Else
                ws.Cells(r, 2).Value = "Skipped - missing email"
            End If
        End If
    Next r

    If UCase$(Trim$(GetSetting("ArchiveAfterRun", "FALSE"))) = "TRUE" Then
        ArchiveNewestSourceFile
    End If

    LogRun "Drafted", "", countDrafts & " Outlook draft(s) created."
    MsgBox countDrafts & " Outlook draft(s) created.", vbInformation
    Exit Sub

ErrHandler:
    LogRun "Draft error", "", Err.Description
    MsgBox "Error during draft: " & Err.Description, vbCritical
End Sub

Public Sub RefreshDashboard()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    ws.Calculate
End Sub

Public Sub OpenSettings()
    ThisWorkbook.Worksheets(SETTINGS_SHEET).Activate
End Sub

Public Sub OpenLogWorkbook()
    Dim p As String
    p = GetSetting("LogWorkbookPath", "")
    If Len(p) = 0 Then
        MsgBox "No LogWorkbookPath is set.", vbExclamation
    ElseIf Dir(p) = "" Then
        MsgBox "The log workbook path does not exist yet: " & p, vbExclamation
    Else
        Workbooks.Open p
    End If
End Sub

Private Sub ClearOutputSheets()
    ClearSheet RAW_SHEET
    ClearSheet CLEAN_SHEET
    ClearSheet REVIEW_SHEET
    ClearSheet PREVIEW_SHEET
    ClearSheet MASTER_SHEET
    ClearSheet GRADE_SHEET
    ClearSheet MISSING_SHEET
    ClearSheet SKIPPED_SHEET
End Sub

Private Sub ClearSheet(ByVal sheetName As String)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(sheetName)
    ws.Cells.Clear
End Sub

Private Function GetSetting(ByVal key As String, Optional ByVal defaultValue As String = "") As String
    Dim ws As Worksheet, lastRow As Long, r As Long
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = key Then
            GetSetting = CStr(ws.Cells(r, 2).Value)
            Exit Function
        End If
    Next r
    GetSetting = defaultValue
End Function

Private Function GetNewestSourceFile() As String
    Dim folderPath As String, pattern As String
    folderPath = GetSetting("WatchFolder", ThisWorkbook.Path)
    pattern = GetSetting("SourceFilePattern", "Beaches Bucks_Log_*.csv")
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    Dim f As String, newestFile As String, newestDate As Date
    f = Dir(folderPath & pattern)
    Do While Len(f) > 0
        If FileDateTime(folderPath & f) > newestDate Then
            newestDate = FileDateTime(folderPath & f)
            newestFile = folderPath & f
        End If
        f = Dir
    Loop
    GetNewestSourceFile = newestFile
End Function

Private Sub ImportCsvToRaw(ByVal sourcePath As String)
    Dim wbCsv As Workbook, wsRaw As Worksheet
    Set wsRaw = ThisWorkbook.Worksheets(RAW_SHEET)

    Workbooks.OpenText Filename:=sourcePath, DataType:=xlDelimited, Comma:=True, Local:=True
    Set wbCsv = ActiveWorkbook
    wbCsv.Worksheets(1).UsedRange.Copy Destination:=wsRaw.Range("A1")
    wbCsv.Close SaveChanges:=False

    FormatHeader wsRaw
End Sub

Private Sub ProcessRawLog(ByVal sourcePath As String)
    Dim wsRaw As Worksheet, wsClean As Worksheet, wsReview As Worksheet
    Set wsRaw = ThisWorkbook.Worksheets(RAW_SHEET)
    Set wsClean = ThisWorkbook.Worksheets(CLEAN_SHEET)
    Set wsReview = ThisWorkbook.Worksheets(REVIEW_SHEET)

    Dim cleanHeaders As Variant
    cleanHeaders = Array("SourceFile", "UTCDate", "LocalDate", "SchoolTerm", "SchoolWeek", "WeekLabel", _
                         "StudentName", "StudentYear", "HouseClass", "ClassRaw", "ClassCount", _
                         "AssignedBy", "Points", "ReasonComment", "PN", "IDWeb", "DedupKey")
    WriteHeaders wsClean, cleanHeaders
    WriteHeaders wsReview, AppendToArray(cleanHeaders, "ReviewReason")

    Dim colDate As Long, colStudent As Long, colClass As Long, colBy As Long, colPoints As Long, colReason As Long, colPN As Long, colIDWeb As Long
    colDate = FindHeader(wsRaw, "Date")
    colStudent = FindHeader(wsRaw, "Student Name")
    colClass = FindHeader(wsRaw, "Class")
    colBy = FindHeader(wsRaw, "Assigned By")
    colPoints = FindHeader(wsRaw, "Points")
    colReason = FindHeader(wsRaw, "Reason/Comment")
    colPN = FindHeader(wsRaw, "PN")
    colIDWeb = FindHeader(wsRaw, "IDWeb")

    If colDate = 0 Or colStudent = 0 Or colClass = 0 Or colBy = 0 Or colPoints = 0 Then
        Err.Raise vbObjectError + 100, , "Required headers not found in Beaches Bucks log."
    End If

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, lastCol As Long, r As Long
    lastRow = LastUsedRow(wsRaw)
    lastCol = LastUsedCol(wsRaw)

    Dim cleanRow As Long, reviewRow As Long
    cleanRow = 2
    reviewRow = 2

    For r = 2 To lastRow
        Dim dedupKey As String
        dedupKey = BuildRowKey(wsRaw, r, lastCol)

        If Not dict.Exists(dedupKey) Then
            dict.Add dedupKey, True

            Dim utcText As String, localD As Date, termLabel As String, weekNum As Variant, weekLabel As String
            utcText = CStr(wsRaw.Cells(r, colDate).Value)
            localD = ParseISOToBrisbaneDate(utcText)
            termLabel = GetSchoolTerm(localD)
            weekNum = GetSchoolWeek(localD)
            weekLabel = GetWeekLabel(localD)

            Dim studentRaw As String, studentName As String, studentYear As String, houseClass As String
            studentRaw = CStr(wsRaw.Cells(r, colStudent).Value)
            ParseStudent studentRaw, studentName, studentYear, houseClass

            Dim classRaw As String, assignedBy As String, points As Double, reason As String
            classRaw = CStr(wsRaw.Cells(r, colClass).Value)
            assignedBy = CStr(wsRaw.Cells(r, colBy).Value)
            points = Val(wsRaw.Cells(r, colPoints).Value)
            reason = IIf(colReason > 0, CStr(wsRaw.Cells(r, colReason).Value), "")

            Dim targetWs As Worksheet, targetRow As Long
            If points < 0 Then
                Set targetWs = wsReview
                targetRow = reviewRow
                reviewRow = reviewRow + 1
            Else
                Set targetWs = wsClean
                targetRow = cleanRow
                cleanRow = cleanRow + 1
            End If

            targetWs.Cells(targetRow, 1).Value = Dir(sourcePath)
            targetWs.Cells(targetRow, 2).Value = utcText
            targetWs.Cells(targetRow, 3).Value = localD
            targetWs.Cells(targetRow, 3).NumberFormat = "dd/mm/yyyy"
            targetWs.Cells(targetRow, 4).Value = termLabel
            targetWs.Cells(targetRow, 5).Value = weekNum
            targetWs.Cells(targetRow, 6).Value = weekLabel
            targetWs.Cells(targetRow, 7).Value = studentName
            targetWs.Cells(targetRow, 8).Value = studentYear
            targetWs.Cells(targetRow, 9).Value = houseClass
            targetWs.Cells(targetRow, 10).Value = classRaw
            targetWs.Cells(targetRow, 11).Value = CountClasses(classRaw)
            targetWs.Cells(targetRow, 12).Value = assignedBy
            targetWs.Cells(targetRow, 13).Value = points
            targetWs.Cells(targetRow, 14).Value = reason
            targetWs.Cells(targetRow, 15).Value = IIf(colPN > 0, wsRaw.Cells(r, colPN).Value, "")
            targetWs.Cells(targetRow, 16).Value = IIf(colIDWeb > 0, wsRaw.Cells(r, colIDWeb).Value, "")
            targetWs.Cells(targetRow, 17).Value = dedupKey

            If points < 0 Then targetWs.Cells(targetRow, 18).Value = "Negative points excluded from giving totals"
        End If
    Next r

    FormatHeader wsClean
    FormatHeader wsReview
End Sub

Private Sub BuildSummaries(ByVal sourcePath As String)
    Dim wsClean As Worksheet, wsMaster As Worksheet, wsGrade As Worksheet
    Set wsClean = ThisWorkbook.Worksheets(CLEAN_SHEET)
    Set wsMaster = ThisWorkbook.Worksheets(MASTER_SHEET)
    Set wsGrade = ThisWorkbook.Worksheets(GRADE_SHEET)

    WriteHeaders wsMaster, Array("RunTimestamp", "SourceFile", "WeekLabel", "TeacherCode", "YearLevel", "TotalPositivePoints", "RowsCount")
    WriteHeaders wsGrade, Array("WeekLabel", "YearLevel", "Rank", "TeacherCode", "TotalPositivePoints")

    Dim dict As Object, rowsDict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Set rowsDict = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsClean)

    For r = 2 To lastRow
        Dim teacher As String, yearLevel As String, weekLabel As String, key As String, pts As Double
        teacher = CStr(wsClean.Cells(r, 12).Value)
        yearLevel = CStr(wsClean.Cells(r, 8).Value)
        weekLabel = CStr(wsClean.Cells(r, 6).Value)
        pts = Val(wsClean.Cells(r, 13).Value)
        If pts > 0 Then
            key = teacher & Chr(30) & yearLevel & Chr(30) & weekLabel
            If Not dict.Exists(key) Then
                dict.Add key, 0#
                rowsDict.Add key, 0&
            End If
            dict(key) = dict(key) + pts
            rowsDict(key) = rowsDict(key) + 1
        End If
    Next r

    Dim outRow As Long
    outRow = 2
    Dim k As Variant, parts As Variant
    For Each k In dict.Keys
        parts = Split(CStr(k), Chr(30))
        wsMaster.Cells(outRow, 1).Value = Now
        wsMaster.Cells(outRow, 2).Value = Dir(sourcePath)
        wsMaster.Cells(outRow, 3).Value = parts(2)
        wsMaster.Cells(outRow, 4).Value = parts(0)
        wsMaster.Cells(outRow, 5).Value = parts(1)
        wsMaster.Cells(outRow, 6).Value = dict(k)
        wsMaster.Cells(outRow, 7).Value = rowsDict(k)
        outRow = outRow + 1
    Next k

    BuildGradeSummaryFromMaster
    BuildMissingTeachers
    FormatHeader wsMaster
    FormatHeader wsGrade
End Sub

Private Sub BuildGradeSummaryFromMaster()
    Dim wsMaster As Worksheet, wsGrade As Worksheet
    Set wsMaster = ThisWorkbook.Worksheets(MASTER_SHEET)
    Set wsGrade = ThisWorkbook.Worksheets(GRADE_SHEET)

    Dim combo As Object
    Set combo = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = LastUsedRow(wsMaster)

    For r = 2 To lastRow
        Dim weekLabel As String, yearLevel As String, teacher As String, key As String
        weekLabel = CStr(wsMaster.Cells(r, 3).Value)
        teacher = CStr(wsMaster.Cells(r, 4).Value)
        yearLevel = CStr(wsMaster.Cells(r, 5).Value)
        key = weekLabel & Chr(30) & yearLevel & Chr(30) & teacher
        If Not combo.Exists(key) Then combo.Add key, 0#
        combo(key) = combo(key) + Val(wsMaster.Cells(r, 6).Value)
    Next r

    Dim groups As Object
    Set groups = CreateObject("Scripting.Dictionary")
    Dim k As Variant, parts As Variant, groupKey As String
    For Each k In combo.Keys
        parts = Split(CStr(k), Chr(30))
        groupKey = parts(0) & Chr(30) & parts(1)
        If Not groups.Exists(groupKey) Then groups.Add groupKey, CreateObject("Scripting.Dictionary")
        groups(groupKey).Add parts(2), combo(k)
    Next k

    WriteHeaders wsGrade, Array("WeekLabel", "YearLevel", "Rank", "TeacherCode", "TotalPositivePoints")
    Dim outRow As Long
    outRow = 2

    Dim g As Variant
    For Each g In groups.Keys
        parts = Split(CStr(g), Chr(30))
        Dim sortedTeachers As Variant
        sortedTeachers = SortDictionaryByValue(groups(g))
        Dim i As Long
        For i = LBound(sortedTeachers) To UBound(sortedTeachers)
            wsGrade.Cells(outRow, 1).Value = parts(0)
            wsGrade.Cells(outRow, 2).Value = parts(1)
            wsGrade.Cells(outRow, 3).Value = i + 1
            wsGrade.Cells(outRow, 4).Value = sortedTeachers(i)(0)
            wsGrade.Cells(outRow, 5).Value = sortedTeachers(i)(1)
            outRow = outRow + 1
        Next i
    Next g
End Sub

Private Sub BuildMissingTeachers()
    Dim dirDict As Object
    Set dirDict = GetTeacherDirectoryDict()

    Dim wsClean As Worksheet, wsMissing As Worksheet
    Set wsClean = ThisWorkbook.Worksheets(CLEAN_SHEET)
    Set wsMissing = ThisWorkbook.Worksheets(MISSING_SHEET)

    WriteHeaders wsMissing, Array("BeachesBucksCode", "FirstSeenSource", "FirstSeenWeekLabel", "TotalPositivePoints", "ActionNeeded")

    Dim totals As Object, firstWeek As Object, firstSource As Object
    Set totals = CreateObject("Scripting.Dictionary")
    Set firstWeek = CreateObject("Scripting.Dictionary")
    Set firstSource = CreateObject("Scripting.Dictionary")

    Dim r As Long, lastRow As Long, code As String
    lastRow = LastUsedRow(wsClean)
    For r = 2 To lastRow
        code = CStr(wsClean.Cells(r, 12).Value)
        If Len(code) > 0 Then
            If Not dirDict.Exists(code) Then
                If Not totals.Exists(code) Then
                    totals.Add code, 0#
                    firstWeek.Add code, CStr(wsClean.Cells(r, 6).Value)
                    firstSource.Add code, CStr(wsClean.Cells(r, 1).Value)
                End If
                totals(code) = totals(code) + Val(wsClean.Cells(r, 13).Value)
            End If
        End If
    Next r

    Dim outRow As Long
    outRow = 2
    Dim k As Variant
    For Each k In totals.Keys
        wsMissing.Cells(outRow, 1).Value = k
        wsMissing.Cells(outRow, 2).Value = firstSource(k)
        wsMissing.Cells(outRow, 3).Value = firstWeek(k)
        wsMissing.Cells(outRow, 4).Value = totals(k)
        wsMissing.Cells(outRow, 5).Value = "Add this code to TeacherDirectory, then choose Contact? Yes or No."
        outRow = outRow + 1
    Next k

    FormatHeader wsMissing
End Sub

Private Sub BuildPreview()
    Dim wsPreview As Worksheet, wsSkipped As Worksheet
    Set wsPreview = ThisWorkbook.Worksheets(PREVIEW_SHEET)
    Set wsSkipped = ThisWorkbook.Worksheets(SKIPPED_SHEET)

    WriteHeaders wsPreview, Array("Include?", "Drafted?", "WeekLabel", "TeacherCode", "FirstName", "LastName", "Email", "Contact?", _
                                  "TotalPositivePoints", "MinimumWeeklyPoints", "Reason", "EmailSubject", "EmailBodyPreview")
    WriteHeaders wsSkipped, Array("WeekLabel", "TeacherCode", "DisplayName", "TotalPositivePoints", "ReasonSkipped")

    Dim threshold As Double
    threshold = Val(GetSetting("MinimumWeeklyPoints", "1"))

    Dim dir As Object
    Set dir = GetTeacherDirectoryRows()

    Dim totals As Object
    Set totals = GetTeacherWeekTotals()

    Dim outRow As Long, skipRow As Long
    outRow = 2
    skipRow = 2

    Dim code As Variant
    For Each code In dir.Keys
        Dim contactFlag As String, firstName As String, lastName As String, displayName As String, email As String, exclusion As String
        contactFlag = dir(code)("Contact")
        firstName = dir(code)("FirstName")
        lastName = dir(code)("LastName")
        displayName = dir(code)("DisplayName")
        email = dir(code)("Email")
        exclusion = dir(code)("ExclusionReason")

        If UCase$(Trim$(contactFlag)) = "YES" Then
            Dim weekKey As Variant
            For Each weekKey In GetWeekLabelsFromCleaned()
                Dim total As Double
                total = 0
                If totals.Exists(CStr(code) & Chr(30) & CStr(weekKey)) Then total = totals(CStr(code) & Chr(30) & CStr(weekKey))
                If total < threshold Then
                    wsPreview.Cells(outRow, 1).Value = "Y"
                    wsPreview.Cells(outRow, 2).Value = ""
                    wsPreview.Cells(outRow, 3).Value = CStr(weekKey)
                    wsPreview.Cells(outRow, 4).Value = CStr(code)
                    wsPreview.Cells(outRow, 5).Value = firstName
                    wsPreview.Cells(outRow, 6).Value = lastName
                    wsPreview.Cells(outRow, 7).Value = email
                    wsPreview.Cells(outRow, 8).Value = contactFlag
                    wsPreview.Cells(outRow, 9).Value = total
                    wsPreview.Cells(outRow, 10).Value = threshold
                    wsPreview.Cells(outRow, 11).Value = "Below weekly Beaches Bucks minimum"
                    wsPreview.Cells(outRow, 12).Value = GetSetting("EmailSubjectPrefix", "Beaches Bucks follow-up") & " - " & CStr(weekKey)
                    wsPreview.Cells(outRow, 13).Value = BuildPlainEmail(firstName, CStr(weekKey), total)
                    outRow = outRow + 1
                End If
            Next weekKey
        Else
            Dim totalAll As Double
            totalAll = TotalForTeacher(CStr(code))
            wsSkipped.Cells(skipRow, 1).Value = "All weeks in current run"
            wsSkipped.Cells(skipRow, 2).Value = CStr(code)
            wsSkipped.Cells(skipRow, 3).Value = displayName
            wsSkipped.Cells(skipRow, 4).Value = totalAll
            wsSkipped.Cells(skipRow, 5).Value = IIf(Len(exclusion) > 0, exclusion, "Contact? is not Yes")
            skipRow = skipRow + 1
        End If
    Next code

    FormatHeader wsPreview
    FormatHeader wsSkipped
End Sub

Private Function BuildPlainEmail(ByVal firstName As String, ByVal weekLabel As String, ByVal total As Double) As String
    If Len(Trim$(firstName)) = 0 Then firstName = "there"
    BuildPlainEmail = "Hi " & firstName & "," & vbCrLf & vbCrLf & _
        "I'm touching base because your Beaches Bucks total for " & weekLabel & " was " & total & ". " & _
        "This is just a friendly reminder in case you forgot about it, or if you need some support around Beaches Bucks, I'd be happy to help." & _
        vbCrLf & vbCrLf & "Kind Regard," & vbCrLf & "Hayden Worlein"
End Function

Private Function BuildHtmlEmail(ByVal firstName As String, ByVal weekLabel As String, ByVal total As Double) As String
    Dim body As String
    If Len(Trim$(firstName)) = 0 Then firstName = "there"
    body = "<p>Hi " & HtmlEncode(firstName) & ",</p>" & _
           "<p>I&rsquo;m touching base because your Beaches Bucks total for " & HtmlEncode(weekLabel) & " was <strong>" & total & "</strong>. " & _
           "This is just a friendly reminder in case you forgot about it, or if you need some support around Beaches Bucks, I&rsquo;d be happy to help.</p>" & _
           "<p>Kind Regard,<br>Hayden Worlein</p>"
    BuildHtmlEmail = body
End Function

Private Sub CreateReminderDraft(ByVal olApp As Object, ByVal ws As Worksheet, ByVal rowNum As Long)
    Dim mail As Object
    Set mail = olApp.CreateItem(0)

    Dim firstName As String, weekLabel As String, total As Double, bodyHtml As String
    firstName = CStr(ws.Cells(rowNum, 5).Value)
    weekLabel = CStr(ws.Cells(rowNum, 3).Value)
    total = Val(ws.Cells(rowNum, 9).Value)
    bodyHtml = BuildHtmlEmail(firstName, weekLabel, total)

    mail.To = CStr(ws.Cells(rowNum, 7).Value)
    mail.Subject = CStr(ws.Cells(rowNum, 12).Value)

    If UCase$(Trim$(GetSetting("UseOutlookDefaultSignature", "TRUE"))) = "TRUE" Then
        mail.Display
        mail.HTMLBody = bodyHtml & mail.HTMLBody
        mail.Save
    Else
        mail.HTMLBody = bodyHtml
        mail.Save
    End If
End Sub

Private Function GetTeacherDirectoryDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim ws As Worksheet, lastRow As Long, r As Long, code As String
    Set ws = ThisWorkbook.Worksheets(DIRECTORY_SHEET)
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
    Set ws = ThisWorkbook.Worksheets(DIRECTORY_SHEET)
    lastRow = LastUsedRow(ws)

    For r = 2 To lastRow
        code = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(code) > 0 Then
            Dim info As Object
            Set info = CreateObject("Scripting.Dictionary")
            info("Contact") = Trim$(CStr(ws.Cells(r, 1).Value))
            info("FirstName") = Trim$(CStr(ws.Cells(r, 4).Value))
            info("LastName") = Trim$(CStr(ws.Cells(r, 5).Value))
            info("DisplayName") = Trim$(CStr(ws.Cells(r, 6).Value))
            info("Email") = Trim$(CStr(ws.Cells(r, 7).Value))
            info("ExclusionReason") = Trim$(CStr(ws.Cells(r, 9).Value))
            If d.Exists(code) Then d.Remove code
            d.Add code, info
        End If
    Next r
    Set GetTeacherDirectoryRows = d
End Function

Private Function GetTeacherWeekTotals() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim ws As Worksheet, lastRow As Long, r As Long, code As String, weekLabel As String, key As String
    Set ws = ThisWorkbook.Worksheets(CLEAN_SHEET)
    lastRow = LastUsedRow(ws)

    For r = 2 To lastRow
        code = CStr(ws.Cells(r, 12).Value)
        weekLabel = CStr(ws.Cells(r, 6).Value)
        key = code & Chr(30) & weekLabel
        If Not d.Exists(key) Then d.Add key, 0#
        d(key) = d(key) + Val(ws.Cells(r, 13).Value)
    Next r
    Set GetTeacherWeekTotals = d
End Function

Private Function GetWeekLabelsFromCleaned() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim ws As Worksheet, lastRow As Long, r As Long, weekLabel As String
    Set ws = ThisWorkbook.Worksheets(CLEAN_SHEET)
    lastRow = LastUsedRow(ws)

    For r = 2 To lastRow
        weekLabel = CStr(ws.Cells(r, 6).Value)
        If Len(weekLabel) > 0 And Not d.Exists(weekLabel) Then d.Add weekLabel, True
    Next r
    Set GetWeekLabelsFromCleaned = d
End Function

Private Function TotalForTeacher(ByVal code As String) As Double
    Dim ws As Worksheet, lastRow As Long, r As Long, total As Double
    Set ws = ThisWorkbook.Worksheets(CLEAN_SHEET)
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        If CStr(ws.Cells(r, 12).Value) = code Then total = total + Val(ws.Cells(r, 13).Value)
    Next r
    TotalForTeacher = total
End Function

Private Function ParseISOToBrisbaneDate(ByVal isoText As String) As Date
    ' Expects text like 2026-04-21T14:00:00.000Z
    On Error GoTo Fallback
    Dim y As Integer, m As Integer, d As Integer, hh As Integer, nn As Integer, ss As Integer
    y = CInt(Mid$(isoText, 1, 4))
    m = CInt(Mid$(isoText, 6, 2))
    d = CInt(Mid$(isoText, 9, 2))
    hh = CInt(Mid$(isoText, 12, 2))
    nn = CInt(Mid$(isoText, 15, 2))
    ss = CInt(Mid$(isoText, 18, 2))
    ParseISOToBrisbaneDate = DateSerial(y, m, d) + TimeSerial(hh, nn, ss) + TimeSerial(10, 0, 0)
    Exit Function
Fallback:
    ParseISOToBrisbaneDate = CDate(isoText)
End Function

Private Function GetSchoolTerm(ByVal d As Date) As String
    If DateValue(d) >= CDate(GetSetting("Term2Start", "20/04/2026")) And DateValue(d) <= CDate(GetSetting("Term2End", "26/06/2026")) Then
        GetSchoolTerm = "Term 2"
    ElseIf DateValue(d) >= CDate(GetSetting("Term3Start", "13/07/2026")) And DateValue(d) <= CDate(GetSetting("Term3End", "18/09/2026")) Then
        GetSchoolTerm = "Term 3"
    ElseIf DateValue(d) >= CDate(GetSetting("Term4Start", "06/10/2026")) And DateValue(d) <= CDate(GetSetting("Term4End", "11/12/2026")) Then
        GetSchoolTerm = "Term 4"
    Else
        GetSchoolTerm = "Outside Term"
    End If
End Function

Private Function GetSchoolWeek(ByVal d As Date) As Variant
    Dim startD As Date
    If DateValue(d) >= CDate(GetSetting("Term2Start", "20/04/2026")) And DateValue(d) <= CDate(GetSetting("Term2End", "26/06/2026")) Then
        startD = CDate(GetSetting("Term2Start", "20/04/2026"))
    ElseIf DateValue(d) >= CDate(GetSetting("Term3Start", "13/07/2026")) And DateValue(d) <= CDate(GetSetting("Term3End", "18/09/2026")) Then
        startD = CDate(GetSetting("Term3Start", "13/07/2026"))
    ElseIf DateValue(d) >= CDate(GetSetting("Term4Start", "06/10/2026")) And DateValue(d) <= CDate(GetSetting("Term4End", "11/12/2026")) Then
        startD = CDate(GetSetting("Term4Start", "06/10/2026"))
    Else
        GetSchoolWeek = ""
        Exit Function
    End If
    GetSchoolWeek = Int((DateValue(d) - startD) / 7) + 1
End Function

Private Function GetWeekLabel(ByVal d As Date) As String
    Dim term As String, wk As Variant
    term = GetSchoolTerm(d)
    wk = GetSchoolWeek(d)
    If Len(CStr(wk)) = 0 Then
        GetWeekLabel = "Outside Term"
    Else
        GetWeekLabel = term & ", Week " & wk
    End If
End Function

Private Sub ParseStudent(ByVal rawText As String, ByRef studentName As String, ByRef yearLevel As String, ByRef houseClass As String)
    studentName = rawText
    yearLevel = ""
    houseClass = ""

    Dim dashPos As Long, slashPos As Long
    dashPos = InStr(1, rawText, " - ", vbTextCompare)
    slashPos = InStr(1, rawText, " / ", vbTextCompare)

    If dashPos > 0 And slashPos > dashPos Then
        studentName = Trim$(Left$(rawText, dashPos - 1))
        yearLevel = Trim$(Mid$(rawText, dashPos + 3, slashPos - dashPos - 3))
        houseClass = Trim$(Mid$(rawText, slashPos + 3))
    End If
End Sub

Private Function CountClasses(ByVal classRaw As String) As Long
    If Len(Trim$(classRaw)) = 0 Then
        CountClasses = 0
    Else
        CountClasses = UBound(Split(classRaw, ",")) + 1
    End If
End Function

Private Function BuildRowKey(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal lastCol As Long) As String
    Dim c As Long, parts() As String
    ReDim parts(1 To lastCol)
    For c = 1 To lastCol
        parts(c) = CStr(ws.Cells(rowNum, c).Value)
    Next c
    BuildRowKey = Join(parts, Chr(30))
End Function

Private Function FindHeader(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim lastCol As Long, c As Long
    lastCol = LastUsedCol(ws)
    For c = 1 To lastCol
        If Trim$(CStr(ws.Cells(1, c).Value)) = headerText Then
            FindHeader = c
            Exit Function
        End If
    Next c
    FindHeader = 0
End Function

Private Sub WriteHeaders(ByVal ws As Worksheet, ByVal headers As Variant)
    Dim i As Long
    ws.Cells.Clear
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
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
    Set c = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If c Is Nothing Then LastUsedRow = 0 Else LastUsedRow = c.Row
End Function

Private Function LastUsedCol(ByVal ws As Worksheet) As Long
    Dim c As Range
    On Error Resume Next
    Set c = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If c Is Nothing Then LastUsedCol = 0 Else LastUsedCol = c.Column
End Function

Private Function AppendToArray(ByVal arr As Variant, ByVal newValue As String) As Variant
    Dim i As Long, out() As Variant
    ReDim out(LBound(arr) To UBound(arr) + 1)
    For i = LBound(arr) To UBound(arr)
        out(i) = arr(i)
    Next i
    out(UBound(arr) + 1) = newValue
    AppendToArray = out
End Function

Private Function SortDictionaryByValue(ByVal d As Object) As Variant
    Dim arr() As Variant, i As Long, j As Long, k As Variant
    If d.Count = 0 Then
        ReDim arr(0 To 0)
        arr(0) = Array("", 0)
        SortDictionaryByValue = arr
        Exit Function
    End If

    ReDim arr(0 To d.Count - 1)
    i = 0
    For Each k In d.Keys
        arr(i) = Array(CStr(k), CDbl(d(k)))
        i = i + 1
    Next k

    Dim tmp As Variant
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j)(1) > arr(i)(1) Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
    SortDictionaryByValue = arr
End Function

Private Function HtmlEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    HtmlEncode = s
End Function

Private Sub ArchiveNewestSourceFile()
    Dim sourcePath As String, archiveFolder As String, targetPath As String
    sourcePath = GetNewestSourceFile()
    If Len(sourcePath) = 0 Then Exit Sub

    archiveFolder = GetSetting("ArchiveFolder", ThisWorkbook.Path & "\Archive")
    If Right$(archiveFolder, 1) <> "\" Then archiveFolder = archiveFolder & "\"
    If Dir(archiveFolder, vbDirectory) = "" Then MkDir archiveFolder

    targetPath = archiveFolder & Dir(sourcePath)
    If Dir(targetPath) <> "" Then Kill targetPath
    Name sourcePath As targetPath
End Sub

Private Sub LogRun(ByVal statusText As String, ByVal sourcePath As String, ByVal message As String)
    On Error Resume Next
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(RUNLOG_SHEET)
    If ws.Cells(1, 1).Value = "" Then
        ws.Range("A1:H1").Value = Array("RunTimestamp", "Status", "SourceFile", "RawRows", "DuplicatesRemoved", "CleanPositiveRows", "NegativeRowsExcluded", "Message")
    End If
    r = LastUsedRow(ws) + 1
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 2).Value = statusText
    ws.Cells(r, 3).Value = IIf(Len(sourcePath) > 0, Dir(sourcePath), "")
    ws.Cells(r, 4).Value = LastUsedRow(ThisWorkbook.Worksheets(RAW_SHEET)) - 1
    ws.Cells(r, 5).Value = ""
    ws.Cells(r, 6).Value = LastUsedRow(ThisWorkbook.Worksheets(CLEAN_SHEET)) - 1
    ws.Cells(r, 7).Value = LastUsedRow(ThisWorkbook.Worksheets(REVIEW_SHEET)) - 1
    ws.Cells(r, 8).Value = message
    FormatHeader ws
End Sub
