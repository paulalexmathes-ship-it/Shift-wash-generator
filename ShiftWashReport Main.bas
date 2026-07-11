Attribute VB_Name = "ShiftWashReport"
'==============================================================================
'  SHIFT WASH / EOS (End Of Shift) REPORT GENERATOR
'------------------------------------------------------------------------------
'  Entry point : GenerateShiftWashReport
'
'  Reads from four source sheets (detected by name, case-insensitive):
'     1. "Headcount details"  -> Attendance / Headcount summary
'     2. "Flips details"      -> Site activities (flips) with MST time ranges
'     3. "Gridlock"           -> Gridlock entry/exit report
'     4. "Quality sims"       -> Pending Quality SIMs table
'
'  Writes a structured, color-coded report to the "Output" sheet.
'
'  Design notes:
'   * Nothing is hard-coded from the sample data. Columns are located by
'     header text via FindColumn(); rows are scanned dynamically.
'   * Combined / semicolon-separated cell values are preserved verbatim
'     (e.g. "V2255924762; V2254618860").
'   * Footnote rows (e.g. "*NOTE: S1 to follow up...") are detected and
'     skipped from the data tables, then re-emitted as note lines.
'   * Section headers are LIGHT BLUE RGB(173,216,230) with bold black text
'     and borders, per spec.
'==============================================================================
Option Explicit

'--- Shared constants -------------------------------------------------------
Private Const HEADER_R As Long = 173      ' Light blue header  R
Private Const HEADER_G As Long = 216      ' Light blue header  G
Private Const HEADER_B As Long = 230      ' Light blue header  B
Private Const MST As String = " MST"      ' Time-zone suffix

'==============================================================================
'  MAIN ENTRY POINT
'==============================================================================
Public Sub GenerateShiftWashReport()
    Dim wb As Workbook
    Dim wsOut As Worksheet
    Dim r As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wb = ThisWorkbook

    '--- Create / clear the Output sheet -----------------------------------
    Set wsOut = GetOrCreateSheet(wb, "Output")
    wsOut.Cells.Clear
    wsOut.Cells.ClearFormats
    On Error Resume Next
    wsOut.Cells.Validation.Delete
    On Error GoTo ErrHandler

    r = 1   ' running output row pointer

    '--- Section 0: Greeting / intro ---------------------------------------
    r = WriteIntro(wsOut, wb, r)

    '--- Section 1: Attendance / Headcount summary -------------------------
    r = WriteHeadcountSection(wsOut, wb, r)

    '--- Section 2: Shift performance metrics ------------------------------
    r = WriteShiftPerformanceSection(wsOut, r)

    '--- Section 3: Site activities / Flips --------------------------------
    r = WriteFlipsSection(wsOut, wb, r)

    '--- Section 4: Gridlock entry report ----------------------------------
    r = WriteGridlockSection(wsOut, wb, r)

    '--- Section 5: Quality SIMs -------------------------------------------
    r = WriteQualitySimsSection(wsOut, wb, r)

    '--- Final cosmetics ----------------------------------------------------
    FinalizeSheet wsOut

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Shift Wash / EOS report generated successfully on the 'Output' sheet.", _
           vbInformation, "Shift Wash Report"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "An error occurred while generating the report:" & vbCrLf & vbCrLf & _
           "[" & Err.Number & "] " & Err.Description, vbCritical, "Shift Wash Report"
End Sub

'==============================================================================
'  SECTION 0 : INTRO / GREETING
'==============================================================================
Private Function WriteIntro(ws As Worksheet, wb As Workbook, ByVal r As Long) As Long
    Dim shiftNo As String, repDate As Variant, dateStr As String

    shiftNo = GetShiftNumber(wb)          ' e.g. "3"
    repDate = GetReportDate(wb)           ' a Date (week date) if available

    If IsDate(repDate) Then
        dateStr = FormatOrdinalDate(CDate(repDate))   ' e.g. "19th June, 2026"
    Else
        dateStr = FormatOrdinalDate(Date)
    End If

    ws.Cells(r, 1).value = "Hello Team,": r = r + 2
    ws.Cells(r, 1).value = "Please find the Shift Wash for Shift " & shiftNo & _
                           " on " & dateStr & ".": r = r + 2
    ws.Cells(r, 1).value = "Shift Summary:"
    ws.Cells(r, 1).Font.Bold = True: r = r + 1
    ws.Cells(r, 1).value = "SL finished at as per connect.": r = r + 2

    WriteIntro = r
End Function

'==============================================================================
' SECTION 1 : ATTENDANCE
' Updated for the new Headcount Details layout
'==============================================================================

Private Function WriteHeadcountSection(ws As Worksheet, wb As Workbook, ByVal r As Long) As Long

    Dim src As Worksheet

    Dim hcDate As Variant
    Dim dayName As Variant
    Dim plannedHC As Variant
    Dim actualHC As Variant
    Dim actualIncl As Variant
    Dim totalHCLeave As Variant
    Dim plShrink As Variant
    Dim unplShrink As Variant
    Dim totShrink As Variant
    Dim reqHC As Variant

    WriteSectionHeader ws, r, 1, "ATTENDANCE"
    r = r + 1

    If Not SheetExists(wb, "Headcount details") Then

        ws.Cells(r, 1).value = "(Headcount details sheet not found.)"

        WriteHeadcountSection = r + 2

        Exit Function

    End If

    Set src = wb.Worksheets("Headcount details")

    'Read values
    hcDate = GetMetricValue(src, "Date")
    dayName = GetMetricValue(src, "Day")

    reqHC = GetMetricValue(src, "Required HC ( BIS HC)")
    plannedHC = GetMetricValue(src, "Planned HC")
    actualHC = GetMetricValue(src, "Actual HC")
    Dim sixthDay As Variant

    actualHC = GetMetricValue(src, "Actual HC")
    sixthDay = GetMetricValue(src, "6th day OT")

    If IsNumeric(actualHC) And IsNumeric(sixthDay) Then
        actualIncl = CDbl(actualHC) + CDbl(sixthDay)
    Else
        actualIncl = GetMetricValue(src, "Actual HC + 6th Day")
    End If

    totalHCLeave = GetMetricValue(src, "Total HC on Leave")

    plShrink = GetMetricValue(src, "Planned Shrinkage")
    unplShrink = GetMetricValue(src, "Unplanned Shrinkage")
    totShrink = GetMetricValue(src, "Total Shrinkage")

    'Write report
    WriteKV ws, r, "Week", DatePart("ww", CDate(hcDate))
    r = r + 1

    WriteKV ws, r, "Date", hcDate
    r = r + 1

    WriteKV ws, r, "Day", dayName
    r = r + 1

    WriteKV ws, r, "Planned HC", plannedHC
    r = r + 1

    WriteKV ws, r, "Actual HC", actualHC
    r = r + 1

    WriteKV ws, r, "Actual HC (including 6th day OT)", actualIncl
    r = r + 1

    WriteKV ws, r, "Total HC Shrinkage", totalHCLeave
    r = r + 1

    WriteKV ws, r, "Planned shrinkage", plShrink
    r = r + 1

    WriteKV ws, r, "Unplanned Shrinkage", unplShrink
    r = r + 1

    WriteKV ws, r, "Total Shrinkage %", totShrink
    r = r + 1

    If IsNumeric(reqHC) Then
        WriteKV ws, r, "Expected Labor Hours", Round(CDbl(reqHC) * 7.25, 2)
        r = r + 1
    End If

    If IsNumeric(actualIncl) Then
        WriteKV ws, r, "Actual Labor Hours", Round(CDbl(actualIncl) * 7.25, 2)
        r = r + 1
    End If

    r = r + 1

    WriteHeadcountSection = r

End Function

'==============================================================================
' Searches entire sheet and returns value from cell to the right
'==============================================================================

Private Function GetMetricValue(ws As Worksheet, MetricName As String) As Variant

    Dim c As Range

    Set c = ws.Cells.Find(What:=MetricName, _
                          LookIn:=xlValues, _
                          LookAt:=xlWhole, _
                          SearchOrder:=xlByRows, _
                          SearchDirection:=xlNext, _
                          MatchCase:=False)

    If Not c Is Nothing Then
        GetMetricValue = c.Offset(0, 1).value
    Else
        GetMetricValue = ""
    End If

End Function
'==============================================================================
'  SECTION 2 : SHIFT PERFORMANCE
'==============================================================================
Private Function WriteShiftPerformanceSection(ws As Worksheet, ByVal r As Long) As Long
    WriteSectionHeader ws, r, 1, "Shift performance"
    r = r + 1
    ws.Cells(r, 1).value = "SL%": r = r + 2
    WriteShiftPerformanceSection = r
End Function

'==============================================================================
'  SECTION 3 : SITE ACTIVITIES / FLIPS
'------------------------------------------------------------------------------
'  Reads "Flips details": Site, Start time (MST), End time (MST), Reason.
'  Builds a "Flipped to -Time (MST)" string of the form:
'     "17:10 MST- 18:48 MST"   (both times present)
'     "17:22 MST"              (only one time present)
'==============================================================================
Private Function WriteFlipsSection(ws As Worksheet, wb As Workbook, ByVal r As Long) As Long
    Dim src As Worksheet
    Dim cSite As Long, cStart As Long, cEnd As Long, cReason As Long
    Dim lastRow As Long, i As Long
    Dim site As String, startT As String, endT As String, reason As String
    Dim timeStr As String
    Dim shiftNo As String

    shiftNo = GetShiftNumber(wb)

    '--- Sub-title ----------------------------------------------------------
    ws.Cells(r, 1).value = "Sites switched to Local/Network"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    If Not SheetExists(wb, "Flips details") Then
        ws.Cells(r, 1).value = "(Flips details sheet not found.)": r = r + 2
        WriteFlipsSection = r
        Exit Function
    End If
    Set src = GetSheet(wb, "Flips details")

    '--- Locate columns by header text -------------------------------------
    cSite = FindColumn(src, Array("Site"))
    cStart = FindColumn(src, Array("Start time", "Start"))
    cEnd = FindColumn(src, Array("End time", "End"))
    cReason = FindColumn(src, Array("Reason"))
    lastRow = LastDataRow(src, IIf(cSite > 0, cSite, 1))

    '--- Header row for the flips table ------------------------------------
    ws.Cells(r, 1).value = "SHIFT " & shiftNo
    WriteTableHeaderRow ws, r, 3, Array("SITE", "Flipped to -Time (MST)", "Reason")
    ' Make the "SHIFT n" label bold on the left of the header row
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    '--- Data rows ----------------------------------------------------------
    For i = 2 To lastRow
        site = Trim(CStr(Nz(src.Cells(i, cSite).value, "")))
        If Len(site) > 0 And Not IsFootnote(site) Then
            startT = ""
            endT = ""
            reason = ""
            If cStart > 0 Then startT = Trim(CStr(Nz(src.Cells(i, cStart).value, "")))
            If cEnd > 0 Then endT = Trim(CStr(Nz(src.Cells(i, cEnd).value, "")))
            If cReason > 0 Then reason = Trim(CStr(Nz(src.Cells(i, cReason).value, "")))

            timeStr = FormatTimeRange(startT, endT)

            ws.Cells(r, 3).value = site
            ws.Cells(r, 4).value = timeStr
            ws.Cells(r, 5).value = reason
            r = r + 1
        End If
    Next i

    r = r + 1   ' trailing blank
    WriteFlipsSection = r
End Function

'==============================================================================
'  SECTION 4 : GRIDLOCK ENTRY REPORT
'------------------------------------------------------------------------------
'  Reads "Gridlock": SITE, Entry, Exit, SIM (V/P codes), Reason, ETA.
'  Classification rule (derived from the data, not hard-coded values):
'     Local  + Local    -> "Both"
'     Local  + Network  -> "Entry"
'     Network+ Local    -> "Exit"
'     (anything else)   -> falls back to a sensible label
'  Combined semicolon values (SIM/Reason/ETA) are preserved verbatim.
'  Footnote rows (e.g. "*NOTE: ...") are detected, skipped from the table,
'  and re-emitted afterwards as note lines.
'==============================================================================
Private Function WriteGridlockSection(ws As Worksheet, wb As Workbook, ByVal r As Long) As Long
    Dim src As Worksheet
    Dim cSite As Long, cEntry As Long, cExit As Long, cSIM As Long
    Dim cReason As Long, cETA As Long
    Dim lastRow As Long, i As Long
    Dim site As String, entryV As String, exitV As String
    Dim sim As String, reason As String, eta As Variant
    Dim classify As String
    Dim notes As String
    Dim arr() As String, k As Long

    If Not SheetExists(wb, "Gridlock") Then
        WriteSectionHeader ws, r, 5, Array("SITE", "Entry/Exit/Both", "SIM", "Reason", "ETA")
        r = r + 1
        ws.Cells(r, 1).value = "(Gridlock sheet not found.)": r = r + 2
        WriteGridlockSection = r
        Exit Function
    End If
    Set src = GetSheet(wb, "Gridlock")

    '--- Locate columns -----------------------------------------------------
    cSite = FindColumn(src, Array("SITE", "MEM3", "Site"))
    cEntry = FindColumn(src, Array("Entry", "Local/Network"))
    cExit = FindColumn(src, Array("Exit"))
    cSIM = FindColumn(src, Array("SIM", "V-codes", "V code"))
    cReason = FindColumn(src, Array("Reason", "Site Is Gridlocked"))
    cETA = FindColumn(src, Array("ETA", "<95% Threshold", "Threshold"))
    lastRow = LastDataRow(src, IIf(cSite > 0, cSite, 1))

    '--- Table header (light blue) -----------------------------------------
    WriteSectionHeader ws, r, 5, Array("SITE", "Entry/Exit/Both", "SIM", "Reason", "ETA")
    r = r + 1

    notes = ""
    For i = 2 To lastRow
        site = Trim(CStr(Nz(src.Cells(i, cSite).value, "")))
        If Len(site) = 0 Then GoTo NextRow

        '--- Footnote handling: collect & skip --------------------------------
        If IsFootnote(site) Then
            If Len(notes) > 0 Then notes = notes & vbLf
            notes = notes & site
            GoTo NextRow
        End If
        ' Only treat as a real row if it looks like a site code (alphanumeric,
        ' typically 3-5 chars, no spaces). This guards against stray text.
        If Not LooksLikeSiteCode(site) Then GoTo NextRow

        entryV = ""
        exitV = ""
        sim = ""
        reason = ""
        eta = ""
        If cEntry > 0 Then entryV = Trim(CStr(Nz(src.Cells(i, cEntry).value, "")))
        If cExit > 0 Then exitV = Trim(CStr(Nz(src.Cells(i, cExit).value, "")))
        If cSIM > 0 Then sim = Trim(CStr(Nz(src.Cells(i, cSIM).value, "")))
        If cReason > 0 Then reason = Trim(CStr(Nz(src.Cells(i, cReason).value, "")))
        If cETA > 0 Then eta = src.Cells(i, cETA).value

        classify = ClassifyGridlock(entryV, exitV)
        ' Check if reason contains "Site Is Gridlocked" and modify ETA accordingly
        Dim etaOutput As String
        Dim reasonParts() As String
        Dim etaParts() As String
        Dim j As Long
        Dim hasGridlock As Boolean

        ' Check if "Site Is Gridlocked" appears in the reason
        hasGridlock = (InStr(1, reason, "Site Is Gridlocked", vbTextCompare) > 0)

        If InStr(reason, ";") > 0 Then
         ' Multiple reasons - need to handle multiple ETAs
            reasonParts = Split(reason, ";")
            ReDim etaParts(LBound(reasonParts) To UBound(reasonParts))
            For j = LBound(reasonParts) To UBound(reasonParts)
                If LCase(Trim(reasonParts(j))) = LCase("Site Is Gridlocked") Then
                    etaParts(j) = "<95% Threshold"
                Else
                    etaParts(j) = FormatEta(eta)
                End If
            Next j
            etaOutput = Join(etaParts, "; ")
        Else
            ' Single reason
            If hasGridlock Then
                etaOutput = "<95% Threshold"
            Else
                etaOutput = FormatEta(eta)
            End If
        End If

        ws.Cells(r, 1).value = site
        ws.Cells(r, 2).value = classify
        ws.Cells(r, 3).value = sim
        ws.Cells(r, 4).value = reason
        ws.Cells(r, 5).value = etaOutput
        r = r + 1
NextRow:
    Next i

    '--- Re-emit footnotes --------------------------------------------------
    If Len(notes) > 0 Then
        arr = Split(notes, vbLf)
        For k = LBound(arr) To UBound(arr)
            ws.Cells(r, 1).value = arr(k)
            ws.Cells(r, 1).Font.Italic = True
            r = r + 1
        Next k
    End If

    r = r + 1   ' trailing blank
    WriteGridlockSection = r
End Function

'==============================================================================
'  SECTION 5 : QUALITY SIMS
'------------------------------------------------------------------------------
'  Reads "Quality sims": ShortId, AssigneeIdentity, (Shift), (Age in days).
'   * Shift is (re)derived from the assignee login via login_to_shift().
'   * Age in days is a POSITIVE whole number = current date - create date.
'     If the source provides an explicit create date we compute from it;
'     otherwise we fall back to any pre-computed positive age in the sheet.
'==============================================================================
Private Function WriteQualitySimsSection(ws As Worksheet, wb As Workbook, ByVal r As Long) As Long
    Dim src As Worksheet
    Dim cId As Long, cAssignee As Long, cShift As Long, cAge As Long, cCreate As Long
    Dim lastRow As Long, i As Long
    Dim shortId As String, assignee As String, shiftVal As String
    Dim ageVal As Variant, createVal As Variant

    '--- Pending SIMs label -------------------------------------------------
    ws.Cells(r, 1).value = "Pending SIMs:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    If Not SheetExists(wb, "Quality sims") Then
        WriteSectionHeader ws, r, 4, Array("ShortId", "AssigneeIdentity", "Shift", "Age in days")
        r = r + 1
        ws.Cells(r, 1).value = "(Quality sims sheet not found.)": r = r + 2
        WriteQualitySimsSection = r
        Exit Function
    End If
    Set src = GetSheet(wb, "Quality sims")

    '--- Locate columns -----------------------------------------------------
    cId = FindColumn(src, Array("ShortId", "Short Id", "Id"))
    cAssignee = FindColumn(src, Array("AssigneeIdentity", "Assignee", "Login"))
    cShift = FindColumn(src, Array("Shift"))
    cAge = FindColumn(src, Array("Age in days", "Age"))
    cCreate = FindColumn(src, Array("CreateDate", "Create Date", "Created"))
    lastRow = LastDataRow(src, IIf(cId > 0, cId, 1))

    '--- Header (light blue) ------------------------------------------------
    WriteSectionHeader ws, r, 4, Array("ShortId", "AssigneeIdentity", "Shift", "Age in days")
    r = r + 1

    For i = 2 To lastRow
        shortId = Trim(CStr(Nz(src.Cells(i, cId).value, "")))
        If Len(shortId) = 0 Then GoTo NextRow

        assignee = ""
        If cAssignee > 0 Then assignee = Trim(CStr(Nz(src.Cells(i, cAssignee).value, "")))

        '--- Derive Shift from login (authoritative) -------------------------
        shiftVal = login_to_shift(assignee)

        '--- Age in days : positive whole number -----------------------------
        ageVal = ""
        If cCreate > 0 Then
            createVal = src.Cells(i, cCreate).value
            If IsDate(createVal) Then
                ageVal = CLng(Int(Date - CDate(createVal)))   ' Date - CreateDate
                If ageVal < 0 Then ageVal = Abs(ageVal)        ' force positive
            End If
        End If
        ' Fallback: use any pre-computed age, made positive
        If ageVal = "" And cAge > 0 Then
            If IsNumeric(src.Cells(i, cAge).value) Then
                ageVal = Abs(CLng(src.Cells(i, cAge).value))
            End If
        End If

        ws.Cells(r, 1).value = shortId
        ws.Cells(r, 2).value = assignee
        ws.Cells(r, 3).value = shiftVal
        ws.Cells(r, 4).value = ageVal
        r = r + 1
NextRow:
    Next i

    r = r + 1
    WriteQualitySimsSection = r
End Function

'==============================================================================
'==============================================================================
'  HELPER FUNCTIONS
'==============================================================================
'==============================================================================

'------------------------------------------------------------------------------
'  login_to_shift : maps an assignee login to its shift (S1/S2/S3).
'  Defined explicitly as a Public Function so it is always resolvable
'  (fixes the prior 'login_to_shift is not defined' failure).
'  Unknown / blank logins default to "S2".
'------------------------------------------------------------------------------
Public Function login_to_shift(ByVal login As String) As String
    Dim L As String
    L = LCase(Trim(login))

    Select Case L
        '--- Shift 3 -------------------------------------------------------
        Case "arindrac", "ashpindi", "barnalm", "bhagyasd", _
             "dinasats", "juganesh", "saamerud"
            login_to_shift = "S3"

        '--- Shift 1 -------------------------------------------------------
        Case "agovindu", "amuddin", "bulusus", "goutamsr", _
             "kumabisk", "slwf", "saipotru"
            login_to_shift = "S1"

        '--- Shift 2 (explicit) -------------------------------------------
        Case "hsamukes", "ssolins", "ummadb"
            login_to_shift = "S2"

        '--- Default ------------------------------------------------------
        Case Else
            login_to_shift = "S2"
    End Select
End Function

'------------------------------------------------------------------------------
'  OrdinalSuffix : returns the ordinal suffix for a day-of-month number.
'  e.g. 1->"st", 2->"nd", 3->"rd", 4..20->"th", 21->"st", etc.
'------------------------------------------------------------------------------
Public Function OrdinalSuffix(ByVal dayNum As Long) As String
    Dim n As Long
    n = dayNum Mod 100
    If n >= 11 And n <= 13 Then
        OrdinalSuffix = "th"
    Else
        Select Case dayNum Mod 10
            Case 1: OrdinalSuffix = "st"
            Case 2: OrdinalSuffix = "nd"
            Case 3: OrdinalSuffix = "rd"
            Case Else: OrdinalSuffix = "th"
        End Select
    End If
End Function

'------------------------------------------------------------------------------
'  FormatOrdinalDate : turns a Date into "19th June, 2026".
'------------------------------------------------------------------------------
Public Function FormatOrdinalDate(ByVal d As Date) As String
    Dim dy As Long
    dy = Day(d)
    FormatOrdinalDate = dy & OrdinalSuffix(dy) & " " & Format(d, "mmmm") & _
                        ", " & Year(d)
End Function

'------------------------------------------------------------------------------
'  FormatTimeRange : builds the "start- end" MST string.
'    * Each part is normalized so it ends with exactly one " MST".
'    * If only one of the two times is present, returns just that one.
'    * If neither is present, returns "".
'  Examples:
'    ("17:10 MST","18:48 MST") -> "17:10 MST- 18:48 MST"
'    ("","17:22 MST")          -> "17:22 MST"
'    ("17:39 MST","")          -> "17:39 MST"
'------------------------------------------------------------------------------
Public Function FormatTimeRange(ByVal startT As String, ByVal endT As String) As String
    Dim s As String, e As String
    s = NormalizeMst(startT)
    e = NormalizeMst(endT)

    If Len(s) > 0 And Len(e) > 0 Then
        FormatTimeRange = s & "- " & e
    ElseIf Len(s) > 0 Then
        FormatTimeRange = s
    ElseIf Len(e) > 0 Then
        FormatTimeRange = e
    Else
        FormatTimeRange = ""
    End If
End Function

'------------------------------------------------------------------------------
'  NormalizeMst : ensures a non-empty time string ends with a single " MST".
'  Accepts raw "17:10", "17:10 MST", Excel time serials, etc.
'------------------------------------------------------------------------------
Private Function NormalizeMst(ByVal t As String) As String
    Dim v As String
    v = Trim(t)
    If Len(v) = 0 Then
        NormalizeMst = ""
        Exit Function
    End If

    ' If Excel stored it as a real time value coerced to string, try to format
    If IsNumeric(v) Then
        If CDbl(v) >= 0 And CDbl(v) < 1 Then
            v = Format(CDbl(v), "hh:mm")
        End If
    End If

    ' Strip any existing MST (case-insensitive) then re-append a clean suffix
    If LCase(Right(v, 4)) = " mst" Then
        v = Trim(Left(v, Len(v) - 4))
    ElseIf LCase(Right(v, 3)) = "mst" Then
        v = Trim(Left(v, Len(v) - 3))
    End If

    NormalizeMst = v & MST
End Function

'------------------------------------------------------------------------------
'  ClassifyGridlock : maps (Entry,Exit) Local/Network pair to Entry/Exit/Both.
'    Local  + Local    -> "Both"     (gridlocked on both ends)
'    Local  + Network  -> "Entry"    (entry still local => entry-side gridlock)
'    Network+ Local    -> "Exit"     (exit still local  => exit-side gridlock)
'    Network+ Network  -> "Neither"  (defensive; not seen in data)
'------------------------------------------------------------------------------
Private Function ClassifyGridlock(ByVal entryV As String, ByVal exitV As String) As String
    Dim e As String, x As String
    e = LCase(Trim(entryV))
    x = LCase(Trim(exitV))

    If e = "local" And x = "local" Then
        ClassifyGridlock = "Both"
    ElseIf e = "local" And x = "network" Then
        ClassifyGridlock = "Entry"
    ElseIf e = "network" And x = "local" Then
        ClassifyGridlock = "Exit"
    ElseIf e = "network" And x = "network" Then
        ClassifyGridlock = "Neither"
    Else
        ' Unknown / partial data: best-effort label
        If e = "local" Then
            ClassifyGridlock = "Entry"
        ElseIf x = "local" Then
            ClassifyGridlock = "Exit"
        Else
            ClassifyGridlock = Trim(entryV & "/" & exitV)
        End If
    End If
End Function

'------------------------------------------------------------------------------
'  FormatEta : pretty-prints an ETA cell. Plain single dates are returned as
'  "yyyy-mm-dd"; combined "2026-06-15; 2026-12-31" and text such as
'  "<95% Threshold" are returned verbatim.
'------------------------------------------------------------------------------
Private Function FormatEta(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then
        FormatEta = ""
    ElseIf IsDate(v) Then
        FormatEta = Format(CDate(v), "yyyy-mm-dd")
    Else
        FormatEta = Trim(CStr(v))   ' preserve combined / text values
    End If
End Function

'------------------------------------------------------------------------------
'  IsFootnote : True when a cell is a footnote / note row rather than data.
'------------------------------------------------------------------------------
Private Function IsFootnote(ByVal s As String) As Boolean
    Dim t As String
    t = LCase(Trim(s))
    IsFootnote = (Left(t, 1) = "*") Or (InStr(t, "note:") > 0) Or _
                 (InStr(t, "follow up") > 0)
End Function

'------------------------------------------------------------------------------
'  LooksLikeSiteCode : True for short alphanumeric site codes (e.g. KSBD,
'  ONT2, V-free, no spaces, length 2..6). Guards the gridlock table against
'  stray prose rows.
'------------------------------------------------------------------------------
Private Function LooksLikeSiteCode(ByVal s As String) As Boolean
    Dim t As String, i As Long, ch As String
    t = Trim(s)
    If Len(t) < 2 Or Len(t) > 6 Then
        LooksLikeSiteCode = False
        Exit Function
    End If
    If InStr(t, " ") > 0 Then
        LooksLikeSiteCode = False
        Exit Function
    End If
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") _
                Or (ch >= "0" And ch <= "9")) Then
            LooksLikeSiteCode = False
            Exit Function
        End If
    Next i
    LooksLikeSiteCode = True
End Function

'------------------------------------------------------------------------------
'  SheetExists : case-insensitive existence check.
'------------------------------------------------------------------------------
Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If LCase(Trim(ws.Name)) = LCase(Trim(sheetName)) Then
            SheetExists = True
            Exit Function
        End If
    Next ws
    SheetExists = False
End Function

'------------------------------------------------------------------------------
'  GetSheet : case-insensitive sheet fetch (returns Nothing if missing).
'------------------------------------------------------------------------------
Public Function GetSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If LCase(Trim(ws.Name)) = LCase(Trim(sheetName)) Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
    Set GetSheet = Nothing
End Function

'------------------------------------------------------------------------------
'  GetOrCreateSheet : returns the named sheet, creating it if absent.
'------------------------------------------------------------------------------
Public Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    Set ws = GetSheet(wb, sheetName)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

'------------------------------------------------------------------------------
'  FindColumn : returns the 1-based column whose header (row 1) matches any of
'  the candidate strings (case-insensitive, partial match). 0 if not found.
'------------------------------------------------------------------------------
Public Function FindColumn(ByVal ws As Worksheet, ByVal candidates As Variant) As Long
    Dim lastCol As Long, c As Long, k As Long
    Dim hdr As String, cand As String

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then lastCol = ws.UsedRange.Columns.Count

    ' First pass: exact match (preferred)
    For c = 1 To lastCol
        hdr = LCase(Trim(CStr(Nz(ws.Cells(1, c).value, ""))))
        For k = LBound(candidates) To UBound(candidates)
            cand = LCase(Trim(CStr(candidates(k))))
            If hdr = cand And Len(cand) > 0 Then
                FindColumn = c
                Exit Function
            End If
        Next k
    Next c

    ' Second pass: partial / contains match
    For c = 1 To lastCol
        hdr = LCase(Trim(CStr(Nz(ws.Cells(1, c).value, ""))))
        For k = LBound(candidates) To UBound(candidates)
            cand = LCase(Trim(CStr(candidates(k))))
            If Len(cand) > 0 And Len(hdr) > 0 Then
                If InStr(hdr, cand) > 0 Then
                    FindColumn = c
                    Exit Function
                End If
            End If
        Next k
    Next c

    FindColumn = 0
End Function

'------------------------------------------------------------------------------
'  LastDataRow : last used row within a given column.
'------------------------------------------------------------------------------
Public Function LastDataRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    If col < 1 Then col = 1
    LastDataRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If LastDataRow < 1 Then LastDataRow = 1
End Function

'------------------------------------------------------------------------------
'  LookupKeyValue : in a 2-column key/value sheet, return the value (col 2)
'  for the first row whose key (col 1) contains the supplied key text.
'------------------------------------------------------------------------------
Public Function LookupKeyValue(ByVal ws As Worksheet, ByVal keyText As String) As Variant
    Dim lastRow As Long, i As Long, k As String, target As String
    target = LCase(Trim(keyText))
    lastRow = LastDataRow(ws, 1)
    For i = 1 To lastRow
        k = LCase(Trim(CStr(Nz(ws.Cells(i, 1).value, ""))))
        If k = target Then                  ' exact first
            LookupKeyValue = ws.Cells(i, 2).value
            Exit Function
        End If
    Next i
    For i = 1 To lastRow                     ' then partial
        k = LCase(Trim(CStr(Nz(ws.Cells(i, 1).value, ""))))
        If Len(k) > 0 And InStr(k, target) > 0 Then
            LookupKeyValue = ws.Cells(i, 2).value
            Exit Function
        End If
    Next i
    LookupKeyValue = Empty
End Function

'------------------------------------------------------------------------------
'  GetShiftNumber : derives "1"/"2"/"3" from the headcount "Shift -3" line,
'  defaulting to "3" if not determinable.
'------------------------------------------------------------------------------
Private Function GetShiftNumber(ByVal wb As Workbook) As String
    Dim src As Worksheet, raw As String, i As Long, ch As String
    GetShiftNumber = "3"
    If Not SheetExists(wb, "Headcount details") Then Exit Function
    Set src = GetSheet(wb, "Headcount details")
    raw = LCase(CStr(Nz(src.Cells(1, 1).value, "")))   ' e.g. "shift -3"
    For i = 1 To Len(raw)
        ch = Mid(raw, i, 1)
        If ch >= "1" And ch <= "9" Then
            GetShiftNumber = ch
            Exit Function
        End If
    Next i
End Function

'------------------------------------------------------------------------------
'  GetReportDate : returns the report/week date from headcount, else Empty.
'------------------------------------------------------------------------------
Private Function GetReportDate(ByVal wb As Workbook) As Variant
    Dim src As Worksheet, v As Variant
    GetReportDate = Empty
    If Not SheetExists(wb, "Headcount details") Then Exit Function
    Set src = GetSheet(wb, "Headcount details")
    v = LookupKeyValue(src, "Week")
    If IsDate(v) Then GetReportDate = v
End Function

'------------------------------------------------------------------------------
'  Nz : null/empty coalesce helper (returns alt when value is empty/null).
'------------------------------------------------------------------------------
Public Function Nz(ByVal v As Variant, Optional ByVal alt As Variant = "") As Variant
    If IsNull(v) Or IsEmpty(v) Then
        Nz = alt
    ElseIf VarType(v) = vbString Then
        If Len(v) = 0 Then Nz = alt Else Nz = v
    Else
        Nz = v
    End If
End Function

'==============================================================================
'  FORMATTING HELPERS
'==============================================================================

'------------------------------------------------------------------------------
'  WriteSectionHeader : writes a light-blue, bold, bordered header.
'  - If 'labels' is a single string, it spans one cell.
'  - If 'labels' is an Array, each label fills consecutive columns 1..N.
'  'span' is the number of columns to color (for single-string headers).
'------------------------------------------------------------------------------
Private Sub WriteSectionHeader(ByVal ws As Worksheet, ByVal r As Long, _
                               ByVal span As Long, ByVal labels As Variant)
    Dim k As Long, nCols As Long
    Dim rng As Range

    If IsArray(labels) Then
        nCols = UBound(labels) - LBound(labels) + 1
        For k = LBound(labels) To UBound(labels)
            ws.Cells(r, k - LBound(labels) + 1).value = labels(k)
        Next k
    Else
        nCols = span
        ws.Cells(r, 1).value = CStr(labels)
    End If

    Set rng = ws.Range(ws.Cells(r, 1), ws.Cells(r, nCols))
    ApplyHeaderStyle rng
End Sub

'------------------------------------------------------------------------------
'  WriteTableHeaderRow : like WriteSectionHeader, but starts headers at a
'  given column offset (used for the flips table which begins at column 3).
'------------------------------------------------------------------------------
Private Sub WriteTableHeaderRow(ByVal ws As Worksheet, ByVal r As Long, _
                                ByVal startCol As Long, ByVal labels As Variant)
    Dim k As Long, c As Long
    Dim rng As Range
    c = startCol
    For k = LBound(labels) To UBound(labels)
        ws.Cells(r, c).value = labels(k)
        c = c + 1
    Next k
    Set rng = ws.Range(ws.Cells(r, startCol), ws.Cells(r, c - 1))
    ApplyHeaderStyle rng
End Sub

'------------------------------------------------------------------------------
'  ApplyHeaderStyle : light blue fill + bold black text + borders + center.
'------------------------------------------------------------------------------
Private Sub ApplyHeaderStyle(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(HEADER_R, HEADER_G, HEADER_B)   ' RGB(173,216,230)
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)                            ' black text
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(0, 0, 0)
    End With
End Sub

'------------------------------------------------------------------------------
'  WriteKV : writes a label in col 1 (bold) and a value in col 2.
'------------------------------------------------------------------------------
Private Sub WriteKV(ByVal ws As Worksheet, ByVal r As Long, _
                    ByVal label As String, ByVal value As Variant)
    ws.Cells(r, 1).value = label
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 2).value = value
End Sub

'------------------------------------------------------------------------------
'  FinalizeSheet : auto-fit columns, add light borders to the data block,
'  and freeze the top rows.
'------------------------------------------------------------------------------
Private Sub FinalizeSheet(ByVal ws As Worksheet)
    Dim lastRow As Long, lastCol As Long

    '--- Auto-fit used columns ---------------------------------------------
    ws.Columns("A:F").AutoFit
    ' Guard against overly wide SIM/Reason columns
    If ws.Columns("C").ColumnWidth > 45 Then ws.Columns("C").ColumnWidth = 45
    If ws.Columns("D").ColumnWidth > 45 Then ws.Columns("D").ColumnWidth = 45

    '--- Freeze top rows (intro/title) -------------------------------------
    Call FinalFormatting(ws)
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        ws.Range("A5").Select       ' freeze first 4 rows
        .FreezePanes = True
    End With
    ws.Range("A1").Select
End Sub
 
 Sub SendOutputSheetAsEmail()
    Dim ws As Worksheet
    Dim OutApp As Object
    Dim OutMail As Object
    Dim rng As Range
    Dim htmlBody As String

    ' --- The sheet holding your formatted output ---
    Set ws = ThisWorkbook.Sheets("Output") ' <-- change to your output sheet name

    ' The range you want in the email (used range, or set explicitly)
    Set rng = ws.UsedRange
    ' Or fixed: Set rng = ws.Range("A1:B30")

    htmlBody = RangeToHTML(rng)

    ' --- Create Outlook draft ---
    On Error Resume Next
    Set OutApp = GetObject(, "Outlook.Application")   ' use running instance
    If OutApp Is Nothing Then Set OutApp = CreateObject("Outlook.Application")
    On Error GoTo 0

    Set OutMail = OutApp.CreateItem(0)   ' 0 = olMailItem

    With OutMail
        .To = ""                                  ' fill in or leave blank
        .CC = ""
        .Subject = "Shift Wash for Shift 3 as on- " & Format(Date, "mm/dd/yyyy")
        .htmlBody = htmlBody & "<p>Thanks,<br>" & Application.UserName & "</p>"
        .Display   ' opens the draft for review; use .Send to send automatically
    End With

    Set OutMail = Nothing
    Set OutApp = Nothing

    MsgBox "Outlook draft created.", vbInformation
End Sub

Private Function RangeToHTML(rng As Range) As String
    Dim fso As Object, ts As Object
    Dim TempFile As String
    Dim wb As Workbook

    TempFile = Environ$("temp") & "\rngtemp_" & Format(Now, "hhmmss") & ".htm"

    ' Copy the range to a new temp workbook
    rng.Copy
    Set wb = Workbooks.Add(1)
    With wb.Sheets(1)
        .Cells(1).PasteSpecial Paste:=8            ' column widths
        .Cells(1).PasteSpecial xlPasteValues
        .Cells(1).PasteSpecial xlPasteFormats
        .Cells(1).Select
        Application.CutCopyMode = False
        On Error Resume Next
        .DrawingObjects.Visible = True
        .DrawingObjects.Delete
        On Error GoTo 0
    End With

    ' Publish that sheet to an HTML file
    With wb.PublishObjects.Add( _
         SourceType:=xlSourceRange, _
         Filename:=TempFile, _
         Sheet:=wb.Sheets(1).Name, _
         Source:=wb.Sheets(1).UsedRange.Address, _
         HtmlType:=xlHtmlStatic)
        .Publish (True)
    End With

    ' Read the file back into a string
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.GetFile(TempFile).OpenAsTextStream(1, -2)   ' ForReading, TristateUseDefault
    RangeToHTML = ts.ReadAll
    ts.Close

    ' Clean up
    RangeToHTML = Replace(RangeToHTML, "align=center x:publishsource=", _
                          "align=left x:publishsource=")
    wb.Close SaveChanges:=False
    Kill TempFile

    Set ts = Nothing
    Set fso = Nothing
    Set wb = Nothing
End Function




'=========================================================
' FINAL FORMATTING
'=========================================================
Private Sub FinalFormatting(ByVal ws As Worksheet)

    Dim AttendanceRow As Long
    Dim SitesRow As Long
    Dim GridlockRow As Long
    Dim PendingRow As Long
    Dim lastRow As Long

    AttendanceRow = FindRow(ws, "ATTENDANCE")
    SitesRow = FindRow(ws, "Sites switched to Local/Network")
    GridlockRow = FindGridlockHeader(ws)
    PendingRow = FindRow(ws, "Pending SIMs:")

    '------------------------------------------------------
    'Attendance
    '------------------------------------------------------
    If AttendanceRow > 0 Then

        With ws.Range(ws.Cells(AttendanceRow, 1), ws.Cells(AttendanceRow, 2))
            .Merge
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

        If SitesRow > 0 Then
            lastRow = SitesRow - 2
        Else
            lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        End If

        ApplyBorders ws.Range(ws.Cells(AttendanceRow, 1), ws.Cells(lastRow, 2))

    End If

    '------------------------------------------------------
    'Sites Switched
    '------------------------------------------------------
    If SitesRow > 0 Then

        With ws.Range(ws.Cells(SitesRow, 1), ws.Cells(SitesRow, 2))
            .Merge
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

        If GridlockRow > 0 Then
            lastRow = GridlockRow - 2
        Else
            lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        End If

        ApplyBorders ws.Range(ws.Cells(SitesRow, 1), ws.Cells(lastRow, 5))

    End If

    '------------------------------------------------------
    'Gridlock
    '------------------------------------------------------
    If GridlockRow > 0 Then

        If PendingRow > 0 Then
            lastRow = PendingRow - 2
        Else
            lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        End If

        ApplyBorders ws.Range(ws.Cells(GridlockRow, 1), ws.Cells(lastRow, 5))

    End If

    '------------------------------------------------------
    'Pending SIMs
    '------------------------------------------------------
    If PendingRow > 0 Then

        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

        ApplyBorders ws.Range(ws.Cells(PendingRow, 1), ws.Cells(lastRow, 4))

    End If

End Sub

'=========================================================
'Applies alignment and full borders
'=========================================================
Private Sub ApplyBorders(rng As Range)

    With rng

        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter

        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(0, 0, 0)

    End With

End Sub

'=========================================================
'Find heading row
'=========================================================
Private Function FindRow(ws As Worksheet, txt As String) As Long

    Dim c As Range

    Set c = ws.Cells.Find(What:=txt, _
                          LookIn:=xlValues, _
                          LookAt:=xlWhole, _
                          SearchOrder:=xlByRows, _
                          SearchDirection:=xlNext)

    If Not c Is Nothing Then
        FindRow = c.Row
    Else
        FindRow = 0
    End If

End Function

'=========================================================
'Find the Gridlock table header only
'=========================================================
Private Function FindGridlockHeader(ws As Worksheet) As Long

    Dim c As Range
    Dim FirstAddress As String

    Set c = ws.Columns(1).Find("SITE", LookIn:=xlValues, LookAt:=xlWhole)

    If c Is Nothing Then Exit Function

    FirstAddress = c.Address

    Do

        If UCase(ws.Cells(c.Row, 2).value) = "ENTRY/EXIT/BOTH" Then
            FindGridlockHeader = c.Row
            Exit Function
        End If

        Set c = ws.Columns(1).FindNext(c)

        If c Is Nothing Then Exit Do

    Loop Until c.Address = FirstAddress

End Function




Sub Quality()
'
' Quality Macro
'

'
    Rows("1:1").Select
    Selection.AutoFilter
    ActiveSheet.Range("$A$1:$D$78").AutoFilter Field:=2, Criteria1:="="
    Rows("2:78").Select
    Selection.Delete Shift:=xlUp
    ActiveWindow.SmallScroll Down:=-14
    ActiveSheet.Range("$A$1:$D$17").AutoFilter Field:=2
    Columns("C:C").Select
    Selection.TextToColumns Destination:=Range("C1"), DataType:=xlDelimited, _
        TextQualifier:=xlDoubleQuote, ConsecutiveDelimiter:=False, Tab:=True, _
        Semicolon:=False, Comma:=False, Space:=False, Other:=True, OtherChar _
        :="T", FieldInfo:=Array(Array(1, 3), Array(2, 1)), TrailingMinusNumbers:=True
    Columns("D:D").Select
    Selection.Delete Shift:=xlToLeft
    Range("D2").Select
    ActiveCell.FormulaR1C1 = "=TODAY()"
    Range("D2").Select
    Selection.AutoFill Destination:=Range("D2:D17")
    Range("D2:D17").Select
    Range("E2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E2").Select
    Selection.AutoFill Destination:=Range("E2:E17")
    Range("E2:E17").Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Columns("C:D").Select
    Range("D1").Activate
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlToLeft
    Range("C1").Select
    ActiveCell.FormulaR1C1 = "Age in days"
    Columns("C:C").Select
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("C1").Select
    ActiveCell.FormulaR1C1 = "Shift"
    Range("C2").Select
    ActiveCell.FormulaR1C1 = _
        "=IFERROR(VLOOKUP(RC[-1],Sheet1!C[-2]:C[-1],2,FALSE),""S2"")"
    Range("C2").Select
    Selection.AutoFill Destination:=Range("C2:C17")
    Range("C2:C17").Select
    Range("A1:D17").Select
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Range("A1:D1").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.399975585192419
        .PatternTintAndShade = 0
    End With
    Selection.Font.Bold = True
    Columns("D:D").EntireColumn.AutoFit
    Columns("C:C").EntireColumn.AutoFit
    Columns("B:B").EntireColumn.AutoFit
    Rows("1:1").Select
    Selection.AutoFilter
    Selection.AutoFilter
    ActiveWorkbook.Worksheets("Quality sims").AutoFilter.Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("Quality sims").AutoFilter.Sort.SortFields.Add2 Key _
        :=Range("D1"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:= _
        xlSortNormal
    With ActiveWorkbook.Worksheets("Quality sims").AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    Rows("1:1").Select
    Selection.AutoFilter
    Range("G3").Select
End Sub

'=========================
'  END OF MODULE
'=========================






