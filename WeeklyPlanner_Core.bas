Option Explicit

'==================================================================================
' PROJECT: 2026 DIGITAL PLANNER (ETSY GLOBAL EDITION)
' MODULE:  Weekly Planner Core
' AUTHOR:  Zeynep (Junior QA) & AI Assistant
' DESCRIPTION: Generates 52 weekly spreads + 52 matching note pages.
'              Optimized for performance and stability.
' AESTHETIC: Clean Girl / Coquette / Minimalist
'==================================================================================

' --- CONSTANTS & CONFIGURATION ---
Private Const FONT_MAIN As String = "Candara"
Private Const FONT_SCRIPT As String = "Segoe Script"
Private Const FONT_NUMS As String = "Century"
Private Const COL_BORDER As Long = 10921638          ' Soft Grey (RGB 166,166,166)
Private Const COL_CHECKBOX As Long = 9662683         ' Dusty Pink (RGB 219,112,147)

'========================
' ENTRY POINT
'========================
Public Sub Create2026EtsyPlanner_Stable()
    Const START_DATE As Date = #12/29/2025#
    Const END_DATE   As Date = #1/3/2027#

    Dim outWB As Workbook
    Dim wsTempWeek As Worksheet, wsTempNote As Worksheet
    Dim wsWeek As Worksheet, wsNote As Worksheet
    Dim events As Object
    Dim weekStart As Date
    Dim i As Long, weeksCount As Long
    Dim sheetNameWeek As String, sheetNameNote As String
    Dim monthColor As Long

    On Error GoTo CleanFail

    ' --- PERFORMANCE OPTIMIZATION (CRITICAL) ---
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.PrintCommunication = False ' Disables printer communication for speed

    Set outWB = ThisWorkbook
    
    ' 1. CLEANUP OLD TEMPLATES
    SafeDeleteSheet outWB, "TEMPLATE_WEEK"
    SafeDeleteSheet outWB, "TEMPLATE_NOTE"

    ' 2. CREATE TEMPLATES (PageSetup is done ONCE here)
    ' A) Weekly Template
    Set wsTempWeek = outWB.Worksheets.Add(After:=outWB.Worksheets(outWB.Worksheets.Count))
    wsTempWeek.Name = "TEMPLATE_WEEK"
    BuildTemplate_Week wsTempWeek 
    
    ' B) Notes Template
    Set wsTempNote = outWB.Worksheets.Add(After:=outWB.Worksheets(outWB.Worksheets.Count))
    wsTempNote.Name = "TEMPLATE_NOTE"
    BuildTemplate_Notes wsTempNote 

    ' Initialize Holidays
    Set events = BuildEvents(START_DATE, END_DATE)
    weeksCount = DateDiff("d", START_DATE, END_DATE) \ 7 + 1

    ' 3. GENERATION LOOP (Copy only, minimal processing)
    For i = 0 To weeksCount - 1
        weekStart = DateAdd("d", 7 * i, START_DATE)
        sheetNameWeek = "W" & Format$(i + 1, "00")
        sheetNameNote = "N" & Format$(i + 1, "00")
        
        ' Clean existing sheets if re-run
        SafeDeleteSheet outWB, sheetNameWeek
        SafeDeleteSheet outWB, sheetNameNote

        ' A) Copy Weekly Page
        wsTempWeek.Copy After:=outWB.Worksheets(outWB.Worksheets.Count)
        Set wsWeek = outWB.Worksheets(outWB.Worksheets.Count)
        wsWeek.Name = sheetNameWeek
        wsWeek.Tab.Color = xlNone
        
        ' B) Copy Notes Page
        wsTempNote.Copy After:=outWB.Worksheets(outWB.Worksheets.Count)
        Set wsNote = outWB.Worksheets(outWB.Worksheets.Count)
        wsNote.Name = sheetNameNote
        wsNote.Tab.Color = xlNone
        
        ' C) Customize Content & Colors
        monthColor = GetMonthPink(Month(weekStart))
        wsWeek.Range("A1:E1").Interior.Color = monthColor
        wsNote.Range("A1:E1").Interior.Color = monthColor
        
        FillWeek wsWeek, weekStart, events
        
        ' Memory Management / Status Update
        If i Mod 10 = 0 Then
            DoEvents
            Application.StatusBar = "Creating: Week " & (i + 1) & " / " & weeksCount
        End If
    Next i

    ' Delete Templates
    SafeDeleteSheet outWB, "TEMPLATE_WEEK"
    SafeDeleteSheet outWB, "TEMPLATE_NOTE"

    ' Final View Settings
    On Error Resume Next
    outWB.Worksheets("W01").Activate
    ActiveWindow.View = xlPageBreakPreview
    ActiveWindow.Zoom = 100
    On Error GoTo CleanFail

CleanExit:
    Application.StatusBar = False
    Application.PrintCommunication = True ' Re-enable printer comms
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "2026 Planner Generation Complete! 🎀✨", vbInformation
    Exit Sub

CleanFail:
    MsgBox "Error: " & Err.Description
    Resume CleanExit
End Sub

'========================
' TEMPLATE BUILDERS
'========================
Private Sub BuildTemplate_Week(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.Interior.Color = xlNone

    ' Column Widths
    ws.Columns("A").ColumnWidth = 33
    ws.Columns("B").ColumnWidth = 2
    ws.Columns("C").ColumnWidth = 33
    ws.Columns("D").ColumnWidth = 2
    ws.Columns("E").ColumnWidth = 33

    ' Base Font Settings
    With ws.Range("A:E")
        .Font.Name = FONT_MAIN
        .Font.Size = 10
        .Font.Color = RGB(80, 80, 80)
        .VerticalAlignment = xlCenter
    End With

    ' Row Heights
    ws.Rows("1:50").RowHeight = 22
    ws.Rows(1).RowHeight = 50
    ws.Rows(2).RowHeight = 15

    Dim r
    For Each r In Array(3, 13, 23)
        ws.Rows(r).RowHeight = 24
    Next r
    For Each r In Array(4, 14, 24)
        ws.Rows(r).RowHeight = 24
    Next r

    ' Top Bar
    With ws.Range("A1:E1")
        .Merge
        .Value = ""
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With

    ' Daily Blocks
    FormatBox ws, ws.Range("A3:A11"), True
    FormatBox ws, ws.Range("C3:C11"), True
    FormatBox ws, ws.Range("E3:E11"), True
    FormatBox ws, ws.Range("A13:A21"), True
    FormatBox ws, ws.Range("C13:C21"), True
    FormatBox ws, ws.Range("E13:E21"), True
    FormatBox ws, ws.Range("A23:A31"), True
    
    ' To Do List (with 8 Checkboxes)
    FormatBox ws, ws.Range("C23:C31"), False
    ws.Range("C23").Value = "TO DO"
    ws.Range("C23").Font.Bold = True
    ws.Range("C23").HorizontalAlignment = xlCenter
    
    Dim rBox As Long
    For rBox = 24 To 31
        With ws.Range("C" & rBox)
            .Value = ChrW(9744) ' Checkbox Symbol
            .Font.Name = "Segoe UI Symbol"
            .Font.Size = 11
            .Font.Color = COL_CHECKBOX
            .HorizontalAlignment = xlLeft
            .IndentLevel = 1
        End With
    Next rBox
    
    ' Gratitude Section
    FormatBox ws, ws.Range("E23:E31"), False
    ws.Range("E23").Value = "GRATITUDE"
    ws.Range("E23").Font.Bold = True
    ws.Range("E23").HorizontalAlignment = xlCenter

    SetupPageLayout ws
End Sub

Private Sub BuildTemplate_Notes(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.Interior.Color = xlNone

    ws.Columns("A").ColumnWidth = 33
    ws.Columns("B").ColumnWidth = 2
    ws.Columns("C").ColumnWidth = 33
    ws.Columns("D").ColumnWidth = 2
    ws.Columns("E").ColumnWidth = 33

    ws.Rows(1).RowHeight = 50
    ws.Rows(2).RowHeight = 15
    
    ' Header
    With ws.Range("A1:E1")
        .Merge
        .Value = "Notes & Thoughts"
        .Font.Name = FONT_SCRIPT
        .Font.Size = 20
        .Font.Bold = True
        .Font.Color = RGB(100, 100, 100)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlNone
    End With

    ' Lined Paper Effect
    Dim r As Long
    For r = 3 To 31
        ws.Rows(r).RowHeight = 24
        With ws.Range("A" & r & ":E" & r).Borders(xlEdgeBottom)
            .LineStyle = xlDot
            .Color = COL_BORDER
            .Weight = xlThin
        End With
    Next r
    
    SetupPageLayout ws
End Sub

'========================
' SHARED HELPERS
'========================
Private Sub SetupPageLayout(ws As Worksheet)
    With ws.PageSetup
        .PaperSize = xlPaperA5
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.1)
        .LeftMargin = Application.InchesToPoints(0.2)
        .RightMargin = Application.InchesToPoints(0.2)
        .HeaderMargin = 0
        .FooterMargin = 0
        .CenterHorizontally = True
        .CenterVertically = True
        .PrintArea = "$A$1:$E$31"
    End With
End Sub

Private Sub FormatBox(ByVal ws As Worksheet, ByVal boxRng As Range, ByVal numberLines As Boolean)
    Dim headerCell As Range, bodyRng As Range
    Set headerCell = boxRng.Cells(1, 1)
    Set bodyRng = boxRng.Offset(2, 0).Resize(7, 1)

    ' Header Style
    With headerCell
        .Interior.Color = xlNone
        .Font.Bold = True
        .Font.Size = 11
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).Color = COL_BORDER
    End With
    
    ' Body Style
    With bodyRng
        .Interior.Color = xlNone
        .Font.Size = 10
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    ' Line Numbering
    Dim i As Long
    If numberLines Then
        For i = 1 To 7
            With bodyRng.Cells(i, 1)
                .Value = i
                .Font.Name = FONT_NUMS
                .Font.Size = 9
                .Font.Color = COL_BORDER
                .IndentLevel = 0
            End With
        Next i
    End If

    ' Borders (Clean Minimalist)
    boxRng.Borders.LineStyle = xlNone
    With boxRng.Borders(xlInsideHorizontal)
        .LineStyle = xlDot
        .Color = COL_BORDER
        .Weight = xlThin
    End With
    headerCell.Borders(xlEdgeBottom).LineStyle = xlDot
    headerCell.Borders(xlEdgeBottom).Color = COL_BORDER
    bodyRng.Rows(7).Borders(xlEdgeBottom).LineStyle = xlDot
    bodyRng.Rows(7).Borders(xlEdgeBottom).Color = COL_BORDER
End Sub

Private Sub FillWeek(ByVal ws As Worksheet, ByVal weekStart As Date, ByVal events As Object)
    Dim colsArr, hdrRowsArr, firstLineRowsArr, enDayNameArr
    colsArr = Array("A", "C", "E", "A", "C", "E", "A")
    hdrRowsArr = Array(3, 3, 3, 13, 13, 13, 23)
    firstLineRowsArr = Array(5, 5, 5, 15, 15, 15, 25)
    enDayNameArr = Array("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")

    Dim d As Date, i As Long
    Dim dayText As String, dateText As String
    
    For i = 0 To 6
        d = DateAdd("d", i, weekStart)
        dayText = enDayNameArr(i)
        dateText = Day(d) & " " & EN_MonthName(d) & " " & Year(d)
        
        Dim totalLen As Integer: totalLen = Len(dayText) + Len(dateText)
        Dim spaceCount As Integer: spaceCount = 40 - totalLen
        If spaceCount < 5 Then spaceCount = 5
        
        ws.Range(colsArr(i) & hdrRowsArr(i)).Value = dayText & Space(spaceCount) & dateText
        InsertEvents ws, colsArr(i), firstLineRowsArr(i), d, events
    Next i
End Sub

Private Sub InsertEvents(ByVal ws As Worksheet, ByVal colLetter As String, _
                         ByVal firstLineRow As Long, ByVal d As Date, ByVal events As Object)
    Dim k As String: k = CStr(CLng(d))
    If Not events.Exists(k) Then Exit Sub

    Dim arr, j As Long, lineIdx As Long
    arr = Split(CStr(events(k)), "||")

    For j = LBound(arr) To UBound(arr)
        lineIdx = j + 1
        If lineIdx <= 7 Then
            Dim currentVal As String
            currentVal = ws.Range(colLetter & (firstLineRow + lineIdx - 1)).Value
            ws.Range(colLetter & (firstLineRow + lineIdx - 1)).Value = currentVal & "  " & arr(j)
        End If
    Next j
End Sub

'========================
' DATA & UTILS
'========================
Private Function BuildEvents(ByVal startDate As Date, ByVal endDate As Date) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    ' Global Holidays
    AddEventIfInRange dict, startDate, endDate, DateSerial(2026, 1, 1), "New Year's Day"
    AddEventIfInRange dict, startDate, endDate, DateSerial(2026, 2, 14), "Valentine's Day"
    AddEventIfInRange dict, startDate, endDate, DateSerial(2026, 10, 31), "Halloween"
    AddEventIfInRange dict, startDate, endDate, DateSerial(2026, 12, 25), "Christmas"
    Set BuildEvents = dict
End Function

Private Sub AddEventIfInRange(dict, startD, endD, d, txt)
    If d >= startD And d <= endD Then AddEvent dict, d, txt
End Sub

Private Sub AddEvent(dict, d, txt)
    Dim k As String: k = CStr(CLng(d))
    If dict.Exists(k) Then dict(k) = dict(k) & "||" & txt Else dict.Add k, txt
End Sub

Private Function EN_MonthName(d As Date) As String
    EN_MonthName = Array("", "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")(Month(d))
End Function

Private Function GetMonthPink(m As Integer) As Long
    Select Case m
        Case 1:  GetMonthPink = RGB(255, 235, 245)
        Case 2:  GetMonthPink = RGB(255, 228, 225)
        Case 3:  GetMonthPink = RGB(255, 240, 245)
        Case 4:  GetMonthPink = RGB(255, 218, 224)
        Case 5:  GetMonthPink = RGB(250, 218, 221)
        Case 6:  GetMonthPink = RGB(255, 228, 236)
        Case 7:  GetMonthPink = RGB(255, 245, 238)
        Case 8:  GetMonthPink = RGB(255, 222, 233)
        Case 9:  GetMonthPink = RGB(248, 231, 235)
        Case 10: GetMonthPink = RGB(255, 228, 240)
        Case 11: GetMonthPink = RGB(250, 223, 230)
        Case 12: GetMonthPink = RGB(255, 235, 242)
        Case Else: GetMonthPink = RGB(255, 235, 245)
    End Select
End Function

Private Sub SafeDeleteSheet(wb As Workbook, sName As String)
    On Error Resume Next
    wb.Worksheets(sName).Delete
    On Error GoTo 0
End Sub