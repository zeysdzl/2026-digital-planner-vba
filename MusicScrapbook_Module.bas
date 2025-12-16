Option Explicit

'======================================================
' PROJECT: 2026 DIGITAL PLANNER (ETSY GLOBAL EDITION)
' MODULE:  Music Scrapbook
' DESCRIPTION: Generates minimalist, clean frames for 
'              music receipts/photos. 
' AESTHETIC: Exact Replica of "Coquette" style (No inner grid)
'======================================================

Private Const FONT_SCRIPT As String = "Segoe Script"
Private Const COL_PINK_DARK As Long = 9662683       ' Frame Color (RGB 219, 112, 147)
Private Const COL_BG_SOFT_GREY As Long = 15921906   ' Background (RGB 159, 219, 242)
Private Const COL_PAPER_WHITE As Long = 16777215    ' Inside Box (White)

Public Sub CreateMusicPerfectReplica()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim i As Integer
    Dim startMonth As Integer
    
    Set wb = ThisWorkbook
    
    ' Performance Settings
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' 1. CLEANUP OLD SHEETS
    For Each ws In wb.Worksheets
        If ws.Name Like "*Music*" Then ws.Delete
    Next ws
    
    ' 2. CREATE NEW SHEETS (6 Pages for 12 Months)
    For i = 1 To 6
        startMonth = (i - 1) * 2 + 1
        CreateExactPage wb, i, startMonth
    Next i
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "Music Scrapbook Pages Created! (Clean & Minimalist) 🎀", vbInformation
End Sub

Private Sub CreateExactPage(wb As Workbook, pageNum As Integer, m1 As Integer)
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = "Music_" & pageNum
    
    ActiveWindow.DisplayGridlines = False
    ws.Cells.Interior.Color = COL_BG_SOFT_GREY
    
    ' --- COLUMN RATIOS (TALL & SLIM LOOK) ---
    ws.Columns("A").ColumnWidth = 5    ' Left Margin
    ws.Columns("B").ColumnWidth = 32   ' Box 1 Width
    ws.Columns("C").ColumnWidth = 6    ' Center Gap
    ws.Columns("D").ColumnWidth = 32   ' Box 2 Width
    ws.Columns("E").ColumnWidth = 5    ' Right Margin
    
    ' --- ROW HEIGHTS ---
    ws.Rows("2").RowHeight = 45        ' Title Area
    ws.Rows("3").RowHeight = 5         ' Gap
    
    ' --- DRAW FRAMES ---
    DrawCleanFrame ws, 2, m1
    DrawCleanFrame ws, 4, m1 + 1
    
    ' --- PAGE SETUP (CENTERED A5) ---
    With ws.PageSetup
        .PaperSize = xlPaperA5
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.3)
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .CenterHorizontally = True
        .CenterVertically = True
    End With
    
    ws.Activate
    ActiveWindow.View = xlNormalView
    ActiveWindow.Zoom = 85
End Sub

Private Sub DrawCleanFrame(ws As Worksheet, colNum As Integer, monthIdx As Integer)
    Dim startRow As Long: startRow = 4
    Dim endRow As Long: endRow = 38 ' Extended length for aesthetics
    
    ' 1. MONTH TITLE
    With ws.Cells(2, colNum)
        .Value = GetEngMonth(monthIdx)
        .Font.Name = FONT_SCRIPT
        .Font.Size = 24
        .Font.Bold = True
        .Font.Color = COL_PINK_DARK
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
    End With
    
    ' 2. THE FRAME (NO INNER GRID)
    Dim frameRange As Range
    Set frameRange = ws.Range(ws.Cells(startRow, colNum), ws.Cells(endRow, colNum))
    
    With frameRange
        .Interior.Color = COL_PAPER_WHITE
        .Value = ""
        
        ' CLEAR existing borders first
        .Borders.LineStyle = xlNone
        
        ' DRAW ONLY OUTER BORDERS
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        
        ' Color & Weight
        .Borders.Color = COL_PINK_DARK
        .Borders.Weight = xlThin
        
        ' ENSURE NO INNER LINES
        .Borders(xlInsideHorizontal).LineStyle = xlNone
        .Borders(xlInsideVertical).LineStyle = xlNone
    End With
    
    ' BOTTOM SHADOW EFFECT (Thicker line)
    With ws.Cells(endRow, colNum).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = COL_PINK_DARK
    End With
End Sub

Private Function GetEngMonth(m As Integer) As String
    GetEngMonth = Array("", "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")(m)
End Function