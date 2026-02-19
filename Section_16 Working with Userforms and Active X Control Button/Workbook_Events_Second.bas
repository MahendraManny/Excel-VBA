Attribute VB_Name = "Workbook_Events_Second"
'=============================================
' Explanation of Workbook_SheetChange & Workbook_SheetSelectionChange
' Module: WorkbookSheetEventsExplanation.bas
'=============================================

Option Explicit

'------------------------------------------------------
' 1. Workbook_SheetChange
'------------------------------------------------------
'
' Trigger: Fires whenever a cell value changes in ANY sheet in the workbook.
' Parameters:
'   Sh     -> Sheet object where change occurred
'   Target -> The cell or range that was changed
'
' Real-Life Use Cases:
'   1. Audit log: Track changes across all sheets
'   2. Auto-update dashboard or totals
'
'Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
'    ' Example 1: Audit log
'    Sheets("Log").Range("A1000000").End(xlUp).Offset(1, 0).Value = _
'        "Sheet: " & Sh.Name & ", Cell: " & Target.Address & ", New Value: " & Target.Value & ", Time: " & Now
'
'    ' Example 2: Update dashboard timestamp
'    Sheets("Dashboard").Range("B1").Value = "Last updated at: " & Now
'End Sub

' Notes:
' - Fires for any sheet.
' - Can slow large workbooks if heavy calculations are performed.
' - Use If Sh.Name = "Sheet1" Then ... to limit to a specific sheet.

'------------------------------------------------------
' 2. Workbook_SheetSelectionChange
'------------------------------------------------------
'
' Trigger: Fires whenever the selection changes in ANY sheet in the workbook.
' Parameters:
'   Sh     -> Sheet object where selection changed
'   Target -> The newly selected cell(s)
'
' Real-Life Use Cases:
'   1. Highlight active row globally
'   2. Show contextual instructions or info based on active cell
'
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    ' Example 1: Highlight active row
    Sh.Cells.Interior.ColorIndex = 0  ' Reset all cells
    Target.EntireRow.Interior.Color = vbYellow

    ' Example 2: Show contextual instructions
    If Target.Column = 1 Then
        Sheets("Info").Range("A1").Value = "You selected Column A. Enter employee data."
    End If
End Sub

' Notes:
' - Fires every time the user moves the cursor.
' - Does not fire when cell value changes.
' - Can slow down navigation if heavy formatting is applied.

'------------------------------------------------------
' Analogy:
' SheetChange: "Someone changed a value in the workbook."
' SheetSelectionChange: "Someone moved the cursor to a new cell."
'------------------------------------------------------
' END OF MODULE
'=============================================


Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Cells.Font.Color = VBA.ColorConstants.vbBlack
    Target.Font.Color = VBA.ColorConstants.vbBlue
    
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)

'    If Target.Address = "$F$7" Then
'        Range("F8").Value = "Please select..."
'    End If
    
    
    
    If Not Application.Intersect(Target, Range("F7")) Is Nothing Then
        Range("F8").Value = "Please select..."
    End If
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Columns("A:F")) Is Nothing Then
        Worksheets("PivotReport").PivotTables("PivotComp").PivotCache.Refresh
        MsgBox "refresh"
    End If
    
End Sub

Private Sub Workbook_Activate()
    Application.DisplayFullScreen = True
    Application.ActiveWindow.DisplayHeadings = False
    Application.ActiveWindow.DisplayWorkbookTabs = False
    
End Sub

Private Sub Workbook_Deactivate()
    Application.DisplayFullScreen = False
    Application.ActiveWindow.DisplayHeadings = True
    Application.ActiveWindow.DisplayWorkbookTabs = True
End Sub


Private Sub Workbook_BeforeClose(Cancel As Boolean)
    MsgBox "Don't forget to Practice"
    
End Sub

Sub Toggle_View()
    Application.DisplayFullScreen = Not Application.DisplayFullScreen
    With Application.ActiveWindow
        .DisplayHeadings = Not .DisplayHeadings
        .DisplayWorkbookTabs = Not .DisplayWorkbookTabs
    End With
End Sub

Sub Understand_Intersect()
    Dim myIntersect As Range
    Set myIntersect = Excel.Intersect(Selection, Range("J1:K5"))
    If myIntersect Is Nothing Then
        Exit Sub
    Else
        Debug.Print myIntersect.Address
    End If
End Sub

Private Sub Workbook_Open()
    Sheets(1).Select
    MsgBox "Welcome to this lesson on Events"
    Sheets(1).ScrollArea = "A1:K15"
    
End Sub


Private Sub Workbook_BeforePrint(Cancel As Boolean)
    'This is for the activity of this section
    Dim Sh As Worksheet
    For Each Sh In Me.Worksheets
        Sh.PageSetup.LeftHeader = Sh.Range("A2").Value & vbTab & Date
        
    Next Sh
End Sub

