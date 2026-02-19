Attribute VB_Name = "Worksheets_Events_First"
'==============================
' Excel Worksheet Events - Real Life Examples
' Module: WorksheetEvents.bas
'==============================

Option Explicit

'----------------------------------------------------
' 1. Worksheet_Activate
'----------------------------------------------------
Private Sub Worksheet_Activate()
    Range("B1").Value = "Last opened: " & Now
End Sub

'----------------------------------------------------
' 2. Worksheet_Deactivate
'----------------------------------------------------
Private Sub Worksheet_Deactivate()
    MsgBox "Data saved automatically!"
End Sub

'----------------------------------------------------
' 3. Worksheet_Change
'   Real-life: Auto classify Adult/Minor based on Age
'----------------------------------------------------
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$2" Then
        If IsNumeric(Target.Value) Then
            If Target.Value >= 18 Then
                Range("B2").Value = "Adult"
            Else
                Range("B2").Value = "Minor"
            End If
        Else
            Range("B2").Value = ""
        End If
    End If
End Sub

'----------------------------------------------------
' 4. Worksheet_SelectionChange
'   Real-life: Highlight active row
'----------------------------------------------------
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Cells.Interior.ColorIndex = 0
    Target.EntireRow.Interior.Color = vbYellow
End Sub

'----------------------------------------------------
' 5. Worksheet_BeforeDoubleClick
'   Real-life: Open customer record
'----------------------------------------------------
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True
    MsgBox "Opening record for: " & Target.Value
End Sub

'----------------------------------------------------
' 6. Worksheet_BeforeRightClick
'   Real-life: Custom right-click menu
'----------------------------------------------------
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True
    MsgBox "Custom menu triggered for cell: " & Target.Address
End Sub

'----------------------------------------------------
' 7. Worksheet_Calculate
'   Real-life: Track formula-based stock price updates
'----------------------------------------------------
Private Sub Worksheet_Calculate()
    If Range("B2").Value > 100 Then
        MsgBox "Stock crossed $100!"
    End If
End Sub

'----------------------------------------------------
' 8. Worksheet_FollowHyperlink
'   Real-life: Log hyperlink clicks
'----------------------------------------------------
Private Sub Worksheet_FollowHyperlink(ByVal Target As Hyperlink)
    Range("D1").Value = "Last hyperlink opened: " & Target.Address
End Sub

'----------------------------------------------------
' 9. Worksheet_PivotTableUpdate
'   Real-life: Log pivot refresh time
'----------------------------------------------------
Private Sub Worksheet_PivotTableUpdate(ByVal Target As PivotTable)
    Range("A1").Value = "Pivot updated at: " & Now
End Sub

'==============================
' End of WorksheetEvents.bas
'==============================


'=============================================
' Explanation of BeforeDoubleClick & BeforeRightClick
' Module: BeforeEventsExplanation.bas
'=============================================




