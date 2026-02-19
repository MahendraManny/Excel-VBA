Attribute VB_Name = "Workbook_Events_First"
'=========================================
' Excel Workbook Events - Real Life Examples
' Module: WorkbookEvents.bas
'=========================================

Option Explicit

'----------------------------------------------------
' 1. Workbook_Open
'   Real-life: Show welcome message / refresh data
'----------------------------------------------------
Private Sub Workbook_Open()
    MsgBox "Welcome! The workbook has been opened."
    Sheets("Dashboard").Range("B1").Value = "Opened on: " & Now
End Sub

'----------------------------------------------------
' 2. Workbook_BeforeClose
'   Real-life: Auto-save or confirm before closing
'----------------------------------------------------
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim response As VbMsgBoxResult
    response = MsgBox("Do you want to save before closing?", vbYesNoCancel)

    If response = vbCancel Then
        Cancel = True
    ElseIf response = vbYes Then
        ThisWorkbook.Save
    End If
End Sub

'----------------------------------------------------
' 3. Workbook_BeforeSave
'   Real-life: Validate forms before saving
'----------------------------------------------------
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    If Sheets("Form").Range("A2").Value = "" Then
        MsgBox "Please fill Employee Name before saving."
        Cancel = True
    End If
End Sub

'----------------------------------------------------
' 4. Workbook_SheetChange
'   Real-life: Record who changed what and when
'----------------------------------------------------
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Sheets("Log").Range("A1000000").End(xlUp).Offset(1, 0).Value = _
        "Sheet: " & Sh.Name & ", Cell: " & Target.Address & ", New Value: " & Target.Value & ", Time: " & Now
End Sub

'----------------------------------------------------
' 5. Workbook_SheetSelectionChange
'   Real-life: Highlight active cell globally
'----------------------------------------------------
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Target.Interior.Color = vbGreen
End Sub

'----------------------------------------------------
' 6. Workbook_NewSheet
'   Real-life: Automatically format newly created sheets
'----------------------------------------------------
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    Sh.Range("A1").Value = "Created on: " & Now
    Sh.Range("A1").Font.Bold = True
End Sub

'----------------------------------------------------
' 7. Workbook_SheetActivate
'   Real-life: Show sheet-specific messages
'----------------------------------------------------
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Debug.Print "Activated: " & Sh.Name
End Sub

'----------------------------------------------------
' 8. Workbook_SheetDeactivate
'   Real-life: Cleanup when leaving a sheet
'----------------------------------------------------
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Debug.Print "Left sheet: " & Sh.Name
End Sub

'----------------------------------------------------
' 9. Workbook_SheetBeforeDoubleClick
'   Real-life: Global double-click action
'----------------------------------------------------
Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Cancel = True
    MsgBox "Double-clicked " & Target.Address & " on sheet " & Sh.Name
End Sub

'----------------------------------------------------
' 10. Workbook_SheetBeforeRightClick
'    Real-life: Global custom right-click handler
'----------------------------------------------------
Private Sub Workbook_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Cancel = True
    MsgBox "Right-click detected on " & Sh.Name & " at " & Target.Address
End Sub

'----------------------------------------------------
' 11. Workbook_BeforePrint
'    Real-life: Add footer or update print date
'----------------------------------------------------
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    Sheets("Dashboard").Range("A1").Value = "Last printed: " & Now
End Sub

'----------------------------------------------------
' 12. Workbook_AfterSave
'    Real-life: Confirm save success
'----------------------------------------------------
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If Success Then
        MsgBox "Save completed successfully!"
    End If
End Sub

'----------------------------------------------------
' 13. Workbook_SheetPivotTableUpdate
'    Real-life: Auto-log pivot refresh
'----------------------------------------------------
Private Sub Workbook_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Sheets("Log").Range("B1000000").End(xlUp).Offset(1, 0).Value = _
        "Pivot updated on sheet " & Sh.Name & " at " & Now
End Sub

'=========================================
' End of WorkbookEvents.bas
'=========================================




