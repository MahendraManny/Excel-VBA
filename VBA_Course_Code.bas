Attribute VB_Name = "VBA_Course_Code"


Option Explicit

Sub ReferToCells()
    '_______________________________________________
    '
    'Write to one or more cells. Make sure you run this in the correct sheet
    '_______________________________________________
    
    Cells.Clear
    Range("A1").Value = "1st"  'Cells(1, 1).Value = "1st"
    
    Range("A2:C2").Value = "2nd"
    
    Range("A3:C3,E3:F3").Value = "3rd"
    
    'pastes only in A4 and C4 but not in B4
    Range("A4,C4") = "4th"
    
    'pastes from A5 to C5 including B5
    Range("A5", "C5") = "5th"
    
    Range("A" & 6, "C" & 6) = "6th"   'Range(Cells(6, 1), Cells(6, 3)).Value = "6th"
    
    'uses the cells property of the range object
    Range("A4:C7").Cells(4, 2).Value = "7th"
    
    'uses the offset property
    Range("A1").Offset(7, 2).Value = "8th"
    
    'offset can be used on more than one cell
    Range("A1:B1").Offset(8, 1).Value = "9th"
    
    'names in name manager can be used
    'Lastone is a name in name manager
    
    Range("LastOne").Value = "10th"
    
    '_______________________________________________
    '
    'Refer to entire rows or columns
    '_______________________________________________
    
    Rows("12:14").RowHeight = 30
    
    'rows 17 & 19 are not impacted
    Range("16:16,18:18,20:20").RowHeight = 30
    
    Columns("E:F").ColumnWidth = 10
    Range("H:H,J:J").ColumnWidth = 10
    Range(Columns(1), Columns(3)).ColumnWidth = 5
    
    'to autofit all columns
    'Cells.Columns.AutoFit
   
End Sub

Sub Range_Property_Method_Examples()

    'Example of Property --> Text Property
    '--------------------------------------
    
    Range("B6").Value = Range("B5").Value
    'VBA sees this as text
    Range("B7").Value = Range("B5").Text
    'Debug.Print TypeName(Range("B5").Text)
    'Debug.Print TypeName(Range("B5").value)
    
    '--------------------------------------
    'Example of Method --> Delete
    '--------------------------------------
    Range("B6").Delete xlToLeft
    Range("B9").EntireRow.Delete
    
    '--------------------------------------
    'Select cell A1 on Tab "Purpose"
    '--------------------------------------
    Worksheets("purpose").Activate
    Range("A1").Select
    
End Sub


Sub Range_LastRow()

    'Color last row
    'clear the answer area first and reset color of range area
    Range("K6:K12").ClearContents
    Range("A5", "A" & Cells(Rows.Count, 1).End(xlUp).Row).EntireRow.Interior.Color = Excel.Constants.xlNone

    'find answers
    ' ****** Last row  *******
     'Range("K6").Value = Range("A4").End(xlDown).Row
     Range("K6").Value = Range("A" & Rows.Count).End(xlUp).Row 'Range("K6").Value = Cells(Rows.Count, 1).End(xlUp).Row
    Range("K7").Value = Range("A" & Rows.Count).End(xlUp).Row + 1 'Cells(Rows.Count, 1).End(xlUp).Row + 1
    
     ' ****** Last column  *******
     Range("K8").Value = Cells(4, Columns.Count).End(xlToLeft).Column  'Range("A4").End(xlToRight).Column
     
      ' ****** Current region  *******
     'Debug.Print Range("B10").CurrentRegion.Address
    Range("K9").Value = Range("B10").CurrentRegion.Address
    Range("K10").Value = Range("B10").CurrentRegion.Rows.Count
    
     ' ****** Last used row on sheet *******
    'to find last used cell use specialcells property
    Range("K11").Value = Cells.Specialcells(xlCellTypeLastCell).Row
    
    'usedrange is a property of the worksheet
    Range("K12").Value = Application.ActiveSheet.UsedRange.Rows.Count
    'to get intellisense, use the sheet code name - we learn this in the referencing worksheets lecture
    Range("K12").Value = Sheet4.UsedRange.Rows.Count
    
    'set the color of the last row to red
    Range("A" & Rows.Count).End(xlUp).EntireRow.Interior.Color = VBA.ColorConstants.vbRed


End Sub

Sub Copy_Resize_Ranges()

    'this macro shows you how to copy ranges and resize them if needed
    'clear before copy
    Range("J4:O16,J20:O32,A20:O32").Clear

     '-------------------------
    'Copy Method
    '-------------------------
    Range("A4:E10").Copy Range("J4")
    Range("A4").CurrentRegion.Copy Range("J4")

    '-------------------------
    'PasteSpecial Method
    '-------------------------
    Range("A4").CurrentRegion.Copy
    Range("J20").PasteSpecial xlPasteValuesAndNumberFormats
    Range("J20").PasteSpecial xlPasteComments

    '-------------------------
    'Resize Property with Copy Method
    '-------------------------
    Range("A4").CurrentRegion.Offset(1, 0).Resize(Range("A4"). _
    CurrentRegion.Rows.Count - 1).Copy
    Range("A20").PasteSpecial xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False
    Range("A1").Select
    

    
End Sub

Sub Reference_Worksheet()

    'this macro shows you how to best reference worksheets
    
    Worksheets("Worksheet").Range("A3").Value = "I will copy data here"
    
    ShDest.Range("A3").Value = "I will copy data here"
    
    shSource.Range("A4").CurrentRegion.Copy ShDest.Range("A4")
    
    'Debug.Print ActiveSheet.Name

End Sub

Sub Reference_Workbook()

    'this macro shows you how to best reference workbooks

    'open workbook first if not open --> make sure you put the correct path
    'later I will show you how can pause the macro and allow the user to open the workbook

    'Application.Workbooks.Open "C:\Desktop\DestBook.xlsx"

    Workbooks("Destbook.xlsx").Worksheets(1).Range("A3").Value = "I will copy data here too"
    Debug.Print Workbooks("DestBook").FullName
    Debug.Print Workbooks(2).FullName
    Debug.Print ThisWorkbook.Path

    ThisWorkbook.Worksheets("Copy_ReSize").Range("A4").CurrentRegion.Copy _
    Workbooks("DestBook.xlsx").Worksheets(1).Range("A4")
    'the below does the same as above, except it uses the codename

    shSource.Range("A4").CurrentRegion.Copy _
    Workbooks("DestBook.xlsx").Worksheets(1).Range("A4")
    

    'to save a copy of this workbook
    'ThisWorkbook.SaveCopyAs ThisWorkbook.Path & "\S4_Backup.xlsm"
    
    
End Sub

Sub HardCopyDuplicateWithDate()
    Dim wbSource As Workbook
    Dim shSource As Worksheet
    Dim wbNew As Workbook
    Dim ShNew As Worksheet
    Dim currentDate As String
    Dim FilePath As String

    '----- Open source workbook -----
    Set wbSource = Workbooks.Open( _
        "C:\Users\mchauh2\OneDrive - MORNINGSTAR INC\backup-laptop-change\" & _
        "PycharmProjects\Python Notes\VBA_Course\Section_3 Referencing Ranges,Worksheets & Workbooks with VBA\S4_ReferencingRanges.xlsm")
    Set shSource = wbSource.Sheets("Copy_Resize")

    '----- Create a new workbook -----
    Set wbNew = Workbooks.Add
    Set ShNew = wbNew.Sheets(1)

    '----- Copy used range from source and paste into new workbook -----
    shSource.UsedRange.Copy
    ShNew.Range("A1").PasteSpecial xlPasteValues
    ShNew.Columns.AutoFit
    Application.CutCopyMode = False

    '----- Get current date in YYYY-MM-DD format -----
    currentDate = Format(Date, "yyyy-mm-dd")

    '----- Construct file path for new workbook (non-macro-enabled) -----
    wbNew.SaveAs "C:\Users\mchauh2\OneDrive - MORNINGSTAR INC\backup-laptop-change\" & _
               "PycharmProjects\Python Notes\VBA_Course\Section_3 Referencing Ranges,Worksheets & Workbooks with VBA\" & _
               "HC_" & currentDate & "_" & VBA.Replace(wbSource.Name, ".xlsm", "") & ".xlsx"


    '----- Close both workbooks -----
    wbSource.Close False   ' Close source without saving
    wbNew.Close True       ' Close new workbook after saving

    MsgBox "Data copied to new workbook successfully!"
End Sub



Sub Var_Example()

    'Define this once and re-use as often as required
    myTitle = ShReporting.Range("A1").Value
    'imagine you have a bunch of code here and you reuse this name
    ShReporting.Range("B10").Value = myTitle
    ShReporting.Range("C15").Value = myTitle
    'ThisWorkbook.SaveAs ThisWorkbook.Path & "\" & myTitle & ".xlsm"

End Sub

Sub Simple_Assignment()

   ShReporting.Range("A2").Value = ShReporting.Range("A2").Value + 1

End Sub

Option Explicit

Public Sub DefiningVariables()
    Dim LastRow As Long, FirstRow As Long
    
    LastRow = Rows.Count
    Debug.Print LastRow
    
    Dim MyMonth(1 To 12) As String
    MyMonth(1) = "Jan"
    MyMonth(2) = "Feb"
    MyMonth(12) = "Dec"
    
    Dim myMonths() As String
    Dim MonthSales(1 To 12, 1 To 3) As Variant
    
    Const myScenario As String = "Actual"
    Const ProfitCen As Long = 9999

End Sub
Sub Create_NewBook()

    Dim NewBook As Workbook
    Dim NewSheet As Worksheet
    Set NewBook = Workbooks.Add
    Set NewSheet = NewBook.Sheets(1)
    NewSheet.Range("A1").Value = "New one"
    
    Dim NewRange As Range
    Set NewRange = ThisWorkbook.Worksheets("Dim").Range("B5:D5")
    NewRange.Font.Bold = True
    NewRange.Interior.Color = VBA.RGB(255, 255, 204)
    
    
End Sub


Sub Hardcoded_Workbook_copy()

    'Use appropriate variables in this example
    
    'this macro should first_
    '1: Save the current workbook
    '2: Select all sheets, copy and paste special all cells in the sheets
    '3: Save the workbook with SaveAs (be careful you don't just SAVE, but SAVEAS)
    '4: Save it in the same directory as this workbook but before the name put "HC_"
    'Bonus: Add today's date in the form of "yymmdd" after "HC_" so HC_yymmdd_S4_ReferencingRanges"

    Dim FilePath As String
    Dim HCName As String
    
    FilePath = ThisWorkbook.Path & "\"
    HCName = "HC_" & VBA.Format(Date, "yymmdd") & "_" & ThisWorkbook.Name
    ThisWorkbook.Save
    Sheets.Select
    Cells.Copy
    Cells.PasteSpecial xlPasteValues
    
    Range("A1").Select
    Sheets(1).Select
    ThisWorkbook.SaveAs FileName:=FilePath & HCName
    
    
End Sub


Option Explicit

Sub With_Change_Font()
' for tab With
    Dim myRange As Range
    'start is fixed but last cell is variable
      Set myRange = Range("A10", "A" & Cells(Rows.Count, 1).End(xlUp).Row)
      With myRange.Font
        .Name = "Arial"
        .Size = 12
        .Bold = True
        ' myRange.WrapText = True
      End With
  
End Sub

Sub With_Reset_Font()
' for tab With

    Dim myRange As Range

  'start is fixed but last cell is variable
  Set myRange = Range("A10", "A" & Cells(Rows.Count, 1).End(xlUp).Row)
  
  With myRange.Font
    .Name = "Calibri"
    .Size = 11
    .Bold = False
   ' myRange.WrapText = False
  End With
  
End Sub


Sub protect_all_sheets()
' for tab collections
    Dim Sh As Worksheet
    For Each Sh In ThisWorkbook.Worksheets
        Sh.Protect "test", , , , , True, True, True
    Next Sh
    'Note: if you use protection, you might want to lock your VBA code so others can't see the password
    ' You can do this by going to Tools -> VBAProject Properties -> Protection -> Provide a password
End Sub

Sub unprotect_all_sheets()
' for tab collections & IF
    Dim Sh As Worksheet
   ' Dim ShActive As Worksheet
    Application.ScreenUpdating = False
   'Set ShActive = ActiveSheet
    For Each Sh In ThisWorkbook.Worksheets
        Sh.Unprotect password:="test"
    Next Sh
   ' ShActive.Select
    Application.ScreenUpdating = True
End Sub


Sub Simple_IF()
'for tab IF
    
    If Range("B3").Value <> "" Then Range("C3").Value = Range("B3").Value
    If Range("B4").Value > 0 And Range("B4").Value <= 400 Then
    Range("C4").Value = Range("B4").Value
    End If
    
End Sub
Sub Protect_Special_sheets()
' for tab IF

    Dim Sh As Worksheet
    For Each Sh In ThisWorkbook.Worksheets
    
        If Sh.Name = "Purpose" Then
            'don't allow formatting etc...
            Sh.Protect "test"
        ElseIf Sh.CodeName = "shWith" Then
            'do nothing
        Else
            'allow formatting for all other sheets
            Sh.Protect "test", , , , , True, True, True
        End If
    Next Sh
    
    'Note: if you use protection, you might want to lock your VBA code so others can't see the password
    ' You can do this by going to Tools -> VBAProject Properties -> Protection -> Provide a password
End Sub


Sub Simple_Case()
    'for tab Case
    Select Case Range("B3").Value
        Case 1 To 200
           Range("C3").Value = "Good"
        Case 0
            Range("C3").Value = ""
        Case Is > 200
             Range("C3").Value = "Excellent"
        Case Else
            Range("C3").Value = "Bad"
    End Select
End Sub

Sub Simple_GoTo()
    'for tab GoTo
    Range("D3").Value = ""
    If IsError(Range("B3")) Then GoTo GetOut
    Range("C3").Value = Range("B3").Value
    Exit Sub
GetOut:
    Range("D3").Value = "You have an error in the cell"
    Range("C3").Value = ""
End Sub

Sub Unhide_All()
    Dim Sh As Worksheet
    For Each Sh In ThisWorkbook.Worksheets
    Sh.Visible = True
    
    Next Sh
End Sub


Sub Count_IF_Formula()
'for tab Activity
    Dim cell As Range
    Dim CountFormula As Long
    
        For Each cell In ActiveSheet.UsedRange
            If cell.HasFormula Then
                CountFormula = CountFormula + 1
            End If
        Next cell
        Range("B6").Value = CountFormula
      '  MsgBox "There are " & CountFormula & " formulas on this worksheet"
        
End Sub

Sub VBA_Excel_Functions()
    With shVEF
         'get data in B3
        .Range("B3").Value = VBA.DateTime.Date
        'change to case specified in A6 to A9
        .Range("B6").Value = VBA.UCase(.Range("A6").Value)
        .Range("B7").Value = VBA.LCase(.Range("A7").Value)
        .Range("B8").Value = VBA.StrConv(.Range("A8").Value, vbProperCase)
        .Range("B9").Value = Excel.Application.WorksheetFunction.Proper(.Range("A9").Value)
         'get max of data set in cell B11
        Dim myRange As Range
        Set myRange = .Range("A15").CurrentRegion
        .Range("B11").Value = Excel.WorksheetFunction.Max(myRange)

    End With
End Sub


Sub VBA_Functions()
     'Working with Dates & months
    Range("B3").Value = VBA.Month(VBA.Date)
    Range("B4").Value = VBA.MonthName(VBA.Month(VBA.Date))
    Range("C5").Value = VBA.MonthName(Month(Date), True)
    'Check if cells are empty
    'formula cells are not empty even if they return ""
    Range("B9").Value = VBA.IsEmpty(Range("A9"))
    Range("B10").Value = VBA.IsEmpty(Range("A10"))
    Range("B11").Value = VBA.IsEmpty(Range("A11"))
    Debug.Print TypeName(Range("B9").Value)
    Debug.Print TypeName(Range("B4").Value)
End Sub

Sub Simple_MsgBox()
        
        'for tab msgbox
        
    'VBA.Interaction.MsgBox "Hello " & Excel.Application.UserName, , "Welcome!"
    MsgBox Prompt:="Hello " & Excel.Application.username & "." & VBA.Constants.vbNewLine & "Thanks for stopping by.", _
    Title:="Welcome!"
End Sub

Sub Yes_No_MsgBox()
    'for tab Msgbox
    Dim Answer As VbMsgBoxResult 'vbmsgbox result is actually an integer number that was given this constant name
    Answer = MsgBox("Are you sure about this?", vbYesNo + vbQuestion + vbDefaultButton2, "Clear cells")
        If Answer = vbYes Then
            Range("A7:B9").Clear
        Else
            Exit Sub
        End If

    'Debug.Print Answer
End Sub



Sub VBA_Simple_InputBox()
    'simple input box puts a subheader for tab inputbox_vba
    
    Dim myInp As String
    myInp = VBA.InputBox("Please input subtitle", "Subtitle please...")
    If myInp = "" Then Exit Sub
    Range("A2").Value = Excel.WorksheetFunction.Proper(myInp)
    
End Sub



Sub VBA_InputBox()

    'for tab Inputbox_VBA - inputs name in the last empty cell
    Dim CName As String
    Dim NextRow As Long
    CName = VBA.InputBox("Please input new Customer Name", "Customer Master")
    NextRow = Cells(Rows.Count, 1).End(xlUp).Row + 1
    'write back to sheet in proper format
    Range("A" & NextRow).Value = Excel.WorksheetFunction.Proper(CName)

End Sub

Sub Excel_InputBox()
 'for tab InputBox_Excel
    Dim CName As String
    Dim NextRow As Long
    Dim CAmount As Long
    
    CName = VBA.InputBox("Please input new Customer Name", "Customer Master")
    NextRow = Cells(Rows.Count, 1).End(xlUp).Row + 1
    'write back to sheet in proper format
    Range("A" & NextRow).Value = Excel.WorksheetFunction.Proper(CName)
    CAmount = Excel.Application.InputBox(Prompt:="Please Input Amount", Title:="Amount", Type:=1)
    Cells(NextRow, 2).Value = CAmount
    
End Sub


Sub Excel_InputBox_Range()
'for tab InputBox_Excel
    Dim myRange As Range
    Dim cellBlank As Long, cellNum As Long, cellOther As Long
    
    On Error GoTo Leave 'in case the user clicks on cancel
    Set myRange = Application.InputBox("Count the number of cells", "Checking Cells...", , , , , , 8)
    cellBlank = Excel.WorksheetFunction.CountBlank(myRange)
    cellNum = Excel.WorksheetFunction.Count(myRange)
    cellOther = Excel.WorksheetFunction.CountA(myRange) - cellNum
    'message box to inform
    MsgBox cellBlank & " cells are blank." & vbNewLine _
    & cellNum & " cells have numbers." & vbNewLine _
    & cellOther & " cells are non-numeric."
Leave:
End Sub


Sub Top_3_Bids()

    Dim myRange As Range
    Dim Top1 As Double, Top2 As Double, Top3 As Double
    
    On Error GoTo Leave
    Set myRange = Application.InputBox(Prompt:="Select a range of numbers to get the top 3 Values", _
    Title:="Top 3", Type:=8)
    If Application.WorksheetFunction.Count(myRange) > 2 Then
        Top1 = Excel.WorksheetFunction.Large(myRange, 1)
        Top2 = Excel.WorksheetFunction.Large(myRange, 2)
        Top3 = Excel.WorksheetFunction.Large(myRange, 3)
        MsgBox "Top1: " & Top1 & vbNewLine & "Top2: " & Top2 & vbNewLine & "Top3: " & Top3 & vbNewLine, , "Top 3"
    Else
        MsgBox "Please select at least 3 cells with numbers", vbInformation
        
    End If
Leave:
End Sub

Sub Top_3_Bid_Debug()
'for tab Debug
    Dim myRange As Range
    Dim Top1 As Double
    Dim Top2 As Double
    Dim Top3 As Double

    On Error GoTo Leave
    
    Set myRange = Application.InputBox("Select a range of numbers to get the Top 3 Values", "Top 3", , , , , , 8)
    If Application.WorksheetFunction.Count(myRange) > 2 Then
        Top1 = Application.WorksheetFunction.Large(myRange, 1)
        Top2 = Application.WorksheetFunction.Large(myRange, 2)
        Top3 = Application.WorksheetFunction.Large(myRange, 3)
        
        MsgBox "Top 1 = " & Top1 & vbNewLine & "Top 2 = " & Top2 & vbNewLine & "Top 3 = " & Top3
    
    Else
        MsgBox "Please select at least 3 cells with numbers!", vbInformation
    End If
    
Leave:

End Sub

Sub Count_IF_formulas_Debug()
'for tab Debug
    Dim cell As Range
    Dim CountFormula As Long
    
        For Each cell In ActiveSheet.UsedRange
            If cell.HasFormula Then
                CountFormula = CountFormula + 1
            End If
        Next cell
        MsgBox "There are " & CountFormula & " formulas on this worksheet"
        
End Sub


Sub Top_3_Bid_ErrorHandle()
' for tab Errorhandle
    Dim myRange As Range
    Dim Top1 As Double
    Dim Top2 As Double
    Dim Top3 As Double, Top4 As Double
    
    On Error GoTo ErrorHandle
    Set myRange = Application.InputBox("Select a range of numbers to get the Top 4 Values", "Top 4", , , , , , 8)
    
    If Application.WorksheetFunction.Count(myRange) > 3 Then
        Top1 = Application.WorksheetFunction.Large(myRange, 1)
        Top2 = Application.WorksheetFunction.Large(myRange, 2)
        Top3 = Application.WorksheetFunction.Large(myRange, 3)
        Top4 = Application.WorksheetFunction.Large(myRange, 4)
        MsgBox "Top 1 = " & Top1 & vbNewLine & "Top 2 = " & Top2 & vbNewLine & "Top 3 = " & Top3 & vbNewLine & "Top 4 = " & Top4
    
    Else
        MsgBox "Please select at least 4 cells with numbers!", vbInformation
    End If

Exit Sub

ErrorHandle:
    Select Case Err.Number
        Case 424
            Exit Sub
        Case Else
            MsgBox "An error has occurred. Please double-check your selection"
    End Select
    
End Sub

Sub Slower_code()
'for tab Faster
    Dim ShNew As Worksheet
    Dim cell As Range
    Application.StatusBar = "Wait"
    Set ShNew = Worksheets.Add
    For Each cell In ShNew.Range("A1:A100000")
        cell.Value = 10
    Next cell

    ShNew.Delete
    Sheet8.Select
    Application.StatusBar = ""

End Sub
Sub Faster_Code()
'for tab Faster
    Dim ShNew As Worksheet
    Dim cell As Range
    
    'turn off some features
    With Application
        .StatusBar = "Short wait"
        .ScreenUpdating = False
        .DisplayAlerts = False
        .Calculation = xlCalculationManual
    End With

    Set ShNew = Worksheets.Add
    
    For Each cell In ShNew.Range("A1:A100000")
        cell.Value = 10
    Next cell
    
    ShNew.Delete
    Sheet8.Select
    
    'turn features on again
    With Application
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
        .DisplayAlerts = True
        .StatusBar = ""
        'in case you have used the copy and pastespecial methods, you could have a lot of data on the clipboard.
        .Application.CutCopyMode = False
    End With

End Sub


Private Sub Entry_Point()

    With Application
        .StatusBar = "Short wait"
        .ScreenUpdating = False
        .Calculation = xlCalculationManual
        .DisplayAlerts = False
    
    End With
    
End Sub


Private Sub Exit_Point()

    With Application
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
        .DisplayAlerts = True
        .StatusBar = ""
        'in case you have used the copy and pastespecial methods, you could have a lot of data on the clipboard.
        .Application.CutCopyMode = False
    End With
End Sub

Sub Do_Stuff()

    Dim ShNew As Worksheet
    Dim cell As Range
    
    Call Entry_Point

    Set ShNew = Worksheets.Add
    For Each cell In ShNew.Range("A1:A100000")
        cell.Value = 10
    Next cell
    
    ShNew.Delete
    Sheet8.Select
    
    Exit_Point

End Sub

Sub GetMyValue()
    
   Dim myValue As Double
   Dim p As Variant

    'assign value and percentage from cells
    myValue = Range("A8").Value
    p = Range("B8").Value
   
    If Application.WorksheetFunction.IsNumber(p) = True Then
        'if there is a percentage value
        Call myCalc(myValue, p)
    Else
        myCalc myValue, 1
    End If
   
    MsgBox myValue & " :End Result"
     
 
End Sub

'to try the difference between byRef (default) and byVal, change GetValue inside myCalc to ByVal Getvalue as you see in the commented code block below

Private Sub myCalc(GetValue As Double, myPercent)

    GetValue = GetValue * myPercent
    MsgBox GetValue & " :Inside Private"
    
'Private Sub myCalc(ByVal GetValue, myPercent)
'
'    GetValue = GetValue * myPercent
'    MsgBox GetValue & " :Inside Private"
'
'End Sub
    
    
End Sub


Sub Count_WB_Formulas_error_handling()
'for tab activity
    Dim Sh As Worksheet
    Dim CounterWS As Double
    Dim CounterGlobal As Double
    
    For Each Sh In ThisWorkbook.Worksheets
        On Error GoTo ErrorHandle
        CounterWS = Sh.Cells.Specialcells(xlCellTypeFormulas).Count
Label1:        CounterGlobal = CounterGlobal + CounterWS
ErrorHandle:
    If Err.Number = 1004 Then
        CounterWS = 0
        Resume Label1
    End If
    Next Sh
    MsgBox "There are " & CounterGlobal & " formulas in this workbook!"
    
End Sub


Sub Count_WB_Comments_error_handling()
'for tab activity
    Dim Sh As Worksheet
    Dim CounterWS As Double
    Dim CounterGlobal As Double
    
    For Each Sh In ThisWorkbook.Worksheets
        On Error GoTo ErrorHandle
        CounterWS = Sh.Cells.Specialcells(xlCellTypeComments).Count
Label1:        CounterGlobal = CounterGlobal + CounterWS
ErrorHandle:
    If Err.Number = 1004 Then
        CounterWS = 0
        Resume Label1
    End If
    Next Sh
    MsgBox "There are " & CounterGlobal & " comments in this workbook!"
End Sub


Sub Auto_Table_Contents()
'this procedure adds a table of contents to your active sheet. It creates a hyperlink to each sheet and takes the header from cell A1 of every sheet

    Dim Sh As Worksheet
    Dim StartCell As Range 'for inputbox
    Dim ShName As String
    Dim MsgConfirm As VBA.VbMsgBoxResult
    Dim EndCell As Range ' for msgbox information
    
    'prompt the user to select a cell
    On Error Resume Next
    Set StartCell = Excel.Application.InputBox("Where do you want to insert the Table of Contents?" & vbNewLine & "Please select the cell:" _
                                , "Insert Table of Contents", , , , , , 8)
    If Err.Number = 424 Then Exit Sub
    On Error GoTo Handle:
                         
    Set StartCell = StartCell.Cells(1, 1)
    Set EndCell = StartCell.Offset(Worksheets.Count - 2, 1)
    
    'allow the user to cancel otherwise their cells might be overwritten
    MsgConfirm = MsgBox("The values in cells: " & vbNewLine & _
    StartCell.Address & " to " & EndCell.Address & " could be overwritten." _
    & vbNewLine & "Would you like to continue?", vbOKCancel + vbDefaultButton2, "Confirmation Required")
    If MsgConfirm = vbCancel Then Exit Sub
    
    For Each Sh In Worksheets
        ShName = Sh.Name
         StartCell = ShName
        'include only if sheet is not activesheet and sheet is visible
        If ActiveSheet.Name <> ShName Then
            If Sh.Visible = xlSheetVisible Then
                ActiveSheet.Hyperlinks.Add Anchor:=StartCell, Address:="", SubAddress:= _
                 "'" & ShName & "'!A1", TextToDisplay:=ShName
                StartCell.Offset(0, 1).Value = Sh.Range("A1").Value
                Set StartCell = StartCell.Offset(1, 0)
            End If 'if sheet is visible
        End If ' if sheet <> activesheet
    Next Sh

    Exit Sub
Handle:
MsgBox "Unfortunately, an error has occured!"

End Sub


Sub Simple_For()
    Dim i As Long

    Dim myValue As Double
    
    LastRow = Range("A" & StartRow).End(xlDown).Row
    For i = StartRow To LastRow
        myValue = Range("F" & i).Value
        If myValue > 400 Then Range("F" & i).Value = myValue + 10
        If myValue < 0 Then Exit For
        
    Next i
    
End Sub

Sub For_Next_Loop_in_Text()
    Dim i As Long 'for looping inside each cell
    Dim myValue As String
    Dim NumFound As Long
    Dim TxtFound As String
    Dim r As Long 'for looping through rows
    LastRow = Range("A" & Rows.Count).End(xlUp).Row
    
    For r = StartRow To LastRow
        myValue = Range("A" & r).Value
        For i = 1 To VBA.Len(myValue)
            If IsNumeric(VBA.Mid(myValue, i, 1)) Then
                NumFound = NumFound & Mid(myValue, i, 1)
            ElseIf Not IsNumeric(Mid(myValue, i, 1)) Then
                TxtFound = TxtFound & Mid(myValue, i, 1)
            End If
            
        Next i
        Range("H" & r).Value = TxtFound
        Range("I" & r).Value = NumFound
        NumFound = 0
        TxtFound = ""
        
    Next r
    
End Sub

Sub Clear_Values_For_Text_Loop()
    LastRow = Range("A" & Rows.Count).End(xlUp).Row
    Range("H" & StartRow, "I" & LastRow).ClearContents
End Sub

Sub Delete_Hidden_filtered_Rows()
    Dim r As Long
    
    LastRow = Range("A" & StartRow).CurrentRegion.Rows.Count + StartRow - 2
    For r = LastRow To StartRow Step -1
        If Rows(r).Hidden = True Then
            'Range("H" & r).Value = "X"
            Rows(r).Delete
            
        End If
    Next r
End Sub

Sub copy_filtered_list()
'Bonus
    ActiveSheet.AutoFilter.Range.Copy
    Worksheets.Add
    Range("A1").PasteSpecial
    
End Sub

Sub Simple_Do_Until_V1()
    StartCell = 8
    Do Until Range("A" & StartCell).Value = ""
        Range("B" & StartCell).Value = Range("A" & StartCell).Value + 10
        StartCell = StartCell + 1
    Loop
End Sub

Sub Simple_Do_Until_V2()
    StartCell = 8
    Do Until StartCell = 14
        Range("B" & StartCell).Value = Range("A" & StartCell).Value + 10
        StartCell = StartCell + 1
    Loop

End Sub

Sub Simple_Do_While()
    StartCell = 8
    Do While Range("A" & StartCell).Value <> ""
        Range("C" & StartCell).Value = Range("A" & StartCell).Value + 10
        StartCell = StartCell + 1
    Loop

End Sub

Sub Simple_Do_Until_Conditional()
    StartCell = 8
    Do Until StartCell = 14
        If Range("A" & StartCell).Value = 0 Then Exit Do
        Range("D" & StartCell).Value = Range("A" & StartCell).Value + 10
        StartCell = StartCell + 1
    Loop
End Sub

Sub Input_Number_Only()

    Dim myAnswer As String
    Do While IsNumeric(myAnswer) = False
    
        myAnswer = VBA.InputBox("Please input Quantity")
        If IsNumeric(myAnswer) Then MsgBox "Well Done!"
    Loop
    
End Sub


Sub One_Find()
    Dim CompId As Range
    Range("C3").ClearContents
    Set CompId = Range("A:A").Find(what:=Range("B3").Value, _
    LookIn:=xlValues, lookat:=xlWhole)
    If Not CompId Is Nothing Then
        Range("C3").Value = CompId.Offset(, 4).Value
    Else
    MsgBox "Company not found!"
    End If
End Sub

Sub Many_Finds()
    Dim CompId As Range
    Dim i As Byte
    Dim FirstMatch As Variant
    
    Range("D3:D6").ClearContents
    i = 3
    Dim Start
    Start = VBA.Timer
    
    Set CompId = Range("A:A").Find(what:=Range("B3").Value, _
    LookIn:=xlValues, lookat:=xlWhole)
    If Not CompId Is Nothing Then
        Range("D" & i).Value = CompId.Offset(, 4).Value
        FirstMatch = CompId.Address
        Do
            Set CompId = Range("A:A").FindNext(CompId)
            If CompId.Address = FirstMatch Then Exit Do
            i = i + 1
            Range("D" & i).Value = CompId.Offset(, 4).Value
        Loop
    Else
    MsgBox "Company not found!"
    End If
    Debug.Print Round(Timer - Start, 3)
    
    
    'Application.Speech.Speak "Well Done. " & i - 2 & " matches were found."
    
End Sub

Sub Counter_Looping_for_Timer()
'for tab Find (for Timer testing)

    Dim r As Long
    Dim i As Byte
    i = 3
    Dim Start
    Start = VBA.Timer
    Range("D3:D6").ClearContents
    'this part is hardcoded for the purpose of testing the Timer Function
    For r = 8 To 200000
        If UCase(Range("A" & r).Value) = UCase(Range("B3").Value) Then
            Range("D" & i).Value = Range("E" & r).Value
            i = i + 1
        End If
    Next r
    
    Debug.Print Round(Timer - Start, 3)
    
End Sub

Sub Document_All_Comments()
    Dim Sh As Worksheet
    Dim Cmt As Comment
    Dim r As Long 'counting rows
    Dim w As Byte ' counting sheets
    Application.ScreenUpdating = False
    ' Create a new sheet
    Set Sh = Worksheets.Add
    With Sh
        'Put header "Comment", "Address" & "Author" in A1, B1 & C1 respectively.
        .Cells(1, 1).Value = "Comment"
        .Cells(1, 2).Value = "Address"
        .Cells(1, 3).Value = "Author"
        
        'Put the content of each comment in the workbook in a separate cell - starting from A2.
        'Put the address of each comment - such as the worksheet name and cell address in a separate cell starting from B2 and author from C2.
        r = 2
        For w = 1 To Worksheets.Count
        
            For Each Cmt In Worksheets(w).Comments
                .Cells(r, 1).Value = Cmt.Text
                .Cells(r, 2).Value = Worksheets(w).Name & "! " & Cmt.Parent.Address
                .Cells(r, 3).Value = Cmt.Author
                r = r + 1
            Next Cmt
        Next w
        .Columns.AutoFit
        
    End With
      Application.ScreenUpdating = True
      
End Sub

Sub Array_OneDimension()

    Dim MonthArray(1 To 12) As String
    Dim i As Byte
    Dim r As Long
    
    'Fill up the month array
    For i = 1 To 12
        'MonthArray(i) = Range("A" & 4 + i).Value
        'my months is a named range
        MonthArray(i) = Range("mymonths").Cells(i, 1).Value
    Next i
        'example of writing the array back to Excel
        Range("C5:N5").Value = MonthArray
        'example of writing the array back vertically - it needs to be transposed
        Range("C5:C16").Value = Application.WorksheetFunction.Transpose(MonthArray)
        
       ' MsgBox "Array element for position 3 is: " & MonthArray(3)

        'to create a report that leaves out 4 rows between each month
        For i = LBound(MonthArray) To UBound(MonthArray)
            Range("E7").Offset(r).Value = MonthArray(i)
            r = r + 5
        Next i
End Sub


Sub Array_Dynamic()

    Dim MonthArray() As String
    Dim Cnt As Byte
    Const StartRow As Long = 3
    Dim r As Byte
    
    Cnt = Range("A" & StartRow).CurrentRegion.Rows.Count
    Cnt = Cnt - 1
    'only fill up the array if there is at least one month on the list
    If Cnt > 0 Then
        'define array size
        ReDim MonthArray(1 To Cnt)
        For r = 1 To Cnt
            MonthArray(r) = Range("A" & StartRow + r).Value
        Next r
      ' MsgBox "Size of array is: " & Cnt
      
    End If
End Sub

Sub Array_Preserve()

    Dim Cust() As String
    ReDim Cust(1 To 2)
    Cust(1) = "Perino"
    Cust(2) = "Hackrr"
    
  ' ReDim Cust(1 To 3)
   ReDim Preserve Cust(1 To 3)
    
    Cust(3) = "Pes"
    MsgBox Cust(1) & vbNewLine & Cust(2) & vbNewLine & Cust(3)
    
End Sub



Sub Array_TwoDimensions()
    Dim MonthInfo(1 To 12, 1 To 2) As Variant
    Dim r As Byte
    Dim c As Byte
    Const StartRow As Long = 4
    'fill up the rows
    For r = 1 To 12
        'fill up the columns
        For c = 1 To 2
            MonthInfo(r, c) = Cells(r + StartRow, c).Value
            
        Next c
    Next r
    MsgBox MonthInfo(3, 2)
    
End Sub


Sub Write_to_Variant_Array()

   'notice brackets are not required for variant arrays
    Dim QuantityValue As Variant
    Dim r As Long
      'QuantityTbl is set in name manager
    QuantityValue = Range("Quantitytbl").Value
    For r = 1 To UBound(QuantityValue)
        QuantityValue(r, 1) = QuantityValue(r, 1) + 10
    Next r
    Range("QuantityTbl") = QuantityValue
    
End Sub

Sub Manager_Report()

    Dim CompInfo(1 To 8, 1 To 2) As String
    Dim r As Byte, c As Byte
    Const StartRow As Long = 6
    Dim NewBook As Workbook
    Dim ShNew As Worksheet
    
    For r = 1 To 8
        For c = 1 To 2
            CompInfo(r, c) = Cells(r + StartRow, c).Value
        Next c
    Next r
    
    Set NewBook = Workbooks.Add
    'reuse r for worksheets
    For r = 1 To 8
        Set ShNew = NewBook.Worksheets.Add
        ShNew.Name = CompInfo(r, 1)
        ShNew.Range("A1").Value = CompInfo(r, 1)
        ShNew.Range("A2").Value = CompInfo(r, 2)
        
    Next r
End Sub


Sub my_manager_report()

    Dim row_count As Long
    Dim company_details() As Variant
    Dim i As Long
    Dim r As Long
    Dim new_workbook As Workbook
    Dim new_sheet As Worksheet
    
    r = 6 ' Header row number

    ' Find total rows in the block starting from A6
    row_count = Range("A6").CurrentRegion.Rows.Count - 1 ' excluding header

    ' Declare a 2D array to hold [CompanyName, ManagerName]
    ReDim company_details(1 To row_count, 1 To 2)

    ' Loop through each data row
    For i = 1 To row_count
        company_details(i, 1) = Cells(r + i, 1).Value ' Company Name (Column A)
        company_details(i, 2) = Cells(r + i, 2).Value ' Manager Name (Column B)
        
    Next i

    ' (Optional) — Show array content in Immediate Window for debugging
    For i = 1 To row_count
        Debug.Print company_details(i, 1), company_details(i, 2)
    Next i
    
    ' now lets create a workbook
    
    'create a workbook
    
    Set new_workbook = Workbooks.Add
    
    ' add sheets
    
    For i = 1 To UBound(company_details)
    
        Set new_worksheet = new_workbook.Worksheets.Add
        new_worksheet.Name = company_details(i, 1)
        new_worksheet.Range("a1").Value = company_details(i, 1)
        new_worksheet.Range("a2").Value = company_details(i, 2)
        
    Next i
    
    ' uncomment the below line of code if you want to save the workbook as well and chage the path accordingly to where you want to save
    
    
'    new_workbook.SaveAs _
'    Filename:="C:\Users\mchauh2\OneDrive - MORNINGSTAR INC\backup-laptop-change\PycharmProjects\Python Notes\VBA_Course\company_wise_workbook.xlsm", _
'    FileFormat:=xlOpenXMLWorkbookMacroEnabled
   
  
    

End Sub


Sub File_Exists_Rewrite()
    Dim FileName As String
    Dim FolderPath As String
    
    ' Folder where the file is located
    FolderPath = "C:\Users\LG\Desktop\VBA\"
    
    ' Use Dir with a wildcard to find any file matching the pattern
    ' Wildcards:
    '   *  ? matches any number of characters
    '   ?  ? matches a single character
    ' Example: "S2_*start.xls?" will match:
    '          S2_Report_start.xls
    '          S2_Data_start.xlsm
    FileName = Dir(FolderPath & "S2_*start.xls?")
    
    ' Check if any file was found
    If FileName = vbNullString Then
        MsgBox "File does not exist."
    Else
        ' Dir returns only the file name, NOT the full path
        ' So we must concatenate the folder path to open the workbook
        Workbooks.Open FolderPath & FileName
        
        ' ? Alternative: If you already know exact path + filename, you can simply use:
        ' Workbooks.Open "C:\Users\LG\Desktop\VBA\S2_Report_start.xlsm"
        ' But when using wildcards, concatenation is necessary
    End If
End Sub



Sub Path_Exists()
    Dim Path As String
    Dim Folder As String
    Dim Answer As VbMsgBoxResult
    'Update the path to a valid path on your PC
    Path = "C:\Users\LG\Desktop\VBA\S12"
    Folder = Dir(Path, vbDirectory)
    
    If Folder = vbNullString Then
        Answer = MsgBox("Path does not exist. Would you like to create it?", vbYesNo, "Create Path?")
        Select Case Answer
            Case vbYes
                VBA.FileSystem.MkDir (Path)
            Case Else
                Exit Sub
        End Select
    Else
        MsgBox "Folder exists."
        
    End If
End Sub


Sub Get_Data_From_File()

     'Note: In the Regional Project that's coming up we learn how to import data from multiple Excel workbooks
    ' Also see BONUS sub procedure below (Bonus_Get_Data_From_File_InputBox()) that expands on this by inlcuding an input box
    Dim FileToOpen As Variant
    Dim OpenBook As Workbook
    Application.ScreenUpdating = False
    FileToOpen = Application.GetOpenFilename(Title:="Browse for your File & Import Range", FileFilter:="Excel Files (*.xls*),*xls*")
    If FileToOpen <> False Then
        Set OpenBook = Application.Workbooks.Open(FileToOpen)
         'copy data from A1 to E20 from first sheet
        OpenBook.Sheets(1).Range("A1:E20").Copy
        ThisWorkbook.Worksheets("SelectFile").Range("A10").PasteSpecial xlPasteValues
        OpenBook.Close False
        
    End If
    Application.ScreenUpdating = True
End Sub


Sub Loop_Inside_Folder_NoWith()

    Dim FileDir As String
    Dim FiletoList As String
    Dim OpenBook As Workbook
    Dim fd As FileDialog
    
    ' Create the folder picker dialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    ' Set dialog properties
    fd.Title = "Please select a folder"
    fd.ButtonName = "Pick Folder"
    
    ' Show dialog and check if user canceled
    If fd.Show = 0 Then
        MsgBox "Nothing was selected"
        Exit Sub
    Else
        ' Get the selected folder path
        FileDir = fd.SelectedItems(1) & "\"
    End If
    
    ' Find first file in the folder matching pattern
    ' Example: all Excel files
    FiletoList = Dir(FileDir & "*xls*")
    
    ' Loop through all matching files
    Do Until FiletoList = ""
        MsgBox FiletoList  ' Display the file name
        
        ' Optional: open workbook and copy first sheet to this workbook
        'Set OpenBook = Workbooks.Open(FileDir & FiletoList)
        'OpenBook.Sheets(1).Copy Before:=ThisWorkbook.Sheets(1)
        
        ' Get next matching file
        FiletoList = Dir
    Loop

End Sub

Sub Save_as_CSV_NoWith()

    Dim NewBook As Workbook
    Dim FileName As String
    
    ' Turn off screen updating and alerts for smoother operation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' Set the CSV file path (same folder as this workbook)
    FileName = ThisWorkbook.Path & "\TestTextCSV.csv"
    
    ' Create a new workbook
    Set NewBook = Workbooks.Add
    
    ' Copy the sheet "ShCSV" to the new workbook before the first sheet
    ShCSV.Copy Before:=NewBook.Sheets(1)
    
    ' Delete rows 1 to 3 from the first sheet
    NewBook.Sheets(1).Rows("1:3").Delete
    
    ' Save the new workbook as CSV
    NewBook.SaveAs FileName:=FileName, FileFormat:=xlCSV
    
    ' Close the new workbook
    NewBook.Close
    
    ' Restore screen updating and alerts
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    ' Inform the user
    MsgBox "Your CSV file was exported to the same directory as this workbook.", vbInformation

End Sub


Sub Simple_TextFile()
    Dim FileName As String
    FileName = ThisWorkbook.Path & "\TestTextFile.csv"
    Open FileName For Output As #1
    Print #1, "Print line 1"
    Write #1, "Print line 2"
    Print #1, 1
    Write #1, 2
    Print #1, Range("A1").Value
    Write #1, Range("A1").Value
    
    Close #1
End Sub

Sub Bonus_Get_Data_From_File_InputBox()
    
    Dim FileToOpen As Variant
    Dim OpenBook As Workbook
    Dim ShName As String
    Dim Sh As Worksheet
    On Error GoTo Handle:
    
    FileToOpen = Application.GetOpenFilename(Title:="Browse for your File & Import Range", FileFilter:="Excel Files (*.xls*),*.xls*")
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    If FileToOpen <> False Then
        Set OpenBook = Application.Workbooks.Open(FileToOpen)
        ShName = Application.InputBox("Enter the sheet name to copy", "Enter the sheet name to copy")
        For Each Sh In OpenBook.Worksheets
            If UCase(Sh.Name) Like "*" & UCase(ShName) & "*" Then
                ShName = Sh.Name
            End If
        Next Sh

        'copy data from the specified sheet to this workbook - updae range as you see fit
        OpenBook.Sheets(ShName).Range("A1:CF1100").Copy
        ThisWorkbook.ActiveSheet.Range("A10").PasteSpecial xlPasteValues
        OpenBook.Close False
    End If
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub
Handle:
    If Err.Number = 9 Then
        MsgBox "The sheet name does not exist. Please check spelling"
    Else
        MsgBox "An error has occurred."
    End If
    OpenBook.Close False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub


Sub Export_to_File()
    Dim FileName As String
    Dim ExpRange As Range
    Dim ExpRow As Range
    Dim Expcell As Range
    Dim myValue As Variant
    
    FileName = ThisWorkbook.Path & "\ProjectActivity.csv"
    Open FileName For Output As #1
     'set full range but as rows to be able to loop through each row
    Set ExpRange = Sheet7.Range("A6").CurrentRegion.Rows
     'for each single row
    For Each ExpRow In ExpRange
         'for each single cell in the row
        For Each Expcell In ExpRow.Cells
            myValue = myValue & Expcell.Value & ";"
        Next Expcell
            myValue = Left(myValue, Len(myValue) - 1)

        Print #1, myValue
        myValue = ""
    Next ExpRow
    Close #1
    MsgBox "Your Text File (ProjectActivity.csv) has been created in the same directory as this Worbkook.", vbInformation, "Well Done!"
    
End Sub
