# Excel VBA Basic Notes with Comments

## 1) Option Explicit
```vba
Option Explicit

Sub OptionExplicit_Example()
    ' Declare a variable and assign a value
    Dim empName As String
    empName = "Rahul"

    ' Show the value in a message box
    MsgBox empName
End Sub
```

## 2) Comments
```vba
Sub Comment_Example()
    ' This is a single-line comment
    ' Comments help explain the code for future reference
    MsgBox "Comments are useful"
End Sub
```

## 3) Variables
```vba
Sub Variable_Example()
    ' Declare variables of different data types
    Dim empName As String
    Dim age As Integer
    Dim salary As Double
    Dim joinDate As Date
    Dim isActive As Boolean

    ' Assign values to variables
    empName = "Amit"
    age = 30
    salary = 45000.5
    joinDate = Date
    isActive = True
End Sub
```

## 4) Cell Referencing and Types
```vba
Sub Cell_Referencing()
    ' A1 style reference
    Range("A1").Value = "A1 Style"

    ' Cells(row, column) style reference
    Cells(2, 1).Value = "Cells(2,1)"

    ' Range with Cells to define a block
    Range(Cells(3, 1), Cells(3, 3)).Value = "A3:C3"

    ' Relative reference using Offset
    Range("A1").Offset(1, 0).Value = "Below A1"
End Sub
```

## 5) Active and Select
```vba
Sub Active_Select_Example()
    ' Select cell A1
    Range("A1").Select

    ' Write to the active cell
    ActiveCell.Value = "Selected"

    ' Activate a worksheet
    Worksheets("Sheet1").Activate
    MsgBox ActiveSheet.Name
End Sub
```

## 6) Copy Paste
```vba
Sub Copy_Paste_Example()
    ' Copy A1 to B1 using Destination
    Range("A1").Copy Destination:=Range("B1")

    ' Copy a full range to another location
    Range("A1:C5").Copy Destination:=Range("E1")
End Sub
```

## 7) Paste Special
```vba
Sub Paste_Special_Example()
    ' Copy source range
    Range("A1:C5").Copy

    ' Paste values only
    Range("E1").PasteSpecial xlPasteValues

    ' Paste formats only
    Range("H1").PasteSpecial xlPasteFormats

    ' Paste formulas only
    Range("K1").PasteSpecial xlPasteFormulas

    ' Clear clipboard mode
    Application.CutCopyMode = False
End Sub
```

## 8) Font
```vba
Sub Font_Example()
    ' Format font properties of cell A1
    With Range("A1")
        .Value = "Font Example"
        .Font.Name = "Calibri"
        .Font.Size = 14
        .Font.Bold = True
        .Font.Italic = True
    End With
End Sub
```

## 9) With Block
```vba
Sub With_Block_Example()
    ' Apply multiple properties to the same range
    With Range("B2")
        .Value = "Using With"
        .Font.Bold = True
        .Interior.Color = vbYellow
        .HorizontalAlignment = xlCenter
    End With
End Sub
```

## 10) Borders
```vba
Sub Border_Example()
    ' Add borders to a range
    With Range("A1:D4")
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
End Sub
```

## 11) Alignment
```vba
Sub Alignment_Example()
    ' Center content horizontally and vertically
    With Range("A1")
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub
```

## 12) Font Color
```vba
Sub FontColor_Example()
    ' Change the font color to blue
    Range("A1").Font.Color = vbBlue
End Sub
```

## 13) Background Color
```vba
Sub BackgroundColor_Example()
    ' Change the cell background color to yellow
    Range("A1").Interior.Color = vbYellow
End Sub
```

## 14) Orientation
```vba
Sub Orientation_Example()
    ' Rotate text in the cell
    Range("A1").Orientation = 45
End Sub
```

## 15) Wrap Text
```vba
Sub WrapText_Example()
    ' Wrap the text inside the cell
    Range("A1").WrapText = True
End Sub
```

## 16) Merge and Unmerge
```vba
Sub Merge_Unmerge_Example()
    ' Merge cells from A1 to C1
    Range("A1:C1").Merge

    ' Unmerge the same cells
    Range("A1:C1").UnMerge
End Sub
```

## 17) Clear Cell
```vba
Sub Clear_Cell_Example()
    ' Clear only the content
    Range("A1").ClearContents

    ' Clear everything including formatting
    Range("A2").Clear
End Sub
```

## 18) Delete Cell
```vba
Sub Delete_Cell_Example()
    ' Delete cell and shift cells up
    Range("A3").Delete Shift:=xlUp
End Sub
```

## 19) Insert Row and Column
```vba
Sub Insert_Row_Column()
    ' Insert a new row at row 5
    Rows(5).Insert

    ' Insert a new column at column C
    Columns("C").Insert
End Sub
```

## 20) Delete Row and Column
```vba
Sub Delete_Row_Column()
    ' Delete row 5
    Rows(5).Delete

    ' Delete column C
    Columns("C").Delete
End Sub
```

## 21) Column Width and Row Height
```vba
Sub Width_Height_Example()
    ' Set column width
    Columns("A").ColumnWidth = 20

    ' Set row height
    Rows(1).RowHeight = 25
End Sub
```

## 22) Hide and Unhide Row and Column
```vba
Sub Hide_Unhide_Row_Column()
    ' Hide and unhide a column
    Columns("B").Hidden = True
    Columns("B").Hidden = False

    ' Hide and unhide a row
    Rows(3).Hidden = True
    Rows(3).Hidden = False
End Sub
```

## 23) Sheet Introduction
```vba
Sub Sheet_Intro()
    ' Show the first sheet name
    MsgBox Worksheets(1).Name

    ' Show the active sheet name
    MsgBox ActiveSheet.Name
End Sub
```

## 24) Add Sheet
```vba
Sub Add_Sheet()
    ' Add a new worksheet
    Worksheets.Add
End Sub
```

## 25) Add Sheet with Name
```vba
Sub Add_Sheet_With_Name()
    ' Add a sheet and name it Sales
    Worksheets.Add.Name = "Sales"
End Sub
```

## 26) Rename Sheet
```vba
Sub Rename_Sheet()
    ' Rename the sheet Sales to Report
    Worksheets("Sales").Name = "Report"
End Sub
```

## 27) Get Sheet Name
```vba
Sub Get_Sheet_Name()
    ' Display the active sheet name
    MsgBox ActiveSheet.Name
End Sub
```

## 28) Copy Sheet
```vba
Sub Copy_Sheet()
    ' Copy Sheet1 to the end of workbook
    Worksheets("Sheet1").Copy After:=Worksheets(Worksheets.Count)
End Sub
```

## 29) Move Sheet
```vba
Sub Move_Sheet()
    ' Move Sheet2 before Sheet1
    Worksheets("Sheet2").Move Before:=Worksheets("Sheet1")
End Sub
```

## 30) Change Sheet Tab Color
```vba
Sub Sheet_Tab_Color()
    ' Change the sheet tab color to green
    Worksheets("Sheet1").Tab.Color = vbGreen
End Sub
```

## 31) Hide and Unhide Sheets
```vba
Sub Hide_Unhide_Sheet()
    ' Hide Sheet2
    Worksheets("Sheet2").Visible = xlSheetHidden

    ' Show Sheet2 again
    Worksheets("Sheet2").Visible = xlSheetVisible
End Sub
```

## 32) Sheet Protection
```vba
Sub Protect_Unprotect_Sheet()
    ' Protect the active sheet with password
    ActiveSheet.Protect Password:="1234"

    ' Remove protection
    ActiveSheet.Unprotect Password:="1234"
End Sub
```

## 33) Active Sheet
```vba
Sub Active_Sheet_Example()
    ' Show the active sheet name
    MsgBox ActiveSheet.Name
End Sub
```

## 34) Create Workbook
```vba
Sub Create_Workbook()
    ' Create a new workbook
    Workbooks.Add
End Sub
```

## 35) Get Workbook Name
```vba
Sub Get_Workbook_Name()
    ' Show the active workbook name
    MsgBox ActiveWorkbook.Name
End Sub
```

## 36) Save and Close Workbook
```vba
Sub Save_Close_Workbook()
    ' Save the active workbook
    ActiveWorkbook.Save

    ' Close the workbook
    ActiveWorkbook.Close
End Sub
```

## 37) Open and Close Workbook
```vba
Sub Open_Close_Workbook()
    ' Open a workbook from folder
    Workbooks.Open "C:\Temp\Test.xlsx"

    ' Close it without saving changes
    ActiveWorkbook.Close SaveChanges:=False
End Sub
```

## 38) Delete Workbook
```vba
Sub Delete_Workbook_File()
    ' Delete a workbook file from disk
    Kill "C:\Temp\Test.xlsx"
End Sub
```

## 39) Create Folder
```vba
Sub Create_Folder()
    ' Create a folder if it does not already exist
    MkDir "C:\Temp\MyFolder"
End Sub
```

## 40) Variable Usage
```vba
Sub Variable_Usage()
    ' Declare and use variables
    Dim name As String
    Dim age As Integer

    name = "Amit"
    age = 25

    MsgBox name & " is " & age & " years old"
End Sub
```

## 41) For Loop - Example 1
```vba
Sub For_Loop_Example1()
    ' Loop from 1 to 5 and write values in column A
    Dim i As Long

    For i = 1 To 5
        Cells(i, 1).Value = i
    Next i
End Sub
```

## 42) For Loop - Example 2
```vba
Sub For_Loop_Example2()
    ' Loop backward from 10 to 1
    Dim i As Long

    For i = 10 To 1 Step -1
        Debug.Print i
    Next i
End Sub
```

## 43) For Loop - Example 3
```vba
Sub For_Loop_Example3()
    ' Fill even numbers in column B
    Dim i As Long

    For i = 2 To 20 Step 2
        Cells(i / 2, 2).Value = i
    Next i
End Sub
```

## 44) For Each Next Loop - Example 1
```vba
Sub ForEach_Example1()
    ' Loop through all worksheets in workbook
    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        Debug.Print ws.Name
    Next ws
End Sub
```

## 45) For Each Next Loop - Example 2
```vba
Sub ForEach_Example2()
    ' Loop through all cells in a range
    Dim c As Range

    For Each c In Range("A1:A5")
        c.Value = "Done"
    Next c
End Sub
```

## 46) Do While
```vba
Sub DoWhile_Example()
    ' Keep looping while condition is true
    Dim i As Integer
    i = 1

    Do While i <= 5
        Cells(i, 3).Value = i
        i = i + 1
    Loop
End Sub
```

## 47) Do Until
```vba
Sub DoUntil_Example()
    ' Keep looping until condition becomes true
    Dim i As Integer
    i = 1

    Do Until i > 5
        Cells(i, 4).Value = i
        i = i + 1
    Loop
End Sub
```

## 48) Types of Errors
- Syntax error.
- Compile error.
- Runtime error.
- Logical error.

## 49) Error Handling
```vba
Sub Error_Handling_Example()
    ' Send the error to the error handler
    On Error GoTo ErrHandler

    Dim x As Double
    x = 10 / 0

    Exit Sub

ErrHandler:
    ' Show error details
    MsgBox "Error Number: " & Err.Number & vbCrLf & _
           "Error Description: " & Err.Description
End Sub
```

## 50) VBA Debugging
```vba
Sub Debugging_Example()
    ' Calculate a total and print it in Immediate Window
    Dim total As Long
    total = 10 + 20

    Debug.Print total
End Sub
```

## 51) Immediate Window Scenario
```vba
Sub Immediate_Window_Example()
    ' Print active sheet name and cell value for testing
    Debug.Print ActiveSheet.Name
    Debug.Print Range("A1").Value
End Sub
```

## 52) Number to Text Function
```vba
Sub Number_To_Text()
    ' Convert a cell format to text and store number as text
    Range("A1").NumberFormat = "@"
    Range("A1").Value = "12345"
End Sub
```

## 53) If Statement
```vba
Sub If_Statement()
    ' Check a simple condition
    Dim marks As Integer
    marks = 55

    If marks >= 40 Then
        MsgBox "Pass"
    End If
End Sub
```

## 54) If Else Statement
```vba
Sub If_Else_Statement()
    ' Check pass or fail using If Else
    Dim marks As Integer
    marks = 35

    If marks >= 40 Then
        MsgBox "Pass"
    Else
        MsgBox "Fail"
    End If
End Sub
```

## 55) If ElseIf Else with And
```vba
Sub If_ElseIf_With_And()
    ' Use And to test multiple conditions
    Dim age As Integer
    Dim score As Integer

    age = 22
    score = 75

    If age >= 18 And score >= 40 Then
        MsgBox "Eligible and Passed"
    ElseIf age >= 18 And score < 40 Then
        MsgBox "Eligible but Failed"
    Else
        MsgBox "Not Eligible"
    End If
End Sub
```

## 56) If Else using For Loop
```vba
Sub If_Else_Using_ForLoop()
    ' Check each row value and write High or Low
    Dim i As Long

    For i = 1 To 10
        If Cells(i, 1).Value >= 50 Then
            Cells(i, 2).Value = "High"
        Else
            Cells(i, 2).Value = "Low"
        End If
    Next i
End Sub
```

## 57) Select Case Statement
```vba
Sub Select_Case_Example()
    ' Check a value against multiple cases
    Dim grade As String
    grade = "B"

    Select Case grade
        Case "A"
            MsgBox "Excellent"
        Case "B"
            MsgBox "Good"
        Case "C"
            MsgBox "Average"
        Case Else
            MsgBox "Invalid Grade"
    End Select
End Sub
```

## 58) Message Box Example
```vba
Sub MessageBox_Example()
    ' Show a message box with title and icon
    MsgBox "Welcome to VBA", vbInformation, "Message"
End Sub
```

## 59) Input Box Example
```vba
Sub InputBox_Example()
    ' Take user input and display it
    Dim userName As String

    userName = InputBox("Enter your name", "Input")
    MsgBox "Hello " & userName
End Sub
```

## 60) Row and Column Count
```vba
Sub Row_Column_Count()
    ' Find the last used row and column
    Dim lastRow As Long
    Dim lastCol As Long

    lastRow = Cells(Rows.Count, 1).End(xlUp).Row
    lastCol = Cells(1, Columns.Count).End(xlToLeft).Column

    MsgBox "Last Row = " & lastRow & vbCrLf & _
           "Last Column = " & lastCol
End Sub
```

## 61) Left and Right String Functions
```vba
Sub Left_Right_Example()
    ' Extract left and right parts of a string
    Dim txt As String
    txt = "ExcelVBA"

    MsgBox Left(txt, 5)
    MsgBox Right(txt, 3)
End Sub
```

## 62) UCase and LCase
```vba
Sub UCase_LCase_Example()
    ' Convert text to upper case and lower case
    Dim txt As String
    txt = "Excel VBA"

    MsgBox UCase(txt)
    MsgBox LCase(txt)
End Sub
```

## 63) Reverse String
```vba
Function ReverseText(txt As String) As String
    ' Reverse the text one character at a time
    Dim i As Long
    Dim result As String

    For i = Len(txt) To 1 Step -1
        result = result & Mid(txt, i, 1)
    Next i

    ReverseText = result
End Function
```

## 64) Create Function
```vba
Function AddNumbers(a As Double, b As Double) As Double
    ' Return the sum of two numbers
    AddNumbers = a + b
End Function
```

## 65) Date Add
```vba
Sub DateAdd_Example()
    ' Add 10 days to the current date
    MsgBox DateAdd("d", 10, Date)
End Sub
```

## 66) Date Part
```vba
Sub DatePart_Example()
    ' Extract year, month, and day from today's date
    MsgBox DatePart("yyyy", Date)
    MsgBox DatePart("m", Date)
    MsgBox DatePart("d", Date)
End Sub
```

## 67) DD/MM/YYYY Format
```vba
Sub Date_Format_Example()
    ' Show the current date in dd/mm/yyyy format
    MsgBox Format(Date, "dd/mm/yyyy")
End Sub
```

## 68) Dates
```vba
Sub Dates_Example()
    ' Show current system date
    MsgBox Date
End Sub
```

## 69) Time Functions and Their Types
```vba
Sub Time_Functions_Example()
    ' Show current time, full date-time, and time parts
    MsgBox Time
    MsgBox Now
    MsgBox Hour(Now)
    MsgBox Minute(Now)
    MsgBox Second(Now)
End Sub
```

## 70) 1D Array Static
```vba
Sub Array_1D_Static()
    ' Create a one-dimensional static array
    Dim arr(1 To 5) As Integer

    arr(1) = 10
    arr(2) = 20
    arr(3) = 30
    arr(4) = 40
    arr(5) = 50
End Sub
```

## 71) 2D Array Static
```vba
Sub Array_2D_Static()
    ' Create a two-dimensional static array
    Dim arr(1 To 2, 1 To 3) As Integer

    arr(1, 1) = 1
    arr(1, 2) = 2
    arr(1, 3) = 3
    arr(2, 1) = 4
    arr(2, 2) = 5
    arr(2, 3) = 6
End Sub
```

## 72) Dynamic Array
```vba
Sub Dynamic_Array_Example()
    ' Create a dynamic array and size it later
    Dim arr() As String

    ReDim arr(1 To 3)
    arr(1) = "A"
    arr(2) = "B"
    arr(3) = "C"
End Sub
```

## 73) Worksheet Selection
```vba
Sub Worksheet_Selection()
    ' Activate a worksheet and select a cell
    Worksheets("Sheet1").Activate
    Range("A1").Select
End Sub
```

## 74) Double Click Event
```vba
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    ' Show address of double-clicked cell
    MsgBox "Double clicked: " & Target.Address
    Cancel = True
End Sub
```

## 75) Sheet Activate Event
```vba
Private Sub Worksheet_Activate()
    ' Run when worksheet becomes active
    MsgBox "Sheet activated"
End Sub
```

## 76) Workbook Open Event
```vba
Private Sub Workbook_Open()
    ' Run when workbook opens
    MsgBox "Workbook opened"
End Sub
```

## 77) Create UserForm
```vba
' Create a UserForm from Insert > UserForm in the VBA editor
```

## 78) Common Button / Command Button
```vba
Private Sub CommandButton1_Click()
    ' Run when the button is clicked
    MsgBox "Command Button clicked"
End Sub
```

## 79) Handling Button in UserForm
```vba
Private Sub cmdSave_Click()
    ' Validate input before saving
    If TextBox1.Value = "" Then
        MsgBox "Please enter name"
    Else
        MsgBox "Saved: " & TextBox1.Value
    End If
End Sub
```

## 80) Radio Button / Option Button
```vba
Private Sub cmdCheck_Click()
    ' Check which option button is selected
    If OptionButton1.Value = True Then
        MsgBox "Male selected"
    ElseIf OptionButton2.Value = True Then
        MsgBox "Female selected"
    End If
End Sub
```

## 81) Check Box
```vba
Private Sub CheckBox1_Click()
    ' Check whether checkbox is selected
    If CheckBox1.Value = True Then
        MsgBox "Checkbox selected"
    Else
        MsgBox "Checkbox unselected"
    End If
End Sub
```

## 82) List Box
```vba
Private Sub UserForm_Initialize()
    ' Load values into list box
    ListBox1.AddItem "Apple"
    ListBox1.AddItem "Banana"
    ListBox1.AddItem "Mango"
End Sub
```

## 83) Frames
```vba
' Use a Frame to group related controls like option buttons
```

## 84) MultiPage
```vba
' Use MultiPage to create tab-based pages in a UserForm
```

## 85) Background
```vba
Private Sub UserForm_Initialize()
    ' Set the background color of the form
    Me.BackColor = RGB(240, 240, 240)
End Sub
```

## 86) Text Box
```vba
Private Sub TextBox1_Change()
    ' Show typed text in a label
    Label1.Caption = TextBox1.Value
End Sub
```

## 87) UserForm Events
```vba
Private Sub UserForm_Initialize()
    ' Run when the form opens
    TextBox1.Value = ""
    Me.Caption = "Employee Entry Form"
End Sub

Private Sub UserForm_Activate()
    ' Run when the form becomes active
    MsgBox "Form is active"
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' Run when the form is closing
    MsgBox "Form is closing"
End Sub
```
