Attribute VB_Name = "Module1"

Option Explicit

' ======================================================
' VBA PRACTICAL WORK
' Microsoft Excel 2013
' Author: Kirill Kuznetsov
'
' Laboratory Work 1
' Laboratory Work 2
' Independent Work 1
' Independent Work 2
'
' MAIN MACRO: MainMenu
' ======================================================


' ======================================================
' 1. MAIN MENU
' ======================================================

Public Sub MainMenu()

    Dim answer As String
    Dim numericChoice As Double
    Dim choice As Long
    Dim menuText As String

    menuText = _
        "VBA PRACTICAL WORK" & vbCrLf & vbCrLf & _
        "1 - Borders 1 (A1:D5)" & vbCrLf & _
        "2 - Borders 2 (from active cell)" & vbCrLf & _
        "3 - Borders 3 (selected range)" & vbCrLf & _
        "4 - Merge and Center" & vbCrLf & _
        "5 - Protect Sheet" & vbCrLf & _
        "6 - Unprotect Sheet" & vbCrLf & _
        "7 - Format Table" & vbCrLf & _
        "8 - Natural Number Series" & vbCrLf & _
        "9 - Sum" & vbCrLf & _
        "10 - Chart" & vbCrLf & _
        "11 - Final Report (Independent Work 1)" & vbCrLf & _
        "12 - Grid Chart (Independent Work 2)" & _
        vbCrLf & vbCrLf & _
        "0 - Exit"

    Do

        answer = Trim$(InputBox(menuText, "Main Menu"))

        If Len(answer) = 0 Then Exit Sub

        If Not IsNumeric(answer) Then

            MsgBox "Enter a number from 0 to 12!", _
                   vbExclamation, "Input Error"

            GoTo NextMenu

        End If

        numericChoice = CDbl(answer)

        If numericChoice < 0 Or numericChoice > 12 Then

            MsgBox "Allowed values: 0 to 12!", _
                   vbExclamation, "Input Error"

            GoTo NextMenu

        End If

        If numericChoice <> CLng(numericChoice) Then

            MsgBox "Enter an integer!", _
                   vbExclamation, "Input Error"

            GoTo NextMenu

        End If

        choice = CLng(numericChoice)

        Select Case choice

            Case 0

                MsgBox "The program has finished.", _
                       vbInformation, "Exit"

                Exit Sub

            Case 1
                Obramlenie1

            Case 2
                Obramlenie2

            Case 3
                Obramlenie3

            Case 4
                MergeAndCenter

            Case 5
                ProtectSheet

            Case 6
                UnprotectSheet

            Case 7
                Oformlenie

            Case 8
                Ryad

            Case 9
                Summa

            Case 10
                Diagramma

            Case 11
                Itog

            Case 12
                Grafik

        End Select

NextMenu:

    Loop

End Sub


' ======================================================
' 2. COMMON BORDER PROCEDURE
' ======================================================

Private Function RubleNumberFormat() As String

    RubleNumberFormat = "#,##0.00 """ & ChrW(&H440) & _
                        ChrW(&H443) & ChrW(&H431) & _
                        ChrW(&H2E) & """"

End Function


Private Sub ApplyBorders(ByVal r As Range)

    r.Borders(xlDiagonalDown).LineStyle = xlNone
    r.Borders(xlDiagonalUp).LineStyle = xlNone

    With r.Borders(xlEdgeLeft)
        .LineStyle = xlDouble
        .Weight = xlThick
    End With

    With r.Borders(xlEdgeTop)
        .LineStyle = xlDouble
        .Weight = xlThick
    End With

    With r.Borders(xlEdgeBottom)
        .LineStyle = xlDouble
        .Weight = xlThick
    End With

    With r.Borders(xlEdgeRight)
        .LineStyle = xlDouble
        .Weight = xlThick
    End With

    If r.Columns.Count > 1 Then

        With r.Borders(xlInsideVertical)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With

    End If

    If r.Rows.Count > 1 Then

        With r.Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With

    End If

End Sub


' ======================================================
' 3. LABORATORY WORK 1
' ======================================================


' TASK 1
' Apply borders to A1:D5

Public Sub Obramlenie1()

    On Error GoTo ErrorHandler

    ApplyBorders ActiveSheet.Range("A1:D5")

    MsgBox "Borders applied to A1:D5!", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Border error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' TASK 2
' Apply borders relative to active cell

Public Sub Obramlenie2()

    Dim r As Range

    On Error GoTo ErrorHandler

    Set r = ActiveCell.Range("A1:D5")

    ApplyBorders r

    MsgBox "Borders applied!" & vbCrLf & _
           "Range: " & r.Address, _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Border error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' TASK 3
' Apply borders to selected range

Public Sub Obramlenie3()

    Dim r As Range

    If TypeName(Selection) <> "Range" Then

        MsgBox "Select a cell range first!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    If Selection.Areas.Count <> 1 Then

        MsgBox "Select one continuous range!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    Set r = Selection

    On Error GoTo ErrorHandler

    ApplyBorders r

    MsgBox "Borders applied to selected range!" & _
           vbCrLf & r.Address, _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Border error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 4. MERGE AND CENTER
' ======================================================

Public Sub MergeAndCenter()

    If TypeName(Selection) <> "Range" Then Exit Sub

    If Selection.Areas.Count <> 1 Then

        MsgBox "Select one continuous range!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    If Selection.Cells.Count < 2 Then

        MsgBox "Select at least two cells!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    On Error GoTo ErrorHandler

    With Selection

        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter

    End With

    MsgBox "Cells merged and centered!", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Merge error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 5. PROTECT SHEET
' ======================================================

Public Sub ProtectSheet()

    Dim passwordText As String

    If ActiveSheet.ProtectContents Then

        MsgBox "The sheet is already protected!", _
               vbInformation, "Protection"

        Exit Sub

    End If

    passwordText = InputBox( _
        "Enter a password to protect the sheet:", _
        "Protect Sheet")

    If Len(passwordText) = 0 Then Exit Sub

    On Error GoTo ErrorHandler

    ActiveSheet.Protect Password:=passwordText

    MsgBox "The sheet has been protected!", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Protection error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 6. UNPROTECT SHEET
' ======================================================

Public Sub UnprotectSheet()

    Dim passwordText As String

    If Not ActiveSheet.ProtectContents Then

        MsgBox "The sheet is not protected!", _
               vbInformation, "Protection"

        Exit Sub

    End If

    passwordText = InputBox( _
        "Enter the password to unprotect the sheet:", _
        "Unprotect Sheet")

    If Len(passwordText) = 0 Then Exit Sub

    On Error GoTo ErrorHandler

    ActiveSheet.Unprotect Password:=passwordText

    MsgBox "Sheet protection has been removed!", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Unable to unprotect the sheet." & vbCrLf & _
           "Check the password.", _
           vbExclamation, "Error"

End Sub


' ======================================================
' 7. LABORATORY WORK 2
' ======================================================


' TASK 1
' Format selected table

Public Sub Oformlenie()

    Dim r As Range

    If TypeName(Selection) <> "Range" Then Exit Sub

    If Selection.Areas.Count <> 1 Then

        MsgBox "Select one table range!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    Set r = Selection

    On Error GoTo ErrorHandler

    ApplyBorders r

    With r.Rows(1)

        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(255, 255, 0)
        .Font.Bold = True

    End With

    MsgBox "Table formatting completed!", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Formatting error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' TASK 2
' Create a natural number series

Public Sub Ryad()

    Dim r As Range

    If TypeName(Selection) <> "Range" Then Exit Sub

    Set r = Selection

    If r.Areas.Count <> 1 Or r.Columns.Count <> 1 Then

        MsgBox "Select one continuous column!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    On Error GoTo ErrorHandler

    r.Cells(1, 1).Value = 1

    r.DataSeries Rowcol:=xlColumns, _
                 Type:=xlLinear, _
                 Date:=xlDay, _
                 Step:=1, _
                 Trend:=False

    MsgBox "Number series created!" & vbCrLf & _
           "First value: 1" & vbCrLf & _
           "Number of elements: " & r.Rows.Count & vbCrLf & _
           "Last value: " & r.Cells(r.Rows.Count, 1).Value, _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    MsgBox "Series creation error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' TASK 3
' Calculate the sum of selected range

Public Sub Summa()

    Dim r As Range
    Dim ws As Worksheet

    Dim resultCell As Range
    Dim resultValue As Variant

    Dim resultRow As Long
    Dim resultCol As Long

    Dim userAnswer As VbMsgBoxResult

    If TypeName(Selection) <> "Range" Then Exit Sub

    Set r = Selection
    Set ws = r.Worksheet

    If r.Areas.Count <> 1 Then

        MsgBox "Select one continuous range!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    resultRow = r.Row + r.Rows.Count
    resultCol = r.Column + r.Columns.Count - 1

    If resultRow > ws.Rows.Count Then

        MsgBox "There is no free row for the result!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    Set resultCell = ws.Cells(resultRow, resultCol)

    On Error GoTo ErrorHandler

    resultValue = Application.Sum(r)

    If IsError(resultValue) Then

        MsgBox "Unable to calculate the sum!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    If Application.CountA(resultCell) > 0 Then

        userAnswer = MsgBox( _
            "Cell " & resultCell.Address(False, False) & _
            " already contains data." & vbCrLf & _
            "Overwrite it?", _
            vbYesNo + vbQuestion, "Confirmation")

        If userAnswer <> vbYes Then Exit Sub

    End If

    resultCell.Formula = "=SUM(" & _
                         r.Address(False, False) & ")"

    resultCell.Font.Bold = True

    MsgBox "SUM RESULT" & vbCrLf & vbCrLf & _
           "Range: " & r.Address(False, False) & vbCrLf & _
           "Sum: " & Format$(CDbl(resultValue), "#,##0.00") & vbCrLf & _
           "Result cell: " & _
           resultCell.Address(False, False), _
           vbInformation, "Sum"

    Exit Sub

ErrorHandler:

    MsgBox "Calculation error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 8. CREATE 3D COLUMN CHART
' ======================================================

Public Sub Diagramma()

    Dim r As Range
    Dim co As ChartObject
    Dim ch As Chart

    If TypeName(Selection) <> "Range" Then Exit Sub

    Set r = Selection

    If r.Areas.Count <> 1 Or r.Rows.Count < 2 Then

        MsgBox "Select data for the chart!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    On Error GoTo ErrorHandler

    Set co = ActiveSheet.ChartObjects.Add( _
        Left:=50, _
        Top:=50, _
        Width:=450, _
        Height:=300)

    Set ch = co.Chart

    With ch

        .SetSourceData Source:=r
        .ChartType = xl3DColumnClustered
        .HasLegend = False

    End With

    ch.Location Where:=xlLocationAsNewSheet

    MsgBox "3D column chart created!" & vbCrLf & _
           "Legend removed." & vbCrLf & _
           "Chart moved to a separate sheet.", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    On Error Resume Next

    If Not co Is Nothing Then co.Delete

    On Error GoTo 0

    MsgBox "Chart creation error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 9. INDEPENDENT WORK 1
' FINAL REPORT
' ======================================================

Public Sub Itog()

    Dim r As Range
    Dim ws As Worksheet

    Dim firstRow As Long
    Dim firstCol As Long
    Dim lastRow As Long
    Dim lastCol As Long

    Dim totalRow As Long

    Dim sumRange As Range
    Dim sumCell As Range
    Dim titleRange As Range
    Dim totalLabelRange As Range

    Dim oldAlerts As Boolean

    If TypeName(Selection) <> "Range" Then Exit Sub

    Set r = Selection
    Set ws = r.Worksheet

    If r.Areas.Count <> 1 Then

        MsgBox "Select one continuous table!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    If r.Rows.Count < 2 Or r.Columns.Count < 2 Then

        MsgBox "The table must contain headers, data and at least two columns!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    firstRow = r.Row
    firstCol = r.Column

    lastRow = r.Row + r.Rows.Count - 1
    lastCol = r.Column + r.Columns.Count - 1

    totalRow = lastRow + 1

    If firstRow = 1 Then

        MsgBox "Leave one empty row above the table!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    If totalRow > ws.Rows.Count Then

        MsgBox "There is no space for the total row!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    oldAlerts = Application.DisplayAlerts

    On Error GoTo ErrorHandler

    ' 1. AutoFit columns

    r.Columns.AutoFit

    ' 2. Apply borders

    ApplyBorders r

    ' 3. Format table header

    With r.Rows(1)

        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(255, 255, 0)
        .Font.Bold = True

    End With

    ' 4. Merge and center the row above the table

    Set titleRange = ws.Range( _
        ws.Cells(firstRow - 1, firstCol), _
        ws.Cells(firstRow - 1, lastCol))

    Application.DisplayAlerts = False

    titleRange.UnMerge
    titleRange.Merge

    With titleRange

        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True

    End With

    ' 5. Set currency format for the last column

    Set sumRange = ws.Range( _
        ws.Cells(firstRow + 1, lastCol), _
        ws.Cells(lastRow, lastCol))

    sumRange.NumberFormat = RubleNumberFormat()

    ' 6. Calculate the total

    Set sumCell = ws.Cells(totalRow, lastCol)

    With sumCell

        .Formula = "=SUM(" & _
                   sumRange.Address(False, False) & ")"

        .Font.Bold = True
        .NumberFormat = RubleNumberFormat()

    End With

    ' 7. Merge cells before the total

    Set totalLabelRange = ws.Range( _
        ws.Cells(totalRow, firstCol), _
        ws.Cells(totalRow, lastCol - 1))

    totalLabelRange.UnMerge
    totalLabelRange.Merge

    With totalLabelRange

        .Value = ChrW(&H418) & ChrW(&H422) & _
                 ChrW(&H41E) & ChrW(&H413) & ChrW(&H41E)
        .Font.Bold = True
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter

    End With

    r.Columns.AutoFit

    Application.DisplayAlerts = oldAlerts

    MsgBox "FINAL REPORT COMPLETED!" & vbCrLf & vbCrLf & _
           "Table formatted." & vbCrLf & _
           "Header highlighted." & vbCrLf & _
           "Currency format applied." & vbCrLf & _
           "Total calculated." & vbCrLf & _
           "TOTAL row created.", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    Application.DisplayAlerts = oldAlerts

    MsgBox "Final report error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' 10. INDEPENDENT WORK 2
' CHART WITH GRIDLINES
' ======================================================

Public Sub Grafik()

    Dim r As Range
    Dim co As ChartObject
    Dim ch As Chart

    If TypeName(Selection) <> "Range" Then Exit Sub

    Set r = Selection

    If r.Areas.Count <> 1 Or r.Rows.Count < 2 Then

        MsgBox "Select one continuous data range!", _
               vbExclamation, "Error"

        Exit Sub

    End If

    On Error GoTo ErrorHandler

    Set co = ActiveSheet.ChartObjects.Add( _
        Left:=r.Left + r.Width + 20, _
        Top:=r.Top, _
        Width:=450, _
        Height:=300)

    Set ch = co.Chart

    With ch

        .SetSourceData Source:=r
        .ChartType = xlLine
        .HasLegend = False

        .HasTitle = True
        .ChartTitle.Text = "Function Graph"

        .Axes(xlCategory, xlPrimary).HasMajorGridlines = True
        .Axes(xlValue, xlPrimary).HasMajorGridlines = True

    End With

    MsgBox "GRAPH CREATED!" & vbCrLf & vbCrLf & _
           "Vertical gridlines enabled." & vbCrLf & _
           "Horizontal gridlines enabled." & vbCrLf & _
           "Legend removed.", _
           vbInformation, "Result"

    Exit Sub

ErrorHandler:

    On Error Resume Next

    If Not co Is Nothing Then co.Delete

    On Error GoTo 0

    MsgBox "Graph creation error:" & vbCrLf & _
           Err.Description, vbExclamation, "Error"

End Sub


' ======================================================
' END OF VBA MODULE
' ======================================================


