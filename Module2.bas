Attribute VB_Name = "Module2"

Option Explicit

' BUTTON MANAGER FOR EXCEL 2013
' Buttons are placed on the worksheets that match their tasks.

Private Const BUTTON_PREFIX As String = "VBA_BTN_"

Public Sub CreateButtons()
    Dim missing As String
    Dim created As Long

    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False

    RemoveAllManagedButtons

    created = created + AddButtonsForSheet(U(&H41F, &H440, &H430, &H43A, &H442, &H438, &H43A, &H430), _
        Array("Borders 1", "Borders 2", "Borders 3", "Merge and Center", _
              "Protect Sheet", "Unprotect Sheet", "Format Table", _
              "Number Series", "Calculate Sum"), _
        Array("Obramlenie1", "Obramlenie2", "Obramlenie3", "MergeAndCenter", _
              "ProtectSheet", "UnprotectSheet", "Oformlenie", "Ryad", "Summa"), missing)

    created = created + AddButtonsForSheet(U(&H414, &H438, &H430, &H433, &H440, &H430, &H43C, &H43C, &H430), _
        Array("Create Chart"), Array("Diagramma"), missing)

    created = created + AddButtonsForSheet(U(&H418, &H442, &H43E, &H433), _
        Array("Final Report"), Array("Itog"), missing)

    created = created + AddButtonsForSheet(U(&H413, &H440, &H430, &H444, &H438, &H43A), _
        Array("Grid Chart"), Array("Grafik"), missing)

    Application.ScreenUpdating = True

    Dim message As String
    message = "Buttons created: " & created & vbCrLf & vbCrLf & _
              "Practice: 9 buttons" & vbCrLf & _
              "Diagram: Create Chart" & vbCrLf & _
              "Final: Final Report" & vbCrLf & _
              "Graph: Grid Chart" & vbCrLf & _
              "Instruction: no buttons"

    If Len(missing) > 0 Then
        message = message & vbCrLf & vbCrLf & "Missing worksheets:" & vbCrLf & missing
        MsgBox message, vbExclamation, "Button Manager"
    Else
        MsgBox message, vbInformation, "Button Manager"
    End If
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Button creation error:" & vbCrLf & Err.Description, vbExclamation, "Button Manager"
End Sub

Private Function AddButtonsForSheet(ByVal sheetName As String, _
                                    ByVal captions As Variant, _
                                    ByVal macros As Variant, _
                                    ByRef missing As String) As Long
    Dim ws As Worksheet
    Dim i As Long

    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        missing = missing & sheetName & vbCrLf
        Exit Function
    End If

    For i = LBound(captions) To UBound(captions)
        AddMacroButton ws, "VBA_BTN_" & Format$(AddButtonsForSheet + i + 1, "000") & "_" & CStr(i + 1), _
                       CStr(captions(i)), CStr(macros(i)), i
        AddButtonsForSheet = AddButtonsForSheet + 1
    Next i
End Function

Private Sub AddMacroButton(ByVal ws As Worksheet, _
                           ByVal buttonName As String, _
                           ByVal caption As String, _
                           ByVal macroName As String, _
                           ByVal buttonIndex As Long)
    Dim btn As Shape
    Dim anchor As Range
    Dim buttonWidth As Double, buttonHeight As Double
    Dim horizontalGap As Double, verticalGap As Double
    Dim columnIndex As Long, rowIndex As Long

    buttonWidth = 145
    buttonHeight = 38
    horizontalGap = 12
    verticalGap = 10

    columnIndex = buttonIndex Mod 3
    rowIndex = buttonIndex \\ 3

    Set anchor = ws.Range("G2")
    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, _
        anchor.Left + columnIndex * (buttonWidth + horizontalGap), _
        anchor.Top + rowIndex * (buttonHeight + verticalGap), _
        buttonWidth, buttonHeight)

    With btn
        .Name = buttonName
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
        .Fill.ForeColor.RGB = RGB(31, 78, 121)
        .Line.ForeColor.RGB = RGB(21, 54, 91)
        .Line.Weight = 1.5
        .TextFrame.Characters.Text = caption
        With .TextFrame
            .HorizontalAlignment = xlHAlignCenter
            .VerticalAlignment = xlVAlignCenter
            With .Characters.Font
                .Name = "Arial"
                .Size = 10
                .Bold = True
                .Color = RGB(255, 255, 255)
            End With
        End With
        .Placement = xlFreeFloating
    End With
End Sub

Private Sub RemoveAllManagedButtons()
    Dim ws As Worksheet
    Dim i As Long

    For Each ws In ThisWorkbook.Worksheets
        For i = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(i).Name, Len(BUTTON_PREFIX)) = BUTTON_PREFIX Then
                ws.Shapes(i).Delete
            End If
        Next i
    Next ws
End Sub

Public Sub RemoveButtons()
    RemoveAllManagedButtons
    MsgBox "All generated buttons have been removed from the workbook.", _
           vbInformation, "Button Manager"
End Sub

Private Function U(ParamArray codes() As Variant) As String
    Dim i As Long
    For i = LBound(codes) To UBound(codes)
        U = U & ChrW(CLng(codes(i)))
    Next i
End Function
