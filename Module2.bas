Attribute VB_Name = "Module2"

Option Explicit

' ======================================================
' BUTTON MANAGER
' Microsoft Excel 2013
'
' Creates 12 buttons on the active worksheet.
' Each button is connected to an existing macro.
'
' MAIN PROCEDURE: CreateButtons
' ======================================================

Public Sub CreateButtons()

    Dim ws As Worksheet
    Dim i As Long

    Dim buttonNames As Variant
    Dim buttonCaptions As Variant
    Dim macroNames As Variant

    Set ws = ActiveSheet

    buttonNames = Array( _
        "VBA_BTN_01", _
        "VBA_BTN_02", _
        "VBA_BTN_03", _
        "VBA_BTN_04", _
        "VBA_BTN_05", _
        "VBA_BTN_06", _
        "VBA_BTN_07", _
        "VBA_BTN_08", _
        "VBA_BTN_09", _
        "VBA_BTN_10", _
        "VBA_BTN_11", _
        "VBA_BTN_12")

    buttonCaptions = Array( _
        "Borders 1", _
        "Borders 2", _
        "Borders 3", _
        "Merge and Center", _
        "Protect Sheet", _
        "Unprotect Sheet", _
        "Format Table", _
        "Number Series", _
        "Calculate Sum", _
        "Create Chart", _
        "Final Report", _
        "Grid Chart")

    macroNames = Array( _
        "Obramlenie1", _
        "Obramlenie2", _
        "Obramlenie3", _
        "MergeAndCenter", _
        "ProtectSheet", _
        "UnprotectSheet", _
        "Oformlenie", _
        "Ryad", _
        "Summa", _
        "Diagramma", _
        "Itog", _
        "Grafik")

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False

    ' Remove previously generated buttons

    For i = ws.Shapes.Count To 1 Step -1

        If Left$(ws.Shapes(i).Name, 8) = "VBA_BTN_" Then
            ws.Shapes(i).Delete
        End If

    Next i

    ' Create all 12 buttons

    For i = 0 To 11

        AddMacroButton _
            ws, _
            CStr(buttonNames(i)), _
            CStr(buttonCaptions(i)), _
            CStr(macroNames(i)), _
            i

    Next i

    Application.ScreenUpdating = True

    MsgBox "12 buttons created successfully!" & vbCrLf & _
           "Worksheet: " & ws.Name, _
           vbInformation, "Button Manager"

    Exit Sub

ErrorHandler:

    Application.ScreenUpdating = True

    MsgBox "Button creation error:" & vbCrLf & _
           Err.Description, _
           vbExclamation, "Error"

End Sub


' ======================================================
' CREATE ONE BUTTON
' ======================================================

Private Sub AddMacroButton( _
    ByVal ws As Worksheet, _
    ByVal buttonName As String, _
    ByVal caption As String, _
    ByVal macroName As String, _
    ByVal buttonIndex As Long)

    Dim btn As Shape

    Dim startCell As Range

    Dim buttonWidth As Double
    Dim buttonHeight As Double
    Dim horizontalGap As Double
    Dim verticalGap As Double

    Dim columnIndex As Long
    Dim rowIndex As Long

    buttonWidth = 145
    buttonHeight = 38

    horizontalGap = 12
    verticalGap = 10

    columnIndex = buttonIndex Mod 3
    rowIndex = buttonIndex \ 3

    Set startCell = ws.Range("G2")

    Set btn = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        startCell.Left + columnIndex * (buttonWidth + horizontalGap), _
        startCell.Top + rowIndex * (buttonHeight + verticalGap), _
        buttonWidth, _
        buttonHeight)

    With btn

        .Name = buttonName

        .OnAction = "'" & _
                    Replace(ThisWorkbook.Name, "'", "''") & _
                    "'!" & macroName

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


' ======================================================
' REMOVE GENERATED BUTTONS
' ======================================================

Public Sub RemoveButtons()

    Dim ws As Worksheet
    Dim i As Long
    Dim removedCount As Long

    Set ws = ActiveSheet

    removedCount = 0

    For i = ws.Shapes.Count To 1 Step -1

        If Left$(ws.Shapes(i).Name, 8) = "VBA_BTN_" Then

            ws.Shapes(i).Delete

            removedCount = removedCount + 1

        End If

    Next i

    MsgBox "Removed buttons: " & removedCount, _
           vbInformation, "Button Manager"

End Sub


' ======================================================
' END OF BUTTON MANAGER
' ======================================================


