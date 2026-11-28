Attribute VB_Name = "Module3"

Option Explicit

Public Sub ExportAllVBA()

    Dim project As Object
    Dim component As Object
    Dim exportFolder As String
    Dim fileName As String
    Dim extension As String
    Dim exported As Long

    On Error GoTo ErrorHandler

    If ThisWorkbook.Path = "" Then
        MsgBox "Save the workbook first.", vbExclamation
        Exit Sub
    End If

    exportFolder = ThisWorkbook.Path & "\VBA_Export"

    If Dir(exportFolder, vbDirectory) = "" Then
        MkDir exportFolder
    End If

    Set project = ThisWorkbook.VBProject

    For Each component In project.VBComponents

        Select Case component.Type
            Case 1
                extension = ".bas"
            Case 2
                extension = ".cls"
            Case 3
                extension = ".frm"
            Case 100
                extension = ".cls"
            Case Else
                extension = ".txt"
        End Select

        fileName = exportFolder & "\" & _
                   component.Name & extension

        If Dir(fileName) <> "" Then Kill fileName

        component.Export fileName
        exported = exported + 1

    Next component

    MsgBox "Export completed!" & vbCrLf & _
           "Components: " & exported & vbCrLf & _
           "Folder: " & exportFolder, _
           vbInformation, "VBA Export"

    Exit Sub

ErrorHandler:
    MsgBox "Export error:" & vbCrLf & _
           Err.Description, vbCritical, "VBA Export"

End Sub


