Attribute VB_Name = "FileUtils"
Public Function GetWorkbook(wbFullName As String) As Workbook
    Dim wb As Workbook
    On Error Resume Next
    For Each wb In Application.Workbooks
        If wb.FullName = wbFullName Then
            Set GetWorkbook = wb
            Exit Function
        End If
    Next wb
    On Error GoTo 0
    Set GetWorkbook = Nothing
End Function

Public Sub SelectGPRFile()
    Dim fd As FileDialog
    Dim FilePath As String

    ' Open File Dialog to select GPR file
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .Title = "Select GPR File"
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm", 1
        .AllowMultiSelect = False
        
        If .Show = -1 Then
            FilePath = .SelectedItems(1)
            Sheets("AUTOFILL").Range("C2").Value = FilePath ' Store file path
        End If
    End With
    
    Set fd = Nothing
End Sub
