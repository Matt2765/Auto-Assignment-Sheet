Attribute VB_Name = "Startup"
Public Sub RunReport()
    Dim GPRFile As String, SelectedDay As String
    Dim AssignWorkbookName As Workbook
    Dim MasterFileName As String
    
    ' Define the master file name
    MasterFileName = "Auto Assignment Sheet MASTER.xlsm" ' Replace with the actual name of your master file
    
    ' Get the currently active workbook (the one the user is running the code from)
    Set ASbook = ThisWorkbook
    Debug.Print "ASbook: ", ThisWorkbook.Name

    ' Check if the user is trying to run the code on the master file
    If ASbook.Name = MasterFileName Then
        MsgBox "Please make a copy of the master file and re-name it before running the report.", vbExclamation, "Copy Required"
        Exit Sub
    End If
    
    ' Get GPR File Path
    GPRFile = Sheets("AUTOFILL").Range("C2").Value
    If GPRFile = "" Then
        MsgBox "Please select a GPR file first.", vbExclamation, "Missing File"
        Exit Sub
    End If

    ' Get Selected Day
    SelectedDay = Sheets("AUTOFILL").Range("C4").Value
    If SelectedDay = "" Then
        MsgBox "Please select a day of the week.", vbExclamation, "Missing Day"
        Exit Sub
    End If
    
    ' Open GPR File
    Set GPRbook = GetWorkbook(GPRFile)

    If GPRbook Is Nothing Then
        On Error Resume Next
        Set GPRbook = Workbooks.Open(GPRFile)
        On Error GoTo 0
    End If
    
    If GPRbook Is Nothing Then
        MsgBox "Failed to open or detect the GPR file. Check the file path.", vbCritical, "Error"
        Exit Sub
    End If
    
    ' Assume data is in the first sheet of GPR file
    Set GPRsheet = GPRbook.Sheets(1)
    
    ' Check if "Auto Assignment Sheet.xlsm" is already open
    On Error Resume Next
    Set ASbook = ThisWorkbook
    On Error GoTo 0

    ' If not open, try to open it
    If ASbook Is Nothing Then
        On Error Resume Next
        Set ASbook = Workbooks.Open(ThisWorkbook.Path & "\" & AssignWorkbookName) ' Modify path if needed
        On Error GoTo 0
    End If

    ' If workbook still not found, stop execution
    If ASbook Is Nothing Then
        MsgBox "Could not find or open 'Auto Assignment Sheet.xlsm'.", vbCritical, "Error"
        ASbook.Close False
        Exit Sub
    End If
    
    ' Find the sheet that matches the selected day
    On Error Resume Next
    Set ASsheet = ASbook.Sheets(SelectedDay)
    On Error GoTo 0

    ' Check if the sheet exists
    If ASsheet Is Nothing Then
        MsgBox "Sheet for " & SelectedDay & " does not exist in 'Auto Assignment Sheet.xlsm'!", vbCritical, "Error"
        ASbook.Close False
        Exit Sub
    End If

    ' Call your custom data processing function
    ProcessData
    
    ' Close GPR file without saving
    GPRbook.Close False
    
    ' Save assignment workbook after changes
    ASbook.Save
    
    MsgBox "Report successfully updated for " & SelectedDay, vbInformation, "Success"
End Sub
