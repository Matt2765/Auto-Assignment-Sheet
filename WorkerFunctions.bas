Attribute VB_Name = "WorkerFunctions"
Public Function StampToAs(Optional tbd As String)
    Dim spacePos As Integer
    Dim firstName As String
    
    spacePos = InStr(1, gprCell.Value, " ")
    If spacePos > 0 Then
        firstName = Left(gprCell.Value, spacePos - 1) ' Get the first name (before the space)
    Else
        firstName = gprCell.Value ' If no space, the whole name is the first name
    End If
    
    If tbd = "TBD" Then
        asCell.Value = "TBD"
    Else
        asCell.Value = firstName 'paste name
    End If
    
    Debug.Print asCell.Value
    Debug.Print asCell.Address(False, False)
            
    Set gprCell = gprCell.Offset(0, 1) 'move reader 1 right on GPR
    Set asCell = asCell.Offset(0, 3) 'move stamp 3 right on GP
    
    If tbd = "TBD" Then
        asCell.Value = "TBD"
    Else
        asCell.Value = gprCell.Value 'paste shift time
    End If

    Debug.Print asCell.Value
    Debug.Print asCell.Address(False, False)
            
    Set gprCell = gprCell.Offset(1, -1) 'resetting pointers
    Set asCell = asCell.Offset(0, -3)
    Set asCell = asCell.Offset(1, 0)
End Function
Public Function CheckEmpty(acknowledgeCategory As Boolean)
    Dim column1address As String
    Dim column2address As String
    Dim oldgprCell As String
    
    If acknowledgeCategory = True Then
        column1address = "G13"
        column2address = "L13"
        oldgprCell = gprCell.Address
        Set gprCell = GPRsheet.Range(column1address)
        
        If IsEmpty(gprCell) Then
            column1address = "I13"
            column2address = "O13"
        End If
        
        Set gprCell = GPRsheet.Range(oldgprCell)
    Else
        column1address = "G14"
        column2address = "L14"
        oldgprCell = gprCell.Address
        Set gprCell = GPRsheet.Range(column1address)
        
        If IsEmpty(gprCell) Then
            column1address = "I13"
            column2address = "O13"
        End If
        
        Set gprCell = GPRsheet.Range(oldgprCell)
    End If
    
    If gprCell.Value = "" Then
        Debug.Print "End of column, moving to next"
        If column = 0 Then
            Set gprCell = GPRsheet.Range(column1address)
            column = column + 1
        ElseIf column = 1 Then
            Set gprCell = GPRsheet.Range(column2address)
            column = column + 1
        End If
    End If
    
End Function
