Attribute VB_Name = "JobProcessing"
Public Sub ProcessData()
    Set asJobMap = CreateObject("Scripting.Dictionary")
    asJobMap.Add "ALCOHOL COMPLIANCE MONITOR", "P5"
    asJobMap.Add "BOX OFFICE", "P36"
    asJobMap.Add "USHER", "P18"
    asJobMap.Add "SUPERVISOR", "A27"
    asJobMap.Add "CREW LEADER - USHER", "A34"
    asJobMap.Add "MANAGER", "A10"
    asJobMap.Add "GENERAL MANAGER", "A5"
    asJobMap.Add "SENIOR MANAGER", "A5"
    asJobMap.Add "KITCHEN MANAGER", "A20"
    asJobMap.Add "USHER - PORTER", "P31"
    asJobMap.Add "COOK", Array("F28", "K28")
    asJobMap.Add "RUNNER", Array("F15", "K15")
    asJobMap.Add "F&B - MAIN", Array("F5", "K5")
    asJobMap.Add "USHER - GREETER", Array("P13", "P26")
    asJobMap.Add "BARTENDER", Array("F36", "K36")
    asJobMap.Add "F&B - MAIN BACKBAR", Array("F23", "K23")
    asJobMap.Add "HOT FOODS ASSEMBLER", Array("F11", "K11")
    asJobMap.Add "BOX OFFICE - GUEST SERVICES", Array("P13", "P36")
        
    Debug.Print "STARTUP..."
    
    Dim i As Integer
    
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    column = 0 'GPR column identifier
    
    isBoxGS = False
    isGM = False
    isSM = False
        
    checkExists "BOX OFFICE - GUEST SERVICES"
    checkExists "GENERAL MANAGER"
    
    RunWithoutClosers "GENERAL MANAGER"
    RunWithoutClosers "SENIOR MANAGER"
    RunWithoutClosers "ALCOHOL COMPLIANCE MONITOR"
    RunWithoutClosers "BOX OFFICE"
    RunWithoutClosers "USHER"
    RunWithoutClosers "SUPERVISOR"
    RunWithoutClosers "CREW LEADER - USHER"
    RunWithoutClosers "MANAGER"
    RunWithoutClosers "KITCHEN MANAGER"
    RunWithoutClosers "USHER - PORTER"
    
    RunWithClosers "COOK"
    RunWithClosers "RUNNER"
    RunWithClosers "F&B - MAIN"
    RunWithClosers "F&B - MAIN BACKBAR"
    RunWithClosers "HOT FOODS ASSEMBLER"
    
    RunRandom "USHER - GREETER"
    RunRandom "BARTENDER"
    
    If isBoxGS = True Then
        RunBoxGS "BOX OFFICE - GUEST SERVICES"
    End If
    
    MsgBox "Data successfully transferred to " & GPRsheet.Name, vbInformation, "Transfer Complete"
End Sub

Public Function checkExists(position As String)
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    column = 0
    
    For i = 0 To 100
        If gprCell.Value = position Then
            If position = "BOX OFFICE - GUEST SERVICES" Then
                isBoxGS = True
            ElseIf position = "GENERAL MANAGER" Then
                isGM = True
                asJobMap("SENIOR MANAGER") = "A6" 'moves SM down one cell if GM present
            End If
            Exit For
        End If
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
End Function
Public Function RunBoxGS(position As String)
    Dim startColumn As Integer
    Dim startPos As Range
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start
    Dim Count As Integer
    column = 0

    For i = 0 To 100
        If gprCell.Value = position Then
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty False 'check if column has ended
            Set startPos = gprCell
            startColumn = column
            Exit For
        End If
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
    
    If i > 99 Then
        Exit Function
    End If
    
    For i = 0 To 10
        If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
            If gprCell.Font.Bold = True And gprCell.Value = position Then
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty True 'check if column has ended
            Else
                If gprCell.Font.Bold = True And gprCell.Value <> position Then
                    Exit For
                End If
            End If
        End If
        Count = Count + 1
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
    
    Set gprCell = startPos
    column = startColumn
    
    If Count = 1 Then
        Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start
        StampToAs
        CheckEmpty False 'check if column has ended
        Set gprCell = startPos
        column = startColumn
        Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start
        StampToAs
    ElseIf Count = 2 Then
        Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start
        StampToAs
        CheckEmpty False 'check if column has ended
        StampToAs
        
        Set gprCell = startPos
        column = startColumn
        
        Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start
        StampToAs
        CheckEmpty False 'check if column has ended
        StampToAs
    Else
        Debug.Print "ERROR - Box GS count invalid."
    End If
End Function
Public Function RunWithoutClosers(position As String)
    Dim Count As Integer
    Dim startColumn As Integer
    Dim startPos As Range
    
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    
    Debug.Print position
    
    Set asCell = ASsheet.Range(asJobMap(position)) 'assignment sheet cell start
    
    column = 0
    Count = 0

    For i = 0 To 100
        If gprCell.Value = position Then
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty False 'check if column has ended
            Set startPos = gprCell
            startColumn = column
            Exit For
        End If
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
    
    If i > 99 Then
        Exit Function
    End If
    
    If position = "BOX OFFICE" Then
        For i = 0 To 10
            If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
                If gprCell.Font.Bold = True And gprCell.Value = position Then
                    Set gprCell = gprCell.Offset(1, 0)
                    CheckEmpty True 'check if column has ended
                Else
                    If gprCell.Font.Bold = True And gprCell.Value <> position Then
                        Exit For
                    End If
                End If
            End If
            Count = Count + 1
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty True 'check if column has ended
        Next i
        
        Set gprCell = startPos
        column = startColumn
    End If
    
    For i = 0 To 100
        If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
            If gprCell.Font.Bold = True And gprCell.Value = position Then
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty True 'check if column has ended
            End If
        Else
            If Count = 1 Then
                shiftTime = CInt(Left(gprCell.Offset(0, 1).Value, 2))
                dayPart = Mid(gprCell.Offset(0, 1).Value, 7, 2)
                If shiftTime > 3 And limit = False And dayPart = "PM" Then
                    StampToAs "TBD"
                    CheckEmpty False 'check if column has ended
                    Set gprCell = gprCell.Offset(-1, 0)
                    StampToAs
                Else
                    StampToAs
                End If
            Else
                StampToAs
            End If
        End If
        CheckEmpty True 'check if column has ended
    Next i
End Function
Public Function RunWithClosers(position As String)
    Dim shiftTime As Integer
    Dim dayPart As String
    Dim limit As Boolean
    Dim Count As Integer
    Dim startColumn As Integer
    Dim startPos As Range
    
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start OPENERS
    column = 0
    limit = False
    Count = 0
    
    For i = 0 To 100
        If gprCell.Value = position Then
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty False 'check if column has ended
            Set startPos = gprCell
            startColumn = column
            Exit For
        End If
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
    
    If i > 99 Then
        Exit Function
    End If
    
    If position = "HOT FOODS ASSEMBLER" Or position = "F&B - MAIN BACKBAR" Then
        For i = 0 To 10
            If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
                If gprCell.Font.Bold = True And gprCell.Value = position Then
                    Set gprCell = gprCell.Offset(1, 0)
                    CheckEmpty True 'check if column has ended
                Else
                    If gprCell.Font.Bold = True And gprCell.Value <> position Then
                        Exit For
                    End If
                End If
            End If
            Count = Count + 1
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty True 'check if column has ended
        Next i
        
        Set gprCell = startPos
        column = startColumn
    End If
    
    For i = 0 To 100
        If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
            If gprCell.Font.Bold = True And gprCell.Value = position Then
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty True 'check if column has ended
            Else
                Exit For
            End If
        Else
            If Count = 1 Then
                shiftTime = CInt(Left(gprCell.Offset(0, 1).Value, 2))
                dayPart = Mid(gprCell.Offset(0, 1).Value, 7, 2)
                If shiftTime > 3 And limit = False And dayPart = "PM" And shiftTime <> 12 Then
                    StampToAs "TBD"
                    CheckEmpty False 'check if column has ended
                    Set gprCell = gprCell.Offset(-1, 0)
                    Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start CLOSERS
                    StampToAs
                Else
                    StampToAs
                    CheckEmpty False 'check if column has ended
                    Set gprCell = gprCell.Offset(-1, 0)
                    Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start CLOSERS
                    StampToAs "TBD"
                End If
            Else
                shiftTime = CInt(Left(gprCell.Offset(0, 1).Value, 2))
                dayPart = Mid(gprCell.Offset(0, 1).Value, 7, 2)
                If shiftTime > 3 And limit = False And dayPart = "PM" And shiftTime <> 12 Then
                    Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start CLOSERS
                    limit = True
                End If
                
                StampToAs
            End If
        End If
        CheckEmpty True 'check if column has ended
    Next i
End Function
Public Function RunRandom(position As String)
    Dim randPick As Integer
    Dim startPos As Range
    Dim startColumn As Integer
    Dim Count As Integer
    Dim shiftTime As Integer
    Dim dayPart As String
    
    Set gprCell = GPRsheet.Range("B12") 'game plan cell start
    column = 0
    Count = 0
    
    If position = "USHER - GREETER" And isBoxGS = True Then
        randPick = 0
    Else
        randPick = Int(Rnd * 2)
    End If

    For i = 0 To 100
        If gprCell.Value = position Then
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty False 'check if column has ended
            Set startPos = gprCell
            startColumn = column
            Exit For
        End If
        Set gprCell = gprCell.Offset(1, 0)
        CheckEmpty True 'check if column has ended
    Next i
    
    If i > 99 Then
        Exit Function
    End If
    
    If position = "BARTENDER" Or position = "USHER - GREETER" Then
        For i = 0 To 10
            If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
                If gprCell.Font.Bold = True And gprCell.Value = position Then
                    Set gprCell = gprCell.Offset(1, 0)
                    CheckEmpty True 'check if column has ended
                Else
                    If gprCell.Font.Bold = True And gprCell.Value <> position Then
                        Exit For
                    End If
                End If
            End If
            Count = Count + 1
            Set gprCell = gprCell.Offset(1, 0)
            CheckEmpty True 'check if column has ended
        Next i
        
        Set gprCell = startPos
        column = startColumn
    End If
    
    For i = 0 To 100
        If gprCell.Font.Bold = True Or IsEmpty(gprCell.Value) Then
            If gprCell.Font.Bold = True And gprCell.Value = position Then
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty True 'check if column has ended
            Else
                Exit For
            End If
        Else
            If Count = 2 Then
                If position = "BARTENDER" Or position = "USHER - GREETER" Then
                    Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start TRAD/MINIMAC
                    StampToAs
                    CheckEmpty False 'check if column has ended
                    StampToAs
                    
                    Set gprCell = startPos
                    column = startColumn
                    
                    Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start DI/MACG
                    StampToAs
                    CheckEmpty False 'check if column has ended
                    StampToAs
                End If
                Exit Function
            End If
            
            If randPick = 1 Then
                Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start TRAD/MINIMAC
                StampToAs
                CheckEmpty False 'check if column has ended
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty False 'check if column has ended
                StampToAs
            Else
                Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start DI/MACG
                StampToAs
                CheckEmpty False 'check if column has ended
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty False 'check if column has ended
                StampToAs
            End If
            
            Set gprCell = startPos
            column = startColumn
            
            If randPick = 1 Then
                Set asCell = ASsheet.Range(asJobMap(position)(1)) 'assignment sheet cell start DI/MACG
                Set gprCell = gprCell.Offset(1, 0)
                CheckEmpty False 'check if column has ended
                
                If Count = 3 Then
                    shiftTime = CInt(Left(gprCell.Offset(0, 1).Value, 2))
                    dayPart = Mid(gprCell.Offset(0, 1).Value, 7, 2)
                    
                    If shiftTime > 3 And dayPart = "PM" And shiftTime <> 12 Then
                        Set gprCell = startPos
                        column = startColumn
                        
                        If position = "USHER - GREETER" Then
                            StampToAs "TBD"
                            CheckEmpty False 'check if column has ended
                            StampToAs
                            Set gprCell = gprCell.Offset(1, 0)
                        Else
                            StampToAs
                            CheckEmpty False 'check if column has ended
                            StampToAs
                            Set gprCell = gprCell.Offset(1, 0)
                        End If
                    Else
                        If position = "USHER - GREETER" Then
                            StampToAs "TBD"
                            CheckEmpty False 'check if column has ended
                            StampToAs
                        Else
                            StampToAs
                            CheckEmpty False 'check if column has ended
                            StampToAs
                        End If
                    End If
                Else
                    StampToAs
                    CheckEmpty False 'check if column has ended
                    Set gprCell = gprCell.Offset(1, 0)
                    CheckEmpty False 'check if column has ended
                    StampToAs
                End If
            Else
                Set asCell = ASsheet.Range(asJobMap(position)(0)) 'assignment sheet cell start TRAD/MINIMAC
                Set gprCell = gprCell.Offset(1, 0)
                
                If Count = 3 Then
                    shiftTime = CInt(Left(gprCell.Offset(0, 1).Value, 2))
                    dayPart = Mid(gprCell.Offset(0, 1).Value, 7, 2)
                    
                    If shiftTime > 3 And dayPart = "PM" And shiftTime <> 12 Then
                        Set gprCell = startPos
                        column = startColumn
                        
                        If position = "USHER - GREETER" Then
                            StampToAs "TBD"
                            CheckEmpty False 'check if column has ended
                            StampToAs
                            Set gprCell = gprCell.Offset(1, 0)
                        Else
                            StampToAs
                            CheckEmpty False 'check if column has ended
                            StampToAs
                            Set gprCell = gprCell.Offset(1, 0)
                        End If
                    Else
                        If position = "USHER - GREETER" Then
                            StampToAs "TBD"
                            CheckEmpty False 'check if column has ended
                            StampToAs
                        Else
                            StampToAs
                            CheckEmpty False 'check if column has ended
                            StampToAs
                        End If
                    End If
                Else
                    StampToAs
                    CheckEmpty False 'check if column has ended
                    Set gprCell = gprCell.Offset(1, 0)
                    CheckEmpty False 'check if column has ended
                    StampToAs
                End If
            End If
        End If
        CheckEmpty True 'check if column has ended
    Next i
End Function


