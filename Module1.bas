Attribute VB_Name = "Module1"
Sub Create_Floor_Plan_Main()
    Debug.Print "********************NEW RUN*************************"
    
    ' Declare section arrays holding seating layout seat coordinates (row, col)
    Dim Section108 As Variant, Section109 As Variant, Section110 As Variant
    Dim Section111 As Variant, Section112 As Variant, SectionA As Variant, SectionB As Variant
    
    ' Initialize sections by scanning cells with full borders in specified ranges
    Section108 = BuildSeatList("C", 6, "T", 29)
    Section109 = BuildSeatList("W", 7, "AL", 24)
    Section110 = BuildSeatList("AO", 7, "BC", 24)
    Section111 = BuildSeatList("BF", 7, "BU", 24)
    Section112 = BuildSeatList("BX", 6, "CN", 24)
    SectionA = BuildSeatList("AB", 28, "AS", 58)
    SectionB = BuildSeatList("AY", 28, "BP", 57)
    
    Dim SeatInfo As Variant
    SeatInfo = Load_Seat_Information()
    
    Dim sectionMap As Object
    Set sectionMap = CreateObject("Scripting.Dictionary")
    
    sectionMap.Add "Section108", Section108
    sectionMap.Add "Section109", Section109
    sectionMap.Add "Section110", Section110
    sectionMap.Add "Section111", Section111
    sectionMap.Add "Section112", Section112
    sectionMap.Add "SectionA", SectionA
    sectionMap.Add "SectionB", SectionB
    
    Dim sectionList As Variant
    sectionList = ReadSectionOrder()
    
    Dim usedSeats As Object
    Set usedSeats = CreateObject("Scripting.Dictionary")
    
    Dim Key As Variant
    For Each Key In sectionMap.Keys
        usedSeats(Key) = 0
    Next Key
    
    ' Define which sections get the multiplier
    Dim multiplierSections As Object
    Set multiplierSections = CreateObject("Scripting.Dictionary")
    multiplierSections.Add "Section109", True
    multiplierSections.Add "Section110", True
    multiplierSections.Add "Section111", True

    Dim i As Long, sectionName As String, seatCount As Long
    Dim startSeat As Long, endSeat As Long
    Dim currentSectionIndex As Long
    Dim rgbColor As Long
    Dim multiplierApplied As Boolean

    For i = 1 To UBound(SeatInfo, 2)
        sectionName = SeatInfo(3, i)
        seatCount = SeatInfo(4, i)
        rgbColor = SeatInfo(2, i)

        If seatCount = 0 Then GoTo NextCollege

        ' Apply multiplier once if starting section is 109,110,111
        If IsMultiplierSection(sectionName, multiplierSections) Then
            seatCount = Application.WorksheetFunction.Ceiling(seatCount * 1.3, 1) ' Round up
            multiplierApplied = True
        Else
            multiplierApplied = False
        End If

RetrySection:
        If Not sectionMap.Exists(sectionName) Then
            Debug.Print "Unknown section: " & sectionName
            GoTo NextCollege
        End If

        Dim secSeats As Variant
        secSeats = sectionMap(sectionName)

        Dim totalInSection As Long
        totalInSection = UBound(secSeats, 2)

        Dim alreadyUsed As Long
        alreadyUsed = usedSeats(sectionName)

        If alreadyUsed + seatCount <= totalInSection Then
            startSeat = alreadyUsed + 1
            endSeat = alreadyUsed + seatCount
            Highlight_Section_Cells secSeats, startSeat, endSeat, rgbColor
            usedSeats(sectionName) = alreadyUsed + seatCount
            seatCount = 0
        Else
            Dim seatsLeft As Long
            seatsLeft = totalInSection - alreadyUsed
            If seatsLeft > 0 Then
                startSeat = alreadyUsed + 1
                endSeat = totalInSection
                Highlight_Section_Cells secSeats, startSeat, endSeat, rgbColor
                usedSeats(sectionName) = totalInSection
                seatCount = seatCount - seatsLeft
            End If

            currentSectionIndex = GetSectionIndex(sectionName, sectionList)
            If currentSectionIndex = -1 Then
                MsgBox "Section '" & sectionName & "' not found in section order.", vbCritical
                Exit For
            End If

            currentSectionIndex = currentSectionIndex + 1 ' move to next section
            If currentSectionIndex > UBound(sectionList) Then
                MsgBox "Ran out of sections for seat overflow.", vbCritical
                Exit For
            End If

            Dim nextSectionName As String
            nextSectionName = sectionList(currentSectionIndex)

            ' Handle multiplier logic for overflow
            If IsMultiplierSection(sectionName, multiplierSections) Then
                If IsMultiplierSection(nextSectionName, multiplierSections) Then
                    ' Still within multiplier sections, multiplier stays applied (do not multiply again)
                    ' seatCount remains as is
                Else
                    ' Overflow outside multiplier sections, remove multiplier
                    If multiplierApplied Then
                        seatCount = Application.WorksheetFunction.Floor(seatCount / 1.3, 1)
                        multiplierApplied = False
                    End If
                End If
            Else
                ' If coming from outside multiplier sections, ensure multiplier is not applied
                multiplierApplied = False
            End If

            sectionName = nextSectionName
            GoTo RetrySection
        End If

NextCollege:
        If sectionMap.Exists(sectionName) Then
            usedSeats(sectionName) = usedSeats(sectionName) + SeatsUntilNextRow(sectionMap(sectionName), endSeat)
        End If
    Next i

Display_Used_Seats sectionMap, usedSeats

    Debug.Print "********************END RUN*************************"
End Sub





Function BuildSeatList(SColStart As String, RowStart As Long, SColEnd As String, RowEnd As Long) As Variant
    Dim ColStart As Long, ColEnd As Long
    Dim i As Long, j As Long
    Dim seats() As Variant
    Dim seatCount As Long
    
    ColStart = LettersToNumber(SColStart)
    ColEnd = LettersToNumber(SColEnd)
    
    seatCount = 0
    ReDim seats(1 To 2, 1 To 1) ' 2 rows: 1=row, 2=col; columns grow
    
    For i = RowEnd To RowStart Step -1 ' ? Bottom to top
        For j = ColStart To ColEnd     ' ? Left to right
            If HasBorders(Cells(i, j)) Then
                seatCount = seatCount + 1
                If seatCount > UBound(seats, 2) Then ReDim Preserve seats(1 To 2, 1 To seatCount)
                seats(1, seatCount) = i ' row
                seats(2, seatCount) = j ' col
                Cells(i, j).Interior.Color = RGB(255, 255, 255) ' Clear to white
            End If
        Next j
    Next i
    
    BuildSeatList = seats
End Function



' Colors cells in section between seat numbers StartSeatNum and EndSeatNum inclusive
Sub Highlight_Section_Cells(ByRef SectionSeats As Variant, StartSeatNum As Long, EndSeatNum As Long, rgbColor As Long)
    Dim seatNum As Long
    Dim rowNum As Long, colNum As Long
    
    If StartSeatNum < 1 Then StartSeatNum = 1
    If EndSeatNum > UBound(SectionSeats, 2) Then EndSeatNum = UBound(SectionSeats, 2)
    If EndSeatNum < StartSeatNum Then Exit Sub
    
    For seatNum = StartSeatNum To EndSeatNum
        rowNum = SectionSeats(1, seatNum)
        colNum = SectionSeats(2, seatNum)
        Cells(rowNum, colNum).Interior.Color = rgbColor
    Next seatNum
End Sub


' Converts column letters (e.g., "A", "BC") to a column number
Function LettersToNumber(s As String) As Long
    Dim val As Long
    Dim c1 As String, c2 As String
    Dim pos1 As Long, pos2 As Long
    
    s = UCase(Trim(s))
    
    If Len(s) = 0 Then
        LettersToNumber = 0
        Exit Function
    End If
    
    c1 = Mid(s, 1, 1)
    pos1 = Asc(c1) - Asc("A") + 1
    
    If Len(s) = 1 Then
        LettersToNumber = pos1
    ElseIf Len(s) = 2 Then
        c2 = Mid(s, 2, 1)
        pos2 = Asc(c2) - Asc("A") + 1
        LettersToNumber = (pos1 * 26) + pos2
    Else
        LettersToNumber = -1 ' Not supported
    End If
End Function


' Returns True if all 4 edges of the cell have borders; False otherwise
Function HasBorders(rng As Range) As Boolean
    Dim borderNames As Variant
    Dim B As Variant
    
    borderNames = Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom)
    
    For Each B In borderNames
        If rng.Borders(B).LineStyle = xlNone Then
            HasBorders = False
            Exit Function
        End If
    Next B
    
    HasBorders = True
End Function


' Loads seating information by combining college colors, sizes, and section assignments
Function Load_Seat_Information() As Variant
    Dim CollegeColors As Variant, CollegeSizes As Variant, rawOrder As Variant
    Dim finalOrder As Variant
    Dim i As Long, j As Long
    Dim currentCols As Long
    
    CollegeColors = ReadCollegeColors()
    CollegeSizes = Get_College_Size()
    rawOrder = Get_College_Order()
    
    currentCols = UBound(rawOrder, 2)
    ReDim finalOrder(1 To 4, 1 To currentCols)
    
    ' Copy college names and section names
    For i = 1 To currentCols
        finalOrder(1, i) = rawOrder(2, i) ' College name
        finalOrder(3, i) = rawOrder(1, i) ' Section name
    Next i
    
    ' Map college names to color indices
    For i = 1 To currentCols
        For j = LBound(CollegeColors, 1) To UBound(CollegeColors, 1)
            If finalOrder(1, i) = CollegeColors(j, 1) Then
                finalOrder(2, i) = CollegeColors(j, 2)
                Exit For
            End If
        Next j
    Next i
    
    ' Map college names to sizes
    For i = 1 To currentCols
        For j = LBound(CollegeSizes, 2) To UBound(CollegeSizes, 2)
            If finalOrder(1, i) = CollegeSizes(1, j) Then
                finalOrder(4, i) = CollegeSizes(2, j)
                Exit For
            End If
        Next j
    Next i
    
    ' Reorder sections according to list
    Dim sectionOrder As Variant
    sectionOrder = ReadSectionOrder()
    
    Dim newIndex As Long
    Dim reordered() As Variant
    ReDim reordered(1 To 4, 1 To currentCols)
    newIndex = 1
    
    ' Loop through each section in desired order
    For i = LBound(sectionOrder) To UBound(sectionOrder)
        Dim secName As String
        secName = sectionOrder(i)
        
        ' For each entry in original finalOrder, keep those matching this section (in order)
        For j = 1 To currentCols
            If finalOrder(3, j) = secName Then
                reordered(1, newIndex) = finalOrder(1, j) ' College name
                reordered(2, newIndex) = finalOrder(2, j) ' Color
                reordered(3, newIndex) = finalOrder(3, j) ' Section name
                reordered(4, newIndex) = finalOrder(4, j) ' Size
                newIndex = newIndex + 1
            End If
        Next j
    Next i
    
    finalOrder = reordered
    
    Dim location As Variant
    Dim y As Integer, z As Integer
    location = FindWord("COLLEGE ORDER")
    y = location(1)
    z = location(2)
    
    DisplayCollegeInfo finalOrder, y, z
    
    ' Debug output of seating info
    For i = 1 To currentCols
        'Debug.Print finalOrder(1, i) & " | " & finalOrder(3, i) & " | " & finalOrder(4, i)
    Next i
    
    Load_Seat_Information = finalOrder
End Function


' Reads college sizes from the sheet based on "Student Tix" location
Function Get_College_Size() As Variant
    Dim R As Long, c As Long, i As Long
    Dim result(1 To 2, 1 To 21) As Variant
    Dim location As Variant
    
    location = FindWord("Student Tix")
    R = location(1)
    c = location(2)
    
    ' Placeholder for doctoral mapping
    'result(1, 1) = "Doctoral"
    'result(2, 1) = 0
    
    ' Read college sizes below "Seats"
    For i = 1 To 21
        result(1, i) = Cells(R + i, c - 3).Value
        result(2, i) = Cells(R + i, c - 2).Value
    Next i
    
    Get_College_Size = result
End Function


' Retrieves the order of colleges by sections for seat allocation
Function Get_College_Order() As Variant
    Dim desiredOrder As Variant
    Dim currentSize As Long
    Dim location As Variant
    
    location = FindWord("Colleges not included: ")
    currentSize = 0
    
    ReDim desiredOrder(1 To 2, 1 To 1)
    
    ' Append data from different section rows and columns
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "Section108", location(1) + 10, location(2) + 6)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "Section109", location(1) + 10, location(2) + 7)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "Section110", location(1) + 10, location(2) + 8)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "Section111", location(1) + 10, location(2) + 9)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "Section112", location(1) + 10, location(2) + 10)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "SectionA", location(1) + 21, location(2) + 7)
    currentSize = UBound(desiredOrder, 2)
    desiredOrder = AppendSectionData(desiredOrder, currentSize, "SectionB", location(1) + 21, location(2) + 9)
    
    Get_College_Order = desiredOrder
End Function


' Appends section data from a specified range in the sheet to an existing array
Function AppendSectionData(existingArray As Variant, currentSize As Long, _
                           sectionName As String, startRow As Long, col As Long) As Variant
    Const maxSize As Long = 10
    Dim newSize As Long
    Dim R As Long, i As Long
    Dim result() As Variant
    
    newSize = currentSize
    R = startRow
    
    If IsEmpty(existingArray) Then
        ReDim result(1 To 2, 1 To 1)
    Else
        result = existingArray
    End If
    
    ' Append non-empty values upwards from startRow
    For i = 1 To maxSize
        If Not IsEmpty(Cells(R, col).Value) Then
            newSize = newSize + 1
            ReDim Preserve result(1 To 2, 1 To newSize)
            result(1, newSize) = sectionName
            result(2, newSize) = Cells(R, col).Value
        End If
        R = R - 1
    Next i
    
    AppendSectionData = result
End Function


' Finds the row and column of a cell matching the search term
Function FindWord(searchTerm As String) As Variant
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    Dim foundCell As Range
    Set foundCell = ws.Cells.Find(What:=searchTerm, _
                                  LookIn:=xlValues, _
                                  LookAt:=xlWhole, _
                                  SearchOrder:=xlByRows, _
                                  SearchDirection:=xlNext, _
                                  MatchCase:=False)
    
    Dim output(1 To 2) As Long
    
    If Not foundCell Is Nothing Then
        output(1) = foundCell.Row
        output(2) = foundCell.Column
    Else
        MsgBox "The word '" & searchTerm & "' was not found. Defaulting to (1, 1).", vbExclamation
        output(1) = 1
        output(2) = 1
    End If
    
    FindWord = output
End Function

Function SeatsUntilNextRow(seatList As Variant, StartSeatNum As Long) As Long
    Dim currentRow As Long
    Dim i As Long
    Dim totalSeats As Long
    Dim count As Long
    
    totalSeats = UBound(seatList, 2)
    If StartSeatNum < 1 Or StartSeatNum > totalSeats Then
        SeatsUntilNextRow = 0
        Exit Function
    End If

    currentRow = seatList(1, StartSeatNum)
    count = 0
    
    For i = StartSeatNum To totalSeats
        If seatList(1, i) <> currentRow Then Exit For
        count = count + 1
    Next i
    
    SeatsUntilNextRow = count - 1
End Function


Function ReadCollegeColors() As Variant
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim location As Variant, rowCount As Long, startRow As Integer
    Dim output() As Variant, R As Long

    location = FindWord("College Colors")
    startRow = location(1) + 1
    rowCount = 21

    ReDim output(1 To rowCount, 1 To 2)
    For R = 1 To rowCount
        output(R, 1) = Cells(startRow + R - 1, location(2)).Value
        output(R, 2) = Cells(startRow + R - 1, location(2)).Interior.Color
    Next R

    ReadCollegeColors = output
End Function

Function ReadSectionOrder() As Variant
Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim location As Variant, rowCount As Long, startRow As Integer, sectionCount As Integer
    Dim output() As Variant, R As Long

    location = FindWord("Section Order")
    startRow = location(1) + 1
    sectionCount = 7

    ReDim output(1 To sectionCount)
    For R = 1 To sectionCount
        output(R) = "Section" & CStr(Cells(startRow + R - 1, location(2)).Value)
    Next R

    ReadSectionOrder = output
End Function


Function GetSectionIndex(sectionName As String, sectionList As Variant) As Long
    Dim i As Long
    For i = LBound(sectionList) To UBound(sectionList)
        If sectionList(i) = sectionName Then
            GetSectionIndex = i
            Exit Function
        End If
    Next i
    GetSectionIndex = -1 ' Not found
End Function

Function IsMultiplierSection(sectionName As String, multiplierSections As Object) As Boolean
    IsMultiplierSection = multiplierSections.Exists(sectionName)
End Function

Sub DisplayCollegeInfo(collegeOrder As Variant, startRow As Integer, startCol As Integer)
    Dim i As Long, j As Long
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim rowCount As Long
    rowCount = UBound(collegeOrder, 2) ' Use full range

    ' First pass: count real colleges
    Dim realCount As Long
    realCount = 0
    For i = 1 To rowCount
        If Trim(collegeOrder(1, i)) <> "OVERFLOW" And Trim(collegeOrder(1, i)) <> "EXCEPTIONS" Then
            realCount = realCount + 1
        End If
    Next i

    ' Initialize array to hold only real colleges
    Dim realColleges() As Variant
    ReDim realColleges(1 To 3, 1 To realCount)

    ' Second pass: copy only valid colleges
    j = 1
    For i = 1 To rowCount
        If Trim(collegeOrder(1, i)) <> "OVERFLOW" And Trim(collegeOrder(1, i)) <> "EXCEPTIONS" Then
            realColleges(1, j) = collegeOrder(1, i) ' name
            realColleges(2, j) = collegeOrder(2, i) ' color
            realColleges(3, j) = collegeOrder(4, i) ' size

            ' Debug print
            'Debug.Print "College " & j & ": Name=" & realColleges(1, j) & _
            '            ", Color=" & realColleges(2, j) & _
            '            ", Size=" & realColleges(3, j)

            j = j + 1
        End If
    Next
    
realCount = realCount - 1

    ' Clear first two columns (content + fill)
    With ws.Range(ws.Cells(startRow + 1, startCol), ws.Cells(startRow + realCount, startCol + 1))
        .ClearContents
        .Interior.ColorIndex = xlNone
        .HorizontalAlignment = xlLeft
    End With

    ' Clear size column (values only)
    For i = 1 To realCount
        ws.Cells(startRow + i, startCol + 7).Value = ""
    Next i

    ' Write college info
    For i = 1 To realCount
        ws.Cells(startRow + i, startCol).Interior.Color = realColleges(2, i)
        ws.Cells(startRow + i, startCol + 1).Value = realColleges(1, i)
        
        If UCase(Trim(realColleges(1, i))) = "DOCTORAL" Then
            ws.Cells(startRow + i, startCol + 7).Value = ws.Range("DD30").Value
        Else
            ws.Cells(startRow + i, startCol + 7).Value = realColleges(3, i)
        End If
    Next i

End Sub


Sub Display_Used_Seats(sectionMap As Object, usedSeats As Object)
    Dim sectionName As Variant
    Dim seats As Variant
    Dim rowNum As Long, colNum As Long
    Dim i As Long, coloredCount As Long, totalSeats As Long, remainingSeats As Long
    Dim topRow As Long, leftCol As Long
    Dim ws As Worksheet
    Set ws = ActiveSheet

    For Each sectionName In sectionMap.Keys
        seats = sectionMap(sectionName)
        If UBound(seats, 2) = 0 Then GoTo SkipSection

        coloredCount = 0
        totalSeats = UBound(seats, 2) ' Total seats in this section
        topRow = seats(1, 1)
        leftCol = seats(2, 1)

        ' Loop to find actual top-left coordinate of the section
        For i = 1 To totalSeats
            rowNum = seats(1, i)
            colNum = seats(2, i)

            If rowNum < topRow Then topRow = rowNum
            If colNum < leftCol Then leftCol = colNum

            ' Count only colored (non-white) cells
            If Cells(rowNum, colNum).Interior.Color <> RGB(255, 255, 255) Then
                coloredCount = coloredCount + 1
            End If
        Next i

        ' Calculate seats remaining
        'remainingSeats = totalSeats  - coloredCount
        remainingSeats = coloredCount

        ' Display 2 rows above the top row, at the leftmost column
        With ws.Cells(topRow - 2, leftCol)
            .Value = remainingSeats & " seats filled"
            .Font.Bold = True
            .HorizontalAlignment = xlLeft
        End With

SkipSection:
    Next sectionName
End Sub

