Sub ExtractInterfaceBlocks()
    Dim wsConfig As Worksheet
    Dim wsExtract As Worksheet
    Dim lastConfigRow As Long
    Dim lastIfaceRow As Long
    Dim outputRow As Long
    Dim i As Long, j As Long
    Dim ifaceNum As String
    Dim startRow As Long, endRow As Long
    Dim found As Boolean
    Dim cleanLine As String

    Set wsConfig = ThisWorkbook.Sheets("Config")
    Set wsExtract = ThisWorkbook.Sheets("Extract")

    ' Clear previous output (column D onward)
    wsExtract.Range("D2:Z10000").ClearContents

    lastConfigRow = wsConfig.Cells(wsConfig.Rows.Count, "A").End(xlUp).Row
    lastIfaceRow = wsExtract.Cells(wsExtract.Rows.Count, "A").End(xlUp).Row

    outputRow = 2

    If lastIfaceRow < 2 Then
        MsgBox "No interface numbers found in column A of the Extract sheet.", vbExclamation
        Exit Sub
    End If

    For i = 2 To lastIfaceRow
        ifaceNum = Trim(wsExtract.Cells(i, 1).Value)
        If ifaceNum = "" Then GoTo NextIface

        found = False
        startRow = 0
        endRow = 0

        ' Find the "interface EthernetX" line (also matches "Eth" abbreviation)
        For j = 1 To lastConfigRow
            cleanLine = Trim(wsConfig.Cells(j, 1).Value)
            If LCase(cleanLine) = LCase("interface Ethernet" & ifaceNum) _
               Or LCase(cleanLine) = LCase("interface Eth" & ifaceNum) Then
                startRow = j
                found = True
                Exit For
            End If
        Next j

        If found Then
            ' Find the next "interface " line after startRow
            endRow = lastConfigRow
            For j = startRow + 1 To lastConfigRow
                cleanLine = Trim(wsConfig.Cells(j, 1).Value)
                If LCase(Left(cleanLine, 10)) = "interface " Then
                    endRow = j - 1
                    Exit For
                End If
            Next j

            ' Write header
            wsExtract.Cells(outputRow, 4).Value = "--- Ethernet" & ifaceNum & " ---"
            wsExtract.Cells(outputRow, 4).Font.Bold = True
            wsExtract.Cells(outputRow, 4).Interior.Color = RGB(255, 255, 153)
            outputRow = outputRow + 1

            ' Write block lines
            For j = startRow To endRow
                wsExtract.Cells(outputRow, 4).Value = wsConfig.Cells(j, 1).Value
                outputRow = outputRow + 1
            Next j

            ' Blank separator row
            outputRow = outputRow + 1
        Else
            wsExtract.Cells(outputRow, 4).Value = "[No config block found for Ethernet" & ifaceNum & "]"
            wsExtract.Cells(outputRow, 4).Font.Italic = True
            wsExtract.Cells(outputRow, 4).Font.Color = RGB(200, 0, 0)
            outputRow = outputRow + 2
        End If

NextIface:
    Next i

    MsgBox "Extraction complete. See column D onward on the Extract sheet.", vbInformation
End Sub
