Sub CombineCells()
    Dim ws1 As Worksheet, ws2 As Worksheet, ws3 As Worksheet, ws4 As Worksheet
    Dim lastRowExp As Long, lastRowIOS As Long, lastColIOS As Long, lastColDef As Long
    Dim r As Long, c As Long
    Dim iosComp As String, iosApp As String, iosTopic As String
    Dim impRow As Long, rr As Long, lastRowImp As Long
    Dim foundComp As Boolean, foundApp As Boolean, foundTopic As Boolean
    Dim selectedFile As Variant
    
    Dim colIOSComp As Long, colIOSApp As Long, colIOSTopic As Long
    Dim colDefComp As Long, colDefApp As Long, colDefTopic As Long
    
    ' Set worksheet references
    Set ws1 = ThisWorkbook.Sheets("IOServerTags")
    Set ws2 = ThisWorkbook.Sheets("ExportFile")
    Set ws3 = ThisWorkbook.Sheets("ImportFile")
    Set ws4 = ThisWorkbook.Sheets("Default")
    
    ' --- Step 0: Show file dialog to select a TXT file for ExportFile ---
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Select a text file to load into ExportFile"
        .Filters.Clear
        .Filters.Add "Text Files", "*.txt"
        .AllowMultiSelect = False
        If .Show = -1 Then
            selectedFile = .SelectedItems(1)
        Else
            MsgBox "No file selected. Operation cancelled.", vbExclamation
            Exit Sub
        End If
    End With
    
    ' Clear ExportFile sheet and load selected TXT
    ws2.Cells.Clear
    With ws2.QueryTables.Add(Connection:="TEXT;" & selectedFile, Destination:=ws2.Range("A1"))
        .TextFileParseType = xlDelimited
        .TextFileTabDelimiter = True
        .TextFileConsecutiveDelimiter = False
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
        .Delete
    End With
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' Step 1: Copy ExportFile > ImportFile
    ws3.Cells.Clear
    lastRowExp = ws2.Cells(ws2.Rows.Count, "A").End(xlUp).Row
    ws2.Rows("1:" & lastRowExp).Copy ws3.Rows(1)
    ws3.Cells.NumberFormat = "@" ' Force text format for the whole sheet
    
    ' Step 2: Identify columns in IOServerTags and Default
    colIOSComp = Application.Match("IOServerComputerName", ws1.Rows(1), 0)
    colIOSApp = Application.Match("IOServerAppName", ws1.Rows(1), 0)
    colIOSTopic = Application.Match("TopicName", ws1.Rows(1), 0)
    
    colDefComp = Application.Match("IOServerComputerName", ws4.Rows(1), 0)
    colDefApp = Application.Match("IOServerAppName", ws4.Rows(1), 0)
    colDefTopic = Application.Match("TopicName", ws4.Rows(1), 0)
    
    ' Step 3: Get last rows and columns
    lastRowIOS = ws1.Cells(ws1.Rows.Count, "A").End(xlUp).Row
    lastColIOS = ws1.Cells(1, ws1.Columns.Count).End(xlToLeft).Column
    lastColDef = ws4.Cells(1, ws4.Columns.Count).End(xlToLeft).Column
    
    ' Step 4: Loop through IOServerTags (starting from row 2)
    For r = 2 To lastRowIOS
        iosComp = ws1.Cells(r, colIOSComp).Value
        iosApp = ws1.Cells(r, colIOSApp).Value
        iosTopic = ws1.Cells(r, colIOSTopic).Value
        
        ' If empty, take from Default
        If iosComp = "" Then iosComp = ws4.Cells(2, colDefComp).Value
        If iosApp = "" Then iosApp = ws4.Cells(2, colDefApp).Value
        If iosTopic = "" Then iosTopic = ws4.Cells(2, colDefTopic).Value
        
        ' Step 5: Search for matching row in ImportFile
        lastRowImp = ws3.Cells(ws3.Rows.Count, "A").End(xlUp).Row
        impRow = 0
        
        For rr = 2 To lastRowImp
            foundComp = Not ws3.Rows(rr).Find(What:=iosComp, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing
            foundApp = Not ws3.Rows(rr).Find(What:=iosApp, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing
            foundTopic = Not ws3.Rows(rr).Find(What:=iosTopic, LookIn:=xlValues, LookAt:=xlWhole) Is Nothing
            
            If foundComp And foundApp And foundTopic Then
                impRow = rr + 1
                Exit For
            End If
        Next rr
        
        ' Step 6: Insert and copy row if match found
        If impRow > 0 Then
            ws3.Rows(impRow).Insert Shift:=xlDown
            For c = 1 To lastColIOS
                Dim valToWrite As Variant
                valToWrite = ws1.Cells(r, c).Value
                If valToWrite = "" And c <= lastColDef Then valToWrite = ws4.Cells(2, c).Value
                If valToWrite <> "" Then WriteAsText ws3.Cells(impRow, c), valToWrite
            Next c
        End If
    Next r
    
    ' Step 7: Remove ALL text between { and } including braces
    Dim cell As Range
    For Each cell In ws3.UsedRange
        If Not IsEmpty(cell.Value) Then
            cell.Value = RemoveAllBraces(cell.Value)
        End If
    Next cell
    
    ' Step 8: Save ImportFile sheet as TXT on Desktop
    Dim desktopPath As String, txtFilePath As String
    desktopPath = Environ("USERPROFILE") & "\Desktop"
    txtFilePath = desktopPath & "\ImportFile.txt"
    
    ws3.Copy
    With ActiveWorkbook
        .SaveAs Filename:=txtFilePath, FileFormat:=xlText, CreateBackup:=False
        .Close SaveChanges:=False
    End With
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    
    MsgBox "TXT file loaded into ExportFile, data combined, braces removed, and saved as ImportFile.txt on Desktop!", vbInformation
End Sub

' Writes value into cell as TEXT (preserves True/False in English)
Private Sub WriteAsText(targetCell As Range, val As Variant)
    targetCell.NumberFormat = "@"
    If varType(val) = vbBoolean Then
        If val = True Then
            targetCell.Value = "True"
        Else
            targetCell.Value = "False"
        End If
    Else
        targetCell.Value = CStr(val)
    End If
End Sub

' Remove ALL occurrences of { ... } from text
Private Function RemoveAllBraces(ByVal txt As String) As String
    txt = CStr(txt)
    Do While InStr(txt, "{") > 0 And InStr(txt, "}") > 0
        Dim startPos As Long, endPos As Long
        startPos = InStr(txt, "{")
        endPos = InStr(txt, "}")
        If startPos > 0 And endPos > startPos Then
            txt = Left(txt, startPos - 1) & Mid(txt, endPos + 1)
        Else
            Exit Do
        End If
    Loop
    RemoveAllBraces = txt
End Function

