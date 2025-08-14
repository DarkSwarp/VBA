Option Explicit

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

    Dim colImpComp As Long, colImpApp As Long, colImpTopic As Long
    Dim prevCalc As XlCalculation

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

    On Error GoTo ErrorHandler
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Step 1: Copy ExportFile > ImportFile
    ws3.Cells.Clear
    lastRowExp = ws2.Cells(ws2.Rows.Count, "A").End(xlUp).Row
    ws2.Rows("1:" & lastRowExp).Copy ws3.Rows(1)
    ws3.Cells.NumberFormat = "@" ' Force text format for the whole sheet

    ' Step 2: Identify columns in IOServerTags and Default with safety
    Dim tmp As Variant

    tmp = Application.Match("IOServerComputerName", ws1.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1000, , "Header 'IOServerComputerName' not found in IOServerTags"
    colIOSComp = CLng(tmp)

    tmp = Application.Match("IOServerAppName", ws1.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1001, , "Header 'IOServerAppName' not found in IOServerTags"
    colIOSApp = CLng(tmp)

    tmp = Application.Match("TopicName", ws1.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1002, , "Header 'TopicName' not found in IOServerTags"
    colIOSTopic = CLng(tmp)

    tmp = Application.Match("IOServerComputerName", ws4.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1003, , "Header 'IOServerComputerName' not found in Default"
    colDefComp = CLng(tmp)

    tmp = Application.Match("IOServerAppName", ws4.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1004, , "Header 'IOServerAppName' not found in Default"
    colDefApp = CLng(tmp)

    tmp = Application.Match("TopicName", ws4.Rows(1), 0)
    If IsError(tmp) Then Err.Raise vbObjectError + 1005, , "Header 'TopicName' not found in Default"
    colDefTopic = CLng(tmp)

    ' Optional: identify columns in ImportFile for precise matching
    tmp = Application.Match("IOServerComputerName", ws3.Rows(1), 0)
    If Not IsError(tmp) Then colImpComp = CLng(tmp)

    tmp = Application.Match("IOServerAppName", ws3.Rows(1), 0)
    If Not IsError(tmp) Then colImpApp = CLng(tmp)

    tmp = Application.Match("TopicName", ws3.Rows(1), 0)
    If Not IsError(tmp) Then colImpTopic = CLng(tmp)

    ' Step 3: Get last rows and columns
    lastRowIOS = ws1.Cells(ws1.Rows.Count, "A").End(xlUp).Row
    lastColIOS = ws1.Cells(1, ws1.Columns.Count).End(xlToLeft).Column
    lastColDef = ws4.Cells(1, ws4.Columns.Count).End(xlToLeft).Column

    ' Precompute Default header name -> column
    Dim defHeaderToCol As Object
    Dim headerName As String
    Set defHeaderToCol = CreateObject("Scripting.Dictionary")
    For c = 1 To lastColDef
        headerName = CStr(ws4.Cells(1, c).Value)
        If Len(headerName) > 0 Then
            If Not defHeaderToCol.Exists(headerName) Then defHeaderToCol.Add headerName, c
        End If
    Next c

    ' Precompute ImportFile header name -> column
    Dim impHeaderToCol As Object
    Dim lastColImp As Long
    Set impHeaderToCol = CreateObject("Scripting.Dictionary")
    lastColImp = ws3.Cells(1, ws3.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastColImp
        headerName = CStr(ws3.Cells(1, c).Value)
        If Len(headerName) > 0 Then
            If Not impHeaderToCol.Exists(headerName) Then impHeaderToCol.Add headerName, c
        End If
    Next c

    ' Step 4: Loop through IOServerTags (starting from row 2)
    For r = 2 To lastRowIOS
        iosComp = CStr(ws1.Cells(r, colIOSComp).Value)
        iosApp = CStr(ws1.Cells(r, colIOSApp).Value)
        iosTopic = CStr(ws1.Cells(r, colIOSTopic).Value)

        ' If empty, take from Default
        If Len(iosComp) = 0 Then iosComp = CStr(ws4.Cells(2, colDefComp).Value)
        If Len(iosApp) = 0 Then iosApp = CStr(ws4.Cells(2, colDefApp).Value)
        If Len(iosTopic) = 0 Then iosTopic = CStr(ws4.Cells(2, colDefTopic).Value)

        ' Step 5: Search for matching row in ImportFile
        lastRowImp = ws3.Cells(ws3.Rows.Count, "A").End(xlUp).Row
        impRow = 0

        For rr = 2 To lastRowImp
            If colImpComp > 0 And colImpApp > 0 And colImpTopic > 0 Then
                foundComp = (CStr(ws3.Cells(rr, colImpComp).Value) = iosComp)
                foundApp = (CStr(ws3.Cells(rr, colImpApp).Value) = iosApp)
                foundTopic = (CStr(ws3.Cells(rr, colImpTopic).Value) = iosTopic)
            Else
                foundComp = Not ws3.Rows(rr).Find(What:=iosComp, LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False) Is Nothing
                foundApp = Not ws3.Rows(rr).Find(What:=iosApp, LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False) Is Nothing
                foundTopic = Not ws3.Rows(rr).Find(What:=iosTopic, LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False) Is Nothing
            End If

            If foundComp And foundApp And foundTopic Then
                impRow = rr + 1
                Exit For
            End If
        Next rr

        ' Step 6: Insert and copy row if match found
        If impRow > 0 Then
            ws3.Rows(impRow).Insert Shift:=xlDown
            Dim valToWrite As Variant, targetCol As Long
            For c = 1 To lastColIOS
                headerName = CStr(ws1.Cells(1, c).Value)
                If Len(headerName) = 0 Then GoTo NextCol

                targetCol = 0
                If impHeaderToCol.Exists(headerName) Then targetCol = CLng(impHeaderToCol(headerName))
                If targetCol = 0 Then GoTo NextCol

                valToWrite = ws1.Cells(r, c).Value
                If valToWrite = "" Then
                    If defHeaderToCol.Exists(headerName) Then
                        valToWrite = ws4.Cells(2, CLng(defHeaderToCol(headerName))).Value
                    End If
                End If
                If valToWrite <> "" Then WriteAsText ws3.Cells(impRow, targetCol), valToWrite
NextCol:
            Next c
        End If
    Next r

    ' Step 7: Remove ALL text between { and } including braces
    Dim cell As Range, rngConstants As Range
    On Error Resume Next
    Set rngConstants = ws3.UsedRange.SpecialCells(xlCellTypeConstants)
    On Error GoTo ErrorHandler
    If Not rngConstants Is Nothing Then
        For Each cell In rngConstants
            If Not IsEmpty(cell.Value) Then
                cell.Value = RemoveAllBraces(CStr(cell.Value))
            End If
        Next cell
    Else
        For Each cell In ws3.UsedRange
            If Not IsEmpty(cell.Value) Then
                cell.Value = RemoveAllBraces(CStr(cell.Value))
            End If
        Next cell
    End If

    ' Step 8: Save ImportFile sheet as TXT on Desktop
    Dim desktopPath As String, txtFilePath As String
    desktopPath = Environ("USERPROFILE") & "\Desktop"
    txtFilePath = desktopPath & "\ImportFile.txt"

    ws3.Copy
    Application.DisplayAlerts = False
    On Error Resume Next
    If Len(Dir(txtFilePath)) > 0 Then Kill txtFilePath
    On Error GoTo ErrorHandler
    With ActiveWorkbook
        .SaveAs Filename:=txtFilePath, FileFormat:=xlText, CreateBackup:=False
        .Close SaveChanges:=False
    End With
    Application.DisplayAlerts = True

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = prevCalc

    MsgBox "TXT file loaded into ExportFile, data combined, braces removed, and saved as ImportFile.txt on Desktop!", vbInformation
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    On Error Resume Next
    Application.Calculation = prevCalc
    Application.DisplayAlerts = True
    On Error GoTo 0
    MsgBox "Error: " & Err.Description, vbExclamation

End Sub

' Writes value into cell as TEXT (preserves True/False in English)
Private Sub WriteAsText(targetCell As Range, val As Variant)
    targetCell.NumberFormat = "@"
    If VarType(val) = vbBoolean Then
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
    Dim depth As Long
    Dim i As Long
    Dim ch As String
    Dim result As String

    txt = CStr(txt)
    result = ""
    depth = 0

    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = "{" Then
            depth = depth + 1
        ElseIf ch = "}" Then
            If depth > 0 Then depth = depth - 1
        Else
            If depth = 0 Then result = result & ch
        End If
    Next i

    RemoveAllBraces = result
End Function

