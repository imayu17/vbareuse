Option Explicit

' ***************************************************************
' ** NEW DATABASE MODULE - "Wire Reuse Analysis - New DB"
' ** Purpose: Same logic, but adapted for "Sheet1" data format.
' ***************************************************************

' --- Constants for Colors ---
' (These are copied from the original module)
Const clrNone As Long = xlNone ' No Color Index
Const clrLightGreen As Long = 5296274 ' Light Green RGB(198, 239, 206)
Const clrYellow As Long = 65535 ' Yellow RGB(255, 255, 0)
Const SPARE_LENGTH As Double = 40 ' V50: Spare length needed for crimping


' --- This is the new main macro you will run ---
Sub RunWireReuseAnalysis_NewDB()

    ' --- 1. SETUP ---
    Dim wb As Workbook
    Dim wsDB As Worksheet
    Dim wsAnalysis As Worksheet
    
    Dim dbArray As Variant
    Dim dbLastRow As Long
    Dim analysisLastRow As Long
    
    Dim i As Long
    Dim s2_Data As Class1 ' Using Class1
    Dim colMatches As Collection

    ' Optimize performance
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' Error handling
    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook
    
    ' --- 2. VALIDATE & FORMAT SHEETS ---
    ' Calls the UNCHANGED sheet 2 setup function
    If Not ValidateAndSetupSheets_NewDB(wb, wsDB, wsAnalysis, analysisLastRow) Then
        GoTo CleanExit
    End If
    
    ' --- 3. PREPROCESS "CIRCUIT BEFORE" DATA ---
    ' Calls the UNCHANGED sheet 2 preprocessing function
    analysisLastRow = PreprocessCircuitBeforeData(wsAnalysis)
    If analysisLastRow < 3 Then
        MsgBox "No valid data remaining in 'WireReuseAnalysis' sheet after preprocessing.", vbInformation
        GoTo CleanExit
    End If

    ' --- 4. PREPARE DATABASE ---
    ' Calls the NEW database load function
    dbArray = LoadDatabase_NewDB(wsDB, dbLastRow)
    If IsEmpty(dbArray) Then GoTo CleanExit
    
    ' --- 5. MAIN ANALYSIS LOOP ---
    For i = analysisLastRow To 3 Step -1
    
        ' Clear existing highlighting
        wsAnalysis.Range(wsAnalysis.Cells(i, "A"), wsAnalysis.Cells(i, "M")).Interior.ColorIndex = clrNone
        wsAnalysis.Range(wsAnalysis.Cells(i, "O"), wsAnalysis.Cells(i, "AF")).Interior.ColorIndex = clrNone

        ' Calls the UNCHANGED sheet 2 data get function
        Set s2_Data = GetDeleteWireData(wsAnalysis, i)
        
        If s2_Data Is Nothing Then
             If wsAnalysis.Cells(i, "A").Value2 <> "" Then
                wsAnalysis.Cells(i, "P").Value = "Nothing Similiar"
                wsAnalysis.Cells(i, "P").Font.Italic = True
             End If
        Else
            ' Calls the NEW match-finding function
            Set colMatches = FindBestMatches_NewDB(s2_Data, dbArray)
            ' Calls the NEW write-to-sheet function
            WriteMatchesToSheet_NewDB wsAnalysis, i, s2_Data, colMatches
        End If
        
    Next i
    
    ' --- 6. FINALIZE & CLEANUP ---
    ' Calls the UNCHANGED finalization function
    FinalizeSheet wsAnalysis ' Includes merging identical results now
    ' Calls the NEW hide columns function
    HideUnusedColumns_NewDB wsDB
    
    MsgBox "Wire Reuse Analysis (New DB) complete!", vbInformation

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Set wsDB = Nothing
    Set wsAnalysis = Nothing
    Set wb = Nothing
    Set colMatches = Nothing
    Set s2_Data = Nothing
    Exit Sub

ErrorHandler:
    Application.DisplayAlerts = True
    MsgBox "An unexpected error occurred." & vbCrLf & vbCrLf & _
            "Error " & Err.Number & ": " & Err.Description, vbCritical
    GoTo CleanExit

End Sub


' --- [NEW] HELPER FUNCTIONS (MODIFIED FOR NEW DB) ---

Private Function ValidateAndSetupSheets_NewDB(wb As Workbook, ByRef wsDB As Worksheet, ByRef wsAnalysis As Worksheet, ByRef analysisLastRow As Long) As Boolean
' Validates required sheets exist and formats the analysis sheet.
' MODIFIED: Points to "Sheet1"
    
    On Error Resume Next
    ' --- CHANGED: Points to "Sheet1" ---
    Set wsDB = wb.Sheets("Sheet1")
    On Error GoTo 0
    ' --- CHANGED: Updated error message ---
    If wsDB Is Nothing Then MsgBox "Error: Database sheet 'Sheet1' not found.", vbCritical: ValidateAndSetupSheets_NewDB = False: Exit Function
    
    ' (The rest of this function is for wsAnalysis (Sheet 2) and is UNCHANGED)
    If wb.Sheets.Count < 2 Then MsgBox "Error: Please add a new sheet (Sheet2) and paste your 'CIRCUIT BEFORE' data into it.", vbCritical: ValidateAndSetupSheets_NewDB = False: Exit Function
    Set wsAnalysis = wb.Sheets(2)
    ' --- [ FIX ] ---
    analysisLastRow = wsAnalysis.Cells(wsAnalysis.Rows.Count, "A").End(xlUp).Row ' Was .row
    ' --- [ END FIX ] ---
    If analysisLastRow < 2 Then MsgBox "Error: No data found on 'Sheet2'.", vbCritical: ValidateAndSetupSheets_NewDB = False: Exit Function
    
    wsAnalysis.Name = "WireReuseAnalysis": wsAnalysis.Cells.Borders.LineStyle = xlNone
    With wsAnalysis.Columns("N:AF"): .ClearContents: .Interior.ColorIndex = clrNone: End With
    With wsAnalysis.Range("A:M"): .UnMerge: .VerticalAlignment = xlBottom: .HorizontalAlignment = xlGeneral: .Interior.ColorIndex = clrNone: End With
    wsAnalysis.Columns("B").WrapText = False
    wsAnalysis.Rows(1).Insert Shift:=xlDown: analysisLastRow = analysisLastRow + 1
    With wsAnalysis.Range("A1:M1"): .Merge: .Value = "CIRCUIT BEFORE": .Font.Bold = True: .Font.Size = 14: .Interior.Color = RGB(254, 222, 222): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: End With
    With wsAnalysis.Range("A2:M2"): .Interior.Color = RGB(0, 32, 96): .Font.Color = vbWhite: .Font.Bold = True: .VerticalAlignment = xlCenter: End With
    With wsAnalysis.Range("O1:AF1"): .Merge: .Value = "SUBSTITUTION CIRCUIT": .Font.Bold = True: .Font.Size = 14: .Interior.Color = RGB(198, 224, 180): .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: End With
    Dim headers As Variant: headers = Array("No", "Circuit", "SubPno", "CarName", "ItemName", "Model", "Option", "Wire", "Color", "SQ", "Length", "Tml1", "Tml2", "Total Reuse", "Rel1", "Rel2", "Remark", "Priority")
    With wsAnalysis.Range("O2:AF2"): .Value = headers: .Interior.Color = RGB(0, 32, 96): .Font.Color = vbWhite: .Font.Bold = True: .VerticalAlignment = xlCenter: End With
    ValidateAndSetupSheets_NewDB = True
End Function

Private Function LoadDatabase_NewDB(wsDB As Worksheet, ByRef dbLastRow As Long) As Variant
' MODIFIED: New last row column, new range
    
    ' --- CHANGED: Find last row based on new "CIRCUIT" column "H" ---
    ' --- [ FIX ] ---
    dbLastRow = wsDB.Cells(wsDB.Rows.Count, "H").End(xlUp).Row ' Was .row
    ' --- [ END FIX ] ---
    
    ' --- CHANGED: Load new range (Max column is T = 20) ---
    If dbLastRow < 2 Then
        MsgBox "Error: No data found on database sheet.", vbCritical
        LoadDatabase_NewDB = Empty
    Else
        LoadDatabase_NewDB = wsDB.Range("A1:T" & dbLastRow).Value2
    End If
End Function

Private Function FindBestMatches_NewDB(s2_Data As Class1, dbArray As Variant) As Collection
' MODIFIED: [P11] Now requires lengthOver > 9.9999
    
    Dim j As Long, bestPriorityFound As Integer, currentPriority As Integer
    Dim db_Wire As String, db_WireCode As String, db_Color As String, db_Tml1 As String, db_Tml2 As String, db_Rel1 As String, db_Rel2 As String
    Dim db_SQ As Double, db_Length As Double
    Dim db_Circuit As String, db_SubPno As String, db_CarName As String, db_ItemName As String
    Dim lengthOver As Double, diffTml As String, cutAmount As Double
    Dim divisionFactor As Long, divisionText As String
    Dim isTml1Match As Boolean, isTml2Match As Boolean, isRel1Match As Boolean, isRel2Match As Boolean, isTmlSwapped As Boolean, isRelSwapped As Boolean
    Dim currentRemark As String
    
    Dim priorityMatches As New Collection ' For P1-10
    Dim p11Matches As New Collection      ' For P11
    Dim newMatch As Class1
    bestPriorityFound = 99
    
    For j = 2 To UBound(dbArray, 1)
        db_Wire = Trim(CStr(dbArray(j, 10)))
        db_WireCode = Trim(CStr(dbArray(j, 9)))
        db_Color = Trim(CStr(dbArray(j, 11)))
        db_SQ = Val(Replace(dbArray(j, 12), ",", "."))
        db_Length = Val(Replace(dbArray(j, 13), ",", "."))
        db_Tml1 = Trim(CStr(dbArray(j, 14)))
        db_Tml2 = Trim(CStr(dbArray(j, 19)))
        db_Rel1 = Trim(CStr(dbArray(j, 15)))
        db_Rel2 = Trim(CStr(dbArray(j, 20)))
        
        If s2_Data.Wire <> db_Wire Or s2_Data.WireCode <> db_WireCode Or s2_Data.Color <> db_Color Or Abs(s2_Data.SQ - db_SQ) > 0.0001 Then GoTo Next_j_Loop
        
        lengthOver = s2_Data.Length - db_Length
        If lengthOver < -0.0001 Then GoTo Next_j_Loop
        
        isTml1Match = (s2_Data.Tml1 = db_Tml1)
        isTml2Match = (s2_Data.Tml2 = db_Tml2)
        isRel1Match = (Trim(CStr(s2_Data.Rel1)) = "" And Trim(CStr(db_Rel1)) = "")
        isRel2Match = (Trim(CStr(s2_Data.Rel2)) = "" And Trim(CStr(db_Rel2)) = "")
        isTmlSwapped = (s2_Data.Tml1 = db_Tml2) And (s2_Data.Tml2 = db_Tml1)
        isRelSwapped = isRel1Match And isRel2Match
        
        currentPriority = 0: currentRemark = ""
        
        If isRel1Match And isRel2Match Then
            If isTml1Match And isTml2Match And Abs(lengthOver) < 0.0001 Then
                currentPriority = 1: currentRemark = "Exact Match No need rework"
            ElseIf isTmlSwapped And isRelSwapped And Abs(lengthOver) < 0.0001 Then
                currentPriority = 2: currentRemark = "TML swapped No Need rework"
            ElseIf isTml1Match And isTml2Match And (lengthOver > 0.0001 And lengthOver <= 10.0001) Then
                currentPriority = 3: currentRemark = "length over <= 10 No need rework"
            ElseIf (isTml1Match Xor isTml2Match) And (lengthOver > 9.9999 And lengthOver <= 20.0001) Then
               currentPriority = 4: If Not isTml1Match Then diffTml = s2_Data.Tml1 Else diffTml = s2_Data.Tml2: currentRemark = "Only one tml is the same need to cut terminal (" & diffTml & "). Length over: " & CStr(Round(lengthOver, 2))
            ElseIf (Not isTml1Match) And (Not isTml2Match) And (lengthOver > 20.0001 And lengthOver <= 30.0001) Then
                currentPriority = 5: currentRemark = "All TML is different need to cut terminal (" & s2_Data.Tml1 & ", " & s2_Data.Tml2 & "). Length over: " & CStr(Round(lengthOver, 2))
            ElseIf (Not isTml1Match) And (Not isTml2Match) And (lengthOver > 30.0001 And lengthOver <= 40.0001) Then
                currentPriority = 6: currentRemark = "All TML is different need to cut terminal (" & s2_Data.Tml1 & ", " & s2_Data.Tml2 & "). Length over: " & CStr(Round(lengthOver, 2))
            ElseIf (Not isTml1Match) And (Not isTml2Match) And (lengthOver > 40.0001 And lengthOver <= 50.0001) And (s2_Data.SQ >= 0.3 And s2_Data.SQ <= 0.5) Then
                currentPriority = 7: currentRemark = "All TML is different (Small SQ) need to cut terminal (" & s2_Data.Tml1 & ", " & s2_Data.Tml2 & "). Length over: " & CStr(Round(lengthOver, 2))
            ElseIf (s2_Data.SQ >= 0.3 And s2_Data.SQ <= 0.5) And isTml1Match And isTml2Match And (lengthOver > 0.0001 And lengthOver <= 40.0001) Then
                currentPriority = 8: currentRemark = "Need to hide wire (Small wire SQ)"
            ElseIf (db_Length > 0) And (s2_Data.Length >= (db_Length * 1.1)) And (s2_Data.Length <= (db_Length * 1.4)) Then
                currentPriority = 9
                Dim lengthDiffStr As String: lengthDiffStr = CStr(Round(lengthOver, 2))
                If isTml1Match And isTml2Match Then
                    currentRemark = "Need to cut (" & lengthDiffStr & "); (Tml Same)"
                    divisionText = ""
                Else
                    cutAmount = Round(lengthOver, 2)
                    Dim cutAmountStr As String: cutAmountStr = CStr(cutAmount)
                    If isTml1Match And Not isTml2Match Then
                        diffTml = s2_Data.Tml2
                        currentRemark = "Need to cut (" & cutAmountStr & "); (" & diffTml & ")"
                    ElseIf Not isTml1Match And isTml2Match Then
                        diffTml = s2_Data.Tml1
                        currentRemark = "Need to cut (" & cutAmountStr & "); (" & diffTml & ")"
                    Else
                        currentRemark = "Need to cut (" & cutAmountStr & ") from Tml1/Tml2"
                    End If
                    If db_Length + SPARE_LENGTH > 0 Then
                        divisionFactor = Int(s2_Data.Length / (db_Length + SPARE_LENGTH))
                        If divisionFactor >= 2 Then divisionText = " ; can be divided to " & CStr(divisionFactor) Else divisionText = ""
                    Else
                        divisionText = ""
                    End If
                    currentRemark = currentRemark & divisionText
                End If
            ElseIf (lengthOver >= -0.0001) And (db_Length <= (s2_Data.Length * 0.44001)) Then
                currentPriority = 10
                Dim lengthDiffStr_P10 As String: lengthDiffStr_P10 = CStr(Round(lengthOver, 2))
                If isTml1Match And isTml2Match Then
                    currentRemark = "Need to cut (" & lengthDiffStr_P10 & "); (Tml Same)"
                    divisionText = ""
                Else
                    cutAmount = Round(lengthOver - SPARE_LENGTH, 2): If cutAmount < 0 Then cutAmount = 0
                    Dim cutAmountStr_P10 As String: cutAmountStr_P10 = CStr(cutAmount)
                    If isTml1Match Xor isTml2Match Then
                        If Not isTml1Match Then diffTml = s2_Data.Tml1 Else diffTml = s2_Data.Tml2
                        currentRemark = "Need to cut (" & cutAmountStr_P10 & "); (Cut " & cutAmountStr_P10 & " from Tml " & diffTml & ")"
                    Else
                        currentRemark = "Need to cut (" & cutAmountStr_P10 & "); (Tml Different)"
                    End If
                    If db_Length + SPARE_LENGTH > 0 Then
                        divisionFactor = Int(s2_Data.Length / (db_Length + SPARE_LENGTH))
                        If divisionFactor >= 2 Then divisionText = " ; can be divided to " & CStr(divisionFactor) Else divisionText = ""
                    Else
                        divisionText = ""
                    End If
                    currentRemark = currentRemark & divisionText
                End If
            End If
        ' --- [ START P11 MODIFICATION ] ---
        Else
            ' This block only runs if Rel fields had data
            ' It MUST be at least 10 units longer
            If lengthOver > 9.9999 Then
                currentPriority = 11
                Const P11_SPARE As Double = 25
                Dim totalLength As Double: totalLength = db_Length + P11_SPARE
                
                If totalLength <= 0 Then
                    currentRemark = "Length over: " & CStr(Round(lengthOver, 2)) & " (DB length 0)"
                Else
                    Dim p11DivisionFactor As Long: p11DivisionFactor = Int(s2_Data.Length / totalLength)
                    If p11DivisionFactor > 0 Then
                        currentRemark = "Can be divided : " & CStr(p11DivisionFactor) & " (" & CStr(totalLength) & " (+ spare(25)))"
                    Else
                        currentRemark = "Length over: " & CStr(Round(lengthOver, 2)) & " (Not enough to divide)"
                    End If
                End If
            End If
            ' If lengthOver < 10, it's skipped, currentPriority remains 0
        End If
        ' --- [ END P11 MODIFICATION ] ---
        
        
        If currentPriority > 0 Then
            db_Circuit = Trim(CStr(dbArray(j, 8)))
            db_SubPno = Trim(CStr(dbArray(j, 5)))
            db_CarName = Trim(CStr(dbArray(j, 1)))
            db_ItemName = Trim(CStr(dbArray(j, 2)))
            Dim db_Model As String: db_Model = Trim(CStr(dbArray(j, 4)))
            
            If (db_Circuit <> "" And db_Circuit <> "0") And (db_CarName <> "" And db_CarName <> "0") And (db_ItemName <> "" And db_ItemName <> "0") Then
                
                Set newMatch = New Class1
                With newMatch
                    .Priority = currentPriority: .Remark = currentRemark
                    .Circuit = db_Circuit: .SubPno = db_SubPno: .CarName = db_CarName: .ItemName = db_ItemName
                    .Model = db_Model
                    .Wire = db_Wire: .Color = db_Color: .SQ = db_SQ: .Length = db_Length
                    .Tml1 = db_Tml1: .Tml2 = db_Tml2: .Rel1 = db_Rel1: .Rel2 = db_Rel2
                    .LengthOver = lengthOver
                End With

                If currentPriority <= 10 Then
                    If currentPriority < bestPriorityFound Then
                        Set priorityMatches = New Collection
                        bestPriorityFound = currentPriority
                        priorityMatches.Add newMatch
                    ElseIf currentPriority = bestPriorityFound Then
                        priorityMatches.Add newMatch
                    End If
                ElseIf currentPriority = 11 And bestPriorityFound > 10 Then
                    p11Matches.Add newMatch
                End If
            End If
        End If
Next_j_Loop:
    Next j
    
    Dim finalMatches As Collection
    
    If bestPriorityFound <= 10 Then
        Set finalMatches = priorityMatches
    ElseIf p11Matches.Count > 0 Then
        Set finalMatches = p11Matches
    Else
        Set finalMatches = New Collection
    End If

    ' --- Top 5 sorting (applies to P9, P10, P11) ---
    If bestPriorityFound >= 9 And finalMatches.Count > 5 Then
        ' --- Use the correct sort function ---
        Call SortCollectionByLengthOver(finalMatches) ' Sorts smallest LengthOver first
        
        Dim top5Matches As New Collection
        Dim k As Long
        For k = 1 To 5
            top5Matches.Add finalMatches(k)
        Next k
        
        Set finalMatches = top5Matches
    End If
    
    ' --- Grouping ---
    If finalMatches.Count > 1 Then
        Dim groupedMatches As New Collection
        Dim uniqueMatches As Object: Set uniqueMatches = CreateObject("Scripting.Dictionary")
        Dim match As Class1
        Dim key As String
        Dim existingMatch As Class1
        For Each match In finalMatches
            ' --- [ FIX ] ---
            key = match.Circuit & "|" & match.Model & "|" & match.OptionText & "|" & match.Wire & "|" & match.Color & "|" & CStr(match.SQ) & "|" & CStr(match.Length) & "|" & match.Tml1 & "|" & match.Tml2 & "|" & match.Rel1 & "|" & match.Rel2 & "|" & CStr(match.LengthOver) & "|" & match.Remark
            ' --- [ END FIX ] ---
            If Not uniqueMatches.Exists(key) Then
                uniqueMatches.Add key, match
                groupedMatches.Add match
            Else
                Set existingMatch = uniqueMatches(key)
                If match.SubPno <> "" And InStr(1, existingMatch.SubPno, match.SubPno, vbTextCompare) = 0 Then
                    existingMatch.SubPno = existingMatch.SubPno & ", " & match.SubPno
                End If
                If match.CarName <> "" And InStr(1, existingMatch.CarName, match.CarName, vbTextCompare) = 0 Then
                    existingMatch.CarName = existingMatch.CarName & ", " & match.CarName
                End If
                If match.ItemName <> "" And InStr(1, existingMatch.ItemName, match.ItemName, vbTextCompare) = 0 Then
                    existingMatch.ItemName = existingMatch.ItemName & ", " & match.ItemName
                End If
            End If
        Next match
        Set FindBestMatches_NewDB = groupedMatches
    Else
        Set FindBestMatches_NewDB = finalMatches
    End If

End Function

Private Sub SortCollectionByLengthOver(col As Collection)
' A simple bubble sort for a collection of Class1 objects
' Sorts ASCENDING (smallest LengthOver first)
    Dim i As Long, j As Long
    Dim temp As Class1
    
    If col.Count < 2 Then Exit Sub
    
    For i = 1 To col.Count - 1
        For j = 1 To col.Count - i
            ' --- Sorts smallest difference to the top ---
            If col(j).LengthOver > col(j + 1).LengthOver Then
                ' Swap items
                Set temp = col(j)
                col.Remove j
                col.Add temp, After:=j
            End If
        Next j
    Next i
End Sub

Private Sub WriteMatchesToSheet_NewDB(ws As Worksheet, row As Long, s2_Data As Class1, colMatches As Collection) ' Using Class1
' MODIFIED: Writes SubPno to Column Q
' MODIFIED: Clears Option in Column U
' Calls the UNCHANGED ApplyHighlighting function
    
    Dim k As Long, currentRow As Long, c As Long, matchCount As Long, currentMatch As Class1, clearRange As Range
    matchCount = colMatches.Count
    
    If matchCount = 0 Then
        Set clearRange = ws.Range(ws.Cells(row, "O"), ws.Cells(row, "AF"))
        clearRange.Interior.ColorIndex = clrNone
        ws.Cells(row, "P").Value = "Nothing Similiar": ws.Cells(row, "P").Font.Italic = True
    Else
        If matchCount > 1 Then
            ws.Rows(row + 1 & ":" & row + matchCount - 1).Insert Shift:=xlDown
        End If
        
        Set clearRange = ws.Range(ws.Cells(row, "O"), ws.Cells(row + matchCount - 1, "AF"))
        clearRange.Interior.ColorIndex = clrNone
        Set clearRange = Nothing

        For c = 1 To 13
            With ws.Range(ws.Cells(row, c), ws.Cells(row + matchCount - 1, c))
                .Merge
                .VerticalAlignment = xlCenter
            End With
        Next c
        
        For k = 1 To matchCount
            currentRow = row + k - 1: Set currentMatch = colMatches(k)
            
            ' --- [ START WRITE MAPPING ] ---
            ws.Cells(currentRow, "O").Value = k
            ws.Cells(currentRow, "P").Value = currentMatch.Circuit
            ' --- MODIFIED: Writes SubPno data ---
            ws.Cells(currentRow, "Q").Value = currentMatch.SubPno
            ws.Cells(currentRow, "R").Value = currentMatch.CarName
            ws.Cells(currentRow, "S").Value = currentMatch.ItemName
            ws.Cells(currentRow, "T").Value = currentMatch.Model
            ' --- MODIFIED: Clears Option data ---
            ws.Cells(currentRow, "U").Value = ""
            ws.Cells(currentRow, "V").Value = currentMatch.Wire
            ws.Cells(currentRow, "W").Value = currentMatch.Color
            ws.Cells(currentRow, "X").Value = currentMatch.SQ
            ws.Cells(currentRow, "Y").Value = currentMatch.Length
            ws.Cells(currentRow, "Z").Value = currentMatch.Tml1
            ws.Cells(currentRow, "AA").Value = currentMatch.Tml2
            ws.Cells(currentRow, "AB").Value = "" ' Total Reuse
            ws.Cells(currentRow, "AC").Value = currentMatch.Rel1
            ws.Cells(currentRow, "AD").Value = currentMatch.Rel2
            ws.Cells(currentRow, "AE").Value = currentMatch.Remark
            ws.Cells(currentRow, "AF").Value = currentMatch.Priority
            ' --- [ END WRITE MAPPING ] ---
            
            ' Calls the original, unchanged ApplyHighlighting function
            Call ApplyHighlighting(ws, row, currentRow, s2_Data, currentMatch)
        Next k
    End If
    Set currentMatch = Nothing
End Sub

Private Sub HideUnusedColumns_NewDB(wsDB As Worksheet)
' Hides columns in the database sheet that are not used by the macro.
' MODIFIED: New list of visible columns and new max column count.
    
    Dim keepVisible As Variant, i As Long, colLetter As String, found As Boolean
    
    ' --- CHANGED: New list of columns to keep ---
    ' H=Circuit, J=Wire, I=WireCode, K=Color, L=SQ, M=Length, N=Tml1, S=Tml2, O=Rel1, T=Rel2
    ' A=Car, B=Item, D=Model, E=SubPno
    keepVisible = Array("H", "J", "I", "K", "L", "M", "N", "S", "O", "T", "A", "B", "D", "E")
    
    wsDB.Columns.Hidden = False
    ' --- CHANGED: New max column (20 = T) ---
    For i = 1 To 20
        colLetter = Split(wsDB.Cells(1, i).Address, "$")(1): found = False
        On Error Resume Next: If Not IsError(Application.Match(colLetter, keepVisible, 0)) Then found = True: On Error GoTo 0
        If Not found Then wsDB.Columns(i).Hidden = True
    Next i
End Sub


' --- [UNCHANGED] HELPER FUNCTIONS (COPIED FROM ORIGINAL) ---
' (These functions only interact with wsAnalysis (Sheet 2) or
' are called by other functions and need no changes.)

Private Function PreprocessCircuitBeforeData(ws As Worksheet) As Long
' Removes duplicate rows based on specs (D:L) and aggregates SubPno (B).
' Applies borders to the preprocessed data. Returns the new last row number.
    Dim lastRow As Long, newLastRow As Long, inputData As Variant, outputData() As Variant, uniqueSpecs As Object, subPnoList As Object, i As Long, r As Long, outputRowIndex As Long, key As Variant, item As Variant, specData(1 To 9) As String, subPnoArray() As String, tempKey As String, currentSubPno As String, found As Boolean
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row: If lastRow < 3 Then PreprocessCircuitBeforeData = 2: Exit Function
    inputData = ws.Range("A3:M" & lastRow).Value2: Set uniqueSpecs = CreateObject("Scripting.Dictionary")
    
    ' --- Pass 1 ---
    For i = 1 To UBound(inputData, 1)
        tempKey = ""
        For r = 4 To 12 ' Columns D to L
            specData(r - 3) = Trim(CStr(inputData(i, r)))
            If r = 4 Then
                tempKey = specData(r - 3)
            Else
                tempKey = tempKey & "|" & specData(r - 3)
            End If
        Next r
        key = tempKey
        
        currentSubPno = Trim(CStr(inputData(i, 2)))
        If Not uniqueSpecs.Exists(key) Then
            Set subPnoList = New Collection
            If currentSubPno <> "" Then subPnoList.Add currentSubPno
            uniqueSpecs.Add key, Array(i, subPnoList)
        Else
            Set subPnoList = uniqueSpecs(key)(1)
            found = False
             If currentSubPno <> "" Then
                For Each item In subPnoList
                     If item = currentSubPno Then
                        found = True
                        Exit For
                     End If
                Next item
                If Not found Then subPnoList.Add currentSubPno
             End If
        End If
    Next i
    
    ' --- Pass 2 ---
    If uniqueSpecs.Count = 0 Then ws.Range("A3:M" & lastRow).ClearContents: PreprocessCircuitBeforeData = 2: Exit Function
    ReDim outputData(1 To uniqueSpecs.Count, 1 To 13): outputRowIndex = 0
    For Each key In uniqueSpecs.Keys
        outputRowIndex = outputRowIndex + 1
        Dim originalRowIndex As Long
        Set subPnoList = uniqueSpecs(key)(1): originalRowIndex = uniqueSpecs(key)(0)
        For r = 1 To 13
            outputData(outputRowIndex, r) = inputData(originalRowIndex, r)
        Next r
        
        If subPnoList.Count > 0 Then
            ReDim subPnoArray(1 To subPnoList.Count)
            For r = 1 To subPnoList.Count
                subPnoArray(r) = subPnoList(r)
            Next r
            outputData(outputRowIndex, 2) = Join(subPnoArray, ", ")
        Else
            outputData(outputRowIndex, 2) = ""
        End If
    Next key
    
    ' --- Write back ---
    ws.Range("A3:M" & lastRow).ClearContents: newLastRow = 2
    If outputRowIndex > 0 Then newLastRow = 2 + outputRowIndex: ws.Range("A3").Resize(outputRowIndex, 13).Value = outputData: ws.Range("B3").Resize(outputRowIndex).WrapText = True: With ws.Range("A2:M" & newLastRow): .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: End With
    PreprocessCircuitBeforeData = newLastRow: Set uniqueSpecs = Nothing: Set subPnoList = Nothing
End Function

Private Function GetDeleteWireData(ws As Worksheet, r As Long) As Class1
    Dim tempWire As String, tempLength As Double, tempSQ As Double, tempData As Class1
    tempWire = Trim(CStr(ws.Cells(r, "D").Value2)): tempLength = Val(Replace(ws.Cells(r, "H").Value2, ",", ".")): tempSQ = Val(Replace(ws.Cells(r, "G").Value2, ",", "."))
    If tempWire = "" Or tempLength <= 0 Or tempSQ <= 0 Then Set GetDeleteWireData = Nothing: Exit Function
    Set tempData = New Class1
    With tempData: .Wire = tempWire: .Length = tempLength: .SQ = tempSQ: .WireCode = Trim(CStr(ws.Cells(r, "E").Value2)): .Color = Trim(CStr(ws.Cells(r, "F").Value2)): .Tml1 = Trim(CStr(ws.Cells(r, "I").Value2)): .Tml2 = Trim(CStr(ws.Cells(r, "J").Value2)): .Rel1 = Trim(CStr(ws.Cells(r, "K").Value2)): .Rel2 = Trim(CStr(ws.Cells(r, "L").Value2)): End With
    Set GetDeleteWireData = tempData
End Function

Private Sub ApplyHighlighting(ws As Worksheet, originalInputRow As Long, currentSubstRow As Long, s2_Data As Class1, currentMatch As Class1) ' Using Class1
' MODIFIED: [FIX] Added Tml highlighting logic to Case 11
    
    Dim inputRowRange As Range
    Set inputRowRange = ws.Rows(originalInputRow)
    inputRowRange.Columns("H").Interior.ColorIndex = clrNone: inputRowRange.Columns("I").Interior.ColorIndex = clrNone: inputRowRange.Columns("J").Interior.ColorIndex = clrNone
    ws.Cells(currentSubstRow, "P").Interior.ColorIndex = clrNone: ws.Cells(currentSubstRow, "Y").Interior.ColorIndex = clrNone: ws.Cells(currentSubstRow, "Z").Interior.ColorIndex = clrNone: ws.Cells(currentSubstRow, "AA").Interior.ColorIndex = clrNone: ws.Cells(currentSubstRow, "AF").Interior.ColorIndex = clrNone
    
    Select Case currentMatch.Priority
        Case 1: ws.Cells(currentSubstRow, "P").Interior.Color = clrLightGreen
        Case 2: inputRowRange.Columns("I").Interior.Color = clrYellow: inputRowRange.Columns("J").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 3: inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
        Case 4
            inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
            If s2_Data.Tml1 <> currentMatch.Tml1 Then inputRowRange.Columns("I").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow
            If s2_Data.Tml2 <> currentMatch.Tml2 Then inputRowRange.Columns("J").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 5
            inputRowRange.Columns("H").Interior.Color = clrYellow: inputRowRange.Columns("I").Interior.Color = clrYellow: inputRowRange.Columns("J").Interior.Color = clrYellow
            ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 6
            inputRowRange.Columns("H").Interior.Color = clrYellow: inputRowRange.Columns("I").Interior.Color = clrYellow: inputRowRange.Columns("J").Interior.Color = clrYellow
            ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 7
            inputRowRange.Columns("H").Interior.Color = clrYellow: inputRowRange.Columns("I").Interior.Color = clrYellow: inputRowRange.Columns("J").Interior.Color = clrYellow
            ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 8
            inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
        Case 9
            inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
            If s2_Data.Tml1 <> currentMatch.Tml1 Then inputRowRange.Columns("I").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow
            If s2_Data.Tml2 <> currentMatch.Tml2 Then inputRowRange.Columns("J").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        Case 10
            inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
            If s2_Data.Tml1 <> currentMatch.Tml1 Then inputRowRange.Columns("I").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow
            If s2_Data.Tml2 <> currentMatch.Tml2 Then inputRowRange.Columns("J").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        
        ' --- [ START FIX ] ---
        Case 11 ' New P11 (Catch-all, ignores Tml)
            inputRowRange.Columns("H").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Y").Interior.Color = clrYellow
            ' Added this logic to highlight Tml differences
            If s2_Data.Tml1 <> currentMatch.Tml1 Then inputRowRange.Columns("I").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "Z").Interior.Color = clrYellow
            If s2_Data.Tml2 <> currentMatch.Tml2 Then inputRowRange.Columns("J").Interior.Color = clrYellow: ws.Cells(currentSubstRow, "AA").Interior.Color = clrYellow
        ' --- [ END FIX ] ---
            
    End Select
    
    ' Apply color scale to Priority cell (Green-Yellow-Red)
    Dim priorityCell As Range
    Set priorityCell = ws.Cells(currentSubstRow, "AF")
    
    ' Reset font color to black
    priorityCell.Font.Color = vbBlack
    
    ' --- [ REVISED 11-STEP COLOR SCALE ] ---
    Select Case currentMatch.Priority
        Case 1: priorityCell.Interior.Color = RGB(198, 239, 206) ' Light Green
        Case 2: priorityCell.Interior.Color = RGB(169, 230, 172) ' Medium Green
        Case 3: priorityCell.Interior.Color = RGB(255, 242, 204) ' Light Yellow
        Case 4: priorityCell.Interior.Color = RGB(255, 230, 153) ' Medium Yellow
        Case 5: priorityCell.Interior.Color = RGB(255, 217, 102) ' Gold
        Case 6: priorityCell.Interior.Color = RGB(255, 199, 206) ' Light Red
        Case 7: priorityCell.Interior.Color = RGB(248, 150, 156) ' Medium Red
        Case 8: priorityCell.Interior.Color = RGB(230, 100, 100) ' Darker Red
        Case 9: priorityCell.Interior.Color = RGB(200, 50, 50)  ' Even Darker Red
        Case 10:
            priorityCell.Interior.Color = RGB(192, 0, 0)     ' Darkest Red
            priorityCell.Font.Color = vbWhite
        Case 11:
            priorityCell.Interior.Color = RGB(128, 0, 0)     ' Ultra Dark Red
            priorityCell.Font.Color = vbWhite
        Case Else:
            priorityCell.Interior.ColorIndex = clrNone
    End Select
    
    Set inputRowRange = Nothing
End Sub



Private Sub MergeIdenticalResults(ws As Worksheet)
    Dim lastRow As Long, i As Long, c As Long, areRowsIdentical As Boolean
    Application.DisplayAlerts = False: lastRow = ws.Cells(ws.Rows.Count, "O").End(xlUp).Row
    For i = lastRow To 3 Step -1
        If ws.Cells(i, "O").Value > 1 Or ws.Cells(i, "A").Value = "" Then
            areRowsIdentical = True
            For c = 16 To 32 ' P to AF
                If Trim(CStr(ws.Cells(i, c).Value)) <> Trim(CStr(ws.Cells(i - 1, c).Value)) Then
                    areRowsIdentical = False
                    Exit For
                End If
            Next c
            
            If areRowsIdentical Then
                ws.Range(ws.Cells(i - 1, "P"), ws.Cells(i, "AF")).UnMerge
                For c = 16 To 32
                    ws.Range(ws.Cells(i - 1, c), ws.Cells(i, c)).Merge
                    ws.Range(ws.Cells(i - 1, c), ws.Cells(i, c)).VerticalAlignment = xlCenter
                Next c
                 ws.Cells(i, "O").ClearContents
            End If
        End If
    Next i: Application.DisplayAlerts = True
End Sub

Private Sub FinalizeSheet(ws As Worksheet)
' Applies final formatting (borders, autofit, alignment, font) to the sheet.
    Dim resultLastRow As Long, inputLastRow As Long, overallLastRow As Long, fullRange As Range
    MergeIdenticalResults ws ' Merge before final formatting
    
    inputLastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row: resultLastRow = ws.Cells(ws.Rows.Count, "P").End(xlUp).Row
    If inputLastRow > resultLastRow Then overallLastRow = inputLastRow Else overallLastRow = resultLastRow
    If overallLastRow < 2 Then overallLastRow = 2
    
    If overallLastRow > 1 Then
        Set fullRange = ws.Range("A2:AF" & overallLastRow)
        With ws.Range("O2:AF" & overallLastRow): .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: End With
        With ws.Range("A2:M" & overallLastRow): .Borders.LineStyle = xlContinuous: .Borders.Weight = xlThin: End With
        With fullRange: .VerticalAlignment = xlCenter: .HorizontalAlignment = xlLeft: End With
        ws.Range("O2:O" & overallLastRow).HorizontalAlignment = xlCenter
        ws.Range("AF2:AF" & overallLastRow).HorizontalAlignment = xlCenter
        With fullRange.Font: .Name = "Calibri": .Size = 11: End With
        Set fullRange = Nothing
    End If
    
    ' 1. Autofit all rows (ALT+H, O, A)
    ws.Rows.AutoFit
    
    ' 2. Autofit all columns (ALT+H, O, I)
    ws.Columns.AutoFit
    
    ' 3. Set Column B width (This MUST come AFTER Columns.AutoFit)
    ws.Columns("B").ColumnWidth = 40
    
    ' 4. Set Column Q width and WrapText (This MUST also come AFTER Columns.AutoFit)
    With ws.Columns("Q")
        .ColumnWidth = 40
        .WrapText = True
    End With
End Sub

Private Sub SortCollectionByLength(col As Collection)
' A simple bubble sort for a collection of Class1 objects
' Sorts DESCENDING (longest length first)
    Dim i As Long, j As Long
    Dim temp As Class1
    
    If col.Count < 2 Then Exit Sub
    
    For i = 1 To col.Count - 1
        For j = 1 To col.Count - i
            If col(j).Length < col(j + 1).Length Then
                ' Swap items
                Set temp = col(j)
                col.Remove j
                col.Add temp, After:=j
            End If
        Next j
    Next i
End Sub