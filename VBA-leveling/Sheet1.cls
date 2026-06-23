VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Dim OldValue As Variant
Private Sub Worksheet_SelectionChange(ByVal Target As Range)

    If Target.Cells.Count = 1 Then
        OldValue = Target.Value
    End If

End Sub

Private Sub Worksheet_Change(ByVal Target As Range)

    Application.EnableEvents = False

    ' =========================================
    ' BLOCK EDITING OF HEADERS / SIGMA / POINTS
    ' =========================================

    Dim protectedArea As Range
    Dim sigmaRow As Long

    sigmaRow = 8 + Val(Range("H3").Value) + 1

    Set protectedArea = Union( _
    Range("A8:H8"), _
    Range("A9:A300"), _
    Range("A" & sigmaRow & ":H" & sigmaRow) _
    )

    If Not Intersect(Target, protectedArea) Is Nothing Then
        Target.Value = OldValue
        Application.EnableEvents = True

        Exit Sub

    End If

    Dim numPoints As Variant
    Dim lastRow As Long
    Dim i As Long
    Dim r As Long

    Dim method As String
    Dim knownRow As Long

    Dim diff As Double
    Dim rAmt As Double
    Dim fAmt As Double

    Dim sumBS As Double
    Dim sumFS As Double
    Dim sumRise As Double
    Dim sumFall As Double

    Dim firstLvl As Double
    Dim lastLvl As Double

    Dim manualLevel As Variant
    Dim reading As Double
    Dim currentHPC As Variant

    Dim prevReading As Double
    Dim currentReading As Double
    Dim prevExists As Boolean
    Dim currentExists As Boolean
    
    ' Variables for validation, remarks and checks
    Dim hasBS As Boolean, hasIS As Boolean, hasFS As Boolean
    Dim countReadings As Integer
    Dim remarkCol As String
    Dim levelCol As String
    
    Dim countBS As Long, countFS As Long, countTP As Long, totalReadings As Long
    Dim sumIS As Double, sumAllLvlsExceptFirst As Double
    Dim leftSideCheck4 As Double, rightSideCheck4 As Double
    
    Dim activeHPC As Double
    Dim nextCell As Range
    
    Dim dataLastRow As Long
    
    If IsNumeric(Range("H3").Value) And Range("H3").Value > 0 Then
    numPoints = CLng(Range("H3").Value)
    lastRow = 8 + numPoints + 1
Else
    lastRow = 102
End If

dataLastRow = 8 + numPoints
sigmaRow = dataLastRow + 1

    ' Safe Sigma Character Definition
    Dim Sigma As String
    Sigma = ChrW(931)

    method = UCase(Replace(Trim(Range("F3").Value), " ", ""))
    
    ' Determine last row based on number of points
    If IsNumeric(Range("H3").Value) And Range("H3").Value > 0 Then
        lastRow = 8 + Range("H3").Value + 1
    Else
        lastRow = 102 ' Default fallback for protection
    End If

    ' Set dynamic columns based on method
    If method = "HPC" Or method = "H" Then
        levelCol = "F"
        remarkCol = "G"
    Else
        levelCol = "G"
        remarkCol = "H"
    End If

    ' =====================================================
    ' 0. STRICT PROTECTION & OUT-OF-TABLE BLOCKER
    ' =====================================================
    
    ' Dynamically set allowed boundaries based on method
    Dim allowedRange As Range
    If method = "HPC" Or method = "H" Then
        Set allowedRange = Union(Range("F3,H3"), Range("A8:G" & lastRow), Range("J7:O42"))
    Else
        Set allowedRange = Union(Range("F3,H3"), Range("A8:H" & lastRow), Range("J7:O42"))
    End If
    
    ' A. Block any entry completely outside the allowed ranges
    If Intersect(Target, allowedRange) Is Nothing Then
        Application.EnableEvents = False
        Set nextCell = Target.Offset(1, 0)
        Target.Value = OldValue
        On Error Resume Next
        nextCell.Select
        On Error GoTo 0
        Application.EnableEvents = True
        Exit Sub
    End If
    
    ' B. Protect Headers, Serial Numbers, Total Row, and Checks Area
    Dim protectedHeaders As Range
    If method = "HPC" Or method = "H" Then
        Set protectedHeaders = Range("A8:G8")
    Else
        Set protectedHeaders = Range("A8:H8")
    End If

    ' Restore checks area if edited
If Not Intersect(Target, Range("J7:O42")) Is Nothing Then
    Application.EnableEvents = False
    Target.Value = OldValue
    Application.EnableEvents = True
    Exit Sub
End If

If Not Intersect(Target, protectedHeaders) Is Nothing Or _
   Not Intersect(Target, Range("A9:A" & lastRow)) Is Nothing Or _
   (Target.Row = lastRow And Not Intersect(Target, Range("A" & lastRow & ":" & remarkCol & lastRow)) Is Nothing) Then
        
        Application.EnableEvents = True
        Exit Sub
End If


    ' C. Auto-erase and override manual edits in calculated columns
    If method = "HPC" Or method = "H" Then
        If Not Intersect(Target, Range("E9:E" & lastRow - 1)) Is Nothing Then
            Application.EnableEvents = False
            Target.Value = OldValue
            Target.Offset(1, 0).Select
            Application.EnableEvents = True
            Exit Sub
        End If
    ElseIf method = "RISE&FALL" Or method = "RISEANDFALL" Or method = "R" Then
         If Not Intersect(Target, Range("E9:F" & lastRow - 1)) Is Nothing Then
            Application.EnableEvents = False
            Target.Value = OldValue
            Target.Offset(1, 0).Select
            Application.EnableEvents = True
            Exit Sub
        End If
    End If

    ' D. RE-CALCULATION TRIGGER ON REMARK MANUAL EDIT
    Dim changedRemark As Boolean
    changedRemark = False
    If Not Intersect(Target, Range(remarkCol & "9:" & remarkCol & lastRow - 1)) Is Nothing Then
        changedRemark = True
    End If

    ' =====================================================
    ' 1. DRAW TABLE STRUCTURE & BLANK CHECKS
    ' =====================================================
    If Not Intersect(Target, Range("F3,H3")) Is Nothing Then

    Dim changedPoints As Boolean

    changedPoints = Not Intersect(Target, Range("H3")) Is Nothing
    Application.EnableEvents = False
    On Error GoTo CleanUp

    Dim oldLastRow As Long
    oldLastRow = Cells(Rows.Count, "A").End(xlUp).Row

    Dim newLastRow As Long

    Dim invalidLastRow As Boolean
invalidLastRow = False

If changedPoints Then

    If IsNumeric(Range("H3").Value) Then

        newLastRow = 8 + CLng(Range("H3").Value)

        If newLastRow < oldLastRow Then

            If Range("B" & oldLastRow).Value <> "" _
            Or Range("C" & oldLastRow).Value <> "" Then

                invalidLastRow = True

            End If

        End If

    End If

End If
    Range("A8:H102").ClearContents
    Range("A8:H102").Borders.LineStyle = xlNone
    Range("A8:H102").Interior.Color = xlNone

    Range("J9:O42").ClearContents
    Range("J9:O42").Font.Color = vbBlack
    Range("J9:O42").Font.Bold = False

    If Range("H3").Value <> "" Then

        numPoints = Range("H3").Value

        If IsNumeric(numPoints) And numPoints > 0 Then

            lastRow = 8 + numPoints + 1

            If method = "HPC" Or method = "H" Then

                Range("A8:G8").Value = Array("POINTS", "BS", "IS", "FS", "HPC", "Level", "Remark")

                With Range("A8:G8")
                    .Interior.Color = RGB(166, 201, 236)
                    .Font.Color = vbBlack
                End With

                With Range("A" & lastRow & ":G" & lastRow)
                    .Interior.Color = RGB(218, 233, 248)
                    .Font.Color = vbBlack
                End With

                Range("J7").Value = "CHECKS:"
                Range("J7").Font.Bold = True

                Range("J9").Value = "Check 1:"
                Range("J10").Value = "No. of BS = No. of FS"
                Range("J9").Font.Bold = True

                Range("J13").Value = "Check 2:"
                Range("J14").Value = "No. of Points + No. of TP = Total Readings"
                Range("J13").Font.Bold = True

                Range("J17").Value = "Check 3:"
                Range("J18").Value = Sigma & "BS - " & Sigma & "FS = Last Lvl - First Lvl"
                Range("J17").Font.Bold = True

                Range("J22").Value = "Check 4:"
                Range("J23").Value = Sigma & "IS + " & Sigma & "FS + " & Sigma & "Levels(Excl. 1st) = " & Sigma & "(HPC x Usage)"
                Range("J22").Font.Bold = True

            ElseIf method = "RISE&FALL" Or method = "RISEANDFALL" Or method = "R" Then

                Range("A8:H8").Value = Array("POINTS", "BS", "IS", "FS", "Rise", "Fall", "Level", "Remark")

                With Range("A8:H8")
                    .Interior.Color = RGB(166, 201, 236)
                    .Font.Color = vbBlack
                End With

                With Range("A" & lastRow & ":H" & lastRow)
                    .Interior.Color = RGB(218, 233, 248)
                    .Font.Color = vbBlack
                End With

                Range("J7").Value = "CHECKS:"
                Range("J7").Font.Bold = True

                Range("J9").Value = "Check 1:"
                Range("J10").Value = "No. of BS = No. of FS"
                Range("J9").Font.Bold = True

                Range("J13").Value = "Check 2:"
                Range("J14").Value = "No. of Points + No. of TP = Total Readings"
                Range("J13").Font.Bold = True

                Range("J17").Value = "Check 3:"
                Range("J18").Value = Sigma & "BS - " & Sigma & "FS = " & Sigma & "Rise - " & Sigma & "Fall = Last Lvl - First Lvl"
                Range("J17").Font.Bold = True

            Else

                Application.EnableEvents = True
                Exit Sub

            End If

            With Range("A9:A" & (lastRow - 1))
                .Interior.Color = RGB(218, 233, 248)
                .Font.Color = vbBlack
            End With

            For i = 1 To numPoints
                Range("A" & (8 + i)).Value = i
            Next i

            Range("A" & sigmaRow).Value = Sigma

            If method = "HPC" Or method = "H" Then

                Range("E" & lastRow).Value = "Check:"

                Range("B" & sigmaRow).Formula = "=SUM(B9:B" & lastRow - 1 & ")"
                Range("C" & sigmaRow).Formula = "=SUM(C9:C" & lastRow - 1 & ")"
                Range("D" & sigmaRow).Formula = "=SUM(D9:D" & lastRow - 1 & ")"

                Range("F" & lastRow).Formula = "=B" & lastRow & "-D" & lastRow

               With Range("A8:G" & lastRow)

    .Borders.LineStyle = xlContinuous
    .Borders.Weight = xlThin

    .HorizontalAlignment = xlCenter
    .VerticalAlignment = xlCenter

End With
            Else

                Range("B" & lastRow).Formula = "=SUM(B9:B" & lastRow - 1 & ")"
                Range("C" & lastRow).Formula = "=SUM(C9:C" & lastRow - 1 & ")"
                Range("D" & lastRow).Formula = "=SUM(D9:D" & lastRow - 1 & ")"

                Range("E" & lastRow).Formula = "=SUM(E9:E" & lastRow - 1 & ")"
                Range("F" & lastRow).Formula = "=SUM(F9:F" & lastRow - 1 & ")"

                Range("G" & lastRow).Formula = "=E" & lastRow & "-F" & lastRow

                With Range("A8:H" & lastRow).Borders
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                End With

            End If

        End If

    End If

   Call RestoreSavedData(lastRow)

If invalidLastRow = True Then

    MsgBox "Engineering Error: Last row must contain FS only!", _
    vbCritical, "Missing FS"

    Application.EnableEvents = True
    Exit Sub

End If
Calculate

Application.EnableEvents = True

Exit Sub
End If
    ' =====================================================
    ' 2. VALIDATION (Input Rules & Numeric Check)
    ' =====================================================
    
    ' =====================================================
' LEVEL VALIDATION
' =====================================================
If Not Intersect(Target, Range(levelCol & "9:" & levelCol & lastRow)) Is Nothing Then

    If Target.Value <> "" Then

        If Not IsNumeric(Target.Value) Then

            Application.EnableEvents = False

            Target.Value = OldValue

            Application.EnableEvents = True

            MsgBox "Engineering Error: Level values must be numeric only!", vbCritical, "Invalid Level Value"

            Exit Sub

        End If

    End If

End If

    If Not Intersect(Target, Range("B9:F102")) Is Nothing Then
    
    Application.EnableEvents = False

If method = "HPC" Or method = "H" Then

    Range("B" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("B9:B" & lastRow - 1))

    Range("C" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("C9:C" & lastRow - 1))

    Range("D" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("D9:D" & lastRow - 1))

Else

    Range("B" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("B9:B" & lastRow - 1))

    Range("C" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("C9:C" & lastRow - 1))

    Range("D" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("D9:D" & lastRow - 1))

    Range("E" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("E9:E" & lastRow - 1))

    Range("F" & lastRow).Value = _
    Application.WorksheetFunction.Sum(Range("F9:F" & lastRow - 1))

End If

Application.EnableEvents = True


        If Range("H3").Value <> "" Then
            numPoints = Range("H3").Value
            If IsNumeric(numPoints) And numPoints > 0 Then
                
                Dim targetRow As Long
                targetRow = Target.Row
                lastRow = 8 + numPoints
                
                If Target.Value <> "" Then
                    If Not IsNumeric(Target.Value) Then
                     Application.EnableEvents = False
                      Target.Value = OldValue
                      Application.EnableEvents = True
                        MsgBox "Syntax Error: Only numeric values and decimals(2 , 1.45)are allowed in this table!", vbCritical, "Invalid Data Type"
                        Exit Sub
                    End If
                End If
                
                hasBS = (Range("B" & targetRow).Value <> "")
                hasIS = (Range("C" & targetRow).Value <> "")
                hasFS = (Range("D" & targetRow).Value <> "")
                
                countReadings = 0
                If hasBS Then countReadings = countReadings + 1
                If hasIS Then countReadings = countReadings + 1
                If hasFS Then countReadings = countReadings + 1
                
                If countReadings > 0 Then
                    If countReadings = 3 Then
                        Application.EnableEvents = False
                        Target.Value = OldValue
                        Application.EnableEvents = True
                        MsgBox "Engineering Error: You cannot enter BS, IS, and FS together in the same row!", vbCritical, "Invalid Entry Combination"
                        Exit Sub
                    End If
                    
                   If hasIS And (hasBS Or hasFS) Then
    Application.EnableEvents = False
    Target.Value = OldValue
    Application.EnableEvents = True
    MsgBox "Engineering Error: Intermediate Sight (IS) must stand alone. It cannot be combined with BS or FS!", vbCritical, "Invalid Entry Combination"
    Exit Sub
End If

' =====================================
' FIRST ROW MUST CONTAIN BS ONLY
' =====================================

If targetRow = 9 Then

    If hasIS Or hasFS Then

        Application.EnableEvents = False

        Range("C" & targetRow).ClearContents
        Range("D" & targetRow).ClearContents

        Application.EnableEvents = True

        MsgBox "Engineering Error: First row must contain BS only!", _
        vbCritical, "Invalid First Row"

        Exit Sub

    End If

    If hasBS = False Then

        MsgBox "Engineering Error: First row must contain a BS reading!", _
        vbCritical, "Missing BS"

        Exit Sub

    End If

End If
                End If
                
                If targetRow = lastRow Then
                
    If hasBS Or hasIS Then

        Application.EnableEvents = False

        Range("B" & targetRow).Value = ""
        Range("C" & targetRow).Value = ""

        Application.EnableEvents = True

        MsgBox "Engineering Error: Last row must contain FS only!", vbCritical, "Invalid Last Row"

        Exit Sub

    End If

    If hasFS = False Then

        MsgBox "Engineering Error: Last row must contain a FS reading!", vbCritical, "Missing FS"

        Exit Sub

    End If
                End If
                
                If targetRow = dataLastRow Then
                
    If hasIS Or hasBS Then

        Application.EnableEvents = False

        Range("B" & targetRow).ClearContents
        Range("C" & targetRow).ClearContents
        Range("D" & targetRow).ClearContents

        Range(levelCol & targetRow).ClearContents
        Range(remarkCol & targetRow).ClearContents

        Application.EnableEvents = True

        MsgBox "Engineering Error: Last row must contain FS only!", vbCritical, "Invalid Last Row"

        Exit Sub

    End If

    If hasFS = False Then

        Application.EnableEvents = False

        Range("B" & targetRow).ClearContents
        Range("C" & targetRow).ClearContents
        Range("D" & targetRow).ClearContents

        Range(levelCol & targetRow).ClearContents
        Range(remarkCol & targetRow).ClearContents

        Application.EnableEvents = True

        MsgBox "Engineering Error: Last row must contain a FS reading!", vbCritical, "Missing FS"

        Exit Sub

    End If

End If
                
            End If
        End If
    End If

    ' =====================================================
    ' 3. ENGINEERING CALCULATIONS & REMARKS RESTORATION
    ' =====================================================
    If Not Intersect(Target, Range("B9:H102")) Is Nothing Or changedRemark Then
        If Range("H3").Value <> "" Then
            numPoints = Range("H3").Value

            If IsNumeric(numPoints) And numPoints > 0 Then
                lastRow = 8 + numPoints

                ' --- STRICT COMPLETENESS CHECK ---
                Dim isTableComplete As Boolean
                isTableComplete = True
                
                For r = 9 To lastRow
                    If Range("B" & r).Value = "" And Range("C" & r).Value = "" And Range("D" & r).Value = "" Then
                        isTableComplete = False
                        Exit For
                    End If
                Next r

                ' Find Benchmark Row precisely based on manual entry (Static Value)
                knownRow = 0
                
                If Not Intersect(Target, Range(levelCol & "9:" & levelCol & lastRow)) Is Nothing And Target.Value <> "" Then
                    knownRow = Target.Row
                Else
                   
                    For r = 9 To lastRow
                        If Range("B" & r & ":" & remarkCol & r).Interior.Color = RGB(220, 245, 220) Then
                            knownRow = r
                            Exit For
                        End If
                    Next r
                    
                    If knownRow = 0 Then
                        For r = 9 To lastRow
                            If Range(levelCol & r).Value <> "" And Range(levelCol & r).HasFormula = False Then
                                knownRow = r
                                Exit For
                            End If
                        Next r
                    End If
                    
                    If knownRow = 0 And Range(levelCol & "9").Value <> "" Then
                        knownRow = 9
                    End If
                End If

                ' --- INDEPENDENT ROW CELL CLEANUP ---
                Application.EnableEvents = False
                
                If Not Intersect(Target, Range("B9:D" & lastRow)) Is Nothing Then
                    Dim activeRow As Long
                    activeRow = Target.Row
                    
                    If Range("B" & activeRow).Value <> "" Or Range("C" & activeRow).Value <> "" Or Range("D" & activeRow).Value <> "" Then
                        If Range("B" & activeRow).Value <> "" And Range("D" & activeRow).Value <> "" Then
                            Range("B" & activeRow & ":" & levelCol & activeRow).Interior.Color = xlNone
                        ElseIf (Range("B" & activeRow).Value <> "" And Range("C" & activeRow).Value = "" And Range("D" & activeRow).Value = "") Or _
                               (Range("C" & activeRow).Value <> "" And Range("B" & activeRow).Value = "" And Range("D" & activeRow).Value = "") Or _
                               (Range("D" & activeRow).Value <> "" And Range("B" & activeRow).Value = "" And Range("C" & activeRow).Value = "") Then
                            Range("B" & activeRow & ":" & levelCol & activeRow).Interior.Color = xlNone
                        End If
                    End If
                End If
                
                For r = 9 To lastRow
                    Range("A" & r).Interior.Color = RGB(218, 233, 248)
                Next r
                Application.EnableEvents = True

                ' --- IF TABLE IS NOT COMPLETE ---
                If Not isTableComplete Then
                    If knownRow > 0 Then
                        Range("B" & knownRow & ":" & remarkCol & knownRow).Interior.Color = xlNone
                    End If
                    
                    If Not Intersect(Target, Range(levelCol & "9:" & levelCol & lastRow)) Is Nothing Or changedRemark Then
                        Application.EnableEvents = False
                        If Not Intersect(Target, Range(levelCol & "9:" & levelCol & lastRow)) Is Nothing Then Target.Value = ""
                        
                        For r = 9 To lastRow
                            Dim isRowTP As Boolean
                            isRowTP = (Range("B" & r).Value <> "" And Range("D" & r).Value <> "")
                            If r = knownRow And knownRow > 0 Then
                                If isRowTP Then Range(remarkCol & r).Value = "BM, TP" Else Range(remarkCol & r).Value = "BM"
                            ElseIf isRowTP Then
                                Range(remarkCol & r).Value = "TP"
                            Else
                                Range(remarkCol & r).Value = ""
                            End If
                        Next r
                        
                        For r = 10 To (lastRow - 1)
                            If Range("B" & r).Value <> "" And Range("D" & r).Value = "" And Range("C" & r).Value = "" Then
                                Range("D" & r).Interior.Color = RGB(255, 204, 204)
                            ElseIf Range("D" & r).Value <> "" And Range("B" & r).Value = "" And Range("C" & r).Value = "" Then
                                Range("B" & r).Interior.Color = RGB(255, 204, 204)
                            End If
                        Next r
                        Application.EnableEvents = True
                        
                        If Not changedRemark Then
                            MsgBox "Engineering Error: Please complete all field readings (BS, IS, FS) first, then enter the Level!", vbCritical, "Incomplete Points Data"
                        Else
                            On Error Resume Next
                            Target.Offset(1, 0).Select
                            On Error GoTo 0
                        End If
                    End If
                    Exit Sub
                End If
                
                If knownRow = 0 Then Exit Sub

                Application.EnableEvents = False
                manualLevel = Range(levelCol & knownRow).Value

                ' -------------------------------------------------
                ' BLOCK A: HPC METHOD CODE
                ' -------------------------------------------------
                If method = "HPC" Or method = "H" Then
                    For r = 9 To lastRow
                        Range("E" & r).Value = ""
                        If r <> knownRow Then Range("F" & r).Value = ""
                    Next r

                    reading = 0
                    If Range("B" & knownRow).Value <> "" Then
                        reading = Range("B" & knownRow).Value
                    ElseIf Range("C" & knownRow).Value <> "" Then
                        reading = Range("C" & knownRow).Value
                    ElseIf Range("D" & knownRow).Value <> "" Then
                        reading = Range("D" & knownRow).Value
                    End If

                    currentHPC = manualLevel + reading
                    Range("E" & knownRow).Value = currentHPC

                    For r = knownRow To lastRow
                        If Range("F" & r).Value <> "" And Range("B" & r).Value <> "" Then
                            currentHPC = Range("F" & r).Value + Range("B" & r).Value
                            Range("E" & r).Value = currentHPC
                        End If
                        If currentHPC <> "" Then
                            If Range("E" & r).Value = "" And (Range("B" & r).Value <> "" Or Range("C" & r).Value <> "" Or Range("D" & r).Value <> "") Then
                                Range("E" & r).Value = currentHPC
                            End If
                            If r > knownRow And Range("F" & r).Value = "" Then
                                If Range("C" & r).Value <> "" Then
                                    Range("F" & r).Value = currentHPC - Range("C" & r).Value
                                ElseIf Range("D" & r).Value <> "" Then
                                    Range("F" & r).Value = currentHPC - Range("D" & r).Value
                                End If
                            End If
                            If Range("F" & r).Value <> "" And Range("B" & r).Value <> "" Then
                                currentHPC = Range("F" & r).Value + Range("B" & r).Value
                                Range("E" & r).Value = currentHPC
                            End If
                        End If
                    Next r

                    lastLvl = Range("F" & lastRow).Value
                    sumBS = Application.WorksheetFunction.Sum(Range("B9:B" & lastRow))
                    sumFS = Application.WorksheetFunction.Sum(Range("D9:D" & lastRow))
                    firstLvl = lastLvl - sumBS + sumFS
                    Range("F9").Value = Round(firstLvl, 2)
                    Range("F" & knownRow).Value = manualLevel

                    currentHPC = ""
                    For r = 9 To lastRow
                        If Range("F" & r).Value <> "" And Range("B" & r).Value <> "" Then
                            currentHPC = Range("F" & r).Value + Range("B" & r).Value
                            Range("E" & r).Value = currentHPC
                        End If
                        If currentHPC <> "" Then
                            If Range("E" & r).Value = "" Then Range("E" & r).Value = currentHPC
                            If r > 9 And Range("F" & r).Value = "" Then
                                If Range("C" & r).Value <> "" Then
                                    Range("F" & r).Value = currentHPC - Range("C" & r).Value
                                Else
                                    Range("F" & r).Value = currentHPC - Range("D" & r).Value
                                End If
                            End If
                            If Range("F" & r).Value <> "" And Range("B" & r).Value <> "" Then
                                currentHPC = Range("F" & r).Value + Range("B" & r).Value
                                Range("E" & r).Value = currentHPC
                            End If
                        End If
                    Next r
                    For r = 9 To lastRow
                        If Range("B" & r).Value = "" Then Range("E" & r).Value = ""
                    Next r

                ' -------------------------------------------------
                ' BLOCK B: RISE & FALL METHOD CODE
                ' -------------------------------------------------
                ElseIf method = "RISE&FALL" Or method = "RISEANDFALL" Or method = "R" Then
                    For r = 9 To lastRow
                        Range("E" & r).Value = ""
                        Range("F" & r).Value = ""
                        If r <> knownRow Then Range("G" & r).Value = ""
                    Next r

                    prevExists = False
                    For r = 9 To lastRow
                        currentExists = False
                        If Range("D" & r).Value <> "" Then
                            currentReading = Range("D" & r).Value
                            currentExists = True
                        ElseIf Range("C" & r).Value <> "" Then
                            currentReading = Range("C" & r).Value
                            currentExists = True
                        ElseIf Range("B" & r).Value <> "" Then
                            currentReading = Range("B" & r).Value
                            currentExists = True
                        End If

                        If prevExists And currentExists Then
                            diff = prevReading - currentReading
                            If diff > 0 Then
                                Range("E" & r).Value = Round(diff, 2)
                            ElseIf diff < 0 Then
                                Range("F" & r).Value = Round(Abs(diff), 2)
                            End If
                        End If

                        If Range("B" & r).Value <> "" Then
                            prevReading = Range("B" & r).Value
                            prevExists = True
                        ElseIf currentExists Then
                            prevReading = currentReading
                            prevExists = True
                        End If
                    Next r

                    Range("E9").Value = ""
                    Range("F9").Value = ""

                    For r = knownRow + 1 To lastRow
                        If Range("G" & (r - 1)).Value <> "" Then
                            rAmt = 0: fAmt = 0
                            If Range("E" & r).Value <> "" Then rAmt = Range("E" & r).Value
                            If Range("F" & r).Value <> "" Then fAmt = Range("F" & r).Value
                            Range("G" & r).Value = Round(Range("G" & (r - 1)).Value + rAmt - fAmt, 2)
                        End If
                    Next r

                    lastLvl = Range("G" & lastRow).Value
                    sumRise = Application.WorksheetFunction.Sum(Range("E9:E" & lastRow))
                    sumFall = Application.WorksheetFunction.Sum(Range("F9:F" & lastRow))
                    firstLvl = lastLvl - sumRise + sumFall
                    Range("G9").Value = Round(firstLvl, 2)
                    Range("G" & knownRow).Value = manualLevel

                    For r = 10 To lastRow
                        rAmt = 0: fAmt = 0
                        If Range("E" & r).Value <> "" Then rAmt = Range("E" & r).Value
                        If Range("F" & r).Value <> "" Then fAmt = Range("F" & r).Value
                        If Range("G" & (r - 1)).Value <> "" Then
                            Range("G" & r).Value = Round(Range("G" & (r - 1)).Value + rAmt - fAmt, 2)
                        End If
                    Next r
                End If

                ' -------------------------------------------------
                ' BLOCK C: AUTOMATED OVERRIDE & RESTORE REMARKS
                ' -------------------------------------------------
                Range(remarkCol & "9:" & remarkCol & lastRow).Value = ""
                
                For r = 9 To lastRow
                    Dim isTP As Boolean
                    isTP = (Range("B" & r).Value <> "" And Range("D" & r).Value <> "")
                    
                    If Range("B" & r).Value <> "" Then countBS = countBS + 1: totalReadings = totalReadings + 1
                    If Range("C" & r).Value <> "" Then totalReadings = totalReadings + 1
                    If Range("D" & r).Value <> "" Then countFS = countFS + 1: totalReadings = totalReadings + 1
                    If isTP Then countTP = countTP + 1

                    If r = knownRow Then
                        If isTP Then Range(remarkCol & r).Value = "BM, TP" Else Range(remarkCol & r).Value = "BM"
                    Else
                        If isTP Then Range(remarkCol & r).Value = "TP"
                    End If
                Next r
                
                ' =========================
' REFRESH SIGMA ROW
' =========================

If method = "HPC" Or method = "H" Then

    Range("B" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("B9:B" & lastRow))

    Range("C" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("C9:C" & lastRow))

    Range("D" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("D9:D" & lastRow))

    Range("F" & lastRow + 1).Value = _
        Range("B" & lastRow + 1).Value - Range("D" & lastRow + 1).Value

Else

    Range("B" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("B9:B" & lastRow))

    Range("C" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("C9:C" & lastRow))

    Range("D" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("D9:D" & lastRow))

    Range("E" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("E9:E" & lastRow))

    Range("F" & lastRow + 1).Value = _
        Application.WorksheetFunction.Sum(Range("F9:F" & lastRow))

    Range("G" & lastRow + 1).Value = _
        Range("E" & lastRow + 1).Value - Range("F" & lastRow + 1).Value

End If

                ' -------------------------------------------------
                ' BLOCK D: POPULATING VALUE INJECTIONS & CHECKS AREA
                ' -------------------------------------------------
                sumBS = Application.WorksheetFunction.Sum(Range("B9:B" & lastRow))
                sumFS = Application.WorksheetFunction.Sum(Range("D9:D" & lastRow))
                firstLvl = Range(levelCol & "9").Value
                lastLvl = Range(levelCol & lastRow).Value

                Dim isEverythingValid As Boolean
                isEverythingValid = True

                If method = "RISE&FALL" Or method = "RISEANDFALL" Or method = "R" Then
                    sumRise = Application.WorksheetFunction.Sum(Range("E9:E" & lastRow))
                    sumFall = Application.WorksheetFunction.Sum(Range("F9:F" & lastRow))
                    
                    Range("J11").Value = countBS & " = " & countFS
                    If countBS = countFS Then Range("J9").Font.Color = RGB(0, 150, 0) Else Range("J9").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                    
                    Range("J15").Value = numPoints & " + " & countTP & " = " & totalReadings
                    If (numPoints + countTP) = totalReadings Then Range("J13").Font.Color = RGB(0, 150, 0) Else Range("J13").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                    
                    Range("J19").Value = "(" & Format(sumBS, "0.00") & " - " & Format(sumFS, "0.00") & ") = (" & Format(sumRise, "0.00") & " - " & Format(sumFall, "0.00") & ") = (" & Format(lastLvl, "0.00") & " - " & Format(firstLvl, "0.00") & ")"
                    Range("J20").Value = Format(sumBS - sumFS, "0.00") & " = " & Format(sumRise - sumFall, "0.00") & " = " & Format(lastLvl - firstLvl, "0.00")
                    
                    Dim c3Valid As Boolean
                    c3Valid = (Abs((sumBS - sumFS) - (sumRise - sumFall)) < 0.02) And (Abs((sumRise - sumFall) - (lastLvl - firstLvl)) < 0.02)
                    If c3Valid Then Range("J17").Font.Color = RGB(0, 150, 0) Else Range("J17").Font.Color = RGB(255, 0, 0): isEverythingValid = False

                Else ' HPC Method
                    sumIS = Application.WorksheetFunction.Sum(Range("C9:C" & lastRow))
                    
                    sumAllLvlsExceptFirst = 0
                    For r = 10 To lastRow
                        sumAllLvlsExceptFirst = sumAllLvlsExceptFirst + Range("F" & r).Value
                    Next r
                    leftSideCheck4 = sumIS + sumFS + sumAllLvlsExceptFirst
                    
                    rightSideCheck4 = 0
                    activeHPC = 0
                    
                    For r = 9 To lastRow
                        If Range("E" & r).Value <> "" Then activeHPC = Range("E" & r).Value
                        If r < lastRow Then
                            If Range("C" & (r + 1)).Value <> "" Or Range("D" & (r + 1)).Value <> "" Then
                                rightSideCheck4 = rightSideCheck4 + activeHPC
                            End If
                        End If
                    Next r

                    Range("J11").Value = countBS & " = " & countFS
                    If countBS = countFS Then Range("J9").Font.Color = RGB(0, 150, 0) Else Range("J9").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                    
                    Range("J15").Value = numPoints & " + " & countTP & " = " & totalReadings
                    If (numPoints + countTP) = totalReadings Then Range("J13").Font.Color = RGB(0, 150, 0) Else Range("J13").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                    
                    Range("J19").Value = "(" & Format(sumBS, "0.00") & " - " & Format(sumFS, "0.00") & ") = (" & Format(lastLvl, "0.00") & " - " & Format(firstLvl, "0.00") & ")"
                    Range("J20").Value = Format(sumBS - sumFS, "0.00") & " = " & Format(lastLvl - firstLvl, "0.00")
                    If Abs((sumBS - sumFS) - (lastLvl - firstLvl)) < 0.02 Then Range("J17").Font.Color = RGB(0, 150, 0) Else Range("J17").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                    
                    Range("J24").Value = "(" & Format(sumIS, "0.00") & " + " & Format(sumFS, "0.00") & " + " & Format(sumAllLvlsExceptFirst, "0.00") & ") = " & Format(rightSideCheck4, "0.00")
                    Range("J25").Value = Format(leftSideCheck4, "0.00") & " = " & Format(rightSideCheck4, "0.00")
                    If Abs(leftSideCheck4 - rightSideCheck4) < 0.02 Then Range("J22").Font.Color = RGB(0, 150, 0) Else Range("J22").Font.Color = RGB(255, 0, 0): isEverythingValid = False
                End If

                ' --- Apply Final Row Green Formatting OR Keep Red Error Formatting Only ---
                If isEverythingValid Then
                    For r = 9 To lastRow
                        Range("B" & r & ":" & remarkCol & r).Interior.Color = xlNone
                    Next r
                    Range("B" & knownRow & ":" & remarkCol & knownRow).Interior.Color = RGB(220, 245, 220)
                Else
                    If method = "HPC" Or method = "H" Then
                        Range("E9:F" & lastRow).ClearContents
                    Else
                        Range("E9:G" & lastRow).ClearContents
                    End If
                    Range("J11,J15,J19,J20,J24,J25").ClearContents
                    Range("B" & knownRow & ":" & remarkCol & knownRow).Interior.Color = xlNone
                    
                    For r = 10 To (lastRow - 1)
                        If Range("B" & r).Value <> "" And Range("D" & r).Value = "" And Range("C" & r).Value = "" Then
                            Range("D" & r).Interior.Color = RGB(255, 204, 204)
                        ElseIf Range("D" & r).Value <> "" And Range("B" & r).Value = "" And Range("C" & r).Value = "" Then
                            Range("B" & r).Interior.Color = RGB(255, 204, 204)
                        End If
                    Next r
                End If

                If changedRemark Then
                    On Error Resume Next
                    Target.Offset(1, 0).Select
                    On Error GoTo 0
                End If

                Application.EnableEvents = True
            End If
        End If
    End If
    Exit Sub
CleanUp:
    Application.EnableEvents = True
End Sub
