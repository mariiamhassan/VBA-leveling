Attribute VB_Name = "Module1"
Option Explicit

' =========================================================
' CREATE STORAGE SHEET
' =========================================================
Sub CreateStorageSheet()

    Dim sh As Worksheet
    Dim existsSheet As Boolean

    existsSheet = False

    For Each sh In ThisWorkbook.Worksheets

        If sh.Name = "SAVE_DATA" Then
            existsSheet = True
            Exit For
        End If

    Next sh

    If existsSheet = False Then

        Set sh = ThisWorkbook.Worksheets.Add

        sh.Name = "SAVE_DATA"

        sh.Visible = xlSheetVeryHidden

    End If

End Sub

' =========================================================
' SAVE BUTTON
' =========================================================
Sub SaveData()

    Dim ws As Worksheet
    Dim saveWS As Worksheet

    Dim numPoints As Long
    Dim lastRow As Long
    Dim oldLastRow As Long

    Dim r As Long
    Dim rCheck As Long

    Dim hasError As Boolean

    Set ws = ActiveSheet

    On Error Resume Next
    Set saveWS = ThisWorkbook.Worksheets("SAVE_DATA")

    If saveWS Is Nothing Then

        Set saveWS = ThisWorkbook.Worksheets.Add
        saveWS.Name = "SAVE_DATA"
        saveWS.Visible = xlSheetVeryHidden

    End If

    On Error GoTo 0

    numPoints = ws.Range("H3").Value

    lastRow = 8 + numPoints

    hasError = False

    ' =====================================
    ' CHECK DELETED ROWS AFTER REDUCING POINTS
    ' =====================================

    oldLastRow = saveWS.Cells(saveWS.Rows.Count, "A").End(xlUp).Row

    If oldLastRow > lastRow Then
        For rCheck = lastRow + 1 To oldLastRow

            If ws.Range("B" & rCheck).Value <> "" _
            Or ws.Range("C" & rCheck).Value <> "" _
            Or ws.Range("H" & rCheck).Value = "TP" Then

                hasError = True

                ws.Range("B" & rCheck & ":H" & rCheck).ClearContents

            End If

        Next rCheck

    End If



    ' =====================================
    ' LAST ROW MUST CONTAIN FS ONLY
    ' =====================================

    If ws.Range("D" & lastRow).Value = "" Then

        hasError = True

    End If

    If ws.Range("B" & lastRow).Value <> "" _
    Or ws.Range("C" & lastRow).Value <> "" Then

        hasError = True

        ws.Range("B" & lastRow & ":H" & lastRow).ClearContents

    End If

    ' =====================================
    ' SHOW ERROR AFTER FIXING TABLE
    ' =====================================

    If hasError = True Then

        MsgBox "Engineering Error: Last row must contain FS only!", _
        vbCritical, "Invalid Last Row"

    End If

    Application.EnableEvents = False

    saveWS.Cells.ClearContents

    ' Save metadata
    saveWS.Range("A1").Value = ws.Range("F3").Value
    saveWS.Range("B1").Value = ws.Range("H3").Value

    ' Save readings
    For r = 9 To lastRow

        saveWS.Range("A" & r).Value = ws.Range("B" & r).Value
        saveWS.Range("B" & r).Value = ws.Range("C" & r).Value
        saveWS.Range("C" & r).Value = ws.Range("D" & r).Value

    Next r

    ' Clear old extra rows
    For r = lastRow + 1 To 300

        saveWS.Range("A" & r).ClearContents
        saveWS.Range("B" & r).ClearContents
        saveWS.Range("C" & r).ClearContents

    Next r

    Application.EnableEvents = True

End Sub
' =========================================================
' RESTORE SAVED DATA
' =========================================================
Sub RestoreSavedData(ByVal lastRow As Long)

    Dim ws As Worksheet
    Dim saveWS As Worksheet
    Dim r As Long

    Set ws = ActiveSheet

    On Error Resume Next
    Set saveWS = ThisWorkbook.Worksheets("SAVE_DATA")

    If saveWS Is Nothing Then Exit Sub

    On Error GoTo 0

    Application.EnableEvents = False

    For r = 9 To lastRow

        ws.Range("B" & r).Value = saveWS.Range("A" & r).Value
        ws.Range("C" & r).Value = saveWS.Range("B" & r).Value
        ws.Range("D" & r).Value = saveWS.Range("C" & r).Value

    Next r

    For r = lastRow + 1 To 300

        ws.Range("B" & r).ClearContents
        ws.Range("C" & r).ClearContents
        ws.Range("D" & r).ClearContents

    Next r

    Application.EnableEvents = True

End Sub

' =========================================================
' RESET BUTTON
' =========================================================
Sub ResetButton_Click()

    Dim ws As Worksheet
    Dim saveWS As Worksheet

    Set ws = ActiveSheet

    Call CreateStorageSheet

    Set saveWS = ThisWorkbook.Worksheets("SAVE_DATA")

    Application.EnableEvents = False

    On Error Resume Next

    ws.Range("B9:H299").ClearContents

    ws.Range("B9:H299").Interior.Color = xlNone

    ws.Range("J11:J25").ClearContents

    ws.Range("J9").Font.Color = vbBlack
    ws.Range("J13").Font.Color = vbBlack
    ws.Range("J17").Font.Color = vbBlack
    ws.Range("J22").Font.Color = vbBlack

    saveWS.Cells.ClearContents

    ws.Range("H3").Value = 1

    Application.EnableEvents = True

    ws.Range("H3").Value = ws.Range("H3").Value

End Sub





