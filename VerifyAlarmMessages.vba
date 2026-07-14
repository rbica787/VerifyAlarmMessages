Option Explicit

Public Sub VerifyAlarmMessages()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim cellText As String
    Dim alarmSuffix As String

    Set ws = ActiveSheet

    'Only run on Alarm Object sheets.
    If StrComp(Trim$(CStr(ws.Range("A4").Value)), "Alarm Object", vbTextCompare) <> 0 Then
        MsgBox "This worksheet is not an Alarm Object sheet." & vbCrLf & _
               "Cell A4 must contain 'Alarm Object'.", _
               vbInformation, "Nothing to Process"
        Exit Sub
    End If

    alarmSuffix = " ALARM"

    'Find the last populated row in column AC.
    lastRow = ws.Cells(ws.Rows.Count, "AC").End(xlUp).Row

    If lastRow < 6 Then
        MsgBox "No content was found in column AC starting at row 6.", _
               vbExclamation, "Nothing to Process"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    On Error GoTo ErrorHandler

    For r = 6 To lastRow

        If Not IsError(ws.Cells(r, "AC").Value) Then

            cellText = Trim$(CStr(ws.Cells(r, "AC").Value))

            If Len(cellText) > 0 Then

                'Add " ALARM" if it is not already present.
                If Len(cellText) < Len(alarmSuffix) Or _
                   StrComp(Right$(cellText, Len(alarmSuffix)), _
                           alarmSuffix, vbTextCompare) <> 0 Then

                    cellText = cellText & alarmSuffix
                    ws.Cells(r, "AC").Value = cellText

                End If

                'Populate columns AF and AG.
                ws.Cells(r, "AF").Value = cellText & " RETURNED TO NORMAL"
                ws.Cells(r, "AG").Value = cellText & " FAULT"

            End If

        End If

    Next r

CleanExit:

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    Exit Sub

ErrorHandler:

    MsgBox "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Macro Error"

    Resume CleanExit

End Sub

