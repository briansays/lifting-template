Attribute VB_Name = "PowerliftingDays"
' Powerlifting Block Template - show/hide rows and reset data (Microsoft Excel)
' Template version 2.0 (must match Configuration!B3)
' Install: save the workbook as .xlsm, press Alt+F11, File > Import File... and pick this .bas.
' Macros (Alt+F8):
'   ApplyTrainingDays   run after changing Training Days per Week or Exercises per Day
'   ResetLoggedData     clears what the athlete typed on Week 1-4
'   ResetTrainingBlock  clears the protocol, prescribed loads and logged data
' For automatic updates, add this to the Configuration sheet's code module:
'   Private Sub Worksheet_Change(ByVal Target As Range)
'       If Not Intersect(Target, Range("TrainingDays,ExercisesPerDay")) Is Nothing Then ApplyTrainingDays
'   End Sub
Option Explicit

Private Const MAX_DAYS As Long = 7
Private Const MAX_EXERCISES As Long = 8
Private Const SETS_PER_SLOT As Long = 5
Private Const GRID_START As Long = 39
Private Const HEAD_ROWS As Long = 2
Private Const SLOT_ROWS As Long = 7
Private Const BLOCK_ROWS As Long = 59
Private Const PROTOCOL_START As Long = 142
Private Const PROTOCOL_DAY As Long = 40

Private Function Setting(ByVal nm As String, ByVal maxVal As Long) As Long
    Setting = Val(ThisWorkbook.Names(nm).RefersToRange.Value)
    If Setting < 1 Or Setting > maxVal Then Setting = maxVal
End Function

Public Sub ApplyTrainingDays()
    Dim days As Long, slots As Long, w As Long
    days = Setting("TrainingDays", MAX_DAYS)
    slots = Setting("ExercisesPerDay", MAX_EXERCISES)
    Application.ScreenUpdating = False
    For w = 1 To 4
        ShowGrid ThisWorkbook.Worksheets("Week " & w), GRID_START, BLOCK_ROWS, HEAD_ROWS, SLOT_ROWS, days, slots
    Next w
    ShowGrid ThisWorkbook.Worksheets("Configuration"), PROTOCOL_START, PROTOCOL_DAY, 0, SETS_PER_SLOT, days, slots
    Application.ScreenUpdating = True
End Sub

Private Sub ShowGrid(ByVal ws As Worksheet, ByVal first As Long, ByVal dayRows As Long, ByVal headRows As Long, _
                     ByVal slotRows As Long, ByVal days As Long, ByVal slots As Long)
    Dim d As Long, r As Long
    ws.Rows(first & ":" & (first + MAX_DAYS * dayRows - 1)).Hidden = False
    If slots < MAX_EXERCISES Then
        For d = 0 To days - 1
            r = first + d * dayRows + headRows + slots * slotRows
            ws.Rows(r & ":" & (r + (MAX_EXERCISES - slots) * slotRows - 1)).Hidden = True
        Next d
    End If
    If days < MAX_DAYS Then ws.Rows((first + days * dayRows) & ":" & (first + MAX_DAYS * dayRows - 1)).Hidden = True
End Sub

Private Sub ClearWeeks(ByVal firstCol As String)
    Dim w As Long, d As Long, s As Long, top As Long, head As Long
    For w = 1 To 4
        With ThisWorkbook.Worksheets("Week " & w)
            If w > 1 Then .Range("B4:T4").ClearContents
            For d = 0 To MAX_DAYS - 1
                top = GRID_START + d * BLOCK_ROWS
                .Range("J" & top).ClearContents
                .Range("M" & top).ClearContents
                For s = 0 To MAX_EXERCISES - 1
                    head = top + HEAD_ROWS + s * SLOT_ROWS
                    .Range(firstCol & (head + 1) & ":M" & (head + SETS_PER_SLOT)).ClearContents
                    .Range("B" & (head + SETS_PER_SLOT + 1) & ":T" & (head + SETS_PER_SLOT + 1)).ClearContents
                Next s
            Next d
        End With
    Next w
End Sub

Private Sub Quiet(ByVal isOn As Boolean)
    Application.ScreenUpdating = Not isOn
    Application.EnableEvents = Not isOn
    Application.Calculation = IIf(isOn, xlCalculationManual, xlCalculationAutomatic)
End Sub

Public Sub ResetLoggedData()
    If MsgBox("Clear every logged load, set, rep, time and RPE, plus notes, bodyweight and session RPE on Week 1-4?" & vbCrLf & vbCrLf & _
              "The protocol, prescribed loads and Week 1 carry-in stay. A macro cannot be undone: save a copy first.", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Reset logged athlete data") <> vbYes Then Exit Sub
    Quiet True
    ClearWeeks "J"
    Quiet False
End Sub

Public Sub ResetTrainingBlock()
    Dim lastRow As Long, r As Long, carry As Boolean
    If MsgBox("Clear the block protocol (with overrides and coach notes), all prescribed loads and all logged data?" & vbCrLf & vbCrLf & _
              "The profile, schedule, weekly plan, settings, exercise library and RPE chart stay. A macro cannot be undone: save a copy first.", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Reset training block") <> vbYes Then Exit Sub
    carry = (MsgBox("Also clear the Week 1 carry-in?" & vbCrLf & "Choose No if you already pasted the starting inputs from the last block.", _
                    vbYesNo + vbQuestion + vbDefaultButton2, "Reset training block") = vbYes)
    Quiet True
    ClearWeeks "I"
    lastRow = PROTOCOL_START + MAX_DAYS * PROTOCOL_DAY - 1
    With ThisWorkbook.Worksheets("Configuration")
        .Range("D" & PROTOCOL_START & ":K" & lastRow).ClearContents
        .Range("P" & PROTOCOL_START & ":AB" & lastRow).ClearContents
        For r = PROTOCOL_START To lastRow Step SETS_PER_SLOT
            .Range("C" & r).ClearContents
        Next r
    End With
    If carry Then
        ThisWorkbook.Worksheets("Week 1").Range("C8:F37").ClearContents
        ThisWorkbook.Worksheets("Week 1").Range("B4:T4").ClearContents
    End If
    Quiet False
End Sub
