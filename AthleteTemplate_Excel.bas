Attribute VB_Name = "PowerliftingDays"
' Powerlifting Block Template - show/hide training days (Microsoft Excel)
' Install: save the workbook as .xlsm, press Alt+F11, File > Import File... and pick this .bas.
' Run "ApplyTrainingDays" (Alt+F8) after changing Training Days per Week, or call it from
' the Configuration sheet's Worksheet_Change event for automatic updates:
'   Private Sub Worksheet_Change(ByVal Target As Range)
'       If Not Intersect(Target, Range("TrainingDays")) Is Nothing Then ApplyTrainingDays
'   End Sub
Option Explicit

Private Const GRID_START As Long = 39
Private Const BLOCK_ROWS As Long = 38
Private Const MAX_DAYS As Long = 7

Public Sub ApplyTrainingDays()
    Dim days As Long, d As Long, w As Long, startRow As Long
    days = Val(ThisWorkbook.Names("TrainingDays").RefersToRange.Value)
    If days < 1 Or days > MAX_DAYS Then days = MAX_DAYS
    Application.ScreenUpdating = False
    For w = 1 To 4
        With ThisWorkbook.Worksheets("Week " & w)
            For d = 1 To MAX_DAYS
                startRow = GRID_START + (d - 1) * BLOCK_ROWS
                .Rows(startRow & ":" & (startRow + BLOCK_ROWS - 1)).Hidden = (d > days)
            Next d
        End With
    Next w
    Application.ScreenUpdating = True
End Sub
