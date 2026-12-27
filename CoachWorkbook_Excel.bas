Attribute VB_Name = "CoachImport"
' Powerlifting Coach Workbook - import lifter workbooks (Microsoft Excel)
' Template version 2.0 (must match Configuration!B3 in this workbook and in the lifter workbooks)
' Install: save the coach workbook as .xlsm, Alt+F11, File > Import File..., pick this .bas.
' Run ImportLifterWorkbooks (Alt+F8) and multi-select one or more lifter .xlsx/.xlsm files.
' For every lifter + block found, existing rows for that lifter + block in the coach Data tab
' are replaced, so re-importing mid-block refreshes it. Only Week 1-4 rows that were
' prescribed or logged are imported. Lifter files must have been opened & saved in Excel
' (or Google Sheets) at least once so their formula values exist.
Option Explicit

Private Const FIRST_ROW As Long = 5
Private Const NCOLS As Long = 46          ' A:AT
Private Const TEMPLATE_VERSION As Double = 2
Private Const C_WEEK As Long = 2, C_LOGGED As Long = 26, C_PRESC As Long = 27
Private Const C_LIFTER As Long = 36, C_BLOCK As Long = 37, C_VERSION As Long = 46

Public Sub ImportLifterWorkbooks()
    Dim files As Variant, fn As Variant, src As Workbook, arr As Variant
    Dim dst As Worksheet, keys As Object, rowsOut As Collection
    Dim i As Long, j As Long, lastSrc As Long, lastDst As Long, n As Long, k As String, oldRows As Long
    files = Application.GetOpenFilename("Excel Files (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , "Select lifter workbook(s)", , True)
    If Not IsArray(files) Then Exit Sub
    Set dst = ThisWorkbook.Worksheets("Data")
    Set keys = CreateObject("Scripting.Dictionary")
    Set rowsOut = New Collection
    Application.ScreenUpdating = False
    For Each fn In files
        Set src = Workbooks.Open(CStr(fn), ReadOnly:=True, UpdateLinks:=False)
        With src.Worksheets("Data")
            lastSrc = .Cells(.Rows.Count, C_LIFTER).End(xlUp).Row
            If lastSrc >= FIRST_ROW Then arr = .Range(.Cells(FIRST_ROW, 1), .Cells(lastSrc, NCOLS)).Value Else arr = Empty
        End With
        src.Close SaveChanges:=False
        If Not IsEmpty(arr) Then
            For i = 1 To UBound(arr, 1)
                If Val(arr(i, C_WEEK)) > 0 And (Val(arr(i, C_LOGGED)) = 1 Or Val(arr(i, C_PRESC)) = 1) And CStr(arr(i, C_LIFTER)) <> "" Then
                    Dim one() As Variant: ReDim one(1 To NCOLS)
                    For j = 1 To NCOLS: one(j) = arr(i, j): Next j
                    If IsEmpty(one(C_VERSION)) Then one(C_VERSION) = 1   ' version 1 workbooks have no version column
                    If Val(one(C_VERSION)) <> TEMPLATE_VERSION Then oldRows = oldRows + 1
                    rowsOut.Add one
                    k = CStr(arr(i, C_LIFTER)) & "|" & CStr(arr(i, C_BLOCK))
                    If Not keys.Exists(k) Then keys.Add k, True
                End If
            Next i
        End If
    Next fn
    ' merge: keep existing rows whose lifter+block is not being re-imported, then append incoming
    Dim existing As Variant, outArr() As Variant, keep As Long, total As Long, v As Variant
    lastDst = dst.Cells(dst.Rows.Count, C_LIFTER).End(xlUp).Row
    If lastDst >= FIRST_ROW Then existing = dst.Range(dst.Cells(FIRST_ROW, 1), dst.Cells(lastDst, NCOLS)).Value
    total = rowsOut.Count
    If Not IsEmpty(existing) Then total = total + UBound(existing, 1)
    If total = 0 Then GoTo done
    ReDim outArr(1 To total, 1 To NCOLS)
    keep = 0
    If Not IsEmpty(existing) Then
        For i = 1 To UBound(existing, 1)
            k = CStr(existing(i, C_LIFTER)) & "|" & CStr(existing(i, C_BLOCK))
            If CStr(existing(i, C_LIFTER)) <> "" And Not keys.Exists(k) Then
                keep = keep + 1
                For j = 1 To NCOLS: outArr(keep, j) = existing(i, j): Next j
            End If
        Next i
    End If
    n = 0
    For Each v In rowsOut
        n = n + 1
        For j = 1 To NCOLS: outArr(keep + n, j) = v(j): Next j
    Next v
    If lastDst >= FIRST_ROW Then dst.Range(dst.Cells(FIRST_ROW, 1), dst.Cells(lastDst, NCOLS)).ClearContents
    dst.Range(dst.Cells(FIRST_ROW, 1), dst.Cells(FIRST_ROW + keep + n - 1, NCOLS)).Value = outArr
done:
    Application.ScreenUpdating = True
    MsgBox n & " rows imported across " & keys.Count & " lifter-block(s)." & _
           IIf(oldRows > 0, vbCrLf & "WARNING: " & oldRows & " rows come from a different template version.", ""), vbInformation, "Coach import"
End Sub
