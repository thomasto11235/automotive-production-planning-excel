Attribute VB_Name = "Module3"
Sub FillAllRows3()

    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    Call FillOneRow(ws, 6, lastRow)   ' On-hand Qty

End Sub

Sub FillOneRow(ws As Worksheet, sourceRow As Long, lastRow As Long)

    Dim sourceCell As Range
    Set sourceCell = ws.Cells(sourceRow, "F")

    Dim i As Long
    For i = sourceRow + 6 To lastRow Step 6
        sourceCell.Copy ws.Cells(i, "F")
    Next i

    Application.CutCopyMode = False

End Sub
