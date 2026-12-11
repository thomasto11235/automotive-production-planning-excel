Attribute VB_Name = "Module2"
Sub FillAllRows2()

    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    Call FillOneRow(ws, 4, lastRow)   ' Lot Size
    Call FillOneRow(ws, 5, lastRow)   ' Safety Stock
    Call FillOneRow(ws, 6, lastRow)   ' Lead Time

End Sub

Sub FillOneRow(ws As Worksheet, sourceRow As Long, lastRow As Long)

    Dim sourceCell As Range
    Set sourceCell = ws.Cells(sourceRow, "D")

    Dim i As Long
    For i = sourceRow + 6 To lastRow Step 6
        sourceCell.Copy ws.Cells(i, "D")
    Next i

    Application.CutCopyMode = False

End Sub
