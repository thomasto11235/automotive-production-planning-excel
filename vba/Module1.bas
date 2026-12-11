Attribute VB_Name = "Module1"
Sub FillAllRows()

    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim lastCol As Long
    lastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    Call FillOneRow(ws, 4, lastCol, lastRow)   ' Gross requirements
    Call FillOneRow(ws, 6, lastCol, lastRow)   ' Projected available / On hand
    Call FillOneRow(ws, 7, lastCol, lastRow)   ' Net Requirements
    Call FillOneRow(ws, 8, lastCol, lastRow)   ' Planned Order Receipts
    Call FillOneRow(ws, 9, lastCol, lastRow)   ' Planned Order Releases

End Sub

Sub FillOneRow(ws As Worksheet, sourceRow As Long, lastCol As Long, lastRow As Long)

    Dim sourceRange As Range
    Set sourceRange = ws.Range(ws.Cells(sourceRow, "G"), ws.Cells(sourceRow, lastCol))

    ws.Cells(sourceRow, "G").Copy
    sourceRange.PasteSpecial xlPasteFormulas

    Dim i As Long
    For i = sourceRow + 6 To lastRow Step 6
        sourceRange.Copy ws.Cells(i, "G")
    Next i

    Application.CutCopyMode = False

End Sub
