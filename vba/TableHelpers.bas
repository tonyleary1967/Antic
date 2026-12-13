Attribute VB_Name = "TableHelpers"
' Helpers for Excel Tables (ListObjects). Mac-safe.
Option Explicit

' Example record type - adjust the fields to match the Orders table
Public Type Order
    ID       As String
    Customer As String
    Qty      As Long
    Price    As Double
    OrderDt  As Date
End Type

' Header names of a table as a 1-based 1D array
Public Function HeaderNames(tbl As ListObject) As Variant
    Dim arr() As Variant, i As Long
    ReDim arr(1 To tbl.ListColumns.Count)
    For i = 1 To tbl.ListColumns.Count
        arr(i) = tbl.ListColumns(i).Name
    Next i
    HeaderNames = arr
End Function

' Finds keyVal in keyCol and sets targetCol on that row. Returns False if not found.
Public Function SetTableValue(tbl As ListObject, keyCol As String, keyVal As Variant, _
                              targetCol As String, newVal As Variant) As Boolean
    Dim r As Variant
    If tbl.ListRows.Count = 0 Then Exit Function
    r = Application.Match(keyVal, tbl.ListColumns(keyCol).DataBodyRange, 0)
    If Not IsError(r) Then
        tbl.ListRows(r).Range(tbl.ListColumns(targetCol).Index).Value = newVal
        SetTableValue = True
    End If
End Function

' Adds a row and fills only the named columns, so formula columns keep their formulas.
' Usage: AddRowByName tbl, "ID", "A105", "Qty", 4, "Price", 12.5
Public Function AddRowByName(tbl As ListObject, ParamArray pairs() As Variant) As ListRow
    Dim newRow As ListRow, i As Long
    Set newRow = tbl.ListRows.Add
    For i = LBound(pairs) To UBound(pairs) Step 2
        newRow.Range(tbl.ListColumns(pairs(i)).Index).Value = pairs(i + 1)
    Next i
    Set AddRowByName = newRow
End Function

' Fills results() with every row where matchCol = matchVal (case-insensitive).
' Returns the number of matches. Results are 1-based.
Public Function GetOrders(tbl As ListObject, matchCol As String, matchVal As Variant, _
                          ByRef results() As Order) As Long
    Dim data As Variant, i As Long, n As Long
    Dim cMatch As Long, cID As Long, cCust As Long, cQty As Long, cPrice As Long, cDate As Long

    If tbl.ListRows.Count = 0 Then Exit Function

    data = tbl.DataBodyRange.Value

    cMatch = tbl.ListColumns(matchCol).Index
    cID = tbl.ListColumns("ID").Index
    cCust = tbl.ListColumns("Customer").Index
    cQty = tbl.ListColumns("Qty").Index
    cPrice = tbl.ListColumns("Price").Index
    cDate = tbl.ListColumns("OrderDate").Index

    ' Pass 1: count matches so the array is sized once
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ' Pass 2: fill the array
    ReDim results(1 To n)
    n = 0
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then
            n = n + 1
            With results(n)
                .ID = data(i, cID)
                .Customer = data(i, cCust)
                .Qty = Val(data(i, cQty))
                .Price = Val(data(i, cPrice))
                If IsDate(data(i, cDate)) Then .OrderDt = data(i, cDate)
            End With
        End If
    Next i

    GetOrders = n
End Function
