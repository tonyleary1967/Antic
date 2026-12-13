Attribute VB_Name = "ComboBoxFunctions"
Public Sub FillComboFiltered(cbo As MSForms.ComboBox, tbl As ListObject, _
                             listCol As String, _
                             Optional filterCol As String = "", _
                             Optional filterVal As Variant = "")
                             
    Dim data As Variant, items As New Collection
    Dim i As Long, cList As Long, cFilt As Long, ok As Boolean

    cbo.Clear
    If tbl.ListRows.Count = 0 Then Exit Sub

    data = tbl.DataBodyRange.value
    cList = tbl.ListColumns(listCol).Index
    If Len(filterCol) > 0 Then cFilt = tbl.ListColumns(filterCol).Index

    For i = 1 To UBound(data, 1)
        If cFilt = 0 Then
            ok = True
        Else
            ok = (StrComp(CStr(data(i, cFilt)), CStr(filterVal), vbTextCompare) = 0)
        End If
        If ok Then AddUnique items, CStr(data(i, cList))
    Next i

    If items.Count > 0 Then cbo.List = CollectionToSortedArray(items)
End Sub

' Adds v to col if it isn't already there. Returns True if it was added.
Public Function AddUnique(col As Collection, ByVal v As String) As Boolean
    If Len(v) = 0 Then Exit Function
    On Error Resume Next
    col.Add v, v                      ' the key is the value itself, so duplicates fail
    AddUnique = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' Does the collection already contain key?
Public Function InCollection(col As Collection, ByVal key As String) As Boolean
    Dim tmp As Variant
    On Error Resume Next
    tmp = col(key)
    InCollection = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' Turns a collection into a sorted 0-based String array
Public Function CollectionToSortedArray(col As Collection) As String()
    Dim arr() As String, i As Long, j As Long, tmp As String
    If col.Count = 0 Then Exit Function
    ReDim arr(0 To col.Count - 1)
    For i = 1 To col.Count
        arr(i - 1) = col(i)
    Next i
    For i = 0 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(i), arr(j), vbTextCompare) > 0 Then
                tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            End If
        Next j
    Next i
    CollectionToSortedArray = arr
End Function
