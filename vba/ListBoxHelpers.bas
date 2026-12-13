Attribute VB_Name = "ListBoxHelpers"
' Combobox helpers (standard module). Mac-safe - needs CollectionHelpers.
' The listbox header/width/filter code is form code: see ListBoxFormCode.txt.
Option Explicit

Public Enum lbMatchMode
    lbExact = 0
    lbContains = 1
    lbStartsWith = 2
End Enum

' Fills cbo with unique, sorted values from listCol where filterCol = filterVal.
' Leave filterCol empty ("") to load the whole column.
Public Sub FillComboFiltered(cbo As MSForms.ComboBox, tbl As ListObject, _
                             listCol As String, _
                             Optional filterCol As String = "", _
                             Optional filterVal As Variant = "")
    Dim data As Variant, items As New Collection
    Dim i As Long, cList As Long, cFilt As Long, ok As Boolean

    cbo.Clear
    If tbl.ListRows.Count = 0 Then Exit Sub

    data = tbl.DataBodyRange.Value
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

' Selects the first item whose column col matches find (case-insensitive). Returns False if absent.
Public Function SelectComboItem(cbo As MSForms.ComboBox, ByVal find As String, _
                                Optional ByVal col As Long = 0) As Boolean
    Dim i As Long
    For i = 0 To cbo.ListCount - 1
        If StrComp(CStr(cbo.List(i, col)), find, vbTextCompare) = 0 Then
            cbo.ListIndex = i
            SelectComboItem = True
            Exit Function
        End If
    Next i
End Function
