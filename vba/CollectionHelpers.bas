Attribute VB_Name = "CollectionHelpers"
' Mac-safe replacements for Scripting.Dictionary, plus array checks.
' Import with File > Import File in the VBA editor.
Option Explicit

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

' True if arr is an array that has at least one element
Public Function IsAllocated(arr As Variant) As Boolean
    Dim ub As Long
    If Not IsArray(arr) Then Exit Function
    On Error Resume Next
    ub = UBound(arr)
    IsAllocated = (Err.Number = 0) And (ub >= LBound(arr))
    On Error GoTo 0
End Function

' Number of elements in the first dimension (0 if not allocated)
Public Function ArrayLen(arr As Variant) As Long
    If IsAllocated(arr) Then ArrayLen = UBound(arr) - LBound(arr) + 1
End Function
