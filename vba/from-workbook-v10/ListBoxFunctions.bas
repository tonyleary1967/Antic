Attribute VB_Name = "ListBoxFunctions"
Option Explicit

Public Enum lbMatchMode
    lbExact = 0
    lbContains = 1
    lbStartsWith = 2
End Enum

' Sets up a listbox: column widths, header labels and (optionally) a filter.
' headers   : Array("ID", "Name", ...)
' widths    : Array(50, 120, ...) in points, or omit / Empty to auto-size
' filterCol : column header name (e.g. "Customer"), 0-based column number, or -1 for all columns.
'             Omit for no filter.
' filterVal : value to match. Empty string = no filter.
' matchMode : lbExact, lbContains or lbStartsWith (case-insensitive)
Public Sub SetupListBox(ByRef uf As UserForm, lb As MSForms.ListBox, data As Variant, headers As Variant, _
                         Optional widths As Variant, _
                         Optional filterCol As Variant, _
                         Optional filterVal As String = "", _
                         Optional matchMode As lbMatchMode = lbContains)
                         
    Dim i As Long, x As Single, nCols As Long
    Dim w() As Single, lbl As MSForms.Label
    Const PAD As Single = 3
    Const HEAD_H As Single = 14

    nCols = UBound(headers) - LBound(headers) + 1
    ReDim w(0 To nCols - 1)

    ' --- widths from the FULL data, so they stay put when filtering ---
    If IsMissing(widths) Then
        For i = 0 To nCols - 1
            w(i) = AutoWidth(uf, data, i, CStr(headers(LBound(headers) + i)), lb.Font)
        Next i
    ElseIf IsEmpty(widths) Then
        For i = 0 To nCols - 1
            w(i) = AutoWidth(uf, data, i, CStr(headers(LBound(headers) + i)), lb.Font)
        Next i
    Else
        For i = 0 To nCols - 1
            w(i) = widths(LBound(widths) + i)
        Next i
    End If

    With lb
        .ColumnCount = nCols
        .ColumnWidths = JoinWidths(w)
        .ColumnHeads = False
    End With

    ' --- load data (filtered if a filter was given) ---
    If IsMissing(filterCol) Then
        FilterListBox lb, data, headers, -1, "", matchMode
    Else
        FilterListBox lb, data, headers, filterCol, filterVal, matchMode
    End If

    ' --- remove header labels from a previous run ---
    For i = uf.Controls.Count - 1 To 0 Step -1
        If uf.Controls(i).Name Like lb.Name & "_hdr*" Then uf.Controls.Remove uf.Controls(i).Name
    Next i

    ' --- header labels ---
    x = lb.Left + PAD
    For i = 0 To nCols - 1
        Set lbl = uf.Controls.Add("Forms.Label.1", lb.Name & "_hdr" & i)
        With lbl
            .caption = headers(LBound(headers) + i)
            .Left = x
            .top = lb.top - HEAD_H
            .Width = w(i)
            .Height = HEAD_H
            .Font.Name = lb.Font.Name
            .Font.Size = lb.Font.Size
            .Font.Bold = True
            .WordWrap = False
            .BackStyle = fmBackStyleTransparent
        End With
        x = x + w(i)
    Next i
End Sub

' Re-filters an already set-up listbox (fast - only replaces the rows).
' Use this for search-as-you-type; call SetupListBox once first.
Private Sub FilterListBox(lb As MSForms.ListBox, data As Variant, headers As Variant, _
                          filterCol As Variant, ByVal filterVal As String, _
                          Optional matchMode As lbMatchMode = lbContains)
    Dim result As Variant, colIdx As Long

    colIdx = ResolveColumn(filterCol, headers)
    result = FilterRows(data, colIdx, filterVal, matchMode)

    lb.Clear
    If Not IsEmpty(result) Then lb.List = result
End Sub

' Returns a 0-based 2D array of matching rows, or Empty if none match.
' colIdx = 0-based column, or -1 to search every column.
Private Function FilterRows(data As Variant, ByVal colIdx As Long, _
                            ByVal filterVal As String, matchMode As lbMatchMode) As Variant
    Dim r As Long, c As Long, n As Long, nCols As Long
    Dim rBase As Long, cBase As Long, keep() As Boolean, out() As Variant
    Dim hit As Boolean

    rBase = LBound(data, 1): cBase = LBound(data, 2)
    nCols = UBound(data, 2) - cBase + 1
    filterVal = LCase$(Trim$(filterVal))

    ReDim keep(rBase To UBound(data, 1))

    ' pass 1: mark matching rows
    For r = rBase To UBound(data, 1)
        If Len(filterVal) = 0 Then
            hit = True
        ElseIf colIdx < 0 Then
            hit = False
            For c = 0 To nCols - 1
                If IsMatch(data(r, cBase + c), filterVal, matchMode) Then hit = True: Exit For
            Next c
        Else
            hit = IsMatch(data(r, cBase + colIdx), filterVal, matchMode)
        End If
        keep(r) = hit
        If hit Then n = n + 1
    Next r

    If n = 0 Then Exit Function                    ' returns Empty

    ' pass 2: copy matches into a correctly sized array
    ReDim out(0 To n - 1, 0 To nCols - 1)
    n = 0
    For r = rBase To UBound(data, 1)
        If keep(r) Then
            For c = 0 To nCols - 1
                out(n, c) = data(r, cBase + c)
            Next c
            n = n + 1
        End If
    Next r

    FilterRows = out
End Function

Private Function IsMatch(ByVal cellVal As Variant, ByVal findLower As String, _
                         matchMode As lbMatchMode) As Boolean
    Dim s As String
    If IsError(cellVal) Then Exit Function
    s = LCase$(CStr(cellVal))
    Select Case matchMode
        Case lbExact:      IsMatch = (s = findLower)
        Case lbStartsWith: IsMatch = (Left$(s, Len(findLower)) = findLower)
        Case Else:         IsMatch = (InStr(1, s, findLower) > 0)
    End Select
End Function

' Accepts a header name, a 0-based column number, or -1 (all columns)
Private Function ResolveColumn(filterCol As Variant, headers As Variant) As Long
    Dim i As Long
    If IsNumeric(filterCol) Then
        ResolveColumn = CLng(filterCol)
        Exit Function
    End If
    For i = LBound(headers) To UBound(headers)
        If StrComp(CStr(headers(i)), CStr(filterCol), vbTextCompare) = 0 Then
            ResolveColumn = i - LBound(headers)
            Exit Function
        End If
    Next i
    Err.Raise 5, , "Filter column '" & filterCol & "' not found in headers"
End Function

Private Function JoinWidths(w() As Single) As String
    Dim i As Long, s As String
    For i = LBound(w) To UBound(w)
        s = s & IIf(i > LBound(w), ";", "") & Format(w(i), "0") & " pt"
    Next i
    JoinWidths = s
End Function

Private Function AutoWidth(ByRef uf As UserForm, data As Variant, col As Long, header As String, f As MSForms.NewFont) As Single
    Dim tmp As MSForms.Label, r As Long, maxW As Single, base As Long

    Set tmp = uf.Controls.Add("Forms.Label.1", "tmpMeasure", False)
    tmp.Font.Name = f.Name
    tmp.Font.Size = f.Size
    tmp.WordWrap = False
    tmp.AutoSize = True

    tmp.Font.Bold = True
    tmp.caption = header
    maxW = tmp.Width
    tmp.Font.Bold = False

    base = LBound(data, 2)
    For r = LBound(data, 1) To UBound(data, 1)
        If Not IsError(data(r, base + col)) Then
            tmp.caption = CStr(data(r, base + col))
            If tmp.Width > maxW Then maxW = tmp.Width
        End If
    Next r

    uf.Controls.Remove "tmpMeasure"
    AutoWidth = maxW + 8
End Function
















' Sets up a listbox: loads data, sets column widths and adds header labels above it.
' headers : Array("ID", "Name", ...)
' widths  : Array(50, 120, ...) in points, or Empty to auto-size to the contents
Public Sub SetupListBoxOld(ByRef uf As UserForm, lb As MSForms.ListBox, data As Variant, _
                         headers As Variant, Optional widths As Variant)
    Dim i As Long, x As Single, nCols As Long
    Dim w() As Single, lbl As MSForms.Label
    Const PAD As Single = 3          ' listbox text inset, so headers line up
    Const HEAD_H As Single = 14

    nCols = UBound(headers) - LBound(headers) + 1
    ReDim w(0 To nCols - 1)

    ' --- work out the widths ---
    If IsMissing(widths) Or IsEmpty(widths) Then
        For i = 0 To nCols - 1
            w(i) = AutoWidth(uf, data, i, CStr(headers(LBound(headers) + i)), lb.Font)
        Next i
    Else
        For i = 0 To nCols - 1
            w(i) = widths(LBound(widths) + i)
        Next i
    End If

    ' --- set up the listbox ---
    With lb
        .ColumnCount = nCols
        .ColumnWidths = JoinWidths(w)
        .ColumnHeads = False
        .List = data
    End With

    ' --- remove header labels from a previous run ---
    For i = uf.Controls.Count - 1 To 0 Step -1
        If uf.Controls(i).Name Like lb.Name & "_hdr*" Then uf.Controls.Remove uf.Controls(i).Name
    Next i

    ' --- add a header label above each column ---
    x = lb.Left + PAD
    For i = 0 To nCols - 1
        Set lbl = uf.Controls.Add("Forms.Label.1", lb.Name & "_hdr" & i)
        With lbl
            .caption = headers(LBound(headers) + i)
            .Left = x
            .top = lb.top - HEAD_H
            .Width = w(i)
            .Height = HEAD_H
            .Font.Name = lb.Font.Name
            .Font.Size = lb.Font.Size
            .Font.Bold = True
            .WordWrap = False
            .BackStyle = fmBackStyleTransparent
        End With
        x = x + w(i)
    Next i
End Sub

' Builds a ColumnWidths string such as "50 pt;120 pt;60 pt"
Private Function JoinWidthsold(w() As Single) As String
    Dim i As Long, s As String
    For i = LBound(w) To UBound(w)
        s = s & IIf(i > LBound(w), ";", "") & Format(w(i), "0") & " pt"
    Next i
    JoinWidths = s
End Function

' Measures the widest text in a column (header included) using a hidden auto-sizing label
Private Function AutoWidthold(ByRef uf As UserForm, data As Variant, col As Long, header As String, f As MSForms.NewFont) As Single
    Dim tmp As MSForms.Label, r As Long, maxW As Single, base As Long

    Set tmp = uf.Controls.Add("Forms.Label.1", "tmpMeasure", False)
    tmp.Font.Name = f.Name
    tmp.Font.Size = f.Size
    tmp.WordWrap = False
    tmp.AutoSize = True

    tmp.Font.Bold = True
    tmp.caption = header
    maxW = tmp.Width
    tmp.Font.Bold = False

    base = LBound(data, 2)
    For r = LBound(data, 1) To UBound(data, 1)
        tmp.caption = CStr(data(r, base + col))
        If tmp.Width > maxW Then maxW = tmp.Width
    Next r

    uf.Controls.Remove "tmpMeasure"
    AutoWidth = maxW + 8                     ' a little breathing room
End Function

