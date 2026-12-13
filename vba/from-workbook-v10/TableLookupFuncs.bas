Attribute VB_Name = "TableLookupFuncs"
Option Explicit


Sub AddRecordToTable(ByVal strTableName As String, ByRef arrData As Variant)
    Dim tbl As ListObject
    Dim newRow As ListRow

    ' Based on OP
    ' Set Tbl = Worksheets(4).ListObjects(strTableName)
    ' Or better, get list on any sheet in workbook
    Set tbl = Range(strTableName).ListObject
    Set newRow = tbl.ListRows.Add(AlwaysInsert:=True)

    ' Handle Arrays and Ranges
    If TypeName(arrData) = "Range" Then
        newRow.Range = arrData.value
    Else
        newRow.Range = arrData
    End If
End Sub


'==========================================================================
' TableLookup
' Search an Excel Table (ListObject) for a record and return a field from it.
' Works on Windows and Mac. Can be called from VBA or used as a worksheet
' function (e.g. =TableLookup("tblCustomers","ID",A2,"Email")).
'
' HOW TO USE
'   1. Import this module (VBE: File > Import File) or paste into a module.
'   2. Call TableLookup from your code (examples at the bottom).
'
' PARAMETERS
'   tableName    : name of the Excel Table, e.g. "tblCustomers"
'   searchColumn : header of the column to search, e.g. "CustomerID"
'   searchValue  : the value to look for
'   returnColumn : header of the column whose value you want back
'   notFound     : value returned if there is no match (default "")
'   matchCase    : True = case-sensitive text match (default False)
'   sheetName    : optional; "" = search every sheet for the table
'   occurrence   : which match to return, 1 = first (default), 2 = second...
'
' Returns the field value of the matching record, or notFound if there is
' no match, or CVErr(xlErrValue) if the table or a column name is wrong.
'==========================================================================

Public Function TableLookup(ByVal tableName As String, _
                            ByVal searchColumn As String, _
                            ByVal searchValue As Variant, _
                            ByVal returnColumn As String, _
                            Optional ByVal notFound As Variant = "", _
                            Optional ByVal matchCase As Boolean = False, _
                            Optional ByVal sheetName As String = "", _
                            Optional ByVal occurrence As Long = 1) As Variant

    Dim lo As ListObject
    Dim searchData As Variant
    Dim returnData As Variant
    Dim i As Long
    Dim hits As Long
    Dim cmp As VbCompareMethod

    TableLookup = notFound

    Set lo = FindTable(tableName, sheetName)
    If lo Is Nothing Then
        TableLookup = CVErr(xlErrValue)
        Exit Function
    End If

    ' Table with no data rows
    If lo.DataBodyRange Is Nothing Then Exit Function

    If Not ColumnExists(lo, searchColumn) Or Not ColumnExists(lo, returnColumn) Then
        TableLookup = CVErr(xlErrValue)
        Exit Function
    End If

    If occurrence < 1 Then occurrence = 1
    If matchCase Then cmp = vbBinaryCompare Else cmp = vbTextCompare

    ' Read both columns into arrays (much faster than looping over cells)
    searchData = lo.ListColumns(searchColumn).DataBodyRange.value
    returnData = lo.ListColumns(returnColumn).DataBodyRange.value

    ' A one-row table returns a scalar instead of an array
    If Not IsArray(searchData) Then
        If ValuesMatch(searchData, searchValue, cmp) Then TableLookup = returnData
        Exit Function
    End If

    For i = 1 To UBound(searchData, 1)
        If ValuesMatch(searchData(i, 1), searchValue, cmp) Then
            hits = hits + 1
            If hits = occurrence Then
                TableLookup = returnData(i, 1)
                Exit Function
            End If
        End If
    Next i
End Function


'--------------------------------------------------------------------------
' TableLookup2: same idea, but matches on TWO columns (e.g. first + last name)
'--------------------------------------------------------------------------
Public Function TableLookup2(ByVal tableName As String, _
                             ByVal searchColumn1 As String, ByVal searchValue1 As Variant, _
                             ByVal searchColumn2 As String, ByVal searchValue2 As Variant, _
                             ByVal returnColumn As String, _
                             Optional ByVal notFound As Variant = "", _
                             Optional ByVal sheetName As String = "") As Variant

    Dim lo As ListObject
    Dim d1 As Variant, d2 As Variant, r As Variant
    Dim i As Long

    TableLookup2 = notFound

    Set lo = FindTable(tableName, sheetName)
    If lo Is Nothing Then TableLookup2 = CVErr(xlErrValue): Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    If Not (ColumnExists(lo, searchColumn1) And ColumnExists(lo, searchColumn2) _
            And ColumnExists(lo, returnColumn)) Then
        TableLookup2 = CVErr(xlErrValue)
        Exit Function
    End If

    d1 = lo.ListColumns(searchColumn1).DataBodyRange.value
    d2 = lo.ListColumns(searchColumn2).DataBodyRange.value
    r = lo.ListColumns(returnColumn).DataBodyRange.value

    If Not IsArray(d1) Then
        If ValuesMatch(d1, searchValue1, vbTextCompare) And _
           ValuesMatch(d2, searchValue2, vbTextCompare) Then TableLookup2 = r
        Exit Function
    End If

    For i = 1 To UBound(d1, 1)
        If ValuesMatch(d1(i, 1), searchValue1, vbTextCompare) And _
           ValuesMatch(d2(i, 1), searchValue2, vbTextCompare) Then
            TableLookup2 = r(i, 1)
            Exit Function
        End If
    Next i
End Function


'--------------------------------------------------------------------------
' Compare two values: numbers as numbers, everything else as trimmed text.
'--------------------------------------------------------------------------
Private Function ValuesMatch(ByVal a As Variant, ByVal b As Variant, _
                             ByVal cmp As VbCompareMethod) As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    If IsEmpty(a) Or IsNull(a) Then a = ""
    If IsEmpty(b) Or IsNull(b) Then b = ""

    If IsNumeric(a) And IsNumeric(b) And VarType(a) <> vbString And VarType(b) <> vbString Then
        ValuesMatch = (CDbl(a) = CDbl(b))
    ElseIf VarType(a) = vbDate Or VarType(b) = vbDate Then
        If IsDate(a) And IsDate(b) Then ValuesMatch = (CDate(a) = CDate(b))
    Else
        ValuesMatch = (StrComp(Trim$(CStr(a)), Trim$(CStr(b)), cmp) = 0)
    End If
End Function


'--------------------------------------------------------------------------
' Find a table by name, on a given sheet or anywhere in the workbook.
'--------------------------------------------------------------------------
Private Function FindTable(ByVal tableName As String, _
                           ByVal sheetName As String) As ListObject
    Dim ws As Worksheet

    On Error Resume Next
    If Len(sheetName) > 0 Then
        Set FindTable = ThisWorkbook.Worksheets(sheetName).ListObjects(tableName)
    Else
        For Each ws In ThisWorkbook.Worksheets
            Set FindTable = ws.ListObjects(tableName)
            If Not FindTable Is Nothing Then Exit For
        Next ws
    End If
    On Error GoTo 0
End Function


Private Function ColumnExists(ByVal lo As ListObject, ByVal colName As String) As Boolean
    Dim lc As ListColumn
    On Error Resume Next
    Set lc = lo.ListColumns(colName)
    On Error GoTo 0
    ColumnExists = Not lc Is Nothing
End Function


'==========================================================================
' EXAMPLES
'==========================================================================
'
' Sub Demo()
'     Dim email As Variant
'
'     ' Find the customer with ID 1042 and return their email
'     email = TableLookup("tblCustomers", "CustomerID", 1042, "Email", "Not found")
'     MsgBox email
'
'     ' Case-sensitive text search, table on a specific sheet
'     email = TableLookup("tblCustomers", "Surname", "Smith", "Email", _
'                         "Not found", True, "Customers")
'
'     ' Second "Smith" in the table
'     email = TableLookup("tblCustomers", "Surname", "Smith", "Email", , , , 2)
'
'     ' Match on two columns
'     email = TableLookup2("tblCustomers", "FirstName", "Ann", _
'                          "Surname", "Smith", "Email", "Not found")
'
'     ' Check for a wrong table/column name
'     If IsError(email) Then MsgBox "Check the table and column names."
' End Sub
'
' Use from a UserForm, e.g. after picking an item in a ComboBox:
'     Me.txtEmail.Value = TableLookup("tblCustomers", "Customer", _
'                                     Me.ComboBox1.Value, "Email")
'
' Use directly in a worksheet cell:
'     =TableLookup("tblCustomers","CustomerID",A2,"Email","Not found")
'
' TIP: if you only need a quick lookup in a worksheet, the built-in
'      =XLOOKUP(A2, tblCustomers[CustomerID], tblCustomers[Email], "Not found")
'      does the same thing (Excel 2021/365).
'==========================================================================

'==========================================================================
' FilterTableToListBox
' Filter an Excel Table and show the matching rows in a UserForm ListBox
' (or ComboBox). Works on Windows and Mac.
'
' HOW TO USE
'   1. Import this module (VBE: File > Import File) or paste into a module.
'   2. Call FillListBoxFiltered from your UserForm (examples at the bottom).
'
' PARAMETERS
'   lb           : the ListBox control to fill
'   tableName    : name of the Excel Table, e.g. "tblCustomers"
'   filterColumn : header of the column to filter on, e.g. "City"
'   filterText   : text to look for ("" = show all rows)
'   matchMode    : "contains" (default), "starts" or "exact"
'   showColumns  : optional Array("Name","City","Phone") of headers to show,
'                  in that order. Omit to show every column.
'   sheetName    : optional; "" = search all sheets for the table
'
' Returns the number of rows placed in the list, or -1 if the table or a
' column name couldn't be found.
'==========================================================================

Public Function FillListBoxFiltered(ByVal lb As Object, _
                                    ByVal tableName As String, _
                                    ByVal filterColumn As String, _
                                    ByVal filterText As String, _
                                    Optional ByVal matchMode As String = "contains", _
                                    Optional ByVal showColumns As Variant, _
                                    Optional ByVal sheetName As String = "") As Long

    Dim lo As ListObject
    Dim data As Variant
    Dim colIdx() As Long
    Dim nCols As Long
    Dim filterIdx As Long
    Dim result() As Variant
    Dim r As Long, c As Long, outRow As Long
    Dim matchCount As Long
    Dim cellText As String
    Dim needle As String
    Dim IsMatch As Boolean

    lb.Clear
    FillListBoxFiltered = -1

    Set lo = FindTable(tableName, sheetName)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then FillListBoxFiltered = 0: Exit Function

    filterIdx = ColumnIndex(lo, filterColumn)
    If filterIdx = 0 Then Exit Function

    ' ---- Work out which columns to show ----
    If IsMissing(showColumns) Then
        nCols = lo.ListColumns.Count
        ReDim colIdx(1 To nCols)
        For c = 1 To nCols: colIdx(c) = c: Next c
    Else
        nCols = UBound(showColumns) - LBound(showColumns) + 1
        ReDim colIdx(1 To nCols)
        For c = 1 To nCols
            colIdx(c) = ColumnIndex(lo, CStr(showColumns(LBound(showColumns) + c - 1)))
            If colIdx(c) = 0 Then Exit Function      ' bad column name
        Next c
    End If

    ' ---- Read the whole table into memory (fast) ----
    data = lo.DataBodyRange.value
    If Not IsArray(data) Then
        ' single-cell table: wrap it in a 1x1 array
        Dim tmp(1 To 1, 1 To 1) As Variant
        tmp(1, 1) = data
        data = tmp
    End If

    needle = Trim$(filterText)

    ' ---- Pass 1: count matches ----
    For r = 1 To UBound(data, 1)
        If RowMatches(data(r, filterIdx), needle, matchMode) Then matchCount = matchCount + 1
    Next r

    FillListBoxFiltered = matchCount
    If matchCount = 0 Then Exit Function

    ' ---- Pass 2: build the result array (ListBox needs 0-based) ----
    ReDim result(0 To matchCount - 1, 0 To nCols - 1)
    outRow = 0
    For r = 1 To UBound(data, 1)
        If RowMatches(data(r, filterIdx), needle, matchMode) Then
            For c = 1 To nCols
                If IsError(data(r, colIdx(c))) Then
                    result(outRow, c - 1) = ""
                Else
                    result(outRow, c - 1) = data(r, colIdx(c))
                End If
            Next c
            outRow = outRow + 1
        End If
    Next r

    lb.ColumnCount = nCols
    lb.List = result
End Function


'--------------------------------------------------------------------------
' Does this cell value satisfy the filter?
'--------------------------------------------------------------------------
Private Function RowMatches(ByVal cellValue As Variant, _
                            ByVal needle As String, _
                            ByVal matchMode As String) As Boolean
    Dim cellText As String

    If Len(needle) = 0 Then RowMatches = True: Exit Function
    If IsError(cellValue) Then Exit Function

    cellText = Trim$(CStr(cellValue))

    Select Case LCase$(matchMode)
        Case "exact"
            RowMatches = (StrComp(cellText, needle, vbTextCompare) = 0)
        Case "starts"
            RowMatches = (StrComp(Left$(cellText, Len(needle)), needle, vbTextCompare) = 0)
        Case Else   ' "contains"
            RowMatches = (InStr(1, cellText, needle, vbTextCompare) > 0)
    End Select
End Function

'--------------------------------------------------------------------------
' Position of a column within the table (0 if it doesn't exist).
'--------------------------------------------------------------------------
Private Function ColumnIndex(ByVal lo As ListObject, ByVal colName As String) As Long
    Dim lc As ListColumn
    On Error Resume Next
    Set lc = lo.ListColumns(colName)
    On Error GoTo 0
    If Not lc Is Nothing Then ColumnIndex = lc.Index
End Function


'--------------------------------------------------------------------------
' Position of a column within the table (0 if it doesn't exist).
'--------------------------------------------------------------------------

'==========================================================================
' EXAMPLE: paste into your UserForm's code window (not this module)
'
' Form has: TextBox1 (search box), ListBox1 (results), Label1 (row count)
'==========================================================================
'
' Private Sub UserForm_Initialize()
'     With Me.ListBox1
'         .ColumnWidths = "120 pt;90 pt;80 pt"      ' one width per column
'     End With
'     RefreshList
' End Sub
'
' ' Live filtering: re-filter every time the user types
' Private Sub TextBox1_Change()
'     RefreshList
' End Sub
'
' Private Sub RefreshList()
'     Dim n As Long
'     n = FillListBoxFiltered(Me.ListBox1, "tblCustomers", "Surname", _
'                             Me.TextBox1.Value, "contains", _
'                             Array("Surname", "City", "Phone"))
'     Me.Label1.Caption = IIf(n < 0, "Table/column not found", n & " found")
' End Sub
'
' ' Read the selected row when the user double-clicks
' Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
'     If Me.ListBox1.ListIndex >= 0 Then
'         MsgBox "Surname: " & Me.ListBox1.List(Me.ListBox1.ListIndex, 0) & vbCrLf & _
'                "City: " & Me.ListBox1.List(Me.ListBox1.ListIndex, 1)
'     End If
' End Sub
'
' NOTES
'   * Dates and numbers are shown as Excel stores them (dates as serial
'     numbers via Value2). To show formatted dates, change .Value2 to .Value
'     in the code above, or format in the loop with Format(value, "dd/mm/yyyy").
'   * ListBox column headings aren't supported with .List; use a row of
'     Labels above the ListBox, lined up with the ColumnWidths.
'   * To filter on two things at once, call the function with a helper
'     column in the table (e.g. =[@Surname]&" "&[@City]) and filter on that.
'==========================================================================


Sub DeleteRecordFromTable(ByVal tableName As String, _
                          searchValue As Variant, _
                          searchField As String, _
                          Optional ByVal sheetName As String = "")

    Dim tbl As ListObject
    Dim searchCol As ListColumn
    Dim foundCell As Range
    Dim rowIndex As Long
    
    Set tbl = FindTable(tableName, sheetName)
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    
        Set searchCol = tbl.ListColumns(searchField)
   
    ' Exit if table is empty
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "Table is empty."
        Exit Sub
    End If
    
    ' Find the value in the data body of the column
    Set foundCell = searchCol.DataBodyRange.Find( _
        What:=searchValue, _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        matchCase:=False)
    
    If Not foundCell Is Nothing Then
        ' Convert worksheet row to ListRow index
        rowIndex = foundCell.Row - tbl.DataBodyRange.Row + 1
        tbl.ListRows(rowIndex).Delete
        MsgBox "Record deleted."
    Else
        MsgBox "Record not found."
    End If
    
End Sub

Function SetTableValue(tbl As ListObject, keyCol As String, keyVal As Variant, _
                       targetCol As String, newVal As Variant) As Boolean
    Dim r As Variant
    r = Application.Match(keyVal, tbl.ListColumns(keyCol).DataBodyRange, 0)
    If Not IsError(r) Then
        tbl.ListRows(r).Range(tbl.ListColumns(targetCol).Index).value = newVal
        SetTableValue = True
    End If
    
End Function

' Usage:
' If Not SetTableValue(Sheets("Sheet1").ListObjects("Table1"), "ID", "A102", "Status", "Closed") Then MsgBox "Not found"

Sub AddRowsSimple(sht As String, tble As String, nRows As Long)
    Dim tbl As ListObject, newRow As ListRow, i As Long
    Set tbl = Sheets(sht).ListObjects(tble)

    For i = 1 To nRows
        Set newRow = tbl.ListRows.Add          ' adds at the bottom
    Next i
    
End Sub

Sub AddRowByName(tbl As ListObject, ParamArray pairs() As Variant)
    Dim newRow As ListRow, i As Long
    Set newRow = tbl.ListRows.Add
    For i = LBound(pairs) To UBound(pairs) Step 2
        newRow.Range(tbl.ListColumns(pairs(i)).Index).value = pairs(i + 1)
    Next i
End Sub

' Usage:
' AddRowByName Sheets("Sheet1").ListObjects("Table1"), "ID", "A105", "Qty", 4, "Price", 12.5

' Returns the number of matches; results are filled into the ByRef array
Public Function GetElements(tbl As ListObject, matchCol As String, matchVal As Variant, _
                         ByRef results() As ElementSource) As Long
    
    Dim data As Variant, i As Long, n As Long, cMatch As Long
    Dim cID As Long, cPrd As Long, cElem As Long, cSupplier As Long
    Dim ccDate As Long
    
    If tbl.ListRows.Count = 0 Then Exit Function

    data = tbl.DataBodyRange.value                    ' whole table into a 2D array (fast)


    ' look up column positions by header so column order doesn't matter
    cMatch = tbl.ListColumns(matchCol).Index
    cID = tbl.ListColumns("PID").Index
    cPrd = tbl.ListColumns("Product").Index
    cElem = tbl.ListColumns("Element").Index
    cSupplier = tbl.ListColumns("Supplier").Index

    ' Pass 1: count matches so we size the array once
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ' Pass 2: fill the UDT array
    ReDim results(1 To n)
    n = 0
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then
            n = n + 1
            With results(n)
                .Id = data(i, cID)
                .Element = data(i, cElem)
                .Supplier = data(i, cSupplier)
            End With
        End If
    Next i

    GetElements = n
End Function

Public Function GetCustomer(tbl As ListObject, _
                            matchCol As String, _
                            matchVal As Variant, _
                            ByRef results() As ContractTerm, _
                            Optional ByRef isReturns As Boolean = False) As Long
    
    Dim data As Variant, i As Long, n As Long, cMatch As Long
    Dim cID As Long, cCustId As Long, cCustomer As Long, cTerm As Long, cSettlementTerms As Long, cCurr As Long
    Dim cP1Name As Long, cP1Amnt As Long, cP2Name As Long, cP2Amnt As Long, cP3Name As Long, cP3Amnt As Long
    
    
    'Name As String
    'Type As String
    'BaseCurrency As String
    'SettlementTerms As Integer
    'hasReturns As Boolean
    'hasCommission As Boolean
    'Contract() As ContractTerm
    
    If tbl.ListRows.Count = 0 Then Exit Function

    data = tbl.DataBodyRange.value                    ' whole table into a 2D array (fast)

    ' look up column positions by header so column order doesn't matter
    cMatch = tbl.ListColumns(matchCol).Index
    cID = tbl.ListColumns("ID").Index
    cCustId = tbl.ListColumns("Customer ID").Index
    cCustomer = tbl.ListColumns("Customer").Index
    cTerm = tbl.ListColumns("Term").Index
    'cSettlementTerms = tbl.ListColumns("Settlement Terms")
    cP1Name = tbl.ListColumns("P1Name").Index
    cP1Amnt = tbl.ListColumns("P1Amnt").Index
    cP2Name = tbl.ListColumns("P2Name").Index
    cP2Amnt = tbl.ListColumns("P2Amnt").Index
    cP3Name = tbl.ListColumns("P3Name").Index
    cP3Amnt = tbl.ListColumns("P3Amnt").Index

    ' Pass 1: count matches so we size the array once
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ' Pass 2: fill the UDT array
    ReDim results(1 To n)
    n = 0
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then
            n = n + 1
            With results(n)
                .Id = data(i, cID)
                .Term = data(i, cTerm)
                .P1Name = data(i, cP1Name)
                .P1Amnt = data(i, cP1Amnt)
                .P2Name = data(i, cP2Name)
                .P2Amnt = data(i, cP2Amnt)
                .P3Name = data(i, cP3Name)
                .P3Amnt = data(i, cP3Amnt)
                If InStr(1, .Term, "Return") > 0 Then isReturns = True
            End With
        End If
    Next i

    GetCustomer = n
    
End Function

Public Function GetCustomer2(tbl As ListObject, _
                            matchCol As String, _
                            matchVal As Variant, _
                            ByRef result As Customer, _
                            Optional ByRef isReturns As Boolean = False) As Long
    
    Dim data As Variant, i As Long, n As Long, cMatch As Long
    Dim cID As Long, cCustId As Long, cCustomer As Long, cTerm As Long, cSettlementTerms As Long, cCurr As Long
    Dim cP1Name As Long, cP1Amnt As Long, cP2Name As Long, cP2Amnt As Long, cP3Name As Long, cP3Amnt As Long
    
    
    'Name As String
    'Type As String
    'BaseCurrency As String
    'SettlementTerms As Integer
    'hasReturns As Boolean
    'hasCommission As Boolean
    'Contract() As ContractTerm
    
    If tbl.ListRows.Count = 0 Then Exit Function

    data = tbl.DataBodyRange.value                    ' whole table into a 2D array (fast)

    ' look up column positions by header so column order doesn't matter
    cMatch = tbl.ListColumns(matchCol).Index
    cID = tbl.ListColumns("ID").Index
    cCustId = tbl.ListColumns("Customer ID").Index
    cCustomer = tbl.ListColumns("Customer").Index
    cTerm = tbl.ListColumns("Term").Index
    'cSettlementTerms = tbl.ListColumns("Settlement Terms")
    cP1Name = tbl.ListColumns("P1Name").Index
    cP1Amnt = tbl.ListColumns("P1Amnt").Index
    cP2Name = tbl.ListColumns("P2Name").Index
    cP2Amnt = tbl.ListColumns("P2Amnt").Index
    cP3Name = tbl.ListColumns("P3Name").Index
    cP3Amnt = tbl.ListColumns("P3Amnt").Index

    ' Pass 1: count matches so we size the array once
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ' Pass 2: fill the UDT array
    ReDim result.Contract(1 To n)
    n = 0
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, cMatch)), CStr(matchVal), vbTextCompare) = 0 Then
            n = n + 1
            With result.Contract(n)
                .Id = data(i, cID)
                .Term = data(i, cTerm)
                .P1Name = data(i, cP1Name)
                .P1Amnt = data(i, cP1Amnt)
                .P2Name = data(i, cP2Name)
                .P2Amnt = data(i, cP2Amnt)
                .P3Name = data(i, cP3Name)
                .P3Amnt = data(i, cP3Amnt)
                If InStr(1, .Term, "Return") > 0 Then isReturns = True
            End With
        End If
    Next i

    GetCustomer2 = n
    
End Function

' Fills cbo with unique, sorted values from listCol where filterCol = filterVal.
' Leave filterCol empty ("") to load the whole column.
Public Sub FillComboFilteredWithDict(cbo As MSForms.ComboBox, tbl As ListObject, _
                             listCol As String, _
                             Optional filterCol As String = "", _
                             Optional filterVal As Variant = "")
    
    Dim data As Variant, dict As Object, keys As Variant
    Dim i As Long, j As Long, tmp As Variant
    Dim cList As Long, cFilt As Long, ok As Boolean

    cbo.Clear
    If tbl.ListRows.Count = 0 Then Exit Sub

    data = tbl.DataBodyRange.value
    cList = tbl.ListColumns(listCol).Index
    If Len(filterCol) > 0 Then cFilt = tbl.ListColumns(filterCol).Index

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    For i = 1 To UBound(data, 1)
        If cFilt = 0 Then
            ok = True
        Else
            ok = (StrComp(CStr(data(i, cFilt)), CStr(filterVal), vbTextCompare) = 0)
        End If
        If ok And Len(data(i, cList)) > 0 Then dict(CStr(data(i, cList))) = Empty
    Next i

    If dict.Count = 0 Then Exit Sub

    keys = dict.keys
    For i = 0 To UBound(keys) - 1                 ' simple sort
        For j = i + 1 To UBound(keys)
            If StrComp(keys(i), keys(j), vbTextCompare) > 0 Then
                tmp = keys(i): keys(i) = keys(j): keys(j) = tmp
            End If
        Next j
    Next i

    cbo.List = keys
End Sub

