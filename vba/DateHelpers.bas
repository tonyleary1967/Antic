Attribute VB_Name = "DateHelpers"
' UK date handling that doesn't depend on the PC's region settings.
Option Explicit

' Parses dd/mm/yyyy (also dd-mm-yy, dd.mm.yyyy). Returns True and sets result if valid.
Public Function ParseUKDate(ByVal s As String, ByRef result As Date) As Boolean
    Dim parts As Variant, d As Long, m As Long, y As Long
    s = Replace(Replace(Trim(s), "-", "/"), ".", "/")
    parts = Split(s, "/")
    If UBound(parts) <> 2 Then Exit Function
    If Not (IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2))) Then Exit Function

    d = CLng(parts(0)): m = CLng(parts(1)): y = CLng(parts(2))
    If y < 100 Then y = y + 2000
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function

    result = DateSerial(y, m, d)
    ParseUKDate = (Day(result) = d)          ' rejects 31/02 etc.
End Function

' Formats a date for display in a TextBox
Public Function UKDate(ByVal dt As Date) As String
    UKDate = Format(dt, "dd/mm/yyyy")
End Function
