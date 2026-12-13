Attribute VB_Name = "GlobalFuncs"

Sub addLabel(ByRef uf As UserForm, caption As String, lLeft As Double, lTop As Double)

Dim theLabel As Label
Dim labelCounter As Integer

    Set theLabel = uf.Controls.Add("Forms.Label.1", caption, True)
    With theLabel
        .caption = caption
        .Left = lLeft
        .Width = 150
        .top = lTop
    End With
End Sub

Sub addCheckBox(ByRef uf As UserForm, caption As String, lLeft As Double, lTop As Double)

Dim theCb As Control

    Set theCb = uf.Controls.Add("Forms.Checkbox.1", caption, True)
    With theCb
        .caption = caption
        .Left = lLeft
        .Width = 150
        .top = lTop
    End With
End Sub

Sub AddToArray(arr As Variant, ByVal value As Variant)
    Dim n As Long
    If IsArrayEmpty(arr) Then
        ReDim arr(0 To 0)
    Else
        n = UBound(arr) + 1
        ReDim Preserve arr(0 To n)
    End If
    arr(UBound(arr)) = value
End Sub

Function IsArrayEmpty(arr As Variant) As Boolean
    On Error Resume Next
    IsArrayEmpty = (UBound(arr) < LBound(arr))
    If Err.Number <> 0 Then IsArrayEmpty = True   ' never dimensioned
    On Error GoTo 0
End Function
