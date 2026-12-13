Attribute VB_Name = "ufViewContractTerms"
Attribute VB_Base = "0{6893F1F3-C4F0-45AD-B7D0-C26EDCB32919}{BC8F2A83-5687-4026-BE07-2FC41ECD5AF5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnClose_Click()
    Hide
End Sub

Private Sub cbxAppliesTo_Change()
    Dim tbl As ListObject, headers As Variant
    Set tbl = Sheets("Commercial Terms").ListObjects("CommercialTerms")
    If tbl.ListRows.Count = 0 Then Exit Sub
    headers = Application.Transpose(Application.Transpose(tbl.HeaderRowRange.value))
    If cbxAppliesTo.value = "All" Then
        SetupListBox Me, Me.ListBox1, tbl.DataBodyRange.value, headers
    Else
        SetupListBox Me, Me.ListBox1, tbl.DataBodyRange.value, headers, filterCol:="AppliesTo", filterVal:=cbxAppliesTo.value
    End If
End Sub

Private Sub cbxTerms_Change()
    Dim tbl As ListObject, headers As Variant
    Set tbl = Sheets("Commercial Terms").ListObjects("CommercialTerms")
    If tbl.ListRows.Count = 0 Then Exit Sub

    headers = Application.Transpose(Application.Transpose(tbl.HeaderRowRange.value))
    SetupListBox Me, Me.ListBox1, tbl.DataBodyRange.value, headers
End Sub

Private Sub UserForm_Activate()
    Dim lo As ListObject
    Set lo = ThisWorkbook.Worksheets("Commercial Terms").ListObjects("CommercialTerms")
    If Not lo.DataBodyRange Is Nothing Then
        cbxTerms.List = lo.ListColumns("Name").DataBodyRange.value
    End If
     
    Set lo = ThisWorkbook.Worksheets("Commercial Terms").ListObjects("AppliesTo")
    If Not lo.DataBodyRange Is Nothing Then
        cbxAppliesTo.List = lo.ListColumns("Applies To").DataBodyRange.value
    End If
     
End Sub


