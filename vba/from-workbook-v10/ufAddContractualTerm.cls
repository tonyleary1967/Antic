Attribute VB_Name = "ufAddContractualTerm"
Attribute VB_Base = "0{BBB6DA7C-90B8-48D4-839B-439362C552C2}{F385FDFA-28E4-4363-8EBE-6AAD29D8173A}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim WorkingTerm As ContractTerm

Private Sub btnAddTerm_Click()

    With WorkingTerm

        AddRowByName Sheets("Commercial Terms").ListObjects("CommercialTerms"), "Name", .Name, "Type", .Type, _
                        "Description", .Description, "P1Name", .P1Name, "P2Name", .P2Name, "P3Name", .P3Name
    End With
    
End Sub
Sub UpdateTerm()
    
    With WorkingTerm
    
        If tbName.value <> "" Then .Name = tbName.value
        If cbxTermType.value <> "" Then .Type = cbxTermType.value
        If tbDescription.value <> "" Then .Description = tbDescription.value
        If tbPN1.value <> "" Then .P1Name = tbPN1.value
        If tbPN2.value <> "" Then .P2Name = tbPN2.value
        If tbPN3.value <> "" Then .P3Name = tbPN3.value
    
    End With
    
End Sub
Private Sub btnDone_Click()
    Hide
End Sub

Private Sub btnViewCurrentTerms_Click()
    ufContractManagement.Show
End Sub

Private Sub cbxTermType_Change()
    
    Call UpdateTerm
    
End Sub

Private Sub tbDescription_Change()
    Call UpdateTerm
End Sub

Private Sub tbName_Change()
    Call UpdateTerm
End Sub

Private Sub tbPN1_Change()
    Call UpdateTerm
End Sub

Private Sub tbPN2_Change()
    Call UpdateTerm
End Sub

Private Sub tbPN3_Change()
    Call UpdateTerm
End Sub


Private Sub UserForm_Activate()
 Dim lo As ListObject
 
    Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("ContractTermTypes")
    If Not lo.DataBodyRange Is Nothing Then
        cbxTermType.List = lo.ListColumns("CT Type").DataBodyRange.value
        cbxTermType.ListIndex = 0
    End If
End Sub

Private Sub UserForm_Initialize()
 Dim lo As ListObject
 
    Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("ContractTermTypes")
    If Not lo.DataBodyRange Is Nothing Then
        cbxTermType.List = lo.ListColumns("CT Type").DataBodyRange.value
    End If
End Sub
