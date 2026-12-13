Attribute VB_Name = "ufManageSuppliers"
Attribute VB_Base = "0{7F10D963-839A-4E2C-9D9C-4A4B7F711A60}{0C377D05-D02C-422E-8EE3-4D75DA50720E}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnAdd_Click()

End Sub

Private Sub btnAddSupplier_Click()
    ufAddSupplier.Show
End Sub

Private Sub btnClose_Click()
    Hide
End Sub

Private Sub btnContractManagement_Click()
    
    If cbxSupplierName = "" Then
        MsgBox "Please select a supplier"
    Else:
        ufContractManagement.Show
    End If
    
End Sub
Sub fillTermDetails()

    n = FillListBoxFiltered(Me.lbContractTerms, "Supplier_Contract_Junction", "Supplier", _
                        Me.cbxSupplierName.value, "contains", _
                        Array("Term", "P1Name", "P1Amnt", "P2Name", "P2Amnt", "P3Name", "P3Amnt"))
End Sub

Private Sub cbxContractTerm_Change()
    Call fillTermDetails
End Sub

Private Sub CommandButton1_Click()
    Hide
End Sub

Private Sub cbxSupplierName_Change()
    WorkingSupplier.Name = cbxSupplierName.value
    Call fillTermDetails
End Sub

Private Sub UserForm_Activate()

     Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("Suppliers")
     If Not lo.DataBodyRange Is Nothing Then
         cbxSupplierName.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
          Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("SupplierTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxSupplierType.List = lo.ListColumns("Type").DataBodyRange.value
     End If
     
          Entity = IsSupplier
     
End Sub


