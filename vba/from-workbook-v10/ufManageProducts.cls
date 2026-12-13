Attribute VB_Name = "ufManageProducts"
Attribute VB_Base = "0{AC15FAAD-E002-48C1-9D19-D8A3EE1B762B}{E093727D-D78B-4DF6-A63A-328CFED95570}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnAddProductElement_Click()
    ufAddProductElement.Show
End Sub

Private Sub btnElementSource_Click()
    ufAddElementSource.Show
End Sub

Private Sub btnNewProduct_Click()
    ufAddProduct.Show
    Call PopulateForm
End Sub

Private Sub cbxProduct_Change()

    n = FillListBoxFiltered(Me.lbProductFeatures, "ProductAssy", "Product", _
                        Me.cbxProduct.value, "contains", _
                        Array("ProductId", "Element", "Supplier", "LeadTime"))
    
    WorkingProduct.Name = cbxProduct.value

End Sub

Private Sub CommandButton1_Click()
    Hide
End Sub

Private Sub CommandButton2_Click()
    WorkingProduct.Name = cbxProduct.value
    ufCfgNewProduct.Show
End Sub

Sub PopulateForm()

     Dim lo As ListObject
     Set lo = ThisWorkbook.Worksheets("Product").ListObjects("Products")
     If Not lo.DataBodyRange Is Nothing Then
         cbxProduct.List = lo.ListColumns("Name").DataBodyRange.value
         cbxProduct.ListIndex = lo.ListRows.Count - 1
     End If
     
End Sub

Private Sub UserForm_Initialize()
    Call PopulateForm
End Sub
