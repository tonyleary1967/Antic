Attribute VB_Name = "ufAddProduct"
Attribute VB_Base = "0{7B9F1DDE-52AD-4136-98BA-8EAAA47638B2}{BE25A8C4-0EC3-4A3D-95D7-50BF713A0B3D}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim PrdName As String, prdDesc As String


Private Sub btnAddProduct_Click()
    
    Call UpdateProduct
    
    'If Product exists ask update
    Dim s As String
    s = TableLookup("Products", "Name", PrdName, "Name")
    
    If s <> "" Then
    
        Call MsgBox("Product already exists")
        btnAddProduct.Enabled = False
        Exit Sub
    Else
            btnAddProduct.Enabled = True
    End If
    
    With WorkingProduct
    
        AddRowByName Sheets("Product").ListObjects("Products"), "Name", .Name, "Description", .Description, "Margin", .Margin
    
    End With
    
    Hide
    
End Sub

Sub UpdateProduct()

    If tbProductName.value <> "" Then PrdName = tbProductName.value
    
    If tbDescription.value <> "" Then prdDesc = tbDescription.value
    
    WorkingProduct.Name = tbProductName.value
    WorkingProduct.Description = tbDescription
    
    If IsNumeric(tbMgn.value) Then WorkingProduct.Margin = tbMgn.value
    
End Sub


Private Sub btnCfgProduct_Click()
    ufCfgNewProduct.Show
End Sub

Private Sub CommandButton2_Click()
    btnAddProduct.Enabled = True
    Hide
End Sub

Private Sub tbMgn_Change()
    Call UpdateProduct
End Sub

Private Sub tbProductName_Change()
    Call UpdateProduct
End Sub

Private Sub tbProductName_Exit(ByVal Cancel As MSForms.ReturnBoolean)
   'If Product exists ask update
    Dim s As String
    s = TableLookup("Products", "Name", PrdName, "Name")
    
    If s <> "" Then
    
        Call MsgBox("Product already exists")
        btnAddProduct.Enabled = False
        Exit Sub
    Else
            btnAddProduct.Enabled = True
    End If
    
End Sub

Private Sub UserForm_Activate()
    btnAddProduct.Enabled = True
End Sub

Private Sub UserForm_Initialize()
    tbProductName = ""
    tbDescription = ""
    btnAddProduct.Enabled = True
End Sub
