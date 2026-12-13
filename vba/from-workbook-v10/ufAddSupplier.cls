Attribute VB_Name = "ufAddSupplier"
Attribute VB_Base = "0{DB339BED-01AD-420E-9319-EFD3488ADA9E}{71935945-9011-4D47-9F00-98AFEDB70FF3}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub btnAddSupplier_Click()

        AddRowByName Sheets("Supplier").ListObjects("Suppliers"), "Name", tbSupplierName.value, _
                            "Type", cbxSupplierType.value

        AddRowByName Sheets("Supplier").ListObjects("Supplier_Contract_Junction"), "Supplier", tbSupplierName, "Term", "Payment Terms", _
                            "P1Amnt", tbPaymentTerms.value, "P2Amnt", 0, "P3Amnt", 0
        
        AddRowByName Sheets("Supplier").ListObjects("Supplier_Contract_Junction"), "Supplier", tbSupplierName, "Term", "Trading Currency", _
                            "P1Amnt", cbxFX.value, "P2Amnt", 0, "P3Amnt", 0
    Hide
End Sub

Private Sub UserForm_Activate()
     Dim lo As ListObject
     
     
     Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("SupplierTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxSupplierType.List = lo.ListColumns("Type").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("FX").ListObjects("FX")
     If Not lo.DataBodyRange Is Nothing Then
         cbxFX.List = lo.ListColumns("Currency").DataBodyRange.value
     End If
     
End Sub
