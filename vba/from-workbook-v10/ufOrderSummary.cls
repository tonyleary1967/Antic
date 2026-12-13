Attribute VB_Name = "ufOrderSummary"
Attribute VB_Base = "0{37062EF2-0E08-4F99-BFF9-DA87113D257C}{DAD13DA6-A38E-4E94-AF1A-1836AA3CCCFD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnClose_Click()
    Hide
End Sub

Private Sub UserForm_Activate()
         Dim lo As ListObject
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("Customers")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCustomer.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCustomerType.List = lo.ListColumns("Customer Type").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Product").ListObjects("Products")
     If Not lo.DataBodyRange Is Nothing Then
         cbxProduct.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Orders").ListObjects("Orders")
     If Not lo.DataBodyRange Is Nothing Then
         cbxOrder.List = lo.ListColumns("Description").DataBodyRange.value
     End If
     
End Sub
