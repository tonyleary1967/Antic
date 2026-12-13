Attribute VB_Name = "TacheterHome"
Attribute VB_Base = "0{2E9F6CCC-012B-43FC-ACAF-1B4F12E0CB5F}{61BDA56E-B979-4DDF-90F7-30EBB6C94AA6}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnClose_Click()
    Hide
    'Unload (Me)
End Sub

Private Sub btnCommercialTerms_Click()
    ufAddContractualTerm.Show
End Sub

Private Sub btnManageCustomers_Click()
    Call OpenManageCustomers
End Sub

Private Sub btnManageProducts_Click()
    Call OpenManageProducts
End Sub

Private Sub btnManageSuppliers_Click()
    Call OpenManageSuppliers
End Sub

Private Sub btnModel_Click()
    Call OpenParams
End Sub

Private Sub btnOOC_Click()
    Call OpenOOC
End Sub

Private Sub btnOrders_Click()
    Call OpenNewOrder
End Sub

Private Sub btnPrintReport_Click()
    frmSelectOutputSheets.Show
End Sub

Private Sub CommandButton2_Click()
    Call OpenManageElements
End Sub

