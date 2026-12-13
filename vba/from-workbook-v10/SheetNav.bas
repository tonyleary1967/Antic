Attribute VB_Name = "SheetNav"
Sub OpenParams()
Attribute OpenParams.VB_ProcData.VB_Invoke_Func = "m\n14"
    ufPlanSensitivities.Show (vbModeless)
End Sub

Sub OpenNewOrder()
Attribute OpenNewOrder.VB_ProcData.VB_Invoke_Func = "o\n14"
    frmOrderEntry.Show (vbModeless)
End Sub

Sub OpenHome()
Attribute OpenHome.VB_ProcData.VB_Invoke_Func = "h\n14"
    TacheterHome.Show (vbModeless)
End Sub

Sub OpenOOC()
    ufOOCEntry.Show '(vbModeless)
End Sub

Sub OpenManageCustomers()
    ufManageCustomers.Show (vbModeless)
End Sub

Sub OpenManageProducts()
    ufManageProducts.Show '(vbModeless)
End Sub

Sub OpenManageSuppliers()
    ufManageSuppliers.Show (vbModeless)
End Sub

Sub OpenManageElements()
    ufAddProductElement.Show
End Sub
