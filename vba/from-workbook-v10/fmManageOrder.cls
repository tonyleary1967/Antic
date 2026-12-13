Attribute VB_Name = "fmManageOrder"
Attribute VB_Base = "0{36E16347-7FFD-4D14-83C2-D6BE8C794271}{989CCFB8-41ED-4504-82E8-75E913F27781}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnActivateOrders_Click()
    Dim i As Long
    
    For i = 0 To Me.FilteredOrders.ListCount - 1
        If Me.FilteredOrders.Selected(i) Then
        
        If Not SetTableValue(Sheets("Orders").ListObjects("Orders"), "ID", CStr(Me.FilteredOrders.List(i, 0)), "Entry Status", "Active") _
            Then MsgBox "Not found"
            
        End If
    Next i

    Call UpdateOrder
    
End Sub

Private Sub btnClose_Click()
    Hide
End Sub

Private Sub btnDeleteOrders_Click()
    Dim i As Long
    For i = 0 To Me.FilteredOrders.ListCount - 1
        If Me.FilteredOrders.Selected(i) Then
        
        If Not SetTableValue(Sheets("Orders").ListObjects("Orders"), "ID", CStr(Me.FilteredOrders.List(i, 0)), "Entry Status", "Deleted") _
            Then MsgBox "Not found"
            
            'Delete
            'Set Status to Deleted
            
            
'            Call DeleteRecordFromTable("Orders", _
'                          CStr(Me.FilteredOrders.List(i, 0)), _
'                          "ID")
                          
 '           Call DeleteRecordFromTable("OrdersRaw", _
  '                        CStr(Me.FilteredOrders.List(i, 0)), _
   '                       "ID")
        End If
    Next i
    
    Call UpdateOrder
    
End Sub

Private Sub cbxCustomer_Change()

    Call UpdateOrder
                        
End Sub

Sub UpdateOrder()
    n = FillListBoxFiltered(Me.FilteredOrders, "Orders", "Customer", _
                        Me.cbxCustomer.value, "contains", _
                        Array("ID", "Order Date", "Customer", "Order Value", "Entry Status"))
End Sub
