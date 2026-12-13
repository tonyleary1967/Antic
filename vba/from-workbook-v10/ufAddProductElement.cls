Attribute VB_Name = "ufAddProductElement"
Attribute VB_Base = "0{F1C13B20-CD21-487A-A637-C20D23974A3A}{9500140B-9DB0-43FE-86A7-679180AE7719}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim NewElement As Element

Private Sub btnAdd_Click()
    'Add record to Element Table
    With NewElement
        Call AddRecordToTable("Elements", Array("=""E""& TEXT(ROWS(Elements[#Headers]:@[Element_ID]) - 1,""000"")", .Type, .Name, .Description, "Active"))
    End With
End Sub

Sub UpdateElement()

    With NewElement
        If tbName <> "" Then .Name = tbName.value
        If cbxElementType <> "" Then .Type = cbxElementType.value
        If tbDescription <> "" Then .Description = tbDescription.value
    End With
    
End Sub

Private Sub btnCancel_Click()
    Hide
End Sub

Private Sub btnElementSource_Click()
    ufAddElementSource.Show
End Sub

Private Sub cbxElementType_Change()
    Call UpdateElement
End Sub

Private Sub tbDescription_Change()
    Call UpdateElement
End Sub

Private Sub tbName_Change()
    Call UpdateElement
End Sub

Private Sub UserForm_Initialize()
 Dim lo As ListObject
 
    Set lo = ThisWorkbook.Worksheets("Product").ListObjects("ElementTypes")
    If Not lo.DataBodyRange Is Nothing Then
        cbxElementType.List = lo.ListColumns("Type").DataBodyRange.value
    End If
     
    With NewElement
        .Name = ""
        .Type = ""
        .Description = ""
    End With

End Sub
