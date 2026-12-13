Attribute VB_Name = "clsCheckBoxEvents"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Public WithEvents Chk As MSForms.CheckBox
Attribute Chk.VB_VarHelpID = -1

Private Sub Chk_Change()
    MsgBox Chk.Name & " is now " & IIf(Chk.value, "ticked", "unticked")
End Sub
