VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCampo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================
' clsCampo - liga os eventos dos campos do formulario de orcamento
' (os controles sao criados em tempo de execucao pelo modFrete)
'==============================================================
Option Explicit

Public WithEvents Txt As MSForms.TextBox
Attribute Txt.VB_VarHelpID = -1
Public WithEvents Cmb As MSForms.ComboBox
Attribute Cmb.VB_VarHelpID = -1
Public WithEvents Btn As MSForms.CommandButton
Attribute Btn.VB_VarHelpID = -1
Public Acao As String

Private Sub Txt_Change()
    FormAtualizar
End Sub

Private Sub Cmb_Change()
    FormAtualizar
End Sub

Private Sub Btn_Click()
    FormBotao Acao
End Sub
