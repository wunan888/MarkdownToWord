VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMDInput 
   Caption         =   "粘贴Markdown内容"
   ClientHeight    =   6045
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8385.001
   OleObjectBlob   =   "frmMDInput.frx":0000
   StartUpPosition =   1  '所有者中心
End
Attribute VB_Name = "frmMDInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Canceled As Boolean


Private Sub btnCancel_Click()
    Canceled = True
    txtContent.text = ""
    Me.Hide
End Sub

Private Sub btnOK_Click()
    Canceled = False
    Me.Hide
End Sub

Private Sub txtContent_Change()

End Sub

Private Sub UserForm_Click()

End Sub
