VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Main Menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub DataCard_Click()
    DoCmd.OpenForm "ID Card Form"
End Sub

Private Sub EmployeeDatabase_Click()
    DoCmd.OpenForm "ID Card Database"
End Sub

Private Sub LogoutBtn_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "Login Page"
End Sub

Private Sub PrintPreview_Click()
    DoCmd.OpenReport "ID Card Full", acViewPreview
End Sub

Private Sub VisitorCard_Click()
    'DoCmd.OpenForm "Visitor Card Database"
    DoCmd.OpenForm "Visitor Card Choices"
End Sub
