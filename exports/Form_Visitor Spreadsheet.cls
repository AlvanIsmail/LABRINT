VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Visitor Spreadsheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Form_DblClick(Cancel As Integer)
    Me.Refresh  ' Ensure the current row is selected
    DoCmd.OpenForm "Visitor Form", acNormal, , "[No] = " & Me![No]
End Sub
