VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_ID QR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Detail_Format(Cancel As Integer, FormatCount As Integer)
     Dim imgPath As String
    imgPath = DownloadQRImage(Me.[ID Karyawan])

    If Len(Dir(imgPath)) > 0 Then
        Me.QRImg.Picture = imgPath
    Else
        Me.QRImg.Picture = "" ' Or set to a placeholder image
    End If
End Sub
