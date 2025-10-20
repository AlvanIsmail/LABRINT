Attribute VB_Name = "Module Download QR"
Option Compare Database

Public Function DownloadQRImage(EmpID As String) As String
    Dim strURL As String
    Dim strFileName As String
    Dim http As Object
    Dim stream As Object

    strURL = "https://api.qrserver.com/v1/create-qr-code/?size=150x150&data=" & EmpID
    strFileName = "C:\Temp\QR\" & EmpID & ".png"
    
    On Error GoTo Failed

    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", strURL, False
    http.Send

    If http.Status = 200 Then
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 1 ' Binary
        stream.Open
        stream.Write http.responseBody
        stream.SaveToFile strFileName, 2 ' Overwrite
        stream.Close
    Else
        strFileName = ""
    End If

    DownloadQRImage = strFileName
    Exit Function

Failed:
    MsgBox "Download Failed."
    DownloadQRImage = ""
End Function
