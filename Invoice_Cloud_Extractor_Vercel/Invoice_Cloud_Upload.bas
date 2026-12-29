Attribute VB_Name = "InvoiceCloudExtractor"
Option Explicit

' Set these two constants after deploying the Python API.
Private Const API_URL As String = "https://YOUR-SERVICE-NAME.onrender.com/extract"
Private Const API_KEY As String = "PASTE_YOUR_RENDER_API_KEY_HERE"

Public Sub UploadInvoicePDF()
    Dim fd As FileDialog, filePath As String
    Dim bytes() As Byte, payload As String, responseText As String
    Dim http As Object, ws As Worksheet
    Dim rows() As String, pair() As String
    Dim i As Long, cellAddress As String, cellValue As String

    If InStr(API_URL, "YOUR-SERVICE-NAME") > 0 Or InStr(API_KEY, "PASTE_") > 0 Then
        MsgBox "First configure API_URL and API_KEY in the VBA module. See README.", vbExclamation
        Exit Sub
    End If

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select a PDF invoice"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "PDF files", "*.pdf"
        If .Show <> -1 Then Exit Sub
        filePath = .SelectedItems(1)
    End With

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.StatusBar = "Reading PDF and sending it to the cloud extractor..."

    bytes = ReadBinaryFile(filePath)
    payload = "{""filename"":""" & JsonEscape(Dir(filePath)) & """,""file_base64"":""" & Base64Encode(bytes) & """}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", API_URL, False
    http.SetRequestHeader "Content-Type", "application/json"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY
    http.SetTimeouts 15000, 15000, 30000, 120000
    http.Send payload

    If http.Status <> 200 Then
        Err.Raise vbObjectError + 100, "InvoiceCloudExtractor", _
                  "Cloud API returned HTTP " & http.Status & ": " & http.ResponseText
    End If

    responseText = http.ResponseText
    Set ws = ThisWorkbook.Worksheets("Invoice Data")
    rows = Split(Replace(responseText, vbCr, ""), vbLf)

    For i = LBound(rows) To UBound(rows)
        If Len(Trim$(rows(i))) > 0 Then
            pair = Split(rows(i), vbTab, 2)
            If UBound(pair) = 1 Then
                cellAddress = Trim$(pair(0))
                cellValue = pair(1)
                If IsAllowedCell(cellAddress) Then
                    If cellAddress = "C16" Or cellAddress = "E28" Or cellAddress = "E29" Or cellAddress = "B12" Then
                        ws.Range(cellAddress).Value = ParseAmount(cellValue)
                    ElseIf cellAddress = "A16" Then
                        ws.Range(cellAddress).Value = Val(cellValue)
                    ElseIf cellAddress = "D16" Then
                        ws.Range(cellAddress).Value = Val(Replace(cellValue, "%", "")) / 100
                    Else
                        ws.Range(cellAddress).Value = cellValue
                    End If
                End If
            End If
        End If
    Next i

    ws.Calculate
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Invoice extracted from the cloud API. Please review all values before using them.", vbInformation
    Exit Sub

Failed:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Invoice import failed: " & Err.Description, vbExclamation
End Sub

Private Function ReadBinaryFile(ByVal path As String) As Byte()
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' binary
    stream.Open
    stream.LoadFromFile path
    ReadBinaryFile = stream.Read
    stream.Close
End Function

Private Function Base64Encode(ByRef data() As Byte) As String
    Dim doc As Object, node As Object
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set node = doc.createElement("b64")
    node.DataType = "bin.base64"
    node.nodeTypedValue = data
    Base64Encode = Replace(Replace(node.Text, vbCr, ""), vbLf, "")
End Function

Private Function JsonEscape(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    JsonEscape = s
End Function

Private Function ParseAmount(ByVal s As String) As Variant
    Dim t As String
    t = Replace(s, "$", "")
    t = Replace(t, ",", "")
    t = Trim$(t)
    If IsNumeric(t) Then ParseAmount = CDbl(t) Else ParseAmount = s
End Function

Private Function IsAllowedCell(ByVal addr As String) As Boolean
    Select Case addr
        Case "B8", "B9", "B10", "B11", "B12", "F8", "F9", "F10", "F11", "F12", _
             "A16", "B16", "C16", "D16", "E28", "E29", "B33", "B34"
            IsAllowedCell = True
    End Select
End Function
