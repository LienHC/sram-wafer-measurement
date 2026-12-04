VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RecordStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private fileSystem As Object, writer As Object, reader As Object
Private path As String, total As Long, firstRow As Variant

Private Sub Class_Initialize()
    Dim candidate As String, attempt As Long, code As Long, description As String
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    For attempt = 1 To 10
        candidate = fileSystem.BuildPath(fileSystem.GetSpecialFolder(2), "sram_rows_" & fileSystem.GetTempName)
        On Error Resume Next
        Err.Clear
        Set writer = fileSystem.CreateTextFile(candidate, False, True)
        code = Err.Number: description = Err.Description
        On Error GoTo 0
        If Not writer Is Nothing Then
            path = candidate
            Exit Sub
        End If
        If code <> 58 Then Err.Raise code, "RecordStore", description
    Next
    Err.Raise vbObjectError + 314, "RecordStore", "Unable to create a unique temporary record file"
End Sub

Public Property Get Count() As Long
    Count = total
End Property

Public Property Get Header() As Variant
    Header = firstRow
End Property

Private Function encode(ByVal value As Variant) As String
    Dim text As String, escape As String
    escape = ChrW(1)
    Select Case VarType(value)
    Case vbEmpty
        encode = "E"
        Exit Function
    Case vbString
        text = Replace(CStr(value), escape, escape & "e")
        text = Replace(text, vbTab, escape & "t")
        text = Replace(text, vbCr, escape & "r")
        text = Replace(text, vbLf, escape & "n")
        text = Replace(text, vbNullChar, escape & "0")
        encode = "S" & text
    Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
        encode = "N" & Trim$(Str$(CDbl(value)))
    Case Else
        Err.Raise vbObjectError + 311, "RecordStore", "Unsupported record field type " & VarType(value)
    End Select
End Function

Public Sub Add(ByVal row As Variant)
    Dim fields() As String, i As Long
    If writer Is Nothing Then Err.Raise vbObjectError + 312, "RecordStore", "Record store is already in read mode"
    ReDim fields(0 To UBound(row) - LBound(row))
    For i = LBound(row) To UBound(row)
        fields(i - LBound(row)) = encode(row(i))
    Next
    writer.WriteLine Join(fields, vbTab)
    If total = 0 Then firstRow = row
    total = total + 1
End Sub

Public Sub ResetRead()
    If Not writer Is Nothing Then writer.Close
    Set writer = Nothing
    If Not reader Is Nothing Then reader.Close
    Set reader = fileSystem.OpenTextFile(path, 1, False, -1)
End Sub

Public Function ReadNext(ByRef row As Variant) As Boolean
    Dim fields As Variant, values() As Variant, i As Long, text As String, escape As String
    If reader Is Nothing Then ResetRead
    If reader.AtEndOfStream Then Exit Function
    fields = Split(reader.ReadLine, vbTab)
    ReDim values(0 To UBound(fields))
    escape = ChrW(1)
    For i = 0 To UBound(fields)
        text = Mid$(fields(i), 2)
        Select Case Left$(fields(i), 1)
        Case "E"
            values(i) = Empty
        Case "N"
            values(i) = Val(text)
        Case "S"
            text = Replace(text, escape & "t", vbTab)
            text = Replace(text, escape & "r", vbCr)
            text = Replace(text, escape & "n", vbLf)
            text = Replace(text, escape & "0", vbNullChar)
            values(i) = Replace(text, escape & "e", escape)
        Case Else
            Err.Raise vbObjectError + 313, "RecordStore", "Invalid temporary record field"
        End Select
    Next
    row = values
    ReadNext = True
End Function

Public Sub CloseStore()
    On Error Resume Next
    If Not writer Is Nothing Then writer.Close
    If Not reader Is Nothing Then reader.Close
    Set writer = Nothing: Set reader = Nothing
    If Len(path) Then
        If fileSystem.FileExists(path) Then fileSystem.DeleteFile path, True
    End If
    path = ""
End Sub

Private Sub Class_Terminate()
    CloseStore
End Sub
