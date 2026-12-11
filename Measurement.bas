Attribute VB_Name = "Measurement"
Option Explicit
Private boxPointSheet As Worksheet
Private boxPointNextRow As Long
Private Const currentFailToken As String = "CURRENT_OVER_RANGE"
Private Const mapBandCount As Long = 8
Private Const NUM As String = "([-+]?[0-9]*\.?[0-9]+([Ee][-+]?[0-9]+)?)"
Private location As String
Private runStarted As Double, lastProgress As Double
Private fileNumber As Long, fileTotal As Long, lotNumber As Long, lotTotal As Long
Private running As Boolean
Private lastFraction As Double
Private errorCode As Long, errorLine As Long, errorSource As String, errorDescription As String
Private errorProcedure As String, sourceFile As String, sourceLine As Long, sourceTNO As String
Private sourceRecord As String, lastFailure As String
Private Sub captureError(ByVal procedure As String, ByVal lineNumber As Long)
10 If errorCode <> 0 Then Exit Sub
20 errorCode = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
30 errorLine = lineNumber: errorProcedure = procedure
End Sub
Private Sub resetError()
40 errorCode = 0: errorLine = 0: errorSource = "": errorDescription = ""
50 lastFailure = ""
60 errorProcedure = "": sourceFile = "": sourceLine = 0: sourceTNO = "": sourceRecord = ""
End Sub
Private Function officeBitness() As String
#If Win64 Then
80 officeBitness = "64-bit"
#Else
100 officeBitness = "32-bit"
#End If
End Function
Private Function errorDetails() As String
120 errorDetails = "Error code: " & errorCode & " (0x" & Hex$(errorCode) & ")" & vbCrLf & _
"Excel: " & officeBitness() & vbCrLf & "Procedure: " & errorProcedure & " / VBA line: " & errorLine & vbCrLf & _
"Stage: " & location & vbCrLf & "Source: " & errorSource & vbCrLf & _
"Description: " & errorDescription & vbCrLf & "ASC: " & sourceFile & vbCrLf & _
"ASC line: " & sourceLine & " / TNO: " & sourceTNO & vbCrLf & _
"Elapsed: " & elapsedText() & vbCrLf & "Raw record: " & Left$(sourceRecord, 1000)
End Function
Private Function saveErrorLog(ByVal detail As String) As String
    Dim log As Worksheet, row As Long, textPath As String, handle As Integer
180 On Error Resume Next
190 Set log = ThisWorkbook.Worksheets("Error Log")
200 If log Is Nothing Then
210 Set log = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
220 log.Name = "Error Log"
230 log.Range("A1:J1").Value2 = Array("Time", "Code", "Procedure", "VBA line", "Stage", "Source ASC", "ASC line", "TNO", "Description", "Raw record")
240 headerBand log.Range("A1:J1")
250 log.Columns("A:J").ColumnWidth = 22
260 log.Columns("E:F").ColumnWidth = 45
270 log.Columns("I:J").ColumnWidth = 60
    End If
280 row = log.Cells(log.Rows.Count, 1).End(xlUp).Row + 1
290 log.Cells(row, 1).Resize(1, 10).NumberFormat = "@"
300 log.Cells(row, 1).Resize(1, 10).Value2 = Array(Format$(Now, "yyyy-mm-dd hh:nn:ss"), errorCode, errorProcedure, errorLine, location, sourceFile, sourceLine, sourceTNO, errorDescription, Left$(sourceRecord, 30000))
310 log.Rows(row).WrapText = True
320 textPath = Environ$("TEMP") & "\SRAM_Wafer_Measurement_Error.log"
330 handle = FreeFile
340 Err.Clear
350 Open textPath For Append As #handle
360 If Err.Number = 0 Then
370 Print #handle, Format$(Now, "yyyy-mm-dd hh:nn:ss")
380 Print #handle, detail
390 Print #handle, String$(60, "-")
400 Close #handle
410 saveErrorLog = textPath
    Else
420 saveErrorLog = "See Error Log in the tool workbook"
    End If
430 On Error GoTo 0
End Function
Private Function elapsedText() As String
    Dim seconds As Long
440 seconds = CLng(((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#)
450 elapsedText = Format$(seconds \ 3600, "00") & ":" & Format$((seconds \ 60) Mod 60, "00") & ":" & Format$(seconds Mod 60, "00")
End Function
Private Sub restoreStatus(ByVal saved As Variant)
460 On Error Resume Next
470 If IsEmpty(saved) Or VarType(saved) = vbBoolean Or UCase$(Trim$(CStr(saved))) = "FALSE" Then
480 Application.StatusBar = False
490 If VarType(Application.StatusBar) = vbString Then
500 If UCase$(Trim$(CStr(Application.StatusBar))) = "FALSE" Then Application.StatusBar = vbNullString
        End If
    Else
510 Application.StatusBar = saved
    End If
520 Err.Clear
530 On Error GoTo 0
End Sub
Private Function listRefreshButton(sh As Worksheet) As Button
    Dim button As Button, top As Double, left As Double
540 top = sh.UsedRange.Top + sh.UsedRange.Height + 6
550 If sh.UsedRange.Rows.Count > 5000 Then top = 0: left = sh.UsedRange.Left + sh.UsedRange.Width + 12
560 For Each button In sh.Buttons
570 If button.Caption = "Generate / Refresh Box Plots" Then
580 button.Top = top: button.Left = left: Set listRefreshButton = button: Exit Function
        End If
    Next
590 Set button = sh.Buttons.Add(left, top, 180, 26)
600 button.Caption = "Generate / Refresh Box Plots": button.Font.Name = "Calibri": button.Font.Size = 10: button.Font.Bold = True
610 button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RefreshListBoxPlots"
620 button.Placement = xlFreeFloating
630 Set listRefreshButton = button
End Function
Public Function CreateListBoxPlots(book As Workbook, Optional ByVal filter As String = "") As Long
    Dim sources As New Collection, source As Worksheet, sh As Worksheet, info As Worksheet, target As Range
    Dim data As Variant, i As Long, prefix As String, baseName As String, plotKey As String, tops As Object
    Dim button As Button, top As Double, count As Long, stepNumber As Long
640 On Error GoTo failed
650 Set tops = dict()
660 For Each source In book.Worksheets
670 If logicalName(source.Name) = "Import Index" Then sources.Add source
    Next
680 For Each source In sources
690 prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
700 data = source.Range("A1").Resize(source.Cells(source.Rows.Count, 1).End(xlUp).Row, 7).Value2
710 For i = 2 To UBound(data, 1)
720 baseName = prefix & "List T" & data(i, 2)
730 If filter = "" Or filter = baseName Then
740 Set target = indexListTarget(book, baseName, CLng(data(i, 1)), CStr(data(i, 3)))
750 If target Is Nothing Then fail "List chart anchor missing: " & baseName
760 Set sh = target.Worksheet
770 If Not tops.Exists(sh.Name) Then
780 Set button = listRefreshButton(sh): tops(sh.Name) = button.Top + button.Height + 18
                End If
790 top = tops(sh.Name): plotKey = "WT" & data(i, 1) & "_" & data(i, 3)
800 stepNumber = stepNumber + 1
810 progress 0.96, "Generating List Box Plot " & stepNumber & ": " & baseName & " " & plotKey, True
820 sourceRecord = "": sourceLine = 0: sourceTNO = CStr(data(i, 2)): sourceFile = prefix & "Import Info (aggregated List data)"
830 count = BuildListBoxPlot(sh, baseName, plotKey, IIf(Len(Trim$(CStr(data(i, 5)))) > 0, CStr(data(i, 5)), "TNO " & data(i, 2)), CStr(data(i, 3)), CStr(data(i, 4)), top, Application.Max(listRefreshButton(sh).Left, sh.Columns("A:B").Width + 12))
840 If count > 0 Then
850 tops(sh.Name) = sh.ChartObjects("BP_" & plotKey).Top + sh.ChartObjects("BP_" & plotKey).Height + 18
860 CreateListBoxPlots = CreateListBoxPlots + 1
                End If
870 progress 0.96, "Completed List Box Plot " & stepNumber & ": " & baseName, True
            End If
        Next
    Next
880 Exit Function
failed:
890 captureError "CreateListBoxPlots", Erl
900 Err.Raise errorCode, errorSource, errorDescription
End Function
Private Sub refreshOutputPlotLinks(book As Workbook)
    Dim output As Worksheet, source As Worksheet, plot As ChartObject, row As Long, address As String, sheetName As String, key As String
910 On Error Resume Next
920 Set output = book.Worksheets("Index")
930 Err.Clear
940 On Error GoTo 0
950 If output Is Nothing Then Exit Sub
960 For row = 5 To output.Cells(output.Rows.Count, 1).End(xlUp).Row
970 If output.Cells(row, 2).Hyperlinks.Count > 0 Then
980 address = output.Cells(row, 2).Hyperlinks(1).SubAddress
990 sheetName = Left$(address, InStrRev(address, "!") - 1)
1000 If Left$(sheetName, 1) = "'" Then sheetName = Mid$(sheetName, 2, Len(sheetName) - 2)
1010 sheetName = Replace(sheetName, "''", "'")
1020 Set source = book.Worksheets(sheetName): Set plot = Nothing
1030 key = "BP_" & output.Cells(row, 5).Value2 & "_" & output.Cells(row, 6).Value2
1040 On Error Resume Next
1050 Set plot = source.ChartObjects(key)
1060 Err.Clear
1070 On Error GoTo 0
1080 output.Cells(row, 10).Hyperlinks.Delete
1090 If plot Is Nothing Then
1100 output.Cells(row, 10).Value2 = "No numeric data"
            Else
1110 indexLink output, row, 10, plot.TopLeftCell, "Open Plot"
            End If
        End If
    Next
End Sub
Public Sub RefreshListBoxPlots()
    Dim sh As Worksheet, selected As Object, count As Long, saved As Variant, detail As String, logPath As String
    Dim savedEvents As Boolean
1120 If running Then Exit Sub
1130 resetError
1140 runStarted = CDbl(Date) + Timer / 86400#
1150 saved = Application.StatusBar
    savedEvents = Application.EnableEvents
1160 On Error GoTo failed
1170 Set sh = ActiveSheet: Set selected = match(sh.Name, "^(L\d+_)?List T\d+")
1180 If selected Is Nothing Then
1190 MsgBox "Select a List sheet to refresh its Box Plots.", vbInformation, "Box Plot"
1200 Exit Sub
    End If
    running = True: lastFraction = 0: Application.EnableEvents = False
1210 count = CreateListBoxPlots(sh.Parent, selected.Value)
1220 refreshOutputPlotLinks sh.Parent
1230 sh.Activate
1240 restoreStatus saved
    running = False: Application.EnableEvents = savedEvents
1250 Exit Sub
failed:
1260 detail = errorDetails(): logPath = saveErrorLog(detail)
1270 restoreStatus saved
    running = False: Application.EnableEvents = savedEvents
1280 MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Box Plot Error"
End Sub
Private Sub progress(ByVal fraction As Double, ByVal stageName As String, Optional ByVal force As Boolean = False)
    Dim filled As Long, statusText As String
1290 If Not running Then Exit Sub
1300 If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Or Len(CStr(Application.StatusBar)) = 0 Then force = True
1310 If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
1320 lastProgress = CDbl(Date) + Timer / 86400#
1330 fraction = Application.Max(lastFraction, Application.Min(1, Application.Max(0, fraction)))
1340 lastFraction = fraction
1350 filled = Int(fraction * 20)
1360 statusText = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
1370 Application.StatusBar = statusText
1380 DoEvents
1390 If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Then Application.StatusBar = statusText
End Sub
Private Function dict() As Object
1400 Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
1410 Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
1420 If cache Is Nothing Then Set cache = dict()
1430 If Not cache.Exists(pattern) Then
1440 Set rx = CreateObject("VBScript.RegExp")
1450 rx.pattern = pattern: rx.IgnoreCase = True
1460 cache.Add pattern, rx
    End If
1470 Set hits = cache(pattern).Execute(s)
1480 If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
1490 If label = "LOTID|LOT" Then
1500 If InStr(1, s, "LOT", vbTextCompare) = 0 Then Exit Function
    Else
1510 If InStr(1, s, label, vbTextCompare) = 0 Then Exit Function
    End If
1520 Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
1530 If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
1540 If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
1550 integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
1560 Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
1570 For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
1580 location = "Config row " & r
1590 If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
1600 k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
1610 u = UCase$(Trim$(sh.Cells(r, 2).Value2))
1620 nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
1630 If d.Exists(k) Then
1640 prior = d(k)
1650 If prior(1) = "" Then prior(1) = nm
1660 If u <> "" Then
1670 If prior(0) = "" Then
1680 prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
1690 prior(3) = r
                    End If
                End If
1700 d(k) = prior
            Else
1710 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
1720 If d.Count = 0 Then fail "No configured TNO"
1730 Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As RecordStore, ByVal chunk As Long)
    Dim ascStream As Object, fs As Object, buf As String, tail As String, p As Long, ln As Long
    Dim bytes As Double, consumed As Double
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
1740 On Error GoTo bad
1750 location = "Open " & path
1760 Set fs = CreateObject("Scripting.FileSystemObject")
1770 bytes = fs.GetFile(path).Size
1780 Set ascStream = fs.OpenTextFile(path, 1, False, 0)
1790 Do While Not ascStream.AtEndOfStream
1800 buf = ascStream.Read(chunk): consumed = consumed + Len(buf): tail = tail & buf
1810 progress 0.5 * ((fileNumber - 1) + Application.Min(1, consumed / Application.Max(1, bytes))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
1820 p = InStr(tail, vbLf)
1830 Do While p > 0
1840 line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
1850 ln = ln + 1
1860 parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1870 p = InStr(tail, vbLf)
        Loop
    Loop
1880 If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1890 ascStream.Close: Set ascStream = Nothing
1900 If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
1910 Set m = match(st, "^[A-Za-z_-]*(\d+)$")
1920 If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
1930 rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1940 Exit Sub
bad:
1950 captureError "readASC", Erl
1960 On Error Resume Next
1970 If Not ascStream Is Nothing Then ascStream.Close
1980 On Error GoTo 0
1990 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As RecordStore, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
2000 On Error GoTo parseFailed
2010 sourceFile = path: sourceLine = ln: sourceRecord = s
2020 location = "Parse " & path & " line " & ln
    Dim original As String: original = s
2030 k = field(s, "LOTID|LOT")
2040 If k <> "" Then
2050 If lot <> "" And k <> lot Then fail "LOT changes within file"
2060 lot = k
    End If
2070 k = field(s, "WNO")
2080 If k <> "" Then
2090 k = integerKey(k)
2100 If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
2110 w = k
    End If
2120 k = field(s, "STEP")
2130 If k <> "" Then
2140 If st <> "" And st <> k Then fail "STEP changes within file"
2150 st = k
    End If
2160 If InStr(1, s, "TNO", vbTextCompare) > 0 Then
2170 Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
2180 If Not m Is Nothing Then
2190 t = integerKey(m.SubMatches(0)): x = "": y = ""
2200 s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
2210 fail "Malformed section TNO"
    End If
    End If
2220 sourceTNO = t
2230 If t = "1000" Then
2240 If field(s, "CATLST") <> "" Then
2250 k = field(s, "X"): If k <> "" Then x = k
2260 k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
2270 bits = field(s, "CATLST")
2280 If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
2290 If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
2300 coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
2310 If category > 0 Then
2320 If categories.Exists(coord) Then
2330 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
2340 categories(coord) = category
        End If
2350 Exit Sub
        End If
    End If
2360 If Not cfg.Exists(t) Then Exit Sub
2370 k = field(s, "TNO")
2380 If k <> "" Then
2390 If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
2400 k = field(s, "X"): If k <> "" Then x = k
2410 k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
2420 If labels Is Nothing Then
2430 Set labels = CreateObject("VBScript.RegExp")
2440 labels.Global = True: labels.IgnoreCase = True
2450 labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
2460 For Each hit In labels.Execute(s)
2470 tag = UCase$(hit.SubMatches(0))
    If tag = "FCNTD" Then tag = "FBC"
2480 tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
2490 u = ""
2500 Select Case tag
        Case "CURRENT"
2510 Set m = match(tail, "^" & NUM & "\s*(MA|UA|A)(?=[\s,;\]]|$)")
2520 a = cfg(t)
2530 If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
2540 Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
2550 If m Is Nothing Then
2560 If match(tail, "^[*#?/\-]+(\s*(MA|UA|A))?(?=[\s,;\]]|$)") Is Nothing Then
2570 fail "CURRENT requires a numeric value with A/mA/uA or an unavailable-value symbol"
                End If
2580 v = "-"
    If Not match(tail, "^\*{2,}(\s*(MA|UA|A))?(?=[\s,;\]]|$)") Is Nothing Then v = currentFailToken
            Else
2590 v = Val(m.SubMatches(0))
2600 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
2610 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
     If UCase$(m.SubMatches(2)) = "A" Then
         If u = "mA" Then v = v * 1000# Else v = v * 1000000#
     End If
            End If
        Case "FBC"
2620 Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
2630 If m Is Nothing Then
2640 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
2650 v = "-"
            Else
2660 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
2670 Set m = match(tail, "^" & NUM & "(\s*(MV|UV|V)\b)?(?=[\s,;\]]|$)")
2680 u = "V"
2690 If m Is Nothing Then
2700 If match(tail, "^[*#?/\-]+(\s*(MV|UV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
2710 v = "-"
            Else
2720 v = Val(m.SubMatches(0))
2730 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
     If UCase$(m.SubMatches(3)) = "UV" Then v = v / 1000000#
            End If
        End Select
2740 If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
2750 rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
2760 Exit Sub
parseFailed:
2770 captureError "parseLine", Erl
2780 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
2790 location = "Create sheet " & n
2800 Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As RecordStore, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, a As Variant, header As Variant, j As Long
    Dim used As Long, count As Long, processed As Long, destRow As Long, page As Long
    Dim text As String, part As Long, partCount As Long, overflow As New RecordStore, extra As Worksheet
    Dim baseName As String, recordTable As Boolean, rowLimit As Long
2810 On Error GoTo writeFailed
2820 baseName = sh.Name: recordTable = logicalName(baseName) = "Records"
2830 rowLimit = sh.Rows.Count: destRow = top: page = 1
2840 location = "Prepare " & baseName & " total rows=" & records.Count & " columns=" & width & " / sheet limit=" & rowLimit
2850 If records.Count = 0 Then Exit Sub
2860 If top < 1 Or top > rowLimit Or width < 1 Or width > sh.Columns.Count Then fail "Invalid output range: " & baseName
2870 If Not recordTable And Left$(logicalName(baseName), 6) <> "List T" And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
2880 header = records.Header
2890 records.ResetRead
2900 Do While records.ReadNext(a)
2910 If destRow > rowLimit Then
2920 page = page + 1
2930 Set sh = sheet(sh.Parent, baseName & " " & page)
2940 sh.Columns("I").NumberFormat = "@"
2950 sh.Range("A1").Resize(1, width).Value2 = header
2960 headerBand sh.Range("A1").Resize(1, width)
2970 sh.Columns("A").ColumnWidth = 45: sh.Columns("B:H").ColumnWidth = 14
2980 sh.Columns("I").ColumnWidth = 60: sh.Columns("J").ColumnWidth = 16
2990 destRow = 2
        End If
3000 If used = 0 Then
3010 count = Application.Min(batchSize, records.Count - processed, rowLimit - destRow + 1)
3020 ReDim data(1 To count, 1 To width)
3030 location = "Write " & sh.Name & " output rows " & destRow & "-" & destRow + count - 1 & " / total source rows=" & records.Count
        End If
3040 used = used + 1
3050 If recordTable And processed > 0 Then
3060 sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
3070 sourceRecord = CStr(a(8))
        End If
3080 For j = 1 To width
3090 data(used, j) = a(j - 1)
3100 If VarType(data(used, j)) = vbString Then
3110 text = data(used, j)
3120 If Len(text) > maxText Then
3130 If Not recordTable Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Name & "!" & sh.Cells(destRow + used - 1, j).Address
3140 data(used, j) = Left$(text, maxText)
3150 partCount = (Len(text) - 1) \ maxText + 1
3160 For part = 2 To partCount
3170 overflow.Add Array(destRow + used - 1, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText), sh.Name)
                    Next
                End If
            End If
        Next
3180 processed = processed + 1
3190 If used = count Then
3200 sh.Cells(destRow, 1).Resize(used, width).Value2 = data
3210 destRow = destRow + used: used = 0: Erase data
3220 progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & processed & "/" & records.Count
        End If
    Loop
3230 If overflow.Count > 0 Then
3240 Set extra = sheet(sh.Parent, "Raw Continuation")
3250 extra.Columns("F:G").NumberFormat = "@"
3260 extra.Range("A1:G1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation", "Records sheet")
3270 writeRows extra, overflow, 2, 7
3280 headerBand extra.Range("A1:G1")
3290 extra.Columns("A:E").ColumnWidth = 20
3300 extra.Columns("F").ColumnWidth = 60
3310 extra.Columns("G").ColumnWidth = 20
    End If
3320 Exit Sub
writeFailed:
3330 captureError "writeRows", Erl
3340 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
3350 Set steps = dict()
3360 a = files(idx): wt = 1
3370 For i = 1 To files.Count
3380 b = files(i)
3390 If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
3400 If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
3410 For Each stepNumber In steps.Keys
3420 If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

3430 If specials Then
3440 r.NumberFormat = "General"
3450 Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
3460 c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
3470 Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
3480 c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
3490 If mapScale Then
3500 Set sc = r.FormatConditions.AddColorScale(2)
3510 sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
3520 sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
3530 sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
3540 displayValue = value
3550 If kind = "VMIN" And IsNumeric(value) Then
3560 If value = -99.99 Then displayValue = "-"
3570 If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
3580 r.Interior.Color = RGB(23, 50, 77)
3590 r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
3600 Set used = dict()
3610 For r = 1 To 25
3620 location = "Config row " & r + 4 & " / Map order"
3630 text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
3640 If Left$(text, 1) = "#" Then text = Mid$(text, 2)
3650 If text <> "" Then
3660 n = CLng(integerKey(text))
3670 If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
3680 If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
3690 used.Add CStr(n), r + 4
3700 count = count + 1: result(count) = n
        End If
    Next
3710 For r = 1 To 25
3720 If result(r) = 0 Then
3730 For n = 1 To 25
3740 If Not used.Exists(CStr(n)) Then
3750 count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
3760 waferOrder = result
End Function
Private Sub nameMapRange(sh As Worksheet, ByVal label As String, target As Range)
3770 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & label, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & target.Address
End Sub
Private Function mapDataRanges(sh As Worksheet) As Collection
    Dim result As New Collection, entry As Name, label As String
3780 For Each entry In sh.Names
3790 label = Mid$(entry.Name, InStrRev(entry.Name, "!") + 1)
3800 If label Like "WM_Data_*" Then result.Add entry.RefersToRange
    Next
3810 If result.Count = 0 Then fail "No map data ranges found. Import this report with the current tool."
3820 Set mapDataRanges = result
End Function
Private Function isNumericCell(ByVal value As Variant) As Boolean
3830 If IsError(value) Or IsEmpty(value) Then Exit Function
3840 If VarType(value) = vbString Or VarType(value) = vbBoolean Then Exit Function
3850 isNumericCell = IsNumeric(value)
End Function
Private Function neededDecimals(ByVal value As Double, ByVal current As Long) As Long
    Dim digits As Long, rounded As Double
3860 neededDecimals = current
3870 If value = 0 Or current > 12 Then Exit Function
3880 For digits = current To 12
3890 rounded = Round(value, digits)
3900 If rounded <> 0 Then
3910 If Abs(value - rounded) <= Abs(value) * 0.000000000001 Then
3920 neededDecimals = digits
3930 Exit Function
            End If
        End If
    Next
3940 neededDecimals = 13
End Function
Private Function linkedColorRanges(sh As Worksheet) As Boolean
    Dim value As Variant
3950 On Error Resume Next
3960 value = sh.Evaluate("WM_LinkedRanges")
3970 If Not IsError(value) Then
3980 If VarType(value) = vbBoolean Then linkedColorRanges = value
    End If
3990 Err.Clear
4000 On Error GoTo 0
End Function
Private Sub formatCurrentFailures(area As Range, Optional ByVal red As Boolean = False)
    Dim rule As FormatCondition, address As String
    address = area.Cells(1, 1).Address(False, False)
    Set rule = area.FormatConditions.Add(xlExpression, , "=" & address & "=""" & currentFailToken & """")
    rule.NumberFormat = "0;0;0;""-"""
    If red Then rule.Interior.Color = RGB(255, 0, 0): rule.Font.Color = vbWhite
    rule.StopIfTrue = True: rule.SetFirstPriority
End Sub
Private Sub mapDisplayFormats(area As Range)
    Dim address As String, rule As FormatCondition
4010 area.NumberFormat = "[>=100]0;[>=1]0.0;0.###############"
4020 address = area.Cells(1, 1).Address(False, False)
4030 Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & ")," & address & "=0)")
4040 rule.NumberFormat = "0": rule.StopIfTrue = False: rule.SetFirstPriority
4050 Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & "),ABS(" & address & ")>0,ABS(" & address & ")<1E-15)")
4060 rule.NumberFormat = "0.0#############E+00": rule.StopIfTrue = False: rule.SetFirstPriority
End Sub
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "", Optional ByVal linked As Boolean = False) As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean
4070 Set areas = mapDataRanges(sh)
4080 For Each area In areas
4090 width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
4100 For first = 1 To area.Rows.Count Step stepRows
4110 rows = Application.Min(stepRows, area.Rows.Count - first + 1)
4120 data = area.Cells(first, 1).Resize(rows, width).Value2
4130 For i = 1 To rows
4140 For j = 1 To width
4150 If rows = 1 And width = 1 Then value = data Else value = data(i, j)
4160 If isNumericCell(value) Then
4170 If count = 0 Then minimum = value: maximum = value
4180 If value < minimum Then minimum = value
4190 If value > maximum Then maximum = value
4200 count = count + 1
4210 If Not IsMissing(lower) Then
4220 found = False
4230 For band = 1 To UBound(lower)
4240 If value >= lower(band) Then
4250 If ((kind = "FBC" And Not linked) Or band = UBound(lower)) And value <= upper(band) Then found = True
4260 If (kind <> "FBC" Or linked) And band < UBound(lower) And value < upper(band) Then found = True
                                End If
4270 If found Then Exit For
                            Next
4280 If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
4290 data = Empty
        Next
    Next
4300 mapStatistics = Array(minimum, maximum, count, unmatched)
End Function
Private Function contrastColor(ByVal color As Long) As Long
4310 If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
4320 contrastColor = vbWhite
    Else
4330 contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, numberFormat As String, linked As Boolean
4340 On Error GoTo failed
4350 location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
4360 sh.Calculate
4370 kind = CStr(sh.Evaluate("WM_Kind")): linked = linkedColorRanges(sh)
4380 Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
4390 Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
4400 Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
4410 bands = low.Rows.Count
4420 If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
4430 If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
4440 ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
4450 If stats(2) > 0 Then
4460 For i = 1 To bands
4470 If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
4480 lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
4490 If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
4500 If (kind <> "FBC" Or linked) And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
4510 If kind = "FBC" Then
4520 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
4530 If i > 1 Then
4540 If lower(i) < upper(i - 1) Or (kind = "FBC" And Not linked And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
4550 stats = mapStatistics(sh, lower, upper, kind, linked)
4560 For i = 1 To bands: values(i, 1) = lower(i): Next
4570 appliedLow.Value2 = values
4580 For i = 1 To bands: values(i, 1) = upper(i): Next
4590 appliedHigh.Value2 = values
    End If
4600 numberFormat = "General"
4610 For i = 1 To bands
4620 low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
4630 high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
4640 tryShrinkToFit low.Cells(i, 1).MergeArea
4650 tryShrinkToFit high.Cells(i, 1).MergeArea
    Next
4660 For Each area In areas
4670 area.FormatConditions.Delete
4680 area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
4690 If kind = "VMIN" Then scaleCells area, True
4700 area.NumberFormat = numberFormat
4710 area.WrapText = False: tryShrinkToFit area
4720 If stats(2) > 0 Then
4730 address = area.Cells(1, 1).Address(False, False)
4740 For i = 1 To bands
4750 color = labels.Cells(i, 1).Interior.Color
4760 mode = "<"
4770 If (kind = "FBC" And Not linked) Or i = bands Then mode = "<="
4780 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
4790 Set condition = area.FormatConditions.Add(xlExpression, , formula)
4800 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
4810 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
4820 condition.StopIfTrue = True: condition.SetLastPriority
4830 labels.Cells(i, 1).Font.Color = contrastColor(color)
4840 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
4850 If kind = "FBC" Or kind = "FCNTD" Then
    area.NumberFormat = "0"
    Else
    mapDisplayFormats area
    End If
    If kind = "CURRENT" Then formatCurrentFailures area, True
    Next
4860 mode = "[From, To); Color" & bands & " includes To."
4870 If kind = "FBC" And Not linked Then mode = "Inclusive From and To (whole counts)."
4880 sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
4890 ApplyMapColorBands = stats(2)
4900 Exit Function
failed:
4910 captureError "ApplyMapColorBands", Erl
4920 Err.Raise errorCode, errorSource, errorDescription
End Function
Private Sub sortBoxValues(ByRef data() As Double, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long, pivot As Double, swap As Double
4930 i = first: j = last: pivot = data(first + (last - first) \ 2)
4940 Do While i <= j
4950 Do While data(i) < pivot: i = i + 1: Loop
4960 Do While data(j) > pivot: j = j - 1: Loop
4970 If i <= j Then
4980 swap = data(i): data(i) = data(j): data(j) = swap
4990 i = i + 1: j = j - 1
        End If
    Loop
5000 If first < j Then sortBoxValues data, first, j
5010 If i < last Then sortBoxValues data, i, last
End Sub
Private Function boxQuantile(ByRef data() As Double, ByVal count As Long, ByVal probability As Double) As Double
    Dim position As Double, lower As Long
5020 position = 1 + (count - 1) * probability: lower = Int(position)
5030 boxQuantile = data(lower)
5040 If lower < count Then boxQuantile = data(lower) + (position - lower) * (data(lower + 1) - data(lower))
End Function
Private Function boxGroup(areas As Collection, ByVal label As String) As Variant
    Const maxOutliers As Long = 2000
    Dim data() As Double, capacity As Long, count As Long, first As Long, rows As Long, width As Long
    Dim i As Long, j As Long, batch As Variant, value As Variant, lower As Long, upper As Long, ordinal As Long
    Dim q1 As Double, median As Double, q3 As Double, iqr As Double, lowFence As Double, highFence As Double
    Dim outliers As Long, shown As Long, points As Variant, summary As Variant, area As Range, minNonZero As Double, overrange As Long
5050 capacity = 256: ReDim data(1 To capacity)
5060 For Each area In areas
5070 width = area.Columns.Count
5080 For first = 1 To area.Rows.Count Step Application.Max(1, 20000 \ width)
5090 rows = Application.Min(Application.Max(1, 20000 \ width), area.Rows.Count - first + 1)
5100 batch = area.Cells(first, 1).Resize(rows, width).Value2
5110 For i = 1 To rows
5120 For j = 1 To width
5130 If rows = 1 And width = 1 Then value = batch Else value = batch(i, j)
    If VarType(value) = vbString Then
        If value = currentFailToken Then overrange = overrange + 1
    End If
5140 If isNumericCell(value) Then
5150 count = count + 1
5160 If count > capacity Then capacity = capacity * 2: ReDim Preserve data(1 To capacity)
5170 data(count) = CDbl(value)
5180 If value <> 0 Then
5190 If minNonZero = 0 Then minNonZero = Abs(CDbl(value))
5200 If Abs(CDbl(value)) < minNonZero Then minNonZero = Abs(CDbl(value))
                    End If
                End If
            Next
        Next
5210 batch = Empty
5220 progress lastFraction, "Box Plot: reading " & label
    Next
    Next
5230 If count = 0 Then
    If overrange > 0 Then
        summary = Array(label, overrange, Empty, Empty, Empty, Empty, Empty, Empty, Empty, Empty, Empty, Empty, overrange, 0, 0, overrange, 0)
        boxGroup = Array(summary, Empty)
    End If
    Exit Function
    End If
5240 sortBoxValues data, 1, count
5250 q1 = boxQuantile(data, count, 0.25): median = boxQuantile(data, count, 0.5): q3 = boxQuantile(data, count, 0.75)
5260 iqr = q3 - q1: lowFence = q1 - 1.5 * iqr: highFence = q3 + 1.5 * iqr
5270 lower = 1: upper = count
5280 Do While data(lower) < lowFence: lower = lower + 1: Loop
5290 Do While data(upper) > highFence: upper = upper - 1: Loop
5300 outliers = lower - 1 + count - upper: shown = Application.Min(maxOutliers, outliers)
5310 If shown > 0 Then
5320 ReDim points(1 To shown)
5330 For i = 1 To shown
5340 ordinal = 1 + Int((i - 1) * (outliers - 1) / Application.Max(1, shown - 1))
5350 If ordinal < lower Then points(i) = data(ordinal) Else points(i) = data(upper + ordinal - lower + 1)
        Next
    End If
5360 summary = Array(label, count + overrange, data(1), q1, median, q3, data(count), data(lower), data(upper), iqr, lowFence, highFence, outliers + overrange, shown, minNonZero, overrange, count)
5370 boxGroup = Array(summary, points)
End Function
Private Function previousBoxPointStore(sh As Worksheet, ByVal plotKey As String, Optional ByVal spare As Boolean = False) As Worksheet
    Dim anchor As Range
    On Error Resume Next
    Set anchor = sh.Names("'" & Replace(sh.Name, "'", "''") & "'!" & IIf(spare, "BP_Spare_", "BP_Source_") & plotKey).RefersToRange
    If Not anchor Is Nothing Then
        If anchor.Worksheet.Parent Is sh.Parent Then
            If Left$(anchor.Worksheet.Name, 8) = "BP Data " And anchor.Worksheet.Visible = xlSheetVeryHidden Then Set previousBoxPointStore = anchor.Worksheet
        End If
    End If
    Err.Clear
End Function
Private Sub rememberBoxPointStore(sh As Worksheet, ByVal plotKey As String, points As Worksheet, Optional ByVal spare As Boolean = False)
    If points Is Nothing Then Exit Sub
    sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & IIf(spare, "BP_Spare_", "BP_Source_") & plotKey, RefersTo:="='" & points.Name & "'!$A$1"
End Sub
Private Sub beginBoxPointStore(sh As Worksheet, spare As Worksheet)
    Dim number As Long, candidate As Worksheet
    If spare Is Nothing Then
    For number = 1 To 100000
        Set candidate = Nothing
        On Error Resume Next
        Set candidate = sh.Parent.Worksheets("BP Data " & number)
        Err.Clear
        On Error GoTo 0
        If candidate Is Nothing Then Exit For
    Next
    Set boxPointSheet = sheet(sh.Parent, "BP Data " & number)
    Else
        Set boxPointSheet = spare
        boxPointSheet.UsedRange.ClearContents
    End If
    boxPointSheet.Range("A1:B1").Value2 = Array("Chart X snapshot", "Chart Y snapshot")
    boxPointNextRow = 2
    sh.Activate
    boxPointSheet.Visible = xlSheetVeryHidden
End Sub
Private Sub bindBoxPoints(series As Series, x As Variant, y As Variant)
    Dim count As Long, first As Long, used As Long, i As Long, data() As Variant, start As Long
    If boxPointSheet Is Nothing Then fail "Box Plot snapshot store is not initialized."
    count = UBound(x) - LBound(x) + 1
    If count <> UBound(y) - LBound(y) + 1 Then fail "Box Plot X/Y snapshot lengths differ."
    start = boxPointNextRow
    If CDbl(start) + count - 1 > boxPointSheet.Rows.Count Then fail "Box Plot snapshot exceeds worksheet row capacity."
    For first = 0 To count - 1 Step 2000
        used = Application.Min(2000, count - first): ReDim data(1 To used, 1 To 2)
        For i = 1 To used
            data(i, 1) = x(LBound(x) + first + i - 1)
            data(i, 2) = y(LBound(y) + first + i - 1)
        Next
        boxPointSheet.Cells(start + first, 1).Resize(used, 2).Value2 = data
    Next
    series.XValues = boxPointSheet.Cells(start, 1).Resize(count)
    series.Values = boxPointSheet.Cells(start, 2).Resize(count)
    boxPointNextRow = start + count
End Sub
Private Sub boxLine(chart As Chart, x As Variant, y As Variant, ByVal color As Long, Optional ByVal weight As Double = 1.5)
    Dim series As Series
5380 Set series = chart.SeriesCollection.NewSeries
5390 series.ChartType = xlXYScatterLinesNoMarkers
5400 bindBoxPoints series, x, y
5410 series.MarkerStyle = xlMarkerStyleNone
5420 series.Format.Line.ForeColor.RGB = color: series.Format.Line.Weight = weight
End Sub
Private Sub writeBoxStatistics(sh As Worksheet, groups As Collection, ByVal plotKey As String, ByVal scaleMode As String, ByVal threshold As Double)
    Dim dataSheet As Worksheet, first As Long, indexRow As Long, last As Long, i As Long, j As Long
    Dim row As Variant, group As Variant, data() As Variant, plotID As String
5430 plotID = sh.Name & "|" & plotKey
5440 On Error Resume Next
5450 Set dataSheet = sh.Parent.Worksheets("Box Plot Data")
5460 On Error GoTo 0
5470 If dataSheet Is Nothing Then
5480 Set dataSheet = sheet(sh.Parent, "Box Plot Data")
5490 dataSheet.Range("A1:O1").Value2 = Array("Plot source", "Wafer", "N", "Min", "Q1", "Median", "Q3", "Max", "Low whisker", "High whisker", "IQR", "Low fence", "High fence", "Outliers", "Shown outliers")
5500 dataSheet.Range("Q1:R1").Value2 = Array("Plot index", "Block first row")
5510 headerBand dataSheet.Range("A1:O1")
    End If
5520 last = dataSheet.Cells(dataSheet.Rows.Count, 17).End(xlUp).Row
5530 For i = 2 To last
5540 If dataSheet.Cells(i, 17).Value2 = plotID Then indexRow = i: Exit For
    Next
5550 If indexRow = 0 Then
5560 indexRow = last + 1: first = 2 + (indexRow - 2) * 25
5570 dataSheet.Cells(indexRow, 17).Resize(1, 2).Value2 = Array(plotID, first)
    Else
5580 first = CLng(dataSheet.Cells(indexRow, 18).Value2)
    End If
5590 If first + 24 > dataSheet.Rows.Count Then fail "Box Plot statistics exceed Excel row limit."
5600 ReDim data(1 To 25, 1 To 15)
5610 For i = 1 To groups.Count
5620 group = groups(i): row = group(0): data(i, 1) = plotID
5630 For j = 0 To 13: data(i, j + 2) = row(j): Next
    Next
5640 dataSheet.Cells(first, 1).Resize(25, 15).Value2 = data
5650 dataSheet.UsedRange.Font.Name = "Calibri": dataSheet.UsedRange.Font.Size = 10: dataSheet.UsedRange.Font.Bold = True
5660 dataSheet.Columns("A").ColumnWidth = 25: dataSheet.Columns("B:O").ColumnWidth = 15
5670 dataSheet.Columns("D:M").NumberFormat = "General"
5680 dataSheet.Range("A1:O1").WrapText = True: dataSheet.Rows(1).RowHeight = 32
5690 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!BP_Stats_" & plotKey, RefersTo:="='Box Plot Data'!" & dataSheet.Cells(first, 1).Resize(groups.Count, 15).Address
5700 dataSheet.Range("S1:T1").Value2 = Array("Scale", "Linear threshold")
    dataSheet.Range("U1:W1").Value2 = Array("Numeric N", "Over-range Fail N", "Finite outliers")
    For i = 1 To groups.Count
        group = groups(i): row = group(0)
        dataSheet.Cells(first + i - 1, 21).Resize(1, 3).Value2 = Array(row(16), row(15), row(12) - row(15))
    Next
5710 dataSheet.Cells(indexRow, 19).Resize(1, 2).Value2 = Array(scaleMode, threshold)
5720 sh.Activate: dataSheet.Visible = xlSheetHidden
End Sub
Private Function boxAxisStep(ByVal span As Double) As Double
    Dim magnitude As Double, fraction As Double
5730 magnitude = 10# ^ Int(Log(span / 6#) / Log(10#))
5740 fraction = span / 6# / magnitude
5750 If fraction <= 1 Then
5760 boxAxisStep = magnitude
    ElseIf fraction <= 2 Then
5770 boxAxisStep = 2 * magnitude
    ElseIf fraction <= 2.5 Then
5780 boxAxisStep = 2.5 * magnitude
    ElseIf fraction <= 5 Then
5790 boxAxisStep = 5 * magnitude
    Else
5800 boxAxisStep = 10 * magnitude
    End If
End Function
Private Function boxCoordinate(ByVal value As Double, ByVal threshold As Double) As Double
5810 If threshold = 0 Then
5820 boxCoordinate = value
    ElseIf Abs(value) <= threshold Then
5830 boxCoordinate = value / threshold
    Else
5840 boxCoordinate = Sgn(value) * (1 + (Log(Abs(value)) - Log(threshold)) / Log(10#))
    End If
End Function
Private Function boxInverse(ByVal value As Double, ByVal threshold As Double) As Double
5850 If Abs(value) <= 1 Then
5860 boxInverse = value * threshold
    Else
5870 boxInverse = Sgn(value) * threshold * 10# ^ (Abs(value) - 1)
    End If
End Function
Private Function boxValueText(ByVal value As Double) As String
5880 If value = 0 Then
5890 boxValueText = "0"
    ElseIf Abs(value) < 0.000001 Or Abs(value) >= 1000000000# Then
5900 boxValueText = Format$(value, "0.0####E+00")
    ElseIf value = Fix(value) Then
5910 boxValueText = Format$(value, "0")
    Else
5920 boxValueText = Format$(value, "0.###############")
    End If
End Function
Private Function boxUnitTitle(ByVal kind As String, ByVal unit As String) As String
5930 Select Case kind
    Case "CURRENT": boxUnitTitle = "Current(" & unit & ")"
    Case "FBC": boxUnitTitle = "Fail Bit Count(ea)"
    Case "VMIN": boxUnitTitle = "Vmin(V)"
    Case Else: boxUnitTitle = kind
    End Select
End Function
Private Sub rememberListData(sh As Worksheet, ByVal plotKey As String, ByVal wafer As Long, target As Range)
    Dim previous As Range, label As String, first As Long, last As Long
5940 label = "BP_" & plotKey & "_W" & Format$(wafer, "00")
5950 On Error Resume Next
5960 Set previous = sh.Names("'" & Replace(sh.Name, "'", "''") & "'!" & label).RefersToRange
5970 Err.Clear
5980 On Error GoTo 0
5990 first = target.Row: last = target.Row + target.Rows.Count - 1
6000 If Not previous Is Nothing Then first = previous.Row
6010 nameMapRange sh, label, sh.Cells(first, target.Column).Resize(last - first + 1)
End Sub
Private Sub tryBoxPlotLayout(chart As Chart, ByVal width As Double)
6020 On Error Resume Next
6030 chart.PlotArea.Left = 70
6040 chart.PlotArea.Width = width - 95
6050 Err.Clear
6060 On Error GoTo 0
End Sub
Public Function BuildListBoxPlot(sh As Worksheet, ByVal baseListName As String, ByVal plotKey As String, ByVal caption As String, ByVal kind As String, ByVal unit As String, ByVal top As Double, ByVal plotLeft As Double) As Long
    Dim groups As New Collection, area As Range, page As Worksheet, areas As Collection
    Dim w As Long, i As Long, j As Long, group As Variant, summary As Variant, plotted As Variant, points As Variant, value As Variant
    Dim chart As Chart, created As ChartObject, previous As ChartObject, series As Series
    Dim oldPoints As Worksheet, pendingPoints As Worksheet, sparePoints As Worksheet
    Dim x As Variant, y As Variant, labelX As Variant, labelY As Variant, medianY As Variant
    Dim minimum As Double, maximum As Double, minNonZero As Double, threshold As Double, low As Double, high As Double
    Dim padding As Double, axisMin As Double, axisMax As Double, axisStep As Double, axisDecimals As Long
    Dim axisFormat As String, scaleMode As String, title As String, chartName As String, rangeName As String
    Dim shown As Long, total As Long, oldScreen As Boolean, tickCount As Long, firstTick As Double, tickX As Variant, tickY As Variant
6070 On Error GoTo failed
6080 oldScreen = Application.ScreenUpdating
6090 chartName = "BP_" & plotKey
    Set oldPoints = previousBoxPointStore(sh, plotKey)
6100 location = "Build List Box Plot / " & sh.Name & " / " & plotKey
6110 For w = 1 To 25
6120 Set areas = New Collection
6130 rangeName = "BP_" & plotKey & "_W" & Format$(w, "00")
6140 For Each page In sh.Parent.Worksheets
6150 If page.Name = baseListName Or Left$(page.Name, Len(baseListName) + 1) = baseListName & " " Then
6160 Set area = Nothing
6170 On Error Resume Next
6180 Set area = page.Names("'" & Replace(page.Name, "'", "''") & "'!" & rangeName).RefersToRange
6190 Err.Clear
6200 On Error GoTo failed
6210 If Not area Is Nothing Then areas.Add area
            End If
        Next
6220 If areas.Count > 0 Then
6230 value = boxGroup(areas, "#" & Format$(w, "00"))
6240 If Not IsEmpty(value) Then
6250 groups.Add value: summary = value(0)
6260 If groups.Count = 1 Then minimum = summary(2): maximum = summary(6)
6270 If summary(2) < minimum Then minimum = summary(2)
6280 If summary(6) > maximum Then maximum = summary(6)
6290 If summary(14) > 0 Then
6300 If minNonZero = 0 Then minNonZero = summary(14)
6310 If summary(14) < minNonZero Then minNonZero = summary(14)
                End If
6320 shown = shown + summary(13): total = total + summary(12)
            End If
        End If
    Next
6330 If groups.Count = 0 Then
6340 On Error Resume Next
6350 sh.ChartObjects(chartName).Delete
    ' Keep snapshot sheets stable for Excel undo/cache references.
6360 sh.Names("'" & Replace(sh.Name, "'", "''") & "'!BP_Stats_" & plotKey).RefersToRange.ClearContents
6370 Err.Clear
6380 On Error GoTo failed
6390 Exit Function
    End If
6400 scaleMode = "Linear"
6410 If minNonZero > 0 Then
6420 If (Log(Application.Max(Abs(minimum), Abs(maximum))) - Log(minNonZero)) / Log(10#) >= 2 - 0.000000000001 Then
6430 threshold = minNonZero
6440 If minimum > 0 Then scaleMode = "Log10" Else scaleMode = "Signed log10"
        End If
    End If
6450 low = boxCoordinate(minimum, threshold): high = boxCoordinate(maximum, threshold)
6460 padding = (high - low) * 0.08
6470 If padding = 0 Then
6480 padding = Abs(low) * 0.1
6490 If padding = 0 Then padding = 0.1
    End If
6500 If threshold = 0 Then
6510 axisStep = boxAxisStep(high - low + 2 * padding)
6520 axisMin = Int((low - padding) / axisStep) * axisStep
6530 axisMax = -Int(-(high + padding) / axisStep) * axisStep
    Else
6540 axisMin = low - padding: axisMax = high + padding
6550 If minimum > 0 Then axisMin = Application.Max(0.01, axisMin)
6560 axisStep = Application.Max(1, -Int(-(axisMax - axisMin) / 7#))
    End If
    axisMin = 0
    axisMax = Application.Max(axisMax, 0.1)
    If threshold = 0 Then
        axisStep = boxAxisStep(axisMax)
        axisMax = -Int(-axisMax / axisStep) * axisStep
    Else
        axisStep = Application.Max(1, -Int(-axisMax / 7#))
    End If
6570 Application.ScreenUpdating = False
    sh.Activate: sh.Cells(1, 1).Select
    Set sparePoints = previousBoxPointStore(sh, plotKey, True)
    If Not oldPoints Is Nothing Then
        If sparePoints Is oldPoints Then Set sparePoints = Nothing
    End If
    beginBoxPointStore sh, sparePoints
    Set pendingPoints = boxPointSheet
6580 Set created = sh.ChartObjects.Add(plotLeft, top, Application.Max(680, groups.Count * 44), 420)
6590 created.Name = chartName & "_Pending": created.Placement = xlFreeFloating
6600 Set chart = created.Chart: chart.ChartType = xlXYScatterLinesNoMarkers
6610 Do While chart.SeriesCollection.Count > 0: chart.SeriesCollection(1).Delete: Loop
6620 chart.HasLegend = False
    chart.PlotVisibleOnly = False: chart.DisplayBlanksAs = xlNotPlotted
6630 ReDim labelX(1 To groups.Count), labelY(1 To groups.Count), medianY(1 To groups.Count)
6640 For i = 1 To groups.Count
6650 group = groups(i): summary = group(0): points = group(1): plotted = summary
6660 For j = 2 To 8: plotted(j) = boxCoordinate(summary(j), threshold): Next
    If summary(16) > 0 Then
6670 boxLine chart, Array(i - 0.25, i + 0.25, i + 0.25, i - 0.25, i - 0.25), Array(plotted(3), plotted(3), plotted(5), plotted(5), plotted(3)), RGB(51, 102, 255), 2
6680 boxLine chart, Array(i - 0.25, i + 0.25), Array(plotted(4), plotted(4)), RGB(255, 153, 0), 2.5
6690 boxLine chart, Array(i, i), Array(plotted(7), plotted(3)), RGB(100, 116, 139)
6700 boxLine chart, Array(i, i), Array(plotted(5), plotted(8)), RGB(100, 116, 139)
6710 boxLine chart, Array(i - 0.12, i + 0.12), Array(plotted(7), plotted(7)), RGB(100, 116, 139)
6720 boxLine chart, Array(i - 0.12, i + 0.12), Array(plotted(8), plotted(8)), RGB(100, 116, 139)
6730 If summary(13) > 0 Then
6740 ReDim x(1 To summary(13)), y(1 To summary(13))
6750 For j = 1 To summary(13): x(j) = i: y(j) = boxCoordinate(points(j), threshold): Next
6760 Set series = chart.SeriesCollection.NewSeries
6770 series.ChartType = xlXYScatter: bindBoxPoints series, x, y
6780 series.MarkerStyle = xlMarkerStyleCircle: series.MarkerSize = 4
6790 series.MarkerForegroundColor = RGB(234, 88, 12): series.MarkerBackgroundColor = vbWhite
6800 series.Format.Line.Visible = msoFalse
        End If
    End If
    If summary(15) > 0 Then
        Set series = chart.SeriesCollection.NewSeries
        series.Name = "Over-range " & summary(0)
        series.ChartType = xlXYScatter: bindBoxPoints series, Array(i), Array(axisMax * 0.94)
        series.MarkerStyle = xlMarkerStyleTriangle: series.MarkerSize = 9
        series.MarkerForegroundColor = RGB(255, 0, 0): series.MarkerBackgroundColor = RGB(255, 0, 0)
        series.Format.Line.Visible = msoFalse: series.ApplyDataLabels
        series.Points(1).DataLabel.Text = "Fail x" & summary(15) & " (over-range)"
        series.Points(1).DataLabel.Position = xlLabelPositionBelow
        series.Points(1).DataLabel.Font.Color = RGB(192, 0, 0)
    End If
6810 labelX(i) = i: labelY(i) = axisMin: medianY(i) = plotted(4)
    Next
6820 Set series = chart.SeriesCollection.NewSeries
6830 series.Name = "Wafer labels": bindBoxPoints series, labelX, labelY
6840 series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
6850 For i = 1 To groups.Count
6860 group = groups(i): summary = group(0)
6870 series.Points(i).DataLabel.Text = summary(0): series.Points(i).DataLabel.Position = xlLabelPositionBelow
6880 series.Points(i).DataLabel.Font.Bold = True
    Next
6890 Set series = chart.SeriesCollection.NewSeries
6900 series.Name = "Median labels": bindBoxPoints series, labelX, medianY
6910 series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
6920 For i = 1 To groups.Count
6930 group = groups(i): summary = group(0)
6940 With series.Points(i).DataLabel
6950 .Text = IIf(summary(16) > 0, boxValueText(CDbl(summary(4))), ""): .Position = xlLabelPositionAbove
6960 .Font.Bold = True: .Font.Color = RGB(194, 65, 12): .Font.Size = 10
6970 If groups.Count > 12 Then .Font.Size = 9
        End With
    Next
6980 If threshold > 0 Then
6990 firstTick = -Int(-axisMin / axisStep) * axisStep
7000 tickCount = Int((axisMax - firstTick) / axisStep) + 1
7010 ReDim tickX(1 To tickCount), tickY(1 To tickCount)
7020 For i = 1 To tickCount
7030 tickY(i) = firstTick + (i - 1) * axisStep: tickX(i) = 0.5
7040 boxLine chart, Array(0.5, groups.Count + 0.5), Array(tickY(i), tickY(i)), RGB(226, 232, 240), 0.75
        Next
7050 Set series = chart.SeriesCollection.NewSeries
7060 series.Name = "Log tick labels": bindBoxPoints series, tickX, tickY
7070 series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
7080 For i = 1 To tickCount
7090 With series.Points(i).DataLabel
7100 .Text = boxValueText(boxInverse(CDbl(tickY(i)), threshold)): .Position = xlLabelPositionLeft
7110 .Font.Bold = True: .Font.Size = 10
            End With
        Next
    End If
7120 chart.ChartArea.Font.Name = "Calibri": chart.ChartArea.Font.Size = 11: chart.ChartArea.Font.Bold = True
7130 chart.ChartArea.Format.Fill.ForeColor.RGB = vbWhite: chart.ChartArea.Format.Line.ForeColor.RGB = RGB(203, 213, 225)
7140 chart.PlotArea.Format.Fill.ForeColor.RGB = vbWhite
7150 chart.HasTitle = True
7160 title = caption
7170 ' Outlier sampling and scale remain available in Box Plot Data.
7180 chart.ChartTitle.Text = title: chart.ChartTitle.Font.Size = 14: chart.ChartTitle.Font.Bold = True
7190 axisDecimals = neededDecimals(axisStep, 0): axisFormat = "0"
7200 If axisDecimals > 0 And axisDecimals <= 6 Then axisFormat = "0." & String$(axisDecimals, "0")
7210 If axisDecimals > 6 Or Application.Max(Abs(minimum), Abs(maximum)) >= 1000000 Then axisFormat = "0.0##E+00"
7220 With chart.Axes(xlValue)
7230 .MinimumScale = axisMin: .MaximumScale = axisMax: .MajorUnit = axisStep
    .CrossesAt = 0.5: .TickLabelPosition = xlTickLabelPositionLow
7240 .HasTitle = True: .AxisTitle.Text = boxUnitTitle(kind, unit)
7250 .HasMajorGridlines = (threshold = 0)
7260 If threshold = 0 Then
7270 .MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
7280 .TickLabels.NumberFormat = axisFormat
        Else
7290 .TickLabelPosition = xlTickLabelPositionLow
7300 .TickLabels.NumberFormat = """            """
7310 .TickLabels.Font.Color = vbWhite
        End If
    End With
7320 With chart.Axes(xlCategory)
7330 .MinimumScale = 0.5: .MaximumScale = groups.Count + 0.5: .MajorUnit = 1
7340 .TickLabelPosition = xlTickLabelPositionNone: .HasTitle = False
7350 .HasMajorGridlines = True: .MajorGridlines.Format.Line.ForeColor.RGB = RGB(203, 213, 225)
7360 .MajorGridlines.Format.Line.Weight = 0.75
7370 .CrossesAt = axisMin
    End With
7380 If threshold > 0 Then
7390 tryBoxPlotLayout chart, created.Width
    End If
7400 writeBoxStatistics sh, groups, plotKey, scaleMode, threshold
7410 On Error Resume Next
7420 Set previous = sh.ChartObjects(chartName)
7430 On Error GoTo failed
7440 If Not previous Is Nothing Then previous.Delete
7450 created.Name = chartName
    rememberBoxPointStore sh, plotKey, pendingPoints
    Set boxPointSheet = Nothing
    rememberBoxPointStore sh, plotKey, oldPoints, True
    sh.Activate: sh.Cells(1, 1).Select
7460 Application.ScreenUpdating = oldScreen
7470 BuildListBoxPlot = groups.Count
7480 Exit Function
failed:
7490 captureError "BuildListBoxPlot", Erl
7500 On Error Resume Next
7510 If Not created Is Nothing Then created.Delete
    rememberBoxPointStore sh, plotKey, pendingPoints, True
    Set boxPointSheet = Nothing
7520 Application.ScreenUpdating = oldScreen
7530 On Error GoTo 0
7540 Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
7550 If running Then Exit Sub
7560 resetError
7570 runStarted = (CDbl(Date) + Timer / 86400#)
7580 On Error GoTo failed
7590 Set sh = ActiveSheet
7600 count = ApplyMapColorBands(sh)
7610 Exit Sub
failed:
7620 captureError "ApplyMapColors", Erl
7630 detail = errorDetails(): logPath = saveErrorLog(detail)
7640 MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double, rangeStart As Double, formula As String, roundDigits As Long
    Dim button As Button, anchor As Range, panel As Range
7650 On Error GoTo panelFailed
7660 location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
7670 palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
7680 If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
7690 Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
7700 panel.Font.Name = "Calibri": panel.Font.Size = 10
7710 panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
7720 tryShrinkToFit panel
7730 sh.Cells(top, 1).Resize(1, 5).Merge
7740 sh.Cells(top, 1).Value2 = "Color ranges"
7750 headerBand sh.Cells(top, 1).Resize(1, 8)
7760 For i = 1 To mapBandCount + 1
7770 sh.Cells(top + i, 1).Resize(1, 2).Merge
7780 sh.Cells(top + i, 3).Resize(1, 2).Merge
7790 sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
7800 sh.Cells(top + 1, 1).Value2 = "Color"
7810 sh.Cells(top + 1, 3).Value2 = "From"
7820 sh.Cells(top + 1, 6).Value2 = "To"
7830 sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
7840 stats = mapStatistics(sh)
7850 If stats(2) > 0 Then
7860 rangeStart = stats(0)
7870 If kind = "FBC" Then
7880 step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        Else
7890 step = (stats(1) - stats(0)) / mapBandCount
7900 If step = 0 Then step = Abs(stats(0)) / 100#
7910 If step = 0 Then step = 0.01
        End If
    End If
7920 roundDigits = 15
7930 If step <> 0 Then
7940 If Abs(step) < 0.00000000000001 Then roundDigits = Application.Min(308, Int(-Log(Abs(step)) / Log(10#)) + 3)
    End If
7950 For i = 1 To mapBandCount
7960 row = top + 1 + i
7970 sh.Cells(row, 1).Value2 = "Color" & i
7980 sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
7990 sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
8000 sh.Cells(row, 5).Value2 = "~"
8010 If stats(2) > 0 Then
8020 If i = 1 Then
8030 sh.Cells(row, 3).Formula = "=MIN(ROUND(" & Trim$(Str$(rangeStart)) & "," & roundDigits & ")," & Trim$(Str$(rangeStart)) & ")"
            Else
8040 sh.Cells(row, 3).Formula = "=" & sh.Cells(row - 1, 6).Address(False, False)
            End If
8050 formula = "ROUND(" & sh.Cells(row, 3).Address(False, False) & "+" & Trim$(Str$(step)) & "," & roundDigits & ")"
8060 If i = mapBandCount Then formula = "MAX(" & formula & "," & Trim$(Str$(stats(1))) & ")"
8070 sh.Cells(row, 6).Formula = "=" & formula
        End If
8080 sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
8090 sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
8100 sh.Cells(row, 3).MergeArea.NumberFormat = "General"
8110 sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
8120 With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
8130 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
8140 sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
8150 sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
8160 nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
8170 nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
8180 nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
8190 nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
8200 nameMapRange sh, "WM_Panel", panel
8210 nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
8220 nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
8230 sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
8240 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
8250 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_LinkedRanges", RefersTo:="=TRUE"
8260 mapSolidBorders panel
8270 Set anchor = sh.Cells(top, 6).Resize(1, 3)
8280 Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
8290 button.Caption = "Apply Colors"
8300 button.Font.Name = "Calibri": button.Font.Size = 10: button.Font.Bold = True
8310 button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
8320 button.Placement = xlMoveAndSize
8330 ApplyMapColorBands sh
8340 Exit Sub
panelFailed:
8350 captureError "createMapColorPanel", Erl
8360 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
8370 width = xmax - xmin + 1
8380 bandRows = Application.Max(1, 20000 \ (width + 1))
8390 ReDim data(1 To 1, 1 To width + 1)
8400 For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
8410 sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
8420 Erase data
8430 For yTop = ymin To ymax Step bandRows
8440 used = Application.Min(bandRows, ymax - yTop + 1)
8450 ReDim data(1 To used, 1 To width + 1)
8460 For i = 1 To used: data(i, 1) = yTop + i - 1: Next
8470 For Each key In chips.Keys
8480 chip = chips(key)
8490 If chip(0) = wafer And chip(2) >= yTop And chip(2) < yTop + used Then
8500 measurement = key & "|" & series
8510 If values.Exists(measurement) Then data(chip(2) - yTop + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
8520 location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop + used - 1
8530 sh.Cells(top + 2 + yTop - ymin, left).Resize(used, width + 1).Value2 = data
8540 Erase data
8550 progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub listBlockHeader(sh As Worksheet, ByRef top As Long, ByVal title As String, headings As Variant)
8560 sh.Cells(top, 1).Resize(1, UBound(headings) + 1).Merge
8570 headerBand sh.Cells(top, 1).MergeArea
8580 sh.Cells(top, 1).Value2 = title
8590 sh.Cells(top, 1).Font.Size = 13
8600 tryShrinkToFit sh.Cells(top, 1).MergeArea
8610 sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1).Value2 = headings
8620 headerBand sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1)
8630 top = top + 2
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, chips As Object, values As Object, ByVal lot As String)
    Dim t As Variant, series As Variant, parts As Variant, key As Variant, chip As Variant, coordinate As Variant
    Dim sh As Worksheet, selectedWafers As Object, coords As Object, headings() As Variant, data() As Variant
    Dim w As Long, i As Long, j As Long, first As Long, count As Long, top As Long, page As Long, batchRows As Long
    Dim waferNumbers() As Long, coordKeys As Variant, xy As String, title As String, baseName As String, kind As String
    Dim fmt As String, precision As Long, value As Variant, a As Variant, started As Boolean
8640 On Error GoTo failed
8650 For Each t In cfg.Keys
8660 started = False: page = 1: baseName = "List T" & t
8670 For Each series In columns.Keys
8680 parts = Split(series, "|")
8690 If parts(1) = CStr(t) Then
8700 location = "Build " & baseName & " / " & series
8710 Set selectedWafers = dict(): Set coords = dict(): precision = 3
8720 kind = parts(2)
8730 For Each key In chips.Keys
8740 If values.Exists(key & "|" & series) Then
8750 chip = chips(key): selectedWafers(CStr(chip(0))) = True
8760 xy = chip(1) & "|" & chip(2): coords(xy) = Array(chip(1), chip(2))
8770 value = displayValue(values(key & "|" & series), kind)
8780 If isNumericCell(value) Then precision = neededDecimals(CDbl(value), precision)
                    End If
                Next
8790 ReDim headings(0 To selectedWafers.Count + 1), waferNumbers(1 To selectedWafers.Count)
8800 headings(0) = "X": headings(1) = "Y": j = 0
8810 For w = 1 To 25
8820 If selectedWafers.Exists(CStr(w)) Then
8830 j = j + 1: waferNumbers(j) = w: headings(j + 1) = "#" & Format$(w, "00")
                    End If
                Next
8840 If Not started Then
8850 Set sh = sheet(b, baseName): top = 1: started = True
                End If
8860 If top + 2 > sh.Rows.Count Then
8870 page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
                End If
8880 a = cfg(t)
8890 title = lot & " / TNO " & t & " / WT" & parts(0) & " " & kind
8900 If Len(present(series)) Then title = title & " [" & present(series) & "]"
8910 If Len(a(1)) Then title = title & " / " & a(1)
8920 listBlockHeader sh, top, title, headings
8930 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!LI_WT" & parts(0) & "_" & kind, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & sh.Cells(top - 2, 1).Address
8940 fmt = "0"
8950 If kind <> "FBC" Then
8960 If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                End If
8970 coordKeys = coords.Keys: first = 0
8980 batchRows = Application.Max(1, 20000 \ (UBound(headings) + 1))
8990 Do While first < coords.Count
9000 If top > sh.Rows.Count Then
9010 page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
9020 listBlockHeader sh, top, title, headings
                    End If
9030 count = Application.Min(batchRows, coords.Count - first, sh.Rows.Count - top + 1)
9040 ReDim data(1 To count, 1 To UBound(headings) + 1)
9050 For i = 1 To count
9060 coordinate = coords(coordKeys(first + i - 1))
9070 data(i, 1) = coordinate(0): data(i, 2) = coordinate(1)
9080 For j = 1 To selectedWafers.Count
9090 key = waferNumbers(j) & "|" & coordKeys(first + i - 1) & "|" & series
9100 If values.Exists(key) Then data(i, j + 2) = displayValue(values(key), kind)
                        Next
                    Next
9110 sh.Cells(top, 1).Resize(count, UBound(headings) + 1).Value2 = data
9120 For j = 1 To selectedWafers.Count
9130 rememberListData sh, "WT" & parts(0) & "_" & kind, waferNumbers(j), sh.Cells(top, j + 2).Resize(count)
                    Next
9140 If kind = "VMIN" Then scaleCells sh.Cells(top, 3).Resize(count, selectedWafers.Count), True
9150 sh.Cells(top, 3).Resize(count, selectedWafers.Count).NumberFormat = fmt
    If kind = "CURRENT" Then formatCurrentFailures sh.Cells(top, 3).Resize(count, selectedWafers.Count)
9160 mapSolidBorders sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
9170 tryShrinkToFit sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
9180 top = top + count: first = first + count: Erase data
9190 progress 0.5, "Writing " & baseName & " " & first & "/" & coords.Count
                Loop
            End If
        Next
    Next
9200 For Each sh In b.Worksheets
9210 If Left$(sh.Name, 6) = "List T" Then
9220 sh.UsedRange.Font.Name = "Calibri"
9230 sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
9240 sh.UsedRange.ColumnWidth = 14: sh.Columns("A:B").ColumnWidth = 6
        End If
    Next
9250 Exit Sub
failed:
9260 captureError "createItemLists", Erl
9270 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function mapBorderSpans(shape As Object, ByVal xmin As Long, ByVal xmax As Long) As Object
    Dim result As Object, byRow As Object, entry As Variant, key As Variant, parts As Variant
    Dim occupied As Object, spans As Collection, x As Long, first As Long, rowKey As String
9280 Set result = dict(): Set byRow = dict()
9290 For Each key In shape.Keys
9300 entry = shape(key): rowKey = CStr(entry(0)) & "|" & CStr(entry(2))
9310 If Not byRow.Exists(rowKey) Then
9320 Set occupied = dict(): byRow.Add rowKey, occupied
        End If
9330 byRow(rowKey)(CStr(entry(1))) = True
    Next
9340 For Each key In byRow.Keys
9350 parts = Split(key, "|")
9360 If Not result.Exists(parts(0)) Then
9370 Set spans = New Collection: result.Add parts(0), spans
        End If
9380 Set occupied = byRow(key): Set spans = result(parts(0))
9390 x = xmin
9400 Do While x <= xmax
9410 If occupied.Exists(CStr(x)) Then
9420 first = x
9430 Do
9440 x = x + 1
9450 If x > xmax Then Exit Do
9460 If Not occupied.Exists(CStr(x)) Then Exit Do
                Loop
9470 spans.Add Array(CLng(parts(1)), first, x - first)
            Else
9480 x = x + 1
            End If
        Loop
    Next
9490 Set mapBorderSpans = result
End Function
Private Sub tryShrinkToFit(target As Range)
    ' Optional display formatting must never prevent valid data output.
    ' Do not set this property across mixed merged cells: Excel may merge them.
    Dim merged As Variant, displayRange As Range
9500 On Error Resume Next
9510 merged = target.MergeCells
9520 If Err.Number <> 0 Then GoTo done
9530 If IsNull(merged) Then GoTo done
9540 Set displayRange = target
9550 If merged Then
9560 Set displayRange = target.Cells(1, 1).MergeArea
9570 If target.CountLarge > 1 Then
9580 If displayRange.Address <> target.Address Then GoTo done
        End If
    End If
9590 displayRange.ShrinkToFit = True
done:
9600 Err.Clear
9610 On Error GoTo 0
End Sub
Private Sub mapOuterFrame(target As Range)
    Dim edge As Variant
9620 For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
9630 With target.Borders(edge)
9640 .Weight = xlMedium: .LineStyle = xlContinuous: .Color = RGB(89, 89, 89)
        End With
    Next
End Sub
Private Sub mapSolidBorders(target As Range)
9650 With target.Borders
9660 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
End Sub
Private Sub applyMapBorders(sh As Worksheet, spans As Collection, ByVal top As Long, ByVal left As Long, ByVal xmin As Long, ByVal ymin As Long)
    Dim span As Variant, block As Range, batch As Range, count As Long
9670 For Each span In spans
9680 Set block = sh.Cells(top + 2 + span(0) - ymin, left + 1 + span(1) - xmin).Resize(1, span(2))
9690 If batch Is Nothing Then Set batch = block Else Set batch = Application.Union(batch, block)
9700 count = count + 1
9710 If count = 64 Then
9720 With batch.Borders
9730 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
            End With
9740 Set batch = Nothing: count = 0
        End If
    Next
9750 If Not batch Is Nothing Then
9760 With batch.Borders
9770 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
        End With
    End If
End Sub
Private Function tryWaferHeaderWrite(target As Range, data As Variant, ByRef code As Long, ByRef origin As String, ByRef description As String) As Boolean
9780 On Error Resume Next
9790 Err.Clear
9800 target.Value2 = data
9810 code = Err.Number: origin = Err.Source: description = Err.Description
9820 tryWaferHeaderWrite = (code = 0)
9830 Err.Clear
9840 On Error GoTo 0
End Function
Private Sub writeWaferHeaders(sh As Worksheet, cfg As Object, measurementColumns As Object, present As Object, ByVal nwt As Long, ByVal dataRowCount As Long, ByVal lot As String, ByVal wafer As Long)
    Dim headers() As Variant, data() As Variant, width As Long, first As Long, batchWidth As Long, used As Long
    Dim i As Long, j As Long, phase As Long, col As Long, series As Variant, parts As Variant, a As Variant
    Dim target As Range, code As Long, origin As String, description As String
    Dim availableRows As Long, availableColumns As Long
9850 On Error GoTo failed
9860 width = 2 + nwt + measurementColumns.Count
9870 location = "Prepare WT headers / LOT " & lot & " / Wafer #" & Format$(wafer, "00")
    availableRows = sh.Cells.Rows.Count: availableColumns = sh.Cells.Columns.Count
9880 If width > availableColumns Then fail "Wafer column limit exceeded: required=" & width & "; available=" & availableColumns & "; TNO series=" & measurementColumns.Count & "; WT=" & nwt & "; sheet=" & sh.Name & "; format=" & sh.Parent.FileFormat
    If dataRowCount > availableRows - 4 Then fail "Wafer row limit exceeded: data=" & dataRowCount & "; required=" & CDbl(dataRowCount) + 4 & "; available=" & availableRows & "; sheet=" & sh.Name & "; format=" & sh.Parent.FileFormat
    If dataRowCount < 1 Or nwt < 1 Or nwt > 3 Then fail "Invalid wafer dimensions: data=" & dataRowCount & "; WT=" & nwt
9890 If sh.ProtectContents Then fail "New wafer output sheet is protected: " & sh.Name
9900 ReDim headers(1 To 3, 1 To width)
9910 headers(3, 1) = "X": headers(3, 2) = "Y"
9920 For phase = 1 To nwt
9930 headers(1, 2 + phase) = "WT" & phase: headers(3, 2 + phase) = "CAT"
    Next
9940 For Each series In measurementColumns.Keys
9950 parts = Split(series, "|"): col = measurementColumns(series)
9960 If col < nwt + 3 Or col > width Then fail "Invalid WT header column for " & series
9970 headers(1, col) = "WT" & parts(0) & " " & parts(2)
9980 If parts(2) = "CURRENT" Then headers(2, col) = present(series)
9990 headers(3, col) = CLng(parts(1))
    Next
    ' Establish a clean data header before merging A2:C2 for the WT summary.
10000 sh.Cells(2, 1).Resize(3, width).UnMerge
10010 first = 1: batchWidth = Application.Min(2048, width)
10020 Do While first <= width
10030 used = Application.Min(batchWidth, width - first + 1)
10040 ReDim data(1 To 3, 1 To used)
10050 For i = 1 To 3
10060 For j = 1 To used: data(i, j) = headers(i, first + j - 1): Next
        Next
10070 Set target = sh.Cells(2, first).Resize(3, used)
10080 location = "Write WT headers / LOT " & lot & " / Wafer #" & Format$(wafer, "00") & " / " & sh.Name & "!" & target.Address(False, False) & " / measurementColumns " & first & "-" & first + used - 1 & " of " & width
10090 If tryWaferHeaderWrite(target, data, code, origin, description) Then
10100 first = first + used
        ElseIf code = 1004 And used > 1 Then
10110 batchWidth = Application.Max(1, used \ 2)
        Else
10120 Err.Raise code, origin, description & vbCrLf & location & vbCrLf & "Header target merged state: " & CStr(target.MergeCells)
        End If
10130 Erase data
    Loop
10140 For Each series In measurementColumns.Keys
10150 parts = Split(series, "|"): col = measurementColumns(series): a = cfg(parts(1))
10160 sourceTNO = parts(1)
10170 location = "Format WT header / LOT " & lot & " / Wafer #" & Format$(wafer, "00") & " / " & sh.Name & " / TNO " & parts(1)
10180 sh.Cells(4, col).AddComment "TNO " & parts(1) & vbCrLf & "WT" & parts(0) & " " & parts(2) & IIf(parts(2) = "CURRENT", " (" & present(series) & ")", "") & IIf(Len(a(1)), vbCrLf & CStr(a(1)), "")
10190 If parts(2) = "VMIN" Then scaleCells sh.Cells(5, col).Resize(dataRowCount), True
    If parts(2) = "CURRENT" Then formatCurrentFailures sh.Cells(5, col).Resize(dataRowCount)
    Next
10200 Exit Sub
failed:
10210 captureError "writeWaferHeaders", Erl
10220 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
10230 On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
10240 Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
10250 Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
10260 Set present = dict(): Set columns = dict()
10270 notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
10280 metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
10290 indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
10300 audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
10310 For i = 1 To files.Count
10320 f = files(i)
10330 If Left$(CStr(f(1)), 6) = lot Then
10340 phase = wt(files, i): phases.Add CStr(i), phase
10350 If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
10360 records.ResetRead
10370 Do While records.ReadNext(r)
10380 If phases.Exists(CStr(r(0))) Then
10390 f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
10400 location = "Validate " & f(0) & " line " & r(5)
10410 chip = f(2) & "|" & r(2) & "|" & r(3)
10420 If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
10430 chips(chip) = Array(f(2), r(2), r(3))
10440 series = phase & "|" & r(1) & "|" & r(7)
10450 key = chip & "|" & series
10460 If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
10470 present(series) = r(8)
10480 seen(r(0) & "|" & r(1)) = True: unit = r(8)
10490 If values.Exists(key) Then
10500 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
10510 values(key) = r(4)
10520 audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
10530 If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
10540 If r(2) < xmin Then xmin = r(2)
10550 If r(2) > xmax Then xmax = r(2)
10560 If r(3) < ymin Then ymin = r(3)
10570 If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
10580 For Each k In chips.Keys
10590 shape(k) = chips(k)
    Next
10600 For Each id In phases.Keys
10610 f = files(CLng(id))
10620 If chipCounts(f(2)) > 0 Then
10630 For Each coordinate In f(5).Keys
10640 xyParts = Split(coordinate, "|")
10650 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
10660 For Each k In shape.Keys
10670 geometry = shape(k)
10680 If geometry(1) < xmin Then xmin = geometry(1)
10690 If geometry(1) > xmax Then xmax = geometry(1)
10700 If geometry(2) < ymin Then ymin = geometry(2)
10710 If geometry(2) > ymax Then ymax = geometry(2)
    Next
10720 For Each id In phases.Keys
10730 For Each t In cfg.Keys
10740 If Not seen.Exists(id & "|" & t) Then
10750 f = files(CLng(id))
10760 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
10770 skipped = skipped + 1
            End If
        Next
    Next
10780 For phase = 1 To nwt
10790 For Each t In cfg.Keys
10800 For Each kind In Array("CURRENT", "FBC", "VMIN")
10810 key = phase & "|" & t & "|" & kind
10820 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
10830 If notes.Count > 1 Then
10840 Set warnings = sheet(b, "Import Warnings")
10850 writeRows warnings, notes, 1, 5
10860 headerBand warnings.Range("A1:E1")
10870 warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
10880 width = xmax - xmin + 1: height = ymax - ymin + 1
10890 If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
10900 For w = 1 To 25
10910 location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
10920 count = chipCounts(w)
10930 sourceFile = "": sourceLine = 0: sourceRecord = "": sourceTNO = Join(cfg.Keys, ",")
10940 For Each id In phases.Keys
10950 f = files(CLng(id))
10960 If f(2) = w Then
10970 If Len(sourceFile) Then sourceFile = sourceFile & " | "
10980 sourceFile = sourceFile & f(0)
            End If
        Next
10990 For phase = 1 To nwt
11000 For Each id In phases.Keys
11010 f = files(CLng(id))
11020 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
11030 If count = 0 Then GoTo nextWafer
11040 waferCount = waferCount + 1
11050 Set sh = sheet(b, "#" & Format$(w, "00"))
11060 sh.Range("A1:C1").Merge
11070 headerBand sh.Cells(1, 1).MergeArea
11080 sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
11090 writeWaferHeaders sh, cfg, columns, present, nwt, count, lot, w
11100 written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
11110 ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
        Dim waferPhases As Object, phaseSummary As String
11120 Set waferPhases = dict(): phaseSummary = ""
11130 For Each id In phases.Keys
11140 f = files(CLng(id))
11150 If f(2) = w Then waferPhases(CStr(phases(id))) = True
        Next
11160 For phase = 1 To nwt
11170 If waferPhases.Exists(CStr(phase)) Then
11180 If Len(phaseSummary) Then phaseSummary = phaseSummary & " / "
11190 phaseSummary = phaseSummary & "WT" & phase
            End If
        Next
11200 sh.Range("A2:C2").ClearContents: sh.Range("A2:C2").Merge
11210 sh.Range("A2").Value2 = phaseSummary
11220 headerBand sh.Range("A2:C2")
11230 rr = 0
11240 For Each k In chips.Keys
11250 entry = chips(k)
11260 If entry(0) = w Then
11270 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
11280 For Each id In phases.Keys
11290 f = files(CLng(id))
11300 If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
11310 If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
11320 For Each series In columns.Keys
11330 key = k & "|" & series
11340 If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
11350 If rr = batchRows Then
11360 sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
11370 written = written + rr: rr = 0: Erase body
11380 If written < count Then
11390 batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
11400 ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
11410 headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
11420 headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
11430 sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
11440 sh.UsedRange.ColumnWidth = 14
11450 sh.Columns("A:B").ColumnWidth = 8
11460 sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 9
11470 sh.Range("A2:C2").UnMerge
11480         sh.Rows("2:3").Delete
11490         sh.Range("A1").Value2 = Left$(lot, 6) & "#" & Format$(w, "00") & "_" & Replace$(phaseSummary, " / ", "_")
11500         sh.Rows(1).RowHeight = 30
11510         sh.Rows(2).RowHeight = 24
11520         sh.Range("A1:C1").Font.Size = 11
11530         sh.Range("A1:C1").Font.Bold = True
11540         sh.Cells(2, 1).Resize(count + 1, 2 + columns.Count + nwt).AutoFilter
nextWafer:
    Next
11550 createItemLists b, cfg, columns, present, chips, values, lot
    Dim borderSpans As Object: Set borderSpans = mapBorderSpans(shape, xmin, xmax)
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
11560 For Each series In columns.Keys
11570 mapNumber = mapNumber + 1
11580 progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
11590 Set mapWafers = dict()
11600 For Each k In chips.Keys
11610 entry = chips(k)
11620 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
11630 mapCount = mapWafers.Count
11640 mapColumns = Application.Min(5, mapCount): slot = 0
11650 parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
11660 a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
11670 If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
11680 Set mp = sheet(b, mapName)
11690 location = "Build map " & mp.Name & " / LOT " & lot
11700 mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
11710 headerBand mp.Range("A1").MergeArea
11720 mp.Rows(1).RowHeight = 30
11730 mp.Range("A1").Font.Size = 20
11740 tryShrinkToFit mp.Range("A1")
11750 mapOuterFrame mp.Range("A1").MergeArea
11760 mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
11770 indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
11780 For orderIndex = 1 To 25
11790 w = order(orderIndex)
11800 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
11810 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

11820 slot = slot + 1
11830 mp.Cells(row, col).Resize(1, width + 1).Merge
11840 headerBand mp.Cells(row, col).MergeArea
11850 mp.Cells(row, col).MergeArea.Font.Size = 26
11860 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
11870 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
11880 tryShrinkToFit mp.Cells(row, col).MergeArea
11890 mp.Rows(row).RowHeight = 30
11900 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
11910 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
11920 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
11930 tryShrinkToFit mp.Cells(row + 1, col).Resize(1, width + 1)
11940 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
11950 tryShrinkToFit mp.Cells(row + 1, col).Resize(height + 1, 1)
11960 mapSolidBorders mp.Cells(row, col).MergeArea
11970 mapSolidBorders mp.Cells(row + 1, col).Resize(1, width + 1)
11980 mapSolidBorders mp.Cells(row + 1, col).Resize(height + 1, 1)
11990 applyMapBorders mp, borderSpans(CStr(w)), row, col, xmin, ymin
12000 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
12010 For i = 0 To mapCount - 1
12020 row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
12030 mapOuterFrame mp.Cells(row, col).Resize(height + 2, width + 1)
    Next
12040 With mp.UsedRange
12050 .Font.Name = "Calibri"
12060 .Columns.ColumnWidth = 3.63
            End With
12070 For i = 0 To mapColumns - 1
12080 mp.Columns(1 + i * (width + 1)).ColumnWidth = 2.75
            Next
12090 For i = 0 To (mapCount - 1) \ mapColumns
12100 row = 2 + i * (height + 2)
12110 mp.Rows(row + 1).RowHeight = 15
12120 mp.Rows(row + 1).Font.Size = 11
12130 mp.Rows(row + 2).Resize(height).RowHeight = 16
12140 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
12150 For i = 0 To mapCount - 1
12160 row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
12170 mp.Cells(row + 2, col).Resize(height).Font.Size = 11
    Next
12180 createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
12190 mp.UsedRange.Font.Bold = True
12200 mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
12210 info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
12220 writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
12230 audit.CloseStore
12240 Set audit = Nothing
12250 For Each sh In b.Worksheets
12260 sh.Rows(1).Font.Bold = True
    Next
12270 location = "Format source tables"
12280 info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
12290 raw.Columns("A").ColumnWidth = 45
12300 raw.Columns("B:H").ColumnWidth = 14
12310 raw.Columns("I").ColumnWidth = 60
12320 raw.Columns("J").ColumnWidth = 16
12330 With info
12340 .Range("A1:E1").Merge
12350 .Range("A1").Value2 = "LOT ID / WT Information"
12360 headerBand .Range("A1:E1")
12370 .Range("A1").Font.Size = 16
12380 .Rows(1).RowHeight = 32
12390 .Range("A2:E2").Merge
12400 .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
12410 .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
12420 .Rows(2).RowHeight = 24
12430 headerBand .Range("A4:E4")
12440 .Columns("A:C").ColumnWidth = 14
12450 .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
12460 .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
12470 .Range("E5:E" & (3 + metadata.Count)).WrapText = True
12480 .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
12490 .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
12500 headerBand ix.Range("A1:G1")
12510 headerBand raw.Range("A1:J1")
12520 info.Activate
12530 Exit Sub
reportFailed:
12540 captureError "report", Erl
12550 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
12560 Set ArraySheets = b.Worksheets
End Function
Private Function indexListTarget(book As Workbook, ByVal baseName As String, ByVal phase As Long, ByVal kind As String) As Range
    Dim sh As Worksheet, target As Range
12570 For Each sh In book.Worksheets
12580 If sh.Name = baseName Or Left$(sh.Name, Len(baseName) + 1) = baseName & " " Then
12590 Set target = Nothing
12600 On Error Resume Next
12610 Set target = sh.Names("'" & Replace(sh.Name, "'", "''") & "'!LI_WT" & phase & "_" & kind).RefersToRange
12620 Err.Clear
12630 On Error GoTo 0
12640 If Not target Is Nothing Then Set indexListTarget = target: Exit Function
        End If
    Next
End Function
Private Sub indexLink(sh As Worksheet, ByVal row As Long, ByVal col As Long, target As Range, ByVal label As String)
12650 sh.Hyperlinks.Add Anchor:=sh.Cells(row, col), Address:="", SubAddress:="'" & Replace(target.Worksheet.Name, "'", "''") & "'!" & target.Address(False, False), TextToDisplay:=label
End Sub
Public Sub BackToIndex()
    On Error GoTo missing
    ActiveWorkbook.Worksheets("Index").Activate
    ActiveSheet.Range("A1").Select
    Exit Sub
missing:
    MsgBox "Select an output report containing an Index sheet.", vbInformation, "Report Index"
End Sub
Public Sub GoToList()
    Dim book As Workbook, source As Worksheet, target As Range, selectedName As String, prefix As String, row As Long
    On Error GoTo missing
    Set book = ActiveWorkbook: selectedName = ActiveSheet.Name
    For Each source In book.Worksheets
        If logicalName(source.Name) = "Import Index" Then
            prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
            For row = 2 To source.Cells(source.Rows.Count, 1).End(xlUp).Row
                If CStr(source.Cells(row, 7).Value2) = selectedName Then
                    Set target = indexListTarget(book, prefix & "List T" & source.Cells(row, 2).Value2, CLng(source.Cells(row, 1).Value2), CStr(source.Cells(row, 3).Value2))
                    If Not target Is Nothing Then
                        target.Worksheet.Activate: target.Select
                        Exit Sub
                    End If
                End If
            Next
        End If
    Next
missing:
    MsgBox "No matching List section was found for the selected Map.", vbInformation, "Go to List"
End Sub
Private Function mapListNavigationTarget(sh As Worksheet) As Range
    Dim source As Worksheet, row As Long, prefix As String
    For Each source In sh.Parent.Worksheets
        If logicalName(source.Name) = "Import Index" Then
            prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
            For row = 2 To source.Cells(source.Rows.Count, 1).End(xlUp).Row
                If CStr(source.Cells(row, 7).Value2) = sh.Name Then
                    Set mapListNavigationTarget = indexListTarget(sh.Parent, prefix & "List T" & source.Cells(row, 2).Value2, CLng(source.Cells(row, 1).Value2), CStr(source.Cells(row, 3).Value2))
                    Exit Function
                End If
            Next
        End If
    Next
End Function
Private Sub navigationLink(sh As Worksheet, ByVal row As Long, ByVal col As Long, target As Range, ByVal caption As String)
    Dim cell As Range
    Set cell = sh.Cells(row, col)
    If cell.Hyperlinks.Count > 0 Then cell.Hyperlinks.Delete
    indexLink sh, row, col, target, caption
    With cell
        .Interior.Color = RGB(47, 84, 150)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        With .Font
            .Name = "Calibri": .Size = 10: .Bold = True: .Color = vbWhite: .Underline = xlUnderlineStyleNone
        End With
    End With
End Sub
Private Sub addIndexNavigation(book As Workbook)
    Dim sh As Worksheet, target As Range, index As Worksheet, link As Hyperlink, anchor As Range
    Dim offset As Double, linkLeft As Double, col As Long, i As Long, caption As String
    On Error Resume Next
    Set index = book.Worksheets("Index")
    On Error GoTo 0
    If index Is Nothing Then Exit Sub
    For Each sh In book.Worksheets
        If sh.Visible = xlSheetVisible And sh.Name <> "Index" Then
            For i = sh.Buttons.Count To 1 Step -1
                caption = sh.Buttons(i).Caption
                If StrComp(caption, "Back to Index", vbTextCompare) = 0 Or StrComp(caption, "Go to List", vbTextCompare) = 0 Then sh.Buttons(i).Delete
            Next
            For i = sh.Shapes.Count To 1 Step -1
                If sh.Shapes(i).Name = "Nav_Index" Or sh.Shapes(i).Name = "Nav_List" Then sh.Shapes(i).Delete
            Next

            col = 0
            For Each link In sh.Hyperlinks
                If link.Type = msoHyperlinkRange Then
                    Set anchor = link.Range
                    If anchor.Row = 1 And link.TextToDisplay = "Back to Index" Then
                        col = anchor.Column
                        Exit For
                    End If
                End If
            Next
            If col = 0 Then
                offset = 12
                If Left$(logicalName(sh.Name), 6) = "List T" And sh.UsedRange.Rows.Count > 5000 Then offset = 202
                linkLeft = sh.UsedRange.Left + sh.UsedRange.Width + offset
                col = sh.UsedRange.Column + sh.UsedRange.Columns.Count
                Do While col < sh.Columns.Count
                    If sh.Columns(col).Left >= linkLeft Then Exit Do
                    col = col + 1
                Loop
            End If
            If col <= sh.Columns.Count Then
                sh.Columns(col).ColumnWidth = 18
                navigationLink sh, 1, col, index.Range("A1"), "Back to Index"
                If Not match(logicalName(sh.Name), "^T\d+ WT\d+( (CURRENT|FBC|VMIN))?$") Is Nothing Then
                    Set target = mapListNavigationTarget(sh)
                    If Not target Is Nothing Then navigationLink sh, 2, col, target, "Go to List"
                End If
            End If
        End If
    Next
End Sub
Private Sub createOutputIndex(book As Workbook, cfg As Object)
    Dim output As Worksheet, source As Worksheet, info As Worksheet, map As Worksheet, target As Range, plot As ChartObject
    Dim sources As New Collection, records As New RecordStore, links As New Collection
    Dim ix As Variant, data As Variant, t As Variant, a As Variant, prefix As String, lot As String
    Dim i As Long, j As Long, row As Long, found As Boolean, item As Variant
12660 On Error GoTo failed
12670 location = "Build output Index"
12680 For Each source In book.Worksheets
12690 If logicalName(source.Name) = "Import Index" Then sources.Add source
    Next
12700 records.Add Array("TNO", "List", "Map", "LOT ID", "WT", "Type", "Unit", "Item name", "Status", "Box Plot")
12710 For Each source In sources
12720 prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
12730 Set info = book.Worksheets(prefix & "Import Info")
12740 lot = Left$(CStr(info.Range("D5").Value2), 6)
12750 data = source.Range("A1").Resize(source.Cells(source.Rows.Count, 1).End(xlUp).Row, 7).Value2
12760 For Each t In cfg.Keys
12770 found = False: a = cfg(t)
12780 For i = 2 To UBound(data, 1)
12790 If CStr(data(i, 2)) = CStr(t) Then
12800 Set target = indexListTarget(book, prefix & "List T" & t, CLng(data(i, 1)), CStr(data(i, 3)))
12810 If target Is Nothing Then fail "Missing List link target for LOT " & lot & ", TNO " & t & ", WT" & data(i, 1)
12820 Set map = book.Worksheets(CStr(data(i, 7)))
12830 Set plot = Nothing
12840 On Error Resume Next
12850 Set plot = target.Worksheet.ChartObjects("BP_WT" & data(i, 1) & "_" & data(i, 3))
12860 Err.Clear
12870 On Error GoTo failed
12880 If plot Is Nothing Then
12890 records.Add Array(CLng(t), "Open List", "Open Map", lot, "WT" & data(i, 1), data(i, 3), data(i, 4), a(1), "Imported", "Not generated")
12900 links.Add Array(records.Count + 3, target.Worksheet.Name, target.Address(False, False), map.Name, "")
                    Else
12910 records.Add Array(CLng(t), "Open List", "Open Map", lot, "WT" & data(i, 1), data(i, 3), data(i, 4), a(1), "Imported", "Open Plot")
12920 links.Add Array(records.Count + 3, target.Worksheet.Name, target.Address(False, False), map.Name, plot.TopLeftCell.Address(False, False))
                    End If
12930 found = True
                End If
            Next
12940 If Not found Then records.Add Array(CLng(t), "", "", lot, "", "", "", a(1), "Skipped: no data", "")
        Next
    Next
12950 Set output = sheet(book, "Index")
12960 writeRows output, records, 4, 10
12970 output.Move Before:=book.Sheets(1)
12980 output.Range("A1:J1").Merge: output.Range("A1").Value2 = "SRAM | Report Index"
12990 headerBand output.Range("A1:J1"): output.Range("A1").Font.Size = 20: output.Rows(1).RowHeight = 32
13000 output.Range("A2:J2").Merge: output.Range("A2").Value2 = "Click TNO or Open List / Open Map. Each row identifies a LOT, WT and measurement."
13010 output.Range("A2:J2").Interior.Color = RGB(221, 235, 247): output.Rows(2).RowHeight = 26
13020 output.Range("A3:J3").Merge: output.Range("A3").Value2 = sources.Count & " LOT group(s) | " & cfg.Count & " configured TNO(s) | " & records.Count - 1 & " index row(s)"
13030 output.Range("A:J").Font.Name = "Calibri": output.Range("A:J").Font.Bold = True
13040 output.Columns("A").ColumnWidth = 11: output.Columns("B:C").ColumnWidth = 14
13050 output.Columns("D").ColumnWidth = 14: output.Columns("E").ColumnWidth = 9
13060 output.Columns("F").ColumnWidth = 14: output.Columns("G").ColumnWidth = 9
13070 output.Columns("H").ColumnWidth = 60: output.Columns("I").ColumnWidth = 24: output.Columns("J").ColumnWidth = 16
13080 headerBand output.Range("A4:J4")
13090 output.Range("A4:J" & records.Count + 3).AutoFilter
13100 output.Range("A4:J" & records.Count + 3).HorizontalAlignment = xlCenter
13110 mapSolidBorders output.Range("A4:J" & records.Count + 3)
13120 For Each item In links
13130 row = CLng(item(0))
13140 Set target = book.Worksheets(CStr(item(1))).Range(CStr(item(2)))
13150 indexLink output, row, 1, target, CStr(output.Cells(row, 1).Value2)
13160 output.Cells(row, 1).Value2 = CLng(output.Cells(row, 1).Value2)
13170 indexLink output, row, 2, target, "Open List"
13180 indexLink output, row, 3, book.Worksheets(CStr(item(3))).Range("A1"), "Open Map"
13190 If Len(CStr(item(4))) Then indexLink output, row, 10, book.Worksheets(CStr(item(1))).Range(CStr(item(4))), "Open Plot"
    Next
    output.Range("A4:J" & records.Count + 3).Columns.AutoFit
13200 records.CloseStore
13210 output.Activate
13220 Exit Sub
failed:
13230 captureError "createOutputIndex", Erl
13240 Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub ensureModernReportBook(ByRef book As Workbook, ByVal stageFolder As String, ByVal lotNumber As Long, temporaryBooks As Collection)
    Dim path As String, savedAlerts As Boolean, code As Long, description As String
    If book.Worksheets(1).Cells.Rows.Count >= 1048576 And book.Worksheets(1).Cells.Columns.Count >= 16384 Then Exit Sub
    location = "Upgrade report capacity / LOT group " & lotNumber
    savedAlerts = Application.DisplayAlerts
    On Error GoTo failed
    Application.DisplayAlerts = False
    path = stageFolder & Application.PathSeparator & "capacity-" & lotNumber & ".xlsx"
    book.CheckCompatibility = False
    book.SaveAs path, xlOpenXMLWorkbook
    temporaryBooks.Add path
    If book.Worksheets(1).Cells.Rows.Count < 1048576 Or book.Worksheets(1).Cells.Columns.Count < 16384 Then
        book.Close False
        Set book = Application.Workbooks.Open(path, UpdateLinks:=0)
    End If
    Application.DisplayAlerts = savedAlerts
    If book.Worksheets(1).Cells.Rows.Count < 1048576 Or book.Worksheets(1).Cells.Columns.Count < 16384 Then fail "Report workbook did not upgrade to XLSX capacity."
    Exit Sub
failed:
    code = Err.Number: description = Err.Description
    Application.DisplayAlerts = savedAlerts
    Err.Raise code, "ensureModernReportBook", description
End Sub
Private Function reportNameIsOpen(ByVal fileName As String) As Boolean
    Dim book As Workbook, addInFile As AddIn
    For Each book In Application.Workbooks
        If StrComp(book.Name, fileName, vbTextCompare) = 0 Then
            reportNameIsOpen = True
            Exit Function
        End If
    Next
    For Each addInFile In Application.AddIns2
        If StrComp(addInFile.Name, fileName, vbTextCompare) = 0 Then
            reportNameIsOpen = True
            Exit Function
        End If
    Next
End Function
Private Function publishVersionedReport(fs As Object, ByVal parent As String, ByVal stage As String, ByVal stem As String, ByRef reportName As String) As String
    Dim folder As Object, prefix As String, suffix As String, version As Long
    Dim dest As String, versionedStem As String, nextName As String, moveError As Long, moveDescription As String
    prefix = "Wafer Report " & stem & "_v"
    For Each folder In fs.GetFolder(parent).SubFolders
        If StrComp(Left$(folder.Name, Len(prefix)), prefix, vbTextCompare) = 0 Then
            suffix = Mid$(folder.Name, Len(prefix) + 1)
            If Not match(suffix, "^\d{3,9}$") Is Nothing Then
                If CLng(suffix) > version Then version = CLng(suffix)
            End If
        End If
    Next

    Do
        If version = 999999999 Then fail "Report version limit reached for " & stem
        version = version + 1
        versionedStem = stem & "_v" & Format$(version, "000")
        dest = fs.BuildPath(parent, "Wafer Report " & versionedStem)
        nextName = versionedStem & ".xlsx"
        If Not fs.FolderExists(dest) And Not fs.FileExists(dest) And Not reportNameIsOpen(nextName) Then
            location = "Publish report folder: " & dest
            Name fs.BuildPath(stage, reportName) As fs.BuildPath(stage, nextName)
            reportName = nextName

            ' Directory rename publishes the complete report and fails if another import took this version.
            On Error Resume Next
            Err.Clear
            Name stage As dest
            moveError = Err.Number: moveDescription = Err.Description
            On Error GoTo 0
            If moveError = 0 Then
                publishVersionedReport = dest
                Exit Function
            End If
            If Not fs.FolderExists(dest) And Not fs.FileExists(dest) Then
                Err.Raise moveError, "publishVersionedReport", moveDescription
            End If
        End If
    Loop
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
13250 oldAlerts = Application.DisplayAlerts
13260 If running Then Err.Raise vbObjectError + 304, , "An import is already running"
13270 resetError
13280 location = "Initialize import"
13290 running = True
13300 oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
13310 Application.DisplayStatusBar = True
13320 runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0: lastFraction = 0
13330 On Error GoTo bad
13340 oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
13350 started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
13360 progress 0, "Validating Config", True
13370 fileTotal = paths.Count: fileNumber = 0
13380 If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
13390 For Each p In paths
13400 fileNumber = fileNumber + 1
13410 progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
13420 readASC CStr(p), cfg, files, records, chunk
13430 f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
13440 location = "Create output folder: " & parent
13450 stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
    Dim skipped As Long, importedCount As Long
13470 importedCount = records.Count
    Dim safe As String, ch As Variant, reportStem As String, reportName As String
    Dim openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim temporaryBooks As New Collection, temporaryBook As Variant
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
13480 lotTotal = lots.Count: lotNumber = 0

13490 For Each lot In lots.Keys
13500 lotNumber = lotNumber + 1
13510 progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
13520 location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
    ensureModernReportBook b, stage, lotNumber, temporaryBooks
13530 b.Styles("Normal").Font.Name = "Calibri"
13540 b.Styles("Normal").Font.Size = 11
13550 b.Styles("Normal").HorizontalAlignment = xlCenter
13560 b.Styles("Normal").VerticalAlignment = xlCenter
13570 report b, CStr(lot), cfg, files, records, skipped, order
13580 prefix = ""
13590 If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
13600 If prefix <> "" Then
13610 For Each sh In b.Worksheets
13620 sh.Name = prefix & sh.Name
            Next
13630 For Each sh In b.Worksheets
13640 If logicalName(sh.Name) = "Raw Continuation" Then
13650 For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
13660 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
13670 Set sh = b.Worksheets(prefix & "Import Index")
13680 For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
13690 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
13700 If combined Is Nothing Then
13710 Set combined = b: Set b = Nothing
        Else
13720 location = "Copy LOT " & lot & " into combined report"
13730 b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
13740 b.Close False: Set b = Nothing
        End If
    Next
13750 records.CloseStore
13760 Set records = Nothing
13770 For Each sh In combined.Worksheets
    If Left$(logicalName(sh.Name), 6) = "List T" Then listRefreshButton sh
    Next
13780 createOutputIndex combined, cfg
13790 SortMapSheets combined
13800 pcs = 0: maxWT = 0
13810 For Each sh In combined.Worksheets
13820 If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
13830 For fileIndex = 1 To files.Count
13840 maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
13850 f = files(1): safe = Left$(CStr(f(1)), 6)
13860 For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
13870 safe = Replace(safe, ch, "_")
    Next
13880 wtLabel = "WT1"
13890 If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
13900 If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
13910 reportStem = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd")
     ' Excel compares open workbook base names even when the directories differ.
     Do
         reportName = "SRAM_" & fs.GetBaseName(fs.GetTempName) & ".xlsx"
     Loop While reportNameIsOpen(reportName) Or fs.FileExists(fs.BuildPath(stage, reportName))
13920 progress 0.97, "Saving combined report", True
13930 location = "Save combined report: " & fs.BuildPath(stage, reportName)
13940 combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
13950 FreezeReportPanes combined
13960 combined.Save
13980 combined.Close False: Set combined = Nothing
    For Each temporaryBook In temporaryBooks
        If fs.FileExists(CStr(temporaryBook)) Then fs.DeleteFile CStr(temporaryBook), True
    Next
13990 dest = publishVersionedReport(fs, parent, stage, reportStem, reportName)
14000 stage = ""
14010 If openReports Then
14030 progress 0.99, "Opening " & reportName, True
14040 On Error Resume Next
14050 Err.Clear
14060 Workbooks.Open fs.BuildPath(dest, reportName), UpdateLinks:=0
14070 If Err.Number <> 0 Then openWarning = vbCrLf & "Could not open: " & reportName & " (" & Err.Description & ")"
14080 On Error GoTo bad
    End If
14090 progress 1, "Complete", True
14100 seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
14110 RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
14120 restoreStatus oldStatus: Application.DisplayStatusBar = oldStatusVisible
14130 running = False
14140 Application.ScreenUpdating = oldScreen
14150 Exit Function
bad:
14160 captureError "RunBatch", Erl
14170 msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
14180 msg = msg & vbCrLf & "Error log: " & logPath
14190 lastFailure = msg
14200 On Error Resume Next
14210 records.CloseStore
14220 Set records = Nothing
14230 If Not b Is Nothing Then b.Close False
14240 If Not combined Is Nothing Then combined.Close False
14250 Application.DisplayAlerts = oldAlerts
14260 If Len(stage) Then
14270 If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
14280 Application.ScreenUpdating = oldScreen
14290 restoreStatus oldStatus: Application.DisplayStatusBar = oldStatusVisible
14300 running = False
14310 On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
14320 logicalName = name
14330 If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
14340 Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
14350 Set win = book.Windows(1)
14360 For Each sh In book.Worksheets
14370 freezeRows = 1: freezeColumns = 0
14380 If Left$(logicalName(sh.Name), 1) = "#" Then
14390 freezeRows = 2: freezeColumns = 2
14400 For c = 3 To sh.Cells(2, sh.Columns.Count).End(xlToLeft).Column
14410 If sh.Cells(2, c).Value2 <> "CAT" Then Exit For
14420 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
14430 freezeRows = 2: freezeColumns = 2
        ElseIf logicalName(sh.Name) = "Index" Then
14440 freezeRows = 4: freezeColumns = 3
        ElseIf logicalName(sh.Name) = "Import Info" Then
14450 freezeRows = 4
        End If
        ' Pane settings are optional display features.
14460 On Error Resume Next
14470 book.Activate
14480 sh.Activate
14490 Set win = Application.ActiveWindow
14500 win.View = xlNormalView
14510 win.WindowState = xlNormal
14520 sh.Cells(freezeRows + 1, freezeColumns + 1).Select
14530 If win.FreezePanes Then win.FreezePanes = False
14540 win.SplitColumn = freezeColumns
14550 win.SplitRow = freezeRows
14560 win.FreezePanes = True
14570 If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
14580 win.Zoom = 100
14590 sh.Range("A2").Select
14600 win.ScrollRow = 1: win.ScrollColumn = 1
        End If
14610 On Error GoTo 0
    Next
14620 book.Worksheets(1).Activate
14630 Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
14640 For Each sh In book.Worksheets
14650 Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FBC|VMIN))?$")
14660 If Not m Is Nothing Then
14670 position = maps.Count + 1
14680 For i = 1 To maps.Count
14690 Set candidate = maps(i)
14700 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FBC|VMIN))?$")
14710 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
14720 position = i: Exit For
                End If
14730 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
14740 If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
14750 position = i: Exit For
                    End If
14760 If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
14770 position = i: Exit For
                    End If
                End If
            Next
14780 If position <= maps.Count Then
14790 maps.Add sh, Before:=position
            Else
14800 maps.Add sh
            End If
        End If
    Next
    Dim wafers As New Collection, lists As New Collection
14810 For Each sh In book.Worksheets
14820 If Left$(logicalName(sh.Name), 1) = "#" Then wafers.Add sh
14830 If Left$(logicalName(sh.Name), 6) = "List T" Then lists.Add sh
    Next
14840 For Each sh In wafers
14850 If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
14860 For i = 1 To maps.Count
14870 Set sh = maps(i)
14880 For Each button In sh.Buttons
    If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
14900 If button.Caption = "Box Plot" Then button.Delete
14910 button.Font.Bold = True
        Next
14920 If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
14930 For Each sh In lists
14940 For Each button In sh.Buttons
14950 If button.Caption = "Generate / Refresh Box Plots" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RefreshListBoxPlots"
14960 button.Font.Bold = True
        Next
14970 If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
14980 For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log", "Box Plot Data", "BP Data")
14990 For Each sh In book.Worksheets
15000 If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
15010 logs.Add sh
            End If
        Next
    Next
15020 For Each sh In logs
15030 If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    addIndexNavigation book
15040 book.Worksheets(1).Activate
15050 SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
15060 If running Then Exit Sub
15070 resetError
15080 location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
15090 On Error GoTo bad
15100 oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
15110 For Each book In Application.Workbooks
15120 eligible = False
15130 For Each sh In book.Worksheets
15140 If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
15150 If eligible Then total = total + SortMapSheets(book)
    Next
15160 Application.ScreenUpdating = oldScreen
15170 MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
15180 Exit Sub
bad:
15190 captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
15200 Application.ScreenUpdating = oldScreen
15210 MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
15220 On Error GoTo bad
15230 Set fd = Application.FileDialog(msoFileDialogFilePicker)
15240 fd.Title = "Select ASC files"
15250 fd.ButtonName = "Import"
15260 fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
15270 If fd.Show <> -1 Then Exit Sub
15280 For Each p In fd.SelectedItems: paths.Add CStr(p): Next
15290 parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
15300 MsgBox RunBatch(paths, parent), vbInformation
15310 Exit Sub
bad:
15320 MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
15330 On Error GoTo failed
15340 For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
15350 VerifyBatch = RunBatch(paths, parent, chunk, openReports)
15360 Exit Function
failed:
15370 VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
