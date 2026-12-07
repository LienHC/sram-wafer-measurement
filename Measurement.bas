Attribute VB_Name = "Measurement"
Option Explicit
Private Const NUM As String = "([-+]?[0-9]*\.?[0-9]+([Ee][-+]?[0-9]+)?)"
Private location As String
Private runStarted As Double, lastProgress As Double
Private fileNumber As Long, fileTotal As Long, lotNumber As Long, lotTotal As Long
Private running As Boolean
Private errorCode As Long, errorLine As Long, errorSource As String, errorDescription As String
Private errorProcedure As String, sourceFile As String, sourceLine As Long, sourceTNO As String
Private sourceRecord As String, lastFailure As String
Private Sub captureError(ByVal procedure As String, ByVal lineNumber As Long)
100     If errorCode <> 0 Then Exit Sub
110     errorCode = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
120     errorLine = lineNumber: errorProcedure = procedure
End Sub
Private Sub resetError()
130     errorCode = 0: errorLine = 0: errorSource = "": errorDescription = ""
140     lastFailure = ""
150     errorProcedure = "": sourceFile = "": sourceLine = 0: sourceTNO = "": sourceRecord = ""
End Sub
Private Function officeBitness() As String
#If Win64 Then
160     officeBitness = "64-bit"
#Else
170     officeBitness = "32-bit"
#End If
End Function
Private Function errorDetails() As String
180     errorDetails = "Error code: " & errorCode & " (0x" & Hex$(errorCode) & ")" & vbCrLf & _
        "Excel: " & officeBitness() & vbCrLf & "Procedure: " & errorProcedure & " / VBA line: " & errorLine & vbCrLf & _
        "Stage: " & location & vbCrLf & "Source: " & errorSource & vbCrLf & _
        "Description: " & errorDescription & vbCrLf & "ASC: " & sourceFile & vbCrLf & _
        "ASC line: " & sourceLine & " / TNO: " & sourceTNO & vbCrLf & _
        "Elapsed: " & elapsedText() & vbCrLf & "Raw record: " & Left$(sourceRecord, 1000)
End Function
Private Function saveErrorLog(ByVal detail As String) As String
    Dim log As Worksheet, row As Long, textPath As String, handle As Integer
190     On Error Resume Next
200     Set log = ThisWorkbook.Worksheets("Error Log")
210     If log Is Nothing Then
220         Set log = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
230         log.Name = "Error Log"
240         log.Range("A1:J1").Value2 = Array("Time", "Code", "Procedure", "VBA line", "Stage", "Source ASC", "ASC line", "TNO", "Description", "Raw record")
250         headerBand log.Range("A1:J1")
260         log.Columns("A:J").ColumnWidth = 22
270         log.Columns("E:F").ColumnWidth = 45
280         log.Columns("I:J").ColumnWidth = 60
    End If
290     row = log.Cells(log.Rows.Count, 1).End(xlUp).Row + 1
300     log.Cells(row, 1).Resize(1, 10).NumberFormat = "@"
310     log.Cells(row, 1).Resize(1, 10).Value2 = Array(Format$(Now, "yyyy-mm-dd hh:nn:ss"), errorCode, errorProcedure, errorLine, location, sourceFile, sourceLine, sourceTNO, errorDescription, Left$(sourceRecord, 30000))
320     log.Rows(row).WrapText = True
330     textPath = Environ$("TEMP") & "\SRAM_Wafer_Measurement_Error.log"
340     handle = FreeFile
350     Err.Clear
360     Open textPath For Append As #handle
370     If Err.Number = 0 Then
380         Print #handle, Format$(Now, "yyyy-mm-dd hh:nn:ss")
390         Print #handle, detail
400         Print #handle, String$(60, "-")
410         Close #handle
420         saveErrorLog = textPath
    Else
430         saveErrorLog = "See Error Log in the tool workbook"
    End If
440     On Error GoTo 0
End Function
Private Function elapsedText() As String
    Dim seconds As Long
450     seconds = CLng(((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#)
460     elapsedText = Format$(seconds \ 3600, "00") & ":" & Format$((seconds \ 60) Mod 60, "00") & ":" & Format$(seconds Mod 60, "00")
End Function
Private Sub progress(ByVal fraction As Double, ByVal stageName As String, Optional ByVal force As Boolean = False)
470     If Not running Then Exit Sub
480     If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
490     lastProgress = (CDbl(Date) + Timer / 86400#)
    Dim filled As Long
500     filled = Int(fraction * 20)
510     Application.StatusBar = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
520     DoEvents
End Sub
Private Function dict() As Object
530     Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
540     Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
550     If cache Is Nothing Then Set cache = dict()
560     If Not cache.Exists(pattern) Then
570         Set rx = CreateObject("VBScript.RegExp")
580         rx.pattern = pattern: rx.IgnoreCase = True
590         cache.Add pattern, rx
    End If
600     Set hits = cache(pattern).Execute(s)
610     If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
620     Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
630     If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
640     If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
650     integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
660     Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
670     For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
680         location = "Config row " & r
690         If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
700             k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
710             u = UCase$(Trim$(sh.Cells(r, 2).Value2))
720             nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
730             If d.Exists(k) Then
740                 prior = d(k)
750                 If prior(1) = "" Then prior(1) = nm
760                 If u <> "" Then
770                     If prior(0) = "" Then
780                         prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
790                         prior(3) = r
                    End If
                End If
800                 d(k) = prior
            Else
810                 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
820     If d.Count = 0 Then fail "No configured TNO"
830     Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As RecordStore, ByVal chunk As Long)
    Dim ascStream As Object, fs As Object, buf As String, tail As String, p As Long, ln As Long
    Dim bytes As Double, consumed As Double
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
840     On Error GoTo bad
850     location = "Open " & path
860     Set fs = CreateObject("Scripting.FileSystemObject")
870     bytes = fs.GetFile(path).Size
880     Set ascStream = fs.OpenTextFile(path, 1, False, 0)
890     Do While Not ascStream.AtEndOfStream
900         buf = ascStream.Read(chunk): consumed = consumed + Len(buf): tail = tail & buf
910         progress 0.5 * ((fileNumber - 1) + Application.Min(1, consumed / Application.Max(1, bytes))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
920         p = InStr(tail, vbLf)
930         Do While p > 0
940             line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
950             ln = ln + 1
960             parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
970             p = InStr(tail, vbLf)
        Loop
    Loop
980     If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
990     ascStream.Close: Set ascStream = Nothing
1000     If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
1010     Set m = match(st, "^[A-Za-z_-]*(\d+)$")
1020     If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
1030     rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1040     Exit Sub
bad:
1050     captureError "readASC", Erl
1060     On Error Resume Next
1070     If Not ascStream Is Nothing Then ascStream.Close
1080     On Error GoTo 0
1090     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As RecordStore, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
1100     On Error GoTo parseFailed
1110     sourceFile = path: sourceLine = ln: sourceRecord = s
1120     location = "Parse " & path & " line " & ln
    Dim original As String: original = s
1130     k = field(s, "LOTID|LOT")
1140     If k <> "" Then
1150         If lot <> "" And k <> lot Then fail "LOT changes within file"
1160         lot = k
    End If
1170     k = field(s, "WNO")
1180     If k <> "" Then
1190         k = integerKey(k)
1200         If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
1210         w = k
    End If
1220     k = field(s, "STEP")
1230     If k <> "" Then
1240         If st <> "" And st <> k Then fail "STEP changes within file"
1250         st = k
    End If
1260     Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
1270     If Not m Is Nothing Then
1280         t = integerKey(m.SubMatches(0)): x = "": y = ""
1290         s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
1300         fail "Malformed section TNO"
    End If
1310     sourceTNO = t
1320     If t = "1000" And field(s, "CATLST") <> "" Then
1330         k = field(s, "X"): If k <> "" Then x = k
1340         k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
1350         bits = field(s, "CATLST")
1360         If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
1370         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
1380         coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
1390         If category > 0 Then
1400             If categories.Exists(coord) Then
1410                 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
1420             categories(coord) = category
        End If
1430         Exit Sub
    End If
1440     If Not cfg.Exists(t) Then Exit Sub
1450     k = field(s, "TNO")
1460     If k <> "" Then
1470         If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
1480     k = field(s, "X"): If k <> "" Then x = k
1490     k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
1500     If labels Is Nothing Then
1510         Set labels = CreateObject("VBScript.RegExp")
1520         labels.Global = True: labels.IgnoreCase = True
1530         labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
1540     For Each hit In labels.Execute(s)
1550         tag = UCase$(hit.SubMatches(0))
1560         tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
1570         u = ""
1580         Select Case tag
        Case "CURRENT"
1590             Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
1600             a = cfg(t)
1610             If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
1620             Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
1630             If m Is Nothing Then
1640                 If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
1650                     fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
1660                 v = "-"
            Else
1670                 v = Val(m.SubMatches(0))
1680                 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
1690                 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
1700             Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
1710             If m Is Nothing Then
1720                 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
1730                 v = "-"
            Else
1740                 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
1750             Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
1760             u = "V"
1770             If m Is Nothing Then
1780                 If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
1790                 v = "-"
            Else
1800                 v = Val(m.SubMatches(0))
1810                 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
1820         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
1830         rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
1840     Exit Sub
parseFailed:
1850     captureError "parseLine", Erl
1860     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
1870     location = "Create sheet " & n
1880     Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As RecordStore, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, a As Variant, header As Variant, j As Long
    Dim used As Long, count As Long, processed As Long, destRow As Long, page As Long
    Dim text As String, part As Long, partCount As Long, overflow As New RecordStore, extra As Worksheet
    Dim baseName As String, recordTable As Boolean, rowLimit As Long
1890     On Error GoTo writeFailed
1900     baseName = sh.Name: recordTable = logicalName(baseName) = "Records"
1910     rowLimit = sh.Rows.Count: destRow = top: page = 1
1920     location = "Prepare " & baseName & " total rows=" & records.Count & " columns=" & width & " / sheet limit=" & rowLimit
1930     If records.Count = 0 Then Exit Sub
1940     If top < 1 Or top > rowLimit Or width < 1 Or width > sh.Columns.Count Then fail "Invalid output range: " & baseName
1950     If Not recordTable And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
1960     header = records.Header
1970     records.ResetRead
1980     Do While records.ReadNext(a)
1990         If destRow > rowLimit Then
2000             page = page + 1
2010             Set sh = sheet(sh.Parent, baseName & " " & page)
2020             sh.Columns("I").NumberFormat = "@"
2030             sh.Range("A1").Resize(1, width).Value2 = header
2040             headerBand sh.Range("A1").Resize(1, width)
2050             sh.Columns("A").ColumnWidth = 45: sh.Columns("B:H").ColumnWidth = 14
2060             sh.Columns("I").ColumnWidth = 60: sh.Columns("J").ColumnWidth = 16
2070             destRow = 2
        End If
2080         If used = 0 Then
2090             count = Application.Min(batchSize, records.Count - processed, rowLimit - destRow + 1)
2100             ReDim data(1 To count, 1 To width)
2110             location = "Write " & sh.Name & " output rows " & destRow & "-" & destRow + count - 1 & " / total source rows=" & records.Count
        End If
2120         used = used + 1
2130         If recordTable And processed > 0 Then
2140             sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
2150             sourceRecord = CStr(a(8))
        End If
2160         For j = 1 To width
2170             data(used, j) = a(j - 1)
2180             If VarType(data(used, j)) = vbString Then
2190                 text = data(used, j)
2200                 If Len(text) > maxText Then
2210                     If Not recordTable Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Name & "!" & sh.Cells(destRow + used - 1, j).Address
2220                     data(used, j) = Left$(text, maxText)
2230                     partCount = (Len(text) - 1) \ maxText + 1
2240                     For part = 2 To partCount
2250                         overflow.Add Array(destRow + used - 1, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText), sh.Name)
                    Next
                End If
            End If
        Next
2260         processed = processed + 1
2270         If used = count Then
2280             sh.Cells(destRow, 1).Resize(used, width).Value2 = data
2290             destRow = destRow + used: used = 0: Erase data
2300             progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & processed & "/" & records.Count
        End If
    Loop
2310     If overflow.Count > 0 Then
2320         Set extra = sheet(sh.Parent, "Raw Continuation")
2330         extra.Columns("F:G").NumberFormat = "@"
2340         extra.Range("A1:G1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation", "Records sheet")
2350         writeRows extra, overflow, 2, 7
2360         headerBand extra.Range("A1:G1")
2370         extra.Columns("A:E").ColumnWidth = 20
2380         extra.Columns("F").ColumnWidth = 60
2390         extra.Columns("G").ColumnWidth = 20
    End If
2400     Exit Sub
writeFailed:
2410     captureError "writeRows", Erl
2420     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
2430     Set steps = dict()
2440     a = files(idx): wt = 1
2450     For i = 1 To files.Count
2460         b = files(i)
2470         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
2480     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
2490     For Each stepNumber In steps.Keys
2500         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

2510     If specials Then
2520         r.NumberFormat = "General"
2530         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
2540         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
2550         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
2560         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
2570     If mapScale Then
2580         Set sc = r.FormatConditions.AddColorScale(2)
2590         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
2600         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
2610         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
2620     displayValue = value
2630     If kind = "VMIN" And IsNumeric(value) Then
2640         If value = -99.99 Then displayValue = "-"
2650         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
2660     r.Interior.Color = RGB(23, 50, 77)
2670     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
2680     Set used = dict()
2690     For r = 1 To 25
2700         location = "Config row " & r + 4 & " / Map order"
2710         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
2720         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
2730         If text <> "" Then
2740             n = CLng(integerKey(text))
2750             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
2760             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
2770             used.Add CStr(n), r + 4
2780             count = count + 1: result(count) = n
        End If
    Next
2790     For r = 1 To 25
2800         If result(r) = 0 Then
2810             For n = 1 To 25
2820                 If Not used.Exists(CStr(n)) Then
2830                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
2840     waferOrder = result
End Function
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
2850     width = xmax - xmin + 1
2860     bandRows = Application.Max(1, 20000 \ (width + 1))
2870     ReDim data(1 To 1, 1 To width + 1)
2880     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
2890     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
2900     Erase data
2910     For yTop = ymax To ymin Step -bandRows
2920         used = Application.Min(bandRows, yTop - ymin + 1)
2930         ReDim data(1 To used, 1 To width + 1)
2940         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
2950         For Each key In chips.Keys
2960             chip = chips(key)
2970             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
2980                 measurement = key & "|" & series
2990                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
3000         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
3010         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
3020         Erase data
3030         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
3040     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
3050     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
3060     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
3070     Set present = dict(): Set columns = dict()
3080     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
3090     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
3100     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
3110     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
3120     For i = 1 To files.Count
3130         f = files(i)
3140         If Left$(CStr(f(1)), 6) = lot Then
3150             phase = wt(files, i): phases.Add CStr(i), phase
3160             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
3170     records.ResetRead
3180     Do While records.ReadNext(r)
3190         If phases.Exists(CStr(r(0))) Then
3200             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
3210             location = "Validate " & f(0) & " line " & r(5)
3220             chip = f(2) & "|" & r(2) & "|" & r(3)
3230             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
3240             chips(chip) = Array(f(2), r(2), r(3))
3250             series = phase & "|" & r(1) & "|" & r(7)
3260             key = chip & "|" & series
3270             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
3280             present(series) = r(8)
3290             seen(r(0) & "|" & r(1)) = True: unit = r(8)
3300             If values.Exists(key) Then
3310                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
3320             values(key) = r(4)
3330             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
3340             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
3350             If r(2) < xmin Then xmin = r(2)
3360             If r(2) > xmax Then xmax = r(2)
3370             If r(3) < ymin Then ymin = r(3)
3380             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
3390     For Each k In chips.Keys
3400         shape(k) = chips(k)
    Next
3410     For Each id In phases.Keys
3420         f = files(CLng(id))
3430         If chipCounts(f(2)) > 0 Then
3440             For Each coordinate In f(5).Keys
3450                 xyParts = Split(coordinate, "|")
3460                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
3470     For Each k In shape.Keys
3480         geometry = shape(k)
3490         If geometry(1) < xmin Then xmin = geometry(1)
3500         If geometry(1) > xmax Then xmax = geometry(1)
3510         If geometry(2) < ymin Then ymin = geometry(2)
3520         If geometry(2) > ymax Then ymax = geometry(2)
    Next
3530     For Each id In phases.Keys
3540         For Each t In cfg.Keys
3550             If Not seen.Exists(id & "|" & t) Then
3560                 f = files(CLng(id))
3570                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
3580                 skipped = skipped + 1
            End If
        Next
    Next
3590     For phase = 1 To nwt
3600         For Each t In cfg.Keys
3610             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
3620                 key = phase & "|" & t & "|" & kind
3630                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
3640     If notes.Count > 1 Then
3650         Set warnings = sheet(b, "Import Warnings")
3660         writeRows warnings, notes, 1, 5
3670         headerBand warnings.Range("A1:E1")
3680         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
3690     width = xmax - xmin + 1: height = ymax - ymin + 1
3700     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
3710     For w = 1 To 25
3720         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
3730         count = chipCounts(w)
3740         For phase = 1 To nwt
3750             For Each id In phases.Keys
3760                 f = files(CLng(id))
3770                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
3780         If count = 0 Then GoTo nextWafer
3790         waferCount = waferCount + 1
3800         Set sh = sheet(b, "#" & Format$(w, "00"))
3810         sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
3820         headerBand sh.Cells(1, 1).MergeArea
3830         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
3840         sh.Range("A4:B4").Value2 = Array("X", "Y")
3850         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
3860         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
3870         For Each series In columns.Keys
3880             parts = Split(series, "|"): t = parts(1): kind = parts(2)
3890             a = cfg(t): col = columns(series): unit = present(series)
3900             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
3910             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
3920             sh.Cells(4, col).Value2 = CLng(t)
3930             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
3940             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
3950         For phase = 1 To nwt
3960             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
3970             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
3980         rr = 0
3990         For Each k In chips.Keys
4000             entry = chips(k)
4010             If entry(0) = w Then
4020                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
4030                 For Each id In phases.Keys
4040                     f = files(CLng(id))
4050                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
4060                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
4070                 For Each series In columns.Keys
4080                     key = k & "|" & series
4090                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
4100                 If rr = batchRows Then
4110                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
4120                     written = written + rr: rr = 0: Erase body
4130                     If written < count Then
4140                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
4150                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
4160         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
4170         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
4180         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
4190         sh.UsedRange.ColumnWidth = 14
4191         sh.Columns("A:B").ColumnWidth = 6
4192         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
nextWafer:
    Next
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
4200     For Each series In columns.Keys
4210             mapNumber = mapNumber + 1
4220             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
4230             Set mapWafers = dict()
4240             For Each k In chips.Keys
4250                 entry = chips(k)
4260                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
4270             mapCount = mapWafers.Count
4280             mapColumns = Application.Min(5, mapCount): slot = 0
4290             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
4300             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
4310             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
4320             Set mp = sheet(b, mapName)
4330             location = "Build map " & mp.Name & " / LOT " & lot
4340             mp.Cells(1, 1).Resize(1, mapColumns * (width + 1)).Merge
4350             headerBand mp.Range("A1").MergeArea
4360             mp.Rows(1).RowHeight = 26
4370             mp.Range("A1").Font.Size = 13
4380             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
4390             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
4400             For orderIndex = 1 To 25
4410                 w = order(orderIndex)
4420                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
4430                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

4440                 slot = slot + 1
4450                 mp.Cells(row, col).Resize(1, width + 1).Merge
4460                 headerBand mp.Cells(row, col).MergeArea
4470                 mp.Cells(row, col).MergeArea.Font.Size = 10
4480                 mp.Rows(row).RowHeight = 20
4490                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
4500                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
4510                     For Each k In shape.Keys
4520                         entry = shape(k)
4530                         If entry(0) = w Then
4540                             With mp.Cells(row + 2 + ymax - entry(2), col + 1 + entry(1) - xmin).Borders
4550                                 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
                            End With
                        End If
                    Next
4560                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(221, 235, 247)
4570                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(221, 235, 247)
4580                 scaleCells mp.Cells(row + 2, col + 1).Resize(height, width), kind = "VMIN", kind = "CURRENT"
nextMapWafer:
            Next
4590             With mp.UsedRange
4600                 .Font.Name = "Calibri"
4610                 .Columns.ColumnWidth = 6.5
            End With
4620             For i = 0 To mapColumns - 1
4630                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 3.5
            Next
4640             For i = 0 To (mapCount - 1) \ mapColumns
4650                 row = 2 + i * (height + 2)
4660                 mp.Rows(row + 1).RowHeight = 12
4670                 mp.Rows(row + 1).Font.Size = 8
4680                 mp.Rows(row + 2).Resize(height).RowHeight = 16
4690                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
4700             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
4710     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
4720     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
4730     audit.CloseStore
4740     Set audit = Nothing
4750     For Each sh In b.Worksheets
4760         sh.Rows(1).Font.Bold = True
    Next
4770     location = "Format source tables"
4780     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
4790     raw.Columns("A").ColumnWidth = 45
4800     raw.Columns("B:H").ColumnWidth = 14
4810     raw.Columns("I").ColumnWidth = 60
4820     raw.Columns("J").ColumnWidth = 16
4830     With info
4840         .Range("A1:E1").Merge
4850         .Range("A1").Value2 = "LOT ID / WT Information"
4860         headerBand .Range("A1:E1")
4870         .Range("A1").Font.Size = 16
4880         .Rows(1).RowHeight = 32
4890         .Range("A2:E2").Merge
4900         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
4910         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
4920         .Rows(2).RowHeight = 24
4930         headerBand .Range("A4:E4")
4940         .Columns("A:C").ColumnWidth = 14
4950         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
4960         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
4970         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
4980         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
4990         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
5000     headerBand ix.Range("A1:G1")
5010     headerBand raw.Range("A1:J1")
5020     info.Activate
5030     Exit Sub
reportFailed:
5040     captureError "report", Erl
5050     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
5060     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
5070     oldAlerts = Application.DisplayAlerts
5080     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
5090     resetError
5100     location = "Initialize import"
5110     running = True
5120     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
5130     Application.DisplayStatusBar = True
5140     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
5150     On Error GoTo bad
5160     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
5170     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
5180     progress 0, "Validating Config", True
5190     fileTotal = paths.Count: fileNumber = 0
5200     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
5210     For Each p In paths
5220         fileNumber = fileNumber + 1
5230         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
5240         readASC CStr(p), cfg, files, records, chunk
5250         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
5260     location = "Create output folder: " & parent
5270     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
5280     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
5290     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
5300     lotTotal = lots.Count: lotNumber = 0

5310     For Each lot In lots.Keys
5320         lotNumber = lotNumber + 1
5330         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
5340         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
5350         b.Styles("Normal").Font.Name = "Calibri"
5360         b.Styles("Normal").Font.Size = 11
5370         b.Styles("Normal").HorizontalAlignment = xlCenter
5380         b.Styles("Normal").VerticalAlignment = xlCenter
5390         report b, CStr(lot), cfg, files, records, skipped, order
5400         prefix = ""
5410         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
5420         If prefix <> "" Then
5430             For Each sh In b.Worksheets
5440                 sh.Name = prefix & sh.Name
            Next
5450             For Each sh In b.Worksheets
5460                 If logicalName(sh.Name) = "Raw Continuation" Then
5470                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
5480                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
5490             Set sh = b.Worksheets(prefix & "Import Index")
5500             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
5510                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
5520         If combined Is Nothing Then
5530             Set combined = b: Set b = Nothing
        Else
5540             location = "Copy LOT " & lot & " into combined report"
5550             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
5560             b.Close False: Set b = Nothing
        End If
    Next
5570     records.CloseStore
5580     Set records = Nothing
5590     SortMapSheets combined
5600     pcs = 0: maxWT = 0
5610     For Each sh In combined.Worksheets
5620         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
5630     For fileIndex = 1 To files.Count
5640         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
5650     f = files(1): safe = Left$(CStr(f(1)), 6)
5660     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
5670         safe = Replace(safe, ch, "_")
    Next
5680     wtLabel = "WT1"
5690     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
5700     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
5710     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
5720     progress 0.97, "Saving combined report", True
5730     location = "Save combined report: " & fs.BuildPath(stage, reportName)
5740     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
5750     FreezeReportPanes combined
5760     combined.Save
5770     reportNames.Add reportName
5780     combined.Close False: Set combined = Nothing
5790     location = "Publish report folder: " & dest
5800     fs.MoveFolder stage, dest: stage = ""
5810     If openReports Then
5820         For Each reportPath In reportNames
5830             progress 0.99, "Opening " & reportPath, True
5840             On Error Resume Next
5850             Err.Clear
5860             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
5870             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
5880             On Error GoTo bad
        Next
    End If
5890     progress 1, "Complete", True
5900     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
5910     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
5920     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
5930     running = False
5940     Application.ScreenUpdating = oldScreen
5950     Exit Function
bad:
5960     captureError "RunBatch", Erl
5970     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
5980     msg = msg & vbCrLf & "Error log: " & logPath
5990     lastFailure = msg
6000     On Error Resume Next
6010     records.CloseStore
6020     Set records = Nothing
6030     If Not b Is Nothing Then b.Close False
6040     If Not combined Is Nothing Then combined.Close False
6050     Application.DisplayAlerts = oldAlerts
6060     If Len(stage) Then
6070         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
6080     Application.ScreenUpdating = oldScreen
6090     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
6100     running = False
6110     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
6120     logicalName = name
6130     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
6140     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
6150     Set win = book.Windows(1)
6160     For Each sh In book.Worksheets
6170         freezeRows = 1: freezeColumns = 0
6180         If Left$(logicalName(sh.Name), 1) = "#" Then
6190             freezeRows = 4: freezeColumns = 2
6200             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
6210                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
6220                 freezeColumns = c
            Next
        ElseIf logicalName(sh.Name) = "Import Info" Then
6230             freezeRows = 4
        End If
        ' Pane settings are optional display features.
6240         On Error Resume Next
6250         book.Activate
6260         sh.Activate
6270         Set win = Application.ActiveWindow
6280         win.View = xlNormalView
6290         win.WindowState = xlNormal
6300         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
6310         If win.FreezePanes Then win.FreezePanes = False
6320         win.SplitColumn = freezeColumns
6330         win.SplitRow = freezeRows
6340         win.FreezePanes = True
6350         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
6360             sh.UsedRange.Select
6370             win.Zoom = True
6380             If win.Zoom > 100 Then win.Zoom = 100
6390             sh.Range("A2").Select
6400             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
6410         On Error GoTo 0
    Next
6420     book.Worksheets(1).Activate
6430     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet
    Dim m As Object, other As Object, i As Long, position As Long
6440     For Each sh In book.Worksheets
6450         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
6460         If Not m Is Nothing Then
6470             position = maps.Count + 1
6480             For i = 1 To maps.Count
6490                 Set candidate = maps(i)
6500                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
6510                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
6520                     position = i: Exit For
                End If
6530                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
6540                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
6550                         position = i: Exit For
                    End If
6560                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
6570                         position = i: Exit For
                    End If
                End If
            Next
6580             If position <= maps.Count Then
6590                 maps.Add sh, Before:=position
            Else
6600                 maps.Add sh
            End If
        End If
    Next
6610     For i = 1 To maps.Count
6620         Set sh = maps(i)
6630         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
6640     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
6650         For Each sh In book.Worksheets
6660             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
6670                 logs.Add sh
            End If
        Next
    Next
6680     For Each sh In logs
6690         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
6700     book.Worksheets(1).Activate
6710     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
6720     If running Then Exit Sub
6730     resetError
6740     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
6750     On Error GoTo bad
6760     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
6770     For Each book In Application.Workbooks
6780         eligible = False
6790         For Each sh In book.Worksheets
6800             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
6810         If eligible Then total = total + SortMapSheets(book)
    Next
6820     Application.ScreenUpdating = oldScreen
6830     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
6840     Exit Sub
bad:
6850     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
6860     Application.ScreenUpdating = oldScreen
6870     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
6880     On Error GoTo bad
6890     Set fd = Application.FileDialog(msoFileDialogFilePicker)
6900     fd.Title = "Select ASC files"
6910     fd.ButtonName = "Import"
6920     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
6930     If fd.Show <> -1 Then Exit Sub
6940     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
6950     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
6960     MsgBox RunBatch(paths, parent), vbInformation
6970     Exit Sub
bad:
6980     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
6990     On Error GoTo failed
7000     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
7010     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
7020     Exit Function
failed:
7030     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
