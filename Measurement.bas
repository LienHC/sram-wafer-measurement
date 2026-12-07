Attribute VB_Name = "Measurement"
Option Explicit
Private Const mapBandCount As Long = 8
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
1950     If Not recordTable And Left$(logicalName(baseName), 6) <> "List T" And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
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
Private Sub nameMapRange(sh As Worksheet, ByVal label As String, target As Range)
2850     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & label, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & target.Address
End Sub
Private Function mapDataRanges(sh As Worksheet) As Collection
    Dim result As New Collection, entry As Name, label As String
2860     For Each entry In sh.Names
2870         label = Mid$(entry.Name, InStrRev(entry.Name, "!") + 1)
2880         If label Like "WM_Data_*" Then result.Add entry.RefersToRange
    Next
2890     If result.Count = 0 Then fail "No map data ranges found. Import this report with the current tool."
2900     Set mapDataRanges = result
End Function
Private Function isNumericCell(ByVal value As Variant) As Boolean
2910     If IsError(value) Or IsEmpty(value) Then Exit Function
2920     If VarType(value) = vbString Or VarType(value) = vbBoolean Then Exit Function
2930     isNumericCell = IsNumeric(value)
End Function
Private Function neededDecimals(ByVal value As Double, ByVal current As Long) As Long
    Dim digits As Long, rounded As Double
2940     neededDecimals = current
2950     If value = 0 Or current > 12 Then Exit Function
2960     For digits = current To 12
2970         rounded = Round(value, digits)
2980         If rounded <> 0 Then
2990             If Abs(value - rounded) <= Abs(value) * 0.000000000001 Then
3000                 neededDecimals = digits
3010                 Exit Function
            End If
        End If
    Next
3020     neededDecimals = 13
End Function
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "") As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean, decimals As Long
3030     Set areas = mapDataRanges(sh)
3040     For Each area In areas
3050         width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
3060         For first = 1 To area.Rows.Count Step stepRows
3070             rows = Application.Min(stepRows, area.Rows.Count - first + 1)
3080             data = area.Cells(first, 1).Resize(rows, width).Value2
3090             For i = 1 To rows
3100                 For j = 1 To width
3110                     If rows = 1 And width = 1 Then value = data Else value = data(i, j)
3120                     If isNumericCell(value) Then
3130                         If count = 0 Then minimum = value: maximum = value
3140                         If value < minimum Then minimum = value
3150                         If value > maximum Then maximum = value
3160                         count = count + 1
3170                         decimals = neededDecimals(CDbl(value), decimals)
3180                         If Not IsMissing(lower) Then
3190                             found = False
3200                             For band = 1 To UBound(lower)
3210                                 If value >= lower(band) Then
3220                                     If (kind = "FCNTD" Or band = UBound(lower)) And value <= upper(band) Then found = True
3230                                     If kind <> "FCNTD" And band < UBound(lower) And value < upper(band) Then found = True
                                End If
3240                                 If found Then Exit For
                            Next
3250                             If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
3260             data = Empty
        Next
    Next
3270     mapStatistics = Array(minimum, maximum, count, unmatched, decimals)
End Function
Private Function contrastColor(ByVal color As Long) As Long
3280     If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
3290         contrastColor = vbWhite
    Else
3300         contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, decimals As Long, numberFormat As String
3310     On Error GoTo failed
3320     location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
3330     kind = CStr(sh.Evaluate("WM_Kind"))
3340     Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
3350     Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
3360     Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
3370     bands = low.Rows.Count
3380     If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
3390     If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
3400     ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
3410     decimals = Application.Max(3, stats(4))
3420     If stats(2) > 0 Then
3430         For i = 1 To bands
3440             If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
3450             lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
3460             If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
3470             If kind <> "FCNTD" And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
3480             If kind = "FCNTD" Then
3490                 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
3500             If i > 1 Then
3510                 If lower(i) < upper(i - 1) Or (kind = "FCNTD" And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
3520         stats = mapStatistics(sh, lower, upper, kind)
3530         For i = 1 To bands
3540             decimals = neededDecimals(lower(i), decimals)
3550             decimals = neededDecimals(upper(i), decimals)
        Next
3560         For i = 1 To bands: values(i, 1) = lower(i): Next
3570         appliedLow.Value2 = values
3580         For i = 1 To bands: values(i, 1) = upper(i): Next
3590         appliedHigh.Value2 = values
    End If
3600     numberFormat = "0"
3610     If kind <> "FCNTD" Then
3620         If decimals > 12 Then
3630             numberFormat = "0.000000E+00"
        Else
3640             numberFormat = "0." & String$(decimals, "0")
        End If
    End If
3650     For i = 1 To bands
3660         low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3670         high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3680         low.Cells(i, 1).MergeArea.ShrinkToFit = True
3690         high.Cells(i, 1).MergeArea.ShrinkToFit = True
    Next
3700     For Each area In areas
3710         area.FormatConditions.Delete
3720         area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
3730         If kind = "VMIN" Then scaleCells area, True
3740         area.NumberFormat = numberFormat
3750         area.WrapText = False: area.ShrinkToFit = True
3760         If stats(2) > 0 Then
3770             address = area.Cells(1, 1).Address(False, False)
3780             For i = 1 To bands
3790                 color = labels.Cells(i, 1).Interior.Color
3800                 mode = "<"
3810                 If kind = "FCNTD" Or i = bands Then mode = "<="
3820                 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
3830                 Set condition = area.FormatConditions.Add(xlExpression, , formula)
3840                 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
3850                 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
3860                 condition.StopIfTrue = True: condition.SetLastPriority
3870                 labels.Cells(i, 1).Font.Color = contrastColor(color)
3880                 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
    Next
3890     mode = "[From, To); Color" & bands & " includes To."
3900     If kind = "FCNTD" Then mode = "Inclusive From and To (whole counts)."
3910     sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
3920     ApplyMapColorBands = stats(2)
3930     Exit Function
failed:
3940     captureError "ApplyMapColorBands", Erl
3950     Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
3960     If running Then Exit Sub
3970     resetError
3980     runStarted = (CDbl(Date) + Timer / 86400#)
3990     On Error GoTo failed
4000     Set sh = ActiveSheet
4010     count = ApplyMapColorBands(sh)
4020     Exit Sub
failed:
4030     captureError "ApplyMapColors", Erl
4040     detail = errorDetails(): logPath = saveErrorLog(detail)
4050     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double
    Dim button As Button, anchor As Range, panel As Range
4060     On Error GoTo panelFailed
4070     location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
4080     palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
4090     If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
4100     Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
4110     panel.Font.Name = "Calibri": panel.Font.Size = 10
4120     panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
4130     panel.ShrinkToFit = True
4140     sh.Cells(top, 1).Resize(1, 5).Merge
4150     sh.Cells(top, 1).Value2 = "Color ranges"
4160     headerBand sh.Cells(top, 1).Resize(1, 8)
4170     For i = 1 To mapBandCount + 1
4180         sh.Cells(top + i, 1).Resize(1, 2).Merge
4190         sh.Cells(top + i, 3).Resize(1, 2).Merge
4200         sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
4210     sh.Cells(top + 1, 1).Value2 = "Color"
4220     sh.Cells(top + 1, 3).Value2 = "From"
4230     sh.Cells(top + 1, 6).Value2 = "To"
4240     sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
4250     stats = mapStatistics(sh)
4260     If stats(2) > 0 Then
4270         step = (stats(1) - stats(0)) / mapBandCount
4280         If kind = "FCNTD" Then
4290             step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        ElseIf step = 0 Then
4300             step = Abs(stats(0)) / 100#
4310             If step = 0 Then step = 1#
        End If
    End If
4320     For i = 1 To mapBandCount
4330         row = top + 1 + i
4340         sh.Cells(row, 1).Value2 = "Color" & i
4350         sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
4360         sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
4370         sh.Cells(row, 5).Value2 = "~"
4380         If stats(2) > 0 Then
4390             sh.Cells(row, 3).Value2 = stats(0) + (i - 1) * step
4400             sh.Cells(row, 6).Value2 = stats(0) + i * step
4410             If kind = "FCNTD" Then sh.Cells(row, 6).Value2 = sh.Cells(row, 6).Value2 - 1
4420             If i = mapBandCount And kind <> "FCNTD" And stats(1) > stats(0) Then sh.Cells(row, 6).Value2 = stats(1)
        End If
4430         sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
4440         sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
4450         sh.Cells(row, 3).MergeArea.NumberFormat = "General"
4460         sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
4470     With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
4480         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
4490     sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
4500     sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
4510     nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
4520     nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
4530     nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
4540     nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
4550     nameMapRange sh, "WM_Panel", panel
4560     nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
4570     nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
4580     sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
4590     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
4600     Set anchor = sh.Cells(top, 6).Resize(1, 3)
4610     Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
4620     button.Caption = "Apply Colors"
4630     button.Font.Name = "Calibri": button.Font.Size = 10
4640     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
4650     button.Placement = xlMoveAndSize
4660     ApplyMapColorBands sh
4670     Exit Sub
panelFailed:
4680     captureError "createMapColorPanel", Erl
4690     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
4700     width = xmax - xmin + 1
4710     bandRows = Application.Max(1, 20000 \ (width + 1))
4720     ReDim data(1 To 1, 1 To width + 1)
4730     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
4740     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
4750     Erase data
4760     For yTop = ymax To ymin Step -bandRows
4770         used = Application.Min(bandRows, yTop - ymin + 1)
4780         ReDim data(1 To used, 1 To width + 1)
4790         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
4800         For Each key In chips.Keys
4810             chip = chips(key)
4820             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
4830                 measurement = key & "|" & series
4840                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
4850         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
4860         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
4870         Erase data
4880         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, ByVal nwt As Long, ByVal lot As String)
    Dim t As Variant, series As Variant, selected As Object, parts As Variant, a As Variant
    Dim w As Long, first As Long, count As Long, i As Long, j As Long, c As Long, total As Long, batchRows As Long
    Dim source As Worksheet, target As Worksheet, sh As Worksheet, data As Variant, row() As Variant, headings() As Variant
    Dim rows As RecordStore, hasValue As Boolean, baseName As String, precision As Long, fmt As String
4890     On Error GoTo failed
4900     For Each t In cfg.Keys
4910         Set selected = dict()
4920         For Each series In columns.Keys
4930             parts = Split(series, "|")
4940             If parts(1) = CStr(t) Then selected.Add CStr(series), selected.Count + 3 + nwt
        Next
4950         If selected.Count > 0 Then
4960             baseName = "List T" & t
4970             location = "Build " & baseName & " / LOT " & lot
4980             Set rows = New RecordStore
4990             ReDim headings(0 To 2 + nwt + selected.Count)
5000             headings(0) = "Wafer": headings(1) = "X": headings(2) = "Y"
5010             For i = 1 To nwt: headings(2 + i) = "WT" & i & " CAT": Next
5020             For Each series In selected.Keys
5030                 parts = Split(series, "|")
5040                 headings(selected(series)) = "WT" & parts(0) & " " & parts(2)
5050                 If Len(present(series)) Then headings(selected(series)) = headings(selected(series)) & " [" & present(series) & "]"
            Next
5060             rows.Add headings
5070             For w = 1 To 25
5080                 Set source = Nothing
5090                 On Error Resume Next
5100                 Set source = b.Worksheets("#" & Format$(w, "00"))
5110                 On Error GoTo failed
5120                 If Not source Is Nothing Then
5130                     total = source.Cells(source.Rows.Count, 1).End(xlUp).Row
5140                     batchRows = Application.Max(1, 20000 \ (2 + nwt + columns.Count))
                    For first = 5 To total Step batchRows
5150                         count = Application.Min(batchRows, total - first + 1)
5160                         data = source.Cells(first, 1).Resize(count, 2 + nwt + columns.Count).Value2
5170                         For i = 1 To count
5180                             ReDim row(0 To UBound(headings))
5190                             hasValue = False
5200                             row(0) = "#" & Format$(w, "00"): row(1) = data(i, 1): row(2) = data(i, 2)
5210                             For j = 1 To nwt: row(2 + j) = data(i, 2 + j): Next
5220                             For Each series In selected.Keys
5230                                 row(selected(series)) = data(i, columns(series))
5240                                 If Not IsEmpty(row(selected(series))) Then hasValue = True
                            Next
5250                             If hasValue Then rows.Add row
                        Next
5260                         data = Empty
                    Next
                End If
            Next
5270             Set target = sheet(b, baseName)
5280             writeRows target, rows, 1, UBound(headings) + 1
5290             rows.CloseStore
5300             For Each sh In b.Worksheets
5310                 If sh.Name = baseName Or Left$(sh.Name, Len(baseName) + 1) = baseName & " " Then
5320                     total = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
5330                     headerBand sh.Cells(1, 1).Resize(1, UBound(headings) + 1)
5340                     sh.Rows(1).RowHeight = 30
5350                     sh.UsedRange.Font.Name = "Calibri": sh.UsedRange.Font.Size = 10
5360                     sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
5370                     sh.UsedRange.ColumnWidth = 18: sh.Columns("A:C").ColumnWidth = 7
5380                     sh.Cells(1, 4).Resize(1, nwt).EntireColumn.ColumnWidth = 9
5390                     a = cfg(t)
5400                     If Len(a(1)) Then sh.Range("A1").AddComment "TNO " & t & ": " & a(1)
5410                     If total > 1 Then
5420                         For Each series In selected.Keys
5430                             c = selected(series) + 1: precision = 3
5440                             parts = Split(series, "|")
5450                             If parts(2) = "VMIN" Then scaleCells sh.Cells(2, c).Resize(total - 1), True
5460                             If parts(2) = "FCNTD" Then
5470                                 fmt = "0"
                            Else
5480                                 For first = 2 To total Step 1000
5490                                     count = Application.Min(1000, total - first + 1)
5500                                     data = sh.Cells(first, c).Resize(count).Value2
5510                                     For i = 1 To count
5520                                         If count = 1 Then a = data Else a = data(i, 1)
5530                                         If isNumericCell(a) Then precision = neededDecimals(CDbl(a), precision)
                                    Next
                                Next
5540                                 If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                            End If
5550                             sh.Cells(2, c).Resize(total - 1).NumberFormat = fmt
                        Next
                    End If
5560                     sh.UsedRange.ShrinkToFit = True
5570                     sh.Cells(1, 1).Resize(total, UBound(headings) + 1).AutoFilter
                End If
            Next
        End If
    Next
5580     Exit Sub
failed:
5590     captureError "createItemLists", Erl
5600     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
5610     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
5620     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
5630     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
5640     Set present = dict(): Set columns = dict()
5650     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
5660     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
5670     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
5680     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
5690     For i = 1 To files.Count
5700         f = files(i)
5710         If Left$(CStr(f(1)), 6) = lot Then
5720             phase = wt(files, i): phases.Add CStr(i), phase
5730             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
5740     records.ResetRead
5750     Do While records.ReadNext(r)
5760         If phases.Exists(CStr(r(0))) Then
5770             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
5780             location = "Validate " & f(0) & " line " & r(5)
5790             chip = f(2) & "|" & r(2) & "|" & r(3)
5800             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
5810             chips(chip) = Array(f(2), r(2), r(3))
5820             series = phase & "|" & r(1) & "|" & r(7)
5830             key = chip & "|" & series
5840             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
5850             present(series) = r(8)
5860             seen(r(0) & "|" & r(1)) = True: unit = r(8)
5870             If values.Exists(key) Then
5880                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
5890             values(key) = r(4)
5900             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
5910             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
5920             If r(2) < xmin Then xmin = r(2)
5930             If r(2) > xmax Then xmax = r(2)
5940             If r(3) < ymin Then ymin = r(3)
5950             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
5960     For Each k In chips.Keys
5970         shape(k) = chips(k)
    Next
5980     For Each id In phases.Keys
5990         f = files(CLng(id))
6000         If chipCounts(f(2)) > 0 Then
6010             For Each coordinate In f(5).Keys
6020                 xyParts = Split(coordinate, "|")
6030                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
6040     For Each k In shape.Keys
6050         geometry = shape(k)
6060         If geometry(1) < xmin Then xmin = geometry(1)
6070         If geometry(1) > xmax Then xmax = geometry(1)
6080         If geometry(2) < ymin Then ymin = geometry(2)
6090         If geometry(2) > ymax Then ymax = geometry(2)
    Next
6100     For Each id In phases.Keys
6110         For Each t In cfg.Keys
6120             If Not seen.Exists(id & "|" & t) Then
6130                 f = files(CLng(id))
6140                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
6150                 skipped = skipped + 1
            End If
        Next
    Next
6160     For phase = 1 To nwt
6170         For Each t In cfg.Keys
6180             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
6190                 key = phase & "|" & t & "|" & kind
6200                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
6210     If notes.Count > 1 Then
6220         Set warnings = sheet(b, "Import Warnings")
6230         writeRows warnings, notes, 1, 5
6240         headerBand warnings.Range("A1:E1")
6250         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
6260     width = xmax - xmin + 1: height = ymax - ymin + 1
6270     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
6280     For w = 1 To 25
6290         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
6300         count = chipCounts(w)
6310         For phase = 1 To nwt
6320             For Each id In phases.Keys
6330                 f = files(CLng(id))
6340                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
6350         If count = 0 Then GoTo nextWafer
6360         waferCount = waferCount + 1
6370         Set sh = sheet(b, "#" & Format$(w, "00"))
6380         sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
6390         headerBand sh.Cells(1, 1).MergeArea
6400         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
6410         sh.Range("A4:B4").Value2 = Array("X", "Y")
6420         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
6430         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
6440         For Each series In columns.Keys
6450             parts = Split(series, "|"): t = parts(1): kind = parts(2)
6460             a = cfg(t): col = columns(series): unit = present(series)
6470             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
6480             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
6490             sh.Cells(4, col).Value2 = CLng(t)
6500             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
6510             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
6520         For phase = 1 To nwt
6530             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
6540             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
6550         rr = 0
6560         For Each k In chips.Keys
6570             entry = chips(k)
6580             If entry(0) = w Then
6590                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
6600                 For Each id In phases.Keys
6610                     f = files(CLng(id))
6620                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
6630                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
6640                 For Each series In columns.Keys
6650                     key = k & "|" & series
6660                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
6670                 If rr = batchRows Then
6680                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
6690                     written = written + rr: rr = 0: Erase body
6700                     If written < count Then
6710                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
6720                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
6730         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
6740         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
6750         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
6760         sh.UsedRange.ColumnWidth = 14
6770         sh.Columns("A:B").ColumnWidth = 6
6780         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
nextWafer:
    Next
6790     createItemLists b, cfg, columns, present, nwt, lot
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
6800     For Each series In columns.Keys
6810             mapNumber = mapNumber + 1
6820             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
6830             Set mapWafers = dict()
6840             For Each k In chips.Keys
6850                 entry = chips(k)
6860                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
6870             mapCount = mapWafers.Count
6880             mapColumns = Application.Min(5, mapCount): slot = 0
6890             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
6900             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
6910             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
6920             Set mp = sheet(b, mapName)
6930             location = "Build map " & mp.Name & " / LOT " & lot
6940             mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
6950             headerBand mp.Range("A1").MergeArea
6960             mp.Rows(1).RowHeight = 26
6970             mp.Range("A1").Font.Size = 13
6980             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
6990             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
7000             For orderIndex = 1 To 25
7010                 w = order(orderIndex)
7020                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
7030                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

7040                 slot = slot + 1
7050                 mp.Cells(row, col).Resize(1, width + 1).Merge
7060                 headerBand mp.Cells(row, col).MergeArea
7070                 mp.Cells(row, col).MergeArea.Font.Size = 10
7080                 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
7090                 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
7100                 mp.Cells(row, col).MergeArea.ShrinkToFit = True
7110                 mp.Rows(row).RowHeight = 20
7120                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
7130                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
7140                     For Each k In shape.Keys
7150                         entry = shape(k)
7160                         If entry(0) = w Then
7170                             With mp.Cells(row + 2 + ymax - entry(2), col + 1 + entry(1) - xmin).Borders
7180                                 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
                            End With
                        End If
                    Next
7190                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
7200                 mp.Cells(row + 1, col).Resize(1, width + 1).ShrinkToFit = True
7210                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
7220                 mp.Cells(row + 1, col).Resize(height + 1, 1).ShrinkToFit = True
7230                 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
7240             With mp.UsedRange
7250                 .Font.Name = "Calibri"
7260                 .Columns.ColumnWidth = 6.5
            End With
7270             For i = 0 To mapColumns - 1
7280                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 3.5
            Next
7290             For i = 0 To (mapCount - 1) \ mapColumns
7300                 row = 2 + i * (height + 2)
7310                 mp.Rows(row + 1).RowHeight = 12
7320                 mp.Rows(row + 1).Font.Size = 8
7330                 mp.Rows(row + 2).Resize(height).RowHeight = 16
7340                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
7350             createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
7360             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
7370     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
7380     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
7390     audit.CloseStore
7400     Set audit = Nothing
7410     For Each sh In b.Worksheets
7420         sh.Rows(1).Font.Bold = True
    Next
7430     location = "Format source tables"
7440     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
7450     raw.Columns("A").ColumnWidth = 45
7460     raw.Columns("B:H").ColumnWidth = 14
7470     raw.Columns("I").ColumnWidth = 60
7480     raw.Columns("J").ColumnWidth = 16
7490     With info
7500         .Range("A1:E1").Merge
7510         .Range("A1").Value2 = "LOT ID / WT Information"
7520         headerBand .Range("A1:E1")
7530         .Range("A1").Font.Size = 16
7540         .Rows(1).RowHeight = 32
7550         .Range("A2:E2").Merge
7560         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
7570         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
7580         .Rows(2).RowHeight = 24
7590         headerBand .Range("A4:E4")
7600         .Columns("A:C").ColumnWidth = 14
7610         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
7620         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
7630         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
7640         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
7650         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
7660     headerBand ix.Range("A1:G1")
7670     headerBand raw.Range("A1:J1")
7680     info.Activate
7690     Exit Sub
reportFailed:
7700     captureError "report", Erl
7710     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
7720     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
7730     oldAlerts = Application.DisplayAlerts
7740     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
7750     resetError
7760     location = "Initialize import"
7770     running = True
7780     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
7790     Application.DisplayStatusBar = True
7800     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
7810     On Error GoTo bad
7820     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
7830     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
7840     progress 0, "Validating Config", True
7850     fileTotal = paths.Count: fileNumber = 0
7860     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
7870     For Each p In paths
7880         fileNumber = fileNumber + 1
7890         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
7900         readASC CStr(p), cfg, files, records, chunk
7910         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
7920     location = "Create output folder: " & parent
7930     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
7940     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
7950     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
7960     lotTotal = lots.Count: lotNumber = 0

7970     For Each lot In lots.Keys
7980         lotNumber = lotNumber + 1
7990         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
8000         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
8010         b.Styles("Normal").Font.Name = "Calibri"
8020         b.Styles("Normal").Font.Size = 11
8030         b.Styles("Normal").HorizontalAlignment = xlCenter
8040         b.Styles("Normal").VerticalAlignment = xlCenter
8050         report b, CStr(lot), cfg, files, records, skipped, order
8060         prefix = ""
8070         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
8080         If prefix <> "" Then
8090             For Each sh In b.Worksheets
8100                 sh.Name = prefix & sh.Name
            Next
8110             For Each sh In b.Worksheets
8120                 If logicalName(sh.Name) = "Raw Continuation" Then
8130                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8140                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
8150             Set sh = b.Worksheets(prefix & "Import Index")
8160             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8170                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
8180         If combined Is Nothing Then
8190             Set combined = b: Set b = Nothing
        Else
8200             location = "Copy LOT " & lot & " into combined report"
8210             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
8220             b.Close False: Set b = Nothing
        End If
    Next
8230     records.CloseStore
8240     Set records = Nothing
8250     SortMapSheets combined
8260     pcs = 0: maxWT = 0
8270     For Each sh In combined.Worksheets
8280         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
8290     For fileIndex = 1 To files.Count
8300         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
8310     f = files(1): safe = Left$(CStr(f(1)), 6)
8320     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
8330         safe = Replace(safe, ch, "_")
    Next
8340     wtLabel = "WT1"
8350     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
8360     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
8370     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
8380     progress 0.97, "Saving combined report", True
8390     location = "Save combined report: " & fs.BuildPath(stage, reportName)
8400     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
8410     FreezeReportPanes combined
8420     combined.Save
8430     reportNames.Add reportName
8440     combined.Close False: Set combined = Nothing
8450     location = "Publish report folder: " & dest
8460     fs.MoveFolder stage, dest: stage = ""
8470     If openReports Then
8480         For Each reportPath In reportNames
8490             progress 0.99, "Opening " & reportPath, True
8500             On Error Resume Next
8510             Err.Clear
8520             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
8530             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
8540             On Error GoTo bad
        Next
    End If
8550     progress 1, "Complete", True
8560     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
8570     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
8580     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
8590     running = False
8600     Application.ScreenUpdating = oldScreen
8610     Exit Function
bad:
8620     captureError "RunBatch", Erl
8630     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
8640     msg = msg & vbCrLf & "Error log: " & logPath
8650     lastFailure = msg
8660     On Error Resume Next
8670     records.CloseStore
8680     Set records = Nothing
8690     If Not b Is Nothing Then b.Close False
8700     If Not combined Is Nothing Then combined.Close False
8710     Application.DisplayAlerts = oldAlerts
8720     If Len(stage) Then
8730         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
8740     Application.ScreenUpdating = oldScreen
8750     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
8760     running = False
8770     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
8780     logicalName = name
8790     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
8800     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
8810     Set win = book.Windows(1)
8820     For Each sh In book.Worksheets
8830         freezeRows = 1: freezeColumns = 0
8840         If Left$(logicalName(sh.Name), 1) = "#" Then
8850             freezeRows = 4: freezeColumns = 2
8860             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
8870                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
8880                 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
8890             freezeRows = 1: freezeColumns = 3
        ElseIf logicalName(sh.Name) = "Import Info" Then
8900             freezeRows = 4
        End If
        ' Pane settings are optional display features.
8910         On Error Resume Next
8920         book.Activate
8930         sh.Activate
8940         Set win = Application.ActiveWindow
8950         win.View = xlNormalView
8960         win.WindowState = xlNormal
8970         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
8980         If win.FreezePanes Then win.FreezePanes = False
8990         win.SplitColumn = freezeColumns
9000         win.SplitRow = freezeRows
9010         win.FreezePanes = True
9020         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
9030             sh.UsedRange.Select
9040             win.Zoom = True
9050             If win.Zoom > 100 Then win.Zoom = 100
9060             sh.Range("A2").Select
9070             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
9080         On Error GoTo 0
    Next
9090     book.Worksheets(1).Activate
9100     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
9110     For Each sh In book.Worksheets
9120         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9130         If Not m Is Nothing Then
9140             position = maps.Count + 1
9150             For i = 1 To maps.Count
9160                 Set candidate = maps(i)
9170                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9180                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
9190                     position = i: Exit For
                End If
9200                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
9210                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
9220                         position = i: Exit For
                    End If
9230                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
9240                         position = i: Exit For
                    End If
                End If
            Next
9250             If position <= maps.Count Then
9260                 maps.Add sh, Before:=position
            Else
9270                 maps.Add sh
            End If
        End If
    Next
9280     For i = 1 To maps.Count
9290         Set sh = maps(i)
9300         For Each button In sh.Buttons
9310             If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
        Next
9320         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
9330     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
9340         For Each sh In book.Worksheets
9350             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
9360                 logs.Add sh
            End If
        Next
    Next
9370     For Each sh In logs
9380         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
9390     book.Worksheets(1).Activate
9400     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
9410     If running Then Exit Sub
9420     resetError
9430     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
9440     On Error GoTo bad
9450     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
9460     For Each book In Application.Workbooks
9470         eligible = False
9480         For Each sh In book.Worksheets
9490             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
9500         If eligible Then total = total + SortMapSheets(book)
    Next
9510     Application.ScreenUpdating = oldScreen
9520     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
9530     Exit Sub
bad:
9540     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
9550     Application.ScreenUpdating = oldScreen
9560     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
9570     On Error GoTo bad
9580     Set fd = Application.FileDialog(msoFileDialogFilePicker)
9590     fd.Title = "Select ASC files"
9600     fd.ButtonName = "Import"
9610     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
9620     If fd.Show <> -1 Then Exit Sub
9630     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
9640     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
9650     MsgBox RunBatch(paths, parent), vbInformation
9660     Exit Sub
bad:
9670     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
9680     On Error GoTo failed
9690     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
9700     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
9710     Exit Function
failed:
9720     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
