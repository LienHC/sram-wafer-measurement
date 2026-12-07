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
620     If label = "LOTID|LOT" Then
630         If InStr(1, s, "LOT", vbTextCompare) = 0 Then Exit Function
    Else
640         If InStr(1, s, label, vbTextCompare) = 0 Then Exit Function
    End If
650     Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
660     If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
670     If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
680     integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
690     Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
700     For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
710         location = "Config row " & r
720         If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
730             k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
740             u = UCase$(Trim$(sh.Cells(r, 2).Value2))
750             nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
760             If d.Exists(k) Then
770                 prior = d(k)
780                 If prior(1) = "" Then prior(1) = nm
790                 If u <> "" Then
800                     If prior(0) = "" Then
810                         prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
820                         prior(3) = r
                    End If
                End If
830                 d(k) = prior
            Else
840                 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
850     If d.Count = 0 Then fail "No configured TNO"
860     Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As RecordStore, ByVal chunk As Long)
    Dim ascStream As Object, fs As Object, buf As String, tail As String, p As Long, ln As Long
    Dim bytes As Double, consumed As Double
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
870     On Error GoTo bad
880     location = "Open " & path
890     Set fs = CreateObject("Scripting.FileSystemObject")
900     bytes = fs.GetFile(path).Size
910     Set ascStream = fs.OpenTextFile(path, 1, False, 0)
920     Do While Not ascStream.AtEndOfStream
930         buf = ascStream.Read(chunk): consumed = consumed + Len(buf): tail = tail & buf
940         progress 0.5 * ((fileNumber - 1) + Application.Min(1, consumed / Application.Max(1, bytes))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
950         p = InStr(tail, vbLf)
960         Do While p > 0
970             line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
980             ln = ln + 1
990             parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1000             p = InStr(tail, vbLf)
        Loop
    Loop
1010     If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1020     ascStream.Close: Set ascStream = Nothing
1030     If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
1040     Set m = match(st, "^[A-Za-z_-]*(\d+)$")
1050     If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
1060     rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1070     Exit Sub
bad:
1080     captureError "readASC", Erl
1090     On Error Resume Next
1100     If Not ascStream Is Nothing Then ascStream.Close
1110     On Error GoTo 0
1120     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As RecordStore, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
1130     On Error GoTo parseFailed
1140     sourceFile = path: sourceLine = ln: sourceRecord = s
1150     location = "Parse " & path & " line " & ln
    Dim original As String: original = s
1160     k = field(s, "LOTID|LOT")
1170     If k <> "" Then
1180         If lot <> "" And k <> lot Then fail "LOT changes within file"
1190         lot = k
    End If
1200     k = field(s, "WNO")
1210     If k <> "" Then
1220         k = integerKey(k)
1230         If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
1240         w = k
    End If
1250     k = field(s, "STEP")
1260     If k <> "" Then
1270         If st <> "" And st <> k Then fail "STEP changes within file"
1280         st = k
    End If
1290     If InStr(1, s, "TNO", vbTextCompare) > 0 Then
1300     Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
1310     If Not m Is Nothing Then
1320         t = integerKey(m.SubMatches(0)): x = "": y = ""
1330         s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
1340         fail "Malformed section TNO"
    End If
    End If
1350     sourceTNO = t
1360     If t = "1000" Then
1370         If field(s, "CATLST") <> "" Then
1380         k = field(s, "X"): If k <> "" Then x = k
1390         k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
1400         bits = field(s, "CATLST")
1410         If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
1420         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
1430         coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
1440         If category > 0 Then
1450             If categories.Exists(coord) Then
1460                 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
1470             categories(coord) = category
        End If
1480         Exit Sub
        End If
    End If
1490     If Not cfg.Exists(t) Then Exit Sub
1500     k = field(s, "TNO")
1510     If k <> "" Then
1520         If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
1530     k = field(s, "X"): If k <> "" Then x = k
1540     k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
1550     If labels Is Nothing Then
1560         Set labels = CreateObject("VBScript.RegExp")
1570         labels.Global = True: labels.IgnoreCase = True
1580         labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
1590     For Each hit In labels.Execute(s)
1600         tag = UCase$(hit.SubMatches(0))
1610         tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
1620         u = ""
1630         Select Case tag
        Case "CURRENT"
1640             Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
1650             a = cfg(t)
1660             If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
1670             Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
1680             If m Is Nothing Then
1690                 If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
1700                     fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
1710                 v = "-"
            Else
1720                 v = Val(m.SubMatches(0))
1730                 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
1740                 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
1750             Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
1760             If m Is Nothing Then
1770                 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
1780                 v = "-"
            Else
1790                 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
1800             Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
1810             u = "V"
1820             If m Is Nothing Then
1830                 If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
1840                 v = "-"
            Else
1850                 v = Val(m.SubMatches(0))
1860                 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
1870         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
1880         rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
1890     Exit Sub
parseFailed:
1900     captureError "parseLine", Erl
1910     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
1920     location = "Create sheet " & n
1930     Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As RecordStore, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, a As Variant, header As Variant, j As Long
    Dim used As Long, count As Long, processed As Long, destRow As Long, page As Long
    Dim text As String, part As Long, partCount As Long, overflow As New RecordStore, extra As Worksheet
    Dim baseName As String, recordTable As Boolean, rowLimit As Long
1940     On Error GoTo writeFailed
1950     baseName = sh.Name: recordTable = logicalName(baseName) = "Records"
1960     rowLimit = sh.Rows.Count: destRow = top: page = 1
1970     location = "Prepare " & baseName & " total rows=" & records.Count & " columns=" & width & " / sheet limit=" & rowLimit
1980     If records.Count = 0 Then Exit Sub
1990     If top < 1 Or top > rowLimit Or width < 1 Or width > sh.Columns.Count Then fail "Invalid output range: " & baseName
2000     If Not recordTable And Left$(logicalName(baseName), 6) <> "List T" And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
2010     header = records.Header
2020     records.ResetRead
2030     Do While records.ReadNext(a)
2040         If destRow > rowLimit Then
2050             page = page + 1
2060             Set sh = sheet(sh.Parent, baseName & " " & page)
2070             sh.Columns("I").NumberFormat = "@"
2080             sh.Range("A1").Resize(1, width).Value2 = header
2090             headerBand sh.Range("A1").Resize(1, width)
2100             sh.Columns("A").ColumnWidth = 45: sh.Columns("B:H").ColumnWidth = 14
2110             sh.Columns("I").ColumnWidth = 60: sh.Columns("J").ColumnWidth = 16
2120             destRow = 2
        End If
2130         If used = 0 Then
2140             count = Application.Min(batchSize, records.Count - processed, rowLimit - destRow + 1)
2150             ReDim data(1 To count, 1 To width)
2160             location = "Write " & sh.Name & " output rows " & destRow & "-" & destRow + count - 1 & " / total source rows=" & records.Count
        End If
2170         used = used + 1
2180         If recordTable And processed > 0 Then
2190             sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
2200             sourceRecord = CStr(a(8))
        End If
2210         For j = 1 To width
2220             data(used, j) = a(j - 1)
2230             If VarType(data(used, j)) = vbString Then
2240                 text = data(used, j)
2250                 If Len(text) > maxText Then
2260                     If Not recordTable Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Name & "!" & sh.Cells(destRow + used - 1, j).Address
2270                     data(used, j) = Left$(text, maxText)
2280                     partCount = (Len(text) - 1) \ maxText + 1
2290                     For part = 2 To partCount
2300                         overflow.Add Array(destRow + used - 1, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText), sh.Name)
                    Next
                End If
            End If
        Next
2310         processed = processed + 1
2320         If used = count Then
2330             sh.Cells(destRow, 1).Resize(used, width).Value2 = data
2340             destRow = destRow + used: used = 0: Erase data
2350             progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & processed & "/" & records.Count
        End If
    Loop
2360     If overflow.Count > 0 Then
2370         Set extra = sheet(sh.Parent, "Raw Continuation")
2380         extra.Columns("F:G").NumberFormat = "@"
2390         extra.Range("A1:G1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation", "Records sheet")
2400         writeRows extra, overflow, 2, 7
2410         headerBand extra.Range("A1:G1")
2420         extra.Columns("A:E").ColumnWidth = 20
2430         extra.Columns("F").ColumnWidth = 60
2440         extra.Columns("G").ColumnWidth = 20
    End If
2450     Exit Sub
writeFailed:
2460     captureError "writeRows", Erl
2470     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
2480     Set steps = dict()
2490     a = files(idx): wt = 1
2500     For i = 1 To files.Count
2510         b = files(i)
2520         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
2530     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
2540     For Each stepNumber In steps.Keys
2550         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

2560     If specials Then
2570         r.NumberFormat = "General"
2580         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
2590         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
2600         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
2610         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
2620     If mapScale Then
2630         Set sc = r.FormatConditions.AddColorScale(2)
2640         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
2650         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
2660         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
2670     displayValue = value
2680     If kind = "VMIN" And IsNumeric(value) Then
2690         If value = -99.99 Then displayValue = "-"
2700         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
2710     r.Interior.Color = RGB(23, 50, 77)
2720     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
2730     Set used = dict()
2740     For r = 1 To 25
2750         location = "Config row " & r + 4 & " / Map order"
2760         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
2770         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
2780         If text <> "" Then
2790             n = CLng(integerKey(text))
2800             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
2810             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
2820             used.Add CStr(n), r + 4
2830             count = count + 1: result(count) = n
        End If
    Next
2840     For r = 1 To 25
2850         If result(r) = 0 Then
2860             For n = 1 To 25
2870                 If Not used.Exists(CStr(n)) Then
2880                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
2890     waferOrder = result
End Function
Private Sub nameMapRange(sh As Worksheet, ByVal label As String, target As Range)
2900     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & label, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & target.Address
End Sub
Private Function mapDataRanges(sh As Worksheet) As Collection
    Dim result As New Collection, entry As Name, label As String
2910     For Each entry In sh.Names
2920         label = Mid$(entry.Name, InStrRev(entry.Name, "!") + 1)
2930         If label Like "WM_Data_*" Then result.Add entry.RefersToRange
    Next
2940     If result.Count = 0 Then fail "No map data ranges found. Import this report with the current tool."
2950     Set mapDataRanges = result
End Function
Private Function isNumericCell(ByVal value As Variant) As Boolean
2960     If IsError(value) Or IsEmpty(value) Then Exit Function
2970     If VarType(value) = vbString Or VarType(value) = vbBoolean Then Exit Function
2980     isNumericCell = IsNumeric(value)
End Function
Private Function neededDecimals(ByVal value As Double, ByVal current As Long) As Long
    Dim digits As Long, rounded As Double
2990     neededDecimals = current
3000     If value = 0 Or current > 12 Then Exit Function
3010     For digits = current To 12
3020         rounded = Round(value, digits)
3030         If rounded <> 0 Then
3040             If Abs(value - rounded) <= Abs(value) * 0.000000000001 Then
3050                 neededDecimals = digits
3060                 Exit Function
            End If
        End If
    Next
3070     neededDecimals = 13
End Function
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "") As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean
3080     Set areas = mapDataRanges(sh)
3090     For Each area In areas
3100         width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
3110         For first = 1 To area.Rows.Count Step stepRows
3120             rows = Application.Min(stepRows, area.Rows.Count - first + 1)
3130             data = area.Cells(first, 1).Resize(rows, width).Value2
3140             For i = 1 To rows
3150                 For j = 1 To width
3160                     If rows = 1 And width = 1 Then value = data Else value = data(i, j)
3170                     If isNumericCell(value) Then
3180                         If count = 0 Then minimum = value: maximum = value
3190                         If value < minimum Then minimum = value
3200                         If value > maximum Then maximum = value
3210                         count = count + 1
3220                         If Not IsMissing(lower) Then
3230                             found = False
3240                             For band = 1 To UBound(lower)
3250                                 If value >= lower(band) Then
3260                                     If (kind = "FCNTD" Or band = UBound(lower)) And value <= upper(band) Then found = True
3270                                     If kind <> "FCNTD" And band < UBound(lower) And value < upper(band) Then found = True
                                End If
3280                                 If found Then Exit For
                            Next
3290                             If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
3300             data = Empty
        Next
    Next
3310     mapStatistics = Array(minimum, maximum, count, unmatched)
End Function
Private Function contrastColor(ByVal color As Long) As Long
3320     If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
3330         contrastColor = vbWhite
    Else
3340         contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, numberFormat As String
3350     On Error GoTo failed
3360     location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
3370     kind = CStr(sh.Evaluate("WM_Kind"))
3380     Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
3390     Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
3400     Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
3410     bands = low.Rows.Count
3420     If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
3430     If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
3440     ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
3450     If stats(2) > 0 Then
3460         For i = 1 To bands
3470             If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
3480             lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
3490             If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
3500             If kind <> "FCNTD" And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
3510             If kind = "FCNTD" Then
3520                 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
3530             If i > 1 Then
3540                 If lower(i) < upper(i - 1) Or (kind = "FCNTD" And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
3550         stats = mapStatistics(sh, lower, upper, kind)
3560         For i = 1 To bands: values(i, 1) = lower(i): Next
3570         appliedLow.Value2 = values
3580         For i = 1 To bands: values(i, 1) = upper(i): Next
3590         appliedHigh.Value2 = values
    End If
3600     numberFormat = "0"
3610     If kind <> "FCNTD" Then numberFormat = "0.00"
3620     For i = 1 To bands
3630         low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3640         high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3650         tryShrinkToFit low.Cells(i, 1).MergeArea
3660         tryShrinkToFit high.Cells(i, 1).MergeArea
    Next
3670     For Each area In areas
3680         area.FormatConditions.Delete
3690         area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
3700         If kind = "VMIN" Then scaleCells area, True
3710         area.NumberFormat = numberFormat
3720         area.WrapText = False: tryShrinkToFit area
3730         If stats(2) > 0 Then
3740             address = area.Cells(1, 1).Address(False, False)
3750             For i = 1 To bands
3760                 color = labels.Cells(i, 1).Interior.Color
3770                 mode = "<"
3780                 If kind = "FCNTD" Or i = bands Then mode = "<="
3790                 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
3800                 Set condition = area.FormatConditions.Add(xlExpression, , formula)
3810                 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
3820                 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
3830                 condition.StopIfTrue = True: condition.SetLastPriority
3840                 labels.Cells(i, 1).Font.Color = contrastColor(color)
3850                 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
    Next
3860     mode = "[From, To); Color" & bands & " includes To."
3870     If kind = "FCNTD" Then mode = "Inclusive From and To (whole counts)."
3880     sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
3890     ApplyMapColorBands = stats(2)
3900     Exit Function
failed:
3910     captureError "ApplyMapColorBands", Erl
3920     Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
3930     If running Then Exit Sub
3940     resetError
3950     runStarted = (CDbl(Date) + Timer / 86400#)
3960     On Error GoTo failed
3970     Set sh = ActiveSheet
3980     count = ApplyMapColorBands(sh)
3990     Exit Sub
failed:
4000     captureError "ApplyMapColors", Erl
4010     detail = errorDetails(): logPath = saveErrorLog(detail)
4020     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double
    Dim button As Button, anchor As Range, panel As Range
4030     On Error GoTo panelFailed
4040     location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
4050     palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
4060     If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
4070     Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
4080     panel.Font.Name = "Calibri": panel.Font.Size = 10
4090     panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
4100     tryShrinkToFit panel
4110     sh.Cells(top, 1).Resize(1, 5).Merge
4120     sh.Cells(top, 1).Value2 = "Color ranges"
4130     headerBand sh.Cells(top, 1).Resize(1, 8)
4140     For i = 1 To mapBandCount + 1
4150         sh.Cells(top + i, 1).Resize(1, 2).Merge
4160         sh.Cells(top + i, 3).Resize(1, 2).Merge
4170         sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
4180     sh.Cells(top + 1, 1).Value2 = "Color"
4190     sh.Cells(top + 1, 3).Value2 = "From"
4200     sh.Cells(top + 1, 6).Value2 = "To"
4210     sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
4220     stats = mapStatistics(sh)
4230     If stats(2) > 0 Then
4240         step = (stats(1) - stats(0)) / mapBandCount
4250         If kind = "FCNTD" Then
4260             step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        ElseIf step = 0 Then
4270             step = Abs(stats(0)) / 100#
4280             If step = 0 Then step = 1#
        End If
    End If
4290     For i = 1 To mapBandCount
4300         row = top + 1 + i
4310         sh.Cells(row, 1).Value2 = "Color" & i
4320         sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
4330         sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
4340         sh.Cells(row, 5).Value2 = "~"
4350         If stats(2) > 0 Then
4360             sh.Cells(row, 3).Value2 = stats(0) + (i - 1) * step
4370             sh.Cells(row, 6).Value2 = stats(0) + i * step
4380             If kind = "FCNTD" Then sh.Cells(row, 6).Value2 = sh.Cells(row, 6).Value2 - 1
4390             If i = mapBandCount And kind <> "FCNTD" And stats(1) > stats(0) Then sh.Cells(row, 6).Value2 = stats(1)
        End If
4400         sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
4410         sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
4420         sh.Cells(row, 3).MergeArea.NumberFormat = "General"
4430         sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
4440     With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
4450         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
4460     sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
4470     sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
4480     nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
4490     nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
4500     nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
4510     nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
4520     nameMapRange sh, "WM_Panel", panel
4530     nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
4540     nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
4550     sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
4560     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
4570     mapSolidBorders panel
4580     Set anchor = sh.Cells(top, 6).Resize(1, 3)
4590     Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
4600     button.Caption = "Apply Colors"
4610     button.Font.Name = "Calibri": button.Font.Size = 10
4620     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
4630     button.Placement = xlMoveAndSize
4640     ApplyMapColorBands sh
4650     Exit Sub
panelFailed:
4660     captureError "createMapColorPanel", Erl
4670     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
4680     width = xmax - xmin + 1
4690     bandRows = Application.Max(1, 20000 \ (width + 1))
4700     ReDim data(1 To 1, 1 To width + 1)
4710     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
4720     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
4730     Erase data
4740     For yTop = ymax To ymin Step -bandRows
4750         used = Application.Min(bandRows, yTop - ymin + 1)
4760         ReDim data(1 To used, 1 To width + 1)
4770         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
4780         For Each key In chips.Keys
4790             chip = chips(key)
4800             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
4810                 measurement = key & "|" & series
4820                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
4830         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
4840         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
4850         Erase data
4860         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, ByVal nwt As Long, ByVal lot As String)
    Dim t As Variant, series As Variant, selected As Object, parts As Variant, a As Variant
    Dim w As Long, first As Long, count As Long, i As Long, j As Long, c As Long, total As Long, batchRows As Long
    Dim source As Worksheet, target As Worksheet, sh As Worksheet, data As Variant, row() As Variant, headings() As Variant
    Dim rows As RecordStore, hasValue As Boolean, baseName As String, precision As Long, fmt As String
4870     On Error GoTo failed
4880     For Each t In cfg.Keys
4890         Set selected = dict()
4900         For Each series In columns.Keys
4910             parts = Split(series, "|")
4920             If parts(1) = CStr(t) Then selected.Add CStr(series), selected.Count + 3 + nwt
        Next
4930         If selected.Count > 0 Then
4940             baseName = "List T" & t
4950             location = "Build " & baseName & " / LOT " & lot
4960             Set rows = New RecordStore
4970             ReDim headings(0 To 2 + nwt + selected.Count)
4980             headings(0) = "Wafer": headings(1) = "X": headings(2) = "Y"
4990             For i = 1 To nwt: headings(2 + i) = "WT" & i & " CAT": Next
5000             For Each series In selected.Keys
5010                 parts = Split(series, "|")
5020                 headings(selected(series)) = "WT" & parts(0) & " " & parts(2)
5030                 If Len(present(series)) Then headings(selected(series)) = headings(selected(series)) & " [" & present(series) & "]"
            Next
5040             rows.Add headings
5050             For w = 1 To 25
5060                 Set source = Nothing
5070                 On Error Resume Next
5080                 Set source = b.Worksheets("#" & Format$(w, "00"))
5090                 On Error GoTo failed
5100                 If Not source Is Nothing Then
5110                     total = source.Cells(source.Rows.Count, 1).End(xlUp).Row
5120                     batchRows = Application.Max(1, 20000 \ (2 + nwt + columns.Count))
5130                     For first = 5 To total Step batchRows
5140                         count = Application.Min(batchRows, total - first + 1)
5150                         data = source.Cells(first, 1).Resize(count, 2 + nwt + columns.Count).Value2
5160                         For i = 1 To count
5170                             ReDim row(0 To UBound(headings))
5180                             hasValue = False
5190                             row(0) = "#" & Format$(w, "00"): row(1) = data(i, 1): row(2) = data(i, 2)
5200                             For j = 1 To nwt: row(2 + j) = data(i, 2 + j): Next
5210                             For Each series In selected.Keys
5220                                 row(selected(series)) = data(i, columns(series))
5230                                 If Not IsEmpty(row(selected(series))) Then hasValue = True
                            Next
5240                             If hasValue Then rows.Add row
                        Next
5250                         data = Empty
                    Next
                End If
            Next
5260             Set target = sheet(b, baseName)
5270             writeRows target, rows, 1, UBound(headings) + 1
5280             rows.CloseStore
5290             For Each sh In b.Worksheets
5300                 If sh.Name = baseName Or Left$(sh.Name, Len(baseName) + 1) = baseName & " " Then
5310                     total = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
5320                     headerBand sh.Cells(1, 1).Resize(1, UBound(headings) + 1)
5330                     sh.Rows(1).RowHeight = 30
5340                     sh.UsedRange.Font.Name = "Calibri": sh.UsedRange.Font.Size = 10
5350                     sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
5360                     sh.UsedRange.ColumnWidth = 18: sh.Columns("A:C").ColumnWidth = 7
5370                     sh.Cells(1, 4).Resize(1, nwt).EntireColumn.ColumnWidth = 9
5380                     a = cfg(t)
5390                     If Len(a(1)) Then sh.Range("A1").AddComment "TNO " & t & ": " & a(1)
5400                     If total > 1 Then
5410                         For Each series In selected.Keys
5420                             c = selected(series) + 1: precision = 3
5430                             parts = Split(series, "|")
5440                             If parts(2) = "VMIN" Then scaleCells sh.Cells(2, c).Resize(total - 1), True
5450                             If parts(2) = "FCNTD" Then
5460                                 fmt = "0"
                            Else
5470                                 For first = 2 To total Step 1000
5480                                     count = Application.Min(1000, total - first + 1)
5490                                     data = sh.Cells(first, c).Resize(count).Value2
5500                                     For i = 1 To count
5510                                         If count = 1 Then a = data Else a = data(i, 1)
5520                                         If isNumericCell(a) Then precision = neededDecimals(CDbl(a), precision)
                                    Next
                                Next
5530                                 If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                            End If
5540                             sh.Cells(2, c).Resize(total - 1).NumberFormat = fmt
                        Next
                    End If
5550                     tryShrinkToFit sh.UsedRange
5560                     sh.Cells(1, 1).Resize(total, UBound(headings) + 1).AutoFilter
                End If
            Next
        End If
    Next
5570     Exit Sub
failed:
5580     captureError "createItemLists", Erl
5590     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function mapBorderSpans(shape As Object, ByVal xmin As Long, ByVal xmax As Long) As Object
    Dim result As Object, byRow As Object, entry As Variant, key As Variant, parts As Variant
    Dim occupied As Object, spans As Collection, x As Long, first As Long, rowKey As String
5600     Set result = dict(): Set byRow = dict()
5610     For Each key In shape.Keys
5620         entry = shape(key): rowKey = CStr(entry(0)) & "|" & CStr(entry(2))
5630         If Not byRow.Exists(rowKey) Then
5640             Set occupied = dict(): byRow.Add rowKey, occupied
        End If
5650         byRow(rowKey)(CStr(entry(1))) = True
    Next
5660     For Each key In byRow.Keys
5670         parts = Split(key, "|")
5680         If Not result.Exists(parts(0)) Then
5690             Set spans = New Collection: result.Add parts(0), spans
        End If
5700         Set occupied = byRow(key): Set spans = result(parts(0))
5710         x = xmin
5720         Do While x <= xmax
5730             If occupied.Exists(CStr(x)) Then
5740                 first = x
5750                 Do
5760                     x = x + 1
5770                     If x > xmax Then Exit Do
5780                     If Not occupied.Exists(CStr(x)) Then Exit Do
                Loop
5790                 spans.Add Array(CLng(parts(1)), first, x - first)
            Else
5800                 x = x + 1
            End If
        Loop
    Next
5810     Set mapBorderSpans = result
End Function
Private Sub tryShrinkToFit(target As Range)
    ' Optional display formatting must never prevent valid data output.
    ' Do not set this property across mixed merged cells: Excel may merge them.
    Dim merged As Variant, displayRange As Range
5820     On Error Resume Next
5830     merged = target.MergeCells
5840     If Err.Number <> 0 Then GoTo done
5850     If IsNull(merged) Then GoTo done
5860     Set displayRange = target
5870     If merged Then
5880         Set displayRange = target.Cells(1, 1).MergeArea
5890         If target.CountLarge > 1 Then
5900             If displayRange.Address <> target.Address Then GoTo done
        End If
    End If
5910     displayRange.ShrinkToFit = True
done:
5920     Err.Clear
5930     On Error GoTo 0
End Sub
Private Sub mapSolidBorders(target As Range)
5940     With target.Borders
5950         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
End Sub
Private Sub applyMapBorders(sh As Worksheet, spans As Collection, ByVal top As Long, ByVal left As Long, ByVal xmin As Long, ByVal ymax As Long)
    Dim span As Variant, block As Range, batch As Range, count As Long
5960     For Each span In spans
5970         Set block = sh.Cells(top + 2 + ymax - span(0), left + 1 + span(1) - xmin).Resize(1, span(2))
5980         If batch Is Nothing Then Set batch = block Else Set batch = Application.Union(batch, block)
5990         count = count + 1
6000         If count = 64 Then
6010             With batch.Borders
6020                 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
            End With
6030             Set batch = Nothing: count = 0
        End If
    Next
6040     If Not batch Is Nothing Then
6050         With batch.Borders
6060             .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
        End With
    End If
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
6070     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
6080     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
6090     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
6100     Set present = dict(): Set columns = dict()
6110     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
6120     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
6130     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
6140     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
6150     For i = 1 To files.Count
6160         f = files(i)
6170         If Left$(CStr(f(1)), 6) = lot Then
6180             phase = wt(files, i): phases.Add CStr(i), phase
6190             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
6200     records.ResetRead
6210     Do While records.ReadNext(r)
6220         If phases.Exists(CStr(r(0))) Then
6230             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
6240             location = "Validate " & f(0) & " line " & r(5)
6250             chip = f(2) & "|" & r(2) & "|" & r(3)
6260             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
6270             chips(chip) = Array(f(2), r(2), r(3))
6280             series = phase & "|" & r(1) & "|" & r(7)
6290             key = chip & "|" & series
6300             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
6310             present(series) = r(8)
6320             seen(r(0) & "|" & r(1)) = True: unit = r(8)
6330             If values.Exists(key) Then
6340                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
6350             values(key) = r(4)
6360             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
6370             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
6380             If r(2) < xmin Then xmin = r(2)
6390             If r(2) > xmax Then xmax = r(2)
6400             If r(3) < ymin Then ymin = r(3)
6410             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
6420     For Each k In chips.Keys
6430         shape(k) = chips(k)
    Next
6440     For Each id In phases.Keys
6450         f = files(CLng(id))
6460         If chipCounts(f(2)) > 0 Then
6470             For Each coordinate In f(5).Keys
6480                 xyParts = Split(coordinate, "|")
6490                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
6500     For Each k In shape.Keys
6510         geometry = shape(k)
6520         If geometry(1) < xmin Then xmin = geometry(1)
6530         If geometry(1) > xmax Then xmax = geometry(1)
6540         If geometry(2) < ymin Then ymin = geometry(2)
6550         If geometry(2) > ymax Then ymax = geometry(2)
    Next
6560     For Each id In phases.Keys
6570         For Each t In cfg.Keys
6580             If Not seen.Exists(id & "|" & t) Then
6590                 f = files(CLng(id))
6600                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
6610                 skipped = skipped + 1
            End If
        Next
    Next
6620     For phase = 1 To nwt
6630         For Each t In cfg.Keys
6640             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
6650                 key = phase & "|" & t & "|" & kind
6660                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
6670     If notes.Count > 1 Then
6680         Set warnings = sheet(b, "Import Warnings")
6690         writeRows warnings, notes, 1, 5
6700         headerBand warnings.Range("A1:E1")
6710         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
6720     width = xmax - xmin + 1: height = ymax - ymin + 1
6730     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
6740     For w = 1 To 25
6750         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
6760         count = chipCounts(w)
6770         For phase = 1 To nwt
6780             For Each id In phases.Keys
6790                 f = files(CLng(id))
6800                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
6810         If count = 0 Then GoTo nextWafer
6820         waferCount = waferCount + 1
6830         Set sh = sheet(b, "#" & Format$(w, "00"))
6840         sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
6850         headerBand sh.Cells(1, 1).MergeArea
6860         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
6870         sh.Range("A4:B4").Value2 = Array("X", "Y")
6880         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
6890         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
6900         For Each series In columns.Keys
6910             parts = Split(series, "|"): t = parts(1): kind = parts(2)
6920             a = cfg(t): col = columns(series): unit = present(series)
6930             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
6940             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
6950             sh.Cells(4, col).Value2 = CLng(t)
6960             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
6970             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
6980         For phase = 1 To nwt
6990             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
7000             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
7010         rr = 0
7020         For Each k In chips.Keys
7030             entry = chips(k)
7040             If entry(0) = w Then
7050                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
7060                 For Each id In phases.Keys
7070                     f = files(CLng(id))
7080                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
7090                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
7100                 For Each series In columns.Keys
7110                     key = k & "|" & series
7120                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
7130                 If rr = batchRows Then
7140                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
7150                     written = written + rr: rr = 0: Erase body
7160                     If written < count Then
7170                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
7180                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
7190         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
7200         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
7210         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
7220         sh.UsedRange.ColumnWidth = 14
7230         sh.Columns("A:B").ColumnWidth = 6
7240         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
nextWafer:
    Next
7250     createItemLists b, cfg, columns, present, nwt, lot
    Dim borderSpans As Object: Set borderSpans = mapBorderSpans(shape, xmin, xmax)
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
7260     For Each series In columns.Keys
7270             mapNumber = mapNumber + 1
7280             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
7290             Set mapWafers = dict()
7300             For Each k In chips.Keys
7310                 entry = chips(k)
7320                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
7330             mapCount = mapWafers.Count
7340             mapColumns = Application.Min(5, mapCount): slot = 0
7350             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
7360             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
7370             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
7380             Set mp = sheet(b, mapName)
7390             location = "Build map " & mp.Name & " / LOT " & lot
7400             mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
7410             headerBand mp.Range("A1").MergeArea
7420             mp.Rows(1).RowHeight = 30
7430             mp.Range("A1").Font.Size = 26
7440     tryShrinkToFit mp.Range("A1")
7450     mapSolidBorders mp.Range("A1").MergeArea
7460             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
7470             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
7480             For orderIndex = 1 To 25
7490                 w = order(orderIndex)
7500                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
7510                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

7520                 slot = slot + 1
7530                 mp.Cells(row, col).Resize(1, width + 1).Merge
7540                 headerBand mp.Cells(row, col).MergeArea
7550                 mp.Cells(row, col).MergeArea.Font.Size = 26
7560                 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
7570                 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
7580                 tryShrinkToFit mp.Cells(row, col).MergeArea
7590                 mp.Rows(row).RowHeight = 30
7600                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
7610                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
7620                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
7630                 tryShrinkToFit mp.Cells(row + 1, col).Resize(1, width + 1)
7640                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
7650                 tryShrinkToFit mp.Cells(row + 1, col).Resize(height + 1, 1)
7660     mapSolidBorders mp.Cells(row, col).MergeArea
7670     mapSolidBorders mp.Cells(row + 1, col).Resize(1, width + 1)
7680     mapSolidBorders mp.Cells(row + 1, col).Resize(height + 1, 1)
7690     applyMapBorders mp, borderSpans(CStr(w)), row, col, xmin, ymax
7700                 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
7710             With mp.UsedRange
7720                 .Font.Name = "Calibri"
7730                 .Columns.ColumnWidth = 3.63
            End With
7740             For i = 0 To mapColumns - 1
7750                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 2.75
            Next
7760             For i = 0 To (mapCount - 1) \ mapColumns
7770                 row = 2 + i * (height + 2)
7780                 mp.Rows(row + 1).RowHeight = 15
7790                 mp.Rows(row + 1).Font.Size = 11
7800                 mp.Rows(row + 2).Resize(height).RowHeight = 16
7810                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
7820     For i = 0 To mapCount - 1
7830         row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
7840         mp.Cells(row + 2, col).Resize(height).Font.Size = 11
    Next
7850             createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
7860             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
7870     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
7880     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
7890     audit.CloseStore
7900     Set audit = Nothing
7910     For Each sh In b.Worksheets
7920         sh.Rows(1).Font.Bold = True
    Next
7930     location = "Format source tables"
7940     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
7950     raw.Columns("A").ColumnWidth = 45
7960     raw.Columns("B:H").ColumnWidth = 14
7970     raw.Columns("I").ColumnWidth = 60
7980     raw.Columns("J").ColumnWidth = 16
7990     With info
8000         .Range("A1:E1").Merge
8010         .Range("A1").Value2 = "LOT ID / WT Information"
8020         headerBand .Range("A1:E1")
8030         .Range("A1").Font.Size = 16
8040         .Rows(1).RowHeight = 32
8050         .Range("A2:E2").Merge
8060         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
8070         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
8080         .Rows(2).RowHeight = 24
8090         headerBand .Range("A4:E4")
8100         .Columns("A:C").ColumnWidth = 14
8110         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
8120         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
8130         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
8140         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
8150         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
8160     headerBand ix.Range("A1:G1")
8170     headerBand raw.Range("A1:J1")
8180     info.Activate
8190     Exit Sub
reportFailed:
8200     captureError "report", Erl
8210     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
8220     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
8230     oldAlerts = Application.DisplayAlerts
8240     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
8250     resetError
8260     location = "Initialize import"
8270     running = True
8280     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
8290     Application.DisplayStatusBar = True
8300     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
8310     On Error GoTo bad
8320     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
8330     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
8340     progress 0, "Validating Config", True
8350     fileTotal = paths.Count: fileNumber = 0
8360     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
8370     For Each p In paths
8380         fileNumber = fileNumber + 1
8390         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
8400         readASC CStr(p), cfg, files, records, chunk
8410         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
8420     location = "Create output folder: " & parent
8430     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
8440     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
8450     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
8460     lotTotal = lots.Count: lotNumber = 0

8470     For Each lot In lots.Keys
8480         lotNumber = lotNumber + 1
8490         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
8500         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
8510         b.Styles("Normal").Font.Name = "Calibri"
8520         b.Styles("Normal").Font.Size = 11
8530         b.Styles("Normal").HorizontalAlignment = xlCenter
8540         b.Styles("Normal").VerticalAlignment = xlCenter
8550         report b, CStr(lot), cfg, files, records, skipped, order
8560         prefix = ""
8570         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
8580         If prefix <> "" Then
8590             For Each sh In b.Worksheets
8600                 sh.Name = prefix & sh.Name
            Next
8610             For Each sh In b.Worksheets
8620                 If logicalName(sh.Name) = "Raw Continuation" Then
8630                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8640                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
8650             Set sh = b.Worksheets(prefix & "Import Index")
8660             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8670                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
8680         If combined Is Nothing Then
8690             Set combined = b: Set b = Nothing
        Else
8700             location = "Copy LOT " & lot & " into combined report"
8710             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
8720             b.Close False: Set b = Nothing
        End If
    Next
8730     records.CloseStore
8740     Set records = Nothing
8750     SortMapSheets combined
8760     pcs = 0: maxWT = 0
8770     For Each sh In combined.Worksheets
8780         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
8790     For fileIndex = 1 To files.Count
8800         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
8810     f = files(1): safe = Left$(CStr(f(1)), 6)
8820     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
8830         safe = Replace(safe, ch, "_")
    Next
8840     wtLabel = "WT1"
8850     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
8860     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
8870     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
8880     progress 0.97, "Saving combined report", True
8890     location = "Save combined report: " & fs.BuildPath(stage, reportName)
8900     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
8910     FreezeReportPanes combined
8920     combined.Save
8930     reportNames.Add reportName
8940     combined.Close False: Set combined = Nothing
8950     location = "Publish report folder: " & dest
8960     fs.MoveFolder stage, dest: stage = ""
8970     If openReports Then
8980         For Each reportPath In reportNames
8990             progress 0.99, "Opening " & reportPath, True
9000             On Error Resume Next
9010             Err.Clear
9020             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
9030             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
9040             On Error GoTo bad
        Next
    End If
9050     progress 1, "Complete", True
9060     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
9070     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
9080     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9090     running = False
9100     Application.ScreenUpdating = oldScreen
9110     Exit Function
bad:
9120     captureError "RunBatch", Erl
9130     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
9140     msg = msg & vbCrLf & "Error log: " & logPath
9150     lastFailure = msg
9160     On Error Resume Next
9170     records.CloseStore
9180     Set records = Nothing
9190     If Not b Is Nothing Then b.Close False
9200     If Not combined Is Nothing Then combined.Close False
9210     Application.DisplayAlerts = oldAlerts
9220     If Len(stage) Then
9230         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
9240     Application.ScreenUpdating = oldScreen
9250     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9260     running = False
9270     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
9280     logicalName = name
9290     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
9300     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
9310     Set win = book.Windows(1)
9320     For Each sh In book.Worksheets
9330         freezeRows = 1: freezeColumns = 0
9340         If Left$(logicalName(sh.Name), 1) = "#" Then
9350             freezeRows = 4: freezeColumns = 2
9360             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
9370                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
9380                 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
9390             freezeRows = 1: freezeColumns = 3
        ElseIf logicalName(sh.Name) = "Import Info" Then
9400             freezeRows = 4
        End If
        ' Pane settings are optional display features.
9410         On Error Resume Next
9420         book.Activate
9430         sh.Activate
9440         Set win = Application.ActiveWindow
9450         win.View = xlNormalView
9460         win.WindowState = xlNormal
9470         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
9480         If win.FreezePanes Then win.FreezePanes = False
9490         win.SplitColumn = freezeColumns
9500         win.SplitRow = freezeRows
9510         win.FreezePanes = True
9520         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
9530             win.Zoom = 70
9540             sh.Range("A2").Select
9550             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
9560         On Error GoTo 0
    Next
9570     book.Worksheets(1).Activate
9580     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
9590     For Each sh In book.Worksheets
9600         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9610         If Not m Is Nothing Then
9620             position = maps.Count + 1
9630             For i = 1 To maps.Count
9640                 Set candidate = maps(i)
9650                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9660                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
9670                     position = i: Exit For
                End If
9680                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
9690                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
9700                         position = i: Exit For
                    End If
9710                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
9720                         position = i: Exit For
                    End If
                End If
            Next
9730             If position <= maps.Count Then
9740                 maps.Add sh, Before:=position
            Else
9750                 maps.Add sh
            End If
        End If
    Next
9760     For i = 1 To maps.Count
9770         Set sh = maps(i)
9780         For Each button In sh.Buttons
9790             If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
        Next
9800         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
9810     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
9820         For Each sh In book.Worksheets
9830             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
9840                 logs.Add sh
            End If
        Next
    Next
9850     For Each sh In logs
9860         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
9870     book.Worksheets(1).Activate
9880     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
9890     If running Then Exit Sub
9900     resetError
9910     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
9920     On Error GoTo bad
9930     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
9940     For Each book In Application.Workbooks
9950         eligible = False
9960         For Each sh In book.Worksheets
9970             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
9980         If eligible Then total = total + SortMapSheets(book)
    Next
9990     Application.ScreenUpdating = oldScreen
10000     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
10010     Exit Sub
bad:
10020     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
10030     Application.ScreenUpdating = oldScreen
10040     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
10050     On Error GoTo bad
10060     Set fd = Application.FileDialog(msoFileDialogFilePicker)
10070     fd.Title = "Select ASC files"
10080     fd.ButtonName = "Import"
10090     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
10100     If fd.Show <> -1 Then Exit Sub
10110     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
10120     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
10130     MsgBox RunBatch(paths, parent), vbInformation
10140     Exit Sub
bad:
10150     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
10160     On Error GoTo failed
10170     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
10180     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
10190     Exit Function
failed:
10200     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
