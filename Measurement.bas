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
Private Function errorDetails() As String
160     errorDetails = "Error code: " & errorCode & " (0x" & Hex$(errorCode) & ")" & vbCrLf & _
        "Procedure: " & errorProcedure & " / VBA line: " & errorLine & vbCrLf & _
        "Stage: " & location & vbCrLf & "Source: " & errorSource & vbCrLf & _
        "Description: " & errorDescription & vbCrLf & "ASC: " & sourceFile & vbCrLf & _
        "ASC line: " & sourceLine & " / TNO: " & sourceTNO & vbCrLf & _
        "Elapsed: " & elapsedText() & vbCrLf & "Raw record: " & Left$(sourceRecord, 1000)
End Function
Private Function saveErrorLog(ByVal detail As String) As String
    Dim log As Worksheet, row As Long, textPath As String, handle As Integer
170     On Error Resume Next
180     Set log = ThisWorkbook.Worksheets("Error Log")
190     If log Is Nothing Then
200         Set log = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
210         log.Name = "Error Log"
220         log.Range("A1:J1").Value2 = Array("Time", "Code", "Procedure", "VBA line", "Stage", "Source ASC", "ASC line", "TNO", "Description", "Raw record")
230         headerBand log.Range("A1:J1")
240         log.Columns("A:J").ColumnWidth = 22
250         log.Columns("E:F").ColumnWidth = 45
260         log.Columns("I:J").ColumnWidth = 60
    End If
270     row = log.Cells(log.Rows.Count, 1).End(xlUp).Row + 1
280     log.Cells(row, 1).Resize(1, 10).NumberFormat = "@"
290     log.Cells(row, 1).Resize(1, 10).Value2 = Array(Format$(Now, "yyyy-mm-dd hh:nn:ss"), errorCode, errorProcedure, errorLine, location, sourceFile, sourceLine, sourceTNO, errorDescription, Left$(sourceRecord, 30000))
300     log.Rows(row).WrapText = True
310     textPath = Environ$("TEMP") & "\SRAM_Wafer_Measurement_Error.log"
320     handle = FreeFile
330     Err.Clear
340     Open textPath For Append As #handle
350     If Err.Number = 0 Then
360         Print #handle, Format$(Now, "yyyy-mm-dd hh:nn:ss")
370         Print #handle, detail
380         Print #handle, String$(60, "-")
390         Close #handle
400         saveErrorLog = textPath
    Else
410         saveErrorLog = "See Error Log in the tool workbook"
    End If
420     On Error GoTo 0
End Function
Private Function elapsedText() As String
    Dim seconds As Long
430     seconds = CLng(((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#)
440     elapsedText = Format$(seconds \ 3600, "00") & ":" & Format$((seconds \ 60) Mod 60, "00") & ":" & Format$(seconds Mod 60, "00")
End Function
Private Sub progress(ByVal fraction As Double, ByVal stageName As String, Optional ByVal force As Boolean = False)
450     If Not running Then Exit Sub
460     If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
470     lastProgress = (CDbl(Date) + Timer / 86400#)
    Dim filled As Long
480     filled = Int(fraction * 20)
490     Application.StatusBar = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
500     DoEvents
End Sub
Private Function dict() As Object
510     Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
520     Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
530     If cache Is Nothing Then Set cache = dict()
540     If Not cache.Exists(pattern) Then
550         Set rx = CreateObject("VBScript.RegExp")
560         rx.pattern = pattern: rx.IgnoreCase = True
570         cache.Add pattern, rx
    End If
580     Set hits = cache(pattern).Execute(s)
590     If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
600     Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
610     If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
620     If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
630     integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
640     Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
650     For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
660         location = "Config row " & r
670         If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
680             k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
690             u = UCase$(Trim$(sh.Cells(r, 2).Value2))
700             nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
710             If d.Exists(k) Then
720                 prior = d(k)
730                 If prior(1) = "" Then prior(1) = nm
740                 If u <> "" Then
750                     If prior(0) = "" Then
760                         prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
770                         prior(3) = r
                    End If
                End If
780                 d(k) = prior
            Else
790                 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
800     If d.Count = 0 Then fail "No configured TNO"
810     Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As Collection, ByVal chunk As Long)
    Dim f As Integer, buf As String, tail As String, n As Long, p As Long, ln As Long
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
820     On Error GoTo bad
830     location = "Open " & path: f = FreeFile: Open path For Binary Access Read As #f
840     Do While Loc(f) < LOF(f)
850         n = LOF(f) - Loc(f): If n > chunk Then n = chunk
860         buf = Space$(n): Get #f, , buf: tail = tail & buf
870         progress 0.5 * ((fileNumber - 1) + Loc(f) / Application.Max(1, LOF(f))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
880         p = InStr(tail, vbLf)
890         Do While p > 0
900             line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
910             ln = ln + 1
920             parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
930             p = InStr(tail, vbLf)
        Loop
    Loop
940     If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
950     Close #f: f = 0
960     If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
970     Set m = match(st, "^[A-Za-z_-]*(\d+)$")
980     If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
990     rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1000     Exit Sub
bad:
1010     captureError "readASC", Erl
1020     On Error Resume Next
1030     If f Then Close #f
1040     On Error GoTo 0
1050     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As Collection, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
1060     On Error GoTo parseFailed
1070     sourceFile = path: sourceLine = ln: sourceRecord = s
1080     location = "Parse " & path & " line " & ln
    Dim original As String: original = s
1090     k = field(s, "LOTID|LOT")
1100     If k <> "" Then
1110         If lot <> "" And k <> lot Then fail "LOT changes within file"
1120         lot = k
    End If
1130     k = field(s, "WNO")
1140     If k <> "" Then
1150         k = integerKey(k)
1160         If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
1170         w = k
    End If
1180     k = field(s, "STEP")
1190     If k <> "" Then
1200         If st <> "" And st <> k Then fail "STEP changes within file"
1210         st = k
    End If
1220     Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
1230     If Not m Is Nothing Then
1240         t = integerKey(m.SubMatches(0)): x = "": y = ""
1250         s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
1260         fail "Malformed section TNO"
    End If
1270     sourceTNO = t
1280     If t = "1000" And field(s, "CATLST") <> "" Then
1290         k = field(s, "X"): If k <> "" Then x = k
1300         k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
1310         bits = field(s, "CATLST")
1320         If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
1330         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
1340         coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
1350         If category > 0 Then
1360             If categories.Exists(coord) Then
1370                 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
1380             categories(coord) = category
        End If
1390         Exit Sub
    End If
1400     If Not cfg.Exists(t) Then Exit Sub
1410     k = field(s, "TNO")
1420     If k <> "" Then
1430         If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
1440     k = field(s, "X"): If k <> "" Then x = k
1450     k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
1460     If labels Is Nothing Then
1470         Set labels = CreateObject("VBScript.RegExp")
1480         labels.Global = True: labels.IgnoreCase = True
1490         labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
1500     For Each hit In labels.Execute(s)
1510         tag = UCase$(hit.SubMatches(0))
1520         tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
1530         u = ""
1540         Select Case tag
        Case "CURRENT"
1550             Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
1560             a = cfg(t)
1570             If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
1580             Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
1590             If m Is Nothing Then
1600                 If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
1610                     fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
1620                 v = "-"
            Else
1630                 v = Val(m.SubMatches(0))
1640                 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
1650                 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
1660             Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
1670             If m Is Nothing Then
1680                 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
1690                 v = "-"
            Else
1700                 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
1710             Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
1720             u = "V"
1730             If m Is Nothing Then
1740                 If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
1750                 v = "-"
            Else
1760                 v = Val(m.SubMatches(0))
1770                 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
1780         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
1790         rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
1800     Exit Sub
parseFailed:
1810     captureError "parseLine", Erl
1820     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
1830     location = "Create sheet " & n
1840     Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As Collection, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, i As Long, j As Long, a As Variant, first As Long, count As Long
    Dim text As String, part As Long, partCount As Long, overflow As New Collection, extra As Worksheet
1850     On Error GoTo writeFailed
1860     If records.Count = 0 Then Exit Sub
1870     If top < 1 Or width < 1 Or top + CDbl(records.Count) - 1 > sh.Rows.Count Or width > sh.Columns.Count Then
1880         fail "Output range exceeds Excel limits: " & sh.Name
    End If
1890     For first = 1 To records.Count Step batchSize
1900         count = Application.Min(batchSize, records.Count - first + 1)
1910         ReDim data(1 To count, 1 To width)
1920         location = "Write " & sh.Name & " output rows " & top + first - 1 & "-" & top + first + count - 2 & " / total " & records.Count
1930         For i = 1 To count
1940             a = records(first + i - 1)
1950             If logicalName(sh.Name) = "Records" And first + i - 1 > 1 Then
1960                 sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
1970                 sourceRecord = CStr(a(8))
            End If
1980             For j = 1 To width
1990                 data(i, j) = a(j - 1)
2000                 If VarType(data(i, j)) = vbString Then
2010                     text = data(i, j)
2020                     If Len(text) > maxText Then
2030                         If logicalName(sh.Name) <> "Records" Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Cells(top + first + i - 2, j).Address
2040                         data(i, j) = Left$(text, maxText)
2050                         partCount = (Len(text) - 1) \ maxText + 1
2060                         For part = 2 To partCount
2070                             overflow.Add Array(top + first + i - 2, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText))
                        Next
                    End If
                End If
            Next
        Next
2080         sh.Cells(top + first - 1, 1).Resize(count, width).Value2 = data
2090         Erase data
2100         progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & first + count - 1 & "/" & records.Count
    Next
2110     If overflow.Count > 0 Then
2120         Set extra = sheet(sh.Parent, "Raw Continuation")
2130         extra.Columns("F").NumberFormat = "@"
2140         extra.Range("A1:F1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation")
2150         writeRows extra, overflow, 2, 6
2160         headerBand extra.Range("A1:F1")
2170         extra.Columns("A:E").ColumnWidth = 20
2180         extra.Columns("F").ColumnWidth = 60
    End If
2190     Exit Sub
writeFailed:
2200     captureError "writeRows", Erl
2210     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
2220     Set steps = dict()
2230     a = files(idx): wt = 1
2240     For i = 1 To files.Count
2250         b = files(i)
2260         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
2270     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
2280     For Each stepNumber In steps.Keys
2290         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

2300     If specials Then
2310         r.NumberFormat = "General"
2320         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
2330         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
2340         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
2350         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
2360     If mapScale Then
2370         Set sc = r.FormatConditions.AddColorScale(2)
2380         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
2390         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
2400         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
2410     displayValue = value
2420     If kind = "VMIN" And IsNumeric(value) Then
2430         If value = -99.99 Then displayValue = "-"
2440         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
2450     r.Interior.Color = RGB(23, 50, 77)
2460     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
2470     Set used = dict()
2480     For r = 1 To 25
2490         location = "Config row " & r + 4 & " / Map order"
2500         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
2510         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
2520         If text <> "" Then
2530             n = CLng(integerKey(text))
2540             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
2550             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
2560             used.Add CStr(n), r + 4
2570             count = count + 1: result(count) = n
        End If
    Next
2580     For r = 1 To 25
2590         If result(r) = 0 Then
2600             For n = 1 To 25
2610                 If Not used.Exists(CStr(n)) Then
2620                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
2630     waferOrder = result
End Function
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As Collection, ByRef skipped As Long, ByVal order As Variant)
2640     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New Collection, metadata As New Collection, indices As New Collection
    Dim values As Object, chips As Object, seen As Object, phases As Object
2650     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict()
2660     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New Collection, warnings As Worksheet
2670     Set present = dict(): Set columns = dict()
2680     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
2690     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
2700     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
2710     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
2720     For i = 1 To files.Count
2730         f = files(i)
2740         If Left$(CStr(f(1)), 6) = lot Then
2750             phase = wt(files, i): phases.Add CStr(i), phase
2760             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
2770     For Each r In records
2780         If phases.Exists(CStr(r(0))) Then
2790             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
2800             location = "Validate " & f(0) & " line " & r(5)
2810             chip = f(2) & "|" & r(2) & "|" & r(3)
2820             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
2830             chips(chip) = Array(f(2), r(2), r(3))
2840             series = phase & "|" & r(1) & "|" & r(7)
2850             key = chip & "|" & series
2860             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
2870             present(series) = r(8)
2880             seen(r(0) & "|" & r(1)) = True: unit = r(8)
2890             If values.Exists(key) Then
2900                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
2910             values(key) = r(4)
2920             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
2930             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
2940             If r(2) < xmin Then xmin = r(2)
2950             If r(2) > xmax Then xmax = r(2)
2960             If r(3) < ymin Then ymin = r(3)
2970             If r(3) > ymax Then ymax = r(3)
        End If
    Next
    Dim id As Variant, k As Variant
2980     For Each id In phases.Keys
2990         For Each t In cfg.Keys
3000             If Not seen.Exists(id & "|" & t) Then
3010                 f = files(CLng(id))
3020                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
3030                 skipped = skipped + 1
            End If
        Next
    Next
3040     For phase = 1 To nwt
3050         For Each t In cfg.Keys
3060             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
3070                 key = phase & "|" & t & "|" & kind
3080                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
3090     If notes.Count > 1 Then
3100         Set warnings = sheet(b, "Import Warnings")
3110         writeRows warnings, notes, 1, 5
3120         headerBand warnings.Range("A1:E1")
3130         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long
3140     width = xmax - xmin + 1: height = ymax - ymin + 1
3150     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
3160     For w = 1 To 25
3170         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
3180         count = chipCounts(w)
3190         For phase = 1 To nwt
3200             For Each id In phases.Keys
3210                 f = files(CLng(id))
3220                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
3230         If count = 0 Then GoTo nextWafer
3240         waferCount = waferCount + 1
3250         Set sh = sheet(b, "#" & Format$(w, "00"))
3260         sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
3270         headerBand sh.Cells(1, 1).MergeArea
3280         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
3290         sh.Range("A4:B4").Value2 = Array("X", "Y")
3300         If count Then ReDim body(1 To count, 1 To 2 + columns.Count + nwt)
3310         For Each series In columns.Keys
3320             parts = Split(series, "|"): t = parts(1): kind = parts(2)
3330             a = cfg(t): col = columns(series): unit = present(series)
3340             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
3350             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
3360             sh.Cells(4, col).Value2 = CLng(t)
3370             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
3380             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
3390         For phase = 1 To nwt
3400             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
3410             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
3420         rr = 0
3430         For Each k In chips.Keys
3440             entry = chips(k)
3450             If entry(0) = w Then
3460                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
3470                 For Each id In phases.Keys
3480                     f = files(CLng(id))
3490                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
3500                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
3510                 For Each series In columns.Keys
3520                     key = k & "|" & series
3530                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
            End If
        Next
3540         If count Then sh.Cells(5, 1).Resize(count, UBound(body, 2)).Value2 = body
3550         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
3560         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
3570         sh.Cells(3, 1).Resize(1, UBound(body, 2)).Interior.Color = RGB(221, 235, 247)
3580         sh.UsedRange.ColumnWidth = 14
nextWafer:
    Next
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
3590     For Each series In columns.Keys
3600             mapNumber = mapNumber + 1
3610             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
3620             Set mapWafers = dict()
3630             For Each k In chips.Keys
3640                 entry = chips(k)
3650                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
3660             mapCount = mapWafers.Count
3670             mapColumns = Application.Min(5, mapCount): slot = 0
3680             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
3690             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
3700             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
3710             Set mp = sheet(b, mapName)
3720             location = "Build map " & mp.Name & " / LOT " & lot
3730             mp.Cells(1, 1).Resize(1, mapColumns * (width + 1)).Merge
3740             headerBand mp.Range("A1").MergeArea
3750             mp.Rows(1).RowHeight = 32
3760             mp.Range("A1").Font.Size = 16
3770             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
3780             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
3790             For orderIndex = 1 To 25
3800                 w = order(orderIndex)
3810                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
3820                 row = 4 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

3830                 slot = slot + 1
3840                 mp.Cells(row, col).Resize(1, width + 1).Merge
3850                 headerBand mp.Cells(row, col).MergeArea
3860                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
3870                 ReDim body(1 To height + 1, 1 To width + 1)
3880                 For i = 1 To width: body(1, i + 1) = xmin + i - 1: Next
3890                 For i = 1 To height: body(i + 1, 1) = ymax - i + 1: Next
3900                 For Each k In chips.Keys
3910                     entry = chips(k)
3920                     If entry(0) = w Then
3930                         key = k & "|" & series
3940                         If values.Exists(key) Then body(ymax - entry(2) + 2, entry(1) - xmin + 2) = displayValue(values(key), kind)
                    End If
                Next
3950                 mp.Cells(row + 1, col).Resize(height + 1, width + 1).Value2 = body

3960                     For Each k In chips.Keys
3970                         entry = chips(k)
3980                         If entry(0) = w And values.Exists(k & "|" & series) Then
3990                             With mp.Cells(row + 2 + ymax - entry(2), col + 1 + entry(1) - xmin).Borders
4000                                 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
                            End With
                        End If
                    Next
4010                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(221, 235, 247)
4020                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(221, 235, 247)
4030                 scaleCells mp.Cells(row + 2, col + 1).Resize(height, width), kind = "VMIN", kind = "CURRENT"
nextMapWafer:
            Next
4040             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
4050     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
4060     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
4070     For Each sh In b.Worksheets
4080         sh.Rows(1).Font.Bold = True
    Next
4090     location = "Format source tables"
4100     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
4110     raw.Columns("A").ColumnWidth = 45
4120     raw.Columns("B:H").ColumnWidth = 14
4130     raw.Columns("I").ColumnWidth = 60
4140     raw.Columns("J").ColumnWidth = 16
4150     With info
4160         .Range("A1:E1").Merge
4170         .Range("A1").Value2 = "LOT ID / WT Information"
4180         headerBand .Range("A1:E1")
4190         .Range("A1").Font.Size = 16
4200         .Rows(1).RowHeight = 32
4210         .Range("A2:E2").Merge
4220         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
4230         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
4240         .Rows(2).RowHeight = 24
4250         headerBand .Range("A4:E4")
4260         .Columns("A:C").ColumnWidth = 14
4270         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
4280         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
4290         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
4300         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
4310         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
4320     headerBand ix.Range("A1:G1")
4330     headerBand raw.Range("A1:J1")
4340     info.Activate
4350     Exit Sub
reportFailed:
4360     captureError "report", Erl
4370     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
4380     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New Collection, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
4390     oldAlerts = Application.DisplayAlerts
4400     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
4410     resetError
4420     location = "Initialize import"
4430     running = True
4440     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
4450     Application.DisplayStatusBar = True
4460     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
4470     On Error GoTo bad
4480     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
4490     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
4500     progress 0, "Validating Config", True
4510     fileTotal = paths.Count: fileNumber = 0
4520     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
4530     For Each p In paths
4540         fileNumber = fileNumber + 1
4550         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
4560         readASC CStr(p), cfg, files, records, chunk
4570         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
4580     location = "Create output folder: " & parent
4590     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
4600     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
4610     lotTotal = lots.Count: lotNumber = 0
4620     Set combined = Workbooks.Add(xlWBATWorksheet)
4630     combined.Worksheets(1).Name = "Building"
4640     For Each lot In lots.Keys
4650         lotNumber = lotNumber + 1
4660         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
4670         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
4680         b.Styles("Normal").Font.Name = "Calibri"
4690         b.Styles("Normal").Font.Size = 11
4700         b.Styles("Normal").HorizontalAlignment = xlCenter
4710         b.Styles("Normal").VerticalAlignment = xlCenter
4720         report b, CStr(lot), cfg, files, records, skipped, order
4730         prefix = ""
4740         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
4750         If prefix <> "" Then
4760             For Each sh In b.Worksheets
4770                 sh.Name = prefix & sh.Name
            Next
4780             Set sh = b.Worksheets(prefix & "Import Index")
4790             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
4800                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
4810         location = "Copy LOT " & lot & " into combined report"
4820         b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
4830         b.Close False: Set b = Nothing
    Next
4840     oldAlerts = Application.DisplayAlerts
4850     Application.DisplayAlerts = False
4860     combined.Worksheets("Building").Delete
4870     Application.DisplayAlerts = oldAlerts
4880     SortMapSheets combined
4890     pcs = 0: maxWT = 0
4900     For Each sh In combined.Worksheets
4910         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
4920     For fileIndex = 1 To files.Count
4930         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
4940     f = files(1): safe = Left$(CStr(f(1)), 6)
4950     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
4960         safe = Replace(safe, ch, "_")
    Next
4970     wtLabel = "WT1"
4980     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
4990     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
5000     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
5010     progress 0.97, "Saving combined report", True
5020     location = "Save combined report: " & fs.BuildPath(stage, reportName)
5030     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
5040     FreezeReportPanes combined
5050     combined.Save
5060     reportNames.Add reportName
5070     combined.Close False: Set combined = Nothing
5080     location = "Publish report folder: " & dest
5090     fs.MoveFolder stage, dest: stage = ""
5100     If openReports Then
5110         For Each reportPath In reportNames
5120             progress 0.99, "Opening " & reportPath, True
5130             On Error Resume Next
5140             Err.Clear
5150             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
5160             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
5170             On Error GoTo bad
        Next
    End If
5180     progress 1, "Complete", True
5190     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
5200     RunBatch = "1 report / " & files.Count & " files / " & records.Count & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
5210     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
5220     running = False
5230     Application.ScreenUpdating = oldScreen
5240     Exit Function
bad:
5250     captureError "RunBatch", Erl
5260     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
5270     msg = msg & vbCrLf & "Error log: " & logPath
5280     lastFailure = msg
5290     On Error Resume Next
5300     If Not b Is Nothing Then b.Close False
5310     If Not combined Is Nothing Then combined.Close False
5320     Application.DisplayAlerts = oldAlerts
5330     If Len(stage) Then
5340         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
5350     Application.ScreenUpdating = oldScreen
5360     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
5370     running = False
5380     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
5390     logicalName = name
5400     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
5410     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
5420     Set win = book.Windows(1)
5430     For Each sh In book.Worksheets
5440         freezeRows = 1: freezeColumns = 0
5450         If Left$(logicalName(sh.Name), 1) = "#" Then
5460             freezeRows = 4: freezeColumns = 2
5470             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
5480                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
5490                 freezeColumns = c
            Next
        ElseIf logicalName(sh.Name) = "Import Info" Then
5500             freezeRows = 4
        End If
        ' Pane settings are optional display features.
5510         On Error Resume Next
5520         book.Activate
5530         sh.Activate
5540         Set win = Application.ActiveWindow
5550         win.View = xlNormalView
5560         win.WindowState = xlNormal
5570         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
5580         If win.FreezePanes Then win.FreezePanes = False
5590         win.SplitColumn = freezeColumns
5600         win.SplitRow = freezeRows
5610         win.FreezePanes = True
5620         On Error GoTo 0
    Next
5630     book.Worksheets(1).Activate
5640     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet
    Dim m As Object, other As Object, i As Long, position As Long
5650     For Each sh In book.Worksheets
5660         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
5670         If Not m Is Nothing Then
5680             position = maps.Count + 1
5690             For i = 1 To maps.Count
5700                 Set candidate = maps(i)
5710                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
5720                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
5730                     position = i: Exit For
                End If
5740                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
5750                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
5760                         position = i: Exit For
                    End If
5770                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
5780                         position = i: Exit For
                    End If
                End If
            Next
5790             If position <= maps.Count Then
5800                 maps.Add sh, Before:=position
            Else
5810                 maps.Add sh
            End If
        End If
    Next
5820     For i = 1 To maps.Count
5830         Set sh = maps(i)
5840         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
5850     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
5860         For Each sh In book.Worksheets
5870             If logicalName(sh.Name) = logName Then
5880                 logs.Add sh
            End If
        Next
    Next
5890     For Each sh In logs
5900         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
5910     book.Worksheets(1).Activate
5920     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
5930     If running Then Exit Sub
5940     resetError
5950     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
5960     On Error GoTo bad
5970     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
5980     For Each book In Application.Workbooks
5990         eligible = False
6000         For Each sh In book.Worksheets
6010             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
6020         If eligible Then total = total + SortMapSheets(book)
    Next
6030     Application.ScreenUpdating = oldScreen
6040     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
6050     Exit Sub
bad:
6060     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
6070     Application.ScreenUpdating = oldScreen
6080     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
6090     On Error GoTo bad
6100     Set fd = Application.FileDialog(msoFileDialogFilePicker)
6110     fd.Title = "Select ASC files"
6120     fd.ButtonName = "Import"
6130     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
6140     If fd.Show <> -1 Then Exit Sub
6150     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
6160     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
6170     MsgBox RunBatch(paths, parent), vbInformation
6180     Exit Sub
bad:
6190     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
6200     On Error GoTo failed
6210     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
6220     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
6230     Exit Function
failed:
6240     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
