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
    Dim data() As Variant, i As Long, j As Long, a As Variant
1850     If records.Count = 0 Then Exit Sub
1860     ReDim data(1 To records.Count, 1 To width)
1870     For i = 1 To records.Count
1880         a = records(i)
1890         For j = 1 To width
1900             data(i, j) = a(j - 1)
        Next
    Next
1910     location = "Write " & sh.Name & " rows=" & records.Count & " columns=" & width
1920     sh.Cells(top, 1).Resize(records.Count, width).Value2 = data
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
1930     Set steps = dict()
1940     a = files(idx): wt = 1
1950     For i = 1 To files.Count
1960         b = files(i)
1970         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
1980     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
1990     For Each stepNumber In steps.Keys
2000         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

2010     If specials Then
2020         r.NumberFormat = "General"
2030         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
2040         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
2050         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
2060         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
2070     If mapScale Then
2080         Set sc = r.FormatConditions.AddColorScale(2)
2090         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
2100         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
2110         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
2120     displayValue = value
2130     If kind = "VMIN" And IsNumeric(value) Then
2140         If value = -99.99 Then displayValue = "-"
2150         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
2160     r.Interior.Color = RGB(23, 50, 77)
2170     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
2180     Set used = dict()
2190     For r = 1 To 25
2200         location = "Config row " & r + 4 & " / Map order"
2210         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
2220         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
2230         If text <> "" Then
2240             n = CLng(integerKey(text))
2250             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
2260             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
2270             used.Add CStr(n), r + 4
2280             count = count + 1: result(count) = n
        End If
    Next
2290     For r = 1 To 25
2300         If result(r) = 0 Then
2310             For n = 1 To 25
2320                 If Not used.Exists(CStr(n)) Then
2330                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
2340     waferOrder = result
End Function
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As Collection, ByRef skipped As Long, ByVal order As Variant)
2350     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New Collection, metadata As New Collection, indices As New Collection
    Dim values As Object, chips As Object, seen As Object, phases As Object
2360     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict()
2370     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New Collection, warnings As Worksheet
2380     Set present = dict(): Set columns = dict()
2390     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
2400     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
2410     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
2420     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
2430     For i = 1 To files.Count
2440         f = files(i)
2450         If Left$(CStr(f(1)), 6) = lot Then
2460             phase = wt(files, i): phases.Add CStr(i), phase
2470             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
2480     For Each r In records
2490         If phases.Exists(CStr(r(0))) Then
2500             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
2510             location = "Validate " & f(0) & " line " & r(5)
2520             chip = f(2) & "|" & r(2) & "|" & r(3)
2530             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
2540             chips(chip) = Array(f(2), r(2), r(3))
2550             series = phase & "|" & r(1) & "|" & r(7)
2560             key = chip & "|" & series
2570             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
2580             present(series) = r(8)
2590             seen(r(0) & "|" & r(1)) = True: unit = r(8)
2600             If values.Exists(key) Then
2610                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
2620             values(key) = r(4)
2630             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
2640             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
2650             If r(2) < xmin Then xmin = r(2)
2660             If r(2) > xmax Then xmax = r(2)
2670             If r(3) < ymin Then ymin = r(3)
2680             If r(3) > ymax Then ymax = r(3)
        End If
    Next
    Dim id As Variant, k As Variant
2690     For Each id In phases.Keys
2700         For Each t In cfg.Keys
2710             If Not seen.Exists(id & "|" & t) Then
2720                 f = files(CLng(id))
2730                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
2740                 skipped = skipped + 1
            End If
        Next
    Next
2750     For phase = 1 To nwt
2760         For Each t In cfg.Keys
2770             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
2780                 key = phase & "|" & t & "|" & kind
2790                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
2800     If notes.Count > 1 Then
2810         Set warnings = sheet(b, "Import Warnings")
2820         writeRows warnings, notes, 1, 5
2830         headerBand warnings.Range("A1:E1")
2840         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long
2850     width = xmax - xmin + 1: height = ymax - ymin + 1
2860     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
2870     For w = 1 To 25
2880         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
2890         count = chipCounts(w)
2900         For phase = 1 To nwt
2910             For Each id In phases.Keys
2920                 f = files(CLng(id))
2930                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
2940         If count = 0 Then GoTo nextWafer
2950         waferCount = waferCount + 1
2960         Set sh = sheet(b, "#" & Format$(w, "00"))
2970         sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
2980         headerBand sh.Cells(1, 1).MergeArea
2990         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
3000         sh.Range("A4:B4").Value2 = Array("X", "Y")
3010         If count Then ReDim body(1 To count, 1 To 2 + columns.Count + nwt)
3020         For Each series In columns.Keys
3030             parts = Split(series, "|"): t = parts(1): kind = parts(2)
3040             a = cfg(t): col = columns(series): unit = present(series)
3050             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
3060             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
3070             sh.Cells(4, col).Value2 = CLng(t)
3080             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
3090             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
3100         For phase = 1 To nwt
3110             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
3120             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
3130         rr = 0
3140         For Each k In chips.Keys
3150             entry = chips(k)
3160             If entry(0) = w Then
3170                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
3180                 For Each id In phases.Keys
3190                     f = files(CLng(id))
3200                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
3210                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
3220                 For Each series In columns.Keys
3230                     key = k & "|" & series
3240                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
            End If
        Next
3250         If count Then sh.Cells(5, 1).Resize(count, UBound(body, 2)).Value2 = body
3260         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
3270         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
3280         sh.Cells(3, 1).Resize(1, UBound(body, 2)).Interior.Color = RGB(221, 235, 247)
3290         sh.UsedRange.ColumnWidth = 14
nextWafer:
    Next
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
3300     For Each series In columns.Keys
3310             mapNumber = mapNumber + 1
3320             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
3330             Set mapWafers = dict()
3340             For Each k In chips.Keys
3350                 entry = chips(k)
3360                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
3370             mapCount = mapWafers.Count
3380             mapColumns = Application.Min(5, mapCount): slot = 0
3390             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
3400             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
3410             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
3420             Set mp = sheet(b, mapName)
3430             location = "Build map " & mp.Name & " / LOT " & lot
3440             mp.Cells(1, 1).Resize(1, mapColumns * (width + 1)).Merge
3450             headerBand mp.Range("A1").MergeArea
3460             mp.Rows(1).RowHeight = 32
3470             mp.Range("A1").Font.Size = 16
3480             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
3490             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
3500             For orderIndex = 1 To 25
3510                 w = order(orderIndex)
3520                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
3530                 row = 4 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

3540                 slot = slot + 1
3550                 mp.Cells(row, col).Resize(1, width + 1).Merge
3560                 headerBand mp.Cells(row, col).MergeArea
3570                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
3580                 ReDim body(1 To height + 1, 1 To width + 1)
3590                 For i = 1 To width: body(1, i + 1) = xmin + i - 1: Next
3600                 For i = 1 To height: body(i + 1, 1) = ymax - i + 1: Next
3610                 For Each k In chips.Keys
3620                     entry = chips(k)
3630                     If entry(0) = w Then
3640                         key = k & "|" & series
3650                         If values.Exists(key) Then body(ymax - entry(2) + 2, entry(1) - xmin + 2) = displayValue(values(key), kind)
                    End If
                Next
3660                 mp.Cells(row + 1, col).Resize(height + 1, width + 1).Value2 = body

3670                     For Each k In chips.Keys
3680                         entry = chips(k)
3690                         If entry(0) = w And values.Exists(k & "|" & series) Then
3700                             With mp.Cells(row + 2 + ymax - entry(2), col + 1 + entry(1) - xmin).Borders
3710                                 .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
                            End With
                        End If
                    Next
3720                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(221, 235, 247)
3730                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(221, 235, 247)
3740                 scaleCells mp.Cells(row + 2, col + 1).Resize(height, width), kind = "VMIN", kind = "CURRENT"
nextMapWafer:
            Next
3750             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
3760     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
3770     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
3780     For Each sh In b.Worksheets
3790         sh.Rows(1).Font.Bold = True
    Next
3800     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit: raw.Columns("A:J").AutoFit
3810     With info
3820         .Range("A1:E1").Merge
3830         .Range("A1").Value2 = "LOT ID / WT Information"
3840         headerBand .Range("A1:E1")
3850         .Range("A1").Font.Size = 16
3860         .Rows(1).RowHeight = 32
3870         .Range("A2:E2").Merge
3880         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
3890         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
3900         .Rows(2).RowHeight = 24
3910         headerBand .Range("A4:E4")
3920         .Columns("A:C").ColumnWidth = 14
3930         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
3940         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
3950         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
3960         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
3970         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
3980     headerBand ix.Range("A1:G1")
3990     headerBand raw.Range("A1:J1")
4000     info.Activate
4010     Exit Sub
reportFailed:
4020     captureError "report", Erl
4030     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
4040     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New Collection, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
4050     oldAlerts = Application.DisplayAlerts
4060     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
4070     resetError
4080     location = "Initialize import"
4090     running = True
4100     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
4110     Application.DisplayStatusBar = True
4120     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
4130     On Error GoTo bad
4140     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
4150     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
4160     progress 0, "Validating Config", True
4170     fileTotal = paths.Count: fileNumber = 0
4180     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
4190     For Each p In paths
4200         fileNumber = fileNumber + 1
4210         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
4220         readASC CStr(p), cfg, files, records, chunk
4230         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
4240     location = "Create output folder: " & parent
4250     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
4260     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
4270     lotTotal = lots.Count: lotNumber = 0
4280     Set combined = Workbooks.Add(xlWBATWorksheet)
4290     combined.Worksheets(1).Name = "Building"
4300     For Each lot In lots.Keys
4310         lotNumber = lotNumber + 1
4320         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
4330         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
4340         b.Styles("Normal").Font.Name = "Calibri"
4350         b.Styles("Normal").Font.Size = 11
4360         b.Styles("Normal").HorizontalAlignment = xlCenter
4370         b.Styles("Normal").VerticalAlignment = xlCenter
4380         report b, CStr(lot), cfg, files, records, skipped, order
4390         prefix = ""
4400         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
4410         If prefix <> "" Then
4420             For Each sh In b.Worksheets
4430                 sh.Name = prefix & sh.Name
            Next
4440             Set sh = b.Worksheets(prefix & "Import Index")
4450             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
4460                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
4470         location = "Copy LOT " & lot & " into combined report"
4480         b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
4490         b.Close False: Set b = Nothing
    Next
4500     oldAlerts = Application.DisplayAlerts
4510     Application.DisplayAlerts = False
4520     combined.Worksheets("Building").Delete
4530     Application.DisplayAlerts = oldAlerts
4540     SortMapSheets combined
4550     pcs = 0: maxWT = 0
4560     For Each sh In combined.Worksheets
4570         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
4580     For fileIndex = 1 To files.Count
4590         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
4600     f = files(1): safe = Left$(CStr(f(1)), 6)
4610     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
4620         safe = Replace(safe, ch, "_")
    Next
4630     wtLabel = "WT1"
4640     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
4650     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
4660     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
4670     progress 0.97, "Saving combined report", True
4680     location = "Save combined report: " & fs.BuildPath(stage, reportName)
4690     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
4700     FreezeReportPanes combined
4710     combined.Save
4720     reportNames.Add reportName
4730     combined.Close False: Set combined = Nothing
4740     location = "Publish report folder: " & dest
4750     fs.MoveFolder stage, dest: stage = ""
4760     If openReports Then
4770         For Each reportPath In reportNames
4780             progress 0.99, "Opening " & reportPath, True
4790             On Error Resume Next
4800             Err.Clear
4810             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
4820             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
4830             On Error GoTo bad
        Next
    End If
4840     progress 1, "Complete", True
4850     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
4860     RunBatch = "1 report / " & files.Count & " files / " & records.Count & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
4870     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
4880     running = False
4890     Application.ScreenUpdating = oldScreen
4900     Exit Function
bad:
4910     captureError "RunBatch", Erl
4920     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
4930     msg = msg & vbCrLf & "Error log: " & logPath
4940     lastFailure = msg
4950     On Error Resume Next
4960     If Not b Is Nothing Then b.Close False
4970     If Not combined Is Nothing Then combined.Close False
4980     Application.DisplayAlerts = oldAlerts
4990     If Len(stage) Then
5000         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
5010     Application.ScreenUpdating = oldScreen
5020     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
5030     running = False
5040     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
5050     logicalName = name
5060     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
5070     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
5080     Set win = book.Windows(1)
5090     For Each sh In book.Worksheets
5100         freezeRows = 1: freezeColumns = 0
5110         If Left$(logicalName(sh.Name), 1) = "#" Then
5120             freezeRows = 4: freezeColumns = 2
5130             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
5140                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
5150                 freezeColumns = c
            Next
        ElseIf logicalName(sh.Name) = "Import Info" Then
5160             freezeRows = 4
        End If
        ' Pane settings are optional display features.
5170         On Error Resume Next
5180         book.Activate
5190         sh.Activate
5200         Set win = Application.ActiveWindow
5210         win.View = xlNormalView
5220         win.WindowState = xlNormal
5230         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
5240         If win.FreezePanes Then win.FreezePanes = False
5250         win.SplitColumn = freezeColumns
5260         win.SplitRow = freezeRows
5270         win.FreezePanes = True
5280         On Error GoTo 0
    Next
5290     book.Worksheets(1).Activate
5300     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet
    Dim m As Object, other As Object, i As Long, position As Long
5310     For Each sh In book.Worksheets
5320         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
5330         If Not m Is Nothing Then
5340             position = maps.Count + 1
5350             For i = 1 To maps.Count
5360                 Set candidate = maps(i)
5370                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
5380                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
5390                     position = i: Exit For
                End If
5400                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
5410                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
5420                         position = i: Exit For
                    End If
5430                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
5440                         position = i: Exit For
                    End If
                End If
            Next
5450             If position <= maps.Count Then
5460                 maps.Add sh, Before:=position
            Else
5470                 maps.Add sh
            End If
        End If
    Next
5480     For i = 1 To maps.Count
5490         Set sh = maps(i)
5500         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
5510     For Each logName In Array("Import Info", "Import Index", "Records", "Import Warnings", "Log")
5520         For Each sh In book.Worksheets
5530             If logicalName(sh.Name) = logName Then
5540                 logs.Add sh
            End If
        Next
    Next
5550     For Each sh In logs
5560         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
5570     book.Worksheets(1).Activate
5580     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
5590     If running Then Exit Sub
5600     resetError
5610     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
5620     On Error GoTo bad
5630     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
5640     For Each book In Application.Workbooks
5650         eligible = False
5660         For Each sh In book.Worksheets
5670             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
5680         If eligible Then total = total + SortMapSheets(book)
    Next
5690     Application.ScreenUpdating = oldScreen
5700     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
5710     Exit Sub
bad:
5720     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
5730     Application.ScreenUpdating = oldScreen
5740     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
5750     On Error GoTo bad
5760     Set fd = Application.FileDialog(msoFileDialogFilePicker)
5770     fd.Title = "Select ASC files"
5780     fd.ButtonName = "Import"
5790     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
5800     If fd.Show <> -1 Then Exit Sub
5810     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
5820     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
5830     MsgBox RunBatch(paths, parent), vbInformation
5840     Exit Sub
bad:
5850     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False) As String
    Dim paths As New Collection, p As Variant
5860     On Error GoTo failed
5870     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
5880     VerifyBatch = RunBatch(paths, parent, 7, openReports)
5890     Exit Function
failed:
5900     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
