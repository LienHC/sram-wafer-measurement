Attribute VB_Name = "Measurement"
Option Explicit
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
    Dim filled As Long, statusText As String
470     If Not running Then Exit Sub
480     If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Then force = True
490     If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
500     lastProgress = CDbl(Date) + Timer / 86400#
510     fraction = Application.Max(lastFraction, Application.Min(1, Application.Max(0, fraction)))
520     lastFraction = fraction
530     filled = Int(fraction * 20)
540     statusText = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
550     Application.StatusBar = statusText
560     DoEvents
570     If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Then Application.StatusBar = statusText
End Sub
Private Function dict() As Object
580     Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
590     Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
600     If cache Is Nothing Then Set cache = dict()
610     If Not cache.Exists(pattern) Then
620         Set rx = CreateObject("VBScript.RegExp")
630         rx.pattern = pattern: rx.IgnoreCase = True
640         cache.Add pattern, rx
    End If
650     Set hits = cache(pattern).Execute(s)
660     If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
670     If label = "LOTID|LOT" Then
680         If InStr(1, s, "LOT", vbTextCompare) = 0 Then Exit Function
    Else
690         If InStr(1, s, label, vbTextCompare) = 0 Then Exit Function
    End If
700     Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
710     If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
720     If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
730     integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
740     Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
750     For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
760         location = "Config row " & r
770         If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
780             k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
790             u = UCase$(Trim$(sh.Cells(r, 2).Value2))
800             nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
810             If d.Exists(k) Then
820                 prior = d(k)
830                 If prior(1) = "" Then prior(1) = nm
840                 If u <> "" Then
850                     If prior(0) = "" Then
860                         prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
870                         prior(3) = r
                    End If
                End If
880                 d(k) = prior
            Else
890                 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
900     If d.Count = 0 Then fail "No configured TNO"
910     Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As RecordStore, ByVal chunk As Long)
    Dim ascStream As Object, fs As Object, buf As String, tail As String, p As Long, ln As Long
    Dim bytes As Double, consumed As Double
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
920     On Error GoTo bad
930     location = "Open " & path
940     Set fs = CreateObject("Scripting.FileSystemObject")
950     bytes = fs.GetFile(path).Size
960     Set ascStream = fs.OpenTextFile(path, 1, False, 0)
970     Do While Not ascStream.AtEndOfStream
980         buf = ascStream.Read(chunk): consumed = consumed + Len(buf): tail = tail & buf
990         progress 0.5 * ((fileNumber - 1) + Application.Min(1, consumed / Application.Max(1, bytes))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
1000         p = InStr(tail, vbLf)
1010         Do While p > 0
1020             line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
1030             ln = ln + 1
1040             parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1050             p = InStr(tail, vbLf)
        Loop
    Loop
1060     If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1070     ascStream.Close: Set ascStream = Nothing
1080     If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
1090     Set m = match(st, "^[A-Za-z_-]*(\d+)$")
1100     If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
1110     rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1120     Exit Sub
bad:
1130     captureError "readASC", Erl
1140     On Error Resume Next
1150     If Not ascStream Is Nothing Then ascStream.Close
1160     On Error GoTo 0
1170     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As RecordStore, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
1180     On Error GoTo parseFailed
1190     sourceFile = path: sourceLine = ln: sourceRecord = s
1200     location = "Parse " & path & " line " & ln
    Dim original As String: original = s
1210     k = field(s, "LOTID|LOT")
1220     If k <> "" Then
1230         If lot <> "" And k <> lot Then fail "LOT changes within file"
1240         lot = k
    End If
1250     k = field(s, "WNO")
1260     If k <> "" Then
1270         k = integerKey(k)
1280         If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
1290         w = k
    End If
1300     k = field(s, "STEP")
1310     If k <> "" Then
1320         If st <> "" And st <> k Then fail "STEP changes within file"
1330         st = k
    End If
1340     If InStr(1, s, "TNO", vbTextCompare) > 0 Then
1350     Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
1360     If Not m Is Nothing Then
1370         t = integerKey(m.SubMatches(0)): x = "": y = ""
1380         s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
1390         fail "Malformed section TNO"
    End If
    End If
1400     sourceTNO = t
1410     If t = "1000" Then
1420         If field(s, "CATLST") <> "" Then
1430         k = field(s, "X"): If k <> "" Then x = k
1440         k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
1450         bits = field(s, "CATLST")
1460         If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
1470         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
1480         coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
1490         If category > 0 Then
1500             If categories.Exists(coord) Then
1510                 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
1520             categories(coord) = category
        End If
1530         Exit Sub
        End If
    End If
1540     If Not cfg.Exists(t) Then Exit Sub
1550     k = field(s, "TNO")
1560     If k <> "" Then
1570         If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
1580     k = field(s, "X"): If k <> "" Then x = k
1590     k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
1600     If labels Is Nothing Then
1610         Set labels = CreateObject("VBScript.RegExp")
1620         labels.Global = True: labels.IgnoreCase = True
1630         labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
1640     For Each hit In labels.Execute(s)
1650         tag = UCase$(hit.SubMatches(0))
1660         tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
1670         u = ""
1680         Select Case tag
        Case "CURRENT"
1690             Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
1700             a = cfg(t)
1710             If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
1720             Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
1730             If m Is Nothing Then
1740                 If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
1750                     fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
1760                 v = "-"
            Else
1770                 v = Val(m.SubMatches(0))
1780                 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
1790                 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
1800             Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
1810             If m Is Nothing Then
1820                 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
1830                 v = "-"
            Else
1840                 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
1850             Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
1860             u = "V"
1870             If m Is Nothing Then
1880                 If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
1890                 v = "-"
            Else
1900                 v = Val(m.SubMatches(0))
1910                 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
1920         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
1930         rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
1940     Exit Sub
parseFailed:
1950     captureError "parseLine", Erl
1960     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
1970     location = "Create sheet " & n
1980     Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As RecordStore, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, a As Variant, header As Variant, j As Long
    Dim used As Long, count As Long, processed As Long, destRow As Long, page As Long
    Dim text As String, part As Long, partCount As Long, overflow As New RecordStore, extra As Worksheet
    Dim baseName As String, recordTable As Boolean, rowLimit As Long
1990     On Error GoTo writeFailed
2000     baseName = sh.Name: recordTable = logicalName(baseName) = "Records"
2010     rowLimit = sh.Rows.Count: destRow = top: page = 1
2020     location = "Prepare " & baseName & " total rows=" & records.Count & " columns=" & width & " / sheet limit=" & rowLimit
2030     If records.Count = 0 Then Exit Sub
2040     If top < 1 Or top > rowLimit Or width < 1 Or width > sh.Columns.Count Then fail "Invalid output range: " & baseName
2050     If Not recordTable And Left$(logicalName(baseName), 6) <> "List T" And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
2060     header = records.Header
2070     records.ResetRead
2080     Do While records.ReadNext(a)
2090         If destRow > rowLimit Then
2100             page = page + 1
2110             Set sh = sheet(sh.Parent, baseName & " " & page)
2120             sh.Columns("I").NumberFormat = "@"
2130             sh.Range("A1").Resize(1, width).Value2 = header
2140             headerBand sh.Range("A1").Resize(1, width)
2150             sh.Columns("A").ColumnWidth = 45: sh.Columns("B:H").ColumnWidth = 14
2160             sh.Columns("I").ColumnWidth = 60: sh.Columns("J").ColumnWidth = 16
2170             destRow = 2
        End If
2180         If used = 0 Then
2190             count = Application.Min(batchSize, records.Count - processed, rowLimit - destRow + 1)
2200             ReDim data(1 To count, 1 To width)
2210             location = "Write " & sh.Name & " output rows " & destRow & "-" & destRow + count - 1 & " / total source rows=" & records.Count
        End If
2220         used = used + 1
2230         If recordTable And processed > 0 Then
2240             sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
2250             sourceRecord = CStr(a(8))
        End If
2260         For j = 1 To width
2270             data(used, j) = a(j - 1)
2280             If VarType(data(used, j)) = vbString Then
2290                 text = data(used, j)
2300                 If Len(text) > maxText Then
2310                     If Not recordTable Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Name & "!" & sh.Cells(destRow + used - 1, j).Address
2320                     data(used, j) = Left$(text, maxText)
2330                     partCount = (Len(text) - 1) \ maxText + 1
2340                     For part = 2 To partCount
2350                         overflow.Add Array(destRow + used - 1, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText), sh.Name)
                    Next
                End If
            End If
        Next
2360         processed = processed + 1
2370         If used = count Then
2380             sh.Cells(destRow, 1).Resize(used, width).Value2 = data
2390             destRow = destRow + used: used = 0: Erase data
2400             progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & processed & "/" & records.Count
        End If
    Loop
2410     If overflow.Count > 0 Then
2420         Set extra = sheet(sh.Parent, "Raw Continuation")
2430         extra.Columns("F:G").NumberFormat = "@"
2440         extra.Range("A1:G1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation", "Records sheet")
2450         writeRows extra, overflow, 2, 7
2460         headerBand extra.Range("A1:G1")
2470         extra.Columns("A:E").ColumnWidth = 20
2480         extra.Columns("F").ColumnWidth = 60
2490         extra.Columns("G").ColumnWidth = 20
    End If
2500     Exit Sub
writeFailed:
2510     captureError "writeRows", Erl
2520     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
2530     Set steps = dict()
2540     a = files(idx): wt = 1
2550     For i = 1 To files.Count
2560         b = files(i)
2570         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
2580     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
2590     For Each stepNumber In steps.Keys
2600         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

2610     If specials Then
2620         r.NumberFormat = "General"
2630         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
2640         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
2650         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
2660         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
2670     If mapScale Then
2680         Set sc = r.FormatConditions.AddColorScale(2)
2690         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
2700         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
2710         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
2720     displayValue = value
2730     If kind = "VMIN" And IsNumeric(value) Then
2740         If value = -99.99 Then displayValue = "-"
2750         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
2760     r.Interior.Color = RGB(23, 50, 77)
2770     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
2780     Set used = dict()
2790     For r = 1 To 25
2800         location = "Config row " & r + 4 & " / Map order"
2810         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
2820         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
2830         If text <> "" Then
2840             n = CLng(integerKey(text))
2850             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
2860             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
2870             used.Add CStr(n), r + 4
2880             count = count + 1: result(count) = n
        End If
    Next
2890     For r = 1 To 25
2900         If result(r) = 0 Then
2910             For n = 1 To 25
2920                 If Not used.Exists(CStr(n)) Then
2930                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
2940     waferOrder = result
End Function
Private Sub nameMapRange(sh As Worksheet, ByVal label As String, target As Range)
2950     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & label, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & target.Address
End Sub
Private Function mapDataRanges(sh As Worksheet) As Collection
    Dim result As New Collection, entry As Name, label As String
2960     For Each entry In sh.Names
2970         label = Mid$(entry.Name, InStrRev(entry.Name, "!") + 1)
2980         If label Like "WM_Data_*" Then result.Add entry.RefersToRange
    Next
2990     If result.Count = 0 Then fail "No map data ranges found. Import this report with the current tool."
3000     Set mapDataRanges = result
End Function
Private Function isNumericCell(ByVal value As Variant) As Boolean
3010     If IsError(value) Or IsEmpty(value) Then Exit Function
3020     If VarType(value) = vbString Or VarType(value) = vbBoolean Then Exit Function
3030     isNumericCell = IsNumeric(value)
End Function
Private Function neededDecimals(ByVal value As Double, ByVal current As Long) As Long
    Dim digits As Long, rounded As Double
3040     neededDecimals = current
3050     If value = 0 Or current > 12 Then Exit Function
3060     For digits = current To 12
3070         rounded = Round(value, digits)
3080         If rounded <> 0 Then
3090             If Abs(value - rounded) <= Abs(value) * 0.000000000001 Then
3100                 neededDecimals = digits
3110                 Exit Function
            End If
        End If
    Next
3120     neededDecimals = 13
End Function
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "") As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean
3130     Set areas = mapDataRanges(sh)
3140     For Each area In areas
3150         width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
3160         For first = 1 To area.Rows.Count Step stepRows
3170             rows = Application.Min(stepRows, area.Rows.Count - first + 1)
3180             data = area.Cells(first, 1).Resize(rows, width).Value2
3190             For i = 1 To rows
3200                 For j = 1 To width
3210                     If rows = 1 And width = 1 Then value = data Else value = data(i, j)
3220                     If isNumericCell(value) Then
3230                         If count = 0 Then minimum = value: maximum = value
3240                         If value < minimum Then minimum = value
3250                         If value > maximum Then maximum = value
3260                         count = count + 1
3270                         If Not IsMissing(lower) Then
3280                             found = False
3290                             For band = 1 To UBound(lower)
3300                                 If value >= lower(band) Then
3310                                     If (kind = "FCNTD" Or band = UBound(lower)) And value <= upper(band) Then found = True
3320                                     If kind <> "FCNTD" And band < UBound(lower) And value < upper(band) Then found = True
                                End If
3330                                 If found Then Exit For
                            Next
3340                             If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
3350             data = Empty
        Next
    Next
3360     mapStatistics = Array(minimum, maximum, count, unmatched)
End Function
Private Function contrastColor(ByVal color As Long) As Long
3370     If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
3380         contrastColor = vbWhite
    Else
3390         contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, numberFormat As String
3400     On Error GoTo failed
3410     location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
3420     kind = CStr(sh.Evaluate("WM_Kind"))
3430     Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
3440     Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
3450     Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
3460     bands = low.Rows.Count
3470     If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
3480     If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
3490     ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
3500     If stats(2) > 0 Then
3510         For i = 1 To bands
3520             If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
3530             lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
3540             If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
3550             If kind <> "FCNTD" And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
3560             If kind = "FCNTD" Then
3570                 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
3580             If i > 1 Then
3590                 If lower(i) < upper(i - 1) Or (kind = "FCNTD" And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
3600         stats = mapStatistics(sh, lower, upper, kind)
3610         For i = 1 To bands: values(i, 1) = lower(i): Next
3620         appliedLow.Value2 = values
3630         For i = 1 To bands: values(i, 1) = upper(i): Next
3640         appliedHigh.Value2 = values
    End If
3650     numberFormat = "0"
3660     If kind <> "FCNTD" Then numberFormat = "0.00"
3670     For i = 1 To bands
3680         low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3690         high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3700         tryShrinkToFit low.Cells(i, 1).MergeArea
3710         tryShrinkToFit high.Cells(i, 1).MergeArea
    Next
3720     For Each area In areas
3730         area.FormatConditions.Delete
3740         area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
3750         If kind = "VMIN" Then scaleCells area, True
3760         area.NumberFormat = numberFormat
3770         area.WrapText = False: tryShrinkToFit area
3780         If stats(2) > 0 Then
3790             address = area.Cells(1, 1).Address(False, False)
3800             For i = 1 To bands
3810                 color = labels.Cells(i, 1).Interior.Color
3820                 mode = "<"
3830                 If kind = "FCNTD" Or i = bands Then mode = "<="
3840                 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
3850                 Set condition = area.FormatConditions.Add(xlExpression, , formula)
3860                 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
3870                 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
3880                 condition.StopIfTrue = True: condition.SetLastPriority
3890                 labels.Cells(i, 1).Font.Color = contrastColor(color)
3900                 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
    Next
3910     mode = "[From, To); Color" & bands & " includes To."
3920     If kind = "FCNTD" Then mode = "Inclusive From and To (whole counts)."
3930     sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
3940     ApplyMapColorBands = stats(2)
3950     Exit Function
failed:
3960     captureError "ApplyMapColorBands", Erl
3970     Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
3980     If running Then Exit Sub
3990     resetError
4000     runStarted = (CDbl(Date) + Timer / 86400#)
4010     On Error GoTo failed
4020     Set sh = ActiveSheet
4030     count = ApplyMapColorBands(sh)
4040     Exit Sub
failed:
4050     captureError "ApplyMapColors", Erl
4060     detail = errorDetails(): logPath = saveErrorLog(detail)
4070     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double, rangeStart As Double
    Dim button As Button, anchor As Range, panel As Range
4080     On Error GoTo panelFailed
4090     location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
4100     palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
4110     If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
4120     Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
4130     panel.Font.Name = "Calibri": panel.Font.Size = 10
4140     panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
4150     tryShrinkToFit panel
4160     sh.Cells(top, 1).Resize(1, 5).Merge
4170     sh.Cells(top, 1).Value2 = "Color ranges"
4180     headerBand sh.Cells(top, 1).Resize(1, 8)
4190     For i = 1 To mapBandCount + 1
4200         sh.Cells(top + i, 1).Resize(1, 2).Merge
4210         sh.Cells(top + i, 3).Resize(1, 2).Merge
4220         sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
4230     sh.Cells(top + 1, 1).Value2 = "Color"
4240     sh.Cells(top + 1, 3).Value2 = "From"
4250     sh.Cells(top + 1, 6).Value2 = "To"
4260     sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
4270     stats = mapStatistics(sh)
4280     If stats(2) > 0 Then
4290         rangeStart = stats(0)
4300         If kind = "FCNTD" Then
4310             step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        Else
4320             rangeStart = Application.Round(stats(0), 2)
            If rangeStart > stats(0) Then rangeStart = Application.Round(rangeStart - 0.01, 2)
4330             step = Application.Max(0.01, Application.Round((stats(1) - rangeStart) / mapBandCount, 2))
4340             If rangeStart + mapBandCount * step < stats(1) Then step = Application.Round(step + 0.01, 2)
        End If
    End If
4350     For i = 1 To mapBandCount
4360         row = top + 1 + i
4370         sh.Cells(row, 1).Value2 = "Color" & i
4380         sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
4390         sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
4400         sh.Cells(row, 5).Value2 = "~"
4410         If stats(2) > 0 Then
4420             sh.Cells(row, 3).Value2 = Application.Round(rangeStart + (i - 1) * step, 2)
4430             sh.Cells(row, 6).Value2 = Application.Round(rangeStart + i * step, 2)
4440             If kind = "FCNTD" Then sh.Cells(row, 6).Value2 = sh.Cells(row, 6).Value2 - 1
        End If
4450         sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
4460         sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
4470         sh.Cells(row, 3).MergeArea.NumberFormat = "General"
4480         sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
4490     With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
4500         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
4510     sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
4520     sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
4530     nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
4540     nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
4550     nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
4560     nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
4570     nameMapRange sh, "WM_Panel", panel
4580     nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
4590     nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
4600     sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
4610     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
4620     mapSolidBorders panel
4630     Set anchor = sh.Cells(top, 6).Resize(1, 3)
4640     Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
4650     button.Caption = "Apply Colors"
4660     button.Font.Name = "Calibri": button.Font.Size = 10
4670     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
4680     button.Placement = xlMoveAndSize
4690     ApplyMapColorBands sh
4700     Exit Sub
panelFailed:
4710     captureError "createMapColorPanel", Erl
4720     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
4730     width = xmax - xmin + 1
4740     bandRows = Application.Max(1, 20000 \ (width + 1))
4750     ReDim data(1 To 1, 1 To width + 1)
4760     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
4770     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
4780     Erase data
4790     For yTop = ymax To ymin Step -bandRows
4800         used = Application.Min(bandRows, yTop - ymin + 1)
4810         ReDim data(1 To used, 1 To width + 1)
4820         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
4830         For Each key In chips.Keys
4840             chip = chips(key)
4850             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
4860                 measurement = key & "|" & series
4870                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
4880         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
4890         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
4900         Erase data
4910         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub listBlockHeader(sh As Worksheet, ByRef top As Long, ByVal title As String, headings As Variant)
4920     sh.Cells(top, 1).Resize(1, UBound(headings) + 1).Merge
4930     headerBand sh.Cells(top, 1).MergeArea
4940     sh.Cells(top, 1).Value2 = title
4950     sh.Cells(top, 1).Font.Size = 13
4960     tryShrinkToFit sh.Cells(top, 1).MergeArea
4970     sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1).Value2 = headings
4980     headerBand sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1)
4990     top = top + 2
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, chips As Object, values As Object, ByVal lot As String)
    Dim t As Variant, series As Variant, parts As Variant, key As Variant, chip As Variant, coordinate As Variant
    Dim sh As Worksheet, selectedWafers As Object, coords As Object, headings() As Variant, data() As Variant
    Dim w As Long, i As Long, j As Long, first As Long, count As Long, top As Long, page As Long, batchRows As Long
    Dim waferNumbers() As Long, coordKeys As Variant, xy As String, title As String, baseName As String, kind As String
    Dim fmt As String, precision As Long, value As Variant, a As Variant, started As Boolean
5000     On Error GoTo failed
5010     For Each t In cfg.Keys
5020         started = False: page = 1: baseName = "List T" & t
5030         For Each series In columns.Keys
5040             parts = Split(series, "|")
5050             If parts(1) = CStr(t) Then
5060                 location = "Build " & baseName & " / " & series
5070                 Set selectedWafers = dict(): Set coords = dict(): precision = 3
5080                 kind = parts(2)
5090                 For Each key In chips.Keys
5100                     If values.Exists(key & "|" & series) Then
5110                         chip = chips(key): selectedWafers(CStr(chip(0))) = True
5120                         xy = chip(1) & "|" & chip(2): coords(xy) = Array(chip(1), chip(2))
5130                         value = displayValue(values(key & "|" & series), kind)
5140                         If isNumericCell(value) Then precision = neededDecimals(CDbl(value), precision)
                    End If
                Next
5150                 ReDim headings(0 To selectedWafers.Count + 1), waferNumbers(1 To selectedWafers.Count)
5160                 headings(0) = "X": headings(1) = "Y": j = 0
5170                 For w = 1 To 25
5180                     If selectedWafers.Exists(CStr(w)) Then
5190                         j = j + 1: waferNumbers(j) = w: headings(j + 1) = "#" & Format$(w, "00")
                    End If
                Next
5200                 If Not started Then
5210                     Set sh = sheet(b, baseName): top = 1: started = True
                End If
5220                 If top + 2 > sh.Rows.Count Then
5230                     page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
                End If
5240                 a = cfg(t)
5250                 title = lot & " / TNO " & t & " / WT" & parts(0) & " " & kind
5260                 If Len(present(series)) Then title = title & " [" & present(series) & "]"
5270                 If Len(a(1)) Then title = title & " / " & a(1)
5280                 listBlockHeader sh, top, title, headings
5290                 fmt = "0"
5300                 If kind <> "FCNTD" Then
5310                     If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                End If
5320                 coordKeys = coords.Keys: first = 0
5330                 batchRows = Application.Max(1, 20000 \ (UBound(headings) + 1))
5340                 Do While first < coords.Count
5350                     If top > sh.Rows.Count Then
5360                         page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
5370                         listBlockHeader sh, top, title, headings
                    End If
5380                     count = Application.Min(batchRows, coords.Count - first, sh.Rows.Count - top + 1)
5390                     ReDim data(1 To count, 1 To UBound(headings) + 1)
5400                     For i = 1 To count
5410                         coordinate = coords(coordKeys(first + i - 1))
5420                         data(i, 1) = coordinate(0): data(i, 2) = coordinate(1)
5430                         For j = 1 To selectedWafers.Count
5440                             key = waferNumbers(j) & "|" & coordKeys(first + i - 1) & "|" & series
5450                             If values.Exists(key) Then data(i, j + 2) = displayValue(values(key), kind)
                        Next
                    Next
5460                     sh.Cells(top, 1).Resize(count, UBound(headings) + 1).Value2 = data
5470                     If kind = "VMIN" Then scaleCells sh.Cells(top, 3).Resize(count, selectedWafers.Count), True
5480                     sh.Cells(top, 3).Resize(count, selectedWafers.Count).NumberFormat = fmt
5490                     mapSolidBorders sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
5500                     tryShrinkToFit sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
5510                     top = top + count: first = first + count: Erase data
5520                     progress 0.5, "Writing " & baseName & " " & first & "/" & coords.Count
                Loop
            End If
        Next
    Next
5530     For Each sh In b.Worksheets
5540         If Left$(sh.Name, 6) = "List T" Then
5550             sh.UsedRange.Font.Name = "Calibri"
5560             sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
5570             sh.UsedRange.ColumnWidth = 14: sh.Columns("A:B").ColumnWidth = 6
        End If
    Next
5580     Exit Sub
failed:
5590     captureError "createItemLists", Erl
5600     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function mapBorderSpans(shape As Object, ByVal xmin As Long, ByVal xmax As Long) As Object
    Dim result As Object, byRow As Object, entry As Variant, key As Variant, parts As Variant
    Dim occupied As Object, spans As Collection, x As Long, first As Long, rowKey As String
5610     Set result = dict(): Set byRow = dict()
5620     For Each key In shape.Keys
5630         entry = shape(key): rowKey = CStr(entry(0)) & "|" & CStr(entry(2))
5640         If Not byRow.Exists(rowKey) Then
5650             Set occupied = dict(): byRow.Add rowKey, occupied
        End If
5660         byRow(rowKey)(CStr(entry(1))) = True
    Next
5670     For Each key In byRow.Keys
5680         parts = Split(key, "|")
5690         If Not result.Exists(parts(0)) Then
5700             Set spans = New Collection: result.Add parts(0), spans
        End If
5710         Set occupied = byRow(key): Set spans = result(parts(0))
5720         x = xmin
5730         Do While x <= xmax
5740             If occupied.Exists(CStr(x)) Then
5750                 first = x
5760                 Do
5770                     x = x + 1
5780                     If x > xmax Then Exit Do
5790                     If Not occupied.Exists(CStr(x)) Then Exit Do
                Loop
5800                 spans.Add Array(CLng(parts(1)), first, x - first)
            Else
5810                 x = x + 1
            End If
        Loop
    Next
5820     Set mapBorderSpans = result
End Function
Private Sub tryShrinkToFit(target As Range)
    ' Optional display formatting must never prevent valid data output.
    ' Do not set this property across mixed merged cells: Excel may merge them.
    Dim merged As Variant, displayRange As Range
5830     On Error Resume Next
5840     merged = target.MergeCells
5850     If Err.Number <> 0 Then GoTo done
5860     If IsNull(merged) Then GoTo done
5870     Set displayRange = target
5880     If merged Then
5890         Set displayRange = target.Cells(1, 1).MergeArea
5900         If target.CountLarge > 1 Then
5910             If displayRange.Address <> target.Address Then GoTo done
        End If
    End If
5920     displayRange.ShrinkToFit = True
done:
5930     Err.Clear
5940     On Error GoTo 0
End Sub
Private Sub mapSolidBorders(target As Range)
5950     With target.Borders
5960         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
End Sub
Private Sub applyMapBorders(sh As Worksheet, spans As Collection, ByVal top As Long, ByVal left As Long, ByVal xmin As Long, ByVal ymax As Long)
    Dim span As Variant, block As Range, batch As Range, count As Long
5970     For Each span In spans
5980         Set block = sh.Cells(top + 2 + ymax - span(0), left + 1 + span(1) - xmin).Resize(1, span(2))
5990         If batch Is Nothing Then Set batch = block Else Set batch = Application.Union(batch, block)
6000         count = count + 1
6010         If count = 64 Then
6020             With batch.Borders
6030                 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
            End With
6040             Set batch = Nothing: count = 0
        End If
    Next
6050     If Not batch Is Nothing Then
6060         With batch.Borders
6070             .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
        End With
    End If
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
6080     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
6090     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
6100     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
6110     Set present = dict(): Set columns = dict()
6120     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
6130     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
6140     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
6150     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
6160     For i = 1 To files.Count
6170         f = files(i)
6180         If Left$(CStr(f(1)), 6) = lot Then
6190             phase = wt(files, i): phases.Add CStr(i), phase
6200             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
6210     records.ResetRead
6220     Do While records.ReadNext(r)
6230         If phases.Exists(CStr(r(0))) Then
6240             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
6250             location = "Validate " & f(0) & " line " & r(5)
6260             chip = f(2) & "|" & r(2) & "|" & r(3)
6270             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
6280             chips(chip) = Array(f(2), r(2), r(3))
6290             series = phase & "|" & r(1) & "|" & r(7)
6300             key = chip & "|" & series
6310             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
6320             present(series) = r(8)
6330             seen(r(0) & "|" & r(1)) = True: unit = r(8)
6340             If values.Exists(key) Then
6350                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
6360             values(key) = r(4)
6370             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
6380             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
6390             If r(2) < xmin Then xmin = r(2)
6400             If r(2) > xmax Then xmax = r(2)
6410             If r(3) < ymin Then ymin = r(3)
6420             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
6430     For Each k In chips.Keys
6440         shape(k) = chips(k)
    Next
6450     For Each id In phases.Keys
6460         f = files(CLng(id))
6470         If chipCounts(f(2)) > 0 Then
6480             For Each coordinate In f(5).Keys
6490                 xyParts = Split(coordinate, "|")
6500                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
6510     For Each k In shape.Keys
6520         geometry = shape(k)
6530         If geometry(1) < xmin Then xmin = geometry(1)
6540         If geometry(1) > xmax Then xmax = geometry(1)
6550         If geometry(2) < ymin Then ymin = geometry(2)
6560         If geometry(2) > ymax Then ymax = geometry(2)
    Next
6570     For Each id In phases.Keys
6580         For Each t In cfg.Keys
6590             If Not seen.Exists(id & "|" & t) Then
6600                 f = files(CLng(id))
6610                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
6620                 skipped = skipped + 1
            End If
        Next
    Next
6630     For phase = 1 To nwt
6640         For Each t In cfg.Keys
6650             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
6660                 key = phase & "|" & t & "|" & kind
6670                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
6680     If notes.Count > 1 Then
6690         Set warnings = sheet(b, "Import Warnings")
6700         writeRows warnings, notes, 1, 5
6710         headerBand warnings.Range("A1:E1")
6720         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
6730     width = xmax - xmin + 1: height = ymax - ymin + 1
6740     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
6750     For w = 1 To 25
6760         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
6770         count = chipCounts(w)
6780         For phase = 1 To nwt
6790             For Each id In phases.Keys
6800                 f = files(CLng(id))
6810                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
6820         If count = 0 Then GoTo nextWafer
6830         waferCount = waferCount + 1
6840         Set sh = sheet(b, "#" & Format$(w, "00"))
6850         sh.Range("A1:C1").Merge
6860         headerBand sh.Cells(1, 1).MergeArea
6870         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
6880         sh.Range("A4:B4").Value2 = Array("X", "Y")
6890         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
6900         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
6910         For Each series In columns.Keys
6920             parts = Split(series, "|"): t = parts(1): kind = parts(2)
6930             a = cfg(t): col = columns(series): unit = present(series)
6940             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
6950             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
6960             sh.Cells(4, col).Value2 = CLng(t)
6970             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
6980             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
6990         For phase = 1 To nwt
7000             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
7010             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
        Dim waferPhases As Object, phaseSummary As String
7020         Set waferPhases = dict(): phaseSummary = ""
7030         For Each id In phases.Keys
7040             f = files(CLng(id))
7050             If f(2) = w Then waferPhases(CStr(phases(id))) = True
        Next
7060         For phase = 1 To nwt
7070             If waferPhases.Exists(CStr(phase)) Then
7080                 If Len(phaseSummary) Then phaseSummary = phaseSummary & " / "
7090                 phaseSummary = phaseSummary & "WT" & phase
            End If
        Next
7100         sh.Range("A2:C2").ClearContents: sh.Range("A2:C2").Merge
7110         sh.Range("A2").Value2 = phaseSummary
7120         headerBand sh.Range("A2:C2")
7130         rr = 0
7140         For Each k In chips.Keys
7150             entry = chips(k)
7160             If entry(0) = w Then
7170                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
7180                 For Each id In phases.Keys
7190                     f = files(CLng(id))
7200                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
7210                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
7220                 For Each series In columns.Keys
7230                     key = k & "|" & series
7240                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
7250                 If rr = batchRows Then
7260                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
7270                     written = written + rr: rr = 0: Erase body
7280                     If written < count Then
7290                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
7300                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
7310         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
7320         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
7330         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
7340         sh.UsedRange.ColumnWidth = 14
7350         sh.Columns("A:B").ColumnWidth = 6
7360         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
7370         sh.Cells(4, 1).Resize(count + 1, 2 + columns.Count + nwt).AutoFilter
nextWafer:
    Next
7380     createItemLists b, cfg, columns, present, chips, values, lot
    Dim borderSpans As Object: Set borderSpans = mapBorderSpans(shape, xmin, xmax)
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
7390     For Each series In columns.Keys
7400             mapNumber = mapNumber + 1
7410             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
7420             Set mapWafers = dict()
7430             For Each k In chips.Keys
7440                 entry = chips(k)
7450                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
7460             mapCount = mapWafers.Count
7470             mapColumns = Application.Min(5, mapCount): slot = 0
7480             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
7490             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
7500             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
7510             Set mp = sheet(b, mapName)
7520             location = "Build map " & mp.Name & " / LOT " & lot
7530             mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
7540             headerBand mp.Range("A1").MergeArea
7550             mp.Rows(1).RowHeight = 30
7560             mp.Range("A1").Font.Size = 26
7570     tryShrinkToFit mp.Range("A1")
7580     mapSolidBorders mp.Range("A1").MergeArea
7590             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
7600             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
7610             For orderIndex = 1 To 25
7620                 w = order(orderIndex)
7630                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
7640                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

7650                 slot = slot + 1
7660                 mp.Cells(row, col).Resize(1, width + 1).Merge
7670                 headerBand mp.Cells(row, col).MergeArea
7680                 mp.Cells(row, col).MergeArea.Font.Size = 26
7690                 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
7700                 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
7710                 tryShrinkToFit mp.Cells(row, col).MergeArea
7720                 mp.Rows(row).RowHeight = 30
7730                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
7740                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
7750                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
7760                 tryShrinkToFit mp.Cells(row + 1, col).Resize(1, width + 1)
7770                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
7780                 tryShrinkToFit mp.Cells(row + 1, col).Resize(height + 1, 1)
7790     mapSolidBorders mp.Cells(row, col).MergeArea
7800     mapSolidBorders mp.Cells(row + 1, col).Resize(1, width + 1)
7810     mapSolidBorders mp.Cells(row + 1, col).Resize(height + 1, 1)
7820     applyMapBorders mp, borderSpans(CStr(w)), row, col, xmin, ymax
7830                 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
7840             With mp.UsedRange
7850                 .Font.Name = "Calibri"
7860                 .Columns.ColumnWidth = 3.63
            End With
7870             For i = 0 To mapColumns - 1
7880                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 2.75
            Next
7890             For i = 0 To (mapCount - 1) \ mapColumns
7900                 row = 2 + i * (height + 2)
7910                 mp.Rows(row + 1).RowHeight = 15
7920                 mp.Rows(row + 1).Font.Size = 11
7930                 mp.Rows(row + 2).Resize(height).RowHeight = 16
7940                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
7950     For i = 0 To mapCount - 1
7960         row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
7970         mp.Cells(row + 2, col).Resize(height).Font.Size = 11
    Next
7980             createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
7990             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
8000     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
8010     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
8020     audit.CloseStore
8030     Set audit = Nothing
8040     For Each sh In b.Worksheets
8050         sh.Rows(1).Font.Bold = True
    Next
8060     location = "Format source tables"
8070     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
8080     raw.Columns("A").ColumnWidth = 45
8090     raw.Columns("B:H").ColumnWidth = 14
8100     raw.Columns("I").ColumnWidth = 60
8110     raw.Columns("J").ColumnWidth = 16
8120     With info
8130         .Range("A1:E1").Merge
8140         .Range("A1").Value2 = "LOT ID / WT Information"
8150         headerBand .Range("A1:E1")
8160         .Range("A1").Font.Size = 16
8170         .Rows(1).RowHeight = 32
8180         .Range("A2:E2").Merge
8190         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
8200         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
8210         .Rows(2).RowHeight = 24
8220         headerBand .Range("A4:E4")
8230         .Columns("A:C").ColumnWidth = 14
8240         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
8250         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
8260         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
8270         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
8280         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
8290     headerBand ix.Range("A1:G1")
8300     headerBand raw.Range("A1:J1")
8310     info.Activate
8320     Exit Sub
reportFailed:
8330     captureError "report", Erl
8340     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
8350     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
8360     oldAlerts = Application.DisplayAlerts
8370     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
8380     resetError
8390     location = "Initialize import"
8400     running = True
8410     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
8420     Application.DisplayStatusBar = True
8430     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0: lastFraction = 0
8440     On Error GoTo bad
8450     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
8460     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
8470     progress 0, "Validating Config", True
8480     fileTotal = paths.Count: fileNumber = 0
8490     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
8500     For Each p In paths
8510         fileNumber = fileNumber + 1
8520         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
8530         readASC CStr(p), cfg, files, records, chunk
8540         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
8550     location = "Create output folder: " & parent
8560     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
8570     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
8580     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
8590     lotTotal = lots.Count: lotNumber = 0

8600     For Each lot In lots.Keys
8610         lotNumber = lotNumber + 1
8620         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
8630         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
8640         b.Styles("Normal").Font.Name = "Calibri"
8650         b.Styles("Normal").Font.Size = 11
8660         b.Styles("Normal").HorizontalAlignment = xlCenter
8670         b.Styles("Normal").VerticalAlignment = xlCenter
8680         report b, CStr(lot), cfg, files, records, skipped, order
8690         prefix = ""
8700         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
8710         If prefix <> "" Then
8720             For Each sh In b.Worksheets
8730                 sh.Name = prefix & sh.Name
            Next
8740             For Each sh In b.Worksheets
8750                 If logicalName(sh.Name) = "Raw Continuation" Then
8760                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8770                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
8780             Set sh = b.Worksheets(prefix & "Import Index")
8790             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8800                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
8810         If combined Is Nothing Then
8820             Set combined = b: Set b = Nothing
        Else
8830             location = "Copy LOT " & lot & " into combined report"
8840             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
8850             b.Close False: Set b = Nothing
        End If
    Next
8860     records.CloseStore
8870     Set records = Nothing
8880     SortMapSheets combined
8890     pcs = 0: maxWT = 0
8900     For Each sh In combined.Worksheets
8910         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
8920     For fileIndex = 1 To files.Count
8930         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
8940     f = files(1): safe = Left$(CStr(f(1)), 6)
8950     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
8960         safe = Replace(safe, ch, "_")
    Next
8970     wtLabel = "WT1"
8980     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
8990     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
9000     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
9010     progress 0.97, "Saving combined report", True
9020     location = "Save combined report: " & fs.BuildPath(stage, reportName)
9030     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
9040     FreezeReportPanes combined
9050     combined.Save
9060     reportNames.Add reportName
9070     combined.Close False: Set combined = Nothing
9080     location = "Publish report folder: " & dest
9090     fs.MoveFolder stage, dest: stage = ""
9100     If openReports Then
9110         For Each reportPath In reportNames
9120             progress 0.99, "Opening " & reportPath, True
9130             On Error Resume Next
9140             Err.Clear
9150             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
9160             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
9170             On Error GoTo bad
        Next
    End If
9180     progress 1, "Complete", True
9190     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
9200     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
9210     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9220     running = False
9230     Application.ScreenUpdating = oldScreen
9240     Exit Function
bad:
9250     captureError "RunBatch", Erl
9260     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
9270     msg = msg & vbCrLf & "Error log: " & logPath
9280     lastFailure = msg
9290     On Error Resume Next
9300     records.CloseStore
9310     Set records = Nothing
9320     If Not b Is Nothing Then b.Close False
9330     If Not combined Is Nothing Then combined.Close False
9340     Application.DisplayAlerts = oldAlerts
9350     If Len(stage) Then
9360         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
9370     Application.ScreenUpdating = oldScreen
9380     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9390     running = False
9400     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
9410     logicalName = name
9420     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
9430     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
9440     Set win = book.Windows(1)
9450     For Each sh In book.Worksheets
9460         freezeRows = 1: freezeColumns = 0
9470         If Left$(logicalName(sh.Name), 1) = "#" Then
9480             freezeRows = 4: freezeColumns = 2
9490             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
9500                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
9510                 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
9520             freezeRows = 2: freezeColumns = 2
        ElseIf logicalName(sh.Name) = "Import Info" Then
9530             freezeRows = 4
        End If
        ' Pane settings are optional display features.
9540         On Error Resume Next
9550         book.Activate
9560         sh.Activate
9570         Set win = Application.ActiveWindow
9580         win.View = xlNormalView
9590         win.WindowState = xlNormal
9600         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
9610         If win.FreezePanes Then win.FreezePanes = False
9620         win.SplitColumn = freezeColumns
9630         win.SplitRow = freezeRows
9640         win.FreezePanes = True
9650         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
9660             win.Zoom = 100
9670             sh.Range("A2").Select
9680             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
9690         On Error GoTo 0
    Next
9700     book.Worksheets(1).Activate
9710     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
9720     For Each sh In book.Worksheets
9730         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9740         If Not m Is Nothing Then
9750             position = maps.Count + 1
9760             For i = 1 To maps.Count
9770                 Set candidate = maps(i)
9780                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9790                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
9800                     position = i: Exit For
                End If
9810                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
9820                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
9830                         position = i: Exit For
                    End If
9840                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
9850                         position = i: Exit For
                    End If
                End If
            Next
9860             If position <= maps.Count Then
9870                 maps.Add sh, Before:=position
            Else
9880                 maps.Add sh
            End If
        End If
    Next
    Dim wafers As New Collection, lists As New Collection
9890     For Each sh In book.Worksheets
9900         If Left$(logicalName(sh.Name), 1) = "#" Then wafers.Add sh
9910         If Left$(logicalName(sh.Name), 6) = "List T" Then lists.Add sh
    Next
9920     For Each sh In wafers
9930         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
9940     For i = 1 To maps.Count
9950         Set sh = maps(i)
9960         For Each button In sh.Buttons
9970             If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
        Next
9980         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
9990     For Each sh In lists
10000         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
10010     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
10020         For Each sh In book.Worksheets
10030             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
10040                 logs.Add sh
            End If
        Next
    Next
10050     For Each sh In logs
10060         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
10070     book.Worksheets(1).Activate
10080     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
10090     If running Then Exit Sub
10100     resetError
10110     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
10120     On Error GoTo bad
10130     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
10140     For Each book In Application.Workbooks
10150         eligible = False
10160         For Each sh In book.Worksheets
10170             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
10180         If eligible Then total = total + SortMapSheets(book)
    Next
10190     Application.ScreenUpdating = oldScreen
10200     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
10210     Exit Sub
bad:
10220     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
10230     Application.ScreenUpdating = oldScreen
10240     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
10250     On Error GoTo bad
10260     Set fd = Application.FileDialog(msoFileDialogFilePicker)
10270     fd.Title = "Select ASC files"
10280     fd.ButtonName = "Import"
10290     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
10300     If fd.Show <> -1 Then Exit Sub
10310     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
10320     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
10330     MsgBox RunBatch(paths, parent), vbInformation
10340     Exit Sub
bad:
10350     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
10360     On Error GoTo failed
10370     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
10380     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
10390     Exit Function
failed:
10400     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
