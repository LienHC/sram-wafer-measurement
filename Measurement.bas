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
Private Function linkedColorRanges(sh As Worksheet) As Boolean
    Dim value As Variant
3130     On Error Resume Next
3140     value = sh.Evaluate("WM_LinkedRanges")
3150     If Not IsError(value) Then
3160         If VarType(value) = vbBoolean Then linkedColorRanges = value
    End If
3170     Err.Clear
3180     On Error GoTo 0
End Function
Private Sub mapDisplayFormats(area As Range)
    Dim address As String, rule As FormatCondition
3190     area.NumberFormat = "[>=100]0;[>=1]0.0;0.###############"
3200     address = area.Cells(1, 1).Address(False, False)
3210     Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & ")," & address & "=0)")
3220     rule.NumberFormat = "0": rule.StopIfTrue = False: rule.SetFirstPriority
3230     Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & "),ABS(" & address & ")>0,ABS(" & address & ")<1E-15)")
3240     rule.NumberFormat = "0.0#############E+00": rule.StopIfTrue = False: rule.SetFirstPriority
End Sub
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "", Optional ByVal linked As Boolean = False) As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean
3250     Set areas = mapDataRanges(sh)
3260     For Each area In areas
3270         width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
3280         For first = 1 To area.Rows.Count Step stepRows
3290             rows = Application.Min(stepRows, area.Rows.Count - first + 1)
3300             data = area.Cells(first, 1).Resize(rows, width).Value2
3310             For i = 1 To rows
3320                 For j = 1 To width
3330                     If rows = 1 And width = 1 Then value = data Else value = data(i, j)
3340                     If isNumericCell(value) Then
3350                         If count = 0 Then minimum = value: maximum = value
3360                         If value < minimum Then minimum = value
3370                         If value > maximum Then maximum = value
3380                         count = count + 1
3390                         If Not IsMissing(lower) Then
3400                             found = False
3410                             For band = 1 To UBound(lower)
3420                                 If value >= lower(band) Then
3430                                     If ((kind = "FCNTD" And Not linked) Or band = UBound(lower)) And value <= upper(band) Then found = True
3440                                     If (kind <> "FCNTD" Or linked) And band < UBound(lower) And value < upper(band) Then found = True
                                End If
3450                                 If found Then Exit For
                            Next
3460                             If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
3470             data = Empty
        Next
    Next
3480     mapStatistics = Array(minimum, maximum, count, unmatched)
End Function
Private Function contrastColor(ByVal color As Long) As Long
3490     If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
3500         contrastColor = vbWhite
    Else
3510         contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, numberFormat As String, linked As Boolean
3520     On Error GoTo failed
3530     location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
3540     sh.Calculate
3550     kind = CStr(sh.Evaluate("WM_Kind")): linked = linkedColorRanges(sh)
3560     Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
3570     Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
3580     Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
3590     bands = low.Rows.Count
3600     If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
3610     If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
3620     ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
3630     If stats(2) > 0 Then
3640         For i = 1 To bands
3650             If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
3660             lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
3670             If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
3680             If (kind <> "FCNTD" Or linked) And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
3690             If kind = "FCNTD" Then
3700                 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
3710             If i > 1 Then
3720                 If lower(i) < upper(i - 1) Or (kind = "FCNTD" And Not linked And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
3730         stats = mapStatistics(sh, lower, upper, kind, linked)
3740         For i = 1 To bands: values(i, 1) = lower(i): Next
3750         appliedLow.Value2 = values
3760         For i = 1 To bands: values(i, 1) = upper(i): Next
3770         appliedHigh.Value2 = values
    End If
3780     numberFormat = "General"
3790     For i = 1 To bands
3800         low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3810         high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
3820         tryShrinkToFit low.Cells(i, 1).MergeArea
3830         tryShrinkToFit high.Cells(i, 1).MergeArea
    Next
3840     For Each area In areas
3850         area.FormatConditions.Delete
3860         area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
3870         If kind = "VMIN" Then scaleCells area, True
3880         area.NumberFormat = numberFormat
3890         area.WrapText = False: tryShrinkToFit area
3900         If stats(2) > 0 Then
3910             address = area.Cells(1, 1).Address(False, False)
3920             For i = 1 To bands
3930                 color = labels.Cells(i, 1).Interior.Color
3940                 mode = "<"
3950                 If (kind = "FCNTD" And Not linked) Or i = bands Then mode = "<="
3960                 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
3970                 Set condition = area.FormatConditions.Add(xlExpression, , formula)
3980                 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
3990                 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
4000                 condition.StopIfTrue = True: condition.SetLastPriority
4010                 labels.Cells(i, 1).Font.Color = contrastColor(color)
4020                 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
4030         mapDisplayFormats area
    Next
4040     mode = "[From, To); Color" & bands & " includes To."
4050     If kind = "FCNTD" And Not linked Then mode = "Inclusive From and To (whole counts)."
4060     sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
4070     ApplyMapColorBands = stats(2)
4080     Exit Function
failed:
4090     captureError "ApplyMapColorBands", Erl
4100     Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
4110     If running Then Exit Sub
4120     resetError
4130     runStarted = (CDbl(Date) + Timer / 86400#)
4140     On Error GoTo failed
4150     Set sh = ActiveSheet
4160     count = ApplyMapColorBands(sh)
4170     Exit Sub
failed:
4180     captureError "ApplyMapColors", Erl
4190     detail = errorDetails(): logPath = saveErrorLog(detail)
4200     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double, rangeStart As Double, formula As String, roundDigits As Long
    Dim button As Button, anchor As Range, panel As Range
4210     On Error GoTo panelFailed
4220     location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
4230     palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
4240     If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
4250     Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
4260     panel.Font.Name = "Calibri": panel.Font.Size = 10
4270     panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
4280     tryShrinkToFit panel
4290     sh.Cells(top, 1).Resize(1, 5).Merge
4300     sh.Cells(top, 1).Value2 = "Color ranges"
4310     headerBand sh.Cells(top, 1).Resize(1, 8)
4320     For i = 1 To mapBandCount + 1
4330         sh.Cells(top + i, 1).Resize(1, 2).Merge
4340         sh.Cells(top + i, 3).Resize(1, 2).Merge
4350         sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
4360     sh.Cells(top + 1, 1).Value2 = "Color"
4370     sh.Cells(top + 1, 3).Value2 = "From"
4380     sh.Cells(top + 1, 6).Value2 = "To"
4390     sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
4400     stats = mapStatistics(sh)
4410     If stats(2) > 0 Then
4420         rangeStart = stats(0)
4430         If kind = "FCNTD" Then
4440             step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        Else
4450             step = (stats(1) - stats(0)) / mapBandCount
4460             If step = 0 Then step = Abs(stats(0)) / 100#
4470             If step = 0 Then step = 0.01
        End If
    End If
4480     roundDigits = 15
    If step <> 0 Then
        If Abs(step) < 0.00000000000001 Then roundDigits = Application.Min(308, Int(-Log(Abs(step)) / Log(10#)) + 3)
    End If
    For i = 1 To mapBandCount
4490         row = top + 1 + i
4500         sh.Cells(row, 1).Value2 = "Color" & i
4510         sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
4520         sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
4530         sh.Cells(row, 5).Value2 = "~"
4540         If stats(2) > 0 Then
4550             If i = 1 Then
4560                 sh.Cells(row, 3).Formula = "=MIN(ROUND(" & Trim$(Str$(rangeStart)) & "," & roundDigits & ")," & Trim$(Str$(rangeStart)) & ")"
            Else
4570                 sh.Cells(row, 3).Formula = "=" & sh.Cells(row - 1, 6).Address(False, False)
            End If
4580             formula = "ROUND(" & sh.Cells(row, 3).Address(False, False) & "+" & Trim$(Str$(step)) & "," & roundDigits & ")"
4590             If i = mapBandCount Then formula = "MAX(" & formula & "," & Trim$(Str$(stats(1))) & ")"
4600             sh.Cells(row, 6).Formula = "=" & formula
        End If
4610         sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
4620         sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
4630         sh.Cells(row, 3).MergeArea.NumberFormat = "General"
4640         sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
4650     With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
4660         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
4670     sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
4680     sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
4690     nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
4700     nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
4710     nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
4720     nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
4730     nameMapRange sh, "WM_Panel", panel
4740     nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
4750     nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
4760     sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
4770     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
4780     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_LinkedRanges", RefersTo:="=TRUE"
4790     mapSolidBorders panel
4800     Set anchor = sh.Cells(top, 6).Resize(1, 3)
4810     Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
4820     button.Caption = "Apply Colors"
4830     button.Font.Name = "Calibri": button.Font.Size = 10
4840     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
4850     button.Placement = xlMoveAndSize
4860     ApplyMapColorBands sh
4870     Exit Sub
panelFailed:
4880     captureError "createMapColorPanel", Erl
4890     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
4900     width = xmax - xmin + 1
4910     bandRows = Application.Max(1, 20000 \ (width + 1))
4920     ReDim data(1 To 1, 1 To width + 1)
4930     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
4940     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
4950     Erase data
4960     For yTop = ymax To ymin Step -bandRows
4970         used = Application.Min(bandRows, yTop - ymin + 1)
4980         ReDim data(1 To used, 1 To width + 1)
4990         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
5000         For Each key In chips.Keys
5010             chip = chips(key)
5020             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
5030                 measurement = key & "|" & series
5040                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
5050         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
5060         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
5070         Erase data
5080         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub listBlockHeader(sh As Worksheet, ByRef top As Long, ByVal title As String, headings As Variant)
5090     sh.Cells(top, 1).Resize(1, UBound(headings) + 1).Merge
5100     headerBand sh.Cells(top, 1).MergeArea
5110     sh.Cells(top, 1).Value2 = title
5120     sh.Cells(top, 1).Font.Size = 13
5130     tryShrinkToFit sh.Cells(top, 1).MergeArea
5140     sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1).Value2 = headings
5150     headerBand sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1)
5160     top = top + 2
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, chips As Object, values As Object, ByVal lot As String)
    Dim t As Variant, series As Variant, parts As Variant, key As Variant, chip As Variant, coordinate As Variant
    Dim sh As Worksheet, selectedWafers As Object, coords As Object, headings() As Variant, data() As Variant
    Dim w As Long, i As Long, j As Long, first As Long, count As Long, top As Long, page As Long, batchRows As Long
    Dim waferNumbers() As Long, coordKeys As Variant, xy As String, title As String, baseName As String, kind As String
    Dim fmt As String, precision As Long, value As Variant, a As Variant, started As Boolean
5170     On Error GoTo failed
5180     For Each t In cfg.Keys
5190         started = False: page = 1: baseName = "List T" & t
5200         For Each series In columns.Keys
5210             parts = Split(series, "|")
5220             If parts(1) = CStr(t) Then
5230                 location = "Build " & baseName & " / " & series
5240                 Set selectedWafers = dict(): Set coords = dict(): precision = 3
5250                 kind = parts(2)
5260                 For Each key In chips.Keys
5270                     If values.Exists(key & "|" & series) Then
5280                         chip = chips(key): selectedWafers(CStr(chip(0))) = True
5290                         xy = chip(1) & "|" & chip(2): coords(xy) = Array(chip(1), chip(2))
5300                         value = displayValue(values(key & "|" & series), kind)
5310                         If isNumericCell(value) Then precision = neededDecimals(CDbl(value), precision)
                    End If
                Next
5320                 ReDim headings(0 To selectedWafers.Count + 1), waferNumbers(1 To selectedWafers.Count)
5330                 headings(0) = "X": headings(1) = "Y": j = 0
5340                 For w = 1 To 25
5350                     If selectedWafers.Exists(CStr(w)) Then
5360                         j = j + 1: waferNumbers(j) = w: headings(j + 1) = "#" & Format$(w, "00")
                    End If
                Next
5370                 If Not started Then
5380                     Set sh = sheet(b, baseName): top = 1: started = True
                End If
5390                 If top + 2 > sh.Rows.Count Then
5400                     page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
                End If
5410                 a = cfg(t)
5420                 title = lot & " / TNO " & t & " / WT" & parts(0) & " " & kind
5430                 If Len(present(series)) Then title = title & " [" & present(series) & "]"
5440                 If Len(a(1)) Then title = title & " / " & a(1)
5450                 listBlockHeader sh, top, title, headings
5460                 fmt = "0"
5470                 If kind <> "FCNTD" Then
5480                     If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                End If
5490                 coordKeys = coords.Keys: first = 0
5500                 batchRows = Application.Max(1, 20000 \ (UBound(headings) + 1))
5510                 Do While first < coords.Count
5520                     If top > sh.Rows.Count Then
5530                         page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
5540                         listBlockHeader sh, top, title, headings
                    End If
5550                     count = Application.Min(batchRows, coords.Count - first, sh.Rows.Count - top + 1)
5560                     ReDim data(1 To count, 1 To UBound(headings) + 1)
5570                     For i = 1 To count
5580                         coordinate = coords(coordKeys(first + i - 1))
5590                         data(i, 1) = coordinate(0): data(i, 2) = coordinate(1)
5600                         For j = 1 To selectedWafers.Count
5610                             key = waferNumbers(j) & "|" & coordKeys(first + i - 1) & "|" & series
5620                             If values.Exists(key) Then data(i, j + 2) = displayValue(values(key), kind)
                        Next
                    Next
5630                     sh.Cells(top, 1).Resize(count, UBound(headings) + 1).Value2 = data
5640                     If kind = "VMIN" Then scaleCells sh.Cells(top, 3).Resize(count, selectedWafers.Count), True
5650                     sh.Cells(top, 3).Resize(count, selectedWafers.Count).NumberFormat = fmt
5660                     mapSolidBorders sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
5670                     tryShrinkToFit sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
5680                     top = top + count: first = first + count: Erase data
5690                     progress 0.5, "Writing " & baseName & " " & first & "/" & coords.Count
                Loop
            End If
        Next
    Next
5700     For Each sh In b.Worksheets
5710         If Left$(sh.Name, 6) = "List T" Then
5720             sh.UsedRange.Font.Name = "Calibri"
5730             sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
5740             sh.UsedRange.ColumnWidth = 14: sh.Columns("A:B").ColumnWidth = 6
        End If
    Next
5750     Exit Sub
failed:
5760     captureError "createItemLists", Erl
5770     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function mapBorderSpans(shape As Object, ByVal xmin As Long, ByVal xmax As Long) As Object
    Dim result As Object, byRow As Object, entry As Variant, key As Variant, parts As Variant
    Dim occupied As Object, spans As Collection, x As Long, first As Long, rowKey As String
5780     Set result = dict(): Set byRow = dict()
5790     For Each key In shape.Keys
5800         entry = shape(key): rowKey = CStr(entry(0)) & "|" & CStr(entry(2))
5810         If Not byRow.Exists(rowKey) Then
5820             Set occupied = dict(): byRow.Add rowKey, occupied
        End If
5830         byRow(rowKey)(CStr(entry(1))) = True
    Next
5840     For Each key In byRow.Keys
5850         parts = Split(key, "|")
5860         If Not result.Exists(parts(0)) Then
5870             Set spans = New Collection: result.Add parts(0), spans
        End If
5880         Set occupied = byRow(key): Set spans = result(parts(0))
5890         x = xmin
5900         Do While x <= xmax
5910             If occupied.Exists(CStr(x)) Then
5920                 first = x
5930                 Do
5940                     x = x + 1
5950                     If x > xmax Then Exit Do
5960                     If Not occupied.Exists(CStr(x)) Then Exit Do
                Loop
5970                 spans.Add Array(CLng(parts(1)), first, x - first)
            Else
5980                 x = x + 1
            End If
        Loop
    Next
5990     Set mapBorderSpans = result
End Function
Private Sub tryShrinkToFit(target As Range)
    ' Optional display formatting must never prevent valid data output.
    ' Do not set this property across mixed merged cells: Excel may merge them.
    Dim merged As Variant, displayRange As Range
6000     On Error Resume Next
6010     merged = target.MergeCells
6020     If Err.Number <> 0 Then GoTo done
6030     If IsNull(merged) Then GoTo done
6040     Set displayRange = target
6050     If merged Then
6060         Set displayRange = target.Cells(1, 1).MergeArea
6070         If target.CountLarge > 1 Then
6080             If displayRange.Address <> target.Address Then GoTo done
        End If
    End If
6090     displayRange.ShrinkToFit = True
done:
6100     Err.Clear
6110     On Error GoTo 0
End Sub
Private Sub mapOuterFrame(target As Range)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
        With target.Borders(edge)
            .Weight = xlMedium: .LineStyle = xlContinuous: .Color = RGB(89, 89, 89)
        End With
    Next
End Sub
Private Sub mapSolidBorders(target As Range)
6120     With target.Borders
6130         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
End Sub
Private Sub applyMapBorders(sh As Worksheet, spans As Collection, ByVal top As Long, ByVal left As Long, ByVal xmin As Long, ByVal ymax As Long)
    Dim span As Variant, block As Range, batch As Range, count As Long
6140     For Each span In spans
6150         Set block = sh.Cells(top + 2 + ymax - span(0), left + 1 + span(1) - xmin).Resize(1, span(2))
6160         If batch Is Nothing Then Set batch = block Else Set batch = Application.Union(batch, block)
6170         count = count + 1
6180         If count = 64 Then
6190             With batch.Borders
6200                 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
            End With
6210             Set batch = Nothing: count = 0
        End If
    Next
6220     If Not batch Is Nothing Then
6230         With batch.Borders
6240             .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
        End With
    End If
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
6250     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
6260     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
6270     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
6280     Set present = dict(): Set columns = dict()
6290     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
6300     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
6310     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
6320     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
6330     For i = 1 To files.Count
6340         f = files(i)
6350         If Left$(CStr(f(1)), 6) = lot Then
6360             phase = wt(files, i): phases.Add CStr(i), phase
6370             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
6380     records.ResetRead
6390     Do While records.ReadNext(r)
6400         If phases.Exists(CStr(r(0))) Then
6410             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
6420             location = "Validate " & f(0) & " line " & r(5)
6430             chip = f(2) & "|" & r(2) & "|" & r(3)
6440             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
6450             chips(chip) = Array(f(2), r(2), r(3))
6460             series = phase & "|" & r(1) & "|" & r(7)
6470             key = chip & "|" & series
6480             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
6490             present(series) = r(8)
6500             seen(r(0) & "|" & r(1)) = True: unit = r(8)
6510             If values.Exists(key) Then
6520                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
6530             values(key) = r(4)
6540             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
6550             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
6560             If r(2) < xmin Then xmin = r(2)
6570             If r(2) > xmax Then xmax = r(2)
6580             If r(3) < ymin Then ymin = r(3)
6590             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
6600     For Each k In chips.Keys
6610         shape(k) = chips(k)
    Next
6620     For Each id In phases.Keys
6630         f = files(CLng(id))
6640         If chipCounts(f(2)) > 0 Then
6650             For Each coordinate In f(5).Keys
6660                 xyParts = Split(coordinate, "|")
6670                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
6680     For Each k In shape.Keys
6690         geometry = shape(k)
6700         If geometry(1) < xmin Then xmin = geometry(1)
6710         If geometry(1) > xmax Then xmax = geometry(1)
6720         If geometry(2) < ymin Then ymin = geometry(2)
6730         If geometry(2) > ymax Then ymax = geometry(2)
    Next
6740     For Each id In phases.Keys
6750         For Each t In cfg.Keys
6760             If Not seen.Exists(id & "|" & t) Then
6770                 f = files(CLng(id))
6780                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
6790                 skipped = skipped + 1
            End If
        Next
    Next
6800     For phase = 1 To nwt
6810         For Each t In cfg.Keys
6820             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
6830                 key = phase & "|" & t & "|" & kind
6840                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
6850     If notes.Count > 1 Then
6860         Set warnings = sheet(b, "Import Warnings")
6870         writeRows warnings, notes, 1, 5
6880         headerBand warnings.Range("A1:E1")
6890         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
6900     width = xmax - xmin + 1: height = ymax - ymin + 1
6910     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
6920     For w = 1 To 25
6930         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
6940         count = chipCounts(w)
6950         For phase = 1 To nwt
6960             For Each id In phases.Keys
6970                 f = files(CLng(id))
6980                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
6990         If count = 0 Then GoTo nextWafer
7000         waferCount = waferCount + 1
7010         Set sh = sheet(b, "#" & Format$(w, "00"))
7020         sh.Range("A1:C1").Merge
7030         headerBand sh.Cells(1, 1).MergeArea
7040         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
7050         sh.Range("A4:B4").Value2 = Array("X", "Y")
7060         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
7070         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
7080         For Each series In columns.Keys
7090             parts = Split(series, "|"): t = parts(1): kind = parts(2)
7100             a = cfg(t): col = columns(series): unit = present(series)
7110             sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
7120             If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
7130             sh.Cells(4, col).Value2 = CLng(t)
7140             If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
7150             If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
7160         For phase = 1 To nwt
7170             sh.Cells(2, 2 + phase).Value2 = "WT" & phase
7180             sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
        Dim waferPhases As Object, phaseSummary As String
7190         Set waferPhases = dict(): phaseSummary = ""
7200         For Each id In phases.Keys
7210             f = files(CLng(id))
7220             If f(2) = w Then waferPhases(CStr(phases(id))) = True
        Next
7230         For phase = 1 To nwt
7240             If waferPhases.Exists(CStr(phase)) Then
7250                 If Len(phaseSummary) Then phaseSummary = phaseSummary & " / "
7260                 phaseSummary = phaseSummary & "WT" & phase
            End If
        Next
7270         sh.Range("A2:C2").ClearContents: sh.Range("A2:C2").Merge
7280         sh.Range("A2").Value2 = phaseSummary
7290         headerBand sh.Range("A2:C2")
7300         rr = 0
7310         For Each k In chips.Keys
7320             entry = chips(k)
7330             If entry(0) = w Then
7340                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
7350                 For Each id In phases.Keys
7360                     f = files(CLng(id))
7370                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
7380                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
7390                 For Each series In columns.Keys
7400                     key = k & "|" & series
7410                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
7420                 If rr = batchRows Then
7430                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
7440                     written = written + rr: rr = 0: Erase body
7450                     If written < count Then
7460                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
7470                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
7480         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
7490         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
7500         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
7510         sh.UsedRange.ColumnWidth = 14
7520         sh.Columns("A:B").ColumnWidth = 6
7530         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
7540         sh.Cells(4, 1).Resize(count + 1, 2 + columns.Count + nwt).AutoFilter
nextWafer:
    Next
7550     createItemLists b, cfg, columns, present, chips, values, lot
    Dim borderSpans As Object: Set borderSpans = mapBorderSpans(shape, xmin, xmax)
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
7560     For Each series In columns.Keys
7570             mapNumber = mapNumber + 1
7580             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
7590             Set mapWafers = dict()
7600             For Each k In chips.Keys
7610                 entry = chips(k)
7620                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
7630             mapCount = mapWafers.Count
7640             mapColumns = Application.Min(5, mapCount): slot = 0
7650             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
7660             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
7670             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
7680             Set mp = sheet(b, mapName)
7690             location = "Build map " & mp.Name & " / LOT " & lot
7700             mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
7710             headerBand mp.Range("A1").MergeArea
7720             mp.Rows(1).RowHeight = 30
7730             mp.Range("A1").Font.Size = 26
7740     tryShrinkToFit mp.Range("A1")
7750     mapSolidBorders mp.Range("A1").MergeArea
7760             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
7770             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
7780             For orderIndex = 1 To 25
7790                 w = order(orderIndex)
7800                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
7810                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

7820                 slot = slot + 1
7830                 mp.Cells(row, col).Resize(1, width + 1).Merge
7840                 headerBand mp.Cells(row, col).MergeArea
7850                 mp.Cells(row, col).MergeArea.Font.Size = 26
7860                 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
7870                 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
7880                 tryShrinkToFit mp.Cells(row, col).MergeArea
7890                 mp.Rows(row).RowHeight = 30
7900                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
7910                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
7920                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
7930                 tryShrinkToFit mp.Cells(row + 1, col).Resize(1, width + 1)
7940                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
7950                 tryShrinkToFit mp.Cells(row + 1, col).Resize(height + 1, 1)
7960     mapSolidBorders mp.Cells(row, col).MergeArea
7970     mapSolidBorders mp.Cells(row + 1, col).Resize(1, width + 1)
7980     mapSolidBorders mp.Cells(row + 1, col).Resize(height + 1, 1)
7990     applyMapBorders mp, borderSpans(CStr(w)), row, col, xmin, ymax
8000                 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
8010     For i = 0 To mapCount - 1
        row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
        mapOuterFrame mp.Cells(row, col).Resize(height + 2, width + 1)
    Next
            With mp.UsedRange
8020                 .Font.Name = "Calibri"
8030                 .Columns.ColumnWidth = 3.63
            End With
8040             For i = 0 To mapColumns - 1
8050                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 2.75
            Next
8060             For i = 0 To (mapCount - 1) \ mapColumns
8070                 row = 2 + i * (height + 2)
8080                 mp.Rows(row + 1).RowHeight = 15
8090                 mp.Rows(row + 1).Font.Size = 11
8100                 mp.Rows(row + 2).Resize(height).RowHeight = 16
8110                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
8120     For i = 0 To mapCount - 1
8130         row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
8140         mp.Cells(row + 2, col).Resize(height).Font.Size = 11
    Next
8150             createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
8160             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
8170     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
8180     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
8190     audit.CloseStore
8200     Set audit = Nothing
8210     For Each sh In b.Worksheets
8220         sh.Rows(1).Font.Bold = True
    Next
8230     location = "Format source tables"
8240     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
8250     raw.Columns("A").ColumnWidth = 45
8260     raw.Columns("B:H").ColumnWidth = 14
8270     raw.Columns("I").ColumnWidth = 60
8280     raw.Columns("J").ColumnWidth = 16
8290     With info
8300         .Range("A1:E1").Merge
8310         .Range("A1").Value2 = "LOT ID / WT Information"
8320         headerBand .Range("A1:E1")
8330         .Range("A1").Font.Size = 16
8340         .Rows(1).RowHeight = 32
8350         .Range("A2:E2").Merge
8360         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
8370         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
8380         .Rows(2).RowHeight = 24
8390         headerBand .Range("A4:E4")
8400         .Columns("A:C").ColumnWidth = 14
8410         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
8420         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
8430         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
8440         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
8450         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
8460     headerBand ix.Range("A1:G1")
8470     headerBand raw.Range("A1:J1")
8480     info.Activate
8490     Exit Sub
reportFailed:
8500     captureError "report", Erl
8510     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
8520     Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
8530     oldAlerts = Application.DisplayAlerts
8540     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
8550     resetError
8560     location = "Initialize import"
8570     running = True
8580     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
8590     Application.DisplayStatusBar = True
8600     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0: lastFraction = 0
8610     On Error GoTo bad
8620     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
8630     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
8640     progress 0, "Validating Config", True
8650     fileTotal = paths.Count: fileNumber = 0
8660     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
8670     For Each p In paths
8680         fileNumber = fileNumber + 1
8690         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
8700         readASC CStr(p), cfg, files, records, chunk
8710         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
8720     location = "Create output folder: " & parent
8730     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
8740     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
8750     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
8760     lotTotal = lots.Count: lotNumber = 0

8770     For Each lot In lots.Keys
8780         lotNumber = lotNumber + 1
8790         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
8800         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
8810         b.Styles("Normal").Font.Name = "Calibri"
8820         b.Styles("Normal").Font.Size = 11
8830         b.Styles("Normal").HorizontalAlignment = xlCenter
8840         b.Styles("Normal").VerticalAlignment = xlCenter
8850         report b, CStr(lot), cfg, files, records, skipped, order
8860         prefix = ""
8870         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
8880         If prefix <> "" Then
8890             For Each sh In b.Worksheets
8900                 sh.Name = prefix & sh.Name
            Next
8910             For Each sh In b.Worksheets
8920                 If logicalName(sh.Name) = "Raw Continuation" Then
8930                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8940                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
8950             Set sh = b.Worksheets(prefix & "Import Index")
8960             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
8970                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
8980         If combined Is Nothing Then
8990             Set combined = b: Set b = Nothing
        Else
9000             location = "Copy LOT " & lot & " into combined report"
9010             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
9020             b.Close False: Set b = Nothing
        End If
    Next
9030     records.CloseStore
9040     Set records = Nothing
9050     SortMapSheets combined
9060     pcs = 0: maxWT = 0
9070     For Each sh In combined.Worksheets
9080         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
9090     For fileIndex = 1 To files.Count
9100         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
9110     f = files(1): safe = Left$(CStr(f(1)), 6)
9120     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
9130         safe = Replace(safe, ch, "_")
    Next
9140     wtLabel = "WT1"
9150     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
9160     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
9170     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
9180     progress 0.97, "Saving combined report", True
9190     location = "Save combined report: " & fs.BuildPath(stage, reportName)
9200     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
9210     FreezeReportPanes combined
9220     combined.Save
9230     reportNames.Add reportName
9240     combined.Close False: Set combined = Nothing
9250     location = "Publish report folder: " & dest
9260     fs.MoveFolder stage, dest: stage = ""
9270     If openReports Then
9280         For Each reportPath In reportNames
9290             progress 0.99, "Opening " & reportPath, True
9300             On Error Resume Next
9310             Err.Clear
9320             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
9330             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
9340             On Error GoTo bad
        Next
    End If
9350     progress 1, "Complete", True
9360     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
9370     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
9380     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9390     running = False
9400     Application.ScreenUpdating = oldScreen
9410     Exit Function
bad:
9420     captureError "RunBatch", Erl
9430     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
9440     msg = msg & vbCrLf & "Error log: " & logPath
9450     lastFailure = msg
9460     On Error Resume Next
9470     records.CloseStore
9480     Set records = Nothing
9490     If Not b Is Nothing Then b.Close False
9500     If Not combined Is Nothing Then combined.Close False
9510     Application.DisplayAlerts = oldAlerts
9520     If Len(stage) Then
9530         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
9540     Application.ScreenUpdating = oldScreen
9550     Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
9560     running = False
9570     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
9580     logicalName = name
9590     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
9600     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
9610     Set win = book.Windows(1)
9620     For Each sh In book.Worksheets
9630         freezeRows = 1: freezeColumns = 0
9640         If Left$(logicalName(sh.Name), 1) = "#" Then
9650             freezeRows = 4: freezeColumns = 2
9660             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
9670                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
9680                 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
9690             freezeRows = 2: freezeColumns = 2
        ElseIf logicalName(sh.Name) = "Import Info" Then
9700             freezeRows = 4
        End If
        ' Pane settings are optional display features.
9710         On Error Resume Next
9720         book.Activate
9730         sh.Activate
9740         Set win = Application.ActiveWindow
9750         win.View = xlNormalView
9760         win.WindowState = xlNormal
9770         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
9780         If win.FreezePanes Then win.FreezePanes = False
9790         win.SplitColumn = freezeColumns
9800         win.SplitRow = freezeRows
9810         win.FreezePanes = True
9820         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
9830             win.Zoom = 100
9840             sh.Range("A2").Select
9850             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
9860         On Error GoTo 0
    Next
9870     book.Worksheets(1).Activate
9880     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
9890     For Each sh In book.Worksheets
9900         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9910         If Not m Is Nothing Then
9920             position = maps.Count + 1
9930             For i = 1 To maps.Count
9940                 Set candidate = maps(i)
9950                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
9960                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
9970                     position = i: Exit For
                End If
9980                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
9990                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
10000                         position = i: Exit For
                    End If
10010                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
10020                         position = i: Exit For
                    End If
                End If
            Next
10030             If position <= maps.Count Then
10040                 maps.Add sh, Before:=position
            Else
10050                 maps.Add sh
            End If
        End If
    Next
    Dim wafers As New Collection, lists As New Collection
10060     For Each sh In book.Worksheets
10070         If Left$(logicalName(sh.Name), 1) = "#" Then wafers.Add sh
10080         If Left$(logicalName(sh.Name), 6) = "List T" Then lists.Add sh
    Next
10090     For Each sh In wafers
10100         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
10110     For i = 1 To maps.Count
10120         Set sh = maps(i)
10130         For Each button In sh.Buttons
10140             If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
        Next
10150         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
10160     For Each sh In lists
10170         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
10180     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log")
10190         For Each sh In book.Worksheets
10200             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
10210                 logs.Add sh
            End If
        Next
    Next
10220     For Each sh In logs
10230         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
10240     book.Worksheets(1).Activate
10250     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
10260     If running Then Exit Sub
10270     resetError
10280     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
10290     On Error GoTo bad
10300     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
10310     For Each book In Application.Workbooks
10320         eligible = False
10330         For Each sh In book.Worksheets
10340             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
10350         If eligible Then total = total + SortMapSheets(book)
    Next
10360     Application.ScreenUpdating = oldScreen
10370     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
10380     Exit Sub
bad:
10390     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
10400     Application.ScreenUpdating = oldScreen
10410     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
10420     On Error GoTo bad
10430     Set fd = Application.FileDialog(msoFileDialogFilePicker)
10440     fd.Title = "Select ASC files"
10450     fd.ButtonName = "Import"
10460     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
10470     If fd.Show <> -1 Then Exit Sub
10480     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
10490     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
10500     MsgBox RunBatch(paths, parent), vbInformation
10510     Exit Sub
bad:
10520     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
10530     On Error GoTo failed
10540     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
10550     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
10560     Exit Function
failed:
10570     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
