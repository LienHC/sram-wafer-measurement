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
Private Sub restoreStatus(ByVal saved As Variant)
470     On Error Resume Next
480     If IsEmpty(saved) Or VarType(saved) = vbBoolean Or UCase$(Trim$(CStr(saved))) = "FALSE" Then
490         Application.StatusBar = False
500         If VarType(Application.StatusBar) = vbString Then
510             If UCase$(Trim$(CStr(Application.StatusBar))) = "FALSE" Then Application.StatusBar = vbNullString
        End If
    Else
520         Application.StatusBar = saved
    End If
530     Err.Clear
540     On Error GoTo 0
End Sub
Private Function listRefreshButton(sh As Worksheet) As Button
    Dim button As Button, top As Double, left As Double
550     top = sh.UsedRange.Top + sh.UsedRange.Height + 6
560     If sh.UsedRange.Rows.Count > 5000 Then top = 0: left = sh.UsedRange.Left + sh.UsedRange.Width + 12
570     For Each button In sh.Buttons
580         If button.Caption = "Refresh Box Plots" Then
590             button.Top = top: button.Left = left: Set listRefreshButton = button: Exit Function
        End If
    Next
600     Set button = sh.Buttons.Add(left, top, 180, 26)
610     button.Caption = "Refresh Box Plots": button.Font.Name = "Calibri": button.Font.Size = 10: button.Font.Bold = True
620     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RefreshListBoxPlots"
630     button.Placement = xlFreeFloating
640     Set listRefreshButton = button
End Function
Public Function CreateListBoxPlots(book As Workbook, Optional ByVal filter As String = "") As Long
    Dim sources As New Collection, source As Worksheet, sh As Worksheet, info As Worksheet, target As Range
    Dim data As Variant, i As Long, prefix As String, baseName As String, plotKey As String, tops As Object
    Dim button As Button, top As Double, count As Long, stepNumber As Long
650     On Error GoTo failed
660     Set tops = dict()
670     For Each source In book.Worksheets
680         If logicalName(source.Name) = "Import Index" Then sources.Add source
    Next
690     For Each source In sources
700         prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
710         data = source.Range("A1").Resize(source.Cells(source.Rows.Count, 1).End(xlUp).Row, 7).Value2
720         For i = 2 To UBound(data, 1)
730             baseName = prefix & "List T" & data(i, 2)
740             If filter = "" Or filter = baseName Then
750                 Set target = indexListTarget(book, baseName, CLng(data(i, 1)), CStr(data(i, 3)))
760                 If target Is Nothing Then fail "List chart anchor missing: " & baseName
770                 Set sh = target.Worksheet
780                 If Not tops.Exists(sh.Name) Then
790                     Set button = listRefreshButton(sh): tops(sh.Name) = button.Top + button.Height + 18
                End If
800                 top = tops(sh.Name): plotKey = "WT" & data(i, 1) & "_" & data(i, 3)
810                 stepNumber = stepNumber + 1
820                 progress 0.96, "Generating List Box Plot " & stepNumber & ": " & baseName & " " & plotKey, True
830                 sourceRecord = "": sourceLine = 0: sourceTNO = CStr(data(i, 2)): sourceFile = prefix & "Import Info (aggregated List data)"
840                 count = BuildListBoxPlot(sh, baseName, plotKey, CStr(target.Value2), CStr(data(i, 3)), CStr(data(i, 4)), top, listRefreshButton(sh).Left)
850                 If count > 0 Then
860                     tops(sh.Name) = sh.ChartObjects("BP_" & plotKey).Top + sh.ChartObjects("BP_" & plotKey).Height + 18
870                     CreateListBoxPlots = CreateListBoxPlots + 1
                End If
880                 progress 0.96, "Completed List Box Plot " & stepNumber & ": " & baseName, True
            End If
        Next
    Next
890     Exit Function
failed:
900     captureError "CreateListBoxPlots", Erl
910     Err.Raise errorCode, errorSource, errorDescription
End Function
Private Sub refreshOutputPlotLinks(book As Workbook)
    Dim output As Worksheet, source As Worksheet, plot As ChartObject, row As Long, address As String, sheetName As String, key As String
920     On Error Resume Next
930     Set output = book.Worksheets("Index")
940     Err.Clear
950     On Error GoTo 0
960     If output Is Nothing Then Exit Sub
970     For row = 5 To output.Cells(output.Rows.Count, 1).End(xlUp).Row
980         If output.Cells(row, 2).Hyperlinks.Count > 0 Then
990             address = output.Cells(row, 2).Hyperlinks(1).SubAddress
1000             sheetName = Left$(address, InStrRev(address, "!") - 1)
1010             If Left$(sheetName, 1) = "'" Then sheetName = Mid$(sheetName, 2, Len(sheetName) - 2)
1020             sheetName = Replace(sheetName, "''", "'")
1030             Set source = book.Worksheets(sheetName): Set plot = Nothing
1040             key = "BP_" & output.Cells(row, 5).Value2 & "_" & output.Cells(row, 6).Value2
1050             On Error Resume Next
1060             Set plot = source.ChartObjects(key)
1070             Err.Clear
1080             On Error GoTo 0
1090             output.Cells(row, 10).Hyperlinks.Delete
1100             If plot Is Nothing Then
1110                 output.Cells(row, 10).Value2 = "No numeric data"
            Else
1120                 indexLink output, row, 10, plot.TopLeftCell, "Open Plot"
            End If
        End If
    Next
End Sub
Public Sub RefreshListBoxPlots()
    Dim sh As Worksheet, selected As Object, count As Long, saved As Variant, detail As String, logPath As String
1130     If running Then Exit Sub
1140     resetError
1150     runStarted = CDbl(Date) + Timer / 86400#
1160     saved = Application.StatusBar
1170     On Error GoTo failed
1180     Set sh = ActiveSheet: Set selected = match(sh.Name, "^(L\d+_)?List T\d+")
1190     If selected Is Nothing Then
1200         MsgBox "Select a List sheet to refresh its Box Plots.", vbInformation, "Box Plot"
1210         Exit Sub
    End If
1220     count = CreateListBoxPlots(sh.Parent, selected.Value)
1230     refreshOutputPlotLinks sh.Parent
1240     sh.Activate
1250     restoreStatus saved
1260     Exit Sub
failed:
1270     detail = errorDetails(): logPath = saveErrorLog(detail)
1280     restoreStatus saved
1290     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Box Plot Error"
End Sub
Private Sub progress(ByVal fraction As Double, ByVal stageName As String, Optional ByVal force As Boolean = False)
    Dim filled As Long, statusText As String
1300     If Not running Then Exit Sub
1310     If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Or Len(CStr(Application.StatusBar)) = 0 Then force = True
1320     If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
1330     lastProgress = CDbl(Date) + Timer / 86400#
1340     fraction = Application.Max(lastFraction, Application.Min(1, Application.Max(0, fraction)))
1350     lastFraction = fraction
1360     filled = Int(fraction * 20)
1370     statusText = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
1380     Application.StatusBar = statusText
1390     DoEvents
1400     If VarType(Application.StatusBar) = vbBoolean Or UCase$(CStr(Application.StatusBar)) = "FALSE" Then Application.StatusBar = statusText
End Sub
Private Function dict() As Object
1410     Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
1420     Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
1430     If cache Is Nothing Then Set cache = dict()
1440     If Not cache.Exists(pattern) Then
1450         Set rx = CreateObject("VBScript.RegExp")
1460         rx.pattern = pattern: rx.IgnoreCase = True
1470         cache.Add pattern, rx
    End If
1480     Set hits = cache(pattern).Execute(s)
1490     If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
1500     If label = "LOTID|LOT" Then
1510         If InStr(1, s, "LOT", vbTextCompare) = 0 Then Exit Function
    Else
1520         If InStr(1, s, label, vbTextCompare) = 0 Then Exit Function
    End If
1530     Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
1540     If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
1550     If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
1560     integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
1570     Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
1580     For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
1590         location = "Config row " & r
1600         If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
1610             k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
1620             u = UCase$(Trim$(sh.Cells(r, 2).Value2))
1630             nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
1640             If d.Exists(k) Then
1650                 prior = d(k)
1660                 If prior(1) = "" Then prior(1) = nm
1670                 If u <> "" Then
1680                     If prior(0) = "" Then
1690                         prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
1700                         prior(3) = r
                    End If
                End If
1710                 d(k) = prior
            Else
1720                 d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
1730     If d.Count = 0 Then fail "No configured TNO"
1740     Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As RecordStore, ByVal chunk As Long)
    Dim ascStream As Object, fs As Object, buf As String, tail As String, p As Long, ln As Long
    Dim bytes As Double, consumed As Double
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
1750     On Error GoTo bad
1760     location = "Open " & path
1770     Set fs = CreateObject("Scripting.FileSystemObject")
1780     bytes = fs.GetFile(path).Size
1790     Set ascStream = fs.OpenTextFile(path, 1, False, 0)
1800     Do While Not ascStream.AtEndOfStream
1810         buf = ascStream.Read(chunk): consumed = consumed + Len(buf): tail = tail & buf
1820         progress 0.5 * ((fileNumber - 1) + Application.Min(1, consumed / Application.Max(1, bytes))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
1830         p = InStr(tail, vbLf)
1840         Do While p > 0
1850             line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
1860             ln = ln + 1
1870             parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1880             p = InStr(tail, vbLf)
        Loop
    Loop
1890     If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
1900     ascStream.Close: Set ascStream = Nothing
1910     If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
1920     Set m = match(st, "^[A-Za-z_-]*(\d+)$")
1930     If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
1940     rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
1950     Exit Sub
bad:
1960     captureError "readASC", Erl
1970     On Error Resume Next
1980     If Not ascStream Is Nothing Then ascStream.Close
1990     On Error GoTo 0
2000     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As RecordStore, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
2010     On Error GoTo parseFailed
2020     sourceFile = path: sourceLine = ln: sourceRecord = s
2030     location = "Parse " & path & " line " & ln
    Dim original As String: original = s
2040     k = field(s, "LOTID|LOT")
2050     If k <> "" Then
2060         If lot <> "" And k <> lot Then fail "LOT changes within file"
2070         lot = k
    End If
2080     k = field(s, "WNO")
2090     If k <> "" Then
2100         k = integerKey(k)
2110         If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
2120         w = k
    End If
2130     k = field(s, "STEP")
2140     If k <> "" Then
2150         If st <> "" And st <> k Then fail "STEP changes within file"
2160         st = k
    End If
2170     If InStr(1, s, "TNO", vbTextCompare) > 0 Then
2180     Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
2190     If Not m Is Nothing Then
2200         t = integerKey(m.SubMatches(0)): x = "": y = ""
2210         s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
2220         fail "Malformed section TNO"
    End If
    End If
2230     sourceTNO = t
2240     If t = "1000" Then
2250         If field(s, "CATLST") <> "" Then
2260         k = field(s, "X"): If k <> "" Then x = k
2270         k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
2280         bits = field(s, "CATLST")
2290         If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
2300         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
2310         coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
2320         If category > 0 Then
2330             If categories.Exists(coord) Then
2340                 If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
2350             categories(coord) = category
        End If
2360         Exit Sub
        End If
    End If
2370     If Not cfg.Exists(t) Then Exit Sub
2380     k = field(s, "TNO")
2390     If k <> "" Then
2400         If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
2410     k = field(s, "X"): If k <> "" Then x = k
2420     k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
2430     If labels Is Nothing Then
2440         Set labels = CreateObject("VBScript.RegExp")
2450         labels.Global = True: labels.IgnoreCase = True
2460         labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
2470     For Each hit In labels.Execute(s)
2480         tag = UCase$(hit.SubMatches(0))
2490         tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
2500         u = ""
2510         Select Case tag
        Case "CURRENT"
2520             Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
2530             a = cfg(t)
2540             If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
2550             Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
2560             If m Is Nothing Then
2570                 If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
2580                     fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
2590                 v = "-"
            Else
2600                 v = Val(m.SubMatches(0))
2610                 If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
2620                 If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
2630             Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
2640             If m Is Nothing Then
2650                 If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
2660                 v = "-"
            Else
2670                 v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
2680             Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
2690             u = "V"
2700             If m Is Nothing Then
2710                 If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
2720                 v = "-"
            Else
2730                 v = Val(m.SubMatches(0))
2740                 If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
2750         If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
2760         rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
2770     Exit Sub
parseFailed:
2780     captureError "parseLine", Erl
2790     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
2800     location = "Create sheet " & n
2810     Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As RecordStore, ByVal top As Long, ByVal width As Long)
    Const batchSize As Long = 2000
    Const maxText As Long = 32767
    Dim data() As Variant, a As Variant, header As Variant, j As Long
    Dim used As Long, count As Long, processed As Long, destRow As Long, page As Long
    Dim text As String, part As Long, partCount As Long, overflow As New RecordStore, extra As Worksheet
    Dim baseName As String, recordTable As Boolean, rowLimit As Long
2820     On Error GoTo writeFailed
2830     baseName = sh.Name: recordTable = logicalName(baseName) = "Records"
2840     rowLimit = sh.Rows.Count: destRow = top: page = 1
2850     location = "Prepare " & baseName & " total rows=" & records.Count & " columns=" & width & " / sheet limit=" & rowLimit
2860     If records.Count = 0 Then Exit Sub
2870     If top < 1 Or top > rowLimit Or width < 1 Or width > sh.Columns.Count Then fail "Invalid output range: " & baseName
2880     If Not recordTable And Left$(logicalName(baseName), 6) <> "List T" And top + CDbl(records.Count) - 1 > rowLimit Then fail "Output range exceeds Excel limits: " & baseName & "; rows=" & records.Count & "; first row=" & top & "; limit=" & rowLimit
2890     header = records.Header
2900     records.ResetRead
2910     Do While records.ReadNext(a)
2920         If destRow > rowLimit Then
2930             page = page + 1
2940             Set sh = sheet(sh.Parent, baseName & " " & page)
2950             sh.Columns("I").NumberFormat = "@"
2960             sh.Range("A1").Resize(1, width).Value2 = header
2970             headerBand sh.Range("A1").Resize(1, width)
2980             sh.Columns("A").ColumnWidth = 45: sh.Columns("B:H").ColumnWidth = 14
2990             sh.Columns("I").ColumnWidth = 60: sh.Columns("J").ColumnWidth = 16
3000             destRow = 2
        End If
3010         If used = 0 Then
3020             count = Application.Min(batchSize, records.Count - processed, rowLimit - destRow + 1)
3030             ReDim data(1 To count, 1 To width)
3040             location = "Write " & sh.Name & " output rows " & destRow & "-" & destRow + count - 1 & " / total source rows=" & records.Count
        End If
3050         used = used + 1
3060         If recordTable And processed > 0 Then
3070             sourceFile = CStr(a(0)): sourceLine = CLng(a(1)): sourceTNO = CStr(a(3))
3080             sourceRecord = CStr(a(8))
        End If
3090         For j = 1 To width
3100             data(used, j) = a(j - 1)
3110             If VarType(data(used, j)) = vbString Then
3120                 text = data(used, j)
3130                 If Len(text) > maxText Then
3140                     If Not recordTable Or j <> 9 Then fail "Text exceeds Excel cell limit at " & sh.Name & "!" & sh.Cells(destRow + used - 1, j).Address
3150                     data(used, j) = Left$(text, maxText)
3160                     partCount = (Len(text) - 1) \ maxText + 1
3170                     For part = 2 To partCount
3180                         overflow.Add Array(destRow + used - 1, a(0), a(1), part, partCount, Mid$(text, (part - 1) * maxText + 1, maxText), sh.Name)
                    Next
                End If
            End If
        Next
3190         processed = processed + 1
3200         If used = count Then
3210             sh.Cells(destRow, 1).Resize(used, width).Value2 = data
3220             destRow = destRow + used: used = 0: Erase data
3230             progress 0.5 + 0.45 * (lotNumber - 1) / Application.Max(1, lotTotal), "Writing " & sh.Name & " " & processed & "/" & records.Count
        End If
    Loop
3240     If overflow.Count > 0 Then
3250         Set extra = sheet(sh.Parent, "Raw Continuation")
3260         extra.Columns("F:G").NumberFormat = "@"
3270         extra.Range("A1:G1").Value2 = Array("Records row", "Source ASC", "ASC line", "Part", "Total parts", "Raw text continuation", "Records sheet")
3280         writeRows extra, overflow, 2, 7
3290         headerBand extra.Range("A1:G1")
3300         extra.Columns("A:E").ColumnWidth = 20
3310         extra.Columns("F").ColumnWidth = 60
3320         extra.Columns("G").ColumnWidth = 20
    End If
3330     Exit Sub
writeFailed:
3340     captureError "writeRows", Erl
3350     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
3360     Set steps = dict()
3370     a = files(idx): wt = 1
3380     For i = 1 To files.Count
3390         b = files(i)
3400         If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
3410     If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
3420     For Each stepNumber In steps.Keys
3430         If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

3440     If specials Then
3450         r.NumberFormat = "General"
3460         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
3470         c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
3480         Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
3490         c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
3500     If mapScale Then
3510         Set sc = r.FormatConditions.AddColorScale(2)
3520         sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
3530         sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
3540         sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
3550     displayValue = value
3560     If kind = "VMIN" And IsNumeric(value) Then
3570         If value = -99.99 Then displayValue = "-"
3580         If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
3590     r.Interior.Color = RGB(23, 50, 77)
3600     r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
3610     Set used = dict()
3620     For r = 1 To 25
3630         location = "Config row " & r + 4 & " / Map order"
3640         text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
3650         If Left$(text, 1) = "#" Then text = Mid$(text, 2)
3660         If text <> "" Then
3670             n = CLng(integerKey(text))
3680             If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
3690             If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
3700             used.Add CStr(n), r + 4
3710             count = count + 1: result(count) = n
        End If
    Next
3720     For r = 1 To 25
3730         If result(r) = 0 Then
3740             For n = 1 To 25
3750                 If Not used.Exists(CStr(n)) Then
3760                     count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
3770     waferOrder = result
End Function
Private Sub nameMapRange(sh As Worksheet, ByVal label As String, target As Range)
3780     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!" & label, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & target.Address
End Sub
Private Function mapDataRanges(sh As Worksheet) As Collection
    Dim result As New Collection, entry As Name, label As String
3790     For Each entry In sh.Names
3800         label = Mid$(entry.Name, InStrRev(entry.Name, "!") + 1)
3810         If label Like "WM_Data_*" Then result.Add entry.RefersToRange
    Next
3820     If result.Count = 0 Then fail "No map data ranges found. Import this report with the current tool."
3830     Set mapDataRanges = result
End Function
Private Function isNumericCell(ByVal value As Variant) As Boolean
3840     If IsError(value) Or IsEmpty(value) Then Exit Function
3850     If VarType(value) = vbString Or VarType(value) = vbBoolean Then Exit Function
3860     isNumericCell = IsNumeric(value)
End Function
Private Function neededDecimals(ByVal value As Double, ByVal current As Long) As Long
    Dim digits As Long, rounded As Double
3870     neededDecimals = current
3880     If value = 0 Or current > 12 Then Exit Function
3890     For digits = current To 12
3900         rounded = Round(value, digits)
3910         If rounded <> 0 Then
3920             If Abs(value - rounded) <= Abs(value) * 0.000000000001 Then
3930                 neededDecimals = digits
3940                 Exit Function
            End If
        End If
    Next
3950     neededDecimals = 13
End Function
Private Function linkedColorRanges(sh As Worksheet) As Boolean
    Dim value As Variant
3960     On Error Resume Next
3970     value = sh.Evaluate("WM_LinkedRanges")
3980     If Not IsError(value) Then
3990         If VarType(value) = vbBoolean Then linkedColorRanges = value
    End If
4000     Err.Clear
4010     On Error GoTo 0
End Function
Private Sub mapDisplayFormats(area As Range)
    Dim address As String, rule As FormatCondition
4020     area.NumberFormat = "[>=100]0;[>=1]0.0;0.###############"
4030     address = area.Cells(1, 1).Address(False, False)
4040     Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & ")," & address & "=0)")
4050     rule.NumberFormat = "0": rule.StopIfTrue = False: rule.SetFirstPriority
4060     Set rule = area.FormatConditions.Add(xlExpression, , "=AND(ISNUMBER(" & address & "),ABS(" & address & ")>0,ABS(" & address & ")<1E-15)")
4070     rule.NumberFormat = "0.0#############E+00": rule.StopIfTrue = False: rule.SetFirstPriority
End Sub
Private Function mapStatistics(sh As Worksheet, Optional lower As Variant, Optional upper As Variant, Optional ByVal kind As String = "", Optional ByVal linked As Boolean = False) As Variant
    Dim areas As Collection, area As Range, data As Variant, value As Variant
    Dim first As Long, rows As Long, width As Long, stepRows As Long, i As Long, j As Long, band As Long
    Dim minimum As Double, maximum As Double, count As Double, unmatched As Double, found As Boolean
4080     Set areas = mapDataRanges(sh)
4090     For Each area In areas
4100         width = area.Columns.Count: stepRows = Application.Max(1, 20000 \ width)
4110         For first = 1 To area.Rows.Count Step stepRows
4120             rows = Application.Min(stepRows, area.Rows.Count - first + 1)
4130             data = area.Cells(first, 1).Resize(rows, width).Value2
4140             For i = 1 To rows
4150                 For j = 1 To width
4160                     If rows = 1 And width = 1 Then value = data Else value = data(i, j)
4170                     If isNumericCell(value) Then
4180                         If count = 0 Then minimum = value: maximum = value
4190                         If value < minimum Then minimum = value
4200                         If value > maximum Then maximum = value
4210                         count = count + 1
4220                         If Not IsMissing(lower) Then
4230                             found = False
4240                             For band = 1 To UBound(lower)
4250                                 If value >= lower(band) Then
4260                                     If ((kind = "FCNTD" And Not linked) Or band = UBound(lower)) And value <= upper(band) Then found = True
4270                                     If (kind <> "FCNTD" Or linked) And band < UBound(lower) And value < upper(band) Then found = True
                                End If
4280                                 If found Then Exit For
                            Next
4290                             If Not found Then unmatched = unmatched + 1
                        End If
                    End If
                Next
            Next
4300             data = Empty
        Next
    Next
4310     mapStatistics = Array(minimum, maximum, count, unmatched)
End Function
Private Function contrastColor(ByVal color As Long) As Long
4320     If (color Mod 256) * 0.299 + ((color \ 256) Mod 256) * 0.587 + ((color \ 65536) Mod 256) * 0.114 < 140 Then
4330         contrastColor = vbWhite
    Else
4340         contrastColor = vbBlack
    End If
End Function
Public Function ApplyMapColorBands(sh As Worksheet) As Double
    Dim areas As Collection, area As Range, lower() As Double, upper() As Double
    Dim low As Range, high As Range, labels As Range, appliedLow As Range, appliedHigh As Range
    Dim kind As String, stats As Variant, i As Long, color As Long, condition As FormatCondition
    Dim values() As Variant, formula As String, address As String, mode As String
    Dim bands As Long, numberFormat As String, linked As Boolean
4350     On Error GoTo failed
4360     location = "Apply colors to " & sh.Parent.Name & " / " & sh.Name
4370     sh.Calculate
4380     kind = CStr(sh.Evaluate("WM_Kind")): linked = linkedColorRanges(sh)
4390     Set areas = mapDataRanges(sh): stats = mapStatistics(sh)
4400     Set low = sh.Range("WM_Lower"): Set high = sh.Range("WM_Upper"): Set labels = sh.Range("WM_Colors")
4410     Set appliedLow = sh.Range("WM_AppliedLower"): Set appliedHigh = sh.Range("WM_AppliedUpper")
4420     bands = low.Rows.Count
4430     If bands <> 7 And bands <> mapBandCount Then fail "Unsupported color band count: " & bands
4440     If high.Rows.Count <> bands Or labels.Rows.Count <> bands Then fail "Color range row counts do not match."
4450     ReDim lower(1 To bands), upper(1 To bands), values(1 To bands, 1 To 1)
4460     If stats(2) > 0 Then
4470         For i = 1 To bands
4480             If Not isNumericCell(low.Cells(i, 1).Value2) Or Not isNumericCell(high.Cells(i, 1).Value2) Then fail "Color" & i & ": From and To must be numeric."
4490             lower(i) = low.Cells(i, 1).Value2: upper(i) = high.Cells(i, 1).Value2
4500             If lower(i) > upper(i) Then fail "Color" & i & ": From must be less than or equal to To."
4510             If (kind <> "FCNTD" Or linked) And lower(i) = upper(i) Then fail "Color" & i & ": a continuous range needs From < To."
4520             If kind = "FCNTD" Then
4530                 If Fix(lower(i)) <> lower(i) Or Fix(upper(i)) <> upper(i) Then fail "Color" & i & ": FCNTD bounds must be whole counts."
            End If
4540             If i > 1 Then
4550                 If lower(i) < upper(i - 1) Or (kind = "FCNTD" And Not linked And lower(i) = upper(i - 1)) Then fail "Color" & i & ": ranges overlap or are out of order."
            End If
        Next
4560         stats = mapStatistics(sh, lower, upper, kind, linked)
4570         For i = 1 To bands: values(i, 1) = lower(i): Next
4580         appliedLow.Value2 = values
4590         For i = 1 To bands: values(i, 1) = upper(i): Next
4600         appliedHigh.Value2 = values
    End If
4610     numberFormat = "General"
4620     For i = 1 To bands
4630         low.Cells(i, 1).MergeArea.NumberFormat = numberFormat
4640         high.Cells(i, 1).MergeArea.NumberFormat = numberFormat
4650         tryShrinkToFit low.Cells(i, 1).MergeArea
4660         tryShrinkToFit high.Cells(i, 1).MergeArea
    Next
4670     For Each area In areas
4680         area.FormatConditions.Delete
4690         area.Interior.Pattern = xlNone: area.Font.Color = vbBlack
4700         If kind = "VMIN" Then scaleCells area, True
4710         area.NumberFormat = numberFormat
4720         area.WrapText = False: tryShrinkToFit area
4730         If stats(2) > 0 Then
4740             address = area.Cells(1, 1).Address(False, False)
4750             For i = 1 To bands
4760                 color = labels.Cells(i, 1).Interior.Color
4770                 mode = "<"
4780                 If (kind = "FCNTD" And Not linked) Or i = bands Then mode = "<="
4790                 formula = "=AND(ISNUMBER(" & address & ")," & address & ">=" & appliedLow.Cells(i, 1).Address & "," & address & mode & appliedHigh.Cells(i, 1).Address & ")"
4800                 Set condition = area.FormatConditions.Add(xlExpression, , formula)
4810                 condition.Interior.Color = color: condition.Font.Color = contrastColor(color)
4820                 If i = 1 And bands = mapBandCount Then condition.Font.Color = vbWhite
4830                 condition.StopIfTrue = True: condition.SetLastPriority
4840                 labels.Cells(i, 1).Font.Color = contrastColor(color)
4850                 If i = 1 And bands = mapBandCount Then labels.Cells(i, 1).Font.Color = vbWhite
            Next
        End If
4860         mapDisplayFormats area
    Next
4870     mode = "[From, To); Color" & bands & " includes To."
4880     If kind = "FCNTD" And Not linked Then mode = "Inclusive From and To (whole counts)."
4890     sh.Range("WM_Status").Value2 = Format$(stats(2), "#,##0") & " numeric | " & Format$(stats(3), "#,##0") & " outside ranges. " & mode
4900     ApplyMapColorBands = stats(2)
4910     Exit Function
failed:
4920     captureError "ApplyMapColorBands", Erl
4930     Err.Raise errorCode, errorSource, errorDescription
End Function
Private Sub sortBoxValues(ByRef data() As Double, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long, pivot As Double, swap As Double
4940     i = first: j = last: pivot = data(first + (last - first) \ 2)
4950     Do While i <= j
4960         Do While data(i) < pivot: i = i + 1: Loop
4970         Do While data(j) > pivot: j = j - 1: Loop
4980         If i <= j Then
4990             swap = data(i): data(i) = data(j): data(j) = swap
5000             i = i + 1: j = j - 1
        End If
    Loop
5010     If first < j Then sortBoxValues data, first, j
5020     If i < last Then sortBoxValues data, i, last
End Sub
Private Function boxQuantile(ByRef data() As Double, ByVal count As Long, ByVal probability As Double) As Double
    Dim position As Double, lower As Long
5030     position = 1 + (count - 1) * probability: lower = Int(position)
5040     boxQuantile = data(lower)
5050     If lower < count Then boxQuantile = data(lower) + (position - lower) * (data(lower + 1) - data(lower))
End Function
Private Function boxGroup(areas As Collection, ByVal label As String) As Variant
    Const maxOutliers As Long = 2000
    Dim data() As Double, capacity As Long, count As Long, first As Long, rows As Long, width As Long
    Dim i As Long, j As Long, batch As Variant, value As Variant, lower As Long, upper As Long, ordinal As Long
    Dim q1 As Double, median As Double, q3 As Double, iqr As Double, lowFence As Double, highFence As Double
    Dim outliers As Long, shown As Long, points As Variant, summary As Variant, area As Range, minNonZero As Double
5060     capacity = 256: ReDim data(1 To capacity)
5070     For Each area In areas
5080     width = area.Columns.Count
5090     For first = 1 To area.Rows.Count Step Application.Max(1, 20000 \ width)
5100         rows = Application.Min(Application.Max(1, 20000 \ width), area.Rows.Count - first + 1)
5110         batch = area.Cells(first, 1).Resize(rows, width).Value2
5120         For i = 1 To rows
5130             For j = 1 To width
5140                 If rows = 1 And width = 1 Then value = batch Else value = batch(i, j)
5150                 If isNumericCell(value) Then
5160                     count = count + 1
5170                     If count > capacity Then capacity = capacity * 2: ReDim Preserve data(1 To capacity)
5180                     data(count) = CDbl(value)
5190                     If value <> 0 Then
5200                         If minNonZero = 0 Then minNonZero = Abs(CDbl(value))
5210                         If Abs(CDbl(value)) < minNonZero Then minNonZero = Abs(CDbl(value))
                    End If
                End If
            Next
        Next
5220         batch = Empty
5230         progress lastFraction, "Box Plot: reading " & label
    Next
    Next
5240     If count = 0 Then Exit Function
5250     sortBoxValues data, 1, count
5260     q1 = boxQuantile(data, count, 0.25): median = boxQuantile(data, count, 0.5): q3 = boxQuantile(data, count, 0.75)
5270     iqr = q3 - q1: lowFence = q1 - 1.5 * iqr: highFence = q3 + 1.5 * iqr
5280     lower = 1: upper = count
5290     Do While data(lower) < lowFence: lower = lower + 1: Loop
5300     Do While data(upper) > highFence: upper = upper - 1: Loop
5310     outliers = lower - 1 + count - upper: shown = Application.Min(maxOutliers, outliers)
5320     If shown > 0 Then
5330         ReDim points(1 To shown)
5340         For i = 1 To shown
5350             ordinal = 1 + Int((i - 1) * (outliers - 1) / Application.Max(1, shown - 1))
5360             If ordinal < lower Then points(i) = data(ordinal) Else points(i) = data(upper + ordinal - lower + 1)
        Next
    End If
5370     summary = Array(label, count, data(1), q1, median, q3, data(count), data(lower), data(upper), iqr, lowFence, highFence, outliers, shown, minNonZero)
5380     boxGroup = Array(summary, points)
End Function
Private Sub boxLine(chart As Chart, x As Variant, y As Variant, ByVal color As Long, Optional ByVal weight As Double = 1.5)
    Dim series As Series
5390     Set series = chart.SeriesCollection.NewSeries
5400     series.ChartType = xlXYScatterLinesNoMarkers
5410     series.XValues = x: series.Values = y
5420     series.MarkerStyle = xlMarkerStyleNone
5430     series.Format.Line.ForeColor.RGB = color: series.Format.Line.Weight = weight
End Sub
Private Sub writeBoxStatistics(sh As Worksheet, groups As Collection, ByVal plotKey As String, ByVal scaleMode As String, ByVal threshold As Double)
    Dim dataSheet As Worksheet, first As Long, indexRow As Long, last As Long, i As Long, j As Long
    Dim row As Variant, group As Variant, data() As Variant, plotID As String
5440     plotID = sh.Name & "|" & plotKey
5450     On Error Resume Next
5460     Set dataSheet = sh.Parent.Worksheets("Box Plot Data")
5470     On Error GoTo 0
5480     If dataSheet Is Nothing Then
5490         Set dataSheet = sheet(sh.Parent, "Box Plot Data")
5500         dataSheet.Range("A1:O1").Value2 = Array("Plot source", "Wafer", "N", "Min", "Q1", "Median", "Q3", "Max", "Low whisker", "High whisker", "IQR", "Low fence", "High fence", "Outliers", "Shown outliers")
5510         dataSheet.Range("Q1:R1").Value2 = Array("Plot index", "Block first row")
5520         headerBand dataSheet.Range("A1:O1")
    End If
5530     last = dataSheet.Cells(dataSheet.Rows.Count, 17).End(xlUp).Row
5540     For i = 2 To last
5550         If dataSheet.Cells(i, 17).Value2 = plotID Then indexRow = i: Exit For
    Next
5560     If indexRow = 0 Then
5570         indexRow = last + 1: first = 2 + (indexRow - 2) * 25
5580         dataSheet.Cells(indexRow, 17).Resize(1, 2).Value2 = Array(plotID, first)
    Else
5590         first = CLng(dataSheet.Cells(indexRow, 18).Value2)
    End If
5600     If first + 24 > dataSheet.Rows.Count Then fail "Box Plot statistics exceed Excel row limit."
5610     ReDim data(1 To 25, 1 To 15)
5620     For i = 1 To groups.Count
5630         group = groups(i): row = group(0): data(i, 1) = plotID
5640         For j = 0 To 13: data(i, j + 2) = row(j): Next
    Next
5650     dataSheet.Cells(first, 1).Resize(25, 15).Value2 = data
5660     dataSheet.UsedRange.Font.Name = "Calibri": dataSheet.UsedRange.Font.Size = 10: dataSheet.UsedRange.Font.Bold = True
5670     dataSheet.Columns("A").ColumnWidth = 25: dataSheet.Columns("B:O").ColumnWidth = 15
5680     dataSheet.Columns("D:M").NumberFormat = "General"
5690     dataSheet.Range("A1:O1").WrapText = True: dataSheet.Rows(1).RowHeight = 32
5700     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!BP_Stats_" & plotKey, RefersTo:="='Box Plot Data'!" & dataSheet.Cells(first, 1).Resize(groups.Count, 15).Address
5710     dataSheet.Range("S1:T1").Value2 = Array("Scale", "Linear threshold")
5720     dataSheet.Cells(indexRow, 19).Resize(1, 2).Value2 = Array(scaleMode, threshold)
5730     sh.Activate: dataSheet.Visible = xlSheetHidden
End Sub
Private Function boxAxisStep(ByVal span As Double) As Double
    Dim magnitude As Double, fraction As Double
5740     magnitude = 10# ^ Int(Log(span / 6#) / Log(10#))
5750     fraction = span / 6# / magnitude
5760     If fraction <= 1 Then
5770         boxAxisStep = magnitude
    ElseIf fraction <= 2 Then
5780         boxAxisStep = 2 * magnitude
    ElseIf fraction <= 2.5 Then
5790         boxAxisStep = 2.5 * magnitude
    ElseIf fraction <= 5 Then
5800         boxAxisStep = 5 * magnitude
    Else
5810         boxAxisStep = 10 * magnitude
    End If
End Function
Private Function boxCoordinate(ByVal value As Double, ByVal threshold As Double) As Double
5820     If threshold = 0 Then
5830         boxCoordinate = value
    ElseIf Abs(value) <= threshold Then
5840         boxCoordinate = value / threshold
    Else
5850         boxCoordinate = Sgn(value) * (1 + (Log(Abs(value)) - Log(threshold)) / Log(10#))
    End If
End Function
Private Function boxInverse(ByVal value As Double, ByVal threshold As Double) As Double
5860     If Abs(value) <= 1 Then
5870         boxInverse = value * threshold
    Else
5880         boxInverse = Sgn(value) * threshold * 10# ^ (Abs(value) - 1)
    End If
End Function
Private Function boxValueText(ByVal value As Double) As String
5890     If value = 0 Then
5900         boxValueText = "0"
    ElseIf Abs(value) < 0.000001 Or Abs(value) >= 1000000000# Then
5910         boxValueText = Format$(value, "0.0####E+00")
    ElseIf value = Fix(value) Then
5920         boxValueText = Format$(value, "0")
    Else
5930         boxValueText = Format$(value, "0.###############")
    End If
End Function
Private Function boxUnitTitle(ByVal kind As String, ByVal unit As String) As String
5940     Select Case kind
    Case "CURRENT": boxUnitTitle = "Current(" & unit & ")"
    Case "FCNTD": boxUnitTitle = "Fail Bit Count(ea)"
    Case "VMIN": boxUnitTitle = "Vmin(V)"
    Case Else: boxUnitTitle = kind
    End Select
End Function
Private Sub rememberListData(sh As Worksheet, ByVal plotKey As String, ByVal wafer As Long, target As Range)
    Dim previous As Range, label As String, first As Long, last As Long
5950     label = "BP_" & plotKey & "_W" & Format$(wafer, "00")
5960     On Error Resume Next
5970     Set previous = sh.Names("'" & Replace(sh.Name, "'", "''") & "'!" & label).RefersToRange
5980     Err.Clear
5990     On Error GoTo 0
6000     first = target.Row: last = target.Row + target.Rows.Count - 1
6010     If Not previous Is Nothing Then first = previous.Row
6020     nameMapRange sh, label, sh.Cells(first, target.Column).Resize(last - first + 1)
End Sub
Private Sub tryBoxPlotLayout(chart As Chart, ByVal width As Double)
6030     On Error Resume Next
6040     chart.PlotArea.Left = 70
6050     chart.PlotArea.Width = width - 95
6060     Err.Clear
6070     On Error GoTo 0
End Sub
Public Function BuildListBoxPlot(sh As Worksheet, ByVal baseListName As String, ByVal plotKey As String, ByVal caption As String, ByVal kind As String, ByVal unit As String, ByVal top As Double, ByVal plotLeft As Double) As Long
    Dim groups As New Collection, area As Range, page As Worksheet, areas As Collection
    Dim w As Long, i As Long, j As Long, group As Variant, summary As Variant, plotted As Variant, points As Variant, value As Variant
    Dim chart As Chart, created As ChartObject, previous As ChartObject, series As Series
    Dim x As Variant, y As Variant, labelX As Variant, labelY As Variant, medianY As Variant
    Dim minimum As Double, maximum As Double, minNonZero As Double, threshold As Double, low As Double, high As Double
    Dim padding As Double, axisMin As Double, axisMax As Double, axisStep As Double, axisDecimals As Long
    Dim axisFormat As String, scaleMode As String, title As String, chartName As String, rangeName As String
    Dim shown As Long, total As Long, oldScreen As Boolean, tickCount As Long, firstTick As Double, tickX As Variant, tickY As Variant
6080     On Error GoTo failed
6090     oldScreen = Application.ScreenUpdating
6100     chartName = "BP_" & plotKey
6110     location = "Build List Box Plot / " & sh.Name & " / " & plotKey
6120     For w = 1 To 25
6130         Set areas = New Collection
6140         rangeName = "BP_" & plotKey & "_W" & Format$(w, "00")
6150         For Each page In sh.Parent.Worksheets
6160             If page.Name = baseListName Or Left$(page.Name, Len(baseListName) + 1) = baseListName & " " Then
6170                 Set area = Nothing
6180                 On Error Resume Next
6190                 Set area = page.Names("'" & Replace(page.Name, "'", "''") & "'!" & rangeName).RefersToRange
6200                 Err.Clear
6210                 On Error GoTo failed
6220                 If Not area Is Nothing Then areas.Add area
            End If
        Next
6230         If areas.Count > 0 Then
6240             value = boxGroup(areas, "#" & Format$(w, "00"))
6250             If Not IsEmpty(value) Then
6260                 groups.Add value: summary = value(0)
6270                 If groups.Count = 1 Then minimum = summary(2): maximum = summary(6)
6280                 If summary(2) < minimum Then minimum = summary(2)
6290                 If summary(6) > maximum Then maximum = summary(6)
6300                 If summary(14) > 0 Then
6310                     If minNonZero = 0 Then minNonZero = summary(14)
6320                     If summary(14) < minNonZero Then minNonZero = summary(14)
                End If
6330                 shown = shown + summary(13): total = total + summary(12)
            End If
        End If
    Next
6340     If groups.Count = 0 Then
6350         On Error Resume Next
6360         sh.ChartObjects(chartName).Delete
6370         sh.Names("'" & Replace(sh.Name, "'", "''") & "'!BP_Stats_" & plotKey).RefersToRange.ClearContents
6380         Err.Clear
6390         On Error GoTo failed
6400         Exit Function
    End If
6410     scaleMode = "Linear"
6420     If minNonZero > 0 Then
6430         If (Log(Application.Max(Abs(minimum), Abs(maximum))) - Log(minNonZero)) / Log(10#) >= 2 - 0.000000000001 Then
6440             threshold = minNonZero
6450             If minimum > 0 Then scaleMode = "Log10" Else scaleMode = "Signed log10"
        End If
    End If
6460     low = boxCoordinate(minimum, threshold): high = boxCoordinate(maximum, threshold)
6470     padding = (high - low) * 0.08
6480     If padding = 0 Then
6490         padding = Abs(low) * 0.1
6500         If padding = 0 Then padding = 0.1
    End If
6510     If threshold = 0 Then
6520         axisStep = boxAxisStep(high - low + 2 * padding)
6530         axisMin = Int((low - padding) / axisStep) * axisStep
6540         axisMax = -Int(-(high + padding) / axisStep) * axisStep
    Else
6550         axisMin = low - padding: axisMax = high + padding
6560         If minimum > 0 Then axisMin = Application.Max(0.01, axisMin)
6570         axisStep = Application.Max(1, -Int(-(axisMax - axisMin) / 7#))
    End If
6580     Application.ScreenUpdating = False
6590     Set created = sh.ChartObjects.Add(plotLeft, top, Application.Max(680, groups.Count * 44), 420)
6600     created.Name = chartName & "_Pending": created.Placement = xlFreeFloating
6610     Set chart = created.Chart: chart.ChartType = xlXYScatterLinesNoMarkers
6620     Do While chart.SeriesCollection.Count > 0: chart.SeriesCollection(1).Delete: Loop
6630     chart.HasLegend = False
6640     ReDim labelX(1 To groups.Count), labelY(1 To groups.Count), medianY(1 To groups.Count)
6650     For i = 1 To groups.Count
6660         group = groups(i): summary = group(0): points = group(1): plotted = summary
6670         For j = 2 To 8: plotted(j) = boxCoordinate(summary(j), threshold): Next
6680         boxLine chart, Array(i - 0.25, i + 0.25, i + 0.25, i - 0.25, i - 0.25), Array(plotted(3), plotted(3), plotted(5), plotted(5), plotted(3)), RGB(51, 102, 255), 2
6690         boxLine chart, Array(i - 0.25, i + 0.25), Array(plotted(4), plotted(4)), RGB(255, 153, 0), 2.5
6700         boxLine chart, Array(i, i), Array(plotted(7), plotted(3)), RGB(100, 116, 139)
6710         boxLine chart, Array(i, i), Array(plotted(5), plotted(8)), RGB(100, 116, 139)
6720         boxLine chart, Array(i - 0.12, i + 0.12), Array(plotted(7), plotted(7)), RGB(100, 116, 139)
6730         boxLine chart, Array(i - 0.12, i + 0.12), Array(plotted(8), plotted(8)), RGB(100, 116, 139)
6740         If summary(13) > 0 Then
6750             ReDim x(1 To summary(13)), y(1 To summary(13))
6760             For j = 1 To summary(13): x(j) = i: y(j) = boxCoordinate(points(j), threshold): Next
6770             Set series = chart.SeriesCollection.NewSeries
6780             series.ChartType = xlXYScatter: series.XValues = x: series.Values = y
6790             series.MarkerStyle = xlMarkerStyleCircle: series.MarkerSize = 4
6800             series.MarkerForegroundColor = RGB(234, 88, 12): series.MarkerBackgroundColor = vbWhite
6810             series.Format.Line.Visible = msoFalse
        End If
6820         labelX(i) = i: labelY(i) = axisMin: medianY(i) = plotted(4)
    Next
6830     Set series = chart.SeriesCollection.NewSeries
6840     series.Name = "Wafer labels": series.XValues = labelX: series.Values = labelY
6850     series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
6860     For i = 1 To groups.Count
6870         group = groups(i): summary = group(0)
6880         series.Points(i).DataLabel.Text = summary(0): series.Points(i).DataLabel.Position = xlLabelPositionBelow
6890         series.Points(i).DataLabel.Font.Bold = True
    Next
6900     Set series = chart.SeriesCollection.NewSeries
6910     series.Name = "Median labels": series.XValues = labelX: series.Values = medianY
6920     series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
6930     For i = 1 To groups.Count
6940         group = groups(i): summary = group(0)
6950         With series.Points(i).DataLabel
6960             .Text = boxValueText(CDbl(summary(4))): .Position = xlLabelPositionAbove
6970             .Font.Bold = True: .Font.Color = RGB(194, 65, 12): .Font.Size = 10
6980             If groups.Count > 12 Then .Font.Size = 9
        End With
    Next
6990     If threshold > 0 Then
7000         firstTick = -Int(-axisMin / axisStep) * axisStep
7010         tickCount = Int((axisMax - firstTick) / axisStep) + 1
7020         ReDim tickX(1 To tickCount), tickY(1 To tickCount)
7030         For i = 1 To tickCount
7040             tickY(i) = firstTick + (i - 1) * axisStep: tickX(i) = 0.5
7050             boxLine chart, Array(0.5, groups.Count + 0.5), Array(tickY(i), tickY(i)), RGB(226, 232, 240), 0.75
        Next
7060         Set series = chart.SeriesCollection.NewSeries
7070         series.Name = "Log tick labels": series.XValues = tickX: series.Values = tickY
7080         series.Format.Line.Visible = msoFalse: series.MarkerStyle = xlMarkerStyleNone: series.ApplyDataLabels
7090         For i = 1 To tickCount
7100             With series.Points(i).DataLabel
7110                 .Text = boxValueText(boxInverse(CDbl(tickY(i)), threshold)): .Position = xlLabelPositionLeft
7120                 .Font.Bold = True: .Font.Size = 10
            End With
        Next
    End If
7130     chart.ChartArea.Font.Name = "Calibri": chart.ChartArea.Font.Size = 11: chart.ChartArea.Font.Bold = True
7140     chart.ChartArea.Format.Fill.ForeColor.RGB = vbWhite: chart.ChartArea.Format.Line.ForeColor.RGB = RGB(203, 213, 225)
7150     chart.PlotArea.Format.Fill.ForeColor.RGB = vbWhite
7160     chart.HasTitle = True
7170     title = caption & vbLf & "Box Plot | " & scaleMode & " | Median labels | Tukey 1.5 IQR"
7180     If shown < total Then title = title & " | " & shown & "/" & total & " outliers shown"
7190     chart.ChartTitle.Text = title: chart.ChartTitle.Font.Size = 14: chart.ChartTitle.Font.Bold = True
7200     axisDecimals = neededDecimals(axisStep, 0): axisFormat = "0"
7210     If axisDecimals > 0 And axisDecimals <= 6 Then axisFormat = "0." & String$(axisDecimals, "0")
7220     If axisDecimals > 6 Or Application.Max(Abs(minimum), Abs(maximum)) >= 1000000 Then axisFormat = "0.0##E+00"
7230     With chart.Axes(xlValue)
7240         .MinimumScale = axisMin: .MaximumScale = axisMax: .MajorUnit = axisStep
7250         .HasTitle = True: .AxisTitle.Text = boxUnitTitle(kind, unit)
7260         .HasMajorGridlines = (threshold = 0)
7270         If threshold = 0 Then
7280             .MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
7290             .TickLabels.NumberFormat = axisFormat
        Else
7300             .TickLabelPosition = xlTickLabelPositionLow
7310             .TickLabels.NumberFormat = """            """
7320             .TickLabels.Font.Color = vbWhite
        End If
    End With
7330     With chart.Axes(xlCategory)
7340         .MinimumScale = 0.5: .MaximumScale = groups.Count + 0.5: .MajorUnit = 1
7350         .TickLabelPosition = xlTickLabelPositionNone: .HasTitle = True: .AxisTitle.Text = "Wafer"
7360         .HasMajorGridlines = True: .MajorGridlines.Format.Line.ForeColor.RGB = RGB(203, 213, 225)
7370         .MajorGridlines.Format.Line.Weight = 0.75
7380         .CrossesAt = axisMin
    End With
7390     If threshold > 0 Then
7400         tryBoxPlotLayout chart, created.Width
    End If
7410     writeBoxStatistics sh, groups, plotKey, scaleMode, threshold
7420     On Error Resume Next
7430     Set previous = sh.ChartObjects(chartName)
7440     On Error GoTo failed
7450     If Not previous Is Nothing Then previous.Delete
7460     created.Name = chartName
7470     Application.ScreenUpdating = oldScreen
7480     BuildListBoxPlot = groups.Count
7490     Exit Function
failed:
7500     captureError "BuildListBoxPlot", Erl
7510     On Error Resume Next
7520     If Not created Is Nothing Then created.Delete
7530     Application.ScreenUpdating = oldScreen
7540     On Error GoTo 0
7550     Err.Raise errorCode, errorSource, errorDescription
End Function
Public Sub ApplyMapColors()
    Dim sh As Worksheet, count As Double, detail As String, logPath As String
7560     If running Then Exit Sub
7570     resetError
7580     runStarted = (CDbl(Date) + Timer / 86400#)
7590     On Error GoTo failed
7600     Set sh = ActiveSheet
7610     count = ApplyMapColorBands(sh)
7620     Exit Sub
failed:
7630     captureError "ApplyMapColors", Erl
7640     detail = errorDetails(): logPath = saveErrorLog(detail)
7650     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "Map Color Error"
End Sub
Private Sub createMapColorPanel(sh As Worksheet, ByVal top As Long, ByVal kind As String)
    Dim i As Long, row As Long, palette As Variant, stats As Variant, step As Double, rangeStart As Double, formula As String, roundDigits As Long
    Dim button As Button, anchor As Range, panel As Range
7660     On Error GoTo panelFailed
7670     location = "Build color ranges: " & sh.Parent.Name & " / " & sh.Name
7680     palette = Array(RGB(51, 102, 255), RGB(0, 204, 255), RGB(0, 255, 255), RGB(204, 255, 255), RGB(255, 255, 153), RGB(255, 204, 0), RGB(255, 153, 0), RGB(255, 102, 0))
7690     If top + 2 * mapBandCount + 3 > sh.Rows.Count Then fail "Color panel exceeds worksheet row limit."
7700     Set panel = sh.Cells(top, 1).Resize(mapBandCount + 3, 8)
7710     panel.Font.Name = "Calibri": panel.Font.Size = 10
7720     panel.HorizontalAlignment = xlCenter: panel.VerticalAlignment = xlCenter
7730     tryShrinkToFit panel
7740     sh.Cells(top, 1).Resize(1, 5).Merge
7750     sh.Cells(top, 1).Value2 = "Color ranges"
7760     headerBand sh.Cells(top, 1).Resize(1, 8)
7770     For i = 1 To mapBandCount + 1
7780         sh.Cells(top + i, 1).Resize(1, 2).Merge
7790         sh.Cells(top + i, 3).Resize(1, 2).Merge
7800         sh.Cells(top + i, 6).Resize(1, 3).Merge
    Next
7810     sh.Cells(top + 1, 1).Value2 = "Color"
7820     sh.Cells(top + 1, 3).Value2 = "From"
7830     sh.Cells(top + 1, 6).Value2 = "To"
7840     sh.Cells(top + 1, 1).Resize(1, 8).Interior.Color = RGB(221, 235, 247)
7850     stats = mapStatistics(sh)
7860     If stats(2) > 0 Then
7870         rangeStart = stats(0)
7880         If kind = "FCNTD" Then
7890             step = Application.Max(1, Application.RoundUp((stats(1) - stats(0) + 1) / mapBandCount, 0))
        Else
7900             step = (stats(1) - stats(0)) / mapBandCount
7910             If step = 0 Then step = Abs(stats(0)) / 100#
7920             If step = 0 Then step = 0.01
        End If
    End If
7930     roundDigits = 15
7940     If step <> 0 Then
7950         If Abs(step) < 0.00000000000001 Then roundDigits = Application.Min(308, Int(-Log(Abs(step)) / Log(10#)) + 3)
    End If
7960     For i = 1 To mapBandCount
7970         row = top + 1 + i
7980         sh.Cells(row, 1).Value2 = "Color" & i
7990         sh.Cells(row, 1).MergeArea.Interior.Color = palette(i - 1)
8000         sh.Cells(row, 1).MergeArea.Font.Color = contrastColor(palette(i - 1))
8010         sh.Cells(row, 5).Value2 = "~"
8020         If stats(2) > 0 Then
8030             If i = 1 Then
8040                 sh.Cells(row, 3).Formula = "=MIN(ROUND(" & Trim$(Str$(rangeStart)) & "," & roundDigits & ")," & Trim$(Str$(rangeStart)) & ")"
            Else
8050                 sh.Cells(row, 3).Formula = "=" & sh.Cells(row - 1, 6).Address(False, False)
            End If
8060             formula = "ROUND(" & sh.Cells(row, 3).Address(False, False) & "+" & Trim$(Str$(step)) & "," & roundDigits & ")"
8070             If i = mapBandCount Then formula = "MAX(" & formula & "," & Trim$(Str$(stats(1))) & ")"
8080             sh.Cells(row, 6).Formula = "=" & formula
        End If
8090         sh.Cells(row, 3).MergeArea.Interior.Color = RGB(255, 242, 204)
8100         sh.Cells(row, 6).MergeArea.Interior.Color = RGB(255, 242, 204)
8110         sh.Cells(row, 3).MergeArea.NumberFormat = "General"
8120         sh.Cells(row, 6).MergeArea.NumberFormat = "General"
    Next
8130     With sh.Cells(top + 1, 1).Resize(mapBandCount + 1, 8).Borders
8140         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
8150     sh.Cells(top + mapBandCount + 2, 1).Resize(1, 8).Merge
8160     sh.Cells(top + mapBandCount + 2, 1).WrapText = True: sh.Rows(top + mapBandCount + 2).RowHeight = 30
8170     nameMapRange sh, "WM_Lower", sh.Cells(top + 2, 3).Resize(mapBandCount)
8180     nameMapRange sh, "WM_Upper", sh.Cells(top + 2, 6).Resize(mapBandCount)
8190     nameMapRange sh, "WM_Colors", sh.Cells(top + 2, 1).Resize(mapBandCount)
8200     nameMapRange sh, "WM_Status", sh.Cells(top + mapBandCount + 2, 1)
8210     nameMapRange sh, "WM_Panel", panel
8220     nameMapRange sh, "WM_AppliedLower", sh.Cells(top + mapBandCount + 4, 3).Resize(mapBandCount)
8230     nameMapRange sh, "WM_AppliedUpper", sh.Cells(top + mapBandCount + 4, 6).Resize(mapBandCount)
8240     sh.Rows(top + mapBandCount + 4).Resize(mapBandCount).Hidden = True
8250     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_Kind", RefersTo:="=""" & kind & """"
8260     sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!WM_LinkedRanges", RefersTo:="=TRUE"
8270     mapSolidBorders panel
8280     Set anchor = sh.Cells(top, 6).Resize(1, 3)
8290     Set button = sh.Buttons.Add(anchor.Left + 2, anchor.Top + 2, anchor.Width - 4, anchor.Height - 4)
8300     button.Caption = "Apply Colors"
8310     button.Font.Name = "Calibri": button.Font.Size = 10: button.Font.Bold = True
8320     button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
8330     button.Placement = xlMoveAndSize
8340     ApplyMapColorBands sh
8350     Exit Sub
panelFailed:
8360     captureError "createMapColorPanel", Erl
8370     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub writeMapGrid(sh As Worksheet, ByVal top As Long, ByVal left As Long, ByVal wafer As Long, ByVal series As String, ByVal kind As String, chips As Object, values As Object, ByVal xmin As Long, ByVal xmax As Long, ByVal ymin As Long, ByVal ymax As Long)
    Dim data() As Variant, width As Long, bandRows As Long, yTop As Long, used As Long, i As Long
    Dim key As Variant, chip As Variant, measurement As String
8380     width = xmax - xmin + 1
8390     bandRows = Application.Max(1, 20000 \ (width + 1))
8400     ReDim data(1 To 1, 1 To width + 1)
8410     For i = 1 To width: data(1, i + 1) = xmin + i - 1: Next
8420     sh.Cells(top + 1, left).Resize(1, width + 1).Value2 = data
8430     Erase data
8440     For yTop = ymax To ymin Step -bandRows
8450         used = Application.Min(bandRows, yTop - ymin + 1)
8460         ReDim data(1 To used, 1 To width + 1)
8470         For i = 1 To used: data(i, 1) = yTop - i + 1: Next
8480         For Each key In chips.Keys
8490             chip = chips(key)
8500             If chip(0) = wafer And chip(2) <= yTop And chip(2) > yTop - used Then
8510                 measurement = key & "|" & series
8520                 If values.Exists(measurement) Then data(yTop - chip(2) + 1, chip(1) - xmin + 2) = displayValue(values(measurement), kind)
            End If
        Next
8530         location = "Write map " & sh.Name & " wafer #" & Format$(wafer, "00") & " Y=" & yTop & " to " & yTop - used + 1
8540         sh.Cells(top + 2 + ymax - yTop, left).Resize(used, width + 1).Value2 = data
8550         Erase data
8560         progress 0.5, "Writing map " & sh.Name
    Next
End Sub
Private Sub listBlockHeader(sh As Worksheet, ByRef top As Long, ByVal title As String, headings As Variant)
8570     sh.Cells(top, 1).Resize(1, UBound(headings) + 1).Merge
8580     headerBand sh.Cells(top, 1).MergeArea
8590     sh.Cells(top, 1).Value2 = title
8600     sh.Cells(top, 1).Font.Size = 13
8610     tryShrinkToFit sh.Cells(top, 1).MergeArea
8620     sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1).Value2 = headings
8630     headerBand sh.Cells(top + 1, 1).Resize(1, UBound(headings) + 1)
8640     top = top + 2
End Sub
Private Sub createItemLists(b As Workbook, cfg As Object, columns As Object, present As Object, chips As Object, values As Object, ByVal lot As String)
    Dim t As Variant, series As Variant, parts As Variant, key As Variant, chip As Variant, coordinate As Variant
    Dim sh As Worksheet, selectedWafers As Object, coords As Object, headings() As Variant, data() As Variant
    Dim w As Long, i As Long, j As Long, first As Long, count As Long, top As Long, page As Long, batchRows As Long
    Dim waferNumbers() As Long, coordKeys As Variant, xy As String, title As String, baseName As String, kind As String
    Dim fmt As String, precision As Long, value As Variant, a As Variant, started As Boolean
8650     On Error GoTo failed
8660     For Each t In cfg.Keys
8670         started = False: page = 1: baseName = "List T" & t
8680         For Each series In columns.Keys
8690             parts = Split(series, "|")
8700             If parts(1) = CStr(t) Then
8710                 location = "Build " & baseName & " / " & series
8720                 Set selectedWafers = dict(): Set coords = dict(): precision = 3
8730                 kind = parts(2)
8740                 For Each key In chips.Keys
8750                     If values.Exists(key & "|" & series) Then
8760                         chip = chips(key): selectedWafers(CStr(chip(0))) = True
8770                         xy = chip(1) & "|" & chip(2): coords(xy) = Array(chip(1), chip(2))
8780                         value = displayValue(values(key & "|" & series), kind)
8790                         If isNumericCell(value) Then precision = neededDecimals(CDbl(value), precision)
                    End If
                Next
8800                 ReDim headings(0 To selectedWafers.Count + 1), waferNumbers(1 To selectedWafers.Count)
8810                 headings(0) = "X": headings(1) = "Y": j = 0
8820                 For w = 1 To 25
8830                     If selectedWafers.Exists(CStr(w)) Then
8840                         j = j + 1: waferNumbers(j) = w: headings(j + 1) = "#" & Format$(w, "00")
                    End If
                Next
8850                 If Not started Then
8860                     Set sh = sheet(b, baseName): top = 1: started = True
                End If
8870                 If top + 2 > sh.Rows.Count Then
8880                     page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
                End If
8890                 a = cfg(t)
8900                 title = lot & " / TNO " & t & " / WT" & parts(0) & " " & kind
8910                 If Len(present(series)) Then title = title & " [" & present(series) & "]"
8920                 If Len(a(1)) Then title = title & " / " & a(1)
8930                 listBlockHeader sh, top, title, headings
8940                 sh.Names.Add Name:="'" & Replace(sh.Name, "'", "''") & "'!LI_WT" & parts(0) & "_" & kind, RefersTo:="='" & Replace(sh.Name, "'", "''") & "'!" & sh.Cells(top - 2, 1).Address
8950                 fmt = "0"
8960                 If kind <> "FCNTD" Then
8970                     If precision > 12 Then fmt = "0.000000E+00" Else fmt = "0." & String$(precision, "0")
                End If
8980                 coordKeys = coords.Keys: first = 0
8990                 batchRows = Application.Max(1, 20000 \ (UBound(headings) + 1))
9000                 Do While first < coords.Count
9010                     If top > sh.Rows.Count Then
9020                         page = page + 1: Set sh = sheet(b, baseName & " " & page): top = 1
9030                         listBlockHeader sh, top, title, headings
                    End If
9040                     count = Application.Min(batchRows, coords.Count - first, sh.Rows.Count - top + 1)
9050                     ReDim data(1 To count, 1 To UBound(headings) + 1)
9060                     For i = 1 To count
9070                         coordinate = coords(coordKeys(first + i - 1))
9080                         data(i, 1) = coordinate(0): data(i, 2) = coordinate(1)
9090                         For j = 1 To selectedWafers.Count
9100                             key = waferNumbers(j) & "|" & coordKeys(first + i - 1) & "|" & series
9110                             If values.Exists(key) Then data(i, j + 2) = displayValue(values(key), kind)
                        Next
                    Next
9120                     sh.Cells(top, 1).Resize(count, UBound(headings) + 1).Value2 = data
9130                     For j = 1 To selectedWafers.Count
9140                         rememberListData sh, "WT" & parts(0) & "_" & kind, waferNumbers(j), sh.Cells(top, j + 2).Resize(count)
                    Next
9150                     If kind = "VMIN" Then scaleCells sh.Cells(top, 3).Resize(count, selectedWafers.Count), True
9160                     sh.Cells(top, 3).Resize(count, selectedWafers.Count).NumberFormat = fmt
9170                     mapSolidBorders sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
9180                     tryShrinkToFit sh.Cells(top, 1).Resize(count, UBound(headings) + 1)
9190                     top = top + count: first = first + count: Erase data
9200                     progress 0.5, "Writing " & baseName & " " & first & "/" & coords.Count
                Loop
            End If
        Next
    Next
9210     For Each sh In b.Worksheets
9220         If Left$(sh.Name, 6) = "List T" Then
9230             sh.UsedRange.Font.Name = "Calibri"
9240             sh.UsedRange.HorizontalAlignment = xlCenter: sh.UsedRange.VerticalAlignment = xlCenter
9250             sh.UsedRange.ColumnWidth = 14: sh.Columns("A:B").ColumnWidth = 6
        End If
    Next
9260     Exit Sub
failed:
9270     captureError "createItemLists", Erl
9280     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function mapBorderSpans(shape As Object, ByVal xmin As Long, ByVal xmax As Long) As Object
    Dim result As Object, byRow As Object, entry As Variant, key As Variant, parts As Variant
    Dim occupied As Object, spans As Collection, x As Long, first As Long, rowKey As String
9290     Set result = dict(): Set byRow = dict()
9300     For Each key In shape.Keys
9310         entry = shape(key): rowKey = CStr(entry(0)) & "|" & CStr(entry(2))
9320         If Not byRow.Exists(rowKey) Then
9330             Set occupied = dict(): byRow.Add rowKey, occupied
        End If
9340         byRow(rowKey)(CStr(entry(1))) = True
    Next
9350     For Each key In byRow.Keys
9360         parts = Split(key, "|")
9370         If Not result.Exists(parts(0)) Then
9380             Set spans = New Collection: result.Add parts(0), spans
        End If
9390         Set occupied = byRow(key): Set spans = result(parts(0))
9400         x = xmin
9410         Do While x <= xmax
9420             If occupied.Exists(CStr(x)) Then
9430                 first = x
9440                 Do
9450                     x = x + 1
9460                     If x > xmax Then Exit Do
9470                     If Not occupied.Exists(CStr(x)) Then Exit Do
                Loop
9480                 spans.Add Array(CLng(parts(1)), first, x - first)
            Else
9490                 x = x + 1
            End If
        Loop
    Next
9500     Set mapBorderSpans = result
End Function
Private Sub tryShrinkToFit(target As Range)
    ' Optional display formatting must never prevent valid data output.
    ' Do not set this property across mixed merged cells: Excel may merge them.
    Dim merged As Variant, displayRange As Range
9510     On Error Resume Next
9520     merged = target.MergeCells
9530     If Err.Number <> 0 Then GoTo done
9540     If IsNull(merged) Then GoTo done
9550     Set displayRange = target
9560     If merged Then
9570         Set displayRange = target.Cells(1, 1).MergeArea
9580         If target.CountLarge > 1 Then
9590             If displayRange.Address <> target.Address Then GoTo done
        End If
    End If
9600     displayRange.ShrinkToFit = True
done:
9610     Err.Clear
9620     On Error GoTo 0
End Sub
Private Sub mapOuterFrame(target As Range)
    Dim edge As Variant
9630     For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
9640         With target.Borders(edge)
9650             .Weight = xlMedium: .LineStyle = xlContinuous: .Color = RGB(89, 89, 89)
        End With
    Next
End Sub
Private Sub mapSolidBorders(target As Range)
9660     With target.Borders
9670         .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
    End With
End Sub
Private Sub applyMapBorders(sh As Worksheet, spans As Collection, ByVal top As Long, ByVal left As Long, ByVal xmin As Long, ByVal ymax As Long)
    Dim span As Variant, block As Range, batch As Range, count As Long
9680     For Each span In spans
9690         Set block = sh.Cells(top + 2 + ymax - span(0), left + 1 + span(1) - xmin).Resize(1, span(2))
9700         If batch Is Nothing Then Set batch = block Else Set batch = Application.Union(batch, block)
9710         count = count + 1
9720         If count = 64 Then
9730             With batch.Borders
9740                 .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
            End With
9750             Set batch = Nothing: count = 0
        End If
    Next
9760     If Not batch Is Nothing Then
9770         With batch.Borders
9780             .Weight = xlThin: .LineStyle = xlDash: .Color = RGB(181, 195, 208)
        End With
    End If
End Sub
Private Function tryWaferHeaderWrite(target As Range, data As Variant, ByRef code As Long, ByRef origin As String, ByRef description As String) As Boolean
9790     On Error Resume Next
9800     Err.Clear
9810     target.Value2 = data
9820     code = Err.Number: origin = Err.Source: description = Err.Description
9830     tryWaferHeaderWrite = (code = 0)
9840     Err.Clear
9850     On Error GoTo 0
End Function
Private Sub writeWaferHeaders(sh As Worksheet, cfg As Object, columns As Object, present As Object, ByVal nwt As Long, ByVal count As Long, ByVal lot As String, ByVal wafer As Long)
    Dim headers() As Variant, data() As Variant, width As Long, first As Long, batchWidth As Long, used As Long
    Dim i As Long, j As Long, phase As Long, col As Long, series As Variant, parts As Variant, a As Variant
    Dim target As Range, code As Long, origin As String, description As String
9860     On Error GoTo failed
9870     width = 2 + nwt + columns.Count
9880     location = "Prepare WT headers / LOT " & lot & " / Wafer #" & Format$(wafer, "00")
9890     If width > sh.Columns.Count Or count > sh.Rows.Count - 4 Then fail "Wafer output exceeds Excel row or column limits."
9900     If sh.ProtectContents Then fail "New wafer output sheet is protected: " & sh.Name
9910     ReDim headers(1 To 3, 1 To width)
9920     headers(3, 1) = "X": headers(3, 2) = "Y"
9930     For phase = 1 To nwt
9940         headers(1, 2 + phase) = "WT" & phase: headers(3, 2 + phase) = "CAT"
    Next
9950     For Each series In columns.Keys
9960         parts = Split(series, "|"): col = columns(series)
9970         If col < nwt + 3 Or col > width Then fail "Invalid WT header column for " & series
9980         headers(1, col) = "WT" & parts(0) & " " & parts(2)
9990         If parts(2) = "CURRENT" Then headers(2, col) = present(series)
10000         headers(3, col) = CLng(parts(1))
    Next
    ' Establish a clean data header before merging A2:C2 for the WT summary.
10010     sh.Cells(2, 1).Resize(3, width).UnMerge
10020     first = 1: batchWidth = Application.Min(2048, width)
10030     Do While first <= width
10040         used = Application.Min(batchWidth, width - first + 1)
10050         ReDim data(1 To 3, 1 To used)
10060         For i = 1 To 3
10070             For j = 1 To used: data(i, j) = headers(i, first + j - 1): Next
        Next
10080         Set target = sh.Cells(2, first).Resize(3, used)
10090         location = "Write WT headers / LOT " & lot & " / Wafer #" & Format$(wafer, "00") & " / " & sh.Name & "!" & target.Address(False, False) & " / columns " & first & "-" & first + used - 1 & " of " & width
10100         If tryWaferHeaderWrite(target, data, code, origin, description) Then
10110             first = first + used
        ElseIf code = 1004 And used > 1 Then
10120             batchWidth = Application.Max(1, used \ 2)
        Else
10130             Err.Raise code, origin, description & vbCrLf & location & vbCrLf & "Header target merged state: " & CStr(target.MergeCells)
        End If
10140         Erase data
    Loop
10150     For Each series In columns.Keys
10160         parts = Split(series, "|"): col = columns(series): a = cfg(parts(1))
10170         sourceTNO = parts(1)
10180         location = "Format WT header / LOT " & lot & " / Wafer #" & Format$(wafer, "00") & " / " & sh.Name & " / TNO " & parts(1)
10190         If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
10200         If parts(2) = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
    Next
10210     Exit Sub
failed:
10220     captureError "writeWaferHeaders", Erl
10230     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As RecordStore, ByRef skipped As Long, ByVal order As Variant)
10240     On Error GoTo reportFailed
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New RecordStore, metadata As New RecordStore, indices As New RecordStore
    Dim values As Object, chips As Object, seen As Object, phases As Object, shape As Object
10250     Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict(): Set shape = dict()
10260     Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New RecordStore, warnings As Worksheet
10270     Set present = dict(): Set columns = dict()
10280     notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
10290     metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
10300     indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
10310     audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
10320     For i = 1 To files.Count
10330         f = files(i)
10340         If Left$(CStr(f(1)), 6) = lot Then
10350             phase = wt(files, i): phases.Add CStr(i), phase
10360             If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
10370     records.ResetRead
10380     Do While records.ReadNext(r)
10390         If phases.Exists(CStr(r(0))) Then
10400             f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
10410             location = "Validate " & f(0) & " line " & r(5)
10420             chip = f(2) & "|" & r(2) & "|" & r(3)
10430             If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
10440             chips(chip) = Array(f(2), r(2), r(3))
10450             series = phase & "|" & r(1) & "|" & r(7)
10460             key = chip & "|" & series
10470             If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
10480             present(series) = r(8)
10490             seen(r(0) & "|" & r(1)) = True: unit = r(8)
10500             If values.Exists(key) Then
10510                 If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
10520             values(key) = r(4)
10530             audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
10540             If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
10550             If r(2) < xmin Then xmin = r(2)
10560             If r(2) > xmax Then xmax = r(2)
10570             If r(3) < ymin Then ymin = r(3)
10580             If r(3) > ymax Then ymax = r(3)
        End If
    Loop
    Dim id As Variant, k As Variant, coordinate As Variant, xyParts As Variant, geometry As Variant
10590     For Each k In chips.Keys
10600         shape(k) = chips(k)
    Next
10610     For Each id In phases.Keys
10620         f = files(CLng(id))
10630         If chipCounts(f(2)) > 0 Then
10640             For Each coordinate In f(5).Keys
10650                 xyParts = Split(coordinate, "|")
10660                 shape(f(2) & "|" & coordinate) = Array(f(2), CLng(xyParts(0)), CLng(xyParts(1)))
            Next
        End If
    Next
10670     For Each k In shape.Keys
10680         geometry = shape(k)
10690         If geometry(1) < xmin Then xmin = geometry(1)
10700         If geometry(1) > xmax Then xmax = geometry(1)
10710         If geometry(2) < ymin Then ymin = geometry(2)
10720         If geometry(2) > ymax Then ymax = geometry(2)
    Next
10730     For Each id In phases.Keys
10740         For Each t In cfg.Keys
10750             If Not seen.Exists(id & "|" & t) Then
10760                 f = files(CLng(id))
10770                 notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
10780                 skipped = skipped + 1
            End If
        Next
    Next
10790     For phase = 1 To nwt
10800         For Each t In cfg.Keys
10810             For Each kind In Array("CURRENT", "FCNTD", "VMIN")
10820                 key = phase & "|" & t & "|" & kind
10830                 If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
10840     If notes.Count > 1 Then
10850         Set warnings = sheet(b, "Import Warnings")
10860         writeRows warnings, notes, 1, 5
10870         headerBand warnings.Range("A1:E1")
10880         warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long, written As Long, batchRows As Long
10890     width = xmax - xmin + 1: height = ymax - ymin + 1
10900     If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
10910     For w = 1 To 25
10920         location = "Build wafer #" & Format$(w, "00") & " / LOT " & lot
10930         count = chipCounts(w)
10940         sourceFile = "": sourceLine = 0: sourceRecord = "": sourceTNO = Join(cfg.Keys, ",")
10950         For Each id In phases.Keys
10960             f = files(CLng(id))
10970             If f(2) = w Then
10980                 If Len(sourceFile) Then sourceFile = sourceFile & " | "
10990                 sourceFile = sourceFile & f(0)
            End If
        Next
11000         For phase = 1 To nwt
11010             For Each id In phases.Keys
11020                 f = files(CLng(id))
11030                 If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
11040         If count = 0 Then GoTo nextWafer
11050         waferCount = waferCount + 1
11060         Set sh = sheet(b, "#" & Format$(w, "00"))
11070         sh.Range("A1:C1").Merge
11080         headerBand sh.Cells(1, 1).MergeArea
11090         sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
11100         writeWaferHeaders sh, cfg, columns, present, nwt, count, lot, w
11110         written = 0: batchRows = Application.Min(2000, count, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
11120         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
        Dim waferPhases As Object, phaseSummary As String
11130         Set waferPhases = dict(): phaseSummary = ""
11140         For Each id In phases.Keys
11150             f = files(CLng(id))
11160             If f(2) = w Then waferPhases(CStr(phases(id))) = True
        Next
11170         For phase = 1 To nwt
11180             If waferPhases.Exists(CStr(phase)) Then
11190                 If Len(phaseSummary) Then phaseSummary = phaseSummary & " / "
11200                 phaseSummary = phaseSummary & "WT" & phase
            End If
        Next
11210         sh.Range("A2:C2").ClearContents: sh.Range("A2:C2").Merge
11220         sh.Range("A2").Value2 = phaseSummary
11230         headerBand sh.Range("A2:C2")
11240         rr = 0
11250         For Each k In chips.Keys
11260             entry = chips(k)
11270             If entry(0) = w Then
11280                 rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
11290                 For Each id In phases.Keys
11300                     f = files(CLng(id))
11310                     If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
11320                         If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
11330                 For Each series In columns.Keys
11340                     key = k & "|" & series
11350                     If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
11360                 If rr = batchRows Then
11370                     sh.Cells(5 + written, 1).Resize(rr, 2 + columns.Count + nwt).Value2 = body
11380                     written = written + rr: rr = 0: Erase body
11390                     If written < count Then
11400                         batchRows = Application.Min(2000, count - written, Application.Max(1, 20000 \ (2 + columns.Count + nwt)))
11410                         ReDim body(1 To batchRows, 1 To 2 + columns.Count + nwt)
                    End If
                End If
            End If
        Next
11420         headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
11430         headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
11440         sh.Cells(3, 1).Resize(1, 2 + columns.Count + nwt).Interior.Color = RGB(221, 235, 247)
11450         sh.UsedRange.ColumnWidth = 14
11460         sh.Columns("A:B").ColumnWidth = 6
11470         sh.Cells(1, 3).Resize(1, nwt).EntireColumn.ColumnWidth = 6
11480         sh.Cells(4, 1).Resize(count + 1, 2 + columns.Count + nwt).AutoFilter
nextWafer:
    Next
11490     createItemLists b, cfg, columns, present, chips, values, lot
    Dim borderSpans As Object: Set borderSpans = mapBorderSpans(shape, xmin, xmax)
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
11500     For Each series In columns.Keys
11510             mapNumber = mapNumber + 1
11520             progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
11530             Set mapWafers = dict()
11540             For Each k In chips.Keys
11550                 entry = chips(k)
11560                 If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
11570             mapCount = mapWafers.Count
11580             mapColumns = Application.Min(5, mapCount): slot = 0
11590             parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
11600             a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
11610             If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
11620             Set mp = sheet(b, mapName)
11630             location = "Build map " & mp.Name & " / LOT " & lot
11640             mp.Cells(1, 1).Resize(1, Application.Max(8, mapColumns * (width + 1))).Merge
11650             headerBand mp.Range("A1").MergeArea
11660             mp.Rows(1).RowHeight = 30
11670             mp.Range("A1").Font.Size = 20
11680     tryShrinkToFit mp.Range("A1")
11690     mapOuterFrame mp.Range("A1").MergeArea
11700             mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
11710             indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
11720             For orderIndex = 1 To 25
11730                 w = order(orderIndex)
11740                 If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
11750                 row = 2 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

11760                 slot = slot + 1
11770                 mp.Cells(row, col).Resize(1, width + 1).Merge
11780                 headerBand mp.Cells(row, col).MergeArea
11790                 mp.Cells(row, col).MergeArea.Font.Size = 26
11800                 mp.Cells(row, col).MergeArea.Interior.Color = RGB(252, 213, 180)
11810                 mp.Cells(row, col).MergeArea.Font.Color = vbBlack
11820                 tryShrinkToFit mp.Cells(row, col).MergeArea
11830                 mp.Rows(row).RowHeight = 30
11840                 mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
11850                 writeMapGrid mp, row, col, w, series, CStr(kind), shape, values, xmin, xmax, ymin, ymax
11860                 mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(217, 217, 217)
11870                 tryShrinkToFit mp.Cells(row + 1, col).Resize(1, width + 1)
11880                 mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(217, 217, 217)
11890                 tryShrinkToFit mp.Cells(row + 1, col).Resize(height + 1, 1)
11900     mapSolidBorders mp.Cells(row, col).MergeArea
11910     mapSolidBorders mp.Cells(row + 1, col).Resize(1, width + 1)
11920     mapSolidBorders mp.Cells(row + 1, col).Resize(height + 1, 1)
11930     applyMapBorders mp, borderSpans(CStr(w)), row, col, xmin, ymax
11940                 nameMapRange mp, "WM_Data_" & Format$(w, "00"), mp.Cells(row + 2, col + 1).Resize(height, width)
nextMapWafer:
            Next
11950     For i = 0 To mapCount - 1
11960         row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
11970         mapOuterFrame mp.Cells(row, col).Resize(height + 2, width + 1)
    Next
11980             With mp.UsedRange
11990                 .Font.Name = "Calibri"
12000                 .Columns.ColumnWidth = 3.63
            End With
12010             For i = 0 To mapColumns - 1
12020                 mp.Columns(1 + i * (width + 1)).ColumnWidth = 2.75
            Next
12030             For i = 0 To (mapCount - 1) \ mapColumns
12040                 row = 2 + i * (height + 2)
12050                 mp.Rows(row + 1).RowHeight = 15
12060                 mp.Rows(row + 1).Font.Size = 11
12070                 mp.Rows(row + 2).Resize(height).RowHeight = 16
12080                 mp.Rows(row + 2).Resize(height).Font.Size = 10
            Next
12090     For i = 0 To mapCount - 1
12100         row = 2 + (i \ mapColumns) * (height + 2): col = 1 + (i Mod mapColumns) * (width + 1)
12110         mp.Cells(row + 2, col).Resize(height).Font.Size = 11
    Next
12120             createMapColorPanel mp, 3 + (((mapCount - 1) \ mapColumns) + 1) * (height + 2), CStr(kind)
12130             mp.UsedRange.Font.Bold = True
12140             mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
12150     info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
12160     writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
12170     audit.CloseStore
12180     Set audit = Nothing
12190     For Each sh In b.Worksheets
12200         sh.Rows(1).Font.Bold = True
    Next
12210     location = "Format source tables"
12220     info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit
12230     raw.Columns("A").ColumnWidth = 45
12240     raw.Columns("B:H").ColumnWidth = 14
12250     raw.Columns("I").ColumnWidth = 60
12260     raw.Columns("J").ColumnWidth = 16
12270     With info
12280         .Range("A1:E1").Merge
12290         .Range("A1").Value2 = "LOT ID / WT Information"
12300         headerBand .Range("A1:E1")
12310         .Range("A1").Font.Size = 16
12320         .Rows(1).RowHeight = 32
12330         .Range("A2:E2").Merge
12340         .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
12350         .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
12360         .Rows(2).RowHeight = 24
12370         headerBand .Range("A4:E4")
12380         .Columns("A:C").ColumnWidth = 14
12390         .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
12400         .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
12410         .Range("E5:E" & (3 + metadata.Count)).WrapText = True
12420         .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
12430         .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
12440     headerBand ix.Range("A1:G1")
12450     headerBand raw.Range("A1:J1")
12460     info.Activate
12470     Exit Sub
reportFailed:
12480     captureError "report", Erl
12490     Err.Raise errorCode, errorSource, errorDescription
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
12500     Set ArraySheets = b.Worksheets
End Function
Private Function indexListTarget(book As Workbook, ByVal baseName As String, ByVal phase As Long, ByVal kind As String) As Range
    Dim sh As Worksheet, target As Range
12510     For Each sh In book.Worksheets
12520         If sh.Name = baseName Or Left$(sh.Name, Len(baseName) + 1) = baseName & " " Then
12530             Set target = Nothing
12540             On Error Resume Next
12550             Set target = sh.Names("'" & Replace(sh.Name, "'", "''") & "'!LI_WT" & phase & "_" & kind).RefersToRange
12560             Err.Clear
12570             On Error GoTo 0
12580             If Not target Is Nothing Then Set indexListTarget = target: Exit Function
        End If
    Next
End Function
Private Sub indexLink(sh As Worksheet, ByVal row As Long, ByVal col As Long, target As Range, ByVal label As String)
12590     sh.Hyperlinks.Add Anchor:=sh.Cells(row, col), Address:="", SubAddress:="'" & Replace(target.Worksheet.Name, "'", "''") & "'!" & target.Address(False, False), TextToDisplay:=label
End Sub
Private Sub createOutputIndex(book As Workbook, cfg As Object)
    Dim output As Worksheet, source As Worksheet, info As Worksheet, map As Worksheet, target As Range, plot As ChartObject
    Dim sources As New Collection, records As New RecordStore, links As New Collection
    Dim ix As Variant, data As Variant, t As Variant, a As Variant, prefix As String, lot As String
    Dim i As Long, j As Long, row As Long, found As Boolean, item As Variant
12600     On Error GoTo failed
12610     location = "Build output Index"
12620     For Each source In book.Worksheets
12630         If logicalName(source.Name) = "Import Index" Then sources.Add source
    Next
12640     records.Add Array("TNO", "List", "Map", "LOT ID", "WT", "Type", "Unit", "Item name", "Status", "Box Plot")
12650     For Each source In sources
12660         prefix = Left$(source.Name, Len(source.Name) - Len("Import Index"))
12670         Set info = book.Worksheets(prefix & "Import Info")
12680         lot = Left$(CStr(info.Range("D5").Value2), 6)
12690         data = source.Range("A1").Resize(source.Cells(source.Rows.Count, 1).End(xlUp).Row, 7).Value2
12700         For Each t In cfg.Keys
12710             found = False: a = cfg(t)
12720             For i = 2 To UBound(data, 1)
12730                 If CStr(data(i, 2)) = CStr(t) Then
12740                     Set target = indexListTarget(book, prefix & "List T" & t, CLng(data(i, 1)), CStr(data(i, 3)))
12750                     If target Is Nothing Then fail "Missing List link target for LOT " & lot & ", TNO " & t & ", WT" & data(i, 1)
12760                     Set map = book.Worksheets(CStr(data(i, 7)))
12770                     Set plot = Nothing
12780                     On Error Resume Next
12790                     Set plot = target.Worksheet.ChartObjects("BP_WT" & data(i, 1) & "_" & data(i, 3))
12800                     Err.Clear
12810                     On Error GoTo failed
12820                     If plot Is Nothing Then
12830                         records.Add Array(CLng(t), "Open List", "Open Map", lot, "WT" & data(i, 1), data(i, 3), data(i, 4), a(1), "Imported", "No numeric data")
12840                         links.Add Array(records.Count + 3, target.Worksheet.Name, target.Address(False, False), map.Name, "")
                    Else
12850                         records.Add Array(CLng(t), "Open List", "Open Map", lot, "WT" & data(i, 1), data(i, 3), data(i, 4), a(1), "Imported", "Open Plot")
12860                         links.Add Array(records.Count + 3, target.Worksheet.Name, target.Address(False, False), map.Name, plot.TopLeftCell.Address(False, False))
                    End If
12870                     found = True
                End If
            Next
12880             If Not found Then records.Add Array(CLng(t), "", "", lot, "", "", "", a(1), "Skipped: no data", "")
        Next
    Next
12890     Set output = sheet(book, "Index")
12900     writeRows output, records, 4, 10
12910     output.Move Before:=book.Sheets(1)
12920     output.Range("A1:J1").Merge: output.Range("A1").Value2 = "SRAM | Report Index"
12930     headerBand output.Range("A1:J1"): output.Range("A1").Font.Size = 20: output.Rows(1).RowHeight = 32
12940     output.Range("A2:J2").Merge: output.Range("A2").Value2 = "Click TNO or Open List / Open Map. Each row identifies a LOT, WT and measurement."
12950     output.Range("A2:J2").Interior.Color = RGB(221, 235, 247): output.Rows(2).RowHeight = 26
12960     output.Range("A3:J3").Merge: output.Range("A3").Value2 = sources.Count & " LOT group(s) | " & cfg.Count & " configured TNO(s) | " & records.Count - 1 & " index row(s)"
12970     output.Range("A:J").Font.Name = "Calibri": output.Range("A:J").Font.Bold = True
12980     output.Columns("A").ColumnWidth = 11: output.Columns("B:C").ColumnWidth = 14
12990     output.Columns("D").ColumnWidth = 14: output.Columns("E").ColumnWidth = 9
13000     output.Columns("F").ColumnWidth = 14: output.Columns("G").ColumnWidth = 9
13010     output.Columns("H").ColumnWidth = 60: output.Columns("I").ColumnWidth = 24: output.Columns("J").ColumnWidth = 16
13020     headerBand output.Range("A4:J4")
13030     output.Range("A4:J" & records.Count + 3).AutoFilter
13040     output.Range("A4:J" & records.Count + 3).HorizontalAlignment = xlCenter
13050     mapSolidBorders output.Range("A4:J" & records.Count + 3)
13060     For Each item In links
13070         row = CLng(item(0))
13080         Set target = book.Worksheets(CStr(item(1))).Range(CStr(item(2)))
13090         indexLink output, row, 1, target, CStr(output.Cells(row, 1).Value2)
13100         output.Cells(row, 1).Value2 = CLng(output.Cells(row, 1).Value2)
13110         indexLink output, row, 2, target, "Open List"
13120         indexLink output, row, 3, book.Worksheets(CStr(item(3))).Range("A1"), "Open Map"
13130         If Len(CStr(item(4))) Then indexLink output, row, 10, book.Worksheets(CStr(item(1))).Range(CStr(item(4))), "Open Plot"
    Next
13140     records.CloseStore
13150     output.Activate
13160     Exit Sub
failed:
13170     captureError "createOutputIndex", Erl
13180     Err.Raise errorCode, errorSource, errorDescription
End Sub
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New RecordStore, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
13190     oldAlerts = Application.DisplayAlerts
13200     If running Then Err.Raise vbObjectError + 304, , "An import is already running"
13210     resetError
13220     location = "Initialize import"
13230     running = True
13240     oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
13250     Application.DisplayStatusBar = True
13260     runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0: lastFraction = 0
13270     On Error GoTo bad
13280     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
13290     started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
13300     progress 0, "Validating Config", True
13310     fileTotal = paths.Count: fileNumber = 0
13320     If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
13330     For Each p In paths
13340         fileNumber = fileNumber + 1
13350         progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
13360         readASC CStr(p), cfg, files, records, chunk
13370         f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
13380     location = "Create output folder: " & parent
13390     stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
13400     dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long, importedCount As Long
13410     importedCount = records.Count
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
13420     lotTotal = lots.Count: lotNumber = 0

13430     For Each lot In lots.Keys
13440         lotNumber = lotNumber + 1
13450         progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
13460         location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
13470         b.Styles("Normal").Font.Name = "Calibri"
13480         b.Styles("Normal").Font.Size = 11
13490         b.Styles("Normal").HorizontalAlignment = xlCenter
13500         b.Styles("Normal").VerticalAlignment = xlCenter
13510         report b, CStr(lot), cfg, files, records, skipped, order
13520         prefix = ""
13530         If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
13540         If prefix <> "" Then
13550             For Each sh In b.Worksheets
13560                 sh.Name = prefix & sh.Name
            Next
13570             For Each sh In b.Worksheets
13580                 If logicalName(sh.Name) = "Raw Continuation" Then
13590                     For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
13600                         sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
                    Next
                End If
            Next
13610             Set sh = b.Worksheets(prefix & "Import Index")
13620             For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
13630                 sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
13640         If combined Is Nothing Then
13650             Set combined = b: Set b = Nothing
        Else
13660             location = "Copy LOT " & lot & " into combined report"
13670             b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
13680             b.Close False: Set b = Nothing
        End If
    Next
13690     records.CloseStore
13700     Set records = Nothing
13710     CreateListBoxPlots combined
13720     createOutputIndex combined, cfg
13730     SortMapSheets combined
13740     pcs = 0: maxWT = 0
13750     For Each sh In combined.Worksheets
13760         If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
13770     For fileIndex = 1 To files.Count
13780         maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
13790     f = files(1): safe = Left$(CStr(f(1)), 6)
13800     For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
13810         safe = Replace(safe, ch, "_")
    Next
13820     wtLabel = "WT1"
13830     If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
13840     If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
13850     reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
13860     progress 0.97, "Saving combined report", True
13870     location = "Save combined report: " & fs.BuildPath(stage, reportName)
13880     combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
13890     FreezeReportPanes combined
13900     combined.Save
13910     reportNames.Add reportName
13920     combined.Close False: Set combined = Nothing
13930     location = "Publish report folder: " & dest
13940     fs.MoveFolder stage, dest: stage = ""
13950     If openReports Then
13960         For Each reportPath In reportNames
13970             progress 0.99, "Opening " & reportPath, True
13980             On Error Resume Next
13990             Err.Clear
14000             Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
14010             If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
14020             On Error GoTo bad
        Next
    End If
14030     progress 1, "Complete", True
14040     seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
14050     RunBatch = "1 report / " & files.Count & " files / " & importedCount & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
14060     restoreStatus oldStatus: Application.DisplayStatusBar = oldStatusVisible
14070     running = False
14080     Application.ScreenUpdating = oldScreen
14090     Exit Function
bad:
14100     captureError "RunBatch", Erl
14110     msg = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(msg)
14120     msg = msg & vbCrLf & "Error log: " & logPath
14130     lastFailure = msg
14140     On Error Resume Next
14150     records.CloseStore
14160     Set records = Nothing
14170     If Not b Is Nothing Then b.Close False
14180     If Not combined Is Nothing Then combined.Close False
14190     Application.DisplayAlerts = oldAlerts
14200     If Len(stage) Then
14210         If fs.FolderExists(stage) Then fs.DeleteFolder stage, True
    End If
14220     Application.ScreenUpdating = oldScreen
14230     restoreStatus oldStatus: Application.DisplayStatusBar = oldStatusVisible
14240     running = False
14250     On Error GoTo 0: Err.Raise errorCode, errorSource, msg
End Function
Private Function logicalName(ByVal name As String) As String
14260     logicalName = name
14270     If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
14280     Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
14290     Set win = book.Windows(1)
14300     For Each sh In book.Worksheets
14310         freezeRows = 1: freezeColumns = 0
14320         If Left$(logicalName(sh.Name), 1) = "#" Then
14330             freezeRows = 4: freezeColumns = 2
14340             For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
14350                 If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
14360                 freezeColumns = c
            Next
        ElseIf Left$(logicalName(sh.Name), 6) = "List T" Then
14370             freezeRows = 2: freezeColumns = 2
        ElseIf logicalName(sh.Name) = "Index" Then
14380             freezeRows = 4: freezeColumns = 3
        ElseIf logicalName(sh.Name) = "Import Info" Then
14390             freezeRows = 4
        End If
        ' Pane settings are optional display features.
14400         On Error Resume Next
14410         book.Activate
14420         sh.Activate
14430         Set win = Application.ActiveWindow
14440         win.View = xlNormalView
14450         win.WindowState = xlNormal
14460         sh.Cells(freezeRows + 1, freezeColumns + 1).Select
14470         If win.FreezePanes Then win.FreezePanes = False
14480         win.SplitColumn = freezeColumns
14490         win.SplitRow = freezeRows
14500         win.FreezePanes = True
14510         If Not match(logicalName(sh.Name), "^T\d+ WT\d+") Is Nothing Then
14520             win.Zoom = 100
14530             sh.Range("A2").Select
14540             win.ScrollRow = 1: win.ScrollColumn = 1
        End If
14550         On Error GoTo 0
    Next
14560     book.Worksheets(1).Activate
14570     Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet, button As Button
    Dim m As Object, other As Object, i As Long, position As Long
14580     For Each sh In book.Worksheets
14590         Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
14600         If Not m Is Nothing Then
14610             position = maps.Count + 1
14620             For i = 1 To maps.Count
14630                 Set candidate = maps(i)
14640                 Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
14650                 If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
14660                     position = i: Exit For
                End If
14670                 If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
14680                     If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
14690                         position = i: Exit For
                    End If
14700                     If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
14710                         position = i: Exit For
                    End If
                End If
            Next
14720             If position <= maps.Count Then
14730                 maps.Add sh, Before:=position
            Else
14740                 maps.Add sh
            End If
        End If
    Next
    Dim wafers As New Collection, lists As New Collection
14750     For Each sh In book.Worksheets
14760         If Left$(logicalName(sh.Name), 1) = "#" Then wafers.Add sh
14770         If Left$(logicalName(sh.Name), 6) = "List T" Then lists.Add sh
    Next
14780     For Each sh In wafers
14790         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
14800     For i = 1 To maps.Count
14810         Set sh = maps(i)
14820         For Each button In sh.Buttons
14830             If button.Caption = "Apply Colors" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ApplyMapColors"
14840             If button.Caption = "Box Plot" Then button.Delete
14850             button.Font.Bold = True
        Next
14860         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
14870     For Each sh In lists
14880         For Each button In sh.Buttons
14890             If button.Caption = "Refresh Box Plots" Then button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RefreshListBoxPlots"
14900             button.Font.Bold = True
        Next
14910         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
14920     For Each logName In Array("Import Info", "Import Index", "Records", "Raw Continuation", "Import Warnings", "Log", "Box Plot Data")
14930         For Each sh In book.Worksheets
14940             If logicalName(sh.Name) = logName Or (Left$(logicalName(sh.Name), Len(logName) + 1) = logName & " " And IsNumeric(Mid$(logicalName(sh.Name), Len(logName) + 2))) Then
14950                 logs.Add sh
            End If
        Next
    Next
14960     For Each sh In logs
14970         If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
14980     book.Worksheets(1).Activate
14990     SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
15000     If running Then Exit Sub
15010     resetError
15020     location = "Sort open map sheets"
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
15030     On Error GoTo bad
15040     oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
15050     For Each book In Application.Workbooks
15060         eligible = False
15070         For Each sh In book.Worksheets
15080             If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
15090         If eligible Then total = total + SortMapSheets(book)
    Next
15100     Application.ScreenUpdating = oldScreen
15110     MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
15120     Exit Sub
bad:
15130     captureError "SortOpenMaps", Erl
    Dim detail As String: detail = errorDetails()
    Dim logPath As String: logPath = saveErrorLog(detail)
15140     Application.ScreenUpdating = oldScreen
15150     MsgBox detail & vbCrLf & "Error log: " & logPath, vbExclamation, "SRAM Map Error"

End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
15160     On Error GoTo bad
15170     Set fd = Application.FileDialog(msoFileDialogFilePicker)
15180     fd.Title = "Select ASC files"
15190     fd.ButtonName = "Import"
15200     fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
15210     If fd.Show <> -1 Then Exit Sub
15220     For Each p In fd.SelectedItems: paths.Add CStr(p): Next
15230     parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
15240     MsgBox RunBatch(paths, parent), vbInformation
15250     Exit Sub
bad:
15260     MsgBox IIf(lastFailure = "", Err.Description, lastFailure), vbExclamation, "SRAM Import Error " & Err.Number
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False, Optional ByVal chunk As Long = 7) As String
    Dim paths As New Collection, p As Variant
15270     On Error GoTo failed
15280     For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
15290     VerifyBatch = RunBatch(paths, parent, chunk, openReports)
15300     Exit Function
failed:
15310     VerifyBatch = "ERROR " & IIf(lastFailure = "", Err.Description, lastFailure)
End Function
