Attribute VB_Name = "Measurement"
Option Explicit
Private Const NUM As String = "([-+]?[0-9]*\.?[0-9]+([Ee][-+]?[0-9]+)?)"
Private location As String
Private runStarted As Double, lastProgress As Double
Private fileNumber As Long, fileTotal As Long, lotNumber As Long, lotTotal As Long
Private running As Boolean
Private Function elapsedText() As String
    Dim seconds As Long
    seconds = CLng(((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#)
    elapsedText = Format$(seconds \ 3600, "00") & ":" & Format$((seconds \ 60) Mod 60, "00") & ":" & Format$(seconds Mod 60, "00")
End Function
Private Sub progress(ByVal fraction As Double, ByVal stageName As String, Optional ByVal force As Boolean = False)
    If Not running Then Exit Sub
    If Not force And ((CDbl(Date) + Timer / 86400#) - lastProgress) * 86400# < 0.2 Then Exit Sub
    lastProgress = (CDbl(Date) + Timer / 86400#)
    Dim filled As Long
    filled = Int(fraction * 20)
    Application.StatusBar = "[" & String$(filled, "|") & String$(20 - filled, ".") & "] " & Format$(fraction, "0%") & "  " & stageName & "  | Elapsed " & elapsedText()
    DoEvents
End Sub
Private Function dict() As Object
    Set dict = CreateObject("Scripting.Dictionary")
End Function
Private Sub fail(ByVal msg As String)
    Err.Raise vbObjectError + 301, "Measurement", location & vbCrLf & msg
End Sub
Private Function match(ByVal s As String, ByVal pattern As String) As Object
    Static cache As Object
    Dim rx As Object, hits As Object
    If cache Is Nothing Then Set cache = dict()
    If Not cache.Exists(pattern) Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.pattern = pattern: rx.IgnoreCase = True
        cache.Add pattern, rx
    End If
    Set hits = cache(pattern).Execute(s)
    If hits.Count Then Set match = hits(0)
End Function
Private Function field(ByVal s As String, ByVal label As String) As String
    Dim m As Object
    Set m = match(s, "\b(" & label & ")\s*[:=]\s*([^\s,;\]]+)")
    If Not m Is Nothing Then field = m.SubMatches(1)
End Function
Private Function integerKey(ByVal s As String) As String
    If match(s, "^\d+$") Is Nothing Then fail "Invalid integer: " & s
    integerKey = CStr(CLng(s))
End Function
Private Function configuration() As Object
    Dim d As Object, sh As Worksheet, r As Long, k As String, u As String, nm As String, borderMode As String
    Set d = dict(): Set sh = ThisWorkbook.Worksheets("Config")
    For r = 5 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
        location = "Config row " & r
        If Application.CountA(sh.Cells(r, 1).Resize(1, 3)) Then
            k = integerKey(Trim$(CStr(sh.Cells(r, 1).Value2)))
            u = UCase$(Trim$(sh.Cells(r, 2).Value2))
            nm = Trim$(sh.Cells(r, 3).Value2)
            Dim prior As Variant
            If d.Exists(k) Then
                prior = d(k)
                If prior(1) = "" Then prior(1) = nm
                If u <> "" Then
                    If prior(0) = "" Then
                        prior(0) = u: prior(2) = r
                    ElseIf prior(0) <> u Then
                        prior(3) = r
                    End If
                End If
                d(k) = prior
            Else
                d.Add k, Array(u, nm, r, 0)
            End If
        End If
    Next
    If d.Count = 0 Then fail "No configured TNO"
    Set configuration = d
End Function
Private Sub readASC(ByVal path As String, cfg As Object, files As Collection, rows As Collection, ByVal chunk As Long)
    Dim f As Integer, buf As String, tail As String, n As Long, p As Long, ln As Long
    Dim lot As String, w As String, st As String, t As String, x As String, y As String
    Dim categories As Object: Set categories = dict()
    Dim msg As String, line As String
    On Error GoTo bad
    location = "Open " & path: f = FreeFile: Open path For Binary Access Read As #f
    Do While Loc(f) < LOF(f)
        n = LOF(f) - Loc(f): If n > chunk Then n = chunk
        buf = Space$(n): Get #f, , buf: tail = tail & buf
        progress 0.5 * ((fileNumber - 1) + Loc(f) / Application.Max(1, LOF(f))) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal
        p = InStr(tail, vbLf)
        Do While p > 0
            line = Left$(tail, p - 1): tail = Mid$(tail, p + 1)
            ln = ln + 1
            parseLine Replace(line, vbCr, ""), path, ln, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
            p = InStr(tail, vbLf)
        Loop
    Loop
    If Len(tail) Then parseLine Replace(tail, vbCr, ""), path, ln + 1, cfg, files.Count + 1, rows, lot, w, st, t, x, y, categories
    Close #f: f = 0
    If lot = "" Or w = "" Or st = "" Then fail "Missing LOT/WNO/STEP"
    Dim rank As Long, m As Object
    Set m = match(st, "^[A-Za-z_-]*(\d+)$")
    If m Is Nothing Then fail "Expected numeric STEP or a prefix plus number"
    rank = CLng(m.SubMatches(0)): files.Add Array(path, lot, CLng(w), st, rank, categories)
    Exit Sub
bad:
    msg = Err.Description: If f Then Close #f
    Err.Raise vbObjectError + 302, , msg
End Sub
Private Sub parseLine(ByVal s As String, path As String, ByVal ln As Long, cfg As Object, ByVal idx As Long, rows As Collection, lot As String, w As String, st As String, t As String, x As String, y As String, categories As Object)
    Dim m As Object, k As String, a As Variant, v As Variant, u As String, tag As String, voltage As Variant
    location = "Parse " & path & " line " & ln
    Dim original As String: original = s
    k = field(s, "LOTID|LOT")
    If k <> "" Then
        If lot <> "" And k <> lot Then fail "LOT changes within file"
        lot = k
    End If
    k = field(s, "WNO")
    If k <> "" Then
        k = integerKey(k)
        If CLng(k) < 1 Or CLng(k) > 25 Or (w <> "" And k <> w) Then fail "Invalid or inconsistent WNO"
        w = k
    End If
    k = field(s, "STEP")
    If k <> "" Then
        If st <> "" And st <> k Then fail "STEP changes within file"
        st = k
    End If
    Set m = match(s, "^\s*TNO\s*=\s*(\d+)(\s|,|;|$)")
    If Not m Is Nothing Then
        t = integerKey(m.SubMatches(0)): x = "": y = ""
        s = Mid$(s, m.Length + 1)
    ElseIf Not match(s, "^\s*TNO\s*=") Is Nothing Then
        fail "Malformed section TNO"
    End If
    If t = "1000" And field(s, "CATLST") <> "" Then
        k = field(s, "X"): If k <> "" Then x = k
        k = field(s, "Y"): If k <> "" Then y = k
        Dim bits As String, category As Long, coord As String
        bits = field(s, "CATLST")
        If match(bits, "^[01]+$") Is Nothing Then fail "Invalid CATLST"
        If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "CATLST requires chip X/Y"
        coord = CLng(x) & "|" & CLng(y): category = InStr(bits, "1")
        If category > 0 Then
            If categories.Exists(coord) Then
                If categories(coord) <> category Then fail "Conflicting CATLST for chip " & coord
            End If
            categories(coord) = category
        End If
        Exit Sub
    End If
    If Not cfg.Exists(t) Then Exit Sub
    k = field(s, "TNO")
    If k <> "" Then
        If integerKey(k) <> t Then fail "Record TNO differs from section " & t
    End If
    k = field(s, "X"): If k <> "" Then x = k
    k = field(s, "Y"): If k <> "" Then y = k
    Static labels As Object
    If labels Is Nothing Then
        Set labels = CreateObject("VBScript.RegExp")
        labels.Global = True: labels.IgnoreCase = True
        labels.pattern = "\b(CURRENT|FCNTD|VMIN)\s*[:=]\s*"
    End If
    Dim hit As Object, tail As String
    For Each hit In labels.Execute(s)
        tag = UCase$(hit.SubMatches(0))
        tail = Mid$(s, hit.FirstIndex + hit.Length + 1)
        u = ""
        Select Case tag
        Case "CURRENT"
            Set m = match(tail, "^" & NUM & "\s*(MA|UA)(?=[\s,;\]]|$)")
            a = cfg(t)
            If a(3) <> 0 Then fail "TNO " & t & ": conflicting CURRENT units in Config rows " & a(2) & " and " & a(3)
            Select Case a(0)
            Case "", "UA": u = "uA"
            Case "MA": u = "mA"
            Case Else: fail "Config row " & a(2) & ": CURRENT unit must be mA, uA or blank"
            End Select
            If m Is Nothing Then
                If match(tail, "^[*#?/\-]+(\s*(MA|UA))?(?=[\s,;\]]|$)") Is Nothing Then
                    fail "CURRENT requires a numeric value with mA/uA or an unavailable-value symbol"
                End If
                v = "-"
            Else
                v = Val(m.SubMatches(0))
                If UCase$(m.SubMatches(2)) = "MA" And u = "uA" Then v = v * 1000#
                If UCase$(m.SubMatches(2)) = "UA" And u = "mA" Then v = v / 1000#
            End If
        Case "FCNTD"
            Set m = match(tail, "^(\d+)(?=[\s,;\]]|$)")
            If m Is Nothing Then
                If match(tail, "^[*#?/\-]+(?=[\s,;\]]|$)") Is Nothing Then fail "FCNTD requires a nonnegative integer or an unavailable-value symbol"
                v = "-"
            Else
                v = Val(m.SubMatches(0))
            End If
        Case "VMIN"
            Set m = match(tail, "^" & NUM & "(\s*(MV|V)\b)?(?=[\s,;\]]|$)")
            u = "V"
            If m Is Nothing Then
                If match(tail, "^[*#?/\-]+(\s*(MV|V))?(?=[\s,;\]]|$)") Is Nothing Then fail "VMIN requires a numeric voltage or an unavailable-value symbol"
                v = "-"
            Else
                v = Val(m.SubMatches(0))
                If UCase$(m.SubMatches(3)) = "MV" Then v = v / 1000#
            End If
        End Select
        If match(x, "^-?\d+$") Is Nothing Or match(y, "^-?\d+$") Is Nothing Then fail "Missing/invalid chip X/Y"
        rows.Add Array(idx, t, CLng(x), CLng(y), v, ln, original, tag, u)
    Next
End Sub
Private Function sheet(b As Workbook, ByVal n As String) As Worksheet
    Set sheet = b.Worksheets.Add(After:=b.Sheets(b.Sheets.Count)): sheet.Name = n
End Function
Private Sub writeRows(sh As Worksheet, records As Collection, ByVal top As Long, ByVal width As Long)
    Dim data() As Variant, i As Long, j As Long, a As Variant
    If records.Count = 0 Then Exit Sub
    ReDim data(1 To records.Count, 1 To width)
    For i = 1 To records.Count
        a = records(i)
        For j = 1 To width
            data(i, j) = a(j - 1)
        Next
    Next
    sh.Cells(top, 1).Resize(records.Count, width).Value2 = data
End Sub
Private Function wt(files As Collection, ByVal idx As Long) As Long
    Dim a As Variant, b As Variant, i As Long, steps As Object
    Set steps = dict()
    a = files(idx): wt = 1
    For i = 1 To files.Count
        b = files(i)
        If Left$(CStr(a(1)), 6) = Left$(CStr(b(1)), 6) And a(2) = b(2) Then steps(CStr(b(4))) = True
    Next
    If steps.Count > 3 Then fail "More than three steps for wafer: " & a(0)
    Dim stepNumber As Variant
    For Each stepNumber In steps.Keys
        If CLng(stepNumber) < a(4) Then wt = wt + 1
    Next
End Function
Private Sub scaleCells(r As Range, ByVal specials As Boolean, Optional ByVal mapScale As Boolean = False)
    Dim c As FormatCondition, sc As ColorScale

    If specials Then
        r.NumberFormat = "General"
        Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""-""")
        c.Interior.Color = RGB(217, 217, 217): c.StopIfTrue = True
        Set c = r.FormatConditions.Add(xlCellValue, xlEqual, "=""Pass""")
        c.Interior.Color = RGB(221, 235, 247): c.StopIfTrue = True
    End If
    If mapScale Then
        Set sc = r.FormatConditions.AddColorScale(2)
        sc.ColorScaleCriteria(1).FormatColor.Color = RGB(198, 224, 180)
        sc.ColorScaleCriteria(2).FormatColor.Color = RGB(244, 176, 132)
        sc.SetLastPriority
    End If
End Sub
Private Function displayValue(ByVal value As Variant, ByVal kind As String) As Variant
    displayValue = value
    If kind = "VMIN" And IsNumeric(value) Then
        If value = -99.99 Then displayValue = "-"
        If value = 99.99 Then displayValue = "Pass"
    End If
End Function
Private Sub headerBand(r As Range)
    r.Interior.Color = RGB(23, 50, 77)
    r.Font.Color = vbWhite: r.Font.Bold = True: r.RowHeight = 26
End Sub
Private Function waferOrder() As Variant
    Dim result(1 To 25) As Long, used As Object, r As Long, n As Long, text As String, count As Long
    Set used = dict()
    For r = 1 To 25
        location = "Config row " & r + 4 & " / Map order"
        text = Trim$(CStr(ThisWorkbook.Worksheets("Config").Cells(r + 4, 4).Value2))
        If Left$(text, 1) = "#" Then text = Mid$(text, 2)
        If text <> "" Then
            n = CLng(integerKey(text))
            If n < 1 Or n > 25 Then fail "Wafer number must be #01 through #25"
            If used.Exists(CStr(n)) Then fail "Repeated wafer #" & Format$(n, "00") & "; first set at Config row " & used(CStr(n))
            used.Add CStr(n), r + 4
            count = count + 1: result(count) = n
        End If
    Next
    For r = 1 To 25
        If result(r) = 0 Then
            For n = 1 To 25
                If Not used.Exists(CStr(n)) Then
                    count = count + 1: result(count) = n: used.Add CStr(n), r + 4: Exit For
                End If
            Next
        End If
    Next
    waferOrder = result
End Function
Private Sub report(b As Workbook, ByVal lot As String, cfg As Object, files As Collection, records As Collection, ByRef skipped As Long, ByVal order As Variant)
    Dim info As Worksheet, ix As Worksheet, raw As Worksheet, sh As Worksheet, mp As Worksheet
    Dim audit As New Collection, metadata As New Collection, indices As New Collection
    Dim values As Object, chips As Object, seen As Object, phases As Object
    Set values = dict(): Set chips = dict(): Set seen = dict(): Set phases = dict()
    Set info = b.Sheets(1): info.Name = "Import Info": Set ix = sheet(b, "Import Index"): Set raw = sheet(b, "Records")
    Dim present As Object, columns As Object, notes As New Collection, warnings As Worksheet
    Set present = dict(): Set columns = dict()
    notes.Add Array("Source ASC", "Wafer", "WT", "TNO", "Status")
    Dim chipCounts(1 To 25) As Long, waferCount As Long
    metadata.Add Array("Wafer", "WT", "STEP", "LOT ID", "Source ASC")
    indices.Add Array("WT", "TNO", "Type", "Unit", "Item name", "Wafer column", "Map")
    audit.Add Array("Source file", "Line", "WT", "TNO", "X", "Y", "Value", "Unit", "Raw record", "Measurement")
    Dim i As Long, f As Variant, a As Variant, r As Variant, t As Variant, key As String, chip As String, phase As Long, w As Long, nwt As Long
    Dim xmin As Long, xmax As Long, ymin As Long, ymax As Long, init As Boolean
    For i = 1 To files.Count
        f = files(i)
        If Left$(CStr(f(1)), 6) = lot Then
            phase = wt(files, i): phases.Add CStr(i), phase
            If phase > nwt Then nwt = phase

        End If
    Next
    Dim kind As Variant, unit As String, series As Variant, parts As Variant, mapName As String
    Dim multiplicity As Object: Set multiplicity = dict()
    For Each r In records
        If phases.Exists(CStr(r(0))) Then
            f = files(r(0)): phase = phases(CStr(r(0))): a = cfg(r(1))
            location = "Validate " & f(0) & " line " & r(5)
            chip = f(2) & "|" & r(2) & "|" & r(3)
            If Not chips.Exists(chip) Then chipCounts(f(2)) = chipCounts(f(2)) + 1
            chips(chip) = Array(f(2), r(2), r(3))
            series = phase & "|" & r(1) & "|" & r(7)
            key = chip & "|" & series
            If Not present.Exists(series) Then multiplicity(phase & "|" & r(1)) = multiplicity(phase & "|" & r(1)) + 1
            present(series) = r(8)
            seen(r(0) & "|" & r(1)) = True: unit = r(8)
            If values.Exists(key) Then
                If values(key) <> r(4) Then fail "Conflicting duplicate for chip/TNO/WT"
            End If
            values(key) = r(4)
            audit.Add Array(f(0), r(5), phase, CLng(r(1)), r(2), r(3), r(4), unit, r(6), r(7))
            If Not init Then xmin = r(2): xmax = xmin: ymin = r(3): ymax = ymin: init = True
            If r(2) < xmin Then xmin = r(2)
            If r(2) > xmax Then xmax = r(2)
            If r(3) < ymin Then ymin = r(3)
            If r(3) > ymax Then ymax = r(3)
        End If
    Next
    Dim id As Variant, k As Variant
    For Each id In phases.Keys
        For Each t In cfg.Keys
            If Not seen.Exists(id & "|" & t) Then
                f = files(CLng(id))
                notes.Add Array(f(0), "#" & Format$(f(2), "00"), "WT" & phases(id), CLng(t), "Skipped: no matching measurement")
                skipped = skipped + 1
            End If
        Next
    Next
    For phase = 1 To nwt
        For Each t In cfg.Keys
            For Each kind In Array("CURRENT", "FCNTD", "VMIN")
                key = phase & "|" & t & "|" & kind
                If present.Exists(key) Then columns.Add key, columns.Count + nwt + 3
            Next
        Next
    Next
    If notes.Count > 1 Then
        Set warnings = sheet(b, "Import Warnings")
        writeRows warnings, notes, 1, 5
        headerBand warnings.Range("A1:E1")
        warnings.UsedRange.Columns.AutoFit
    End If
    Dim width As Long, height As Long, col As Long, row As Long, entry As Variant, body() As Variant, rr As Long, count As Long
    width = xmax - xmin + 1: height = ymax - ymin + 1
    If width * 5# + 14 > 16384 Or height * 5# + 20 > 1048576 Then fail "Chip extent exceeds Excel map limits"
    For w = 1 To 25
        count = chipCounts(w)
        For phase = 1 To nwt
            For Each id In phases.Keys
                f = files(CLng(id))
                If f(2) = w And phases(id) = phase Then metadata.Add Array("#" & Format$(w, "00"), "WT" & phase, f(3), f(1), f(0))
            Next
        Next
        If count = 0 Then GoTo nextWafer
        waferCount = waferCount + 1
        Set sh = sheet(b, "#" & Format$(w, "00"))
        sh.Cells(1, 1).Resize(1, 2 + columns.Count + nwt).Merge
        headerBand sh.Cells(1, 1).MergeArea
        sh.Range("A1").Value2 = Left$(lot, 6) & " / " & sh.Name
        sh.Range("A4:B4").Value2 = Array("X", "Y")
        If count Then ReDim body(1 To count, 1 To 2 + columns.Count + nwt)
        For Each series In columns.Keys
            parts = Split(series, "|"): t = parts(1): kind = parts(2)
            a = cfg(t): col = columns(series): unit = present(series)
            sh.Cells(2, col).Value2 = "WT" & parts(0) & " " & kind
            If kind = "CURRENT" Then sh.Cells(3, col).Value2 = unit
            sh.Cells(4, col).Value2 = CLng(t)
            If Len(a(1)) Then sh.Cells(4, col).AddComment CStr(a(1))
            If kind = "VMIN" Then scaleCells sh.Cells(5, col).Resize(count), True
        Next
        For phase = 1 To nwt
            sh.Cells(2, 2 + phase).Value2 = "WT" & phase
            sh.Cells(4, 2 + phase).Value2 = "CAT"
        Next
        rr = 0
        For Each k In chips.Keys
            entry = chips(k)
            If entry(0) = w Then
                rr = rr + 1: body(rr, 1) = entry(1): body(rr, 2) = entry(2)
                For Each id In phases.Keys
                    f = files(CLng(id))
                    If f(2) = w Then
                        Dim xy As String: xy = entry(1) & "|" & entry(2)
                        If f(5).Exists(xy) Then body(rr, 2 + phases(id)) = f(5)(xy)
                    End If
                Next
                For Each series In columns.Keys
                    key = k & "|" & series
                    If values.Exists(key) Then body(rr, columns(series)) = displayValue(values(key), Split(series, "|")(2))
                Next
            End If
        Next
        If count Then sh.Cells(5, 1).Resize(count, UBound(body, 2)).Value2 = body
        headerBand sh.Cells(4, 1).Resize(1, 2 + columns.Count)
        headerBand sh.Cells(4, 3 + columns.Count).Resize(1, nwt)
        sh.Cells(3, 1).Resize(1, UBound(body, 2)).Interior.Color = RGB(221, 235, 247)
        sh.UsedRange.ColumnWidth = 14
nextWafer:
    Next
    Dim mapWafers As Object, mapCount As Long, mapColumns As Long, slot As Long, mapNumber As Long
    For Each series In columns.Keys
            mapNumber = mapNumber + 1
            progress 0.5 + 0.45 * ((lotNumber - 1) + mapNumber / columns.Count) / lotTotal, "Building maps " & mapNumber & "/" & columns.Count
            Set mapWafers = dict()
            For Each k In chips.Keys
                entry = chips(k)
                If values.Exists(k & "|" & series) Then mapWafers(CStr(entry(0))) = True
            Next
            mapCount = mapWafers.Count
            mapColumns = Application.Min(5, mapCount): slot = 0
            parts = Split(series, "|"): phase = CLng(parts(0)): t = parts(1): kind = parts(2)
            a = cfg(t): unit = present(series): mapName = "T" & t & " WT" & phase
            If multiplicity(phase & "|" & t) > 1 Then mapName = mapName & " " & kind
            Set mp = sheet(b, mapName)
            mp.Cells(1, 1).Resize(1, mapColumns * (width + 1)).Merge
            headerBand mp.Range("A1").MergeArea
            mp.Rows(1).RowHeight = 32
            mp.Range("A1").Font.Size = 16
            mp.Range("A1").Value2 = Left$(lot, 6) & " / " & a(1) & " / " & mp.Name & IIf(unit = "", "", " [" & unit & "]")
            indices.Add Array(phase, CLng(t), kind, unit, a(1), columns(series), mp.Name)
            Dim orderIndex As Long
            For orderIndex = 1 To 25
                w = order(orderIndex)
                If Not mapWafers.Exists(CStr(w)) Then GoTo nextMapWafer
                row = 4 + (slot \ mapColumns) * (height + 2): col = 1 + (slot Mod mapColumns) * (width + 1)

                slot = slot + 1
                mp.Cells(row, col).Resize(1, width + 1).Merge
                headerBand mp.Cells(row, col).MergeArea
                mp.Cells(row, col).Value2 = "#" & Format$(w, "00")
                ReDim body(1 To height + 1, 1 To width + 1)
                For i = 1 To width: body(1, i + 1) = xmin + i - 1: Next
                For i = 1 To height: body(i + 1, 1) = ymax - i + 1: Next
                For Each k In chips.Keys
                    entry = chips(k)
                    If entry(0) = w Then
                        key = k & "|" & series
                        If values.Exists(key) Then body(ymax - entry(2) + 2, entry(1) - xmin + 2) = displayValue(values(key), kind)
                    End If
                Next
                mp.Cells(row + 1, col).Resize(height + 1, width + 1).Value2 = body

                    For Each k In chips.Keys
                        entry = chips(k)
                        If entry(0) = w And values.Exists(k & "|" & series) Then
                            With mp.Cells(row + 2 + ymax - entry(2), col + 1 + entry(1) - xmin).Borders
                                .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(181, 195, 208)
                            End With
                        End If
                    Next
                mp.Cells(row + 1, col).Resize(1, width + 1).Interior.Color = RGB(221, 235, 247)
                mp.Cells(row + 1, col).Resize(height + 1, 1).Interior.Color = RGB(221, 235, 247)
                scaleCells mp.Cells(row + 2, col + 1).Resize(height, width), kind = "VMIN", kind = "CURRENT"
nextMapWafer:
            Next
            mp.Activate: b.Windows(1).DisplayGridlines = False
    Next
    info.Range("A4:E" & (3 + metadata.Count)).NumberFormat = "@": raw.Columns("I").NumberFormat = "@"
    writeRows info, metadata, 4, 5: writeRows ix, indices, 1, 7: writeRows raw, audit, 1, 10
    For Each sh In b.Worksheets
        sh.Rows(1).Font.Bold = True
    Next
    info.Columns("A:E").AutoFit: ix.Columns("A:G").AutoFit: raw.Columns("A:J").AutoFit
    With info
        .Range("A1:E1").Merge
        .Range("A1").Value2 = "LOT ID / WT Information"
        headerBand .Range("A1:E1")
        .Range("A1").Font.Size = 16
        .Rows(1).RowHeight = 32
        .Range("A2:E2").Merge
        .Range("A2").Value2 = "LOT " & lot & "    |    Wafers: " & waferCount & "    |    ASC files: " & phases.Count
        .Range("A2:E2").Interior.Color = RGB(221, 235, 247)
        .Rows(2).RowHeight = 24
        headerBand .Range("A4:E4")
        .Columns("A:C").ColumnWidth = 14
        .Columns("D").ColumnWidth = Application.Max(18, Len(lot) + 4)
        .Columns("E").ColumnWidth = Application.Min(75, Application.Max(24, .Columns("E").ColumnWidth))
        .Range("E5:E" & (3 + metadata.Count)).WrapText = True
        .Range("A5:E" & (3 + metadata.Count)).Rows.AutoFit
        .Range("A4:E" & (3 + metadata.Count)).AutoFilter
    End With
    headerBand ix.Range("A1:G1")
    headerBand raw.Range("A1:J1")
    info.Activate
End Sub
Private Function ArraySheets(b As Workbook) As Sheets
    Set ArraySheets = b.Worksheets
End Function
Public Function RunBatch(paths As Collection, ByVal parent As String, Optional ByVal chunk As Long = 65536, Optional ByVal openReports As Boolean = True) As String
    Dim files As New Collection, records As New Collection, cfg As Object, lots As Object
    Dim p As Variant, f As Variant, lot As Variant, b As Workbook, stage As String, dest As String, msg As String
    Dim fs As Object, started As Double, seconds As Double, oldScreen As Boolean
    Dim oldStatus As Variant, oldStatusVisible As Boolean, oldAlerts As Boolean
    oldAlerts = Application.DisplayAlerts
    If running Then Err.Raise vbObjectError + 304, , "An import is already running"
    running = True
    oldStatus = Application.StatusBar: oldStatusVisible = Application.DisplayStatusBar
    Application.DisplayStatusBar = True
    runStarted = (CDbl(Date) + Timer / 86400#): lastProgress = 0
    On Error GoTo bad
    oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    Dim order As Variant: order = waferOrder()
    started = Timer: Set cfg = configuration(): Set lots = dict(): Set fs = CreateObject("Scripting.FileSystemObject")
    progress 0, "Validating Config", True
    fileTotal = paths.Count: fileNumber = 0
    If paths.Count = 0 Or chunk < 1 Then fail "Empty input or invalid chunk size"
    For Each p In paths
        fileNumber = fileNumber + 1
        progress 0.5 * (fileNumber - 1) / fileTotal, "Reading ASC " & fileNumber & "/" & fileTotal, True
        readASC CStr(p), cfg, files, records, chunk
        f = files(files.Count): lots(Left$(CStr(f(1)), 6)) = True
    Next
    stage = fs.BuildPath(parent, fs.GetTempName): fs.CreateFolder stage
    dest = fs.BuildPath(parent, "Wafer Report " & Format$(Now, "yyyymmdd-hhnnss") & "-" & fs.GetBaseName(stage))
    Dim skipped As Long
    Dim safe As String, ch As Variant, reportName As String
    Dim reportNames As New Collection, reportPath As Variant, openWarning As String
    Dim combined As Workbook, prefix As String, ixRow As Long
    Dim sh As Worksheet, pcs As Long, maxWT As Long, wtLabel As String, fileIndex As Long
    lotTotal = lots.Count: lotNumber = 0
    Set combined = Workbooks.Add(xlWBATWorksheet)
    combined.Worksheets(1).Name = "Building"
    For Each lot In lots.Keys
        lotNumber = lotNumber + 1
        progress 0.5 + 0.45 * (lotNumber - 1) / lotTotal, "Building LOT " & lot, True
        location = "Report LOT " & lot: Set b = Workbooks.Add(xlWBATWorksheet)
        b.Styles("Normal").Font.Name = "Calibri"
        b.Styles("Normal").Font.Size = 11
        b.Styles("Normal").HorizontalAlignment = xlCenter
        b.Styles("Normal").VerticalAlignment = xlCenter
        report b, CStr(lot), cfg, files, records, skipped, order
        prefix = ""
        If lots.Count > 1 Then prefix = "L" & Format$(lotNumber, "00") & "_"
        If prefix <> "" Then
            For Each sh In b.Worksheets
                sh.Name = prefix & sh.Name
            Next
            Set sh = b.Worksheets(prefix & "Import Index")
            For ixRow = 2 To sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
                sh.Cells(ixRow, 7).Value2 = prefix & sh.Cells(ixRow, 7).Value2
            Next
        End If
        b.Worksheets.Copy After:=combined.Sheets(combined.Sheets.Count)
        b.Close False: Set b = Nothing
    Next
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    combined.Worksheets("Building").Delete
    Application.DisplayAlerts = oldAlerts
    SortMapSheets combined
    pcs = 0: maxWT = 0
    For Each sh In combined.Worksheets
        If Left$(logicalName(sh.Name), 1) = "#" Then pcs = pcs + 1
    Next
    For fileIndex = 1 To files.Count
        maxWT = Application.Max(maxWT, wt(files, fileIndex))
    Next
    f = files(1): safe = Left$(CStr(f(1)), 6)
    For Each ch In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
        safe = Replace(safe, ch, "_")
    Next
    wtLabel = "WT1"
    If maxWT > 1 Then wtLabel = wtLabel & "-WT" & maxWT
    If lots.Count > 1 Then wtLabel = wtLabel & "_" & lots.Count & "lots"
    reportName = safe & "_" & wtLabel & "_" & pcs & "pcs_TNOdata_" & Format$(Date, "yyyymmdd") & ".xlsx"
    progress 0.97, "Saving combined report", True
    combined.SaveAs fs.BuildPath(stage, reportName), xlOpenXMLWorkbook
    FreezeReportPanes combined
    combined.Save
    reportNames.Add reportName
    combined.Close False: Set combined = Nothing
    fs.MoveFolder stage, dest: stage = ""
    If openReports Then
        For Each reportPath In reportNames
            progress 0.99, "Opening " & reportPath, True
            On Error Resume Next
            Err.Clear
            Workbooks.Open fs.BuildPath(dest, CStr(reportPath)), UpdateLinks:=0
            If Err.Number <> 0 Then openWarning = openWarning & vbCrLf & "Could not open: " & reportPath & " (" & Err.Description & ")"
            On Error GoTo bad
        Next
    End If
    progress 1, "Complete", True
    seconds = ((CDbl(Date) + Timer / 86400#) - runStarted) * 86400#
    RunBatch = "1 report / " & files.Count & " files / " & records.Count & " source records / " & skipped & " skipped file-TNO pairs / " & "Elapsed time: " & elapsedText() & " (" & Format$(seconds, "0.0") & " s)" & IIf(openWarning = "", "", vbCrLf & openWarning) & vbCrLf & dest
    Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
    running = False
    Application.ScreenUpdating = oldScreen
    Exit Function
bad:
    msg = Err.Description: On Error Resume Next
    If Not b Is Nothing Then b.Close False
    If Not combined Is Nothing Then combined.Close False
    Application.DisplayAlerts = oldAlerts
    If Len(stage) Then fs.DeleteFolder stage, True
    Application.ScreenUpdating = oldScreen
    Application.StatusBar = oldStatus: Application.DisplayStatusBar = oldStatusVisible
    running = False
    On Error GoTo 0: Err.Raise vbObjectError + 303, , msg
End Function
Private Function logicalName(ByVal name As String) As String
    logicalName = name
    If Not match(name, "^L\d+_") Is Nothing Then logicalName = Mid$(name, InStr(name, "_") + 1)
End Function
Private Sub FreezeReportPanes(ByVal book As Workbook)
    Dim oldScreen As Boolean: oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = True
    Dim sh As Worksheet, win As Window, freezeRows As Long, freezeColumns As Long, c As Long
    Set win = book.Windows(1)
    For Each sh In book.Worksheets
        freezeRows = 1: freezeColumns = 0
        If Left$(logicalName(sh.Name), 1) = "#" Then
            freezeRows = 4: freezeColumns = 2
            For c = 3 To sh.Cells(4, sh.Columns.Count).End(xlToLeft).Column
                If sh.Cells(4, c).Value2 <> "CAT" Then Exit For
                freezeColumns = c
            Next
        ElseIf logicalName(sh.Name) = "Import Info" Then
            freezeRows = 4
        End If
        ' Pane settings are optional display features.
        On Error Resume Next
        book.Activate
        sh.Activate
        Set win = Application.ActiveWindow
        win.View = xlNormalView
        win.WindowState = xlNormal
        sh.Cells(freezeRows + 1, freezeColumns + 1).Select
        If win.FreezePanes Then win.FreezePanes = False
        win.SplitColumn = freezeColumns
        win.SplitRow = freezeRows
        win.FreezePanes = True
        On Error GoTo 0
    Next
    book.Worksheets(1).Activate
    Application.ScreenUpdating = oldScreen
End Sub
Public Function SortMapSheets(ByVal book As Workbook) As Long
    Dim maps As New Collection, sh As Worksheet, candidate As Worksheet
    Dim m As Object, other As Object, i As Long, position As Long
    For Each sh In book.Worksheets
        Set m = match(logicalName(sh.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
        If Not m Is Nothing Then
            position = maps.Count + 1
            For i = 1 To maps.Count
                Set candidate = maps(i)
                Set other = match(logicalName(candidate.Name), "^T(\d+) WT(\d+)( (CURRENT|FCNTD|VMIN))?$")
                If CLng(m.SubMatches(0)) < CLng(other.SubMatches(0)) Then
                    position = i: Exit For
                End If
                If CLng(m.SubMatches(0)) = CLng(other.SubMatches(0)) Then
                    If CLng(m.SubMatches(1)) < CLng(other.SubMatches(1)) Then
                        position = i: Exit For
                    End If
                    If CLng(m.SubMatches(1)) = CLng(other.SubMatches(1)) And sh.Name < candidate.Name Then
                        position = i: Exit For
                    End If
                End If
            Next
            If position <= maps.Count Then
                maps.Add sh, Before:=position
            Else
                maps.Add sh
            End If
        End If
    Next
    For i = 1 To maps.Count
        Set sh = maps(i)
        If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    Dim logName As Variant, logs As New Collection
    For Each logName In Array("Import Info", "Import Index", "Records", "Import Warnings", "Log")
        For Each sh In book.Worksheets
            If logicalName(sh.Name) = logName Then
                logs.Add sh
            End If
        Next
    Next
    For Each sh In logs
        If sh.Index <> book.Sheets.Count Then sh.Move After:=book.Sheets(book.Sheets.Count)
    Next
    book.Worksheets(1).Activate
    SortMapSheets = maps.Count
End Function
Public Sub SortOpenMaps()
    Dim book As Workbook, sh As Worksheet, eligible As Boolean, total As Long, oldScreen As Boolean
    On Error GoTo bad
    oldScreen = Application.ScreenUpdating: Application.ScreenUpdating = False
    For Each book In Application.Workbooks
        eligible = False
        For Each sh In book.Worksheets
            If logicalName(sh.Name) = "Import Index" Then eligible = True
        Next
        If eligible Then total = total + SortMapSheets(book)
    Next
    Application.ScreenUpdating = oldScreen
    MsgBox total & " map sheets sorted by TNO and WT (ascending). Save the report to keep the order.", vbInformation
    Exit Sub
bad:
    Application.ScreenUpdating = oldScreen
    MsgBox book.Name & vbCrLf & Err.Description, vbExclamation
End Sub
Public Sub ImportAndAnalyze()
    Dim fd As FileDialog, p As Variant, paths As New Collection, parent As String
    On Error GoTo bad
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select ASC files"
    fd.ButtonName = "Import"
    fd.AllowMultiSelect = True: fd.Filters.Clear: fd.Filters.Add "ASC files", "*.asc"
    If fd.Show <> -1 Then Exit Sub
    For Each p In fd.SelectedItems: paths.Add CStr(p): Next
    parent = CreateObject("Scripting.FileSystemObject").GetParentFolderName(CStr(paths(1)))
    MsgBox RunBatch(paths, parent), vbInformation
    Exit Sub
bad:
    MsgBox Err.Description, vbExclamation
End Sub
Public Function VerifyBatch(ByVal fileList As String, ByVal parent As String, Optional ByVal openReports As Boolean = False) As String
    Dim paths As New Collection, p As Variant
    On Error GoTo failed
    For Each p In Split(fileList, "|"): paths.Add CStr(p): Next
    VerifyBatch = RunBatch(paths, parent, 7, openReports)
    Exit Function
failed:
    VerifyBatch = "ERROR " & Err.Description
End Function
