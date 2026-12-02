Attribute VB_Name = "modContour"
' Contour generation from a DemGrid: smoothing, marching-squares tracing, Douglas-Peucker simplification,
' VDOT slope classification, and label station / gap computation.
Option Explicit

' Each contour in the result Collection is Array(elevFt As Double, xs() As Double, ys() As Double).

Private gr() As Single
Private gnc As Long, gnr As Long
Private visH() As Long, visV() As Long
Private curLevel As Double, curStamp As Long
Private px() As Double, py() As Double, pn As Long

' --------------------------------------------------------------------------- smoothing
Public Sub SmoothGrid(dg As DemGrid, ByVal passes As Long)
    Dim p As Long, c As Long, r As Long, t() As Single, s As Double, w As Double, v As Single, k As Long
    Dim wk(0 To 2) As Double
    wk(0) = 0.25: wk(1) = 0.5: wk(2) = 0.25
    ReDim t(0 To dg.nc - 1, 0 To dg.nr - 1)
    For p = 1 To passes
        ' horizontal
        For r = 0 To dg.nr - 1
            For c = 0 To dg.nc - 1
                If dg.g(c, r) <= -1E+20 Then
                    t(c, r) = NODATA_F
                Else
                    s = 0: w = 0
                    For k = -1 To 1
                        If c + k >= 0 And c + k < dg.nc Then
                            v = dg.g(c + k, r)
                            If v > -1E+20 Then s = s + v * wk(k + 1): w = w + wk(k + 1)
                        End If
                    Next
                    t(c, r) = s / w
                End If
            Next
        Next
        ' vertical
        For r = 0 To dg.nr - 1
            For c = 0 To dg.nc - 1
                If t(c, r) > -1E+20 Then
                    s = 0: w = 0
                    For k = -1 To 1
                        If r + k >= 0 And r + k < dg.nr Then
                            v = t(c, r + k)
                            If v > -1E+20 Then s = s + v * wk(k + 1): w = w + wk(k + 1)
                        End If
                    Next
                    dg.g(c, r) = s / w
                End If
            Next
            If (r And 127) = 0 Then DoEvents
        Next
    Next
End Sub

' --------------------------------------------------------------------------- VDOT slope classification
' Returns minor, major, description; slopePct receives the median slope percent.
Public Sub ClassifyTerrain(dg As DemGrid, ByRef minorIv As Double, ByRef majorIv As Double, ByRef desc As String, ByRef slopePct As Double)
    Dim hist(0 To 2000) As Double, total As Double, c As Long, r As Long, stp As Long
    Dim gx As Double, gy As Double, s As Double, b As Long, acc As Double, med As Double
    stp = 1
    If CDbl(dg.nc) * dg.nr > 1000000# Then stp = 2
    For r = 1 To dg.nr - 2 Step stp
        For c = 1 To dg.nc - 2 Step stp
            If dg.g(c - 1, r) > -1E+20 And dg.g(c + 1, r) > -1E+20 And dg.g(c, r - 1) > -1E+20 And dg.g(c, r + 1) > -1E+20 Then
                gx = (dg.g(c + 1, r) - dg.g(c - 1, r)) / (2 * dg.cell)
                gy = (dg.g(c, r + 1) - dg.g(c, r - 1)) / (2 * dg.cell)
                s = Sqr(gx * gx + gy * gy) * 100#
                b = Int(s * 10#)        ' 0.1 % bins up to 200 %
                If b > 2000 Then b = 2000
                hist(b) = hist(b) + 1: total = total + 1
            End If
        Next
    Next
    If total = 0 Then
        minorIv = 2: majorIv = 10: desc = "Rolling Terrain (Default Fallback)": slopePct = 5
        Exit Sub
    End If
    For b = 0 To 2000
        acc = acc + hist(b)
        If acc >= total / 2 Then med = (b + 0.5) / 10#: Exit For
    Next
    slopePct = med
    If med < 2 Then
        minorIv = 1: majorIv = 5: desc = "VDOT Flat Terrain (Median Slope: " & Format$(med, "0.0") & "% < 2%)"
    ElseIf med <= 10 Then
        minorIv = 2: majorIv = 10: desc = "VDOT Rolling Terrain (Median Slope: " & Format$(med, "0.0") & "% [2%-10%])"
    Else
        minorIv = 5: majorIv = 10: desc = "VDOT Mountainous / Steep (Median Slope: " & Format$(med, "0.0") & "% > 10%)"
    End If
End Sub

' --------------------------------------------------------------------------- tracing
Private Function CellOk(ByVal c As Long, ByVal r As Long) As Boolean
    If c < 0 Or r < 0 Or c >= gnc - 1 Or r >= gnr - 1 Then Exit Function
    CellOk = gr(c, r) > -1E+20 And gr(c + 1, r) > -1E+20 And gr(c, r + 1) > -1E+20 And gr(c + 1, r + 1) > -1E+20
End Function

Private Function Crosses(ByVal a As Single, ByVal b As Single) As Boolean
    If a <= -1E+20 Or b <= -1E+20 Then Exit Function
    Crosses = ((a >= curLevel) <> (b >= curLevel))
End Function

' Side codes: 0 top H(c,r), 1 right V(c+1,r), 2 bottom H(c,r+1), 3 left V(c,r)
Private Function SideCrosses(ByVal c As Long, ByVal r As Long, ByVal side As Long) As Boolean
    Select Case side
    Case 0: SideCrosses = Crosses(gr(c, r), gr(c + 1, r))
    Case 1: SideCrosses = Crosses(gr(c + 1, r), gr(c + 1, r + 1))
    Case 2: SideCrosses = Crosses(gr(c, r + 1), gr(c + 1, r + 1))
    Case 3: SideCrosses = Crosses(gr(c, r), gr(c, r + 1))
    End Select
End Function

Private Sub AddPt(ByVal x As Double, ByVal y As Double)
    If pn > UBound(px) Then
        ReDim Preserve px(0 To pn * 2): ReDim Preserve py(0 To pn * 2)
    End If
    px(pn) = x: py(pn) = y: pn = pn + 1
End Sub

' Crossing point for horizontal edge (c,r)-(c+1,r) or vertical edge (c,r)-(c,r+1), in grid units.
Private Sub AddEdgePt(ByVal isH As Boolean, ByVal c As Long, ByVal r As Long)
    Dim a As Double, b As Double, t As Double
    a = gr(c, r)
    If isH Then b = gr(c + 1, r) Else b = gr(c, r + 1)
    If b <> a Then t = (curLevel - a) / (b - a) Else t = 0.5
    If t < 0 Then t = 0
    If t > 1 Then t = 1
    If isH Then AddPt c + t, r Else AddPt c, r + t
End Sub

' Edge of a cell side -> (isH, ec, er)
Private Sub SideEdge(ByVal c As Long, ByVal r As Long, ByVal side As Long, ByRef isH As Boolean, ByRef ec As Long, ByRef er As Long)
    Select Case side
    Case 0: isH = True: ec = c: er = r
    Case 1: isH = False: ec = c + 1: er = r
    Case 2: isH = True: ec = c: er = r + 1
    Case 3: isH = False: ec = c: er = r
    End Select
End Sub

Private Function ExitSide(ByVal c As Long, ByVal r As Long, ByVal enterSide As Long) As Long
    Dim s As Long, n As Long, other As Long
    Dim above(0 To 3) As Boolean, center As Double, isolateAbove As Boolean, corner As Long
    For s = 0 To 3
        If s <> enterSide Then
            If SideCrosses(c, r, s) Then n = n + 1: other = s
        End If
    Next
    If n = 1 Then ExitSide = other: Exit Function
    If n <> 3 Then ExitSide = -1: Exit Function
    ' Saddle: corners 0 TL, 1 TR, 2 BR, 3 BL
    above(0) = gr(c, r) >= curLevel: above(1) = gr(c + 1, r) >= curLevel
    above(2) = gr(c + 1, r + 1) >= curLevel: above(3) = gr(c, r + 1) >= curLevel
    center = (CDbl(gr(c, r)) + gr(c + 1, r) + gr(c + 1, r + 1) + gr(c, r + 1)) / 4#
    isolateAbove = Not (center >= curLevel)
    ' Corners touching each side: side k touches corners k and (k+1) mod 4
    If above(enterSide) = isolateAbove Then corner = enterSide Else corner = (enterSide + 1) Mod 4
    ' Corner k touches sides k and (k+3) mod 4
    If corner = enterSide Then ExitSide = (corner + 3) Mod 4 Else ExitSide = corner
End Function

' Walks from a cell entered through enterSide. Returns True if the walk came back to the start edge (closed).
Private Function Walk(ByVal c As Long, ByVal r As Long, ByVal enterSide As Long, ByVal startH As Boolean, ByVal sc As Long, ByVal sr As Long) As Boolean
    Dim ex As Long, isH As Boolean, ec As Long, er As Long, guard As Long
    Do
        If Not CellOk(c, r) Then Exit Function
        ex = ExitSide(c, r, enterSide)
        If ex < 0 Then Exit Function
        SideEdge c, r, ex, isH, ec, er
        If isH = startH And ec = sc And er = sr Then Walk = True: Exit Function
        If isH Then
            If visH(ec, er) = curStamp Then Exit Function
            visH(ec, er) = curStamp
        Else
            If visV(ec, er) = curStamp Then Exit Function
            visV(ec, er) = curStamp
        End If
        AddEdgePt isH, ec, er
        Select Case ex
        Case 0: r = r - 1: enterSide = 2
        Case 1: c = c + 1: enterSide = 3
        Case 2: r = r + 1: enterSide = 0
        Case 3: c = c - 1: enterSide = 1
        End Select
        guard = guard + 1
        If guard > 50000000 Then Exit Function
    Loop
End Function

' Main entry: traces all levels; returns Collection of Array(elev, xs(), ys()) in output CRS feet.
Public Function TraceContours(dg As DemGrid, ByVal interval As Double, ByVal progressForm As Object) As Collection
    Dim result As New Collection, c As Long, r As Long, zmin As Double, zmax As Double, v As Single
    Dim kmin As Long, kmax As Long, nLev As Long, k As Long
    Dim cnt() As Long, startIdx() As Long, fillPos() As Long, edges() As Long, total As Long
    Dim a As Single, b As Single, lo As Double, hi As Double, k0 As Long, k1 As Long, kk As Long, eid As Long
    Dim nH As Long, i As Long

    gr = dg.g: gnc = dg.nc: gnr = dg.nr
    zmin = 1E+30: zmax = -1E+30
    For r = 0 To gnr - 1
        For c = 0 To gnc - 1
            v = gr(c, r)
            If v > -1E+20 Then
                If v < zmin Then zmin = v
                If v > zmax Then zmax = v
            End If
        Next
    Next
    If zmax < zmin Then Set TraceContours = result: Exit Function
    kmin = Int(zmin / interval) - 1: kmax = Int(zmax / interval) + 1
    nLev = kmax - kmin + 1
    ReDim cnt(0 To nLev): ReDim startIdx(0 To nLev): ReDim fillPos(0 To nLev)
    nH = gnc * gnr

    ' Pass 1: count crossings per level (CSR buckets). Edge id: H = r*nc+c, V = nH + r*nc+c
    For k = 1 To 2
        For r = 0 To gnr - 1
            For c = 0 To gnc - 1
                a = gr(c, r)
                If a > -1E+20 Then
                    If c < gnc - 1 Then
                        b = gr(c + 1, r)
                        If b > -1E+20 Then
                            If a < b Then lo = a: hi = b Else lo = b: hi = a
                            k0 = Int(lo / interval) + 1: k1 = Int(hi / interval)
                            For kk = k0 To k1
                                If kk * interval > lo And kk * interval <= hi Then
                                    If k = 1 Then
                                        cnt(kk - kmin) = cnt(kk - kmin) + 1
                                    Else
                                        edges(fillPos(kk - kmin)) = r * gnc + c: fillPos(kk - kmin) = fillPos(kk - kmin) + 1
                                    End If
                                End If
                            Next
                        End If
                    End If
                    If r < gnr - 1 Then
                        b = gr(c, r + 1)
                        If b > -1E+20 Then
                            If a < b Then lo = a: hi = b Else lo = b: hi = a
                            k0 = Int(lo / interval) + 1: k1 = Int(hi / interval)
                            For kk = k0 To k1
                                If kk * interval > lo And kk * interval <= hi Then
                                    If k = 1 Then
                                        cnt(kk - kmin) = cnt(kk - kmin) + 1
                                    Else
                                        edges(fillPos(kk - kmin)) = nH + r * gnc + c: fillPos(kk - kmin) = fillPos(kk - kmin) + 1
                                    End If
                                End If
                            Next
                        End If
                    End If
                End If
            Next
            If (r And 127) = 0 Then
                DoEvents
                If gCancel Then Err.Raise vbObjectError + 800, "Contours", "Cancelled"
            End If
        Next
        If k = 1 Then
            total = 0
            For i = 0 To nLev - 1
                startIdx(i) = total: fillPos(i) = total: total = total + cnt(i)
            Next
            startIdx(nLev) = total
            If total = 0 Then Set TraceContours = result: Exit Function
            ReDim edges(0 To total - 1)
        End If
    Next

    ReDim visH(0 To gnc - 1, 0 To gnr - 1): ReDim visV(0 To gnc - 1, 0 To gnr - 1)
    Dim isH As Boolean, ec As Long, er As Long, closed As Boolean
    Dim ax() As Double, ay() As Double, an As Long, j As Long
    For k = 0 To nLev - 1
        If cnt(k) > 0 Then
            curLevel = (k + kmin) * interval
            curStamp = k + 1
            If Not progressForm Is Nothing Then progressForm.SetProgress CLng(100# * k / nLev), "Tracing contour " & ShortNum(curLevel) & " ft"
            For i = startIdx(k) To startIdx(k + 1) - 1
                eid = edges(i)
                If eid >= nH Then isH = False: eid = eid - nH Else isH = True
                ec = eid Mod gnc: er = eid \ gnc
                If isH Then
                    If visH(ec, er) = curStamp Then GoTo NextEdge
                    visH(ec, er) = curStamp
                Else
                    If visV(ec, er) = curStamp Then GoTo NextEdge
                    visV(ec, er) = curStamp
                End If
                ' Direction A: cell below (H) / right (V)
                pn = 0: ReDim px(0 To 255): ReDim py(0 To 255)
                AddEdgePt isH, ec, er
                If isH Then
                    closed = Walk(ec, er, 0, isH, ec, er)
                Else
                    closed = Walk(ec, er, 3, isH, ec, er)
                End If
                If closed Then
                    AddPt px(0), py(0)
                Else
                    ' Save direction A, then walk direction B and join reversed(B) + A
                    an = pn: ax = px: ay = py
                    pn = 0: ReDim px(0 To 255): ReDim py(0 To 255)
                    If isH Then
                        Walk ec, er - 1, 2, isH, ec, er
                    Else
                        Walk ec - 1, er, 1, isH, ec, er
                    End If
                    If pn > 0 Then
                        Dim jx() As Double, jy() As Double, m As Long
                        ReDim jx(0 To pn + an - 1): ReDim jy(0 To pn + an - 1)
                        m = 0
                        For j = pn - 1 To 0 Step -1: jx(m) = px(j): jy(m) = py(j): m = m + 1: Next
                        For j = 0 To an - 1: jx(m) = ax(j): jy(m) = ay(j): m = m + 1: Next
                        px = jx: py = jy: pn = m
                    Else
                        px = ax: py = ay: pn = an
                    End If
                End If
                If pn >= 2 Then EmitLine result, dg, curLevel
NextEdge:
            Next
            DoEvents
            If gCancel Then Err.Raise vbObjectError + 800, "Contours", "Cancelled"
        End If
    Next
    Erase visH: Erase visV: Erase gr: Erase edges
    Set TraceContours = result
End Function

' Converts the current grid-space polyline to world feet, simplifies, filters and stores it.
Private Sub EmitLine(result As Collection, dg As DemGrid, ByVal elev As Double)
    Dim xs() As Double, ys() As Double, i As Long, L As Double, tol As Double
    ReDim xs(0 To pn - 1): ReDim ys(0 To pn - 1)
    For i = 0 To pn - 1
        xs(i) = dg.originX + (px(i) + 0.5) * dg.cell
        ys(i) = dg.originY - (py(i) + 0.5) * dg.cell
    Next
    For i = 1 To pn - 1
        L = L + Sqr((xs(i) - xs(i - 1)) ^ 2 + (ys(i) - ys(i - 1)) ^ 2)
    Next
    If L < 10# * dg.cell Then Exit Sub
    tol = 0.1 * dg.cell
    SimplifyDP xs, ys, tol
    result.Add Array(elev, xs, ys)
End Sub

' Douglas-Peucker (iterative). Arrays are replaced with the simplified result.
Public Sub SimplifyDP(xs() As Double, ys() As Double, ByVal tol As Double)
    Dim n As Long, keep() As Boolean, stk() As Long, sp As Long, a As Long, b As Long, i As Long
    Dim dmax As Double, imax As Long, d As Double, dx As Double, dy As Double, L2 As Double, t As Double
    Dim ox() As Double, oy() As Double, m As Long
    n = UBound(xs) + 1
    If n < 3 Then Exit Sub
    ReDim keep(0 To n - 1): ReDim stk(0 To 2 * n + 2)
    keep(0) = True: keep(n - 1) = True
    stk(0) = 0: stk(1) = n - 1: sp = 2
    Do While sp > 0
        sp = sp - 2: a = stk(sp): b = stk(sp + 1)
        dmax = -1: imax = -1
        dx = xs(b) - xs(a): dy = ys(b) - ys(a): L2 = dx * dx + dy * dy
        For i = a + 1 To b - 1
            If L2 > 0 Then
                t = ((xs(i) - xs(a)) * dx + (ys(i) - ys(a)) * dy) / L2
                If t < 0 Then t = 0
                If t > 1 Then t = 1
                d = (xs(i) - xs(a) - t * dx) ^ 2 + (ys(i) - ys(a) - t * dy) ^ 2
            Else
                d = (xs(i) - xs(a)) ^ 2 + (ys(i) - ys(a)) ^ 2
            End If
            If d > dmax Then dmax = d: imax = i
        Next
        If imax > 0 And dmax > tol * tol Then
            keep(imax) = True
            stk(sp) = a: stk(sp + 1) = imax: sp = sp + 2
            stk(sp) = imax: stk(sp + 1) = b: sp = sp + 2
        End If
    Loop
    ReDim ox(0 To n - 1): ReDim oy(0 To n - 1)
    For i = 0 To n - 1
        If keep(i) Then ox(m) = xs(i): oy(m) = ys(i): m = m + 1
    Next
    ReDim Preserve ox(0 To m - 1): ReDim Preserve oy(0 To m - 1)
    xs = ox: ys = oy
End Sub

' --------------------------------------------------------------------------- label helpers
Public Function PolyLength(xs() As Double, ys() As Double) As Double
    Dim i As Long
    For i = 1 To UBound(xs)
        PolyLength = PolyLength + Sqr((xs(i) - xs(i - 1)) ^ 2 + (ys(i) - ys(i - 1)) ^ 2)
    Next
End Function

' Point and segment tangent angle at station st.
Public Sub PointAt(xs() As Double, ys() As Double, ByVal st As Double, ByRef x As Double, ByRef y As Double, ByRef theta As Double)
    Dim i As Long, cum As Double, L As Double, t As Double
    x = xs(0): y = ys(0): theta = 0
    For i = 0 To UBound(xs) - 1
        L = Sqr((xs(i + 1) - xs(i)) ^ 2 + (ys(i + 1) - ys(i)) ^ 2)
        If L > 0.000001 Then
            If st <= cum + L Or i = UBound(xs) - 1 Then
                t = (st - cum) / L
                If t < 0 Then t = 0
                If t > 1 Then t = 1
                x = xs(i) + t * (xs(i + 1) - xs(i))
                y = ys(i) + t * (ys(i + 1) - ys(i))
                theta = Atan2(ys(i + 1) - ys(i), xs(i + 1) - xs(i))
                Exit Sub
            End If
        End If
        cum = cum + L
    Next
    x = xs(UBound(xs)): y = ys(UBound(ys))
End Sub

' Splits a polyline into visible pieces outside gap intervals (gs(), ge() sorted ascending by start).
' Returns Collection of Array(xs(), ys()).
Public Function SplitByGaps(xs() As Double, ys() As Double, gs() As Double, ge() As Double, ByVal ng As Long) As Collection
    Dim res As New Collection, total As Double, ms() As Double, me_() As Double, nm As Long, i As Long
    Dim cur As Double, keepS() As Double, keepE() As Double, nk As Long, cum() As Double, n As Long
    Dim sx() As Double, sy() As Double, sn As Long, x As Double, y As Double, th As Double, j As Long
    n = UBound(xs) + 1
    ReDim cum(0 To n - 1)
    For i = 1 To n - 1
        cum(i) = cum(i - 1) + Sqr((xs(i) - xs(i - 1)) ^ 2 + (ys(i) - ys(i - 1)) ^ 2)
    Next
    total = cum(n - 1)
    ReDim ms(0 To ng): ReDim me_(0 To ng)
    For i = 0 To ng - 1
        If ge(i) > gs(i) Then
            If nm = 0 Then
                ms(0) = MaxD(0, gs(i)): me_(0) = MinD(total, ge(i)): nm = 1
            ElseIf gs(i) > me_(nm - 1) Then
                ms(nm) = MaxD(0, gs(i)): me_(nm) = MinD(total, ge(i)): nm = nm + 1
            Else
                me_(nm - 1) = MaxD(me_(nm - 1), MinD(total, ge(i)))
            End If
        End If
    Next
    If nm = 0 Then res.Add Array(xs, ys): Set SplitByGaps = res: Exit Function
    ReDim keepS(0 To nm): ReDim keepE(0 To nm)
    cur = 0
    For i = 0 To nm - 1
        If ms(i) > cur + 1# Then keepS(nk) = cur: keepE(nk) = ms(i): nk = nk + 1
        cur = MaxD(cur, me_(i))
    Next
    If cur < total - 1# Then keepS(nk) = cur: keepE(nk) = total: nk = nk + 1
    For j = 0 To nk - 1
        ReDim sx(0 To n + 1): ReDim sy(0 To n + 1): sn = 0
        PointAt xs, ys, keepS(j), x, y, th
        sx(sn) = x: sy(sn) = y: sn = sn + 1
        For i = 0 To n - 1
            If cum(i) > keepS(j) And cum(i) < keepE(j) Then sx(sn) = xs(i): sy(sn) = ys(i): sn = sn + 1
        Next
        PointAt xs, ys, keepE(j), x, y, th
        If Abs(sx(sn - 1) - x) > 0.001 Or Abs(sy(sn - 1) - y) > 0.001 Then sx(sn) = x: sy(sn) = y: sn = sn + 1
        If sn >= 2 Then
            ReDim Preserve sx(0 To sn - 1): ReDim Preserve sy(0 To sn - 1)
            res.Add Array(sx, sy)
        End If
    Next
    If res.Count = 0 Then res.Add Array(xs, ys)
    Set SplitByGaps = res
End Function

Public Function ElevText(ByVal elev As Double) As String
    If Abs(elev - Round(elev)) < 0.001 Then
        ElevText = CStr(CLng(Round(elev)))
    Else
        ElevText = Replace(Format$(elev, "0.0"), ",", ".")
    End If
End Function

Public Function IsMajor(ByVal elev As Double, ByVal majorIv As Double) As Boolean
    Dim rm As Double
    If majorIv <= 0 Then Exit Function
    rm = Abs(elev - majorIv * Int(elev / majorIv))
    IsMajor = (rm < 0.001) Or (Abs(rm - majorIv) < 0.001)
End Function
