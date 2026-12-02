Attribute VB_Name = "modDecode"
' Pure-VBA decompressors used by the GeoTIFF reader: TIFF LZW (259=5) and zlib/Deflate (259=8/32946).
Option Explicit

Private pow2(0 To 30) As Long
Private powInit As Boolean
Private ib() As Byte, ipos As Long, iend As Long, ibits As Long, icnt As Long
Private ob() As Byte, opos As Long, ocap As Long
Private lenCount(0 To 15) As Long, lenSym(0 To 287) As Long
Private distCount(0 To 15) As Long, distSym(0 To 31) As Long
Private lbase As Variant, lext As Variant, dbase As Variant, dext As Variant

Private Sub InitPow()
    Dim i As Long
    If powInit Then Exit Sub
    pow2(0) = 1
    For i = 1 To 30: pow2(i) = pow2(i - 1) * 2: Next
    powInit = True
End Sub

' ------------------------------------------------------------------------------
' TIFF LZW (MSB-first codes, "early change")
' ------------------------------------------------------------------------------
Public Function LzwDecode(src() As Byte, ByVal expectedLen As Long) As Byte()
    Dim out() As Byte, outPos As Long, outCap As Long
    Dim prefix(0 To 4095) As Long, suffix(0 To 4095) As Byte, firstCh(0 To 4095) As Byte, slen(0 To 4095) As Long
    Dim i As Long, nextCode As Long, codeLen As Long, code As Long, oldCode As Long
    Dim bitBuf As Long, bitCnt As Long, sp As Long, sEnd As Long
    Dim L As Long, k As Long, p As Long, newEntry As Long

    InitPow
    outCap = expectedLen
    If outCap < 1 Then outCap = 65536
    ReDim out(0 To outCap - 1)
    For i = 0 To 255
        prefix(i) = -1: suffix(i) = i: firstCh(i) = i: slen(i) = 1
    Next
    nextCode = 258: codeLen = 9: oldCode = -1
    sp = LBound(src): sEnd = UBound(src)

    Do
        Do While bitCnt < codeLen
            If sp > sEnd Then GoTo Done
            bitBuf = ((bitBuf And &HFFFF&) * 256) Or src(sp)
            sp = sp + 1
            bitCnt = bitCnt + 8
        Loop
        code = (bitBuf \ pow2(bitCnt - codeLen)) And (pow2(codeLen) - 1)
        bitCnt = bitCnt - codeLen

        If code = 257 Then Exit Do
        If code = 256 Then
            nextCode = 258: codeLen = 9: oldCode = -1
        Else
            If oldCode = -1 Then
                newEntry = -1
            ElseIf code < nextCode Then
                newEntry = nextCode
                prefix(nextCode) = oldCode: suffix(nextCode) = firstCh(code)
            Else
                newEntry = nextCode
                prefix(nextCode) = oldCode: suffix(nextCode) = firstCh(oldCode)
            End If
            If newEntry >= 0 And nextCode < 4096 Then
                firstCh(nextCode) = firstCh(oldCode)
                slen(nextCode) = slen(oldCode) + 1
                nextCode = nextCode + 1
                If nextCode >= pow2(codeLen) - 1 And codeLen < 12 Then codeLen = codeLen + 1
            End If
            If code >= nextCode Then GoTo Done   ' corrupt stream
            L = slen(code)
            If outPos + L > outCap Then
                outCap = (outPos + L) * 2
                ReDim Preserve out(0 To outCap - 1)
            End If
            p = code
            For k = outPos + L - 1 To outPos Step -1
                out(k) = suffix(p)
                p = prefix(p)
            Next
            outPos = outPos + L
            oldCode = code
        End If
    Loop
Done:
    If expectedLen > 0 Then
        If outCap <> expectedLen Then ReDim Preserve out(0 To expectedLen - 1)
    ElseIf outPos > 0 Then
        ReDim Preserve out(0 To outPos - 1)
    End If
    LzwDecode = out
End Function

' ------------------------------------------------------------------------------
' Inflate (RFC 1950/1951), puff.c style canonical Huffman decoding
' ------------------------------------------------------------------------------

Private Function GetBits(ByVal need As Long) As Long
    Do While icnt < need
        If ipos > iend Then Err.Raise vbObjectError + 720, "Inflate", "Input exhausted"
        ibits = ibits Or (CLng(ib(ipos)) * pow2(icnt))
        ipos = ipos + 1
        icnt = icnt + 8
    Loop
    GetBits = ibits And (pow2(need) - 1)
    ibits = ibits \ pow2(need)
    icnt = icnt - need
End Function

Private Function DecodeSym(cnt() As Long, sym() As Long) As Long
    Dim code As Long, first As Long, index As Long, L As Long, count As Long
    For L = 1 To 15
        code = code Or GetBits(1)
        count = cnt(L)
        If code - count < first Then
            DecodeSym = sym(index + (code - first))
            Exit Function
        End If
        index = index + count
        first = (first + count) * 2
        code = code * 2
    Next
    Err.Raise vbObjectError + 721, "Inflate", "Bad Huffman code"
End Function

Private Sub BuildHuff(cnt() As Long, sym() As Long, lengths() As Long, ByVal n As Long)
    Dim offs(0 To 15) As Long, s As Long, L As Long
    For L = 0 To 15: cnt(L) = 0: Next
    For s = 0 To n - 1: cnt(lengths(s)) = cnt(lengths(s)) + 1: Next
    offs(1) = 0
    For L = 1 To 14: offs(L + 1) = offs(L) + cnt(L): Next
    For s = 0 To n - 1
        If lengths(s) <> 0 Then
            sym(offs(lengths(s))) = s
            offs(lengths(s)) = offs(lengths(s)) + 1
        End If
    Next
End Sub

Private Sub PutByte(ByVal b As Long)
    If opos >= ocap Then
        ocap = ocap * 2 + 1024
        ReDim Preserve ob(0 To ocap - 1)
    End If
    ob(opos) = b
    opos = opos + 1
End Sub

Private Sub InflateCodes()
    Dim sym As Long, L As Long, d As Long, i As Long, src As Long
    Do
        sym = DecodeSym(lenCount, lenSym)
        If sym < 256 Then
            PutByte sym
        ElseIf sym = 256 Then
            Exit Do
        Else
            sym = sym - 257
            If sym >= 29 Then Err.Raise vbObjectError + 722, "Inflate", "Bad length symbol"
            L = lbase(sym) + GetBits(lext(sym))
            sym = DecodeSym(distCount, distSym)
            d = dbase(sym) + GetBits(dext(sym))
            If d > opos Then Err.Raise vbObjectError + 723, "Inflate", "Distance too far"
            If opos + L > ocap Then
                ocap = (opos + L) * 2 + 1024
                ReDim Preserve ob(0 To ocap - 1)
            End If
            src = opos - d
            For i = 0 To L - 1
                ob(opos) = ob(src + i)
                opos = opos + 1
            Next
        End If
    Loop
End Sub

Private Sub FixedTables()
    Dim lengths(0 To 287) As Long, s As Long
    For s = 0 To 143: lengths(s) = 8: Next
    For s = 144 To 255: lengths(s) = 9: Next
    For s = 256 To 279: lengths(s) = 7: Next
    For s = 280 To 287: lengths(s) = 8: Next
    BuildHuff lenCount, lenSym, lengths, 288
    Dim dl(0 To 29) As Long
    For s = 0 To 29: dl(s) = 5: Next
    BuildHuff distCount, distSym, dl, 30
End Sub

Private Sub DynamicTables()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, L As Long, rep As Long
    Dim lengths(0 To 318) As Long, order As Variant
    Dim cc(0 To 15) As Long, cs(0 To 18) As Long, cl(0 To 18) As Long
    order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
    nlen = GetBits(5) + 257
    ndist = GetBits(5) + 1
    ncode = GetBits(4) + 4
    For idx = 0 To ncode - 1: cl(order(idx)) = GetBits(3): Next
    BuildHuff cc, cs, cl, 19
    idx = 0
    Do While idx < nlen + ndist
        sym = DecodeSym(cc, cs)
        If sym < 16 Then
            lengths(idx) = sym: idx = idx + 1
        Else
            L = 0
            If sym = 16 Then
                If idx = 0 Then Err.Raise vbObjectError + 724, "Inflate", "Repeat with no length"
                L = lengths(idx - 1)
                rep = 3 + GetBits(2)
            ElseIf sym = 17 Then
                rep = 3 + GetBits(3)
            Else
                rep = 11 + GetBits(7)
            End If
            Do While rep > 0
                lengths(idx) = L: idx = idx + 1: rep = rep - 1
            Loop
        End If
    Loop
    Dim ll(0 To 287) As Long, dl(0 To 29) As Long
    For idx = 0 To nlen - 1: ll(idx) = lengths(idx): Next
    For idx = 0 To ndist - 1: dl(idx) = lengths(nlen + idx): Next
    BuildHuff lenCount, lenSym, ll, nlen
    BuildHuff distCount, distSym, dl, ndist
End Sub

' Inflates a zlib stream (2-byte header) or a raw deflate stream.
Public Function InflateBytes(src() As Byte, ByVal expectedLen As Long) As Byte()
    Dim last As Long, btype As Long, n As Long, i As Long
    InitPow
    If IsEmpty(lbase) Then
        lbase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
        lext = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
        dbase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
        dext = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
    End If
    ib = src: ipos = LBound(src): iend = UBound(src): ibits = 0: icnt = 0
    ocap = expectedLen
    If ocap < 1024 Then ocap = 65536
    ReDim ob(0 To ocap - 1)
    opos = 0
    ' zlib header: CMF (low nibble 8) and FLG, (CMF*256+FLG) divisible by 31
    If iend - ipos >= 2 Then
        If (ib(ipos) And 15) = 8 And ((CLng(ib(ipos)) * 256 + ib(ipos + 1)) Mod 31) = 0 Then ipos = ipos + 2
    End If
    Do
        last = GetBits(1)
        btype = GetBits(2)
        If btype = 0 Then
            ibits = 0: icnt = 0
            n = CLng(ib(ipos)) Or (CLng(ib(ipos + 1)) * 256)
            ipos = ipos + 4
            For i = 0 To n - 1
                PutByte ib(ipos + i)
            Next
            ipos = ipos + n
        ElseIf btype = 1 Then
            FixedTables
            InflateCodes
        ElseIf btype = 2 Then
            DynamicTables
            InflateCodes
        Else
            Err.Raise vbObjectError + 725, "Inflate", "Bad block type"
        End If
    Loop While last = 0
    If expectedLen > 0 Then
        ReDim Preserve ob(0 To expectedLen - 1)
    Else
        ReDim Preserve ob(0 To opos - 1)
    End If
    InflateBytes = ob
    Erase ob: Erase ib
End Function
