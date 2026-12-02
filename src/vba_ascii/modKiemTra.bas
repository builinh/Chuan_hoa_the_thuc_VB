Attribute VB_Name = "modKiemTra"
'==============================================================================
' Kiem tra the thuc (chi bao cao, khong sua van ban)
'==============================================================================
Option Explicit

Public Sub KiemTraTheThuc()
    If Documents.Count = 0 Then
        MsgW U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), vbExclamation
        Exit Sub
    End If
    MsgW KiemTraVanBan(ActiveDocument), vbInformation, U("Ki\u1EC3m tra th\u1EC3 th\u1EE9c - C\u1EE5c ATBXHN")
End Sub

Public Function KiemTraVanBan(ByVal doc As Document) As String
    Dim loi As New Collection, ok As New Collection, s As String, v As Variant
    Dim ps As PageSetup, hdr As Table, sig As Table, p As Paragraph, txt As String, chuan As String
    Dim nFont As Long, nCo As Long, sz As Single, laDung As Boolean, f As String

    ' Trang giay
    Set ps = doc.Sections(1).PageSetup
    If Abs(PointsToMillimeters(ps.PageWidth) - 210) > 1 Or Abs(PointsToMillimeters(ps.PageHeight) - 297) > 1 Then
        If ps.Orientation = wdOrientPortrait Then loi.Add U("Kh\u1ED5 gi\u1EA5y kh\u00F4ng ph\u1EA3i A4 (210 x 297 mm).")
    End If
    If ps.Orientation = wdOrientPortrait Then
        If Not TrongKhoang(ps.TopMargin, 20, 25) Then loi.Add U("L\u1EC1 tr\u00EAn ") & Mm(ps.TopMargin) & U(" mm (quy \u0111\u1ECBnh 20-25 mm).")
        If Not TrongKhoang(ps.BottomMargin, 20, 25) Then loi.Add U("L\u1EC1 d\u01B0\u1EDBi ") & Mm(ps.BottomMargin) & U(" mm (quy \u0111\u1ECBnh 20-25 mm).")
        If Not TrongKhoang(ps.LeftMargin, 30, 35) Then loi.Add U("L\u1EC1 tr\u00E1i ") & Mm(ps.LeftMargin) & U(" mm (quy \u0111\u1ECBnh 30-35 mm).")
        If Not TrongKhoang(ps.RightMargin, 15, 20) Then loi.Add U("L\u1EC1 ph\u1EA3i ") & Mm(ps.RightMargin) & U(" mm (quy \u0111\u1ECBnh 15-20 mm).")
    End If
    If loi.Count = 0 Then ok.Add U("Kh\u1ED5 gi\u1EA5y v\u00E0 l\u1EC1 trang \u0111\u00FAng quy \u0111\u1ECBnh.")

    ' Phong va co chu phan than
    For Each p In doc.Paragraphs
        If Not p.Range.Information(wdWithInTable) And Not IsEmptyPara(p) Then
            f = p.Range.Font.Name
            If f <> FONT_VB And Not LaFontKyHieu(f) Then nFont = nFont + 1
            sz = p.Range.Font.size
            If sz <> 9999999 And (sz < 13 Or sz > 14) Then
                If InStr(Left$(Fold(ParaText(p)), 14), "NOI NHAN") = 0 And Left$(ParaText(p), 1) <> "-" Then nCo = nCo + 1
            End If
        End If
    Next p
    If nFont > 0 Then loi.Add nFont & U(" \u0111o\u1EA1n kh\u00F4ng d\u00F9ng ph\u00F4ng Times New Roman.") Else ok.Add U("Ph\u00F4ng Times New Roman.")
    If nCo > 0 Then loi.Add nCo & U(" \u0111o\u1EA1n n\u1ED9i dung c\u00F3 c\u1EE1 ch\u1EEF ngo\u00E0i kho\u1EA3ng 13-14.")

    ' Phan dau
    Set hdr = TimBangDau(doc)
    If hdr Is Nothing Then
        loi.Add U("Kh\u00F4ng th\u1EA5y ph\u1EA7n \u0111\u1EA7u d\u1EA1ng b\u1EA3ng ch\u1EE9a Qu\u1ED1c hi\u1EC7u, Ti\u00EAu ng\u1EEF.")
    Else
        For Each p In hdr.Range.Paragraphs
            txt = ParaTextRaw(p)
            If LaQuocHieu(txt) Then
                If txt <> TxtQuocHieu() Then loi.Add U("Qu\u1ED1c hi\u1EC7u vi\u1EBFt ch\u01B0a \u0111\u00FAng: """) & txt & """."
                If p.Range.Font.bold <> True Then loi.Add U("Qu\u1ED1c hi\u1EC7u ch\u01B0a in \u0111\u1EADm.")
            ElseIf LaTieuNgu(txt) Then
                If txt <> TxtTieuNgu() Then loi.Add U("Ti\u00EAu ng\u1EEF vi\u1EBFt ch\u01B0a \u0111\u00FAng: """) & txt & U(""" (\u0111\u00FAng: """) & TxtTieuNgu() & """)."
            ElseIf LaSoKyHieu(txt) Then
                chuan = ChuanSoKyHieu(txt)
                If chuan <> txt Then loi.Add U("S\u1ED1, k\u00FD hi\u1EC7u n\u00EAn vi\u1EBFt: """) & chuan & """."
            ElseIf LaNgayThang(txt) Then
                chuan = ChuanNgayThang(txt, laDung)
                If Not laDung Then
                    loi.Add U("Kh\u00F4ng nh\u1EADn d\u1EA1ng \u0111\u01B0\u1EE3c \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng: """) & txt & """."
                ElseIf chuan <> txt Then
                    loi.Add U("Ng\u00E0y th\u00E1ng n\u00EAn vi\u1EBFt: """) & chuan & """."
                End If
                If p.Range.Font.italic <> True Then loi.Add U("\u0110\u1ECBa danh, ng\u00E0y th\u00E1ng ch\u01B0a in nghi\u00EAng.")
            End If
        Next p
        ok.Add U("C\u00F3 ph\u1EA7n \u0111\u1EA7u (Qu\u1ED1c hi\u1EC7u, Ti\u00EAu ng\u1EEF).")
    End If

    ' Noi nhan, chu ky
    Set sig = TimBangChuKy(doc, hdr)
    If sig Is Nothing Then
        If InStr(Fold(doc.Content.text), "NOI NHAN") = 0 Then loi.Add U("Ch\u01B0a c\u00F3 ph\u1EA7n ""N\u01A1i nh\u1EADn"".")
    Else
        f = Fold(sig.Range.text)
        If InStr(f, "LUU:") = 0 And InStr(f, "LUU :") = 0 Then loi.Add U("N\u01A1i nh\u1EADn ch\u01B0a c\u00F3 d\u00F2ng ""- L\u01B0u: VT, ..."".")
        ok.Add U("C\u00F3 kh\u1ED1i ch\u1EEF k\u00FD v\u00E0 n\u01A1i nh\u1EADn.")
    End If

    s = U("KI\u1EC2M TRA TH\u1EC2 TH\u1EE8C (N\u0110 30/2020/N\u0110-CP)") & vbCrLf & vbCrLf
    If loi.Count = 0 Then
        s = s & U("Kh\u00F4ng ph\u00E1t hi\u1EC7n sai s\u00F3t v\u1EC1 th\u1EC3 th\u1EE9c.") & vbCrLf
    Else
        s = s & U("Ph\u00E1t hi\u1EC7n ") & loi.Count & U(" \u0111i\u1EC3m ch\u01B0a \u0111\u00FAng:") & vbCrLf
        For Each v In loi
            s = s & "  ! " & v & vbCrLf
        Next v
    End If
    If ok.Count > 0 Then
        s = s & vbCrLf & U("\u0110\u1EA1t:") & vbCrLf
        For Each v In ok
            s = s & "  + " & v & vbCrLf
        Next v
    End If
    If loi.Count > 0 Then s = s & vbCrLf & U("B\u1EA5m [Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c] \u0111\u1EC3 s\u1EEDa t\u1EF1 \u0111\u1ED9ng.")
    KiemTraVanBan = s
End Function

Private Function TrongKhoang(ByVal pts As Single, ByVal minMm As Single, ByVal maxMm As Single) As Boolean
    Dim mmv As Single
    mmv = PointsToMillimeters(pts)
    TrongKhoang = (mmv >= minMm - 0.5 And mmv <= maxMm + 0.5)
End Function

Private Function Mm(ByVal pts As Single) As String
    Mm = Format(PointsToMillimeters(pts), "0.#")
End Function
