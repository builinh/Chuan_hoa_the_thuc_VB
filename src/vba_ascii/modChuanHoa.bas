Attribute VB_Name = "modChuanHoa"
'==============================================================================
' Chuan hoa the thuc van ban dang mo theo Phu luc I, Nghi dinh 30/2020/ND-CP
'==============================================================================
Option Explicit

Private m_Sua As Collection     ' cac diem da sua
Private m_CanXem As Collection  ' cac diem can nguoi dung kiem tra

Private Sub Ghi(ByVal s As String)
    m_Sua.Add s
End Sub

Private Sub CanhBao(ByVal s As String)
    m_CanXem.Add s
End Sub

'------------------------------------------------------------------------------
' Diem vao tu Ribbon
'------------------------------------------------------------------------------
Public Sub ChuanHoaTheThuc()
    If Documents.Count = 0 Then
        MsgW U("Ch\u01B0a c\u00F3 v\u0103n b\u1EA3n n\u00E0o \u0111ang m\u1EDF."), vbExclamation
        Exit Sub
    End If
    ChuanHoaVanBan ActiveDocument
End Sub

'------------------------------------------------------------------------------
' Chuan hoa toan bo van ban. Tra ve noi dung bao cao.
'------------------------------------------------------------------------------
Public Function ChuanHoaVanBan(ByVal doc As Document) As String
    Dim ur As UndoRecord, hdr As Table, sig As Table
    Dim bodyStart As Long, bodyEnd As Long, afterTitle As Long, bc As String, coLoi As String

    Set m_Sua = New Collection
    Set m_CanXem = New Collection

    If doc.ProtectionType <> wdNoProtection Then
        MsgW U("V\u0103n b\u1EA3n \u0111ang b\u1ECB kh\u00F3a (Protect). H\u00E3y b\u1ECF kh\u00F3a r\u1ED3i chu\u1EA9n h\u00F3a l\u1EA1i."), vbExclamation
        Exit Function
    End If

    Application.ScreenUpdating = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c")
    On Error GoTo Loi

    On Error Resume Next
    If doc.Windows.Count > 0 Then doc.Windows(1).View.Type = wdPrintView
    On Error GoTo Loi

    B1_TrangGiay doc
    B2_PhongChu doc

    Set hdr = TimBangDau(doc)
    Set sig = TimBangChuKy(doc, hdr)

    If hdr Is Nothing Then
        CanhBao U("Kh\u00F4ng nh\u1EADn ra ph\u1EA7n \u0111\u1EA7u v\u0103n b\u1EA3n d\u1EA1ng b\u1EA3ng (t\u00EAn c\u01A1 quan | Qu\u1ED1c hi\u1EC7u). ") & _
            U("C\u00F3 th\u1EC3 d\u00F9ng n\u00FAt [Ch\u00E8n ph\u1EA7n \u0111\u1EA7u] \u0111\u1EC3 t\u1EA1o ph\u1EA7n \u0111\u1EA7u \u0111\u00FAng th\u1EC3 th\u1EE9c.")
        bodyStart = doc.Content.Start
    Else
        B3_PhanDau doc, hdr
        bodyStart = hdr.Range.End
    End If
    If sig Is Nothing Then
        bodyEnd = doc.Content.End
    Else
        bodyEnd = sig.Range.Start
    End If

    afterTitle = B4_TenLoaiTrichYeu(doc, bodyStart, bodyEnd)
    B5_NoiDung doc, afterTitle, bodyEnd
    If sig Is Nothing Then
        B6b_NoiNhanNgoaiBang doc, bodyStart
        CanhBao U("Kh\u00F4ng nh\u1EADn ra kh\u1ED1i ch\u1EEF k\u00FD / n\u01A1i nh\u1EADn d\u1EA1ng b\u1EA3ng; h\u00E3y ki\u1EC3m tra ph\u1EA7n cu\u1ED1i v\u0103n b\u1EA3n.")
    Else
        B6_ChuKyNoiNhan sig
    End If
    If DanhSoTrang() Then B7_SoTrang doc
    If sig Is Nothing Then
        B8_DonDep doc, bodyStart, doc.Content.End
    Else
        B8_DonDep doc, bodyStart, sig.Range.Start
    End If

Xong:
    On Error Resume Next
    ur.EndCustomRecord
    Application.ScreenUpdating = True
    bc = BaoCao(coLoi)
    ChuanHoaVanBan = bc
    If Len(coLoi) > 0 Then
        MsgW bc, vbExclamation
    Else
        MsgW bc, vbInformation
    End If
    Exit Function
Loi:
    coLoi = U("L\u1ED7i ") & Err.Number & ": " & Err.Description
    Resume Xong
End Function

Private Function BaoCao(ByVal coLoi As String) As String
    Dim s As String, v As Variant
    s = U("K\u1EBET QU\u1EA2 CHU\u1EA8N H\u00D3A TH\u1EC2 TH\u1EE8C (N\u0110 30/2020/N\u0110-CP)") & vbCrLf & vbCrLf
    If Len(coLoi) > 0 Then s = s & U("[!] D\u1EEBng gi\u1EEFa ch\u1EEBng do ") & coLoi & vbCrLf & vbCrLf
    s = s & U("\u0110\u00E3 chu\u1EA9n h\u00F3a:") & vbCrLf
    For Each v In m_Sua
        s = s & "  + " & v & vbCrLf
    Next v
    If m_CanXem.Count > 0 Then
        s = s & vbCrLf & U("C\u1EA7n ki\u1EC3m tra l\u1EA1i:") & vbCrLf
        For Each v In m_CanXem
            s = s & "  ! " & v & vbCrLf
        Next v
    End If
    s = s & vbCrLf & U("Mu\u1ED1n tr\u1EA3 l\u1EA1i nh\u01B0 c\u0169: b\u1EA5m [Ho\u00E0n t\u00E1c] ho\u1EB7c Ctrl+Z.")
    BaoCao = s
End Function

'------------------------------------------------------------------------------
' B1. Kho giay A4, le: tren 20, duoi 20, trai 30, phai 15 mm
'------------------------------------------------------------------------------
Private Sub B1_TrangGiay(ByVal doc As Document)
    Dim sec As Section
    For Each sec In doc.Sections
        With sec.PageSetup
            If .Orientation = wdOrientPortrait Then
                .PageWidth = MillimetersToPoints(210)
                .PageHeight = MillimetersToPoints(297)
                .TopMargin = MillimetersToPoints(20)
                .BottomMargin = MillimetersToPoints(20)
                .LeftMargin = MillimetersToPoints(30)
                .RightMargin = MillimetersToPoints(15)
            Else
                ' Trang ngang (phu luc, bang bieu): le tren la canh dong gay
                .PageWidth = MillimetersToPoints(297)
                .PageHeight = MillimetersToPoints(210)
                .TopMargin = MillimetersToPoints(30)
                .BottomMargin = MillimetersToPoints(15)
                .LeftMargin = MillimetersToPoints(20)
                .RightMargin = MillimetersToPoints(20)
            End If
            .HeaderDistance = MillimetersToPoints(10)
            .FooterDistance = MillimetersToPoints(10)
            .Gutter = 0
        End With
    Next sec
    Ghi U("Kh\u1ED5 A4; l\u1EC1 tr\u00EAn 20 mm, d\u01B0\u1EDBi 20 mm, tr\u00E1i 30 mm, ph\u1EA3i 15 mm.")
End Sub

'------------------------------------------------------------------------------
' B2. Phong Times New Roman cho moi phan (than, bang, dau/chan trang, hop chu)
'------------------------------------------------------------------------------
Private Sub B2_PhongChu(ByVal doc As Document)
    Dim st As Range, r As Range, n As Long
    For Each st In doc.StoryRanges
        Set r = st
        Do While Not r Is Nothing
            n = n + DatPhongVung(r)
            Set r = r.NextStoryRange
        Loop
    Next st
    Ghi U("Ph\u00F4ng ch\u1EEF Times New Roman (") & n & U(" \u0111o\u1EA1n \u0111\u01B0\u1EE3c \u0111\u1ED5i ph\u00F4ng).")
End Sub

'------------------------------------------------------------------------------
' Tim bang phan dau (chua Quoc hieu) va bang chu ky (chua "Noi nhan")
'------------------------------------------------------------------------------
Public Function TimBangDau(ByVal doc As Document) As Table
    Dim i As Long, t As Table
    For i = 1 To doc.Tables.Count
        If i > 3 Then Exit For
        Set t = doc.Tables(i)
        If LaQuocHieu(t.Range.text) Or LaTieuNgu(t.Range.text) Then
            Set TimBangDau = t
            Exit Function
        End If
    Next i
End Function

Public Function TimBangChuKy(ByVal doc As Document, ByVal hdr As Table) As Table
    Dim i As Long, t As Table, f As String
    For i = doc.Tables.Count To 1 Step -1
        Set t = doc.Tables(i)
        If Not hdr Is Nothing Then
            If t.Range.Start = hdr.Range.Start Then Exit Function
        End If
        f = Fold(t.Range.text)
        If InStr(f, "NOI NHAN") > 0 Then
            Set TimBangChuKy = t
            Exit Function
        End If
        If doc.Tables.Count - i >= 2 Then Exit Function
    Next i
End Function

'------------------------------------------------------------------------------
' B3. Phan dau: ten co quan, Quoc hieu, Tieu ngu, so ky hieu, dia danh ngay thang, V/v
'------------------------------------------------------------------------------
Private Sub B3_PhanDau(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, p As Paragraph, i As Long, txt As String, ok As Boolean
    Dim coQuan As New Collection, pTN As Paragraph, pQH As Paragraph
    Dim pSo As Paragraph, n As Long, w As Single, maxW As Single, coChuQuan As Boolean
    Dim fCfg As String, sz As Single, k As Long

    ' Bo le o trai/phai de ten co quan va Quoc hieu du cho tren 1 dong
    On Error Resume Next
    t.LeftPadding = 0
    t.RightPadding = 0
    For Each c In t.Range.Cells
        c.LeftPadding = 0
        c.RightPadding = 0
    Next c
    On Error GoTo 0

    ' Xoa duong ke cu (hinh ve va doan ke do add-in tao)
    n = XoaDuongKeVe(doc, doc.Range(t.Range.Start, t.Range.End))

    ' Dong ngat bang Shift+Enter -> doan rieng de dinh dang tung dong
    ThayThe doc.Range(t.Range.Start, t.Range.End), "^l", "^p", False

    t.Rows.AllowBreakAcrossPages = False
    t.Borders.Enable = False

    For Each c In t.Range.Cells
        Set pSo = Nothing
        For Each p In c.Range.Paragraphs
            ClearBorders p
            txt = ParaText(p)
            If Len(txt) = 0 Then
                FmtPara p, wdAlignParagraphCenter
            ElseIf LaQuocHieu(txt) Then
                SetParaText p, TxtQuocHieu()
                FmtPara p, wdAlignParagraphCenter
                FmtFont p.Range, 13, 1, 0
                Set pQH = p
            ElseIf LaTieuNgu(txt) Then
                SetParaText p, TxtTieuNgu()
                FmtPara p, wdAlignParagraphCenter
                FmtFont p.Range, 14, 1, 0, 0
                Set pTN = p
            ElseIf LaSoKyHieu(txt) Then
                SetParaText p, ChuanSoKyHieu(txt)
                FmtPara p, wdAlignParagraphCenter, 6
                FmtFont p.Range, 13, 0, 0
                Set pSo = p
                If InStr(ParaText(p), "/") = 0 Then CanhBao U("S\u1ED1, k\u00FD hi\u1EC7u ch\u01B0a \u0111\u1EE7: """) & ParaText(p) & """."
            ElseIf LaNgayThang(txt) Then
                SetParaText p, ChuanNgayThang(txt, ok)
                FmtPara p, wdAlignParagraphCenter, 6
                FmtFont p.Range, 14, 0, 1
                If Not ok Then CanhBao U("Kh\u00F4ng nh\u1EADn d\u1EA1ng \u0111\u01B0\u1EE3c \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng: """) & txt & """."
                If SoDong(p) > 1 Then p.Range.Font.size = 13
            ElseIf UCase$(Left$(txt, 3)) = "V/V" Then
                SetParaText p, ChuanVv(txt)
                FmtPara p, wdAlignParagraphCenter, 6
                FmtFont p.Range, 13, 0, 0
                If SoDong(p) > 3 Then p.Range.Font.size = 12
            ElseIf LaDoKhan(txt) Then
                FmtPara p, wdAlignParagraphCenter, 6
                FmtFont p.Range, 13, 1, 0
            ElseIf c.ColumnIndex = 1 And pSo Is Nothing Then
                coQuan.Add p
            Else
                FmtPara p, wdAlignParagraphCenter
                FmtFont p.Range, 13
            End If
        Next p
    Next c

    ' Quoc hieu: ha co 12 neu cot hep bi xuong dong
    If Not pQH Is Nothing Then
        If SoDong(pQH) > 1 And t.Columns.Count = 2 Then
            ' Cot Quoc hieu qua hep: dat lai do rong cot nhu mau (79 mm | 91 mm, lan le trai 5 mm)
            On Error Resume Next
            t.Rows.LeftIndent = -MillimetersToPoints(5)
            t.Columns(1).Width = MillimetersToPoints(79)
            t.Columns(2).Width = MillimetersToPoints(91)
            On Error GoTo 0
            Ghi U("\u0110\u1EB7t l\u1EA1i \u0111\u1ED9 r\u1ED9ng c\u1ED9t ph\u1EA7n \u0111\u1EA7u: 79 mm | 91 mm.")
        End If
        If SoDong(pQH) > 1 Then pQH.Range.Font.size = 12
        Ghi U("Qu\u1ED1c hi\u1EC7u: in hoa, \u0111\u1EE9ng, \u0111\u1EADm, c\u1EE1 ") & pQH.Range.Font.size & "."
    Else
        CanhBao U("Kh\u00F4ng th\u1EA5y Qu\u1ED1c hi\u1EC7u ""C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM"".")
    End If
    If Not pTN Is Nothing Then
        If SoDong(pTN) > 1 Then pTN.Range.Font.size = 13
        w = DoRongChu(pTN)
        ChenDuongKe pTN, w
        Ghi U("Ti\u00EAu ng\u1EEF ""\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc"": \u0111\u1EADm, c\u1EE1 ") & pTN.Range.Font.size & _
            U(", \u0111\u01B0\u1EDDng k\u1EBB d\u01B0\u1EDBi d\u00E0i b\u1EB1ng d\u00F2ng ch\u1EEF.")
    Else
        CanhBao U("Kh\u00F4ng th\u1EA5y Ti\u00EAu ng\u1EEF ""\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc"".")
    End If

    ' Ten co quan: dong dau la co quan chu quan (khong dam) neu co tu 2 dong tro len
    If coQuan.Count > 0 Then
        fCfg = Fold(Replace(CfgChuQuan(), "|", " "))
        coChuQuan = False
        If coQuan.Count >= 2 Then
            txt = Fold(ParaText(coQuan(1)))
            coChuQuan = (txt = fCfg Or Left$(txt, 3) = "BO " Or Left$(txt, 8) = "UY BAN N" Or _
                Left$(txt, 7) = "TONG CU" Or Left$(txt, 10) = "CHINH PHU")
            If Not coChuQuan Then coChuQuan = (InStr(Fold(ParaText(coQuan(2))), "CUC ") = 1)
        End If
        ' Gop cac dong ten co quan ban hanh thanh 1 dong
        k = IIf(coChuQuan, 2, 1)
        If coQuan.Count - k >= 1 Then
            txt = ""
            For i = k To coQuan.Count
                txt = txt & IIf(Len(txt) > 0, " ", "") & Trim$(ParaText(coQuan(i)))
            Next i
            SetParaText coQuan(coQuan.Count), txt
            For i = coQuan.Count - 1 To k Step -1
                coQuan(i).Range.Delete
                coQuan.Remove i
            Next i
        End If
        sz = 12
        For i = 1 To coQuan.Count
            Set p = coQuan(i)
            SetParaText p, VUpper(ParaText(p))
            FmtPara p, wdAlignParagraphCenter
            FmtFont p.Range, sz, IIf(coChuQuan And i = 1, 0, 1), 0, 0
        Next i
        maxW = 0
        For i = IIf(coChuQuan, 2, 1) To coQuan.Count
            w = DoRongChu(coQuan(i))
            If w > maxW Then maxW = w
        Next i
        ' Duong ke duoi ten co quan ban hanh: 1/3 - 1/2 do dai dong chu (chon 40%)
        ChenDuongKe coQuan(coQuan.Count), maxW * 0.4
        Ghi U("T\u00EAn c\u01A1 quan: in hoa, c\u1EE1 ") & sz & IIf(coChuQuan, U(", c\u01A1 quan ch\u1EE7 qu\u1EA3n \u0111\u1EE9ng th\u01B0\u1EDDng"), "") & _
            U(", c\u01A1 quan ban h\u00E0nh \u0111\u1EADm, \u0111\u01B0\u1EDDng k\u1EBB d\u01B0\u1EDBi d\u00E0i kho\u1EA3ng 1/3 - 1/2 d\u00F2ng ch\u1EEF.")
    Else
        CanhBao U("Kh\u00F4ng th\u1EA5y t\u00EAn c\u01A1 quan ban h\u00E0nh \u1EDF c\u1ED9t tr\u00E1i ph\u1EA7n \u0111\u1EA7u.")
    End If
    If pSo Is Nothing Then
        If InStr(Fold(t.Range.text), "SO:") = 0 And InStr(Fold(t.Range.text), "SO :") = 0 Then
            CanhBao U("Ch\u01B0a th\u1EA5y d\u00F2ng ""S\u1ED1: .../..."".")
        End If
    End If
    Ghi U("S\u1ED1 k\u00FD hi\u1EC7u c\u1EE1 13; \u0111\u1ECBa danh, ng\u00E0y th\u00E1ng nghi\u00EAng c\u1EE1 14 (ng\u00E0y < 10, th\u00E1ng 1, 2 c\u00F3 s\u1ED1 0).")
End Sub

'------------------------------------------------------------------------------
' B4. Ten loai van ban va trich yeu. Tra ve vi tri bat dau phan noi dung.
'------------------------------------------------------------------------------
Private Function B4_TenLoaiTrichYeu(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long) As Long
    Dim p As Paragraph, pTen As Paragraph, ty As New Collection, txt As String, f As String
    Dim i As Long, w As Single, maxW As Single, pLast As Paragraph, pKe As Paragraph

    B4_TenLoaiTrichYeu = startPos
    For Each p In doc.Range(startPos, endPos).Paragraphs
        If p.Range.Information(wdWithInTable) Then Exit For
        If Not IsEmptyPara(p) Then
            If LaTenLoai(ParaText(p)) Then Set pTen = p
            Exit For
        End If
    Next p
    If pTen Is Nothing Then Exit Function   ' cong van: khong co ten loai

    SetParaText pTen, VUpper(ParaText(pTen))
    FmtPara pTen, wdAlignParagraphCenter, 12
    FmtFont pTen.Range, 14, 1, 0, 0
    pTen.Format.KeepWithNext = True
    Ghi U("T\u00EAn lo\u1EA1i """) & ParaText(pTen) & U(""": in hoa, \u0111\u1EADm, c\u1EE1 14, c\u0103n gi\u1EEFa.")

    ' Trich yeu: toi da 3 doan lien sau ten loai
    Set p = pTen.Next
    Do While Not p Is Nothing
        If p.Range.Start >= endPos Then Exit Do
        If p.Range.Information(wdWithInTable) Then Exit Do
        If IsLinePara(p) Or IsEmptyPara(p) Then Exit Do
        txt = ParaText(p)
        f = Fold(txt)
        If Left$(f, 6) = "CAN CU" Or Left$(f, 8) = "KINH GUI" Or Len(txt) > 300 Then Exit Do
        If txt = VUpper(txt) And ty.Count > 0 Then Exit Do   ' dong tham quyen in hoa
        If p.Format.Alignment <> wdAlignParagraphCenter And p.Range.Font.bold <> True Then Exit Do
        ty.Add p
        If ty.Count >= 3 Then Exit Do
        Set p = p.Next
    Loop

    Set pLast = pTen
    If ty.Count > 0 Then
        maxW = 0
        For i = 1 To ty.Count
            Set p = ty(i)
            FmtPara p, wdAlignParagraphCenter
            FmtFont p.Range, 14, 1, 0, 0
            p.Format.KeepWithNext = True
            w = DoRongChu(p)
            If w > UocLuongDoRong(ParaText(p), 14, True) * 1.2 Then w = UocLuongDoRong(ParaText(p), 14, True)
            If SoDong(p) > 1 Then w = DoRongVung(p) * 0.9
            If w > maxW Then maxW = w
        Next i
        Set pLast = ty(ty.Count)
        XoaDuongKeVe doc, doc.Range(pTen.Range.Start, MinL(pLast.Range.End + 400, doc.Content.End))
        Set pKe = ChenDuongKe(pLast, maxW * 0.4)
        pKe.Format.SpaceAfter = 6
        Set pLast = pKe
        Ghi U("Tr\u00EDch y\u1EBFu: \u0111\u1EADm, c\u1EE1 14, c\u0103n gi\u1EEFa, \u0111\u01B0\u1EDDng k\u1EBB d\u01B0\u1EDBi d\u00E0i kho\u1EA3ng 1/3 - 1/2 d\u00F2ng ch\u1EEF.")
    Else
        If Left$(Fold(ParaText(pTen)), 11) <> "PHIEU TRINH" Then _
            CanhBao U("Kh\u00F4ng th\u1EA5y tr\u00EDch y\u1EBFu n\u1ED9i dung ngay d\u01B0\u1EDBi t\u00EAn lo\u1EA1i v\u0103n b\u1EA3n.")
    End If
    B4_TenLoaiTrichYeu = pLast.Range.End
End Function

' Doan "Dieu N. ..." dai bi in dam ca doan: chi giu dam phan "Dieu N."
Private Sub SuaDamDieu(ByVal p As Paragraph)
    Dim txt As String, k As Long, r As Range
    txt = ParaTextRaw(p)
    If Fold(Left$(txt, 5)) <> "DIEU " Then Exit Sub
    ' Doan ngan khong ket thuc bang dau cau la ten dieu (Quy che): giu dam ca doan
    If Len(txt) < 80 And InStr(".;:", Right$(RTrim$(txt), 1)) = 0 Then Exit Sub
    If p.Range.Font.bold <> True Then Exit Sub
    k = InStr(txt, ".")
    If k = 0 Or k > 12 Then Exit Sub
    p.Range.Font.bold = False
    Set r = ParaTextRange(p)
    r.SetRange r.Start, r.Start + k
    r.Font.bold = True
End Sub

' Can deu, lui dau dong 1,27 cm, cach doan 6 pt, gian dong theo tuy chon
Private Sub DinhDangDoanThan(ByVal p As Paragraph, ByVal gd As Single)
    With p.Format
        .Alignment = wdAlignParagraphJustify
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = CentimetersToPoints(1.27)
        .SpaceBefore = 0
        .SpaceAfter = 6
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        If gd = 1 Then
            .LineSpacingRule = wdLineSpaceSingle
        Else
            .LineSpacingRule = wdLineSpaceMultiple
            .LineSpacing = LinesToPoints(gd)
        End If
    End With
End Sub

Private Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function

'------------------------------------------------------------------------------
' B5. Noi dung: co 13-14, can deu, lui dau dong 1,27 cm, cach doan 6 pt, gian dong
'------------------------------------------------------------------------------
Private Sub B5_NoiDung(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long)
    Dim p As Paragraph, txt As String, f As String, sz As Single, n As Long, gd As Single
    If endPos <= startPos Then Exit Sub
    sz = CoChuNoiDung()
    gd = GianDong()
    For Each p In doc.Range(startPos, endPos).Paragraphs
        If p.Range.Start >= endPos Then Exit For
        If Not p.Range.Information(wdWithInTable) And Not IsLinePara(p) Then
            txt = ParaText(p)
            f = Fold(txt)
            p.Range.Font.size = sz
            If Len(txt) = 0 Then
                ' giu nguyen dong trong
            ElseIf Left$(f, 6) = "CAN CU" Or Left$(f, 12) = "THEO DE NGHI" Then
                ' Can cu ban hanh: chu nghieng, khong dam
                p.Range.Font.italic = True
                p.Range.Font.bold = False
                DinhDangDoanThan p, gd
                n = n + 1
            ElseIf Left$(f, 8) = "KINH GUI" Then
                p.Format.FirstLineIndent = 0
                p.Format.SpaceBefore = 6
                p.Format.SpaceAfter = 6
            ElseIf p.Format.Alignment = wdAlignParagraphCenter Or p.Format.Alignment = wdAlignParagraphRight Then
                p.Format.FirstLineIndent = 0
                p.Format.LeftIndent = 0
                p.Format.RightIndent = 0
                p.Format.SpaceAfter = 6
            Else
                With p.Format
                    .Alignment = wdAlignParagraphJustify
                    If p.Range.ListFormat.ListType = wdListNoNumbering Then
                        If .FirstLineIndent >= 0 Then
                            .LeftIndent = 0
                            .FirstLineIndent = CentimetersToPoints(1.27)
                        End If
                    End If
                    .RightIndent = 0
                    .SpaceBefore = 0
                    .SpaceAfter = 6
                    .SpaceBeforeAuto = False
                    .SpaceAfterAuto = False
                    If gd = 1 Then
                        .LineSpacingRule = wdLineSpaceSingle
                    Else
                        .LineSpacingRule = wdLineSpaceMultiple
                        .LineSpacing = LinesToPoints(gd)
                    End If
                    .WidowControl = True
                End With
                n = n + 1
                SuaDamDieu p
            End If
        End If
    Next p
    Ghi U("N\u1ED9i dung: ") & n & U(" \u0111o\u1EA1n c\u1EE1 ") & sz & U(", c\u0103n \u0111\u1EC1u hai l\u1EC1, l\u00F9i \u0111\u1EA7u d\u00F2ng 1,27 cm, ") & _
        U("c\u00E1ch \u0111o\u1EA1n 6 pt, gi\u00E3n d\u00F2ng ") & Format(gd, "0.0#") & "."
End Sub

'------------------------------------------------------------------------------
' B6. Khoi chu ky va noi nhan (bang cuoi van ban)
'------------------------------------------------------------------------------
Private Sub B6_ChuKyNoiNhan(ByVal t As Table)
    Dim c As Cell, cNoiNhan As Cell, p As Paragraph
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    For Each c In t.Range.Cells
        If InStr(Fold(c.Range.text), "NOI NHAN") > 0 Then
            Set cNoiNhan = c
            DinhDangNoiNhan c.Range
        ElseIf Len(CleanText(c.Range.text)) > 0 Then
            DinhDangChuKy c
        End If
    Next c
    ' giu khoi chu ky di lien voi doan cuoi noi dung
    Set p = t.Range.Paragraphs(1).Previous
    If Not p Is Nothing Then p.Format.KeepWithNext = True
End Sub

' Dinh dang danh sach noi nhan trong vung rng (bat dau tu dong "Noi nhan:")
Public Sub DinhDangNoiNhan(ByVal rng As Range, Optional ByVal dungODongTrong As Boolean = False)
    Dim p As Paragraph, txt As String, batDau As Boolean, ds As New Collection, i As Long, coLuu As Boolean
    ' Tach cac dong ngat bang Shift+Enter thanh doan rieng
    ThayThe rng.Duplicate, "^l", "^p", False
    For Each p In rng.Paragraphs
        txt = ParaText(p)
        If Not batDau Then
            If Left$(Fold(txt), 8) = "NOI NHAN" Then
                batDau = True
                SetParaText p, U("N\u01A1i nh\u1EADn:")
                FmtPara p, wdAlignParagraphLeft
                FmtFont p.Range, 12, 1, 1, 0
                p.Format.KeepWithNext = True
            End If
        ElseIf Len(txt) > 0 Then
            ds.Add p
        ElseIf dungODongTrong And ds.Count > 0 Then
            Exit For
        End If
    Next p
    For i = 1 To ds.Count
        Set p = ds(i)
        txt = ChuanDongNoiNhan(ParaText(p), i = ds.Count)
        SetParaText p, txt
        FmtPara p, wdAlignParagraphLeft
        FmtFont p.Range, 11, 0, 0, 0
        If Left$(Fold(txt), 7) = "- LUU: " Then coLuu = True
    Next i
    If ds.Count > 0 Then
        Ghi U("N\u01A1i nh\u1EADn: ""N\u01A1i nh\u1EADn:"" nghi\u00EAng \u0111\u1EADm c\u1EE1 12; ") & ds.Count & U(" d\u00F2ng c\u1EE1 11, m\u1ED7i d\u00F2ng b\u1EAFt \u0111\u1EA7u ""- "", k\u1EBFt th\u00FAc "";"", d\u00F2ng cu\u1ED1i "".""")
    End If
    If Not coLuu Then CanhBao U("N\u01A1i nh\u1EADn ch\u01B0a c\u00F3 d\u00F2ng ""- L\u01B0u: VT, ..."".")
End Sub

Private Sub DinhDangChuKy(ByVal c As Cell)
    Dim p As Paragraph, ds As New Collection, i As Long, txt As String
    Dim trong As New Collection, coAnh As Boolean, idxCuoi As Long, k As Long
    For Each p In c.Range.Paragraphs
        If p.Range.InlineShapes.Count > 0 Then
            p.Format.Alignment = wdAlignParagraphCenter   ' anh chu ky / con dau
            coAnh = True
        ElseIf IsEmptyPara(p) Then
            FmtPara p, wdAlignParagraphCenter
            trong.Add p
        Else
            ds.Add p
        End If
    Next p
    If ds.Count = 0 Then Exit Sub
    ' Bo cac dong trong giua chuc vu va ho ten (thay bang khoang cach 102 pt) khi chua co anh chu ky
    If Not coAnh And ds.Count > 1 Then
        idxCuoi = ds(ds.Count).Range.Start
        For k = trong.Count To 1 Step -1
            If trong(k).Range.Start < idxCuoi Then trong(k).Range.Delete
        Next k
    End If
    For i = 1 To ds.Count
        Set p = ds(i)
        txt = ParaText(p)
        FmtPara p, wdAlignParagraphCenter
        If Left$(txt, 1) = "(" Or Left$(txt, 1) = "[" Then
            FmtFont p.Range, 14, 0, 1   ' (Da ky), [chu ky so]
        ElseIf i = ds.Count And ds.Count > 1 Then
            FmtFont p.Range, 14, 1, 0, 0   ' ho ten nguoi ky
        Else
            SetParaText p, VUpper(txt)
            FmtFont p.Range, 14, 1, 0, 0
            p.Format.KeepWithNext = True
        End If
    Next i
    If ds.Count = 1 Then CanhBao U("Kh\u1ED1i ch\u1EEF k\u00FD ch\u01B0a c\u00F3 h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD.")
    If ds.Count > 1 And Not coAnh Then
        Set p = ds(ds.Count)
        If p.Format.SpaceBefore < KHOANG_KY Then p.Format.SpaceBefore = KHOANG_KY
    End If
    Ghi U("Ch\u1EEF k\u00FD: quy\u1EC1n h\u1EA1n, ch\u1EE9c v\u1EE5 in hoa \u0111\u1EADm c\u1EE1 14; h\u1ECD t\u00EAn \u0111\u1EADm c\u1EE1 14, c\u00E1ch ch\u1EE9c v\u1EE5 t\u1ED1i thi\u1EC3u ") & KHOANG_KY & " pt."
End Sub

' Noi nhan khong nam trong bang
Private Sub B6b_NoiNhanNgoaiBang(ByVal doc As Document, ByVal startPos As Long)
    Dim p As Paragraph, r As Range
    For Each p In doc.Range(startPos, doc.Content.End).Paragraphs
        If Left$(Fold(ParaText(p)), 8) = "NOI NHAN" Then
            Set r = doc.Range(p.Range.Start, doc.Content.End)
            If Not r.Information(wdWithInTable) Then DinhDangNoiNhan r, True
            Exit Sub
        End If
    Next p
End Sub

'------------------------------------------------------------------------------
' B7. So trang
'------------------------------------------------------------------------------
Private Sub B7_SoTrang(ByVal doc As Document)
    Dim ghiChu As String
    If DatSoTrang(doc, ghiChu) Then
        Ghi U("S\u1ED1 trang: gi\u1EEFa l\u1EC1 tr\u00EAn, c\u1EE1 14, kh\u00F4ng hi\u1EC7n \u1EDF trang \u0111\u1EA7u.")
    ElseIf Len(ghiChu) > 0 Then
        CanhBao ghiChu
    End If
End Sub

'------------------------------------------------------------------------------
' B8. Don khoang trang thua trong phan noi dung
'------------------------------------------------------------------------------
Private Sub B8_DonDep(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long)
    Dim body As Range
    If endPos <= startPos Then Exit Sub
    Set body = doc.Range(startPos, endPos)
    ' 2-3 khoang trang lien nhau -> 1 (giu khoang trong dai de dien so, ngay)
    ThayThe body.Duplicate, "([! ]) {2,3}([! ])", "\1 \2", True
    ThayThe body.Duplicate, " {1,}([,;:\)\?\!])", "\1", True
    ThayThe body.Duplicate, " {1,}(.)([!.])", "\1\2", True
    ThayThe body.Duplicate, "\( {1,}", "(", True
    Ghi U("D\u1ECDn kho\u1EA3ng tr\u1EAFng th\u1EEBa, kho\u1EA3ng tr\u1EAFng tr\u01B0\u1EDBc d\u1EA5u c\u00E2u trong ph\u1EA7n n\u1ED9i dung.")
End Sub

Public Sub ThayThe(ByVal r As Range, ByVal tim As String, ByVal thay As String, ByVal wild As Boolean)
    On Error Resume Next
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = tim
        .Replacement.text = thay
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = wild
        .Execute Replace:=wdReplaceAll
    End With
End Sub

'------------------------------------------------------------------------------
' Hoan tac lan chuan hoa gan nhat
'------------------------------------------------------------------------------
Public Sub HoanTac()
    If Documents.Count = 0 Then Exit Sub
    If Not ActiveDocument.Undo(1) Then
        MsgW U("Kh\u00F4ng c\u00F2n thao t\u00E1c n\u00E0o \u0111\u1EC3 ho\u00E0n t\u00E1c."), vbInformation
    End If
End Sub
