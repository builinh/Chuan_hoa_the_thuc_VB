Attribute VB_Name = "modMau"
'==============================================================================
' Tao van ban mau dung the thuc va chen cac khoi (phan dau, chu ky, noi nhan)
'==============================================================================
Option Explicit

Private m_Doc As Document
Private m_DungDoanCuoi As Boolean

' Danh muc mau: ma|Ten hien thi|Ten loai (rong = cong van)|Viet tat
Public Function DanhMucMau() As Variant
    DanhMucMau = Array( _
        U("CV|C\u00F4ng v\u0103n||"), _
        U("QD|Quy\u1EBFt \u0111\u1ECBnh (c\u00E1 bi\u1EC7t)|QUY\u1EBET \u0110\u1ECANH|Q\u0110"), _
        U("QDBH|Quy\u1EBFt \u0111\u1ECBnh ban h\u00E0nh Quy ch\u1EBF/Quy \u0111\u1ECBnh|QUY\u1EBET \u0110\u1ECANH|Q\u0110"), _
        U("TTR|T\u1EDD tr\u00ECnh|T\u1EDC TR\u00CCNH|TTr"), _
        U("BC|B\u00E1o c\u00E1o|B\u00C1O C\u00C1O|BC"), _
        U("TB|Th\u00F4ng b\u00E1o|TH\u00D4NG B\u00C1O|TB"), _
        U("KH|K\u1EBF ho\u1EA1ch|K\u1EBE HO\u1EA0CH|KH"), _
        U("GM|Gi\u1EA5y m\u1EDDi|GI\u1EA4Y M\u1EDCI|GM"), _
        U("BB|Bi\u00EAn b\u1EA3n|BI\u00CAN B\u1EA2N|BB"), _
        U("HD|H\u01B0\u1EDBng d\u1EABn|H\u01AF\u1EDANG D\u1EAAN|HD"))
End Function

Private Function MauField(ByVal ma As String, ByVal idx As Long) As String
    Dim ds As Variant, i As Long, a() As String
    ds = DanhMucMau()
    For i = LBound(ds) To UBound(ds)
        a = Split(ds(i), "|")
        If a(0) = ma Then MauField = a(idx): Exit Function
    Next i
End Function

'------------------------------------------------------------------------------
' Thiet lap trang, kieu chu mac dinh cho van ban moi
'------------------------------------------------------------------------------
Public Sub ThietLapVanBan(ByVal doc As Document)
    With doc.PageSetup
        .Orientation = wdOrientPortrait
        .PageWidth = MillimetersToPoints(210)
        .PageHeight = MillimetersToPoints(297)
        .TopMargin = MillimetersToPoints(20)
        .BottomMargin = MillimetersToPoints(20)
        .LeftMargin = MillimetersToPoints(30)
        .RightMargin = MillimetersToPoints(15)
        .HeaderDistance = MillimetersToPoints(10)
        .FooterDistance = MillimetersToPoints(10)
    End With
    With doc.Styles(wdStyleNormal)
        .Font.Name = FONT_VB
        .Font.size = CoChuNoiDung()
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .LanguageID = wdVietnamese
    End With
End Sub

'------------------------------------------------------------------------------
' Tao van ban mau theo ma (CV, QD, TTR, ...)
'------------------------------------------------------------------------------
Public Function TaoMau(ByVal ma As String) As Document
    Dim doc As Document, tenLoai As String, vt As String, t As Table, p As Paragraph
    Dim ghiChu As String

    Application.ScreenUpdating = False
    Set doc = Documents.Add
    Set m_Doc = doc
    ThietLapVanBan doc
    tenLoai = MauField(ma, 2)
    vt = MauField(ma, 3)

    Set t = TaoBangDau(doc, doc.Range(0, 0), vt, (Len(tenLoai) = 0), U("[tr\u00EDch y\u1EBFu n\u1ED9i dung c\u00F4ng v\u0103n]"))
    m_DungDoanCuoi = True

    If Len(tenLoai) > 0 Then
        Set p = AddP(tenLoai, 14, True, False, wdAlignParagraphCenter, 0, 12)
        p.Format.KeepWithNext = True
        Set p = AddP(TrichYeuMau(ma), 14, True, False, wdAlignParagraphCenter)
        p.Format.KeepWithNext = True
        ChenDuongKe(p, UocLuongDoRong(ParaText(p), 14, True) * 0.4).Format.SpaceAfter = 6
    End If

    NoiDungMau ma

    AddP "", 14, False, False, wdAlignParagraphLeft
    If ma = "BB" Then
        TaoBangKyBienBan doc
    Else
        TaoBangChuKy doc, NoiNhanMau(ma)
    End If
    If ma = "QDBH" Then PhuLucQuyChe

    DatSoTrang doc, ghiChu
    ToVangChoTrong doc
    doc.Paragraphs(1).Range.Select
    Selection.Collapse wdCollapseStart
    Application.ScreenUpdating = True
    Set TaoMau = doc
End Function

Private Function TrichYeuMau(ByVal ma As String) As String
    Select Case ma
        Case "QDBH": TrichYeuMau = U("Ban h\u00E0nh [Quy ch\u1EBF ...]")
        Case "GM": TrichYeuMau = U("[D\u1EF1 cu\u1ED9c h\u1ECDp ...]")
        Case "BB": TrichYeuMau = U("[Cu\u1ED9c h\u1ECDp ...]")
        Case "BC": TrichYeuMau = U("[K\u1EBFt qu\u1EA3 ...]")
        Case "KH": TrichYeuMau = U("[T\u1ED5 ch\u1EE9c th\u1EF1c hi\u1EC7n ...]")
        Case Else: TrichYeuMau = U("[V\u1EC1 vi\u1EC7c ...]")
    End Select
End Function

Private Function NoiNhanMau(ByVal ma As String) As String
    Dim dv As String
    dv = DonViHienTai()
    If Len(dv) = 0 Then dv = U("[\u0111\u01A1n v\u1ECB]")
    If Len(NguoiSoan()) > 0 Then dv = dv & ", " & NguoiSoan()
    Select Case ma
        Case "QD", "QDBH"
            NoiNhanMau = U("Nh\u01B0 \u0110i\u1EC1u 3|B\u1ED9 tr\u01B0\u1EDFng (\u0111\u1EC3 b/c)|L\u01B0u: VT, ") & dv
        Case "TTR"
            NoiNhanMau = U("Nh\u01B0 tr\u00EAn|L\u01B0u: VT, ") & dv
        Case "GM"
            NoiNhanMau = U("Nh\u01B0 th\u00E0nh ph\u1EA7n m\u1EDDi|L\u01B0u: VT, ") & dv
        Case Else
            NoiNhanMau = U("Nh\u01B0 tr\u00EAn|[...]|L\u01B0u: VT, ") & dv
    End Select
End Function

Private Sub NoiDungMau(ByVal ma As String)
    Dim sz As Single, cq As String, tt As String
    sz = CoChuNoiDung()
    cq = Replace(CfgCoQuan(), "|", " ")
    tt = VUpper(CfgThuTruong())
    Select Case ma
        Case "CV"
            KinhGui U("[T\u00EAn c\u01A1 quan, t\u1ED5 ch\u1EE9c, c\u00E1 nh\u00E2n nh\u1EADn v\u0103n b\u1EA3n]")
            Body U("[N\u1ED9i dung c\u00F4ng v\u0103n ...].")
            Body U("Tr\u00E2n tr\u1ECDng./.")
        Case "QD", "QDBH"
            AddP(tt & " " & VUpper(cq), sz, True, False, wdAlignParagraphCenter, 0, 12, 6).Format.KeepWithNext = True
            Body U("C\u0103n c\u1EE9 [v\u0103n b\u1EA3n quy \u0111\u1ECBnh ch\u1EE9c n\u0103ng, nhi\u1EC7m v\u1EE5, quy\u1EC1n h\u1EA1n v\u00E0 c\u01A1 c\u1EA5u t\u1ED5 ch\u1EE9c c\u1EE7a ") & _
                CfgTenThuong() & "];", True
            Body U("C\u0103n c\u1EE9 [...];"), True
            Body U("Theo \u0111\u1EC1 ngh\u1ECB c\u1EE7a [Th\u1EE7 tr\u01B0\u1EDFng \u0111\u01A1n v\u1ECB ch\u1EE7 tr\u00EC so\u1EA1n th\u1EA3o]."), True
            AddP(U("QUY\u1EBET \u0110\u1ECANH:"), sz, True, False, wdAlignParagraphCenter, 0, 6, 6).Format.KeepWithNext = True
            If ma = "QDBH" Then
                Body U("\u0110i\u1EC1u 1. Ban h\u00E0nh k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh n\u00E0y [Quy ch\u1EBF ...]."), False, U("\u0110i\u1EC1u 1.")
            Else
                Body U("\u0110i\u1EC1u 1. [N\u1ED9i dung quy\u1EBFt \u0111\u1ECBnh ...]."), False, U("\u0110i\u1EC1u 1.")
            End If
            Body U("\u0110i\u1EC1u 2. Quy\u1EBFt \u0111\u1ECBnh n\u00E0y c\u00F3 hi\u1EC7u l\u1EF1c k\u1EC3 t\u1EEB ng\u00E0y k\u00FD."), False, U("\u0110i\u1EC1u 2.")
            Body U("\u0110i\u1EC1u 3. [Ch\u00E1nh V\u0103n ph\u00F2ng, Th\u1EE7 tr\u01B0\u1EDFng c\u00E1c \u0111\u01A1n v\u1ECB v\u00E0 c\u00E1 nh\u00E2n c\u00F3 li\u00EAn quan] ") & _
                U("ch\u1ECBu tr\u00E1ch nhi\u1EC7m thi h\u00E0nh Quy\u1EBFt \u0111\u1ECBnh n\u00E0y./."), False, U("\u0110i\u1EC1u 3.")
        Case "TTR"
            KinhGui U("[B\u1ED9 tr\u01B0\u1EDFng B\u1ED9 Khoa h\u1ECDc v\u00E0 C\u00F4ng ngh\u1EC7]")
            Body U("[S\u1EF1 c\u1EA7n thi\u1EBFt, c\u0103n c\u1EE9 \u0111\u1EC1 xu\u1EA5t ...].")
            Body U("[N\u1ED9i dung \u0111\u1EC1 xu\u1EA5t ...].")
            Body CfgTenThuong() & U(" k\u00EDnh tr\u00ECnh [B\u1ED9 tr\u01B0\u1EDFng] xem x\u00E9t, quy\u1EBFt \u0111\u1ECBnh./.")
        Case "BC"
            Body U("I. [T\u00CCNH H\u00CCNH, K\u1EBET QU\u1EA2 TH\u1EF0C HI\u1EC6N]"), False, "*"
            Body "[...]."
            Body U("II. [T\u1ED2N T\u1EA0I, H\u1EA0N CH\u1EBE V\u00C0 NGUY\u00CAN NH\u00C2N]"), False, "*"
            Body "[...]."
            Body U("III. [PH\u01AF\u01A0NG H\u01AF\u1EDANG, NHI\u1EC6M V\u1EE4, KI\u1EBEN NGH\u1ECA]"), False, "*"
            Body "[...]./."
        Case "TB"
            Body U("[N\u1ED9i dung th\u00F4ng b\u00E1o ...].")
            Body CfgTenThuong() & U(" th\u00F4ng b\u00E1o \u0111\u1EC3 [c\u00E1c \u0111\u01A1n v\u1ECB, c\u00E1 nh\u00E2n] bi\u1EBFt, th\u1EF1c hi\u1EC7n./.")
        Case "KH"
            Body U("I. M\u1EE4C \u0110\u00CDCH, Y\u00CAU C\u1EA6U"), False, "*"
            Body U("1. M\u1EE5c \u0111\u00EDch: [...].")
            Body U("2. Y\u00EAu c\u1EA7u: [...].")
            Body U("II. N\u1ED8I DUNG"), False, "*"
            Body "[...]."
            Body U("III. T\u1ED4 CH\u1EE8C TH\u1EF0C HI\u1EC6N"), False, "*"
            Body U("[Ph\u00E2n c\u00F4ng nhi\u1EC7m v\u1EE5, ti\u1EBFn \u0111\u1ED9, kinh ph\u00ED ...]./.")
        Case "GM"
            Body CfgTenThuong() & U(" tr\u00E2n tr\u1ECDng k\u00EDnh m\u1EDDi: [th\u00E0nh ph\u1EA7n m\u1EDDi].")
            Body U("T\u1EDBi d\u1EF1: [n\u1ED9i dung cu\u1ED9c h\u1ECDp].")
            Body U("Th\u1EDDi gian: [... gi\u1EDD ..., ng\u00E0y ... th\u00E1ng ... n\u0103m ...].")
            Body U("\u0110\u1ECBa \u0111i\u1EC3m: [...].")
            Body U("[\u0110\u1EC1 ngh\u1ECB ... chu\u1EA9n b\u1ECB ...]./.")
        Case "BB"
            Body U("Th\u1EDDi gian b\u1EAFt \u0111\u1EA7u: [...].")
            Body U("\u0110\u1ECBa \u0111i\u1EC3m: [...].")
            Body U("Th\u00E0nh ph\u1EA7n tham d\u1EF1: [...].")
            Body U("Ch\u1EE7 tr\u00EC (ch\u1EE7 t\u1ECDa): [...]; Th\u01B0 k\u00FD (ng\u01B0\u1EDDi ghi bi\u00EAn b\u1EA3n): [...].")
            Body U("N\u1ED9i dung (theo di\u1EC5n bi\u1EBFn cu\u1ED9c h\u1ECDp): [...].")
            Body U("Cu\u1ED9c h\u1ECDp k\u1EBFt th\u00FAc v\u00E0o [... gi\u1EDD ...], ng\u00E0y [...] th\u00E1ng [...] n\u0103m [...]./.")
        Case "HD"
            Body U("C\u0103n c\u1EE9 [...];"), True
            Body CfgTenThuong() & U(" h\u01B0\u1EDBng d\u1EABn [...] nh\u01B0 sau:")
            Body "1. [...]."
            Body "2. [...]./."
    End Select
End Sub

'------------------------------------------------------------------------------
' Bang phan dau: co quan | Quoc hieu - Tieu ngu ; So ky hieu (V/v) | dia danh, ngay thang
'------------------------------------------------------------------------------
Public Function TaoBangDau(ByVal doc As Document, ByVal r As Range, ByVal vietTatLoai As String, _
                           ByVal laCongVan As Boolean, ByVal trichYeuCV As String) As Table
    Dim t As Table, c As Cell, i As Long, kh As String, p As Paragraph, a() As String
    Dim wL As Single, wR As Single, maxW As Single, w As Single, cq As String

    Set t = doc.Tables.Add(r, 2, 2)
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    t.TopPadding = 0
    t.BottomPadding = 0
    t.LeftPadding = 0
    t.RightPadding = 0
    ' Cot trai 70 mm, cot phai 100 mm (lan le trai 5 mm de Quoc hieu co 13 nam tren 1 dong)
    wL = MillimetersToPoints(70)
    wR = MillimetersToPoints(100)
    t.Rows.LeftIndent = -MillimetersToPoints(5)
    t.Columns(1).Width = wL
    t.Columns(2).Width = wR

    ' --- O (1,1): co quan chu quan, co quan ban hanh
    Set c = t.Cell(1, 1)
    cq = ""
    If Len(Trim$(CfgChuQuan())) > 0 Then cq = VUpper(Replace(CfgChuQuan(), "|", vbCr)) & vbCr
    cq = cq & VUpper(Replace(CfgCoQuan(), "|", vbCr))
    c.Range.text = cq
    For i = 1 To c.Range.Paragraphs.Count
        Set p = c.Range.Paragraphs(i)
        FmtPara p, wdAlignParagraphCenter
        If i = 1 And Len(Trim$(CfgChuQuan())) > 0 Then
            FmtFont p.Range, 13, 0, 0, 0
        Else
            FmtFont p.Range, 13, 1, 0, 0
            w = UocLuongDoRong(ParaText(p), 13, True)
            If w > maxW Then maxW = w
        End If
    Next i
    ChenDuongKe c.Range.Paragraphs(c.Range.Paragraphs.Count), maxW * 0.4

    ' --- O (1,2): Quoc hieu, Tieu ngu
    Set c = t.Cell(1, 2)
    c.Range.text = TxtQuocHieu() & vbCr & TxtTieuNgu()
    FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter
    FmtFont c.Range.Paragraphs(1).Range, 13, 1, 0, 0
    FmtPara c.Range.Paragraphs(2), wdAlignParagraphCenter
    FmtFont c.Range.Paragraphs(2).Range, 14, 1, 0, 0
    ChenDuongKe c.Range.Paragraphs(2), DoRongChu(c.Range.Paragraphs(2))

    ' --- O (2,1): So, ky hieu (+ V/v voi cong van)
    Set c = t.Cell(2, 1)
    If laCongVan Then
        kh = CfgVietTat()
        If Len(DonViHienTai()) > 0 Then kh = kh & "-" & DonViHienTai()
    Else
        kh = vietTatLoai & "-" & CfgVietTat()
    End If
    If laCongVan Then
        c.Range.text = U("S\u1ED1:") & Space$(6) & "/" & kh & vbCr & ChuanVv(trichYeuCV)
    Else
        c.Range.text = U("S\u1ED1:") & Space$(6) & "/" & kh
    End If
    For i = 1 To c.Range.Paragraphs.Count
        FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter, 6
        FmtFont c.Range.Paragraphs(i).Range, 13, 0, 0, 0
    Next i

    ' --- O (2,2): dia danh, ngay thang nam
    Set c = t.Cell(2, 2)
    c.Range.text = NgayThangTheoThuc(CfgDiaDanh())
    FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter, 6
    FmtFont c.Range.Paragraphs(1).Range, 14, 0, 1, 0

    Set TaoBangDau = t
End Function

'------------------------------------------------------------------------------
' Bang chu ky: Noi nhan | quyen han, chuc vu, ho ten
'------------------------------------------------------------------------------
Public Function TaoBangChuKy(ByVal doc As Document, ByVal noiNhan As String, Optional ByVal r As Range) As Table
    Dim t As Table, c As Cell, a() As String, i As Long, s As String, ten As String
    If r Is Nothing Then Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    Set t = doc.Tables.Add(r, 1, 2)
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    t.LeftPadding = 0
    t.RightPadding = 0
    t.Columns(1).Width = MillimetersToPoints(80)
    t.Columns(2).Width = MillimetersToPoints(85)

    ' Noi nhan
    a = Split(noiNhan, "|")
    s = U("N\u01A1i nh\u1EADn:")
    For i = 0 To UBound(a)
        s = s & vbCr & ChuanDongNoiNhan(a(i), i = UBound(a))
    Next i
    t.Cell(1, 1).Range.text = s
    For i = 1 To t.Cell(1, 1).Range.Paragraphs.Count
        FmtPara t.Cell(1, 1).Range.Paragraphs(i), wdAlignParagraphLeft
        If i = 1 Then
            FmtFont t.Cell(1, 1).Range.Paragraphs(i).Range, 12, 1, 1, 0
        Else
            FmtFont t.Cell(1, 1).Range.Paragraphs(i).Range, 11, 0, 0, 0
        End If
    Next i

    ' Chu ky
    ten = NguoiKy()
    If Len(ten) = 0 Then ten = U("[H\u1ECD v\u00E0 t\u00EAn]")
    a = Split(DongChucVuKy(), "|")
    s = Join(a, vbCr) & vbCr & vbCr & vbCr & vbCr & vbCr & ten
    Set c = t.Cell(1, 2)
    c.Range.text = s
    For i = 1 To c.Range.Paragraphs.Count
        FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(i).Range, 14, 1, 0, 0
        If i <= UBound(a) + 1 Then c.Range.Paragraphs(i).Format.KeepWithNext = True
    Next i
    Set TaoBangChuKy = t
End Function

' Bien ban: chu ky thu ky (trai) va chu tri (phai), noi nhan ben duoi
Private Sub TaoBangKyBienBan(ByVal doc As Document)
    Dim t As Table, c As Cell, i As Long, j As Long
    Set t = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, 1, 2)
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    t.Cell(1, 1).Range.text = U("TH\u01AF K\u00DD") & vbCr & U("(Ch\u1EEF k\u00FD)") & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
    t.Cell(1, 2).Range.text = U("CH\u1EE6 TR\u00CC") & vbCr & U("(Ch\u1EEF k\u00FD)") & vbCr & vbCr & vbCr & vbCr & U("[H\u1ECD v\u00E0 t\u00EAn]")
    For j = 1 To 2
        Set c = t.Cell(1, j)
        For i = 1 To c.Range.Paragraphs.Count
            FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter
            FmtFont c.Range.Paragraphs(i).Range, 14, IIf(i = 2, 0, 1), IIf(i = 2, 1, 0), 0
        Next i
    Next j
    m_DungDoanCuoi = True
    AddP U("N\u01A1i nh\u1EADn:"), 12, True, True, wdAlignParagraphLeft, 0, 12
    AddP ChuanDongNoiNhan("[...]", False), 11, False, False, wdAlignParagraphLeft
    AddP ChuanDongNoiNhan(U("L\u01B0u: VT, ") & IIf(Len(DonViHienTai()) > 0, DonViHienTai(), U("[\u0111\u01A1n v\u1ECB]")), True), _
        11, False, False, wdAlignParagraphLeft
End Sub

' Phu luc: Quy che ban hanh kem theo quyet dinh
Private Sub PhuLucQuyChe()
    Dim p As Paragraph
    m_DungDoanCuoi = True
    Set p = AddP(U("QUY CH\u1EBE"), 14, True, False, wdAlignParagraphCenter)
    p.Format.PageBreakBefore = True
    AddP U("[T\u00EAn quy ch\u1EBF]"), 14, True, False, wdAlignParagraphCenter
    AddP U("(Ban h\u00E0nh k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh s\u1ED1      /Q\u0110-") & CfgVietTat() & U(" ng\u00E0y      th\u00E1ng      n\u0103m ") & Year(Date) & _
        U(" c\u1EE7a ") & ChuThuong(CfgThuTruong()) & " " & CfgTenThuong() & ")", 14, False, True, wdAlignParagraphCenter
    ChenDuongKe doc_LastPara(), 120
    AddP U("Ch\u01B0\u01A1ng I"), 14, True, False, wdAlignParagraphCenter, 0, 6
    AddP U("QUY \u0110\u1ECANH CHUNG"), 14, True, False, wdAlignParagraphCenter, 0, 0, 6
    Body U("\u0110i\u1EC1u 1. Ph\u1EA1m vi \u0111i\u1EC1u ch\u1EC9nh"), False, "*"
    Body "[...]."
    Body U("\u0110i\u1EC1u 2. \u0110\u1ED1i t\u01B0\u1EE3ng \u00E1p d\u1EE5ng"), False, "*"
    Body "[...]."
    AddP U("Ch\u01B0\u01A1ng II"), 14, True, False, wdAlignParagraphCenter, 0, 6
    AddP U("[T\u00CAN CH\u01AF\u01A0NG]"), 14, True, False, wdAlignParagraphCenter, 0, 0, 6
    Body U("\u0110i\u1EC1u 3. [T\u00EAn \u0111i\u1EC1u]"), False, "*"
    Body "[...]./."
End Sub

Private Function doc_LastPara() As Paragraph
    Set doc_LastPara = m_Doc.Paragraphs(m_Doc.Paragraphs.Count)
End Function

'------------------------------------------------------------------------------
' Them doan vao cuoi van ban dang tao
'------------------------------------------------------------------------------
Private Function AddP(ByVal txt As String, ByVal size As Single, ByVal bold As Boolean, ByVal italic As Boolean, _
                      ByVal align As WdParagraphAlignment, Optional ByVal firstIndent As Single = 0, _
                      Optional ByVal before As Single = 0, Optional ByVal after As Single = 0) As Paragraph
    Dim p As Paragraph
    Set p = m_Doc.Paragraphs(m_Doc.Paragraphs.Count)
    If Not m_DungDoanCuoi Or p.Range.Information(wdWithInTable) Then
        m_Doc.Content.InsertParagraphAfter
        Set p = m_Doc.Paragraphs(m_Doc.Paragraphs.Count)
    End If
    m_DungDoanCuoi = False
    ClearBorders p
    p.Range.InsertBefore txt
    Set p = m_Doc.Paragraphs(m_Doc.Paragraphs.Count)
    FmtPara p, align, before, after, firstIndent
    FmtFont p.Range, size, IIf(bold, 1, 0), IIf(italic, 1, 0), 0
    p.Format.KeepWithNext = False
    p.Format.PageBreakBefore = False
    Set AddP = p
End Function

' Doan noi dung: can deu, lui dau dong, cach doan 6 pt; nghieng=True cho can cu;
' dam = phan dau in dam ("Dieu 1.") hoac "*" de in dam ca doan
Private Sub Body(ByVal txt As String, Optional ByVal nghieng As Boolean = False, Optional ByVal dam As String = "")
    Dim p As Paragraph, r As Range, gd As Single
    gd = GianDong()
    Set p = AddP(txt, CoChuNoiDung(), (dam = "*"), nghieng, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6)
    If gd > 1 Then
        p.Format.LineSpacingRule = wdLineSpaceMultiple
        p.Format.LineSpacing = LinesToPoints(gd)
    End If
    If Len(dam) > 0 And dam <> "*" Then
        Set r = p.Range.Duplicate
        r.SetRange p.Range.Start, p.Range.Start + Len(dam)
        r.Font.bold = True
    End If
End Sub

Private Sub KinhGui(ByVal noiGui As String)
    AddP U("K\u00EDnh g\u1EEDi: ") & noiGui & ".", CoChuNoiDung(), False, False, wdAlignParagraphCenter, 0, 12, 12
End Sub

Public Function ChuThuong(ByVal s As String) As String
    ChuThuong = ChuHoaDau(LCase$(s))
End Function

Public Function ChuHoaDau(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    ChuHoaDau = UCase$(Left$(s, 1)) & Mid$(s, 2)
End Function

' To vang cac cho can dien [ ... ]
Public Sub ToVangChoTrong(ByVal doc As Document)
    Dim r As Range
    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            r.HighlightColorIndex = wdYellow
            r.Collapse wdCollapseEnd
        Loop
    End With
End Sub

'------------------------------------------------------------------------------
' Chen cac khoi vao van ban dang mo
'------------------------------------------------------------------------------
Public Sub ChenPhanDau(ByVal laCongVan As Boolean)
    Dim doc As Document, r As Range, ur As UndoRecord
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If Not TimBangDau(doc) Is Nothing Then
        If MsgW(U("V\u0103n b\u1EA3n \u0111\u00E3 c\u00F3 ph\u1EA7n \u0111\u1EA7u (Qu\u1ED1c hi\u1EC7u). V\u1EABn ch\u00E8n th\u00EAm ph\u1EA7n \u0111\u1EA7u m\u1EDBi?"), vbYesNo Or vbQuestion) <> vbYes Then Exit Sub
    End If
    Set ur = Application.UndoRecord
    ur.StartCustomRecord U("Ch\u00E8n ph\u1EA7n \u0111\u1EA7u")
    doc.Range(0, 0).InsertParagraphBefore
    Set r = doc.Range(0, 0)
    TaoBangDau doc, r, IIf(laCongVan, "", U("Q\u0110")), laCongVan, U("[tr\u00EDch y\u1EBFu]")
    ToVangChoTrong doc
    ur.EndCustomRecord
End Sub

Public Sub ChenChuKy()
    Dim doc As Document, r As Range, ur As UndoRecord
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Set ur = Application.UndoRecord
    ur.StartCustomRecord U("Ch\u00E8n kh\u1ED1i ch\u1EEF k\u00FD")
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    If r.Information(wdWithInTable) Then
        MsgW U("H\u00E3y \u0111\u1EB7t con tr\u1ECF ra ngo\u00E0i b\u1EA3ng r\u1ED3i ch\u00E8n kh\u1ED1i ch\u1EEF k\u00FD."), vbExclamation
        ur.EndCustomRecord
        Exit Sub
    End If
    r.InsertParagraphBefore
    Set r = doc.Range(r.Start, r.Start)
    TaoBangChuKy doc, NoiNhanMau("CV"), r
    ToVangChoTrong doc
    ur.EndCustomRecord
End Sub

Public Sub ChenSoTrang()
    Dim ghiChu As String
    If Documents.Count = 0 Then Exit Sub
    If DatSoTrang(ActiveDocument, ghiChu) Then
        MsgW U("\u0110\u00E3 \u0111\u00E1nh s\u1ED1 trang \u1EDF gi\u1EEFa l\u1EC1 tr\u00EAn, kh\u00F4ng hi\u1EC7n \u1EDF trang \u0111\u1EA7u."), vbInformation
    Else
        MsgW ghiChu, vbExclamation
    End If
End Sub
