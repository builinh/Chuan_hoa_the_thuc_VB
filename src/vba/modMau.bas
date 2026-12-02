Attribute VB_Name = "modMau"
'==============================================================================
' Tạo văn bản mẫu đúng thể thức và chèn các khối (phần đầu, chữ ký, nơi nhận)
'==============================================================================
Option Explicit

Private m_Doc As Document
Private m_DungDoanCuoi As Boolean
Private m_OvChuQuan As String   ' ghi đè phần đầu cho phiếu trình của đơn vị
Private m_OvCoQuan As String
Private m_OvVietTat As String

' Danh mục mẫu: mã|Tên hiển thị|Tên loại (rỗng = công văn)|Viết tắt
Public Function DanhMucMau() As Variant
    DanhMucMau = Array( _
        "CV|Công văn||", _
        "QD|Quyết định (cá biệt)|QUYẾT ĐỊNH|QĐ", _
        "QDBH|Quyết định ban hành Quy chế/Quy định|QUYẾT ĐỊNH|QĐ", _
        "TTR|Tờ trình|TỜ TRÌNH|TTr", _
        "BC|Báo cáo|BÁO CÁO|BC", _
        "TB|Thông báo|THÔNG BÁO|TB", _
        "KH|Kế hoạch|KẾ HOẠCH|KH", _
        "GM|Giấy mời|GIẤY MỜI|GM", _
        "BB|Biên bản|BIÊN BẢN|BB", _
        "HD|Hướng dẫn|HƯỚNG DẪN|HD", _
        "PTR|Phiếu trình giải quyết công việc|PHIẾU TRÌNH GIẢI QUYẾT CÔNG VIỆC|PTr", _
        "PTD|Phiếu trình của đơn vị (theo đơn vị soạn đang chọn)|PHIẾU TRÌNH GIẢI QUYẾT CÔNG VIỆC|PTr")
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
' Thiết lập trang, kiểu chữ mặc định cho văn bản mới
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
' Tạo văn bản mẫu theo mã (CV, QD, TTR, ...)
'------------------------------------------------------------------------------
' Phiếu trình giải quyết công việc (trình Bộ trưởng, Thứ trưởng): đầu phiếu, hộp ý kiến lãnh đạo,
' nội dung tóm tắt, khối ký của đơn vị trình, ý kiến lãnh đạo Văn phòng, nơi nhận
Private Sub TaoPhieuTrinh(ByVal doc As Document, ByVal tenLoai As String)
    Dim sz As Single, p As Paragraph, tb As Table, i As Long, c As Cell, ten As String, cv As Variant
    sz = CoChuNoiDung()
    Set p = AddP(tenLoai, 14, True, False, wdAlignParagraphCenter, 0, 18, 6)
    p.Format.KeepWithNext = True
    AddP "Kính gửi:", sz, False, False, wdAlignParagraphLeft, CentimetersToPoints(3.5), 0, 0
    AddPL "- [Bộ trưởng ...];", sz, CentimetersToPoints(5)
    AddPL "- [Thứ trưởng ...].", sz, CentimetersToPoints(5)
    m_Doc.Paragraphs(m_Doc.Paragraphs.Count).Format.SpaceAfter = 12
    Body "- Vấn đề trình: [Kính trình ... xem xét, ... về ...]."
    Body "- Tài liệu kèm theo:"
    For i = 1 To 3
        AddPL i & ". [Tên tài liệu " & i & "]" & IIf(i = 3, ".", ";"), sz, CentimetersToPoints(1.27)
    Next i
    AddP "", 6, False, False, wdAlignParagraphLeft
    HopYKien "Ý kiến chỉ đạo, phê duyệt của [Bộ trưởng]", 130
    AddP "", 6, False, False, wdAlignParagraphLeft   ' đoạn ngăn giữa hai hộp (hai bảng liền nhau sẽ bị gộp)
    AddP "", 6, False, False, wdAlignParagraphLeft
    HopYKien "Ý kiến chỉ đạo, phê duyệt của [Thứ trưởng ...]", 110

    Set p = AddP("1. Tóm tắt nội dung công việc", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6)
    p.Format.PageBreakBefore = True
    p.Format.KeepWithNext = True
    AddP("1.1. Căn cứ giao và thực hiện công việc", sz, True, True, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body "[Căn cứ pháp lý, nhiệm vụ được giao ...]."
    AddP("1.2. Quá trình thực hiện công việc", sz, True, True, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body "[Ngày ..., ... đã ...]."
    AddP("1.3. Dự kiến kết quả, sản phẩm đầu ra", sz, True, True, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body "[...]."
    AddP("2. Ý kiến của các đơn vị liên quan:", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body "[...]."
    AddP("3. Ý kiến của đơn vị trình:", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body CfgTenThuong() & " [cam kết chịu trách nhiệm về tính đầy đủ, chính xác của các tài liệu trong hồ sơ ...]."
    Body "Trân trọng cảm ơn sự quan tâm, chỉ đạo của [Bộ trưởng và Thứ trưởng]./."

    ' Khối ký của đơn vị trình: 4 cột chức danh - họ tên (họ tên cách chức danh >= 102 pt)
    AddP "", 6, False, False, wdAlignParagraphLeft
    Set tb = m_Doc.Tables.Add(m_Doc.Paragraphs(m_Doc.Paragraphs.Count).Range, 2, 4)
    tb.Borders.Enable = True
    tb.Rows.AllowBreakAcrossPages = False
    tb.Rows(1).Cells.VerticalAlignment = wdCellAlignVerticalBottom
    cv = Array("CHUYÊN VIÊN", "[TRƯỞNG ĐƠN VỊ]", VUpper(CfgCapPho()), VUpper(CfgThuTruong()))
    For i = 1 To 4
        Set c = tb.Cell(1, i)
        c.Range.text = cv(i - 1) & vbCr & "[Họ và tên]"
        FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(1).Range, 13, 1, 0, 0
        c.Range.Paragraphs(1).Format.KeepWithNext = True
        FmtPara c.Range.Paragraphs(2), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(2).Range, 14, 1, 0, 0
        c.Range.Paragraphs(2).Format.SpaceBefore = KHOANG_KY
    Next i
    Set c = tb.Cell(2, 1)
    c.Merge tb.Cell(2, 4)
    tb.Cell(2, 1).Range.text = "Ý KIẾN CỦA LÃNH ĐẠO VĂN PHÒNG BỘ"
    FmtPara tb.Cell(2, 1).Range.Paragraphs(1), wdAlignParagraphCenter
    FmtFont tb.Cell(2, 1).Range.Paragraphs(1).Range, 14, 1, 0, 0
    tb.Rows(2).HeightRule = wdRowHeightAtLeast
    tb.Rows(2).Height = 100
    m_DungDoanCuoi = True
    AddP "4. Nơi nhận:", 12, True, False, wdAlignParagraphLeft, 0, 6, 0
    Dim nn As Variant
    nn = Array("Như trên", "[Văn phòng Bộ (để p/h)]", "[Thư ký Bộ trưởng]", "Lưu: VT, " & IIf(Len(DonViHienTai()) > 0, DonViHienTai(), "[đơn vị]"))
    For i = 0 To UBound(nn)
        AddP ChuanDongNoiNhan(CStr(nn(i)), i = UBound(nn)), 11, False, False, wdAlignParagraphLeft
    Next i
End Sub

' Tên đầy đủ của đơn vị soạn đang chọn
Private Function TenDonViHienTai() As String
    Dim i As Long
    i = CLng(Val(GetCfg("DonViIdx", "0")))
    TenDonViHienTai = DonViAt(i, 0)
    If Len(TenDonViHienTai) = 0 Then TenDonViHienTai = "[Tên đơn vị]"
End Function

' Chức danh người đứng đầu theo loại đơn vị
Private Function ChucDanhDonVi(ByVal ten As String) As String
    Dim f As String
    f = Fold(ten)
    If Left$(f, 9) = "TRUNG TAM" Then
        ChucDanhDonVi = "GIÁM ĐỐC"
    ElseIf Left$(f, 3) = "BAN" Then
        ChucDanhDonVi = "TRƯỞNG BAN"
    ElseIf Left$(f, 9) = "VAN PHONG" Then
        ChucDanhDonVi = "CHÁNH VĂN PHÒNG"
    ElseIf Left$(f, 9) = "THANH TRA" Then
        ChucDanhDonVi = "CHÁNH THANH TRA"
    Else
        ChucDanhDonVi = "[LÃNH ĐẠO ĐƠN VỊ]"
    End If
End Function

' Phiếu trình của đơn vị (trình Phó Cục trưởng/Cục trưởng): hộp ý kiến chỉ đạo, tóm tắt nội dung,
' ý kiến các đơn vị liên quan, ý kiến đơn vị trình, khối ký 3 cột, nơi nhận
Private Sub TaoPhieuTrinhDonVi(ByVal doc As Document, ByVal tenLoai As String)
    Dim sz As Single, p As Paragraph, tb As Table, i As Long, c As Cell, cv As Variant, nn As Variant, dv As String
    sz = CoChuNoiDung()
    dv = DonViHienTai()
    If Len(dv) = 0 Then dv = "[đơn vị]"
    Set p = AddP(tenLoai, 14, True, False, wdAlignParagraphCenter, 0, 18, 6)
    p.Format.KeepWithNext = True
    AddP("Kính gửi: [Phó Cục trưởng ...]", sz, True, False, wdAlignParagraphCenter, 0, 0, 12).Format.KeepWithNext = True
    Body "- Vấn đề trình: [Xem xét, ký ... / cho ý kiến về ...]."
    Body "- Tài liệu kèm theo:"
    For i = 1 To 3
        AddPL i & ". [Tên tài liệu " & i & "]" & IIf(i = 3, ".", ";"), sz, CentimetersToPoints(1.27)
    Next i
    AddP "", 6, False, False, wdAlignParagraphLeft
    HopYKien "Ý kiến chỉ đạo, phê duyệt của [PCT. ...]", 130
    AddP "", 6, False, False, wdAlignParagraphLeft
    AddP("1. Tóm tắt nội dung công việc", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 6, 6).Format.KeepWithNext = True
    Body "[Căn cứ giao nhiệm vụ, quá trình thực hiện, kết quả đạt được ...]."
    AddP("2. Ý kiến của các đơn vị liên quan", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body "[Không có / ...]."
    AddP("3. Ý kiến của đơn vị trình", sz, True, False, wdAlignParagraphJustify, CentimetersToPoints(1.27), 0, 6).Format.KeepWithNext = True
    Body TenDonViHienTai() & " kính trình [Phó Cục trưởng ...] [xem xét, ký ...]."
    Body "Trân trọng cảm ơn sự quan tâm, chỉ đạo của [Phó Cục trưởng]./."

    AddP "", 6, False, False, wdAlignParagraphLeft
    Set tb = m_Doc.Tables.Add(m_Doc.Paragraphs(m_Doc.Paragraphs.Count).Range, 1, 3)
    tb.Borders.Enable = True
    tb.Rows.AllowBreakAcrossPages = False
    tb.Rows(1).Cells.VerticalAlignment = wdCellAlignVerticalBottom
    cv = Array("CHUYÊN VIÊN", "TRƯỞNG PHÒNG", ChucDanhDonVi(TenDonViHienTai()))
    For i = 1 To 3
        Set c = tb.Cell(1, i)
        c.Range.text = cv(i - 1) & vbCr & "[Họ và tên]"
        FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(1).Range, 13, 1, 0, 0
        c.Range.Paragraphs(1).Format.KeepWithNext = True
        FmtPara c.Range.Paragraphs(2), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(2).Range, 14, 1, 0, 0
        c.Range.Paragraphs(2).Format.SpaceBefore = KHOANG_KY
    Next i
    m_DungDoanCuoi = True
    AddP "4. Nơi nhận:", 12, True, False, wdAlignParagraphLeft, 0, 6, 0
    nn = Array("Như trên", "Lưu: VT, " & dv)
    For i = 0 To UBound(nn)
        AddP ChuanDongNoiNhan(CStr(nn(i)), i = UBound(nn)), 11, False, False, wdAlignParagraphLeft
    Next i
End Sub

' Đoạn danh sách (căn trái, lùi trái)
Private Sub AddPL(ByVal txt As String, ByVal size As Single, ByVal leftIndent As Single)
    Dim p As Paragraph
    Set p = AddP(txt, size, False, False, wdAlignParagraphLeft, 0, 0, 0)
    p.Format.LeftIndent = leftIndent
End Sub

' Hộp có viền, chứa tiêu đề ý kiến chỉ đạo (để lãnh đạo ghi tay hoặc ký duyệt)
Private Sub HopYKien(ByVal tieuDe As String, ByVal cao As Single)
    Dim t As Table
    Set t = m_Doc.Tables.Add(m_Doc.Paragraphs(m_Doc.Paragraphs.Count).Range, 1, 1)
    t.Borders.Enable = True
    t.Rows.AllowBreakAcrossPages = False
    t.Rows(1).HeightRule = wdRowHeightAtLeast
    t.Rows(1).Height = cao
    t.Cell(1, 1).Range.text = tieuDe
    FmtPara t.Cell(1, 1).Range.Paragraphs(1), wdAlignParagraphCenter, 3, 3
    FmtFont t.Cell(1, 1).Range.Paragraphs(1).Range, 14, 1, 0, 0
    m_DungDoanCuoi = True
End Sub

Public Function TaoMau(ByVal ma As String) As Document
    Dim doc As Document, tenLoai As String, vt As String, t As Table, p As Paragraph
    Dim ghiChu As String

    Application.ScreenUpdating = False
    Set doc = Documents.Add
    Set m_Doc = doc
    ThietLapVanBan doc
    tenLoai = MauField(ma, 2)
    vt = MauField(ma, 3)

    m_OvChuQuan = "": m_OvCoQuan = "": m_OvVietTat = ""
    If ma = "PTD" Then
        m_OvChuQuan = Replace(CfgCoQuan(), "|", " ")
        m_OvCoQuan = TenDonViHienTai()
        m_OvVietTat = DonViHienTai()
        If Len(m_OvVietTat) = 0 Then m_OvVietTat = CfgVietTat()
    End If
    Set t = TaoBangDau(doc, doc.Range(0, 0), vt, (Len(tenLoai) = 0), "[trích yếu nội dung công văn]")
    m_OvChuQuan = "": m_OvCoQuan = "": m_OvVietTat = ""
    m_DungDoanCuoi = True

    If ma = "PTR" Or ma = "PTD" Then
        If ma = "PTD" Then TaoPhieuTrinhDonVi doc, tenLoai Else TaoPhieuTrinh doc, tenLoai
        DatSoTrang doc, ghiChu
        ToVangChoTrong doc
        doc.Paragraphs(1).Range.Select
        Selection.Collapse wdCollapseStart
        Application.ScreenUpdating = True
        Set TaoMau = doc
        Exit Function
    End If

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
        Case "QDBH": TrichYeuMau = "Ban hành [Quy chế ...]"
        Case "GM": TrichYeuMau = "[Dự cuộc họp ...]"
        Case "BB": TrichYeuMau = "[Cuộc họp ...]"
        Case "BC": TrichYeuMau = "[Kết quả ...]"
        Case "KH": TrichYeuMau = "[Tổ chức thực hiện ...]"
        Case Else: TrichYeuMau = "[Về việc ...]"
    End Select
End Function

Private Function NoiNhanMau(ByVal ma As String) As String
    Dim dv As String
    dv = DonViHienTai()
    If Len(dv) = 0 Then dv = "[đơn vị]"
    If Len(NguoiSoan()) > 0 Then dv = dv & ", " & NguoiSoan()
    Select Case ma
        Case "QD", "QDBH"
            NoiNhanMau = "Như Điều 3|Bộ trưởng (để b/c)|Lưu: VT, " & dv
        Case "TTR"
            NoiNhanMau = "Như trên|Lưu: VT, " & dv
        Case "GM"
            NoiNhanMau = "Như thành phần mời|Lưu: VT, " & dv
        Case Else
            NoiNhanMau = "Như trên|[...]|Lưu: VT, " & dv
    End Select
End Function

Private Sub NoiDungMau(ByVal ma As String)
    Dim sz As Single, cq As String, tt As String
    sz = CoChuNoiDung()
    cq = Replace(CfgCoQuan(), "|", " ")
    tt = VUpper(CfgThuTruong())
    Select Case ma
        Case "CV"
            KinhGui "[Tên cơ quan, tổ chức, cá nhân nhận văn bản]"
            Body "[Nội dung công văn ...]."
            Body "Trân trọng./."
        Case "QD", "QDBH"
            AddP(tt & " " & VUpper(cq), sz, True, False, wdAlignParagraphCenter, 0, 12, 6).Format.KeepWithNext = True
            Body "Căn cứ [văn bản quy định chức năng, nhiệm vụ, quyền hạn và cơ cấu tổ chức của " & _
                CfgTenThuong() & "];", True
            Body "Căn cứ [...];", True
            Body "Theo đề nghị của [Thủ trưởng đơn vị chủ trì soạn thảo].", True
            AddP("QUYẾT ĐỊNH:", sz, True, False, wdAlignParagraphCenter, 0, 6, 6).Format.KeepWithNext = True
            If ma = "QDBH" Then
                Body "Điều 1. Ban hành kèm theo Quyết định này [Quy chế ...].", False, "Điều 1."
            Else
                Body "Điều 1. [Nội dung quyết định ...].", False, "Điều 1."
            End If
            Body "Điều 2. Quyết định này có hiệu lực kể từ ngày ký.", False, "Điều 2."
            Body "Điều 3. [Chánh Văn phòng, Thủ trưởng các đơn vị và cá nhân có liên quan] " & _
                "chịu trách nhiệm thi hành Quyết định này./.", False, "Điều 3."
        Case "TTR"
            KinhGui "[Bộ trưởng Bộ Khoa học và Công nghệ]"
            Body "[Sự cần thiết, căn cứ đề xuất ...]."
            Body "[Nội dung đề xuất ...]."
            Body CfgTenThuong() & " kính trình [Bộ trưởng] xem xét, quyết định./."
        Case "BC"
            Body "I. [TÌNH HÌNH, KẾT QUẢ THỰC HIỆN]", False, "*"
            Body "[...]."
            Body "II. [TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN]", False, "*"
            Body "[...]."
            Body "III. [PHƯƠNG HƯỚNG, NHIỆM VỤ, KIẾN NGHỊ]", False, "*"
            Body "[...]./."
        Case "TB"
            Body "[Nội dung thông báo ...]."
            Body CfgTenThuong() & " thông báo để [các đơn vị, cá nhân] biết, thực hiện./."
        Case "KH"
            Body "I. MỤC ĐÍCH, YÊU CẦU", False, "*"
            Body "1. Mục đích: [...]."
            Body "2. Yêu cầu: [...]."
            Body "II. NỘI DUNG", False, "*"
            Body "[...]."
            Body "III. TỔ CHỨC THỰC HIỆN", False, "*"
            Body "[Phân công nhiệm vụ, tiến độ, kinh phí ...]./."
        Case "GM"
            Body CfgTenThuong() & " trân trọng kính mời: [thành phần mời]."
            Body "Tới dự: [nội dung cuộc họp]."
            Body "Thời gian: [... giờ ..., ngày ... tháng ... năm ...]."
            Body "Địa điểm: [...]."
            Body "[Đề nghị ... chuẩn bị ...]./."
        Case "BB"
            Body "Thời gian bắt đầu: [...]."
            Body "Địa điểm: [...]."
            Body "Thành phần tham dự: [...]."
            Body "Chủ trì (chủ tọa): [...]; Thư ký (người ghi biên bản): [...]."
            Body "Nội dung (theo diễn biến cuộc họp): [...]."
            Body "Cuộc họp kết thúc vào [... giờ ...], ngày [...] tháng [...] năm [...]./."
        Case "HD"
            Body "Căn cứ [...];", True
            Body CfgTenThuong() & " hướng dẫn [...] như sau:"
            Body "1. [...]."
            Body "2. [...]./."
    End Select
End Sub

'------------------------------------------------------------------------------
' Bảng phần đầu: cơ quan | Quốc hiệu - Tiêu ngữ ; Số ký hiệu (V/v) | địa danh, ngày tháng
'------------------------------------------------------------------------------
Public Function TaoBangDau(ByVal doc As Document, ByVal r As Range, ByVal vietTatLoai As String, _
                           ByVal laCongVan As Boolean, ByVal trichYeuCV As String) As Table
    Dim t As Table, c As Cell, i As Long, kh As String, p As Paragraph, a() As String
    Dim wL As Single, wR As Single, maxW As Single, w As Single, cq As String
    Dim chuQ As String, coQ As String

    Set t = doc.Tables.Add(r, 2, 2)
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    t.TopPadding = 0
    t.BottomPadding = 0
    t.LeftPadding = 0
    t.RightPadding = 0
    ' Cột trái 79 mm, cột phải 91 mm (lấn lề trái 5 mm); cỡ 12 để tên Cục và Quốc hiệu đều nằm trên 1 dòng
    wL = MillimetersToPoints(79)
    wR = MillimetersToPoints(91)
    t.Rows.LeftIndent = -MillimetersToPoints(5)
    t.Columns(1).Width = wL
    t.Columns(2).Width = wR

    ' --- Ô (1,1): cơ quan chủ quản, cơ quan ban hành
    Set c = t.Cell(1, 1)
    cq = ""
    chuQ = CfgChuQuan(): coQ = CfgCoQuan()
    If Len(m_OvCoQuan) > 0 Then chuQ = m_OvChuQuan: coQ = m_OvCoQuan
    If Len(Trim$(chuQ)) > 0 Then cq = VUpper(Replace(chuQ, "|", vbCr)) & vbCr
    cq = cq & VUpper(Replace(coQ, "|", vbCr))
    c.Range.text = cq
    For i = 1 To c.Range.Paragraphs.Count
        Set p = c.Range.Paragraphs(i)
        FmtPara p, wdAlignParagraphCenter
        If i = 1 And Len(Trim$(chuQ)) > 0 Then
            FmtFont p.Range, 12, 0, 0, 0
        Else
            FmtFont p.Range, 12, 1, 0, 0
            w = UocLuongDoRong(ParaText(p), 12, True)
            If w > maxW Then maxW = w
        End If
    Next i
    ChenDuongKe c.Range.Paragraphs(c.Range.Paragraphs.Count), maxW * 0.4

    ' --- Ô (1,2): Quốc hiệu, Tiêu ngữ
    Set c = t.Cell(1, 2)
    c.Range.text = TxtQuocHieu() & vbCr & TxtTieuNgu()
    FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter
    FmtFont c.Range.Paragraphs(1).Range, 12, 1, 0, 0
    FmtPara c.Range.Paragraphs(2), wdAlignParagraphCenter
    FmtFont c.Range.Paragraphs(2).Range, 14, 1, 0, 0
    ChenDuongKe c.Range.Paragraphs(2), DoRongChu(c.Range.Paragraphs(2))

    ' --- Ô (2,1): Số, ký hiệu (+ V/v với công văn)
    Set c = t.Cell(2, 1)
    If laCongVan Then
        kh = CfgVietTat()
        If Len(DonViHienTai()) > 0 Then kh = kh & "-" & DonViHienTai()
    Else
        kh = vietTatLoai & "-" & IIf(Len(m_OvVietTat) > 0, m_OvVietTat, CfgVietTat())
    End If
    If laCongVan Then
        c.Range.text = "Số:" & Space$(6) & "/" & kh & vbCr & ChuanVv(trichYeuCV)
    Else
        c.Range.text = "Số:" & Space$(6) & "/" & kh
    End If
    For i = 1 To c.Range.Paragraphs.Count
        FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter, 6
        FmtFont c.Range.Paragraphs(i).Range, 13, 0, 0, 0
    Next i

    ' --- Ô (2,2): địa danh, ngày tháng năm
    Set c = t.Cell(2, 2)
    c.Range.text = NgayThangTheoThuc(CfgDiaDanh())
    FmtPara c.Range.Paragraphs(1), wdAlignParagraphCenter, 6
    FmtFont c.Range.Paragraphs(1).Range, 14, 0, 1, 0

    Set TaoBangDau = t
End Function

'------------------------------------------------------------------------------
' Bảng chữ ký: Nơi nhận | quyền hạn, chức vụ, họ tên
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

    ' Nơi nhận
    a = Split(noiNhan, "|")
    s = "Nơi nhận:"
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

    ' Chữ ký
    ten = NguoiKy()
    If Len(ten) = 0 Then ten = "[Họ và tên]"
    a = Split(DongChucVuKy(), "|")
    s = Join(a, vbCr) & vbCr & ten
    Set c = t.Cell(1, 2)
    c.Range.text = s
    For i = 1 To c.Range.Paragraphs.Count
        FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter
        FmtFont c.Range.Paragraphs(i).Range, 14, 1, 0, 0
        If i <= UBound(a) + 1 Then c.Range.Paragraphs(i).Format.KeepWithNext = True
    Next i
    ' Họ tên người ký cách dòng chức vụ tối thiểu 102 pt (chỗ ký, đóng dấu)
    c.Range.Paragraphs(c.Range.Paragraphs.Count).Format.SpaceBefore = KHOANG_KY
    Set TaoBangChuKy = t
End Function

' Biên bản: chữ ký thư ký (trái) và chủ trì (phải), nơi nhận bên dưới
Private Sub TaoBangKyBienBan(ByVal doc As Document)
    Dim t As Table, c As Cell, i As Long, j As Long
    Set t = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, 1, 2)
    t.Borders.Enable = False
    t.Rows.AllowBreakAcrossPages = False
    t.Cell(1, 1).Range.text = "THƯ KÝ" & vbCr & "(Chữ ký)" & vbCr & "[Họ và tên]"
    t.Cell(1, 2).Range.text = "CHỦ TRÌ" & vbCr & "(Chữ ký)" & vbCr & "[Họ và tên]"
    For j = 1 To 2
        Set c = t.Cell(1, j)
        For i = 1 To c.Range.Paragraphs.Count
            FmtPara c.Range.Paragraphs(i), wdAlignParagraphCenter
            FmtFont c.Range.Paragraphs(i).Range, 14, IIf(i = 2, 0, 1), IIf(i = 2, 1, 0), 0
        Next i
        c.Range.Paragraphs(c.Range.Paragraphs.Count).Format.SpaceBefore = KHOANG_KY
    Next j
    m_DungDoanCuoi = True
    AddP "Nơi nhận:", 12, True, True, wdAlignParagraphLeft, 0, 12
    AddP ChuanDongNoiNhan("[...]", False), 11, False, False, wdAlignParagraphLeft
    AddP ChuanDongNoiNhan("Lưu: VT, " & IIf(Len(DonViHienTai()) > 0, DonViHienTai(), "[đơn vị]"), True), _
        11, False, False, wdAlignParagraphLeft
End Sub

' Phụ lục: Quy chế ban hành kèm theo quyết định
Private Sub PhuLucQuyChe()
    Dim p As Paragraph
    m_DungDoanCuoi = True
    Set p = AddP("QUY CHẾ", 14, True, False, wdAlignParagraphCenter)
    p.Format.PageBreakBefore = True
    AddP "[Tên quy chế]", 14, True, False, wdAlignParagraphCenter
    AddP "(Ban hành kèm theo Quyết định số      /QĐ-" & CfgVietTat() & " ngày      tháng      năm " & Year(Date) & _
        " của " & ChuThuong(CfgThuTruong()) & " " & CfgTenThuong() & ")", 14, False, True, wdAlignParagraphCenter
    ChenDuongKe doc_LastPara(), 120
    AddP "Chương I", 14, True, False, wdAlignParagraphCenter, 0, 6
    AddP "QUY ĐỊNH CHUNG", 14, True, False, wdAlignParagraphCenter, 0, 0, 6
    Body "Điều 1. Phạm vi điều chỉnh", False, "*"
    Body "[...]."
    Body "Điều 2. Đối tượng áp dụng", False, "*"
    Body "[...]."
    AddP "Chương II", 14, True, False, wdAlignParagraphCenter, 0, 6
    AddP "[TÊN CHƯƠNG]", 14, True, False, wdAlignParagraphCenter, 0, 0, 6
    Body "Điều 3. [Tên điều]", False, "*"
    Body "[...]./."
End Sub

Private Function doc_LastPara() As Paragraph
    Set doc_LastPara = m_Doc.Paragraphs(m_Doc.Paragraphs.Count)
End Function

'------------------------------------------------------------------------------
' Thêm đoạn vào cuối văn bản đang tạo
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

' Đoạn nội dung: căn đều, lùi đầu dòng, cách đoạn 6 pt; nghieng=True cho căn cứ;
' dam = phần đầu in đậm ("Điều 1.") hoặc "*" để in đậm cả đoạn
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
    AddP "Kính gửi: " & noiGui & ".", CoChuNoiDung(), False, False, wdAlignParagraphCenter, 0, 12, 12
End Sub

Public Function ChuThuong(ByVal s As String) As String
    ChuThuong = ChuHoaDau(LCase$(s))
End Function

Public Function ChuHoaDau(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    ChuHoaDau = UCase$(Left$(s, 1)) & Mid$(s, 2)
End Function

' Tô vàng các chỗ cần điền [ ... ]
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
' Chèn các khối vào văn bản đang mở
'------------------------------------------------------------------------------
Public Sub ChenPhanDau(ByVal laCongVan As Boolean)
    Dim doc As Document, r As Range, ur As UndoRecord
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If Not TimBangDau(doc) Is Nothing Then
        If MsgW("Văn bản đã có phần đầu (Quốc hiệu). Vẫn chèn thêm phần đầu mới?", vbYesNo Or vbQuestion) <> vbYes Then Exit Sub
    End If
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Chèn phần đầu"
    doc.Range(0, 0).InsertParagraphBefore
    Set r = doc.Range(0, 0)
    TaoBangDau doc, r, IIf(laCongVan, "", "QĐ"), laCongVan, "[trích yếu]"
    ToVangChoTrong doc
    ur.EndCustomRecord
End Sub

Public Sub ChenChuKy()
    Dim doc As Document, r As Range, ur As UndoRecord
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Chèn khối chữ ký"
    Set r = Selection.Range
    r.Collapse wdCollapseStart
    If r.Information(wdWithInTable) Then
        MsgW "Hãy đặt con trỏ ra ngoài bảng rồi chèn khối chữ ký.", vbExclamation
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
        MsgW "Đã đánh số trang ở giữa lề trên, không hiện ở trang đầu.", vbInformation
    Else
        MsgW ghiChu, vbExclamation
    End If
End Sub
