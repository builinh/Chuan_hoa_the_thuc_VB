Attribute VB_Name = "modTest"
'==============================================================================
' Kiểm thử tự động. Chạy từ build/Test-AddIn.ps1:
'   Application.Run "ChuanHoaATBXHN.modTest.ChayKiemThu", "C:\...\ket_qua"
' Ghi ket_qua.txt (UTF-8) và các tệp .docx/.pdf để xem trực quan.
'==============================================================================
Option Explicit

Private m_Pass As Long
Private m_Fail As Long
Private m_Log As String
Private m_CtKy As String

Private Sub KQ(ByVal ten As String, ByVal dat As Boolean, Optional ByVal chiTiet As String = "")
    If dat Then
        m_Pass = m_Pass + 1
        m_Log = m_Log & "PASS  " & ten & vbCrLf
    Else
        m_Fail = m_Fail + 1
        m_Log = m_Log & "FAIL  " & ten & IIf(Len(chiTiet) > 0, "  ->  " & chiTiet, "") & vbCrLf
    End If
End Sub

Private Sub Bang(ByVal ten As String, ByVal thucTe As Variant, ByVal mongDoi As Variant)
    KQ ten, (thucTe = mongDoi), "nhận """ & thucTe & """, cần """ & mongDoi & """"
End Sub

Private Sub GanDung(ByVal ten As String, ByVal thucTe As Single, ByVal mongDoi As Single, Optional ByVal saiSo As Single = 0.6)
    KQ ten, (Abs(thucTe - mongDoi) <= saiSo), "nhận " & thucTe & ", cần " & mongDoi
End Sub

Public Function ChayKiemThu(ByVal outDir As String) As String
    Dim oldSilent As Boolean
    m_Pass = 0: m_Fail = 0: m_Log = ""
    oldSilent = g_Silent
    g_Silent = True
    If Right$(outDir, 1) <> "\" Then outDir = outDir & "\"
    On Error GoTo Loi
    m_Log = m_Log & "== Kiểm thử hàm chuỗi ==" & vbCrLf
    KiemThuChuoi
    m_Log = m_Log & vbCrLf & "== Kiểm thử tạo văn bản mẫu ==" & vbCrLf
    KiemThuMau outDir
    m_Log = m_Log & vbCrLf & "== Kiểm thử chuẩn hóa văn bản sai thể thức ==" & vbCrLf
    KiemThuChuanHoa outDir
    GoTo Xong
Loi:
    KQ "Lỗi không mong đợi", False, Err.Number & " " & Err.Description & " (" & Err.Source & ")"
    Resume Xong
Xong:
    g_Silent = oldSilent
    m_Log = m_Log & vbCrLf & "TỔNG: " & m_Pass & " đạt, " & m_Fail & " lỗi" & vbCrLf
    GhiUTF8 outDir & "ket_qua.txt", m_Log
    ChayKiemThu = m_Pass & " PASS / " & m_Fail & " FAIL"
End Function

'------------------------------------------------------------------------------
Private Sub KiemThuChuoi()
    Dim ok As Boolean
    GanDung "Uoc luong do rong tieu ngu (pt)", UocLuongDoRong(TxtTieuNgu(), 14, True), 171, 6
    Bang "Fold", Fold("Cộng hòa xã hội Đắk Lắk"), "CONG HOA XA HOI DAK LAK"
    Bang "U", U("\u0110\u1ED9c"), "Độc"
    Bang "EncodeU/U", U(EncodeU("Phó Cục trưởng \ x")), "Phó Cục trưởng \ x"
    Bang "So ky hieu 1", ChuanSoKyHieu("Số : 5 / QĐ - ATBXHN"), "Số: 05/QĐ-ATBXHN"
    Bang "So ky hieu 2", ChuanSoKyHieu("Số:125/ATBXHN-CP"), "Số: 125/ATBXHN-CP"
    Bang "So ky hieu trong", ChuanSoKyHieu("Số:    /TTr-ATBXHN"), "Số:" & Space$(6) & "/TTr-ATBXHN"
    Bang "So ky hieu gach dai", ChuanSoKyHieu("số 12/QĐ–ATBXHN"), "Số: 12/QĐ-ATBXHN"
    Bang "Ngay thang 1", ChuanNgayThang("Hà Nội , ngày 5 tháng 2 năm 2026", ok), "Hà Nội, ngày 05 tháng 02 năm 2026"
    KQ "Ngay thang 1 ok", ok
    Bang "Ngay thang 2", ChuanNgayThang("Hà Nội, ngày 15 tháng 03 năm 2026"), "Hà Nội, ngày 15 tháng 3 năm 2026"
    Bang "Ngay thang trong", ChuanNgayThang("Hà Nội, ngày    tháng    năm 2026"), _
        "Hà Nội, ngày" & Space$(6) & "tháng" & Space$(6) & "năm 2026"
    Bang "Ngay trong = mau", ChuanNgayThang(NgayThangTheoThuc("Hà Nội")), NgayThangTheoThuc("Hà Nội")
    Bang "Ngay thang sai", ChuanNgayThang("ngày 40 tháng 2 năm 2026", ok), "ngày 40 tháng 2 năm 2026"
    KQ "Ngay thang sai -> ok=False", Not ok
    Bang "Ngay theo the thuc", NgayThangTheoThuc("Hà Nội", True, DateSerial(2026, 1, 9)), "Hà Nội, ngày 09 tháng 01 năm 2026"
    Bang "V/v", ChuanVv("v/v:  hướng dẫn   cấp phép"), "V/v hướng dẫn cấp phép"
    Bang "Noi nhan 1", ChuanDongNoiNhan("+ Như trên ,", False), "- Như trên;"
    Bang "Noi nhan 2", ChuanDongNoiNhan("Lưu VT, CP", True), "- Lưu: VT, CP."
    Bang "Noi nhan 3", ChuanDongNoiNhan("– Cục trưởng (để b/c).", False), "- Cục trưởng (để b/c);"
    KQ "La ten loai", LaTenLoai("quyết định") And LaTenLoai("TỜ TRÌNH") And Not LaTenLoai("Quyết định số 5")
    KQ "La tieu ngu (gach dai)", LaTieuNgu("Độc lập – Tự do – Hạnh phúc")
    KQ "La quoc hieu", LaQuocHieu("Cộng hòa xã hội chủ nghĩa Việt Nam")
    KQ "La so ky hieu", LaSoKyHieu("Số: 12/QĐ-ATBXHN") And Not LaSoKyHieu("Sở Khoa học")
    KQ "La ngay thang", LaNgayThang("Hà Nội, ngày 01 tháng 12 năm 2026")
End Sub

'------------------------------------------------------------------------------
Private Sub KiemThuMau(ByVal outDir As String)
    Dim ds As Variant, i As Long, ma As String, doc As Document, s As String
    ds = DanhMucMau()
    For i = LBound(ds) To UBound(ds)
        ma = Split(ds(i), "|")(0)
        Set doc = TaoMau(ma)
        KQ "Mau " & ma & ": tao duoc", Not doc Is Nothing
        If Not doc Is Nothing Then
            KiemTrangGiay "Mau " & ma, doc
            KiemKhoangKy "Mau " & ma, doc
            Bang "Mau " & ma & ": quoc hieu", ParaText(doc.Tables(1).Cell(1, 2).Range.Paragraphs(1)), TxtQuocHieu()
            Bang "Mau " & ma & ": tieu ngu", ParaText(doc.Tables(1).Cell(1, 2).Range.Paragraphs(2)), TxtTieuNgu()
            KQ "Mau " & ma & ": quoc hieu 1 dong", SoDong(doc.Tables(1).Cell(1, 2).Range.Paragraphs(1)) = 1
            KQ "Mau " & ma & ": khong ke vien o", doc.Tables(1).Cell(1, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone _
                And doc.Tables(1).Cell(1, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
            KQ "Mau " & ma & ": co noi nhan", InStr(Fold(doc.Content.text), "NOI NHAN") > 0
            If ma = "PTR" Then
                KQ "Mau PTR: co tieu de phieu trinh", InStr(Fold(doc.Content.text), "PHIEU TRINH GIAI QUYET CONG VIEC") > 0
                KQ "Mau PTR: co 4 bang (dau, 2 hop y kien, khoi ky)", doc.Tables.Count = 4, "so bang = " & doc.Tables.Count
                KQ "Mau PTR: co phan tom tat noi dung", InStr(Fold(doc.Content.text), "TOM TAT NOI DUNG CONG VIEC") > 0
                KQ "Mau PTR: co y kien lanh dao Van phong", InStr(Fold(doc.Content.text), "Y KIEN CUA LANH DAO VAN PHONG BO") > 0
                KQ "Mau PTR: so ky hieu PTr", InStr(doc.Tables(1).Range.text, "/PTr-" & CfgVietTat()) > 0
            End If
            If ma = "PTD" Then
                KQ "Mau PTD: co 3 bang (dau, hop y kien, khoi ky)", doc.Tables.Count = 3, "so bang = " & doc.Tables.Count
                KQ "Mau PTD: co 3 cot ky", doc.Tables(3).Columns.Count = 3
                KQ "Mau PTD: co phan tom tat noi dung", InStr(Fold(doc.Content.text), "TOM TAT NOI DUNG CONG VIEC") > 0
                KQ "Mau PTD: so ky hieu PTr", InStr(doc.Tables(1).Range.text, "/PTr-") > 0, Replace(doc.Tables(1).Range.text, vbCr, "|")
                KQ "Mau PTD: ten don vi o dau phieu", InStr(Fold(doc.Tables(1).Cell(1, 1).Range.text), Fold(DonViAt(CLng(Val(GetCfg("DonViIdx", "0"))), 0))) > 0
            End If
            s = KiemTraVanBan(doc)
            KQ "Mau " & ma & ": tu kiem tra dat", InStr(s, "Không phát hiện sai sót") > 0, Replace(s, vbCrLf, " | ")
            LuuKetQua doc, outDir & "mau_" & ma
            doc.Close wdDoNotSaveChanges
        End If
    Next i
End Sub

' Họ tên người ký ("[Họ và tên]") cách dòng liền trước tối thiểu 102 pt (khoảng trống ký, đóng dấu)
Private Sub KiemKhoangKy(ByVal ten As String, ByVal doc As Document)
    Dim p As Paragraph, n As Long, ok As Boolean, ok2 As Boolean, y1 As Single, y2 As Single
    ok = True: ok2 = True
    For Each p In doc.Paragraphs
        If p.Range.Information(wdWithInTable) And ParaText(p) = "[Họ và tên]" Then
            n = n + 1
            If p.Format.SpaceBefore < 101.9 Then ok = False
            If Not p.Previous Is Nothing Then
                If Not IsEmptyPara(p.Previous) Then
                    doc.Repaginate
                    y1 = p.Previous.Range.Characters(1).Information(wdVerticalPositionRelativeToPage)
                    y2 = p.Range.Characters(1).Information(wdVerticalPositionRelativeToPage)
                    If y1 > 0 And y2 > 0 And y2 - y1 < 102 Then ok2 = False
                    m_CtKy = m_CtKy & " y1=" & y1 & " y2=" & y2 & ";"
                Else
                    ok = False
                End If
            End If
        End If
    Next p
    KQ ten & ": co ho ten ky", n >= 1
    KQ ten & ": ho ten cach chuc vu >= 102 pt (SpaceBefore)", ok
    KQ ten & ": ho ten cach chuc vu >= 102 pt (vi tri)", ok2, m_CtKy
    m_CtKy = ""
End Sub

Private Sub KiemTrangGiay(ByVal ten As String, ByVal doc As Document)
    With doc.Sections(1).PageSetup
        GanDung ten & ": rong A4", PointsToMillimeters(.PageWidth), 210
        GanDung ten & ": cao A4", PointsToMillimeters(.PageHeight), 297
        GanDung ten & ": le tren", PointsToMillimeters(.TopMargin), 20
        GanDung ten & ": le duoi", PointsToMillimeters(.BottomMargin), 20
        GanDung ten & ": le trai", PointsToMillimeters(.LeftMargin), 30
        GanDung ten & ": le phai", PointsToMillimeters(.RightMargin), 15
    End With
End Sub

'------------------------------------------------------------------------------
' Văn bản sai thể thức điển hình -> chuẩn hóa -> kiểm tra từng thành phần
'------------------------------------------------------------------------------
Private Function TaoVanBanSai() As Document
    Dim doc As Document, t As Table, r As Range, p As Paragraph
    Set doc = Documents.Add
    With doc.PageSetup
        .TopMargin = InchesToPoints(1)
        .BottomMargin = InchesToPoints(1)
        .LeftMargin = InchesToPoints(1)
        .RightMargin = InchesToPoints(1)
    End With
    doc.Content.Font.Name = "Arial"
    doc.Content.Font.size = 12
    Set t = doc.Tables.Add(doc.Range(0, 0), 2, 2)
    t.Cell(1, 1).Range.text = "Bộ Khoa học và Công nghệ" & vbCr & "Cục An toàn bức xạ" & Chr$(11) & "và hạt nhân" & vbCr & ""
    t.Cell(1, 2).Range.text = "Cộng hòa xã hội chủ nghĩa Việt Nam" & vbCr & "Độc lập – Tự do – Hạnh phúc"
    t.Cell(2, 1).Range.text = "Số : 5 / QĐ - ATBXHN"
    t.Cell(2, 2).Range.text = "Hà Nội , ngày 5 tháng 2 năm 2026"
    t.Range.Font.Name = "Arial"
    t.Range.Font.size = 12

    Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    r.text = "quyết định"
    r.ParagraphFormat.Alignment = wdAlignParagraphCenter
    r.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore "Về việc  thành lập Tổ công tác"
    p.Range.Font.bold = True
    p.Format.Alignment = wdAlignParagraphCenter
    doc.Content.InsertParagraphAfter
    doc.Paragraphs(doc.Paragraphs.Count).Range.InsertBefore "CỤC TRƯỞNG CỤC AN TOÀN BỨC XẠ VÀ HẠT NHÂN"
    doc.Paragraphs(doc.Paragraphs.Count).Format.Alignment = wdAlignParagraphCenter
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore "Căn cứ  Luật Năng lượng nguyên tử ;"
    p.Format.Alignment = wdAlignParagraphLeft
    p.Format.LeftIndent = 20
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore "Điều 1. Thành lập Tổ công tác ( gồm các ông, bà có tên tại Phụ lục kèm theo Quyết định này ) ."
    p.Format.Alignment = wdAlignParagraphLeft
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore "Điều 2. Quyết định này có hiệu lực kể từ ngày ký./."
    doc.Content.InsertParagraphAfter

    Set t = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, 1, 2)
    t.Cell(1, 1).Range.text = "Nơi nhận :" & Chr$(11) & "+ Như Điều 3 ," & Chr$(11) & "Lưu VT, CP"
    t.Cell(1, 2).Range.text = "kt. cục trưởng" & vbCr & "phó cục trưởng" & vbCr & vbCr & vbCr & "Nguyễn Văn A"
    t.Range.Font.Name = "Arial"
    t.Range.Font.size = 12
    doc.Content.Font.Name = "Arial"
    Set TaoVanBanSai = doc
End Function

Private Sub KiemThuChuanHoa(ByVal outDir As String)
    Dim doc As Document, t As Table, s As String, nPara As Long, p As Paragraph, i As Long
    Dim pBody As Paragraph

    Set doc = TaoVanBanSai()
    LuuKetQua doc, outDir & "chuanhoa_truoc"
    s = KiemTraVanBan(doc)
    KQ "Kiem tra phat hien loi truoc khi chuan hoa", InStr(s, "Phát hiện") > 0

    ChuanHoaVanBan doc
    KQ "Bao cao khong co loi dung giua chung", InStr(g_LastReport, "Dừng giữa chừng") = 0, Replace(g_LastReport, vbCrLf, " | ")
    KiemTrangGiay "Chuan hoa", doc

    Set t = doc.Tables(1)
    Bang "Chuan hoa: chu quan", ParaText(t.Cell(1, 1).Range.Paragraphs(1)), "BỘ KHOA HỌC VÀ CÔNG NGHỆ"
    KQ "Chuan hoa: chu quan khong dam", t.Cell(1, 1).Range.Paragraphs(1).Range.Font.bold = False
    Bang "Chuan hoa: co quan 1 dong", ParaText(t.Cell(1, 1).Range.Paragraphs(2)), "CỤC AN TOÀN BỨC XẠ VÀ HẠT NHÂN"
    KQ "Chuan hoa: co quan khong rot dong", SoDong(t.Cell(1, 1).Range.Paragraphs(2)) = 1
    KQ "Chuan hoa: co quan dam", t.Cell(1, 1).Range.Paragraphs(2).Range.Font.bold = True
    KQ "Chuan hoa: ke duoi co quan", IsLinePara(t.Cell(1, 1).Range.Paragraphs(3))
    Bang "Chuan hoa: quoc hieu", ParaText(t.Cell(1, 2).Range.Paragraphs(1)), TxtQuocHieu()
    KQ "Chuan hoa: quoc hieu dam", t.Cell(1, 2).Range.Paragraphs(1).Range.Font.bold = True
    Bang "Chuan hoa: tieu ngu", ParaText(t.Cell(1, 2).Range.Paragraphs(2)), TxtTieuNgu()
    KQ "Chuan hoa: ke duoi tieu ngu", IsLinePara(t.Cell(1, 2).Range.Paragraphs(3))
    KQ "Chuan hoa: quoc hieu 1 dong", SoDong(t.Cell(1, 2).Range.Paragraphs(1)) = 1
    KQ "Chuan hoa: khong ke vien o (1,1)", t.Cell(1, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    KQ "Chuan hoa: khong ke vien o (1,2)", t.Cell(1, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
    Bang "Chuan hoa: so ky hieu", ParaTextRaw(t.Cell(2, 1).Range.Paragraphs(1)), "Số: 05/QĐ-ATBXHN"
    Bang "Chuan hoa: co so ky hieu", t.Cell(2, 1).Range.Paragraphs(1).Range.Font.size, 13
    Bang "Chuan hoa: ngay thang", ParaTextRaw(t.Cell(2, 2).Range.Paragraphs(1)), "Hà Nội, ngày 05 tháng 02 năm 2026"
    KQ "Chuan hoa: ngay thang nghieng", t.Cell(2, 2).Range.Paragraphs(1).Range.Font.italic = True
    Bang "Chuan hoa: phong", t.Range.Font.Name, FONT_VB

    ' Tên loại, trích yếu
    Set p = t.Range.Paragraphs(t.Range.Paragraphs.Count).Next
    Do While IsEmptyPara(p)
        Set p = p.Next
    Loop
    Bang "Chuan hoa: ten loai", ParaText(p), "QUYẾT ĐỊNH"
    KQ "Chuan hoa: ten loai dam 14", p.Range.Font.bold = True And p.Range.Font.size = 14
    Set p = p.Next
    Bang "Chuan hoa: trich yeu", ParaText(p), "Về việc thành lập Tổ công tác"
    KQ "Chuan hoa: ke duoi trich yeu", IsLinePara(p.Next)

    ' Nội dung
    For Each p In doc.Paragraphs
        If Left$(ParaText(p), 7) = "Điều 1." Then Set pBody = p
        If Left$(ParaText(p), 7) = "Điều 2." Then _
            KQ "Chuan hoa: Dieu 2 chi dam nhan", p.Range.Font.bold <> True And p.Range.Characters(1).Font.bold = True
    Next p
    For Each p In doc.Paragraphs
        If Left$(ParaText(p), 6) = "Căn cứ" Then
            KQ "Chuan hoa: can cu nghieng, khong dam", p.Range.Font.italic = True And p.Range.Font.bold = False
        End If
    Next p
    KQ "Chuan hoa: thay doan Dieu 1", Not pBody Is Nothing
    If Not pBody Is Nothing Then
        Bang "Chuan hoa: noi dung can deu", pBody.Format.Alignment, wdAlignParagraphJustify
        GanDung "Chuan hoa: lui dau dong 1,27 cm", pBody.Format.FirstLineIndent, CentimetersToPoints(1.27), 0.5
        Bang "Chuan hoa: co chu noi dung", pBody.Range.Font.size, CoChuNoiDung()
        Bang "Chuan hoa: cach doan 6pt", pBody.Format.SpaceAfter, 6
        KQ "Chuan hoa: Dieu 1 chi dam nhan", pBody.Range.Font.bold <> True And pBody.Range.Characters(1).Font.bold = True
        Bang "Chuan hoa: don dau cach", ParaText(pBody), _
            "Điều 1. Thành lập Tổ công tác (gồm các ông, bà có tên tại Phụ lục kèm theo Quyết định này)."
    End If

    ' Chữ ký, nơi nhận
    Set t = doc.Tables(doc.Tables.Count)
    Bang "Chuan hoa: noi nhan", ParaText(t.Cell(1, 1).Range.Paragraphs(1)), "Nơi nhận:"
    KQ "Chuan hoa: noi nhan dam nghieng 12", t.Cell(1, 1).Range.Paragraphs(1).Range.Font.bold = True And _
        t.Cell(1, 1).Range.Paragraphs(1).Range.Font.italic = True And t.Cell(1, 1).Range.Paragraphs(1).Range.Font.size = 12
    Bang "Chuan hoa: noi nhan dong 1", ParaText(t.Cell(1, 1).Range.Paragraphs(2)), "- Như Điều 3;"
    Bang "Chuan hoa: noi nhan dong luu", ParaText(t.Cell(1, 1).Range.Paragraphs(3)), "- Lưu: VT, CP."
    Bang "Chuan hoa: co noi nhan 11", t.Cell(1, 1).Range.Paragraphs(3).Range.Font.size, 11
    Bang "Chuan hoa: quyen han ky", ParaText(t.Cell(1, 2).Range.Paragraphs(1)), "KT. CỤC TRƯỞNG"
    Bang "Chuan hoa: chuc vu ky", ParaText(t.Cell(1, 2).Range.Paragraphs(2)), "PHÓ CỤC TRƯỞNG"
    Bang "Chuan hoa: ho ten", ParaText(t.Cell(1, 2).Range.Paragraphs(t.Cell(1, 2).Range.Paragraphs.Count)), "Nguyễn Văn A"
    Bang "Chuan hoa: khong dong trong o ky", t.Cell(1, 2).Range.Paragraphs.Count, 3
    KQ "Chuan hoa: ho ten cach chuc vu >= 102 pt", t.Cell(1, 2).Range.Paragraphs(3).Format.SpaceBefore >= 101.9

    ' Số trang
    KQ "Chuan hoa: so trang o dau trang", doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Fields.Count >= 1
    KQ "Chuan hoa: trang dau khong so", doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True

    s = KiemTraVanBan(doc)
    KQ "Chuan hoa: tu kiem tra dat", InStr(s, "Không phát hiện sai sót") > 0, Replace(s, vbCrLf, " | ")
    LuuKetQua doc, outDir & "chuanhoa_sau"

    ' Chạy lại lần 2: không sinh thêm đoạn
    nPara = doc.Paragraphs.Count
    ChuanHoaVanBan doc
    Bang "Chuan hoa lan 2: khong them doan", doc.Paragraphs.Count, nPara
    Bang "Chuan hoa lan 2: tieu ngu", ParaText(doc.Tables(1).Cell(1, 2).Range.Paragraphs(2)), TxtTieuNgu()

    doc.Close wdDoNotSaveChanges

    ' Hoàn tác: văn bản mới, chuẩn hóa 1 lần (không lưu) rồi Undo bản ghi "Chuẩn hóa thể thức"
    Set doc = TaoVanBanSai()
    doc.UndoClear
    ChuanHoaVanBan doc
    doc.Undo 1
    GanDung "Hoan tac: le trai ve 25,4 mm", PointsToMillimeters(doc.Sections(1).PageSetup.LeftMargin), 25.4
    Bang "Hoan tac: so ky hieu cu", ParaTextRaw(doc.Tables(1).Cell(2, 1).Range.Paragraphs(1)), "Số : 5 / QĐ - ATBXHN"
    doc.Close wdDoNotSaveChanges
End Sub

Private Sub LuuKetQua(ByVal doc As Document, ByVal duongDan As String)
    On Error Resume Next
    doc.SaveAs2 FileName:=duongDan & ".docx", FileFormat:=wdFormatXMLDocument
    doc.ExportAsFixedFormat OutputFileName:=duongDan & ".pdf", ExportFormat:=wdExportFormatPDF
    If Err.Number <> 0 Then m_Log = m_Log & "  (không lưu được " & duongDan & ": " & Err.Description & ")" & vbCrLf
End Sub

Private Sub GhiUTF8(ByVal path As String, ByVal text As String)
    Dim st As Object
    On Error Resume Next
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
End Sub
