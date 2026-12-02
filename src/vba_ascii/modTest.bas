Attribute VB_Name = "modTest"
'==============================================================================
' Kiem thu tu dong. Chay tu build/Test-AddIn.ps1:
'   Application.Run "ChuanHoaATBXHN.modTest.ChayKiemThu", "C:\...\ket_qua"
' Ghi ket_qua.txt (UTF-8) va cac tep .docx/.pdf de xem truc quan.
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
    KQ ten, (thucTe = mongDoi), U("nh\u1EADn """) & thucTe & U(""", c\u1EA7n """) & mongDoi & """"
End Sub

Private Sub GanDung(ByVal ten As String, ByVal thucTe As Single, ByVal mongDoi As Single, Optional ByVal saiSo As Single = 0.6)
    KQ ten, (Abs(thucTe - mongDoi) <= saiSo), U("nh\u1EADn ") & thucTe & U(", c\u1EA7n ") & mongDoi
End Sub

Public Function ChayKiemThu(ByVal outDir As String) As String
    Dim oldSilent As Boolean
    m_Pass = 0: m_Fail = 0: m_Log = ""
    oldSilent = g_Silent
    g_Silent = True
    If Right$(outDir, 1) <> "\" Then outDir = outDir & "\"
    On Error GoTo Loi
    m_Log = m_Log & U("== Ki\u1EC3m th\u1EED h\u00E0m chu\u1ED7i ==") & vbCrLf
    KiemThuChuoi
    m_Log = m_Log & vbCrLf & U("== Ki\u1EC3m th\u1EED t\u1EA1o v\u0103n b\u1EA3n m\u1EABu ==") & vbCrLf
    KiemThuMau outDir
    m_Log = m_Log & vbCrLf & U("== Ki\u1EC3m th\u1EED chu\u1EA9n h\u00F3a v\u0103n b\u1EA3n sai th\u1EC3 th\u1EE9c ==") & vbCrLf
    KiemThuChuanHoa outDir
    GoTo Xong
Loi:
    KQ U("L\u1ED7i kh\u00F4ng mong \u0111\u1EE3i"), False, Err.Number & " " & Err.Description & " (" & Err.Source & ")"
    Resume Xong
Xong:
    g_Silent = oldSilent
    m_Log = m_Log & vbCrLf & U("T\u1ED4NG: ") & m_Pass & U(" \u0111\u1EA1t, ") & m_Fail & U(" l\u1ED7i") & vbCrLf
    GhiUTF8 outDir & "ket_qua.txt", m_Log
    ChayKiemThu = m_Pass & " PASS / " & m_Fail & " FAIL"
End Function

'------------------------------------------------------------------------------
Private Sub KiemThuChuoi()
    Dim ok As Boolean
    GanDung "Uoc luong do rong tieu ngu (pt)", UocLuongDoRong(TxtTieuNgu(), 14, True), 171, 6
    Bang "Fold", Fold(U("C\u1ED9ng h\u00F2a x\u00E3 h\u1ED9i \u0110\u1EAFk L\u1EAFk")), "CONG HOA XA HOI DAK LAK"
    Bang "U", U("\u0110\u1ED9c"), U("\u0110\u1ED9c")
    Bang "EncodeU/U", U(EncodeU(U("Ph\u00F3 C\u1EE5c tr\u01B0\u1EDFng \ x"))), U("Ph\u00F3 C\u1EE5c tr\u01B0\u1EDFng \ x")
    Bang "So ky hieu 1", ChuanSoKyHieu(U("S\u1ED1 : 5 / Q\u0110 - ATBXHN")), U("S\u1ED1: 05/Q\u0110-ATBXHN")
    Bang "So ky hieu 2", ChuanSoKyHieu(U("S\u1ED1:125/ATBXHN-CP")), U("S\u1ED1: 125/ATBXHN-CP")
    Bang "So ky hieu trong", ChuanSoKyHieu(U("S\u1ED1:    /TTr-ATBXHN")), U("S\u1ED1:") & Space$(6) & "/TTr-ATBXHN"
    Bang "So ky hieu gach dai", ChuanSoKyHieu(U("s\u1ED1 12/Q\u0110\u2013ATBXHN")), U("S\u1ED1: 12/Q\u0110-ATBXHN")
    Bang "Ngay thang 1", ChuanNgayThang(U("H\u00E0 N\u1ED9i , ng\u00E0y 5 th\u00E1ng 2 n\u0103m 2026"), ok), U("H\u00E0 N\u1ED9i, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026")
    KQ "Ngay thang 1 ok", ok
    Bang "Ngay thang 2", ChuanNgayThang(U("H\u00E0 N\u1ED9i, ng\u00E0y 15 th\u00E1ng 03 n\u0103m 2026")), U("H\u00E0 N\u1ED9i, ng\u00E0y 15 th\u00E1ng 3 n\u0103m 2026")
    Bang "Ngay thang trong", ChuanNgayThang(U("H\u00E0 N\u1ED9i, ng\u00E0y    th\u00E1ng    n\u0103m 2026")), _
        U("H\u00E0 N\u1ED9i, ng\u00E0y") & Space$(6) & U("th\u00E1ng") & Space$(6) & U("n\u0103m 2026")
    Bang "Ngay trong = mau", ChuanNgayThang(NgayThangTheoThuc(U("H\u00E0 N\u1ED9i"))), NgayThangTheoThuc(U("H\u00E0 N\u1ED9i"))
    Bang "Ngay thang sai", ChuanNgayThang(U("ng\u00E0y 40 th\u00E1ng 2 n\u0103m 2026"), ok), U("ng\u00E0y 40 th\u00E1ng 2 n\u0103m 2026")
    KQ "Ngay thang sai -> ok=False", Not ok
    Bang "Ngay theo the thuc", NgayThangTheoThuc(U("H\u00E0 N\u1ED9i"), True, DateSerial(2026, 1, 9)), U("H\u00E0 N\u1ED9i, ng\u00E0y 09 th\u00E1ng 01 n\u0103m 2026")
    Bang "V/v", ChuanVv(U("v/v:  h\u01B0\u1EDBng d\u1EABn   c\u1EA5p ph\u00E9p")), U("V/v h\u01B0\u1EDBng d\u1EABn c\u1EA5p ph\u00E9p")
    Bang "Noi nhan 1", ChuanDongNoiNhan(U("+ Nh\u01B0 tr\u00EAn ,"), False), U("- Nh\u01B0 tr\u00EAn;")
    Bang "Noi nhan 2", ChuanDongNoiNhan(U("L\u01B0u VT, CP"), True), U("- L\u01B0u: VT, CP.")
    Bang "Noi nhan 3", ChuanDongNoiNhan(U("\u2013 C\u1EE5c tr\u01B0\u1EDFng (\u0111\u1EC3 b/c)."), False), U("- C\u1EE5c tr\u01B0\u1EDFng (\u0111\u1EC3 b/c);")
    KQ "La ten loai", LaTenLoai(U("quy\u1EBFt \u0111\u1ECBnh")) And LaTenLoai(U("T\u1EDC TR\u00CCNH")) And Not LaTenLoai(U("Quy\u1EBFt \u0111\u1ECBnh s\u1ED1 5"))
    KQ "La tieu ngu (gach dai)", LaTieuNgu(U("\u0110\u1ED9c l\u1EADp \u2013 T\u1EF1 do \u2013 H\u1EA1nh ph\u00FAc"))
    KQ "La quoc hieu", LaQuocHieu(U("C\u1ED9ng h\u00F2a x\u00E3 h\u1ED9i ch\u1EE7 ngh\u0129a Vi\u1EC7t Nam"))
    KQ "La so ky hieu", LaSoKyHieu(U("S\u1ED1: 12/Q\u0110-ATBXHN")) And Not LaSoKyHieu(U("S\u1EDF Khoa h\u1ECDc"))
    KQ "La ngay thang", LaNgayThang(U("H\u00E0 N\u1ED9i, ng\u00E0y 01 th\u00E1ng 12 n\u0103m 2026"))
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
            KQ "Mau " & ma & ": tu kiem tra dat", InStr(s, U("Kh\u00F4ng ph\u00E1t hi\u1EC7n sai s\u00F3t")) > 0, Replace(s, vbCrLf, " | ")
            LuuKetQua doc, outDir & "mau_" & ma
            doc.Close wdDoNotSaveChanges
        End If
    Next i
End Sub

' Ho ten nguoi ky ("[Ho va ten]") cach dong lien truoc toi thieu 102 pt (khoang trong ky, dong dau)
Private Sub KiemKhoangKy(ByVal ten As String, ByVal doc As Document)
    Dim p As Paragraph, n As Long, ok As Boolean, ok2 As Boolean, y1 As Single, y2 As Single
    ok = True: ok2 = True
    For Each p In doc.Paragraphs
        If p.Range.Information(wdWithInTable) And ParaText(p) = U("[H\u1ECD v\u00E0 t\u00EAn]") Then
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
' Van ban sai the thuc dien hinh -> chuan hoa -> kiem tra tung thanh phan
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
    t.Cell(1, 1).Range.text = U("B\u1ED9 Khoa h\u1ECDc v\u00E0 C\u00F4ng ngh\u1EC7") & vbCr & U("C\u1EE5c An to\u00E0n b\u1EE9c x\u1EA1") & Chr$(11) & U("v\u00E0 h\u1EA1t nh\u00E2n") & vbCr & ""
    t.Cell(1, 2).Range.text = U("C\u1ED9ng h\u00F2a x\u00E3 h\u1ED9i ch\u1EE7 ngh\u0129a Vi\u1EC7t Nam") & vbCr & U("\u0110\u1ED9c l\u1EADp \u2013 T\u1EF1 do \u2013 H\u1EA1nh ph\u00FAc")
    t.Cell(2, 1).Range.text = U("S\u1ED1 : 5 / Q\u0110 - ATBXHN")
    t.Cell(2, 2).Range.text = U("H\u00E0 N\u1ED9i , ng\u00E0y 5 th\u00E1ng 2 n\u0103m 2026")
    t.Range.Font.Name = "Arial"
    t.Range.Font.size = 12

    Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    r.text = U("quy\u1EBFt \u0111\u1ECBnh")
    r.ParagraphFormat.Alignment = wdAlignParagraphCenter
    r.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore U("V\u1EC1 vi\u1EC7c  th\u00E0nh l\u1EADp T\u1ED5 c\u00F4ng t\u00E1c")
    p.Range.Font.bold = True
    p.Format.Alignment = wdAlignParagraphCenter
    doc.Content.InsertParagraphAfter
    doc.Paragraphs(doc.Paragraphs.Count).Range.InsertBefore U("C\u1EE4C TR\u01AF\u1EDENG C\u1EE4C AN TO\u00C0N B\u1EE8C X\u1EA0 V\u00C0 H\u1EA0T NH\u00C2N")
    doc.Paragraphs(doc.Paragraphs.Count).Format.Alignment = wdAlignParagraphCenter
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore U("C\u0103n c\u1EE9  Lu\u1EADt N\u0103ng l\u01B0\u1EE3ng nguy\u00EAn t\u1EED ;")
    p.Format.Alignment = wdAlignParagraphLeft
    p.Format.LeftIndent = 20
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore U("\u0110i\u1EC1u 1. Th\u00E0nh l\u1EADp T\u1ED5 c\u00F4ng t\u00E1c ( g\u1ED3m c\u00E1c \u00F4ng, b\u00E0 c\u00F3 t\u00EAn t\u1EA1i Ph\u1EE5 l\u1EE5c k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh n\u00E0y ) .")
    p.Format.Alignment = wdAlignParagraphLeft
    doc.Content.InsertParagraphAfter
    Set p = doc.Paragraphs(doc.Paragraphs.Count)
    p.Range.InsertBefore U("\u0110i\u1EC1u 2. Quy\u1EBFt \u0111\u1ECBnh n\u00E0y c\u00F3 hi\u1EC7u l\u1EF1c k\u1EC3 t\u1EEB ng\u00E0y k\u00FD./.")
    doc.Content.InsertParagraphAfter

    Set t = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, 1, 2)
    t.Cell(1, 1).Range.text = U("N\u01A1i nh\u1EADn :") & Chr$(11) & U("+ Nh\u01B0 \u0110i\u1EC1u 3 ,") & Chr$(11) & U("L\u01B0u VT, CP")
    t.Cell(1, 2).Range.text = U("kt. c\u1EE5c tr\u01B0\u1EDFng") & vbCr & U("ph\u00F3 c\u1EE5c tr\u01B0\u1EDFng") & vbCr & vbCr & vbCr & U("Nguy\u1EC5n V\u0103n A")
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
    KQ "Kiem tra phat hien loi truoc khi chuan hoa", InStr(s, U("Ph\u00E1t hi\u1EC7n")) > 0

    ChuanHoaVanBan doc
    KQ "Bao cao khong co loi dung giua chung", InStr(g_LastReport, U("D\u1EEBng gi\u1EEFa ch\u1EEBng")) = 0, Replace(g_LastReport, vbCrLf, " | ")
    KiemTrangGiay "Chuan hoa", doc

    Set t = doc.Tables(1)
    Bang "Chuan hoa: chu quan", ParaText(t.Cell(1, 1).Range.Paragraphs(1)), U("B\u1ED8 KHOA H\u1ECCC V\u00C0 C\u00D4NG NGH\u1EC6")
    KQ "Chuan hoa: chu quan khong dam", t.Cell(1, 1).Range.Paragraphs(1).Range.Font.bold = False
    Bang "Chuan hoa: co quan 1 dong", ParaText(t.Cell(1, 1).Range.Paragraphs(2)), U("C\u1EE4C AN TO\u00C0N B\u1EE8C X\u1EA0 V\u00C0 H\u1EA0T NH\u00C2N")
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
    Bang "Chuan hoa: so ky hieu", ParaTextRaw(t.Cell(2, 1).Range.Paragraphs(1)), U("S\u1ED1: 05/Q\u0110-ATBXHN")
    Bang "Chuan hoa: co so ky hieu", t.Cell(2, 1).Range.Paragraphs(1).Range.Font.size, 13
    Bang "Chuan hoa: ngay thang", ParaTextRaw(t.Cell(2, 2).Range.Paragraphs(1)), U("H\u00E0 N\u1ED9i, ng\u00E0y 05 th\u00E1ng 02 n\u0103m 2026")
    KQ "Chuan hoa: ngay thang nghieng", t.Cell(2, 2).Range.Paragraphs(1).Range.Font.italic = True
    Bang "Chuan hoa: phong", t.Range.Font.Name, FONT_VB

    ' Ten loai, trich yeu
    Set p = t.Range.Paragraphs(t.Range.Paragraphs.Count).Next
    Do While IsEmptyPara(p)
        Set p = p.Next
    Loop
    Bang "Chuan hoa: ten loai", ParaText(p), U("QUY\u1EBET \u0110\u1ECANH")
    KQ "Chuan hoa: ten loai dam 14", p.Range.Font.bold = True And p.Range.Font.size = 14
    Set p = p.Next
    Bang "Chuan hoa: trich yeu", ParaText(p), U("V\u1EC1 vi\u1EC7c th\u00E0nh l\u1EADp T\u1ED5 c\u00F4ng t\u00E1c")
    KQ "Chuan hoa: ke duoi trich yeu", IsLinePara(p.Next)

    ' Noi dung
    For Each p In doc.Paragraphs
        If Left$(ParaText(p), 7) = U("\u0110i\u1EC1u 1.") Then Set pBody = p
        If Left$(ParaText(p), 7) = U("\u0110i\u1EC1u 2.") Then _
            KQ "Chuan hoa: Dieu 2 chi dam nhan", p.Range.Font.bold <> True And p.Range.Characters(1).Font.bold = True
    Next p
    For Each p In doc.Paragraphs
        If Left$(ParaText(p), 6) = U("C\u0103n c\u1EE9") Then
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
            U("\u0110i\u1EC1u 1. Th\u00E0nh l\u1EADp T\u1ED5 c\u00F4ng t\u00E1c (g\u1ED3m c\u00E1c \u00F4ng, b\u00E0 c\u00F3 t\u00EAn t\u1EA1i Ph\u1EE5 l\u1EE5c k\u00E8m theo Quy\u1EBFt \u0111\u1ECBnh n\u00E0y).")
    End If

    ' Chu ky, noi nhan
    Set t = doc.Tables(doc.Tables.Count)
    Bang "Chuan hoa: noi nhan", ParaText(t.Cell(1, 1).Range.Paragraphs(1)), U("N\u01A1i nh\u1EADn:")
    KQ "Chuan hoa: noi nhan dam nghieng 12", t.Cell(1, 1).Range.Paragraphs(1).Range.Font.bold = True And _
        t.Cell(1, 1).Range.Paragraphs(1).Range.Font.italic = True And t.Cell(1, 1).Range.Paragraphs(1).Range.Font.size = 12
    Bang "Chuan hoa: noi nhan dong 1", ParaText(t.Cell(1, 1).Range.Paragraphs(2)), U("- Nh\u01B0 \u0110i\u1EC1u 3;")
    Bang "Chuan hoa: noi nhan dong luu", ParaText(t.Cell(1, 1).Range.Paragraphs(3)), U("- L\u01B0u: VT, CP.")
    Bang "Chuan hoa: co noi nhan 11", t.Cell(1, 1).Range.Paragraphs(3).Range.Font.size, 11
    Bang "Chuan hoa: quyen han ky", ParaText(t.Cell(1, 2).Range.Paragraphs(1)), U("KT. C\u1EE4C TR\u01AF\u1EDENG")
    Bang "Chuan hoa: chuc vu ky", ParaText(t.Cell(1, 2).Range.Paragraphs(2)), U("PH\u00D3 C\u1EE4C TR\u01AF\u1EDENG")
    Bang "Chuan hoa: ho ten", ParaText(t.Cell(1, 2).Range.Paragraphs(t.Cell(1, 2).Range.Paragraphs.Count)), U("Nguy\u1EC5n V\u0103n A")
    Bang "Chuan hoa: khong dong trong o ky", t.Cell(1, 2).Range.Paragraphs.Count, 3
    KQ "Chuan hoa: ho ten cach chuc vu >= 102 pt", t.Cell(1, 2).Range.Paragraphs(3).Format.SpaceBefore >= 101.9

    ' So trang
    KQ "Chuan hoa: so trang o dau trang", doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Fields.Count >= 1
    KQ "Chuan hoa: trang dau khong so", doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True

    s = KiemTraVanBan(doc)
    KQ "Chuan hoa: tu kiem tra dat", InStr(s, U("Kh\u00F4ng ph\u00E1t hi\u1EC7n sai s\u00F3t")) > 0, Replace(s, vbCrLf, " | ")
    LuuKetQua doc, outDir & "chuanhoa_sau"

    ' Chay lai lan 2: khong sinh them doan
    nPara = doc.Paragraphs.Count
    ChuanHoaVanBan doc
    Bang "Chuan hoa lan 2: khong them doan", doc.Paragraphs.Count, nPara
    Bang "Chuan hoa lan 2: tieu ngu", ParaText(doc.Tables(1).Cell(1, 2).Range.Paragraphs(2)), TxtTieuNgu()

    doc.Close wdDoNotSaveChanges

    ' Hoan tac: van ban moi, chuan hoa 1 lan (khong luu) roi Undo ban ghi "Chuan hoa the thuc"
    Set doc = TaoVanBanSai()
    doc.UndoClear
    ChuanHoaVanBan doc
    doc.Undo 1
    GanDung "Hoan tac: le trai ve 25,4 mm", PointsToMillimeters(doc.Sections(1).PageSetup.LeftMargin), 25.4
    Bang "Hoan tac: so ky hieu cu", ParaTextRaw(doc.Tables(1).Cell(2, 1).Range.Paragraphs(1)), U("S\u1ED1 : 5 / Q\u0110 - ATBXHN")
    doc.Close wdDoNotSaveChanges
End Sub

Private Sub LuuKetQua(ByVal doc As Document, ByVal duongDan As String)
    On Error Resume Next
    doc.SaveAs2 FileName:=duongDan & ".docx", FileFormat:=wdFormatXMLDocument
    doc.ExportAsFixedFormat OutputFileName:=duongDan & ".pdf", ExportFormat:=wdExportFormatPDF
    If Err.Number <> 0 Then m_Log = m_Log & U("  (kh\u00F4ng l\u01B0u \u0111\u01B0\u1EE3c ") & duongDan & ": " & Err.Description & ")" & vbCrLf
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
