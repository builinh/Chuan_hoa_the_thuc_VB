Attribute VB_Name = "modChuanHoa"
'==============================================================================
' Chuẩn hóa thể thức văn bản đang mở theo Phụ lục I, Nghị định 30/2020/NĐ-CP
'==============================================================================
Option Explicit

Private m_Sua As Collection     ' các điểm đã sửa
Private m_CanXem As Collection  ' các điểm cần người dùng kiểm tra

Private Sub Ghi(ByVal s As String)
    m_Sua.Add s
End Sub

Private Sub CanhBao(ByVal s As String)
    m_CanXem.Add s
End Sub

'------------------------------------------------------------------------------
' Điểm vào từ Ribbon
'------------------------------------------------------------------------------
Public Sub ChuanHoaTheThuc()
    If Documents.Count = 0 Then
        MsgW "Chưa có văn bản nào đang mở.", vbExclamation
        Exit Sub
    End If
    ChuanHoaVanBan ActiveDocument
End Sub

'------------------------------------------------------------------------------
' Chuẩn hóa toàn bộ văn bản. Trả về nội dung báo cáo.
'------------------------------------------------------------------------------
Public Function ChuanHoaVanBan(ByVal doc As Document) As String
    Dim ur As UndoRecord, hdr As Table, sig As Table
    Dim bodyStart As Long, bodyEnd As Long, afterTitle As Long, bc As String, coLoi As String

    Set m_Sua = New Collection
    Set m_CanXem = New Collection

    If doc.ProtectionType <> wdNoProtection Then
        MsgW "Văn bản đang bị khóa (Protect). Hãy bỏ khóa rồi chuẩn hóa lại.", vbExclamation
        Exit Function
    End If

    Application.ScreenUpdating = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Chuẩn hóa thể thức"
    On Error GoTo Loi

    On Error Resume Next
    If doc.Windows.Count > 0 Then doc.Windows(1).View.Type = wdPrintView
    On Error GoTo Loi

    B1_TrangGiay doc
    B2_PhongChu doc

    Set hdr = TimBangDau(doc)
    Set sig = TimBangChuKy(doc, hdr)

    If hdr Is Nothing Then
        CanhBao "Không nhận ra phần đầu văn bản dạng bảng (tên cơ quan | Quốc hiệu). " & _
            "Có thể dùng nút [Chèn phần đầu] để tạo phần đầu đúng thể thức."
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
        CanhBao "Không nhận ra khối chữ ký / nơi nhận dạng bảng; hãy kiểm tra phần cuối văn bản."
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
    coLoi = "Lỗi " & Err.Number & ": " & Err.Description
    Resume Xong
End Function

Private Function BaoCao(ByVal coLoi As String) As String
    Dim s As String, v As Variant
    s = "KẾT QUẢ CHUẨN HÓA THỂ THỨC (NĐ 30/2020/NĐ-CP)" & vbCrLf & vbCrLf
    If Len(coLoi) > 0 Then s = s & "[!] Dừng giữa chừng do " & coLoi & vbCrLf & vbCrLf
    s = s & "Đã chuẩn hóa:" & vbCrLf
    For Each v In m_Sua
        s = s & "  + " & v & vbCrLf
    Next v
    If m_CanXem.Count > 0 Then
        s = s & vbCrLf & "Cần kiểm tra lại:" & vbCrLf
        For Each v In m_CanXem
            s = s & "  ! " & v & vbCrLf
        Next v
    End If
    s = s & vbCrLf & "Muốn trả lại như cũ: bấm [Hoàn tác] hoặc Ctrl+Z."
    BaoCao = s
End Function

'------------------------------------------------------------------------------
' B1. Khổ giấy A4, lề: trên 20, dưới 20, trái 30, phải 15 mm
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
                ' Trang ngang (phụ lục, bảng biểu): lề trên là cạnh đóng gáy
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
    Ghi "Khổ A4; lề trên 20 mm, dưới 20 mm, trái 30 mm, phải 15 mm."
End Sub

'------------------------------------------------------------------------------
' B2. Phông Times New Roman cho mọi phần (thân, bảng, đầu/chân trang, hộp chữ)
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
    Ghi "Phông chữ Times New Roman (" & n & " đoạn được đổi phông)."
End Sub

'------------------------------------------------------------------------------
' Tìm bảng phần đầu (chứa Quốc hiệu) và bảng chữ ký (chứa "Nơi nhận")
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
' B3. Phần đầu: tên cơ quan, Quốc hiệu, Tiêu ngữ, số ký hiệu, địa danh ngày tháng, V/v
'------------------------------------------------------------------------------
Private Sub B3_PhanDau(ByVal doc As Document, ByVal t As Table)
    Dim c As Cell, p As Paragraph, i As Long, txt As String, ok As Boolean
    Dim coQuan As New Collection, pTN As Paragraph, pQH As Paragraph
    Dim pSo As Paragraph, n As Long, w As Single, maxW As Single, coChuQuan As Boolean
    Dim fCfg As String, sz As Single, k As Long

    ' Bỏ lề ô trái/phải để tên cơ quan và Quốc hiệu đủ chỗ trên 1 dòng
    On Error Resume Next
    t.LeftPadding = 0
    t.RightPadding = 0
    For Each c In t.Range.Cells
        c.LeftPadding = 0
        c.RightPadding = 0
    Next c
    On Error GoTo 0

    ' Xóa đường kẻ cũ (hình vẽ và đoạn kẻ do add-in tạo)
    n = XoaDuongKeVe(doc, doc.Range(t.Range.Start, t.Range.End))

    ' Dòng ngắt bằng Shift+Enter -> đoạn riêng để định dạng từng dòng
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
                If InStr(ParaText(p), "/") = 0 Then CanhBao "Số, ký hiệu chưa đủ: """ & ParaText(p) & """."
            ElseIf LaNgayThang(txt) Then
                SetParaText p, ChuanNgayThang(txt, ok)
                FmtPara p, wdAlignParagraphCenter, 6
                FmtFont p.Range, 14, 0, 1
                If Not ok Then CanhBao "Không nhận dạng được địa danh, ngày tháng: """ & txt & """."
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

    ' Quốc hiệu: hạ cỡ 12 nếu cột hẹp bị xuống dòng
    If Not pQH Is Nothing Then
        If SoDong(pQH) > 1 And t.Columns.Count = 2 Then
            ' Cột Quốc hiệu quá hẹp: đặt lại độ rộng cột như mẫu (79 mm | 91 mm, lấn lề trái 5 mm)
            On Error Resume Next
            t.Rows.LeftIndent = -MillimetersToPoints(5)
            t.Columns(1).Width = MillimetersToPoints(79)
            t.Columns(2).Width = MillimetersToPoints(91)
            On Error GoTo 0
            Ghi "Đặt lại độ rộng cột phần đầu: 79 mm | 91 mm."
        End If
        If SoDong(pQH) > 1 Then pQH.Range.Font.size = 12
        Ghi "Quốc hiệu: in hoa, đứng, đậm, cỡ " & pQH.Range.Font.size & "."
    Else
        CanhBao "Không thấy Quốc hiệu ""CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM""."
    End If
    If Not pTN Is Nothing Then
        If SoDong(pTN) > 1 Then pTN.Range.Font.size = 13
        w = DoRongChu(pTN)
        ChenDuongKe pTN, w
        Ghi "Tiêu ngữ ""Độc lập - Tự do - Hạnh phúc"": đậm, cỡ " & pTN.Range.Font.size & _
            ", đường kẻ dưới dài bằng dòng chữ."
    Else
        CanhBao "Không thấy Tiêu ngữ ""Độc lập - Tự do - Hạnh phúc""."
    End If

    ' Tên cơ quan: dòng đầu là cơ quan chủ quản (không đậm) nếu có từ 2 dòng trở lên
    If coQuan.Count > 0 Then
        fCfg = Fold(Replace(CfgChuQuan(), "|", " "))
        coChuQuan = False
        If coQuan.Count >= 2 Then
            txt = Fold(ParaText(coQuan(1)))
            coChuQuan = (txt = fCfg Or Left$(txt, 3) = "BO " Or Left$(txt, 8) = "UY BAN N" Or _
                Left$(txt, 7) = "TONG CU" Or Left$(txt, 10) = "CHINH PHU")
            If Not coChuQuan Then coChuQuan = (InStr(Fold(ParaText(coQuan(2))), "CUC ") = 1)
        End If
        ' Gộp các dòng tên cơ quan ban hành thành 1 dòng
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
        ' Đường kẻ dưới tên cơ quan ban hành: 1/3 - 1/2 độ dài dòng chữ (chọn 40%)
        ChenDuongKe coQuan(coQuan.Count), maxW * 0.4
        Ghi "Tên cơ quan: in hoa, cỡ " & sz & IIf(coChuQuan, ", cơ quan chủ quản đứng thường", "") & _
            ", cơ quan ban hành đậm, đường kẻ dưới dài khoảng 1/3 - 1/2 dòng chữ."
    Else
        CanhBao "Không thấy tên cơ quan ban hành ở cột trái phần đầu."
    End If
    If pSo Is Nothing Then
        If InStr(Fold(t.Range.text), "SO:") = 0 And InStr(Fold(t.Range.text), "SO :") = 0 Then
            CanhBao "Chưa thấy dòng ""Số: .../...""."
        End If
    End If
    Ghi "Số ký hiệu cỡ 13; địa danh, ngày tháng nghiêng cỡ 14 (ngày < 10, tháng 1, 2 có số 0)."
End Sub

'------------------------------------------------------------------------------
' B4. Tên loại văn bản và trích yếu. Trả về vị trí bắt đầu phần nội dung.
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
    If pTen Is Nothing Then Exit Function   ' công văn: không có tên loại

    SetParaText pTen, VUpper(ParaText(pTen))
    FmtPara pTen, wdAlignParagraphCenter, 12
    FmtFont pTen.Range, 14, 1, 0, 0
    pTen.Format.KeepWithNext = True
    Ghi "Tên loại """ & ParaText(pTen) & """: in hoa, đậm, cỡ 14, căn giữa."

    ' Trích yếu: tối đa 3 đoạn liền sau tên loại
    Set p = pTen.Next
    Do While Not p Is Nothing
        If p.Range.Start >= endPos Then Exit Do
        If p.Range.Information(wdWithInTable) Then Exit Do
        If IsLinePara(p) Or IsEmptyPara(p) Then Exit Do
        txt = ParaText(p)
        f = Fold(txt)
        If Left$(f, 6) = "CAN CU" Or Left$(f, 8) = "KINH GUI" Or Len(txt) > 300 Then Exit Do
        If txt = VUpper(txt) And ty.Count > 0 Then Exit Do   ' dòng thẩm quyền in hoa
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
        Ghi "Trích yếu: đậm, cỡ 14, căn giữa, đường kẻ dưới dài khoảng 1/3 - 1/2 dòng chữ."
    Else
        If Left$(Fold(ParaText(pTen)), 11) <> "PHIEU TRINH" Then _
            CanhBao "Không thấy trích yếu nội dung ngay dưới tên loại văn bản."
    End If
    B4_TenLoaiTrichYeu = pLast.Range.End
End Function

' Đoạn "Điều N. ..." dài bị in đậm cả đoạn: chỉ giữ đậm phần "Điều N."
Private Sub SuaDamDieu(ByVal p As Paragraph)
    Dim txt As String, k As Long, r As Range
    txt = ParaTextRaw(p)
    If Fold(Left$(txt, 5)) <> "DIEU " Then Exit Sub
    ' Đoạn ngắn không kết thúc bằng dấu câu là tên điều (Quy chế): giữ đậm cả đoạn
    If Len(txt) < 80 And InStr(".;:", Right$(RTrim$(txt), 1)) = 0 Then Exit Sub
    If p.Range.Font.bold <> True Then Exit Sub
    k = InStr(txt, ".")
    If k = 0 Or k > 12 Then Exit Sub
    p.Range.Font.bold = False
    Set r = ParaTextRange(p)
    r.SetRange r.Start, r.Start + k
    r.Font.bold = True
End Sub

' Căn đều, lùi đầu dòng 1,27 cm, cách đoạn 6 pt, giãn dòng theo tùy chọn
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
' B5. Nội dung: cỡ 13-14, căn đều, lùi đầu dòng 1,27 cm, cách đoạn 6 pt, giãn dòng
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
                ' giữ nguyên dòng trống
            ElseIf Left$(f, 6) = "CAN CU" Or Left$(f, 12) = "THEO DE NGHI" Then
                ' Căn cứ ban hành: chữ nghiêng, không đậm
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
    Ghi "Nội dung: " & n & " đoạn cỡ " & sz & ", căn đều hai lề, lùi đầu dòng 1,27 cm, " & _
        "cách đoạn 6 pt, giãn dòng " & Format(gd, "0.0#") & "."
End Sub

'------------------------------------------------------------------------------
' B6. Khối chữ ký và nơi nhận (bảng cuối văn bản)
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
    ' giữ khối chữ ký đi liền với đoạn cuối nội dung
    Set p = t.Range.Paragraphs(1).Previous
    If Not p Is Nothing Then p.Format.KeepWithNext = True
End Sub

' Định dạng danh sách nơi nhận trong vùng rng (bắt đầu từ dòng "Nơi nhận:")
Public Sub DinhDangNoiNhan(ByVal rng As Range, Optional ByVal dungODongTrong As Boolean = False)
    Dim p As Paragraph, txt As String, batDau As Boolean, ds As New Collection, i As Long, coLuu As Boolean
    ' Tách các dòng ngắt bằng Shift+Enter thành đoạn riêng
    ThayThe rng.Duplicate, "^l", "^p", False
    For Each p In rng.Paragraphs
        txt = ParaText(p)
        If Not batDau Then
            If Left$(Fold(txt), 8) = "NOI NHAN" Then
                batDau = True
                SetParaText p, "Nơi nhận:"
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
        Ghi "Nơi nhận: ""Nơi nhận:"" nghiêng đậm cỡ 12; " & ds.Count & " dòng cỡ 11, mỗi dòng bắt đầu ""- "", kết thúc "";"", dòng cuối ""."""
    End If
    If Not coLuu Then CanhBao "Nơi nhận chưa có dòng ""- Lưu: VT, ...""."
End Sub

Private Sub DinhDangChuKy(ByVal c As Cell)
    Dim p As Paragraph, ds As New Collection, i As Long, txt As String
    Dim trong As New Collection, coAnh As Boolean, idxCuoi As Long, k As Long
    For Each p In c.Range.Paragraphs
        If p.Range.InlineShapes.Count > 0 Then
            p.Format.Alignment = wdAlignParagraphCenter   ' ảnh chữ ký / con dấu
            coAnh = True
        ElseIf IsEmptyPara(p) Then
            FmtPara p, wdAlignParagraphCenter
            trong.Add p
        Else
            ds.Add p
        End If
    Next p
    If ds.Count = 0 Then Exit Sub
    ' Bỏ các dòng trống giữa chức vụ và họ tên (thay bằng khoảng cách 102 pt) khi chưa có ảnh chữ ký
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
            FmtFont p.Range, 14, 0, 1   ' (Đã ký), [chữ ký số]
        ElseIf i = ds.Count And ds.Count > 1 Then
            FmtFont p.Range, 14, 1, 0, 0   ' họ tên người ký
        Else
            SetParaText p, VUpper(txt)
            FmtFont p.Range, 14, 1, 0, 0
            p.Format.KeepWithNext = True
        End If
    Next i
    If ds.Count = 1 Then CanhBao "Khối chữ ký chưa có họ tên người ký."
    If ds.Count > 1 And Not coAnh Then
        Set p = ds(ds.Count)
        If p.Format.SpaceBefore < KHOANG_KY Then p.Format.SpaceBefore = KHOANG_KY
    End If
    Ghi "Chữ ký: quyền hạn, chức vụ in hoa đậm cỡ 14; họ tên đậm cỡ 14, cách chức vụ tối thiểu " & KHOANG_KY & " pt."
End Sub

' Nơi nhận không nằm trong bảng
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
' B7. Số trang
'------------------------------------------------------------------------------
Private Sub B7_SoTrang(ByVal doc As Document)
    Dim ghiChu As String
    If DatSoTrang(doc, ghiChu) Then
        Ghi "Số trang: giữa lề trên, cỡ 14, không hiện ở trang đầu."
    ElseIf Len(ghiChu) > 0 Then
        CanhBao ghiChu
    End If
End Sub

'------------------------------------------------------------------------------
' B8. Dọn khoảng trắng thừa trong phần nội dung
'------------------------------------------------------------------------------
Private Sub B8_DonDep(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long)
    Dim body As Range
    If endPos <= startPos Then Exit Sub
    Set body = doc.Range(startPos, endPos)
    ' 2-3 khoảng trắng liền nhau -> 1 (giữ khoảng trống dài để điền số, ngày)
    ThayThe body.Duplicate, "([! ]) {2,3}([! ])", "\1 \2", True
    ThayThe body.Duplicate, " {1,}([,;:\)\?\!])", "\1", True
    ThayThe body.Duplicate, " {1,}(.)([!.])", "\1\2", True
    ThayThe body.Duplicate, "\( {1,}", "(", True
    Ghi "Dọn khoảng trắng thừa, khoảng trắng trước dấu câu trong phần nội dung."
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
' Hoàn tác lần chuẩn hóa gần nhất
'------------------------------------------------------------------------------
Public Sub HoanTac()
    If Documents.Count = 0 Then Exit Sub
    If Not ActiveDocument.Undo(1) Then
        MsgW "Không còn thao tác nào để hoàn tác.", vbInformation
    End If
End Sub
