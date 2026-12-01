Attribute VB_Name = "modKiemTra"
'==============================================================================
' Kiểm tra thể thức (chỉ báo cáo, không sửa văn bản)
'==============================================================================
Option Explicit

Public Sub KiemTraTheThuc()
    If Documents.Count = 0 Then
        MsgW "Chưa có văn bản nào đang mở.", vbExclamation
        Exit Sub
    End If
    MsgW KiemTraVanBan(ActiveDocument), vbInformation, "Kiểm tra thể thức - Cục ATBXHN"
End Sub

Public Function KiemTraVanBan(ByVal doc As Document) As String
    Dim loi As New Collection, ok As New Collection, s As String, v As Variant
    Dim ps As PageSetup, hdr As Table, sig As Table, p As Paragraph, txt As String, chuan As String
    Dim nFont As Long, nCo As Long, sz As Single, laDung As Boolean, f As String

    ' Trang giấy
    Set ps = doc.Sections(1).PageSetup
    If Abs(PointsToMillimeters(ps.PageWidth) - 210) > 1 Or Abs(PointsToMillimeters(ps.PageHeight) - 297) > 1 Then
        If ps.Orientation = wdOrientPortrait Then loi.Add "Khổ giấy không phải A4 (210 x 297 mm)."
    End If
    If ps.Orientation = wdOrientPortrait Then
        If Not TrongKhoang(ps.TopMargin, 20, 25) Then loi.Add "Lề trên " & Mm(ps.TopMargin) & " mm (quy định 20-25 mm)."
        If Not TrongKhoang(ps.BottomMargin, 20, 25) Then loi.Add "Lề dưới " & Mm(ps.BottomMargin) & " mm (quy định 20-25 mm)."
        If Not TrongKhoang(ps.LeftMargin, 30, 35) Then loi.Add "Lề trái " & Mm(ps.LeftMargin) & " mm (quy định 30-35 mm)."
        If Not TrongKhoang(ps.RightMargin, 15, 20) Then loi.Add "Lề phải " & Mm(ps.RightMargin) & " mm (quy định 15-20 mm)."
    End If
    If loi.Count = 0 Then ok.Add "Khổ giấy và lề trang đúng quy định."

    ' Phông và cỡ chữ phần thân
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
    If nFont > 0 Then loi.Add nFont & " đoạn không dùng phông Times New Roman." Else ok.Add "Phông Times New Roman."
    If nCo > 0 Then loi.Add nCo & " đoạn nội dung có cỡ chữ ngoài khoảng 13-14."

    ' Phần đầu
    Set hdr = TimBangDau(doc)
    If hdr Is Nothing Then
        loi.Add "Không thấy phần đầu dạng bảng chứa Quốc hiệu, Tiêu ngữ."
    Else
        For Each p In hdr.Range.Paragraphs
            txt = ParaTextRaw(p)
            If LaQuocHieu(txt) Then
                If txt <> TxtQuocHieu() Then loi.Add "Quốc hiệu viết chưa đúng: """ & txt & """."
                If p.Range.Font.bold <> True Then loi.Add "Quốc hiệu chưa in đậm."
            ElseIf LaTieuNgu(txt) Then
                If txt <> TxtTieuNgu() Then loi.Add "Tiêu ngữ viết chưa đúng: """ & txt & """ (đúng: """ & TxtTieuNgu() & """)."
            ElseIf LaSoKyHieu(txt) Then
                chuan = ChuanSoKyHieu(txt)
                If chuan <> txt Then loi.Add "Số, ký hiệu nên viết: """ & chuan & """."
            ElseIf LaNgayThang(txt) Then
                chuan = ChuanNgayThang(txt, laDung)
                If Not laDung Then
                    loi.Add "Không nhận dạng được địa danh, ngày tháng: """ & txt & """."
                ElseIf chuan <> txt Then
                    loi.Add "Ngày tháng nên viết: """ & chuan & """."
                End If
                If p.Range.Font.italic <> True Then loi.Add "Địa danh, ngày tháng chưa in nghiêng."
            End If
        Next p
        ok.Add "Có phần đầu (Quốc hiệu, Tiêu ngữ)."
    End If

    ' Nơi nhận, chữ ký
    Set sig = TimBangChuKy(doc, hdr)
    If sig Is Nothing Then
        If InStr(Fold(doc.Content.text), "NOI NHAN") = 0 Then loi.Add "Chưa có phần ""Nơi nhận""."
    Else
        f = Fold(sig.Range.text)
        If InStr(f, "LUU:") = 0 And InStr(f, "LUU :") = 0 Then loi.Add "Nơi nhận chưa có dòng ""- Lưu: VT, ...""."
        ok.Add "Có khối chữ ký và nơi nhận."
    End If

    s = "KIỂM TRA THỂ THỨC (NĐ 30/2020/NĐ-CP)" & vbCrLf & vbCrLf
    If loi.Count = 0 Then
        s = s & "Không phát hiện sai sót về thể thức." & vbCrLf
    Else
        s = s & "Phát hiện " & loi.Count & " điểm chưa đúng:" & vbCrLf
        For Each v In loi
            s = s & "  ! " & v & vbCrLf
        Next v
    End If
    If ok.Count > 0 Then
        s = s & vbCrLf & "Đạt:" & vbCrLf
        For Each v In ok
            s = s & "  + " & v & vbCrLf
        Next v
    End If
    If loi.Count > 0 Then s = s & vbCrLf & "Bấm [Chuẩn hóa thể thức] để sửa tự động."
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
