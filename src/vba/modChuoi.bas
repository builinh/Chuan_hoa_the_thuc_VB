Attribute VB_Name = "modChuoi"
'==============================================================================
' Các hàm chuẩn hóa chuỗi theo NĐ 30/2020/NĐ-CP (không thao tác văn bản, dễ kiểm thử)
'==============================================================================
Option Explicit

Public Function TxtQuocHieu() As String
    TxtQuocHieu = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
End Function

Public Function TxtTieuNgu() As String
    TxtTieuNgu = "Độc lập - Tự do - Hạnh phúc"
End Function

Private Function Pad2(ByVal n As Long) As String
    If n < 10 Then Pad2 = "0" & CStr(n) Else Pad2 = CStr(n)
End Function

' Đọc từ khóa kw (bỏ khoảng trắng trước) tại vị trí pos của chuỗi đã bỏ dấu
Private Function DocTu(ByVal f As String, ByRef pos As Long, ByVal kw As String) As Boolean
    Do While Mid$(f, pos, 1) = " " Or Mid$(f, pos, 1) = ","
        pos = pos + 1
    Loop
    If Mid$(f, pos, Len(kw)) = kw Then
        pos = pos + Len(kw)
        DocTu = True
    End If
End Function

' Đọc tối đa maxLen chữ số (bỏ khoảng trắng trước)
Private Function DocSo(ByVal f As String, ByRef pos As Long, ByVal maxLen As Long) As String
    Do While Mid$(f, pos, 1) = " "
        pos = pos + 1
    Loop
    Do While Mid$(f, pos, 1) Like "[0-9]" And Len(DocSo) < maxLen
        DocSo = DocSo & Mid$(f, pos, 1)
        pos = pos + 1
    Loop
End Function

'------------------------------------------------------------------------------
' "Số : 5 / QĐ - ATBXHN"  ->  "Số: 05/QĐ-ATBXHN"
' Số để trống (văn thư điền)  ->  "Số:      /QĐ-ATBXHN"
'------------------------------------------------------------------------------
Public Function ChuanSoKyHieu(ByVal s As String) As String
    Dim rest As String, p As Long, so As String, kh As String
    s = CleanText(s)
    ChuanSoKyHieu = s
    If Left$(Fold(s), 2) <> "SO" Then Exit Function
    rest = Trim$(Mid$(s, 3))
    If Left$(rest, 1) = ":" Then rest = Trim$(Mid$(rest, 2))
    p = InStr(rest, "/")
    If p = 0 Then
        ' chưa có ký hiệu
        If Len(rest) = 0 Then ChuanSoKyHieu = "Số:" Else ChuanSoKyHieu = "Số: " & rest
        Exit Function
    End If
    so = Trim$(Left$(rest, p - 1))
    kh = Trim$(Mid$(rest, p + 1))
    kh = Replace(kh, " ", "")
    kh = Replace(kh, ChrW(&H2013), "-")   ' gạch ngang dài -> gạch nối
    kh = Replace(kh, ChrW(&H2014), "-")
    so = Replace(so, " ", "")
    so = Replace(so, ".", "")
    If Len(so) = 0 Then
        ChuanSoKyHieu = "Số:" & Space$(6) & "/" & kh
    ElseIf IsNumeric(so) And InStr(so, ",") = 0 Then
        ChuanSoKyHieu = "Số: " & Pad2(CLng(so)) & "/" & kh
    Else
        ChuanSoKyHieu = "Số: " & so & "/" & kh
    End If
End Function

'------------------------------------------------------------------------------
' "Hà Nội , ngày 5 tháng 2 năm 2026"  ->  "Hà Nội, ngày 05 tháng 02 năm 2026"
' Ngày nhỏ hơn 10 và tháng 1, 2 ghi thêm số 0; ngày/tháng trống giữ khoảng trống.
' ok = False nếu không nhận dạng được.
'------------------------------------------------------------------------------
Public Function ChuanNgayThang(ByVal s As String, Optional ByRef ok As Boolean) As String
    Dim f As String, diaDanh As String, pos As Long, pN As Long
    Dim d As String, mo As String, y As String, du As String
    s = CleanText(s)
    ChuanNgayThang = s
    ok = False
    f = Fold(s)
    If Len(f) <> Len(s) Then Exit Function
    pN = InStr(f, "NGAY")
    If pN = 0 Then Exit Function
    diaDanh = Trim$(Left$(s, pN - 1))
    Do While Right$(diaDanh, 1) = ","
        diaDanh = Trim$(Left$(diaDanh, Len(diaDanh) - 1))
    Loop
    pos = pN + 4
    d = DocSo(f, pos, 2)
    If Not DocTu(f, pos, "THANG") Then Exit Function
    mo = DocSo(f, pos, 2)
    If Not DocTu(f, pos, "NAM") Then Exit Function
    y = DocSo(f, pos, 4)
    If Len(y) <> 4 Then Exit Function
    du = Trim$(Mid$(f, pos))
    If Len(du) > 0 And du <> "." Then Exit Function
    If Len(d) > 0 Then
        If CLng(d) < 1 Or CLng(d) > 31 Then Exit Function
        d = Pad2(CLng(d))
    Else
        d = Space$(6)
    End If
    If Len(mo) > 0 Then
        If CLng(mo) < 1 Or CLng(mo) > 12 Then Exit Function
        If CLng(mo) <= 2 Then mo = Pad2(CLng(mo)) Else mo = CStr(CLng(mo))
    Else
        mo = Space$(6)
    End If
    If Len(diaDanh) > 0 Then diaDanh = diaDanh & ", "
    ChuanNgayThang = diaDanh & "ngày " & d & " tháng " & mo & " năm " & y
    ChuanNgayThang = Replace(ChuanNgayThang, " " & Space$(6) & " ", Space$(6))
    ok = True
End Function

' Ngày tháng theo thể thức cho ngày cụ thể (hoặc để trống ngày, tháng)
Public Function NgayThangTheoThuc(ByVal diaDanh As String, Optional ByVal coNgay As Boolean = False, _
                                  Optional ByVal dt As Date) As String
    Dim m As Long
    If Not coNgay Then
        NgayThangTheoThuc = diaDanh & ", ngày" & Space$(6) & "tháng" & Space$(6) & "năm " & Year(Date)
        Exit Function
    End If
    m = Month(dt)
    NgayThangTheoThuc = diaDanh & ", ngày " & Pad2(Day(dt)) & " tháng " & _
        IIf(m <= 2, Pad2(m), CStr(m)) & " năm " & Year(dt)
End Function

'------------------------------------------------------------------------------
' Trích yếu công văn: "v/v  abc" -> "V/v abc"
'------------------------------------------------------------------------------
Public Function ChuanVv(ByVal s As String) As String
    s = CleanText(s)
    If UCase$(Left$(s, 3)) = "V/V" Then s = Trim$(Mid$(s, 4))
    If Left$(s, 1) = ":" Then s = Trim$(Mid$(s, 2))
    ChuanVv = "V/v " & s
End Function

'------------------------------------------------------------------------------
' Dòng nơi nhận: "+ Như trên ," -> "- Như trên;" ; dòng cuối kết thúc bằng "."
'------------------------------------------------------------------------------
Public Function ChuanDongNoiNhan(ByVal s As String, ByVal laDongCuoi As Boolean) As String
    Dim c As String
    s = CleanText(s)
    Do While Len(s) > 0
        c = Left$(s, 1)
        If c = "-" Or c = "+" Or c = "*" Or c = "." Or AscW(c) = &H2013 Or AscW(c) = &H2022 Or AscW(c) = &H2014 Then
            s = Trim$(Mid$(s, 2))
        Else
            Exit Do
        End If
    Loop
    Do While Len(s) > 0
        c = Right$(s, 1)
        If c = ";" Or c = "." Or c = "," Then
            s = Trim$(Left$(s, Len(s) - 1))
        Else
            Exit Do
        End If
    Loop
    If Len(s) = 0 Then Exit Function
    ' "Lưu VT" -> "Lưu: VT"
    If Fold(Left$(s, 3)) = "LUU" And Mid$(s, 4, 1) <> ":" Then s = "Lưu:" & " " & Trim$(Mid$(s, 4))
    ChuanDongNoiNhan = "- " & s & IIf(laDongCuoi, ".", ";")
End Function

' Tên các loại văn bản (không dấu, in hoa) để nhận diện tên loại
Public Function LaTenLoai(ByVal s As String) As Boolean
    Dim f As String, ds As Variant, i As Long
    f = Fold(CleanText(s))
    ds = Array("QUYET DINH", "TO TRINH", "BAO CAO", "THONG BAO", "KE HOACH", "GIAY MOI", "BIEN BAN", _
        "HUONG DAN", "CHUONG TRINH", "PHUONG AN", "DE AN", "DU AN", "NGHI QUYET", "CHI THI", "QUY CHE", _
        "QUY DINH", "PHIEU TRINH GIAI QUYET CONG VIEC", "PHIEU TRINH", "THONG CAO", "HOP DONG", "CONG DIEN", "BAN GHI NHO", "BAN THOA THUAN", _
        "GIAY UY QUYEN", "GIAY GIOI THIEU", "GIAY NGHI PHEP", "PHIEU GUI", "PHIEU CHUYEN", "PHIEU BAO", _
        "GIAY PHEP", "CHUNG CHI", "BAN SAO Y", "BAN TRICH SAO", "BAN SAO LUC")
    For i = LBound(ds) To UBound(ds)
        If f = ds(i) Then LaTenLoai = True: Exit Function
    Next i
End Function

' Tiêu ngữ viết sai (gạch dài, thiếu khoảng trắng...) vẫn nhận ra được
Public Function LaTieuNgu(ByVal s As String) As Boolean
    Dim f As String
    f = Fold(CleanText(s))
    LaTieuNgu = (InStr(f, "DOC LAP") > 0 And InStr(f, "TU DO") > 0 And InStr(f, "HANH PHUC") > 0)
End Function

Public Function LaQuocHieu(ByVal s As String) As Boolean
    Dim f As String
    f = Replace(Fold(CleanText(s)), " ", "")
    LaQuocHieu = (InStr(f, "CONGHOAXAHOICHUNGHIAVIETNAM") > 0)
End Function

Public Function LaSoKyHieu(ByVal s As String) As Boolean
    Dim f As String
    f = Fold(CleanText(s))
    If Left$(f, 2) <> "SO" Then Exit Function
    f = Trim$(Mid$(f, 3))
    LaSoKyHieu = (Left$(f, 1) = ":" Or InStr(f, "/") > 0)
End Function

Public Function LaNgayThang(ByVal s As String) As Boolean
    Dim f As String
    f = Fold(CleanText(s))
    LaNgayThang = (InStr(f, "NGAY") > 0 And InStr(f, "THANG") > 0 And InStr(f, "NAM ") > 0 And Len(f) < 90)
End Function

Public Function LaDoKhan(ByVal s As String) As Boolean
    Dim f As String
    f = Fold(CleanText(s))
    LaDoKhan = (f = "KHAN" Or f = "THUONG KHAN" Or f = "HOA TOC" Or f = "HOA TOC HEN GIO")
End Function
