Attribute VB_Name = "modChuoi"
'==============================================================================
' Cac ham chuan hoa chuoi theo ND 30/2020/ND-CP (khong thao tac van ban, de kiem thu)
'==============================================================================
Option Explicit

Public Function TxtQuocHieu() As String
    TxtQuocHieu = U("C\u1ED8NG H\u00D2A X\u00C3 H\u1ED8I CH\u1EE6 NGH\u0128A VI\u1EC6T NAM")
End Function

Public Function TxtTieuNgu() As String
    TxtTieuNgu = U("\u0110\u1ED9c l\u1EADp - T\u1EF1 do - H\u1EA1nh ph\u00FAc")
End Function

Private Function Pad2(ByVal n As Long) As String
    If n < 10 Then Pad2 = "0" & CStr(n) Else Pad2 = CStr(n)
End Function

' Doc tu khoa kw (bo khoang trang truoc) tai vi tri pos cua chuoi da bo dau
Private Function DocTu(ByVal f As String, ByRef pos As Long, ByVal kw As String) As Boolean
    Do While Mid$(f, pos, 1) = " " Or Mid$(f, pos, 1) = ","
        pos = pos + 1
    Loop
    If Mid$(f, pos, Len(kw)) = kw Then
        pos = pos + Len(kw)
        DocTu = True
    End If
End Function

' Doc toi da maxLen chu so (bo khoang trang truoc)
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
' "So : 5 / QD - ATBXHN"  ->  "So: 05/QD-ATBXHN"
' So de trong (van thu dien)  ->  "So:      /QD-ATBXHN"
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
        ' chua co ky hieu
        If Len(rest) = 0 Then ChuanSoKyHieu = U("S\u1ED1:") Else ChuanSoKyHieu = U("S\u1ED1: ") & rest
        Exit Function
    End If
    so = Trim$(Left$(rest, p - 1))
    kh = Trim$(Mid$(rest, p + 1))
    kh = Replace(kh, " ", "")
    kh = Replace(kh, ChrW(&H2013), "-")   ' gach ngang dai -> gach noi
    kh = Replace(kh, ChrW(&H2014), "-")
    so = Replace(so, " ", "")
    so = Replace(so, ".", "")
    If Len(so) = 0 Then
        ChuanSoKyHieu = U("S\u1ED1:") & Space$(6) & "/" & kh
    ElseIf IsNumeric(so) And InStr(so, ",") = 0 Then
        ChuanSoKyHieu = U("S\u1ED1: ") & Pad2(CLng(so)) & "/" & kh
    Else
        ChuanSoKyHieu = U("S\u1ED1: ") & so & "/" & kh
    End If
End Function

'------------------------------------------------------------------------------
' "Ha Noi , ngay 5 thang 2 nam 2026"  ->  "Ha Noi, ngay 05 thang 02 nam 2026"
' Ngay nho hon 10 va thang 1, 2 ghi them so 0; ngay/thang trong giu khoang trong.
' ok = False neu khong nhan dang duoc.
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
    ChuanNgayThang = diaDanh & U("ng\u00E0y ") & d & U(" th\u00E1ng ") & mo & U(" n\u0103m ") & y
    ChuanNgayThang = Replace(ChuanNgayThang, " " & Space$(6) & " ", Space$(6))
    ok = True
End Function

' Ngay thang theo the thuc cho ngay cu the (hoac de trong ngay, thang)
Public Function NgayThangTheoThuc(ByVal diaDanh As String, Optional ByVal coNgay As Boolean = False, _
                                  Optional ByVal dt As Date) As String
    Dim m As Long
    If Not coNgay Then
        NgayThangTheoThuc = diaDanh & U(", ng\u00E0y") & Space$(6) & U("th\u00E1ng") & Space$(6) & U("n\u0103m ") & Year(Date)
        Exit Function
    End If
    m = Month(dt)
    NgayThangTheoThuc = diaDanh & U(", ng\u00E0y ") & Pad2(Day(dt)) & U(" th\u00E1ng ") & _
        IIf(m <= 2, Pad2(m), CStr(m)) & U(" n\u0103m ") & Year(dt)
End Function

'------------------------------------------------------------------------------
' Trich yeu cong van: "v/v  abc" -> "V/v abc"
'------------------------------------------------------------------------------
Public Function ChuanVv(ByVal s As String) As String
    s = CleanText(s)
    If UCase$(Left$(s, 3)) = "V/V" Then s = Trim$(Mid$(s, 4))
    If Left$(s, 1) = ":" Then s = Trim$(Mid$(s, 2))
    ChuanVv = "V/v " & s
End Function

'------------------------------------------------------------------------------
' Dong noi nhan: "+ Nhu tren ," -> "- Nhu tren;" ; dong cuoi ket thuc bang "."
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
    ' "Luu VT" -> "Luu: VT"
    If Fold(Left$(s, 3)) = "LUU" And Mid$(s, 4, 1) <> ":" Then s = U("L\u01B0u:") & " " & Trim$(Mid$(s, 4))
    ChuanDongNoiNhan = "- " & s & IIf(laDongCuoi, ".", ";")
End Function

' Ten cac loai van ban (khong dau, in hoa) de nhan dien ten loai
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

' Tieu ngu viet sai (gach dai, thieu khoang trang...) van nhan ra duoc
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
