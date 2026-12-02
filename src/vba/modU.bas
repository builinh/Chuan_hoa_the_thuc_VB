Attribute VB_Name = "modU"
'==============================================================================
' Add-in Chuẩn hóa thể thức văn bản - Cục An toàn bức xạ và hạt nhân
' Module tiện ích: giải mã chuỗi Unicode, hộp thoại Unicode, cấu hình.
'
' Ghi chú mã nguồn: tệp .bas trong src/vba viết bằng UTF-8 cho dễ đọc.
' Công cụ build/gen_vba.py chuyển mọi chuỗi có dấu thành U("\uXXXX...")
' vì trình soạn VBA chỉ đọc mã ANSI.
'==============================================================================
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, _
    ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

Public Const APP_KEY As String = "ChuanHoaATBXHN"
Public Const APP_VERSION As String = "1.0.0"

Public Const FONT_VB As String = "Times New Roman"

' Khoảng cách tối thiểu (pt) giữa dòng chức vụ (vd CỤC TRƯỞNG) và họ tên người ký, để chữ ký và đóng dấu
Public Const KHOANG_KY As Single = 102

' Chế độ im lặng (dùng khi chạy kiểm thử tự động: không hiện hộp thoại)
Public g_Silent As Boolean
Public g_LastReport As String

Private m_FoldFrom As String
Private m_FoldTo As String

'------------------------------------------------------------------------------
' Giải mã chuỗi chứa \uXXXX thành Unicode
'------------------------------------------------------------------------------
Public Function U(ByVal s As String) As String
    Dim i As Long, n As Long, out As String, c As String
    n = Len(s)
    i = 1
    Do While i <= n
        c = Mid$(s, i, 1)
        If c = "\" And i + 5 <= n Then
            If Mid$(s, i + 1, 1) = "u" Then
                out = out & ChrW(CLng("&H" & Mid$(s, i + 2, 4)))
                i = i + 6
            Else
                out = out & c
                i = i + 1
            End If
        Else
            out = out & c
            i = i + 1
        End If
    Loop
    U = out
End Function

'------------------------------------------------------------------------------
' Bỏ dấu tiếng Việt và in hoa để so khớp (vd "Cộng hòa" -> "CONG HOA")
'------------------------------------------------------------------------------
' giuHoaThuong = True: chỉ bỏ dấu, giữ chữ hoa/thường (dùng khi đo độ rộng chữ)
Public Function Fold(ByVal s As String, Optional ByVal giuHoaThuong As Boolean = False) As String
    Dim i As Long, p As Long, c As String, out As String
    If Len(m_FoldFrom) = 0 Then
        m_FoldFrom = "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộ"
        m_FoldFrom = m_FoldFrom & "ơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
        m_FoldFrom = m_FoldFrom & "ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘ"
        m_FoldFrom = m_FoldFrom & "ƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ"
        m_FoldTo = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooo"
        m_FoldTo = m_FoldTo & "uuuuuuuuuuuyyyyyd"
        m_FoldTo = m_FoldTo & "AAAAAAAAAAAAAAAAAEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOO"
        m_FoldTo = m_FoldTo & "UUUUUUUUUUUYYYYYD"
    End If
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If AscW(c) > 127 Or AscW(c) < 0 Then
            p = InStr(1, m_FoldFrom, c, vbBinaryCompare)
            If p > 0 Then
                c = Mid$(m_FoldTo, p, 1)
            ElseIf AscW(c) = 160 Then
                c = " "
            ElseIf AscW(c) >= &H300 And AscW(c) <= &H36F Then
                c = "" ' dấu tổ hợp
            End If
        End If
        out = out & c
    Next i
    If giuHoaThuong Then Fold = out Else Fold = UCase$(out)
End Function

' Viết hoa tiếng Việt (UCase$ xử lý đúng ký tự Unicode trong chuỗi VBA)
Public Function VUpper(ByVal s As String) As String
    VUpper = UCase$(s)
End Function

' Chuỗi chuẩn hóa khoảng trắng: bỏ ký tự điều khiển, gộp khoảng trắng
Public Function CleanText(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanText = Trim$(s)
End Function

'------------------------------------------------------------------------------
' Hộp thoại Unicode (MsgBox của VBA không hiển thị được tiếng Việt có dấu)
'------------------------------------------------------------------------------
Public Function MsgW(ByVal text As String, Optional ByVal flags As Long = vbInformation, _
                     Optional ByVal caption As String = "") As VbMsgBoxResult
    If Len(caption) = 0 Then caption = "Chuẩn hóa thể thức - Cục ATBXHN"
    If g_Silent Then
        g_LastReport = text
        If (flags And vbYesNo) = vbYesNo Then
            MsgW = vbYes
        Else
            MsgW = vbOK
        End If
        Exit Function
    End If
    MsgW = MessageBoxW(0, StrPtr(text), StrPtr(caption), flags Or &H40000) ' MB_TOPMOST
End Function

'------------------------------------------------------------------------------
' Cấu hình (lưu trong HKCU\Software\VB and VBA Program Settings\ChuanHoaATBXHN)
'------------------------------------------------------------------------------
Public Function GetCfg(ByVal key As String, Optional ByVal def As String = "") As String
    Dim v As String
    v = GetSetting(APP_KEY, "Config", key, Chr$(1))
    If v = Chr$(1) Then
        GetCfg = def
    Else
        GetCfg = U(v)
    End If
End Function

Public Sub SetCfg(ByVal key As String, ByVal value As String)
    ' Lưu dạng \uXXXX để registry ANSI không làm hỏng tiếng Việt
    SaveSetting APP_KEY, "Config", key, EncodeU(value)
End Sub

Public Function EncodeU(ByVal s As String) As String
    Dim i As Long, c As String, out As String, code As Long
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        code = AscW(c) And &HFFFF&
        If code > 127 Or c = "\" Then
            out = out & "\u" & Right$("0000" & Hex$(code), 4)
        Else
            out = out & c
        End If
    Next i
    EncodeU = out
End Function

Public Function CfgChuQuan() As String
    CfgChuQuan = GetCfg("ChuQuan", "BỘ KHOA HỌC VÀ CÔNG NGHỆ")
End Function

' Tên cơ quan ban hành; dấu | để xuống dòng
Public Function CfgCoQuan() As String
    CfgCoQuan = GetCfg("CoQuan", "CỤC AN TOÀN BỨC XẠ VÀ HẠT NHÂN")
End Function

' Tên cơ quan viết thường (dùng trong câu văn)
Public Function CfgTenThuong() As String
    CfgTenThuong = GetCfg("TenThuong", "Cục An toàn bức xạ và hạt nhân")
End Function

Public Function CfgVietTat() As String
    CfgVietTat = GetCfg("VietTat", "ATBXHN")
End Function

Public Function CfgDiaDanh() As String
    CfgDiaDanh = GetCfg("DiaDanh", "Hà Nội")
End Function

Public Function CfgThuTruong() As String
    CfgThuTruong = GetCfg("ThuTruong", "CỤC TRƯỞNG")
End Function

Public Function CfgCapPho() As String
    CfgCapPho = GetCfg("CapPho", "PHÓ CỤC TRƯỞNG")
End Function

' Danh sách đơn vị: mỗi mục "Tên=Viết tắt", phân cách bằng dấu ;
Public Function CfgDonVi() As String
    Dim def As String
    def = "Ban Thẩm định cấp phép=CP;Ban Chính sách và Pháp chế=CSPC;"
    def = def & "Ban Hợp tác quốc tế, An ninh và Thanh sát hạt nhân=HTAT;"
    def = def & "Thanh tra An toàn bức xạ và hạt nhân=TTra;Văn phòng=VP;"
    def = def & "Trung tâm Thông tin và Đào tạo=TTĐT;Trung tâm Hỗ trợ kỹ thuật=HTKT"
    CfgDonVi = GetCfg("DonVi", def)
End Function

Public Function DonViCount() As Long
    Dim a() As String
    If Len(Trim$(CfgDonVi())) = 0 Then
        DonViCount = 0
    Else
        a = Split(CfgDonVi(), ";")
        DonViCount = UBound(a) + 1
    End If
End Function

' Trả về tên (part=0) hoặc viết tắt (part=1) của đơn vị thứ idx (0-based)
Public Function DonViAt(ByVal idx As Long, ByVal part As Long) As String
    Dim a() As String, b() As String
    a = Split(CfgDonVi(), ";")
    If idx < 0 Or idx > UBound(a) Then Exit Function
    b = Split(a(idx), "=")
    If UBound(b) < 0 Then Exit Function
    If part = 0 Then
        DonViAt = Trim$(b(0))
    ElseIf UBound(b) >= 1 Then
        DonViAt = Trim$(b(1))
    End If
End Function

' Viết tắt đơn vị soạn thảo đang chọn trên Ribbon
Public Function DonViHienTai() As String
    Dim i As Long
    i = CLng(Val(GetCfg("DonViIdx", "0")))
    DonViHienTai = DonViAt(i, 1)
End Function

' Hình thức ký: 0 = Cục trưởng ký; 1 = KT. Cục trưởng / Phó Cục trưởng; 2 = Q. Cục trưởng;
'               3 = TL. Cục trưởng; 4 = TUQ. Cục trưởng
Public Function HinhThucKy() As Long
    HinhThucKy = CLng(Val(GetCfg("HinhThucKy", "0")))
End Function

' Các dòng chức vụ/quyền hạn trong khối chữ ký (phân cách bằng |)
Public Function DongChucVuKy() As String
    Dim tt As String, cv As String
    tt = VUpper(CfgThuTruong())
    cv = VUpper(Trim$(GetCfg("ChucVuKy", "")))
    Select Case HinhThucKy()
        Case 1
            If Len(cv) = 0 Then cv = VUpper(CfgCapPho())
            DongChucVuKy = "KT. " & tt & "|" & cv
        Case 2
            DongChucVuKy = "Q. " & tt
        Case 3
            If Len(cv) = 0 Then cv = "CHÁNH VĂN PHÒNG"
            DongChucVuKy = "TL. " & tt & "|" & cv
        Case 4
            If Len(cv) = 0 Then cv = "[CHỨC VỤ]"
            DongChucVuKy = "TUQ. " & tt & "|" & cv
        Case Else
            DongChucVuKy = tt
    End Select
End Function

Public Function NguoiKy() As String
    NguoiKy = Trim$(GetCfg("NguoiKy", ""))
End Function

Public Function NguoiSoan() As String
    NguoiSoan = Trim$(GetCfg("NguoiSoan", ""))
End Function

' Cỡ chữ nội dung: 13 hoặc 14
Public Function CoChuNoiDung() As Single
    CoChuNoiDung = CSng(Val(GetCfg("CoChu", "14")))
    If CoChuNoiDung < 13 Or CoChuNoiDung > 14 Then CoChuNoiDung = 14
End Function

' Giãn dòng nội dung (bội số): 1; 1.15; 1.3; 1.5
Public Function GianDong() As Single
    GianDong = CSng(Val(GetCfg("GianDong", "1.15")))
    If GianDong < 1 Or GianDong > 1.5 Then GianDong = 1.15
End Function

Public Function DanhSoTrang() As Boolean
    DanhSoTrang = (GetCfg("DanhSoTrang", "1") = "1")
End Function
