Attribute VB_Name = "modU"
'==============================================================================
' Add-in Chuan hoa the thuc van ban - Cuc An toan buc xa va hat nhan
' Module tien ich: giai ma chuoi Unicode, hop thoai Unicode, cau hinh.
'
' Ghi chu ma nguon: tep .bas trong src/vba viet bang UTF-8 cho de doc.
' Cong cu build/gen_vba.py chuyen moi chuoi co dau thanh U("\uXXXX...")
' vi trinh soan VBA chi doc ma ANSI.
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

' Khoang cach toi thieu (pt) giua dong chuc vu (vd CUC TRUONG) va ho ten nguoi ky, de chu ky va dong dau
Public Const KHOANG_KY As Single = 102

' Che do im lang (dung khi chay kiem thu tu dong: khong hien hop thoai)
Public g_Silent As Boolean
Public g_LastReport As String

Private m_FoldFrom As String
Private m_FoldTo As String

'------------------------------------------------------------------------------
' Giai ma chuoi chua \uXXXX thanh Unicode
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
' Bo dau tieng Viet va in hoa de so khop (vd "Cong hoa" -> "CONG HOA")
'------------------------------------------------------------------------------
' giuHoaThuong = True: chi bo dau, giu chu hoa/thuong (dung khi do do rong chu)
Public Function Fold(ByVal s As String, Optional ByVal giuHoaThuong As Boolean = False) As String
    Dim i As Long, p As Long, c As String, out As String
    If Len(m_FoldFrom) = 0 Then
        m_FoldFrom = U("\u00E0\u00E1\u1EA3\u00E3\u1EA1\u0103\u1EB1\u1EAF\u1EB3\u1EB5\u1EB7\u00E2\u1EA7\u1EA5\u1EA9\u1EAB\u1EAD\u00E8\u00E9\u1EBB\u1EBD\u1EB9\u00EA\u1EC1\u1EBF\u1EC3\u1EC5\u1EC7\u00EC\u00ED\u1EC9\u0129\u1ECB\u00F2\u00F3\u1ECF\u00F5\u1ECD\u00F4\u1ED3\u1ED1\u1ED5\u1ED7\u1ED9")
        m_FoldFrom = m_FoldFrom & U("\u01A1\u1EDD\u1EDB\u1EDF\u1EE1\u1EE3\u00F9\u00FA\u1EE7\u0169\u1EE5\u01B0\u1EEB\u1EE9\u1EED\u1EEF\u1EF1\u1EF3\u00FD\u1EF7\u1EF9\u1EF5\u0111")
        m_FoldFrom = m_FoldFrom & U("\u00C0\u00C1\u1EA2\u00C3\u1EA0\u0102\u1EB0\u1EAE\u1EB2\u1EB4\u1EB6\u00C2\u1EA6\u1EA4\u1EA8\u1EAA\u1EAC\u00C8\u00C9\u1EBA\u1EBC\u1EB8\u00CA\u1EC0\u1EBE\u1EC2\u1EC4\u1EC6\u00CC\u00CD\u1EC8\u0128\u1ECA\u00D2\u00D3\u1ECE\u00D5\u1ECC\u00D4\u1ED2\u1ED0\u1ED4\u1ED6\u1ED8")
        m_FoldFrom = m_FoldFrom & U("\u01A0\u1EDC\u1EDA\u1EDE\u1EE0\u1EE2\u00D9\u00DA\u1EE6\u0168\u1EE4\u01AF\u1EEA\u1EE8\u1EEC\u1EEE\u1EF0\u1EF2\u00DD\u1EF6\u1EF8\u1EF4\u0110")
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
                c = "" ' dau to hop
            End If
        End If
        out = out & c
    Next i
    If giuHoaThuong Then Fold = out Else Fold = UCase$(out)
End Function

' Viet hoa tieng Viet (UCase$ xu ly dung ky tu Unicode trong chuoi VBA)
Public Function VUpper(ByVal s As String) As String
    VUpper = UCase$(s)
End Function

' Chuoi chuan hoa khoang trang: bo ky tu dieu khien, gop khoang trang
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
' Hop thoai Unicode (MsgBox cua VBA khong hien thi duoc tieng Viet co dau)
'------------------------------------------------------------------------------
Public Function MsgW(ByVal text As String, Optional ByVal flags As Long = vbInformation, _
                     Optional ByVal caption As String = "") As VbMsgBoxResult
    If Len(caption) = 0 Then caption = U("Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c - C\u1EE5c ATBXHN")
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
' Cau hinh (luu trong HKCU\Software\VB and VBA Program Settings\ChuanHoaATBXHN)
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
    ' Luu dang \uXXXX de registry ANSI khong lam hong tieng Viet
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
    CfgChuQuan = GetCfg("ChuQuan", U("B\u1ED8 KHOA H\u1ECCC V\u00C0 C\u00D4NG NGH\u1EC6"))
End Function

' Ten co quan ban hanh; dau | de xuong dong
Public Function CfgCoQuan() As String
    CfgCoQuan = GetCfg("CoQuan", U("C\u1EE4C AN TO\u00C0N B\u1EE8C X\u1EA0 V\u00C0 H\u1EA0T NH\u00C2N"))
End Function

' Ten co quan viet thuong (dung trong cau van)
Public Function CfgTenThuong() As String
    CfgTenThuong = GetCfg("TenThuong", U("C\u1EE5c An to\u00E0n b\u1EE9c x\u1EA1 v\u00E0 h\u1EA1t nh\u00E2n"))
End Function

Public Function CfgVietTat() As String
    CfgVietTat = GetCfg("VietTat", "ATBXHN")
End Function

Public Function CfgDiaDanh() As String
    CfgDiaDanh = GetCfg("DiaDanh", U("H\u00E0 N\u1ED9i"))
End Function

Public Function CfgThuTruong() As String
    CfgThuTruong = GetCfg("ThuTruong", U("C\u1EE4C TR\u01AF\u1EDENG"))
End Function

Public Function CfgCapPho() As String
    CfgCapPho = GetCfg("CapPho", U("PH\u00D3 C\u1EE4C TR\u01AF\u1EDENG"))
End Function

' Danh sach don vi: moi muc "Ten=Viet tat", phan cach bang dau ;
Public Function CfgDonVi() As String
    Dim def As String
    def = U("Ban Th\u1EA9m \u0111\u1ECBnh c\u1EA5p ph\u00E9p=CP;Ban Ch\u00EDnh s\u00E1ch v\u00E0 Ph\u00E1p ch\u1EBF=CSPC;")
    def = def & U("Ban H\u1EE3p t\u00E1c qu\u1ED1c t\u1EBF, An ninh v\u00E0 Thanh s\u00E1t h\u1EA1t nh\u00E2n=HTAT;")
    def = def & U("Thanh tra An to\u00E0n b\u1EE9c x\u1EA1 v\u00E0 h\u1EA1t nh\u00E2n=TTra;V\u0103n ph\u00F2ng=VP;")
    def = def & U("Trung t\u00E2m Th\u00F4ng tin v\u00E0 \u0110\u00E0o t\u1EA1o=TT\u0110T;Trung t\u00E2m H\u1ED7 tr\u1EE3 k\u1EF9 thu\u1EADt=HTKT")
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

' Tra ve ten (part=0) hoac viet tat (part=1) cua don vi thu idx (0-based)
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

' Viet tat don vi soan thao dang chon tren Ribbon
Public Function DonViHienTai() As String
    Dim i As Long
    i = CLng(Val(GetCfg("DonViIdx", "0")))
    DonViHienTai = DonViAt(i, 1)
End Function

' Hinh thuc ky: 0 = Cuc truong ky; 1 = KT. Cuc truong / Pho Cuc truong; 2 = Q. Cuc truong;
'               3 = TL. Cuc truong; 4 = TUQ. Cuc truong
Public Function HinhThucKy() As Long
    HinhThucKy = CLng(Val(GetCfg("HinhThucKy", "0")))
End Function

' Cac dong chuc vu/quyen han trong khoi chu ky (phan cach bang |)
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
            If Len(cv) = 0 Then cv = U("CH\u00C1NH V\u0102N PH\u00D2NG")
            DongChucVuKy = "TL. " & tt & "|" & cv
        Case 4
            If Len(cv) = 0 Then cv = U("[CH\u1EE8C V\u1EE4]")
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

' Co chu noi dung: 13 hoac 14
Public Function CoChuNoiDung() As Single
    CoChuNoiDung = CSng(Val(GetCfg("CoChu", "14")))
    If CoChuNoiDung < 13 Or CoChuNoiDung > 14 Then CoChuNoiDung = 14
End Function

' Gian dong noi dung (boi so): 1; 1.15; 1.3; 1.5
Public Function GianDong() As Single
    GianDong = CSng(Val(GetCfg("GianDong", "1.15")))
    If GianDong < 1 Or GianDong > 1.5 Then GianDong = 1.15
End Function

Public Function DanhSoTrang() As Boolean
    DanhSoTrang = (GetCfg("DanhSoTrang", "1") = "1")
End Function
