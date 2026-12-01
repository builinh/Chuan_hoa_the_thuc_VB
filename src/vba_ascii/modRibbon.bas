Attribute VB_Name = "modRibbon"
'==============================================================================
' Cac ham goi lai (callback) cua tab Ribbon "CUC ATBXHN"
'==============================================================================
Option Explicit

Private m_Ribbon As Object

Public Sub ATB_OnLoad(ByVal ribbon As Object)
    Set m_Ribbon = ribbon
End Sub

Public Sub LamMoiRibbon()
    On Error Resume Next
    If Not m_Ribbon Is Nothing Then m_Ribbon.Invalidate
End Sub

'--- Chuan hoa / kiem tra -----------------------------------------------------
Public Sub ATB_ChuanHoa(ByVal control As Object)
    ChuanHoaTheThuc
End Sub

Public Sub ATB_KiemTra(ByVal control As Object)
    KiemTraTheThuc
End Sub

Public Sub ATB_HoanTac(ByVal control As Object)
    HoanTac
End Sub

'--- Tao van ban mau (tag cua nut = ma mau) -------------------------------------
Public Sub ATB_TaoMau(ByVal control As Object)
    TaoMau control.Tag
End Sub

'--- Chen khoi -----------------------------------------------------------------
Public Sub ATB_ChenPhanDauCV(ByVal control As Object)
    ChenPhanDau True
End Sub

Public Sub ATB_ChenPhanDauTL(ByVal control As Object)
    ChenPhanDau False
End Sub

Public Sub ATB_ChenChuKy(ByVal control As Object)
    ChenChuKy
End Sub

Public Sub ATB_ChenSoTrang(ByVal control As Object)
    ChenSoTrang
End Sub

'--- Don vi soan thao (danh sach lay tu cau hinh) -------------------------------
Public Sub ATB_DonVi_Count(ByVal control As Object, ByRef count)
    count = DonViCount()
End Sub

Public Sub ATB_DonVi_Label(ByVal control As Object, ByVal index As Integer, ByRef label)
    label = DonViAt(index, 0) & " (" & DonViAt(index, 1) & ")"
End Sub

Public Sub ATB_DonVi_Sel(ByVal control As Object, ByRef index)
    index = CLng(Val(GetCfg("DonViIdx", "0")))
    If index >= DonViCount() Then index = 0
End Sub

Public Sub ATB_DonVi_Act(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCfg "DonViIdx", CStr(selectedIndex)
End Sub

'--- Hinh thuc ky --------------------------------------------------------------
Public Sub ATB_HinhThuc_Sel(ByVal control As Object, ByRef index)
    index = HinhThucKy()
End Sub

Public Sub ATB_HinhThuc_Act(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCfg "HinhThucKy", CStr(selectedIndex)
End Sub

'--- Co chu, gian dong ---------------------------------------------------------
Public Sub ATB_CoChu_Sel(ByVal control As Object, ByRef index)
    index = IIf(CoChuNoiDung() = 13, 0, 1)
End Sub

Public Sub ATB_CoChu_Act(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCfg "CoChu", IIf(selectedIndex = 0, "13", "14")
End Sub

Public Sub ATB_GianDong_Sel(ByVal control As Object, ByRef index)
    Select Case CLng(GianDong() * 100)
        Case 100: index = 0
        Case 130: index = 2
        Case 150: index = 3
        Case Else: index = 1
    End Select
End Sub

Public Sub ATB_GianDong_Act(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCfg "GianDong", Choose(selectedIndex + 1, "1", "1.15", "1.3", "1.5")
End Sub

Public Sub ATB_SoTrang_Pressed(ByVal control As Object, ByRef pressed)
    pressed = DanhSoTrang()
End Sub

Public Sub ATB_SoTrang_Act(ByVal control As Object, ByVal pressed As Boolean)
    SetCfg "DanhSoTrang", IIf(pressed, "1", "0")
End Sub

'--- O nhap: nguoi ky, chuc vu nguoi ky, nguoi soan -----------------------------
Public Sub ATB_GetText(ByVal control As Object, ByRef text)
    Select Case control.ID
        Case "edtNguoiKy": text = NguoiKy()
        Case "edtChucVu": text = GetCfg("ChucVuKy", "")
        Case "edtNguoiSoan": text = NguoiSoan()
    End Select
End Sub

Public Sub ATB_OnChange(ByVal control As Object, ByVal text As String)
    Select Case control.ID
        Case "edtNguoiKy": SetCfg "NguoiKy", Trim$(text)
        Case "edtChucVu": SetCfg "ChucVuKy", Trim$(text)
        Case "edtNguoiSoan": SetCfg "NguoiSoan", Trim$(text)
    End Select
End Sub

'--- Cai dat, huong dan --------------------------------------------------------
Public Sub ATB_CaiDat(ByVal control As Object)
    frmCaiDat.Show
    LamMoiRibbon
End Sub

Public Sub ATB_HuongDan(ByVal control As Object)
    Dim s As String
    s = U("ADD-IN CHU\u1EA8N H\u00D3A TH\u1EC2 TH\u1EE8C V\u0102N B\u1EA2N - C\u1EE4C AN TO\u00C0N B\u1EE8C X\u1EA0 V\u00C0 H\u1EA0T NH\u00C2N") & vbCrLf
    s = s & U("Phi\u00EAn b\u1EA3n ") & APP_VERSION & U(" - theo Ngh\u1ECB \u0111\u1ECBnh 30/2020/N\u0110-CP v\u1EC1 c\u00F4ng t\u00E1c v\u0103n th\u01B0") & vbCrLf & vbCrLf
    s = s & U("1. Chu\u1EA9n h\u00F3a th\u1EC3 th\u1EE9c: s\u1EEDa kh\u1ED5 gi\u1EA5y, l\u1EC1, ph\u00F4ng, Qu\u1ED1c hi\u1EC7u - Ti\u00EAu ng\u1EEF, t\u00EAn c\u01A1 quan, ") & _
        U("s\u1ED1 k\u00FD hi\u1EC7u, ng\u00E0y th\u00E1ng, t\u00EAn lo\u1EA1i, tr\u00EDch y\u1EBFu, n\u1ED9i dung, ch\u1EEF k\u00FD, n\u01A1i nh\u1EADn, s\u1ED1 trang; ") & _
        U("sau \u0111\u00F3 hi\u1EC7n b\u00E1o c\u00E1o c\u00E1c \u0111i\u1EC3m c\u1EA7n ki\u1EC3m tra.") & vbCrLf
    s = s & U("2. Ki\u1EC3m tra: ch\u1EC9 li\u1EC7t k\u00EA \u0111i\u1EC3m ch\u01B0a \u0111\u00FAng, kh\u00F4ng s\u1EEDa v\u0103n b\u1EA3n.") & vbCrLf
    s = s & U("3. Ho\u00E0n t\u00E1c: tr\u1EA3 l\u1EA1i v\u0103n b\u1EA3n nh\u01B0 tr\u01B0\u1EDBc l\u1EA7n chu\u1EA9n h\u00F3a (ho\u1EB7c Ctrl+Z).") & vbCrLf
    s = s & U("4. V\u0103n b\u1EA3n m\u1EDBi: t\u1EA1o v\u0103n b\u1EA3n m\u1EABu \u0111\u00FAng th\u1EC3 th\u1EE9c; ch\u1ED7 c\u1EA7n \u0111i\u1EC1n t\u00F4 v\u00E0ng [ ... ].") & vbCrLf
    s = s & U("5. Ch\u00E8n: ph\u1EA7n \u0111\u1EA7u, kh\u1ED1i ch\u1EEF k\u00FD - n\u01A1i nh\u1EADn, s\u1ED1 trang cho v\u0103n b\u1EA3n \u0111ang so\u1EA1n.") & vbCrLf
    s = s & U("6. Nh\u00F3m Ng\u01B0\u1EDDi k\u00FD - \u0110\u01A1n v\u1ECB: ch\u1ECDn \u0111\u01A1n v\u1ECB so\u1EA1n th\u1EA3o, h\u00ECnh th\u1EE9c k\u00FD (KT., TL., Q.), ") & _
        U("h\u1ECD t\u00EAn ng\u01B0\u1EDDi k\u00FD, ch\u1EE9c v\u1EE5, vi\u1EBFt t\u1EAFt ng\u01B0\u1EDDi so\u1EA1n; d\u00F9ng khi t\u1EA1o v\u0103n b\u1EA3n m\u1EABu.") & vbCrLf
    s = s & U("7. C\u00E0i \u0111\u1EB7t c\u01A1 quan: t\u00EAn c\u01A1 quan ch\u1EE7 qu\u1EA3n, c\u01A1 quan ban h\u00E0nh, vi\u1EBFt t\u1EAFt, \u0111\u1ECBa danh, danh s\u00E1ch \u0111\u01A1n v\u1ECB.")
    MsgW s, vbInformation, U("H\u01B0\u1EDBng d\u1EABn")
End Sub
