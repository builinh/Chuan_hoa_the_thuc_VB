Attribute VB_Name = "modRibbon"
'==============================================================================
' Các hàm gọi lại (callback) của tab Ribbon "CỤC ATBXHN"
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

'--- Chuẩn hóa / kiểm tra -----------------------------------------------------
Public Sub ATB_ChuanHoa(ByVal control As Object)
    ChuanHoaTheThuc
End Sub

Public Sub ATB_KiemTra(ByVal control As Object)
    KiemTraTheThuc
End Sub

Public Sub ATB_HoanTac(ByVal control As Object)
    HoanTac
End Sub

'--- Tạo văn bản mẫu (tag của nút = mã mẫu) -------------------------------------
Public Sub ATB_TaoMau(ByVal control As Object)
    TaoMau control.Tag
End Sub

'--- Chèn khối -----------------------------------------------------------------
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

'--- Đơn vị soạn thảo (danh sách lấy từ cấu hình) -------------------------------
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

'--- Hình thức ký --------------------------------------------------------------
Public Sub ATB_HinhThuc_Sel(ByVal control As Object, ByRef index)
    index = HinhThucKy()
End Sub

Public Sub ATB_HinhThuc_Act(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    SetCfg "HinhThucKy", CStr(selectedIndex)
End Sub

'--- Cỡ chữ, giãn dòng ---------------------------------------------------------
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

'--- Ô nhập: người ký, chức vụ người ký, người soạn -----------------------------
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

'--- Cài đặt, hướng dẫn --------------------------------------------------------
Public Sub ATB_CaiDat(ByVal control As Object)
    frmCaiDat.Show
    LamMoiRibbon
End Sub

Public Sub ATB_HuongDan(ByVal control As Object)
    Dim s As String
    s = "ADD-IN CHUẨN HÓA THỂ THỨC VĂN BẢN - CỤC AN TOÀN BỨC XẠ VÀ HẠT NHÂN" & vbCrLf
    s = s & "Phiên bản " & APP_VERSION & " - theo Nghị định 30/2020/NĐ-CP về công tác văn thư" & vbCrLf & vbCrLf
    s = s & "1. Chuẩn hóa thể thức: sửa khổ giấy, lề, phông, Quốc hiệu - Tiêu ngữ, tên cơ quan, " & _
        "số ký hiệu, ngày tháng, tên loại, trích yếu, nội dung, chữ ký, nơi nhận, số trang; " & _
        "sau đó hiện báo cáo các điểm cần kiểm tra." & vbCrLf
    s = s & "2. Kiểm tra: chỉ liệt kê điểm chưa đúng, không sửa văn bản." & vbCrLf
    s = s & "3. Hoàn tác: trả lại văn bản như trước lần chuẩn hóa (hoặc Ctrl+Z)." & vbCrLf
    s = s & "4. Văn bản mới: tạo văn bản mẫu đúng thể thức; chỗ cần điền tô vàng [ ... ]." & vbCrLf
    s = s & "5. Chèn: phần đầu, khối chữ ký - nơi nhận, số trang cho văn bản đang soạn." & vbCrLf
    s = s & "6. Nhóm Người ký - Đơn vị: chọn đơn vị soạn thảo, hình thức ký (KT., TL., Q.), " & _
        "họ tên người ký, chức vụ, viết tắt người soạn; dùng khi tạo văn bản mẫu." & vbCrLf
    s = s & "7. Cài đặt cơ quan: tên cơ quan chủ quản, cơ quan ban hành, viết tắt, địa danh, danh sách đơn vị."
    MsgW s, vbInformation, "Hướng dẫn"
End Sub
