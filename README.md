# Add-in Chuẩn hóa Thể thức Văn bản – Cục An toàn bức xạ và hạt nhân

Add-in Microsoft Word (Windows) chuẩn hóa và tạo văn bản hành chính theo
**Nghị định 30/2020/NĐ-CP về công tác văn thư**, mặc định cho
**Bộ Khoa học và Công nghệ – Cục An toàn bức xạ và hạt nhân** (ký hiệu `ATBXHN`, địa danh Hà Nội).

Add-in là một template Word có macro (`.dotm`) đặt trong thư mục `Word\STARTUP`, thêm tab
**CỤC ATBXHN** vào Ribbon. Chạy hoàn toàn trên máy, không kết nối Internet.

## Cài đặt cho người dùng

1. Lấy bộ cài `Bo_Cai_Dat_ATBXHN.zip` (tạo bằng `build\Build-AddIn.ps1`, xem mục Build; không lưu trong repo vì là tệp nhị phân), giải nén.
2. Đóng Word, nhấp đúp `CaiDat_ATBXHN.bat`.
3. Mở lại Word → tab **CỤC ATBXHN**.

Hướng dẫn chi tiết: [`installer/HuongDan_SuDung.txt`](installer/HuongDan_SuDung.txt).

## Chức năng

| Nhóm | Chức năng |
|---|---|
| Thể thức văn bản | **Chuẩn hóa thể thức** (lề, phông, Quốc hiệu – Tiêu ngữ, tên cơ quan, số ký hiệu, ngày tháng, tên loại, trích yếu, nội dung, chữ ký, nơi nhận, số trang, kèm báo cáo); **Kiểm tra** (chỉ báo cáo); **Hoàn tác** |
| Tạo văn bản | 12 mẫu: Công văn, Quyết định, Quyết định ban hành Quy chế, Tờ trình, Báo cáo, Thông báo, Kế hoạch, Giấy mời, Biên bản, Hướng dẫn, **Phiếu trình giải quyết công việc** (hộp ý kiến lãnh đạo, tóm tắt nội dung, khối ký 4 cột, ý kiến lãnh đạo Văn phòng, nơi nhận), **Phiếu trình của đơn vị** (theo đơn vị soạn đang chọn; khối ký 3 cột Chuyên viên – Trưởng phòng – Lãnh đạo đơn vị); chèn phần đầu, khối chữ ký – nơi nhận, số trang |
| Người ký – Đơn vị | Đơn vị soạn (ký hiệu công văn, dòng "Lưu"), hình thức ký (KT., Q., TL., TUQ.), người ký, người soạn |
| Tùy chọn | Cỡ chữ 13/14, giãn dòng, số trang, **Cài đặt cơ quan** (đổi tên cơ quan, viết tắt, danh sách đơn vị) |

Thông số áp dụng (Phụ lục I, NĐ 30/2020): khổ A4; lề trên 20, dưới 20, trái 30, phải 15 mm;
Times New Roman; Quốc hiệu in hoa đậm cỡ 13; Tiêu ngữ đậm cỡ 14 có đường kẻ dài bằng dòng chữ;
tên cơ quan ban hành in hoa đậm, kẻ dưới 1/3–1/2 dòng chữ; "Số:" cỡ 13, số < 10 thêm 0;
địa danh ngày tháng nghiêng cỡ 14 (ngày < 10, tháng 1, 2 thêm 0); tên loại in hoa đậm cỡ 14;
trích yếu đậm cỡ 14; nội dung cỡ 13–14, căn đều, lùi đầu dòng 1,27 cm, cách đoạn 6 pt;
họ tên người ký cách dòng chức vụ tối thiểu 102 pt; "Nơi nhận:" nghiêng đậm cỡ 12, danh sách cỡ 11; số trang giữa lề trên, ẩn ở trang đầu.

## Cấu trúc mã nguồn

```
src/vba/            Mã VBA viết bằng UTF-8 (dễ đọc, sửa tại đây)
  modU.bas          Giải mã Unicode, hộp thoại Unicode, cấu hình (registry HKCU)
  modChuoi.bas      Chuẩn hóa chuỗi: số ký hiệu, ngày tháng, V/v, nơi nhận, nhận diện thành phần
  modVe.bas         Định dạng đoạn/phông, đường kẻ, đo độ rộng chữ, số trang
  modChuanHoa.bas   Chuẩn hóa văn bản đang mở
  modKiemTra.bas    Kiểm tra thể thức (chỉ báo cáo)
  modMau.bas        Văn bản mẫu, chèn phần đầu / chữ ký
  modRibbon.bas     Callback của Ribbon
  modTest.bas       Kiểm thử tự động trong Word
  frmCaiDat.*       Hộp thoại cài đặt cơ quan (bố cục JSON + mã)
src/vba_ascii/      Bản ASCII sinh tự động từ src/vba (VBA chỉ nhập được mã ANSI)
src/ribbon/         customUI14.xml – tab Ribbon
build/gen_vba.py    Chuyển src/vba -> src/vba_ascii (chuỗi có dấu -> U("\uXXXX"))
build/Build-AddIn.ps1  Đóng gói dist/ChuanHoa_ATBXHN.dotm và dist/Bo_Cai_Dat_ATBXHN.zip
build/Test-AddIn.ps1   Chạy kiểm thử trong Word, xuất test-output/ket_qua.txt + .docx/.pdf
installer/          .bat cài/gỡ và hướng dẫn sử dụng
dist/               (sinh ra khi build, không đưa vào git) ChuanHoa_ATBXHN.dotm và Bo_Cai_Dat_ATBXHN.zip
reference/          Bộ add-in mẫu (bên thứ ba) dùng để tham khảo khi thiết kế
```

## Build và kiểm thử (Windows, cần Microsoft Word)

```powershell
python build\gen_vba.py                      # khi sửa src/vba (hoặc dùng bản src/vba_ascii có sẵn)
powershell -ExecutionPolicy Bypass -File build\Build-AddIn.ps1
powershell -ExecutionPolicy Bypass -File build\Test-AddIn.ps1
```

`Build-AddIn.ps1` bật tạm "Trust access to the VBA project object model" (HKCU) trong lúc build
rồi trả lại giá trị cũ. `Test-AddIn.ps1` nạp add-in vào Word ẩn, chạy `modTest.ChayKiemThu`:
kiểm thử các hàm chuẩn hóa chuỗi, tạo đủ 12 mẫu và tự kiểm tra thể thức từng mẫu, chuẩn hóa một
văn bản sai thể thức điển hình rồi kiểm tra từng thành phần, chạy lại lần 2 và hoàn tác.

## Ghi chú

- Danh sách đơn vị và chữ viết tắt mặc định lấy theo Thông báo về ký hiệu viết tắt tên các đơn vị
  (CP, CSPC, HTAT, TTra, VP, TTĐT, HTKT); nếu có thay đổi, sửa trong **Cài đặt cơ quan**.
- Thư mục `reference/` giữ nguyên các tệp mẫu đã tải lên repo (bộ add-in của bên thứ ba);
  add-in của Cục được viết mới, không dùng lại mã của bộ mẫu.
