# Add-in Giá dự thầu (GiaDuThau.xlam)

Add-in Excel VBA lập **Bảng tổng hợp giá dự thầu** và **Bảng phân tích đơn giá** theo đúng mẫu
`CVKP60_Bảng giá dự thầu.xlsx`.

## Cài đặt

**Cách 1 – bộ cài (khuyên dùng):** tải `GiaDuThau_Setup.exe` trên
[Releases](https://github.com/khoacrab-97/addin_giaduthau/releases/latest), chạy, đóng Excel khi được nhắc → xong.
Mở Excel là có tab **Giá dự thầu**.

- Bộ cài chép add-in vào `%AppData%\Microsoft\AddIns` (thư mục Excel tin cậy sẵn) và đăng ký để Excel tự nạp
  (khóa `OPEN`/`OPENn` trong `HKCU\Software\Microsoft\Office\<phiên bản>\Excel\Options`; add-in khác đã có được giữ nguyên).
- Cài cho người dùng hiện tại, **không cần quyền Administrator**. Chạy lại bộ cài để cài đè / sửa lỗi.
- File exe chưa ký số nên Windows có thể hiện *"Windows protected your PC"* → bấm **More info → Run anyway**.
- **Phần mềm diệt virus chặn** (vd Kaspersky báo `HEUR:Trojan.Win32.Generic`): đây là báo nhầm do exe chưa ký số và
  ghi registry để Excel tự nạp add-in. Cách xử lý: dùng **Cách 2** (chỉ tải file `.xlam`), hoặc kiểm tra mã SHA256
  của file (`Get-FileHash GiaDuThau_Setup.exe`) khớp với bản phát hành rồi thêm vào danh sách loại trừ. Nên gửi file
  cho hãng xem lại (Kaspersky: <https://opentip.kaspersky.com>) để gỡ cảnh báo cho mọi máy.

**Cách 2 – thủ công:** chép `GiaDuThau.xlam` vào `%AppData%\Microsoft\AddIns`, rồi Excel → **File → Options →
Add-ins** → Manage: *Excel Add-ins* → **Go…** → tick **GiaDuThau** → OK.

**Gỡ:** Excel → File → Options → Add-ins → Go… → bỏ tick **GiaDuThau**, rồi xóa file
`%AppData%\Microsoft\AddIns\GiaDuThau.xlam`.

Yêu cầu: Excel 2010 trở lên trên Windows (32 hoặc 64-bit).

## Cách dùng

| Nút | Việc làm |
|---|---|
| **Tạo Bảng giá** | Chọn *Sheet mới* (thêm sheet "Bảng giá") hoặc *Sheet hiện tại* (tạo tại ô A1). Tạo tiêu đề, dòng 5 là tiêu đề cột, kẻ sẵn 50 dòng. |
| **Phân tích đơn giá** | Tạo sheet "Phân tích" (25 cột A→Y như mẫu, hệ số ở dòng 5), điền công thức Đơn giá `=VLOOKUP(Số TT,'Phân tích'!…,24,0)`, Thành tiền `=D*F`, `SUBTOTAL` từng hạng mục và dòng **Giá dự thầu**. |
| **Refresh** | Sau khi thêm/xóa/chèn công tác hoặc sửa khối lượng ở Bảng giá: dựng lại sheet Phân tích, **giữ nguyên** VL, NC, MTC đã nhập và các công thức sửa tay riêng từng dòng (vd hệ số 1.45612 của hạng mục cây xanh). Báo công tác mới cần nhập chi phí, dòng đã bị xóa, Số TT trùng. |
| **Thiết lập** | Sửa hệ số, thêm/xóa/sắp xếp cột, viết công thức cho sheet Phân tích (xem bên dưới). |
| **Cập nhật** | Kiểm tra bản mới trên [GitHub Releases](https://github.com/khoacrab-97/addin_giaduthau/releases), tải về và bật ngay, không cần khởi động lại Excel. |

### Nhập Bảng giá (từ dòng 6)

- Cột: **A** Số TT · **B** Mô tả · C Yêu cầu kỹ thuật · **D** Khối lượng · **E** Đơn vị tính · F, G do add-in điền.
- **Dòng hạng mục**: Số TT không có dấu chấm (`1`, `2`, `A`, `I`…) và **để trống khối lượng** → được tính `SUBTOTAL`, in đậm.
- **Dòng công tác**: có khối lượng (Số TT dạng `1.1`, `2.1.3`…) → có Đơn giá và Thành tiền.
- **Dòng diễn giải** (vd `2.1 Phần ống thoát nước:`): để trống khối lượng.
- Số TT phải **không trùng nhau** (là khóa để VLOOKUP và để Refresh nhận ra công tác).
- Cột A được định dạng Text nên gõ `1.10` vẫn giữ nguyên là `1.10`.

### Nhập Phân tích

Nhập chi phí **Vật liệu, Nhân công, Máy thi công** (cột E, F, G) cho từng công tác; các cột sau tự tính.
Hệ số có thể sửa thẳng ở dòng 5 (I5, J5, L5, M5, O5, Q5, S5, V5, W5) — lần Refresh/Thiết lập sau sẽ giữ giá trị này.

## Thiết lập: viết công thức cho cột

Mỗi cột có: **Mã cột**, **Nhóm**, **Loại**, **Hệ số**, **Tiêu đề**, **Công thức**, định dạng số, độ rộng.

- **Loại**
  - *Nguồn Bảng giá*: lấy từ cột A/B/C/D/E của Bảng giá (STT, MOTA, DVT, KL).
  - *Nhập*: người dùng nhập; được giữ lại khi Refresh.
  - *Công thức*: viết như công thức Excel, dùng được mọi hàm (ROUND, ROUNDDOWN, IF, MAX…).
- **Tham chiếu trong công thức**
  - `{MÃ}` → ô cùng dòng của cột có mã đó. Vd `=ROUND({T}*{HS}%,0)`.
  - `{HS}` → hệ số của chính cột này (ô dòng 5, tuyệt đối, vd `$L$5`).
  - `{HS:MÃ}` → hệ số của cột khác.
  - Nút **Chèn** chèn sẵn các tham chiếu này vào ô công thức.
- **Tiêu đề**: `{HS}` trong tiêu đề hiển thị giá trị hệ số, vd `Chi phí chung (C) C=T*{HS}%` → `="…C=T*"&L5&"%"` như file mẫu.
- **Nhóm**: các cột liền kề cùng nhóm được gộp ô ở dòng 6 (vd "Chi phí"). Hai nhóm trùng tên đứng cạnh nhau thì thêm `#1`, `#2` (phần sau `#` không hiển thị).
- **Có dòng tổng**: dòng 5 của cột là `SUBTOTAL(9,…)` (như cột Thành tiền T, Y).
- **Là cột Đơn giá dự thầu**: cột trả về Bảng giá qua VLOOKUP (mặc định cột X). Chỉ được 1 cột.
- Cột đầu tiên luôn là **STT** (khóa VLOOKUP). Đổi mã cột thì công thức đang dùng mã đó tự đổi theo.
- **Lưu và áp dụng**: lưu thiết lập vào workbook (sheet ẩn `GDT_ThietLap`) và dựng lại sheet Phân tích nếu đã có.
  **Khôi phục mặc định** trả về đúng bộ cột/hệ số của file mẫu.

Thiết lập lưu riêng trong từng workbook, nên mỗi gói thầu có hệ số riêng. File kết quả lưu dạng `.xlsx` bình thường
(macro nằm trong add-in, không nằm trong file).

## Lưu ý

- Dùng được với file làm tay theo mẫu cũ (sheet "Bảng giá" / "Phân tích" có sẵn): bấm **Refresh** là add-in nhận
  bảng, giữ toàn bộ dữ liệu nhập. Đã thử trên file CVKP60: công thức và tổng giá dự thầu (10.576.208.359) không đổi.
- Công thức sửa tay ở một dòng được giữ theo **vị trí tương đối**. Nếu chèn cột mới *xen giữa* cột chứa công thức sửa tay
  và cột nó tham chiếu, hãy kiểm tra lại các ô đó.
- Dữ liệu nhập ở sheet Phân tích được khớp theo Số TT: nếu đổi Số TT của một công tác, add-in coi đó là công tác mới
  (sẽ báo trong thông báo sau Refresh).
- Dòng tổng "Giá dự thầu" được giữ nguyên vị trí (các ô tham chiếu tới nó không bị hỏng); chỉ khi có công tác thêm
  **bên dưới** dòng tổng thì dòng tổng mới được tạo lại ở cuối.

## Cập nhật & phát hành bản mới

Nút **Cập nhật** đọc bản phát hành mới nhất (`releases/latest`) của repo, so sánh tag (vd `v1.2.1`) với phiên bản
đang dùng (`GDT_VERSION` trong `src\modUpdate.bas`). Nếu có bản mới:

1. Tải file `.xlam` đính kèm về cạnh add-in với tên theo phiên bản, vd `GiaDuThau_1.3.0.xlam` (Excel đang khóa
   file cũ, và không mở được hai file trùng tên).
2. Bật bản mới bằng chính Excel (`AddIns.Add` + `Installed = True`, như tick trong hộp thoại Add-ins).
3. Bản mới khi mở (`Workbook_Open`) tắt và xóa các bản `GiaDuThau*.xlam` cũ hơn đang chạy.

Từ v1.2.1 nút Cập nhật không còn chạy PowerShell hay chương trình ngoài (dễ bị phần mềm diệt virus nghi ngờ).

Phát hành bản mới:

1. Tăng `GDT_VERSION` trong `src\modUpdate.bas` (vd `1.2.0`).
2. `python build.py` (tạo cả `GiaDuThau.xlam` và `GiaDuThau_Setup.exe`), chạy các test.
3. Tạo Release có tag `v` + phiên bản và đính kèm cả 2 file (nút Cập nhật dùng file `.xlam`, người cài mới dùng file `.exe`):

```powershell
gh release create v1.2.0 build\GiaDuThau.xlam build\GiaDuThau_Setup.exe --title "v1.2.0" --notes "Nội dung thay đổi"
```

Tag phải lớn hơn `GDT_VERSION` của bản người dùng đang dùng thì mới được báo cập nhật; Release dạng
*draft* / *pre-release* không được tính.

## Mã nguồn & build lại

- `src\*.bas`, `src\clsFlatBtn.cls`, `src\frmThietLap.code.bas` (form Thiết lập), `src\frmMsg.code.bas` (hộp thoại
  thông báo), `src\ThisWorkbook.code.bas` (dọn bản cũ khi mở), `src\customUI.xml` — mã nguồn (UTF-8, có dấu). Bố cục, màu và font của 2 form nằm trong `build.py`.
- `python build.py` — build lại `build\GiaDuThau.xlam` (cần Excel, `pip install pywin32`, và bật
  *Trust access to the VBA project object model*). Vì VBA chỉ lưu ký tự ANSI, chuỗi tiếng Việt được tự đổi sang
  `U("\u…")` khi build.
- `tests\test_sample.py <file mẫu>` — Refresh trên bản sao file mẫu, so sánh công thức và tổng giá trước/sau.
- `tests\test_flow.py` — chạy toàn bộ quy trình trên workbook mới (32 kiểm tra); kết quả lưu ở
  `tests\ket_qua_test_flow.xlsx` để xem.
- `tests\test_update.py` — kiểm tra so sánh phiên bản, đọc JSON Releases, gọi API thật; cập nhật thật trong một phiên
  Excel riêng (bản mới phục vụ từ máy chủ http cục bộ) và dọn bản v1.2.0. Test chụp danh sách add-in của Excel trong
  registry trước khi chạy và khôi phục nguyên trạng sau đó (`tests\regsnap.py`).
- `tests\test_installer.py` — chạy bộ cài `/silent` vào thư mục và khóa registry thử (không đụng Excel thật).
- `installer\Setup.cs`, `installer\app.manifest` — mã nguồn bộ cài (C#, biên dịch bằng `csc.exe` của .NET Framework 4 có sẵn trong Windows).
