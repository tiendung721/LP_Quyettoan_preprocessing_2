# Quyết toán OCR không giao diện

Bản này đã bỏ giao diện phần mềm PySide6. Chương trình chỉ còn:

- AutoHotkey menu để lưu OCR từ PowerToys vào `scripts/current_record.json`.
- Python adapter `scripts/ocr_commit_daily.py` để chuyển JSON OCR thành output tạm.
- Rule engine cũ trong `app/daily_import.py` để nhập vào file theo dõi hằng ngày.

Luồng xử lý:

```text
PowerToys OCR
-> AutoHotkey lưu từng trường vào current_record.json
-> bấm một nút "Nhập vào file hàng ngày"
-> Python tự nhận diện Phiếu cân / Bill / Khoản chi
-> tạo output tạm sheet Du_Lieu_Boc_Tach
-> gọi DailyImportService.analyze()
-> gọi DailyImportService.commit()
-> ghi/cập nhật/chờ/cảnh báo trong file hàng ngày theo rule cũ
```

## 1. Cài thư viện

Chạy:

```bat
Cai_Thu_Vien.bat
```

File này sẽ tự tạo `.venv` và cài `openpyxl` vào đó. Không cần PySide6, không cần watchdog.

## 2. Cấu hình file hàng ngày

Mở file:

```text
scripts/ocr_settings.json
```

Hiện tại dự án đã link sẵn tới file Excel trong thư mục này:

```text
C:/Users/Admin/Desktop/test/quyettoan_pwrtoys/quyet_toan_hang_ngay.xlsx
```

Khi đổi sang file Excel hằng ngày khác, sửa `daily_tracking_file` trong JSON:

```json
{
  "settings_path": "",
  "daily_tracking_file": "C:/duong/dan/toi/file_theo_doi_hang_ngay.xlsx",
  "app_root": "C:/duong/dan/toi/thu_muc_du_an",
  "database_path": "C:/duong/dan/toi/thu_muc_du_an/Database/app_state.db"
}
```

Nếu file Excel thiếu các cột kỹ thuật như `Mã MD5`, `Độ tin cậy`, `Trạng thái nhập`, chương trình sẽ tự thêm khi nhập. Nếu file cũ còn cột `Trạng thái kiểm tra`, chương trình sẽ tự bỏ cột này.

## 3. Chạy tool OCR

Chạy:

```bat
Chay_OCR_AHK.bat
```

Phím dùng chính:

- `F1`: gọi PowerToys Text Extractor, quét vùng ảnh, rồi hiện menu lưu field.
- `Shift + chuột phải`: mở lại menu với text đang nằm trong clipboard.
- `Nhập vào file hàng ngày`: nhập dữ liệu JSON hiện tại vào file hàng ngày qua rule cũ.
- `Xóa bộ nhớ đệm`: xóa `current_record.json` để nhập lượt mới.

## 4. Nút nhập chung

AutoHotkey không chia thành 3 nút Phiếu cân/Bill/Khoản chi. Chỉ có một nút:

```text
Nhập vào file hàng ngày
```

Python sẽ tự nhận diện theo các trường đã lưu:

- Có container + ngày cân/số tấn/loại hàng/nơi đóng hoặc bên bán: Phiếu cân.
- Có container + số bill/seal/tên tàu/số chuyến/ngày chạy/VT biển: Bill hoặc bảng vận chuyển.
- Có container + ngày tháng/số HĐ/đơn giá/thành tiền/VAT/tổng tiền: Khoản chi.

Nếu OCR lưu riêng `Tên tàu` và `Số chuyến`, chương trình sẽ tự ghép hai giá trị này vào cột `Tên tàu` của file hằng ngày. Nếu chỉ lưu một trong hai trường, chương trình dùng chính giá trị đã lưu; nếu `Tên tàu` đã chứa sẵn `Số chuyến`, chương trình không ghép trùng.

Nếu JSON có đủ thông tin của nhiều nhóm, chương trình có thể tạo nhiều dòng output tạm rồi để `DailyImportService` xử lý ghép/chờ theo rule cũ.

## 5. File kết quả/lỗi

Sau mỗi lần nhập, xem:

```text
scripts/last_commit_result.txt
```

Nếu nhập thành công hoặc đã đưa vào trạng thái chờ an toàn, JSON sẽ tự xóa. Nếu thiếu dữ liệu bắt buộc hoặc lỗi file đang mở, JSON được giữ lại để OCR bổ sung rồi nhập lại.

## 6. Các file đã bị bỏ ở bản không giao diện

Bản này không còn:

- `main.py`
- `app/main_window.py`
- `app/daily_import_ui.py`
- `app/theme.py`
- `app/watcher.py`
- `Chay_Phan_Mem.bat`
- thư viện `PySide6`
- thư viện `watchdog`
