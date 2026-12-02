# AutomaticToolCommentsUnT

Công cụ giúp giáo viên tự động phân tích mức độ nắm kiến thức và sinh nhận xét cho từng học sinh từ file Excel **"Bảng điểm chi tiết"** xuất từ hệ thống **UnT** kết hợp với file **Template**.

---

## 1. Cách sử dụng nhanh (File `.exe` – không cần cài Python)

1. Đặt `PhanTichUnT.exe`, `bangdiem.xlsx` (xuất từ UnT, định dạng `.xlsx`) và `Template.xlsx` trong **cùng một thư mục**.
2. Nháy đúp mở `PhanTichUnT.exe` → chương trình tự điền sẵn đường dẫn 3 file.
3. Nếu chưa có Template cho đề mới, bấm **"Tạo Template trống từ file UnT"** rồi mở ra điền cột B (các ô màu vàng):
   - **`Template 1 - Kiến thức`**: nhập tên mảng kiến thức cho từng câu.
   - **`Template 2 - Nhận xét`**: nhập nội dung hiển thị trong ngoặc khi học sinh làm sai (để trống sẽ tự dùng `xem lại <kiến thức>`).
4. Bấm **"Tạo file phân tích"** để xuất báo cáo Excel gồm 6 sheet (`Ma trận`, `Nhận xét câu sai`, `Nhận xét HS`, `Theo kiến thức`, `Cả lớp`, `Thống kê câu`).

> Xem hướng dẫn chi tiết kèm bảng ví dụ điền Excel tại [`docs/huong_dan_su_dung.tex`](docs/huong_dan_su_dung.tex).

---

## 2. Chạy bằng Python (tùy chọn)

Yêu cầu **Python 3.8+** và thư viện `openpyxl`:

```powershell
pip install openpyxl
```

- **Mở giao diện (GUI):**
  ```powershell
  python excel.py
  ```
- **Tạo Template trống (CLI):**
  ```powershell
  python excel.py --tao-template --unt bangdiem.xlsx --out Template.xlsx
  ```
- **Chạy phân tích (CLI):**
  ```powershell
  python excel.py --unt bangdiem.xlsx --template Template.xlsx --out ket_qua.xlsx
  ```
  *(Có thể thêm `--weak 0.5 --strong 0.8` để đổi ngưỡng củng cố / đã vững.)*

---

## 3. Đóng gói lại `PhanTichUnT.exe` khi sửa code

Cần cài thêm `pyinstaller` (`pip install pyinstaller`). Sau khi sửa `excel.py`:
1. Đóng `PhanTichUnT.exe` nếu đang chạy.
2. Nháy đúp file **`build_exe.bat`** để tự động build và cập nhật `PhanTichUnT.exe`.
