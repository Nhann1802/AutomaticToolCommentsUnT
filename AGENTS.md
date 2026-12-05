# AGENTS.md

## 1. Tổng quan đồ án

Dự án là công cụ Python (**Phân tích kiến thức từ bảng điểm chi tiết UnT**) giúp giáo viên xử lý file Excel *"Bảng điểm chi tiết"* xuất từ hệ thống **UnT**, kết hợp với file **Template** (gán kiến thức và nhận xét từng câu) để tự động sinh ra báo cáo Excel phân tích chi tiết theo từng học sinh, từng câu hỏi và cả lớp.

- **File mã nguồn duy nhất**: `excel.py`
- **Chế độ hoạt động**: Hỗ trợ cả **giao diện đồ họa (`tkinter`)** khi chạy không tham số và **dòng lệnh (CLI)** qua `argparse`.
- **Ngôn ngữ & miền nghiệp vụ**: Tiếng Việt (UTF-8), phục vụ chấm/nhận xét bài kiểm tra theo cấu trúc đề thi nhiều phần (Phần 1: trắc nghiệm nhiều lựa chọn, Phần 2: trắc nghiệm đúng/sai theo ý `a, b, c, d`, Phần 3: trả lời ngắn).

---

## 2. Cấu trúc thư mục

```text
TLVP/
├── AGENTS.md                 # Tài liệu thông tin đồ án dành cho agent/người phát triển
├── excel.py                  # Mã nguồn chính (đọc UnT, tạo/đọc Template, phân tích, xuất Excel, GUI & CLI)
├── PhanTichUnT.exe           # File thực thi Windows độc lập đóng gói từ excel.py (bản gốc tại dist/PhanTichUnT.exe)
├── PhanTichUnT.spec          # File cấu hình PyInstaller để build lại PhanTichUnT.exe (nhúng assets/app_icon.ico)
├── build_exe.bat             # Script double-click để tự động build lại và cập nhật PhanTichUnT.exe
├── assets/
│   └── app_icon.ico          # Icon đa kích cỡ dùng cho PhanTichUnT.exe và cửa sổ tkinter
├── scripts/
│   └── make_icon.py          # Script sinh assets/app_icon.ico bằng Pillow (chỉ dùng lúc build)
├── docs/
│   └── huong_dan_su_dung.tex # Tài liệu hướng dẫn sử dụng dạng LaTeX
├── bangdiem.xlsx             # File bảng điểm chi tiết mẫu xuất từ UnT (sheet "Tuần 10 l12")
├── Template.xlsx             # File Template mẫu đã điền kiến thức & nhận xét cho bangdiem.xlsx
├── ket_qua.xlsx              # File báo cáo Excel kết quả mẫu sinh từ bangdiem.xlsx + Template.xlsx
└── .vscode/
    └── settings.json         # Cấu hình môi trường Python của VS Code (system Python)
```

### Dữ liệu mẫu hiện có (`bangdiem.xlsx` & `Template.xlsx`)
- **Sheet bảng điểm**: `Tuần 10 l12`, mã đề `006`.
- **Tổng số câu/ý**: `34` mục gồm:
  - Phần 1 (`kind="score"`): 12 câu (`P1-C1` → `P1-C12`)
  - Phần 2 (`kind="key"`): 16 ý (`P2-1.a` → `P2-4.d`)
  - Phần 3 (`kind="score"`): 6 câu (`P3-C1` → `P3-C6`)
- **Số học sinh**: 67 học sinh (64 học sinh có bài làm hợp lệ, 3 học sinh vắng/không có bài).
- **Các nhóm kiến thức mẫu**: `Lượng giác`, `Xác suất thống kê`, `Đơn điệu`.

---

## 3. Môi trường & Phụ thuộc

- **Python**: 3.8+ (môi trường hiện tại: Python 3.14.10).
- **Thư viện bên thứ ba**: `openpyxl` (hiện tại: 3.1.5) — cài đặt bằng `pip install openpyxl`.
- **Thư viện chuẩn**: `argparse`, `os`, `re`, `sys`, `collections.OrderedDict`, `tkinter` (chỉ import khi chạy GUI).

---

## 4. Cách chạy, Đóng gói `.exe` & Kiểm thử

1. **Chạy trực tiếp file `.exe` (hoặc GUI Python)**:
   - Mở `PhanTichUnT.exe` (hoặc chạy `python excel.py`).
   - Chương trình tự động tìm `bangdiem.xlsx` (hoặc `BangDiem/bangdiem.xlsx`) và `Template.xlsx` trong cùng thư mục chứa `.exe`/`.py` để điền sẵn 3 ô đường dẫn.
2. **Bước 1 – Tạo file Template trống từ bảng điểm UnT (CLI)**:
   ```powershell
   python excel.py --tao-template --unt bangdiem.xlsx --out Template_moi.xlsx
   ```
3. **Bước 2 – Chạy phân tích và xuất file kết quả (CLI)**:
   ```powershell
   python excel.py --unt bangdiem.xlsx --template Template.xlsx --out ket_qua.xlsx
   ```
4. **Tùy chỉnh ngưỡng đánh giá & tên sheet**:
   ```powershell
   python excel.py --unt bangdiem.xlsx --template Template.xlsx --out ket_qua.xlsx --weak 0.6 --strong 0.9 --sheet "Tuần 10 l12"
   ```
   - `--weak`: Ngưỡng cần củng cố (mặc định `0.5`, tức `< 50%`).
   - `--strong`: Ngưỡng đã vững (mặc định `0.8`, tức `>= 80%`).
   - `--sheet`: Tên sheet chứa bảng điểm (mặc định tự tìm sheet có ô `STT` ở cột A trong 40 dòng đầu).
5. **Đóng gói lại file `PhanTichUnT.exe` bằng PyInstaller**:
   - Cách nhanh: double-click `build_exe.bat`.
   - Hoặc chạy dòng lệnh:
   ```powershell
   pyinstaller --noconfirm --clean PhanTichUnT.spec
   Copy-Item .\dist\PhanTichUnT.exe .\PhanTichUnT.exe -Force
   ```

---

## 5. Kiến trúc & Luồng xử lý (`excel.py`)

Mã nguồn được tổ chức thành 4 phần chính:

### Phần 1: Đọc file UnT (`_find_sheet`, `doc_unt`)
- Tự động xác định dòng tiêu đề học sinh (`hdr` – dòng có ô `STT` ở cột 1), dòng nhãn câu (`lab` – dòng phía trên `hdr` có nhiều nhãn số/ý nhất và chứa ô `Điểm`), và dòng tiêu đề phần (`sec_row = lab - 1`).
- Quy ước mã câu hỏi (`code`) và cách chấm đúng/sai (`1`/`0`):
  - **Câu tính theo điểm (`kind="score"`)**: khớp regex `^\d+$` và cột kế bên có nhãn `Điểm` → mã `P{part}-C{num}`, tên hiển thị `câu {num}`, đúng khi ô điểm `> 0`.
  - **Ý đúng/sai (`kind="key"`)**: khớp regex `^(\d+)\.([a-dA-D])$` → mã `P{part}-{num}.{a-d}`, tên hiển thị `câu {num}{a-d}`, đúng khi đáp án HS khớp đáp án trên dòng mã đề tương ứng (so sánh sau `norm()` – bỏ khoảng trắng, viết hoa).
- Lấy đáp án theo từng `Mã Đề` từ các dòng giữa `lab` và `hdr`.
- Học sinh hợp lệ (`valid`) khi `Điểm` là số (`int`/`float`) và `Mã Đề` khác rỗng và khác `---`.

### Phần 2: Tạo & Đọc Template (`tao_template`, `doc_template`)
- File Template gồm 2 sheet:
  - `Template 1 - Kiến thức` (`T1_NAME`): ánh xạ mã câu → tên kiến thức. Các tên kiến thức chỉ khác hoa/thường hoặc khoảng trắng được tự động gộp thông qua `norm_text()`.
  - `Template 2 - Nhận xét` (`T2_NAME`): ánh xạ mã câu → nội dung hiển thị trong ngoặc khi HS làm sai, kèm 2 dòng lời nhận xét đặc biệt (`Khi không sai câu nào` và `Khi không có bài làm`).
- **Quy tắc sinh ghi chú câu sai (`ghi_chu_cau`)**:
  1. Ưu tiên lấy nội dung từ `Template 2`.
  2. Nếu trống, tự động dùng `"xem lại <kiến thức>"` từ `Template 1`.
  3. Nếu cả hai trống, chỉ ghi tên câu.

### Phần 3: Tính toán & Xuất báo cáo Excel (`phan_tich`)
Giữ nguyên sheet gốc của UnT ở vị trí đầu tiên và tạo mới (ghi đè nếu đã tồn tại) **6 sheet kết quả** theo thứ tự `OUT_SHEETS`:

| Thứ tự | Tên sheet | Nội dung chính |
|---:|---|---|
| 0 | *(Sheet gốc UnT)* | Giữ nguyên dữ liệu gốc từ file đầu vào |
| 1 | `Ma trận` | Nhóm cột theo Phần (`PART_STYLES`), kiến thức xoay dọc 90°, bảng đúng/sai (`1`/`0`) tô màu xanh/đỏ và dòng tổng kết `%` đúng |
| 2 | `Nhận xét câu sai` | 2 lời nhận xét đặc biệt + bảng mã mục, tên câu, đáp án, số HS sai, `% HS sai` tô màu theo mức + dòng trung bình |
| 3 | `Nhận xét HS` | Số câu/ý sai theo từng Phần, tổng sai, `Nhận xét tổng hợp` tự động giãn chiều cao dòng (`_estimate_row_height`) + dòng trung bình |
| 4 | `Theo kiến thức` | Dải chú thích màu, tỷ lệ đạt (`%`) tô màu tương phản (`_pct_style`), `Cần củng cố`, `Đã vững` + dòng trung bình lớp |
| 5 | `Cả lớp` | 3 thẻ KPI tổng quan lớp, bảng thống kê kiến thức + dòng tổng kết và biểu đồ cột `BarChart` |
| 6 | `Thống kê câu` | Bảng tổng hợp từng câu/ý theo Phần, Kiến thức, Nhận xét, `% đúng` + dòng trung bình và biểu đồ cột `BarChart` |

### Phần 4: Giao diện & CLI (`_app_dir`, `_resource_path`, `_find_local_file`, `chay_gui`, `main`)
- `_app_dir()`, `_resource_path()`, `_find_local_file()`: Xác định thư mục chạy `.exe`/`.py`, đường dẫn tài nguyên trong PyInstaller (`_MEIPASS`) và tự tìm `bangdiem.xlsx`, `Template.xlsx`.
- `chay_gui()`: Giao diện `tkinter` bố cục card hiện đại (hỗ trợ High-DPI, gắn `assets/app_icon.ico`, banner Navy kèm logo Canvas, trạng thái nhận diện tệp trực tiếp, badge ngưỡng màu động, tùy chọn tự mở Excel sau khi xuất, thanh tiến trình & trạng thái).
- `main()`: Phân tích tham số CLI; nếu không truyền tham số nào sẽ tự gọi `chay_gui()` (fallback in hướng dẫn CLI nếu môi trường không có GUI).

---

## 6. Lưu ý & Quy ước khi phát triển

- **Xử lý nhiều mã đề**: Template hiện ánh xạ theo **số thứ tự câu** (`P1-C1`, `P2-1.a`, ...). Nếu file UnT có nhiều mã đề đã trộn thứ tự câu hỏi giữa các mã, cần xử lý riêng từng mã đề (chương trình sẽ tự xuất cảnh báo khi phát hiện `len(keys) > 1`).
- **Tương thích Template cũ**: `Template.xlsx` mẫu hiện không có 2 dòng lời nhận xét đặc biệt (`LBL_TOT`, `LBL_VANG`) ở đầu `Template 2`; `doc_template()` đã xử lý fallback về giá trị mặc định `MSG_TOT` và `MSG_VANG` nên cần giữ tính tương thích ngược này khi chỉnh sửa.
- **Định dạng Excel**: Sử dụng font `Calibri` cỡ `10`, bảng màu Academic Navy & Slate định nghĩa ở đầu `excel.py` (`HDR_FILL`, `TITLE_FILL`, `ZEBRA_FILL`, `SUMMARY_FILL`, `INPUT_FILL`, `RED_FILL`, `YEL_FILL`, `GRN_FILL`, `PART_STYLES`, `TAB_COLORS`), viền `BOX`/`HDR_BORDER`/`SUMMARY_BORDER` và cấu hình in ngang A4 (`_setup_sheet`).
- **Khóa file trên Windows**: Nếu file `.xlsx` đích đang mở trong Microsoft Excel, việc ghi file sẽ gây `PermissionError` (đã được bắt lỗi trong GUI).
- **Khi kiểm thử thay đổi**: Nên chạy CLI xuất ra file tạm khác (hoặc so sánh lại với `ket_qua.xlsx`) để không vô tình ghi đè dữ liệu mẫu trừ khi có yêu cầu cập nhật.
