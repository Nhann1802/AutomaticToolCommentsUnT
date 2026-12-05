# -*- coding: utf-8 -*-
"""
PHÂN TÍCH KIẾN THỨC TỪ BẢNG ĐIỂM CHI TIẾT UnT
=============================================

Đọc file Excel "Bảng điểm chi tiết" xuất từ UnT + file Template (kiến thức, nhận xét)
-> tạo ra file Excel tổng hợp gồm các sheet:

    - Sheet gốc của UnT (giữ nguyên)
    - Ma trận          : bảng đúng/sai (1/0) của từng học sinh theo từng câu/ý
    - Theo kiến thức   : tỷ lệ đạt của từng học sinh theo từng kiến thức (tô màu)
    - Nhận xét câu sai : tên câu/ý, đáp án đúng, số HS sai và % HS sai của từng câu
    - Nhận xét HS      : nhận xét tổng hợp từng học sinh theo dạng
                         "Phần 1 sai: câu 1 (xem lại ...), câu 2 (xem lại ...); Phần 2 sai: câu 1a (...)"
                         (nội dung trong ngoặc lấy từ Template 2)
    - Cả lớp           : thống kê cả lớp theo kiến thức
    - Thống kê câu     : tỷ lệ làm đúng của từng câu/ý

CÁCH DÙNG
---------
1) Chạy không tham số (hiện cửa sổ chọn file):
       python excel.py

2) Dòng lệnh:
       # Bước 1: tạo template trống từ file UnT (làm 1 lần cho mỗi bài kiểm tra)
       python excel.py --tao-template --unt bang_diem.xlsx --out Template_bai10.xlsx

       # Bước 2: điền Template rồi chạy phân tích
       python excel.py --unt bang_diem.xlsx --template Template_bai10.xlsx --out ket_qua.xlsx

       # Đổi ngưỡng (mặc định cần củng cố < 50%, đã vững >= 80%)
       python excel.py --unt ... --template ... --out ... --weak 0.6 --strong 0.9

Yêu cầu: Python 3.8+ và thư viện openpyxl  ->  pip install openpyxl
"""

import argparse
import math
import os
import re
import sys
from collections import OrderedDict

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

T1_NAME = "Template 1 - Kiến thức"
T2_NAME = "Template 2 - Nhận xét"
OUT_SHEETS = ["Ma trận", "Nhận xét câu sai", "Nhận xét HS", "Theo kiến thức", "Cả lớp", "Thống kê câu"]

# Hai dòng lời nhận xét đặc biệt (sửa được ở đầu Template 2)
LBL_TOT = "Khi không sai câu nào"
LBL_VANG = "Khi không có bài làm"
MSG_TOT = "Làm bài rất tốt, không sai câu nào. Hãy tiếp tục phát huy!"
MSG_VANG = "Chưa có bài làm."

RE_SIMPLE = re.compile(r"^\d+$")
RE_SUB = re.compile(r"^(\d+)\.([a-dA-D])$")

# ----------------------------------------------------------------------------
# Tiện ích định dạng
# ----------------------------------------------------------------------------
_thin = Side(style="thin", color="CBD5E1")
_med_navy = Side(style="medium", color="1B365D")
_med_blue = Side(style="medium", color="2B6CB0")

BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
HDR_BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_med_navy)
SUMMARY_BORDER = Border(left=_thin, right=_thin, top=_med_navy, bottom=_med_navy)
BANNER_BORDER = Border(bottom=_med_blue)

HDR_FILL = PatternFill("solid", fgColor="1B365D")
TITLE_FILL = PatternFill("solid", fgColor="EBF2FA")
SUB_FILL = PatternFill("solid", fgColor="F8FAFC")
ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")
SUMMARY_FILL = PatternFill("solid", fgColor="E2E8F0")
INPUT_FILL = PatternFill("solid", fgColor="FFF9C4")
GREY_FILL = PatternFill("solid", fgColor="EEF2F6")
ABSENT_FILL = PatternFill("solid", fgColor="F1F5F9")
RED_FILL = PatternFill("solid", fgColor="FDE2E1")
YEL_FILL = PatternFill("solid", fgColor="FEF3C7")
GRN_FILL = PatternFill("solid", fgColor="DCFCE7")
CARD_HDR_FILL = PatternFill("solid", fgColor="DBEAFE")
CARD_VAL_FILL = PatternFill("solid", fgColor="F8FAFC")

PART_STYLES = {
    1: (PatternFill("solid", fgColor="DBEAFE"), "1E3A8A"),
    2: (PatternFill("solid", fgColor="EDE9FE"), "4C1D95"),
    3: (PatternFill("solid", fgColor="D1FAE5"), "065F46"),
}
TAB_COLORS = {
    "Ma trận": "2B6CB0",
    "Nhận xét câu sai": "D97706",
    "Nhận xét HS": "0D9488",
    "Theo kiến thức": "7C3AED",
    "Cả lớp": "1B365D",
    "Thống kê câu": "475569",
}
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def font(**kw):
    kw.setdefault("name", "Calibri")
    kw.setdefault("size", 10)
    kw.setdefault("color", "1E293B")
    return Font(**kw)


def head(cell, text):
    cell.value = text
    cell.font = font(bold=True, color="FFFFFF")
    cell.fill = HDR_FILL
    cell.alignment = CENTER
    cell.border = HDR_BORDER


def _pct_style(p, weak, strong):
    """Trả về (PatternFill, màu chữ) tương ứng mức đạt."""
    if p < weak:
        return RED_FILL, "9B1C1C"
    if p >= strong:
        return GRN_FILL, "166534"
    return YEL_FILL, "92400E"


def _style_merged_range(ws, min_row, min_col, max_row, max_col, fill=None, border=None):
    """Áp dụng fill và border cho toàn bộ các ô trong vùng gộp."""
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            if fill is not None:
                cell.fill = fill
            if border is not None:
                cell.border = border


def _apply_banner(ws, max_col, title, subtitle=None, extra_note=None):
    """Trang trí banner tiêu đề + phụ đề gộp ngang đầu sheet."""
    ws.cell(1, 1, title)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    _style_merged_range(ws, 1, 1, 1, max_col, fill=TITLE_FILL, border=BANNER_BORDER)
    c1 = ws.cell(1, 1)
    c1.font = font(bold=True, size=14, color="1B365D")
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    if subtitle:
        ws.cell(2, 1, subtitle)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        _style_merged_range(ws, 2, 1, 2, max_col, fill=SUB_FILL)
        c2 = ws.cell(2, 1)
        c2.font = font(italic=True, size=9.5, color="475569")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[2].height = 20

    if extra_note:
        ws.cell(3, 1, extra_note)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
        _style_merged_range(ws, 3, 1, 3, max_col, fill=SUB_FILL)
        c3 = ws.cell(3, 1)
        c3.font = font(italic=True, size=9, color="64748B")
        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[3].height = 22


def _estimate_row_height(text, col_width, line_height=15.5, min_h=22, max_h=165):
    """Ước lượng chiều cao dòng theo độ dài văn bản khi bật wrap_text."""
    s = _s(text)
    if not s:
        return min_h
    chars_per_line = max(1, int(col_width * 0.85))
    lines = sum(max(1, math.ceil(len(part) / chars_per_line)) for part in s.split("\n"))
    return min(max_h, max(min_h, lines * line_height + 6))


def _setup_sheet(ws, freeze=None, autofilter=None, tab_color=None, landscape=True):
    """Cấu hình hiển thị, màu tab, freeze panes, autofilter và khổ in A4."""
    if ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = False
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    if freeze:
        ws.freeze_panes = freeze
    if autofilter:
        ws.auto_filter.ref = autofilter
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _build_bar_chart(ws, title, data_col, cat_col, header_row, first_data_row, last_data_row,
                     color_hex, width=20, height=10.5, show_labels=True):
    """Tạo biểu đồ cột % chuẩn hóa từ bảng dữ liệu Excel."""
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = title
    chart.legend = None
    chart.width = width
    chart.height = height

    data_ref = Reference(ws, min_col=data_col, min_row=header_row, max_row=last_data_row)
    cats_ref = Reference(ws, min_col=cat_col, min_row=first_data_row, max_row=last_data_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1
    chart.y_axis.number_format = "0%"
    chart.y_axis.majorUnit = 0.2

    if chart.series:
        s0 = chart.series[0]
        s0.graphicalProperties.solidFill = color_hex
        s0.graphicalProperties.line.solidFill = color_hex
        if show_labels:
            s0.dLbls = DataLabelList(
                showVal=True,
                showCatName=False,
                showSerName=False,
                showPercent=False,
                showLegendKey=False,
            )
    return chart


def _s(v):
    return "" if v is None else str(v).strip()


def norm(v):
    """Chuẩn hóa để so sánh: bỏ khoảng trắng, viết hoa."""
    return re.sub(r"\s+", "", _s(v)).upper()


def norm_text(v):
    """Chuẩn hóa tên kiến thức: gộp khoảng trắng, so sánh không phân biệt hoa/thường."""
    return re.sub(r"\s+", " ", _s(v)).casefold()


# ----------------------------------------------------------------------------
# 1. ĐỌC FILE UnT
# ----------------------------------------------------------------------------
def _find_sheet(wb, name=None):
    if name:
        return wb[name]
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=40, max_col=3, values_only=True):
            if _s(row[0]).upper() == "STT":
                return ws
    raise ValueError("Không tìm thấy bảng điểm (không có ô 'STT'). Kiểm tra lại file UnT.")


def doc_unt(path, sheet=None):
    """Đọc file UnT, trả về dict gồm workbook, danh sách câu/ý và danh sách học sinh."""
    wb = load_workbook(path)
    ws = _find_sheet(wb, sheet)
    maxc = ws.max_column

    # Dòng tiêu đề của bảng học sinh (có ô 'STT')
    hdr = next(r for r in range(1, 40) if _s(ws.cell(r, 1).value).upper() == "STT")

    # Dòng nhãn câu (1, 2, 3 ... / 1.a, 1.b ...) = dòng có nhiều ô khớp nhất và có chữ 'Điểm'
    lab, best = None, 0
    for r in range(1, hdr):
        vals = [_s(ws.cell(r, c).value) for c in range(1, maxc + 1)]
        n = sum(1 for v in vals if RE_SIMPLE.match(v) or RE_SUB.match(v))
        if n > best and any(v.lower() == "điểm" for v in vals):
            lab, best = r, n
    if lab is None:
        raise ValueError("Không nhận diện được dòng nhãn câu (1, 2, 3, 1.a, 1.b ...).")
    sec_row = lab - 1 if lab > 1 else None

    # Tìm các câu/ý
    items, part = [], 1
    for c in range(1, maxc + 1):
        if sec_row:
            t = _s(ws.cell(sec_row, c).value)
            m = re.search(r"(\d+)", t)
            if t and m:
                part = int(m.group(1))
        v = _s(ws.cell(lab, c).value)
        m = RE_SUB.match(v)
        if m:  # ý đúng/sai: 1.a, 1.b ...
            items.append(dict(code=f"P{part}-{m.group(1)}.{m.group(2).lower()}",
                              part=part, kind="key", col=c,
                              ten=f"câu {m.group(1)}{m.group(2).lower()}"))
        elif RE_SIMPLE.match(v) and _s(ws.cell(lab, c + 1).value).lower() == "điểm":
            items.append(dict(code=f"P{part}-C{v}", part=part, kind="score",
                              col=c, score_col=c + 1, ten=f"câu {v}"))
    if not items:
        raise ValueError("Không tìm thấy câu hỏi nào trong file.")

    # Cột trong dòng tiêu đề học sinh
    cols = {}
    for c in range(1, maxc + 1):
        cols.setdefault(norm(ws.cell(hdr, c).value), c)
    c_stt = cols.get("STT", 1)
    c_name = cols.get(norm("Họ Tên"), 2)
    c_sbd = cols.get("SBD", 3)
    c_total = cols.get(norm("Điểm"), 4)
    c_made = cols.get(norm("Mã Đề"))
    if c_made is None:
        raise ValueError("Không tìm thấy cột 'Mã Đề'.")

    # Đáp án theo từng mã đề (các dòng giữa dòng nhãn và dòng tiêu đề, có ghi mã đề)
    keys = OrderedDict()
    for r in range(lab + 1, hdr):
        made = _s(ws.cell(r, c_made).value)
        if made:
            keys[made] = r

    # Học sinh
    students = []
    for r in range(hdr + 1, ws.max_row + 1):
        stt = ws.cell(r, c_stt).value
        if stt is None or _s(stt) == "":
            continue
        if isinstance(stt, float) and stt.is_integer():
            stt = int(stt)
        total = ws.cell(r, c_total).value
        made = _s(ws.cell(r, c_made).value)
        valid = isinstance(total, (int, float)) and made not in ("", "---")
        res = OrderedDict()
        if valid:
            krow = keys.get(made) or (next(iter(keys.values())) if keys else None)
            for it in items:
                if it["kind"] == "score":
                    sc = ws.cell(r, it["score_col"]).value
                    res[it["code"]] = 1 if isinstance(sc, (int, float)) and sc > 0 else 0
                else:
                    a = norm(ws.cell(r, it["col"]).value)
                    k = norm(ws.cell(krow, it["col"]).value) if krow else ""
                    res[it["code"]] = 1 if a and a == k else 0
        name = ws.cell(r, c_name).value
        students.append(dict(stt=stt, name=_s(name), sbd=_s(ws.cell(r, c_sbd).value),
                             made=made, total=total if valid else None,
                             valid=valid, res=res))

    first_key = next(iter(keys.values())) if keys else None
    for it in items:
        it["key"] = _s(ws.cell(first_key, it["col"]).value) if first_key else ""
    return dict(wb=wb, ws=ws, items=items, students=students, keys=list(keys))


# ----------------------------------------------------------------------------
# 2. TẠO / ĐỌC TEMPLATE
# ----------------------------------------------------------------------------
def tao_template(unt_path, out_path, sheet=None):
    """Tạo file Excel chứa 2 template trống, đã liệt kê sẵn các câu/ý của bài kiểm tra."""
    data = doc_unt(unt_path, sheet)
    items = data["items"]
    wb = Workbook()

    def build(ws, title, note1, note2, col_b_title, col_b_width, tab_color, extra=None):
        _apply_banner(ws, 4, title, note1, note2)
        h = 5
        if extra:  # các dòng lời nhận xét đặc biệt (ô vàng dịu)
            for k, (label, default) in enumerate(extra):
                r = 5 + k
                a = ws.cell(r, 1, label)
                a.font = font(bold=True, color="1B365D")
                a.fill = GREY_FILL
                a.border = BOX
                a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                b = ws.cell(r, 2, default)
                b.fill = INPUT_FILL
                b.font = font()
                b.border = BOX
                b.alignment = Alignment(wrap_text=True, vertical="center")
                ws.row_dimensions[r].height = 24
            h = 5 + len(extra) + 1
        for c, t in enumerate(["Câu", col_b_title, "Phần", "Đáp án (tham khảo)"], start=1):
            head(ws.cell(h, c), t)
        ws.row_dimensions[h].height = 28
        for i, it in enumerate(items):
            r = h + 1 + i
            p_fill, p_fg = PART_STYLES.get(it["part"], (GREY_FILL, "334155"))
            c1 = ws.cell(r, 1, it["code"])
            c1.font = font(bold=True, color="1B365D")
            c1.fill = ZEBRA_FILL if i % 2 else PatternFill(fill_type=None)
            c1.alignment = Alignment(horizontal="center", vertical="center")

            c2 = ws.cell(r, 2)
            c2.fill = INPUT_FILL
            c2.font = font()
            c2.alignment = Alignment(wrap_text=True, vertical="center")

            c3 = ws.cell(r, 3, f"Phần {it['part']}")
            c3.font = font(bold=True, color=p_fg)
            c3.fill = p_fill
            c3.alignment = Alignment(horizontal="center", vertical="center")

            c4 = ws.cell(r, 4, it["key"])
            c4.font = font(color="64748B")
            c4.fill = ZEBRA_FILL if i % 2 else PatternFill(fill_type=None)
            c4.alignment = Alignment(horizontal="center", vertical="center")

            for c in range(1, 5):
                ws.cell(r, c).border = BOX
            ws.row_dimensions[r].height = 22
        ws.column_dimensions["A"].width = 24 if extra else 12
        ws.column_dimensions["B"].width = col_b_width
        ws.column_dimensions["C"].width = 11
        ws.column_dimensions["D"].width = 18
        _setup_sheet(ws, freeze=f"A{h + 1}", tab_color=tab_color, landscape=False)

    ws1 = wb.active
    ws1.title = T1_NAME
    build(ws1, "TEMPLATE 1 – KIẾN THỨC TƯƠNG ỨNG VỚI TỪNG CÂU",
          "Nhập tên kiến thức vào cột B (ô vàng). Các câu cùng kiến thức phải ghi giống nhau. "
          "Ví dụ: câu P1-C1 → \"Phương trình bậc nhất\" (chỉ là ví dụ minh họa).",
          "Mỗi kiến thức nên có ít nhất 2–3 câu/ý. Câu bỏ trống sẽ không được tính vào thống kê kiến thức.",
          "Kiến thức", 42, "1B365D")
    ws2 = wb.create_sheet(T2_NAME)
    build(ws2, "TEMPLATE 2 – NHẬN XÉT KHI HỌC SINH LÀM SAI TỪNG CÂU",
          "Nhập vào cột B (ô vàng) nội dung sẽ hiện TRONG NGOẶC sau tên câu sai, ví dụ nhận xét học sinh: "
          "\"Phần 1 sai: câu 1 (xem lại cách giải phương trình bậc nhất), câu 4 (xem lại ...)\". "
          "Chỉ cần viết phần trong ngoặc, ví dụ: xem lại cách giải phương trình bậc nhất.",
          "Câu để trống sẽ dùng \"xem lại <kiến thức>\" theo Template 1 (nếu đã gán kiến thức); "
          "nếu không có thì chỉ ghi tên câu. Hai dòng đầu (ô vàng) là lời nhận xét đặc biệt, sửa tùy ý.",
          "Nội dung trong ngoặc (xem lại ...)", 78, "0D9488",
          extra=[(LBL_TOT, MSG_TOT), (LBL_VANG, MSG_VANG)])
    wb.save(out_path)
    return out_path


def doc_template(path, items):
    """Đọc Template 1 (kiến thức) và Template 2 (nhận xét). Trả về (kn, cm, cảnh báo, lời nhận xét đặc biệt)."""
    wb = load_workbook(path, data_only=True)
    s1 = s2 = None
    for ws in wb.worksheets:
        t = ws.title.lower().strip()
        if t.startswith("template 1"):
            s1 = ws
        elif t.startswith("template 2"):
            s2 = ws
    if s1 is None and len(wb.worksheets) >= 1:
        s1 = wb.worksheets[0]
    if s2 is None and len(wb.worksheets) >= 2:
        s2 = wb.worksheets[1]

    codes = {norm(it["code"]): it["code"] for it in items}
    warns = []

    def read(ws, label):
        out, unknown = {}, []
        if ws is None:
            return out
        for row in ws.iter_rows(min_row=1, max_col=2, values_only=True):
            a, b = row[0], row[1]
            if a is None or _s(b) == "":
                continue
            k = norm(a)
            if k in codes:
                out[codes[k]] = re.sub(r"[ \t]+", " ", _s(b))
            elif re.match(r"^P\d+-", k):
                unknown.append(_s(a))
        if unknown:
            warns.append(f"{label}: mã câu không có trong bài kiểm tra: {', '.join(unknown)}")
        return out

    kn_raw = read(s1, "Template 1")
    cm = read(s2, "Template 2")

    msgs = {"tot": MSG_TOT, "vang": MSG_VANG}
    if s2 is not None:
        for row in s2.iter_rows(min_row=1, max_col=2, values_only=True):
            a, b = norm(row[0]), _s(row[1])
            if b and a == norm(LBL_TOT):
                msgs["tot"] = b
            elif b and a == norm(LBL_VANG):
                msgs["vang"] = b

    # Gộp các kiến thức chỉ khác nhau về hoa/thường/khoảng trắng
    canon, kn = {}, {}
    for it in items:
        v = kn_raw.get(it["code"])
        if v:
            kn[it["code"]] = canon.setdefault(norm_text(v), v)
    thieu = [it["code"] for it in items if it["code"] not in kn]
    if thieu:
        warns.append(f"Template 1: {len(thieu)} câu chưa gán kiến thức ({', '.join(thieu[:8])}"
                     f"{'...' if len(thieu) > 8 else ''}) – sẽ không tính vào thống kê kiến thức.")
    return kn, cm, warns, msgs


# ----------------------------------------------------------------------------
# 3. TÍNH TOÁN + XUẤT EXCEL
# ----------------------------------------------------------------------------
def ghi_chu_cau(it, cm, kn):
    """Nội dung trong ngoặc sau tên câu: lấy từ Template 2; nếu trống thì 'xem lại <kiến thức>'."""
    g = cm.get(it["code"])
    if not g and it["code"] in kn:
        g = f"xem lại {kn[it['code']]}"
    return g or ""


def nhan_xet_hs(wrong_items, cm, kn):
    """Dạng: 'Phần 1 sai: câu 1 (xem lại ...), câu 4 (...); Phần 2 sai: câu 3c (...)'."""
    by_part = OrderedDict()
    for it in wrong_items:
        g = ghi_chu_cau(it, cm, kn)
        by_part.setdefault(it["part"], []).append(it["ten"] + (f" ({g})" if g else ""))
    return "; ".join(f"Phần {p} sai: " + ", ".join(lbls) for p, lbls in by_part.items())


def _style_summary_cell(cell, num_format=None, align="center"):
    """Định dạng chuẩn cho ô thuộc dòng tổng kết."""
    cell.font = font(bold=True, color="1B365D")
    cell.fill = SUMMARY_FILL
    cell.border = SUMMARY_BORDER
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if num_format:
        cell.number_format = num_format


def phan_tich(unt_path, template_path, out_path, weak=0.5, strong=0.8, sheet=None):
    data = doc_unt(unt_path, sheet)
    items, students, wb = data["items"], data["students"], data["wb"]
    kn, cm, warns, msgs = doc_template(template_path, items)

    # Danh sách kiến thức theo thứ tự xuất hiện
    knowledges = list(OrderedDict.fromkeys(kn[it["code"]] for it in items if it["code"] in kn))
    items_of = {k: [it["code"] for it in items if kn.get(it["code"]) == k] for k in knowledges}
    valid = [s for s in students if s["valid"]]
    scores = [s["total"] for s in valid if isinstance(s["total"], (int, float))]
    avg_score = sum(scores) / len(scores) if scores else None
    max_score = max(scores) if scores else None
    min_score = min(scores) if scores else None

    for s in students:
        s["pct"] = {}
        if s["valid"]:
            for k in knowledges:
                codes = items_of[k]
                s["pct"][k] = sum(s["res"][c] for c in codes) / len(codes)

    for name in OUT_SHEETS:
        if name in wb.sheetnames:
            del wb[name]

    # ---------- Ma trận ----------
    mt = wb.create_sheet("Ma trận")
    FC = 6
    mt_last_col = FC + len(items) - 1
    _apply_banner(mt, mt_last_col, "MA TRẬN KẾT QUẢ LÀM BÀI (ĐÚNG = 1  |  SAI = 0)")

    # Hàng 2: nhóm Phần
    mt.cell(2, 1, "Thông tin học sinh")
    mt.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
    _style_merged_range(mt, 2, 1, 2, 5, fill=GREY_FILL, border=BOX)
    mt.cell(2, 1).font = font(bold=True, color="334155")
    mt.cell(2, 1).alignment = CENTER
    idx = 0
    while idx < len(items):
        p = items[idx]["part"]
        end_idx = idx
        while end_idx + 1 < len(items) and items[end_idx + 1]["part"] == p:
            end_idx += 1
        c_start, c_end = FC + idx, FC + end_idx
        p_fill, p_fg = PART_STYLES.get(p, (GREY_FILL, "334155"))
        mt.cell(2, c_start, f"Phần {p} ({end_idx - idx + 1} câu/ý)")
        if c_end > c_start:
            mt.merge_cells(start_row=2, start_column=c_start, end_row=2, end_column=c_end)
        _style_merged_range(mt, 2, c_start, 2, c_end, fill=p_fill, border=BOX)
        mt.cell(2, c_start).font = font(bold=True, color=p_fg)
        mt.cell(2, c_start).alignment = CENTER
        idx = end_idx + 1
    mt.row_dimensions[2].height = 22

    # Hàng 3: kiến thức xoay dọc
    mt.cell(3, 1, "Kiến thức →")
    mt.merge_cells(start_row=3, start_column=1, end_row=3, end_column=5)
    _style_merged_range(mt, 3, 1, 3, 5, fill=GREY_FILL, border=BOX)
    mt.cell(3, 1).font = font(bold=True, color="1B365D")
    mt.cell(3, 1).alignment = Alignment(horizontal="right", vertical="center")
    for i, it in enumerate(items):
        k = mt.cell(3, FC + i, kn.get(it["code"], ""))
        k.font = font(size=8.5, bold=True, color="1E293B")
        k.fill = SUB_FILL
        k.border = BOX
        k.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center", text_rotation=90)
        head(mt.cell(4, FC + i), it["code"])
        mt.column_dimensions[L(FC + i)].width = 7.5
    mt.row_dimensions[3].height = 88

    # Hàng 4: tiêu đề cột
    for c, t in enumerate(["STT", "Họ tên", "SBD", "Mã đề", "Điểm"], start=1):
        head(mt.cell(4, c), t)
    mt.row_dimensions[4].height = 26

    mt_last_data = 4 + len(students)
    for n, s in enumerate(students):
        r = 5 + n
        mt.row_dimensions[r].height = 20
        is_abs = not s["valid"]
        row_bg = ABSENT_FILL if is_abs else (ZEBRA_FILL if n % 2 else None)
        for c, v in enumerate([s["stt"], s["name"], s["sbd"], s["made"], s["total"]], start=1):
            cell = mt.cell(r, c, v if v != "" else None)
            cell.border = BOX
            if row_bg is not None:
                cell.fill = row_bg
            if is_abs:
                cell.font = font(italic=True, color="64748B")
            elif c == 5:
                cell.font = font(bold=True, color="1B365D")
                cell.number_format = "0.00"
            else:
                cell.font = font()
            cell.alignment = Alignment(horizontal="left" if c == 2 else "center", vertical="center")
        for i, it in enumerate(items):
            val = s["res"].get(it["code"])
            cell = mt.cell(r, FC + i, val)
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if val == 1:
                cell.fill = GRN_FILL
                cell.font = font(bold=True, color="166534")
            elif val == 0:
                cell.fill = RED_FILL
                cell.font = font(bold=True, color="9B1C1C")
            else:
                cell.fill = ABSENT_FILL
                cell.font = font(color="94A3B8")

    # Hàng đệm + tổng kết Ma trận
    mt_buf = mt_last_data + 1
    mt.row_dimensions[mt_buf].height = 6
    mt_sum = mt_buf + 1
    mt.cell(mt_sum, 1, "Tỷ lệ làm đúng toàn lớp")
    mt.merge_cells(start_row=mt_sum, start_column=1, end_row=mt_sum, end_column=5)
    _style_merged_range(mt, mt_sum, 1, mt_sum, 5, fill=SUMMARY_FILL, border=SUMMARY_BORDER)
    mt.cell(mt_sum, 1).font = font(bold=True, color="1B365D")
    mt.cell(mt_sum, 1).alignment = Alignment(horizontal="right", vertical="center")
    for i, it in enumerate(items):
        rate = sum(s["res"][it["code"]] for s in valid) / len(valid) if valid else None
        cell = mt.cell(mt_sum, FC + i, rate)
        _style_summary_cell(cell, num_format="0%")
        if rate is not None:
            fill, fg = _pct_style(rate, weak, strong)
            cell.fill = fill
            cell.font = font(bold=True, size=9, color=fg)
    mt.row_dimensions[mt_sum].height = 24
    for col, w in zip("ABCDE", [6.5, 20, 10, 8.5, 8]):
        mt.column_dimensions[col].width = w
    _setup_sheet(mt, freeze="F5", autofilter=f"A4:{L(mt_last_col)}{mt_last_data}",
                 tab_color=TAB_COLORS["Ma trận"])

    parts = sorted(OrderedDict.fromkeys(it["part"] for it in items))
    part_items = {p: [it for it in items if it["part"] == p] for p in parts}

    # ---------- Nhận xét câu sai ----------
    nc = wb.create_sheet("Nhận xét câu sai")
    _apply_banner(
        nc, 5,
        "NHẬN XÉT TỰ ĐỘNG CHO TỪNG CÂU / Ý LÀM SAI",
        "Nhận xét HS dạng: Phần 1 sai: câu 1 (xem lại ...); Phần 2 sai: câu 1a (xem lại ...); Phần 3 sai: câu 3 (...)",
        "Chữ trong ngoặc lấy từ Template 2 (trống sẽ dùng \"xem lại <kiến thức>\" từ Template 1). "
        "Phần 1 & 3 sai khi điểm = 0; Phần 2 sai khi khác đáp án.",
    )
    nc.row_dimensions[4].height = 8
    for r, (lbl, val, lbl_fill, lbl_fg) in (
        (5, (LBL_TOT, msgs["tot"], GRN_FILL, "166534")),
        (6, (LBL_VANG, msgs["vang"], ABSENT_FILL, "475569")),
    ):
        a = nc.cell(r, 1, lbl)
        a.font = font(bold=True, color=lbl_fg)
        a.fill = lbl_fill
        a.border = BOX
        a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        nc.cell(r, 2, val)
        nc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        _style_merged_range(nc, r, 2, r, 5, border=BOX)
        nc.cell(r, 2).font = font()
        nc.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
        nc.row_dimensions[r].height = 24
    nc.row_dimensions[7].height = 8
    for c, t in enumerate(["Mã mục", "Tên câu trong nhận xét", "Đáp án đúng", "Số HS sai", "% HS sai"], start=1):
        head(nc.cell(8, c), t)
    nc.row_dimensions[8].height = 28

    nc_last_data = 8 + len(items)
    sai_rates = []
    sai_counts = []
    for i, it in enumerate(items):
        r = 9 + i
        nc.row_dimensions[r].height = 21
        sai = sum(1 for s in valid if s["res"][it["code"]] == 0)
        rate = sai / len(valid) if valid else None
        if rate is not None:
            sai_counts.append(sai)
            sai_rates.append(rate)
        vals = [it["code"], it["ten"], it["key"], sai, rate]
        row_bg = ZEBRA_FILL if i % 2 else None
        for c, v in enumerate(vals, start=1):
            cell = nc.cell(r, c, v)
            cell.font = font(bold=(c == 1), color="1B365D" if c == 1 else "1E293B")
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if row_bg is not None and c < 5:
                cell.fill = row_bg
        c5 = nc.cell(r, 5)
        c5.number_format = "0%"
        if rate is not None:
            if rate >= 0.5:
                c5.fill, c5.font = RED_FILL, font(bold=True, color="9B1C1C")
            elif rate >= 0.3:
                c5.fill, c5.font = YEL_FILL, font(bold=True, color="92400E")
            else:
                c5.fill, c5.font = GRN_FILL, font(color="166534")

    nc_buf = nc_last_data + 1
    nc.row_dimensions[nc_buf].height = 6
    nc_sum = nc_buf + 1
    nc.row_dimensions[nc_sum].height = 24
    nc.cell(nc_sum, 1, "Trung bình toàn bài")
    nc.merge_cells(start_row=nc_sum, start_column=1, end_row=nc_sum, end_column=2)
    _style_merged_range(nc, nc_sum, 1, nc_sum, 2, fill=SUMMARY_FILL, border=SUMMARY_BORDER)
    nc.cell(nc_sum, 1).font = font(bold=True, color="1B365D")
    nc.cell(nc_sum, 1).alignment = Alignment(horizontal="right", vertical="center")
    _style_summary_cell(nc.cell(nc_sum, 3, f"{len(items)} câu/ý"))
    _style_summary_cell(
        nc.cell(nc_sum, 4, sum(sai_counts) / len(sai_counts) if sai_counts else None),
        num_format="0.0",
    )
    _style_summary_cell(
        nc.cell(nc_sum, 5, sum(sai_rates) / len(sai_rates) if sai_rates else None),
        num_format="0%",
    )
    for col, w in zip("ABCDE", [22, 26, 15, 13, 14]):
        nc.column_dimensions[col].width = w
    _setup_sheet(nc, freeze="A9", autofilter=f"A8:E{nc_last_data}",
                 tab_color=TAB_COLORS["Nhận xét câu sai"], landscape=False)

    # ---------- Nhận xét HS ----------
    nx = wb.create_sheet("Nhận xét HS")
    heads = ["STT", "Họ tên", "SBD", "Mã đề", "Điểm"]
    for p in parts:
        loai = "ý" if part_items[p][0]["kind"] == "key" else "câu"
        heads.append(f"Số {loai} sai Phần {p} (/{len(part_items[p])})")
    heads += ["Tổng số câu/ý sai", "Nhận xét tổng hợp"]
    c_tong, c_nx = len(heads) - 1, len(heads)
    nx_sub = f"Tổng số: {len(students)} HS ({len(valid)} có bài, {len(students) - len(valid)} vắng)"
    if avg_score is not None:
        nx_sub += f"  |  Điểm trung bình lớp: {avg_score:.2f}"
    _apply_banner(nx, c_nx, "NHẬN XÉT TỔNG HỢP CHO TỪNG HỌC SINH", nx_sub)
    nx.row_dimensions[3].height = 6
    for c, t in enumerate(heads, start=1):
        head(nx.cell(4, c), t)
    nx.row_dimensions[4].height = 38

    nx_last_data = 4 + len(students)
    part_wrong_totals = [0] * len(parts)
    total_wrong_sum = 0
    for n, s in enumerate(students):
        r = 5 + n
        is_abs = not s["valid"]
        if s["valid"]:
            wrong = [it for it in items if s["res"][it["code"]] == 0]
            counts = [sum(1 for it in part_items[p] if s["res"][it["code"]] == 0) for p in parts]
            for pi, cnt in enumerate(counts):
                part_wrong_totals[pi] += cnt
            text = nhan_xet_hs(wrong, cm, kn) if wrong else msgs["tot"]
            tong = len(wrong)
            total_wrong_sum += tong
        else:
            counts, tong, text = [None] * len(parts), None, msgs["vang"]
        vals = [s["stt"], s["name"] or None, s["sbd"] or None, s["made"] or None, s["total"]] \
            + counts + [tong, text]
        row_bg = ABSENT_FILL if is_abs else (ZEBRA_FILL if n % 2 else None)
        for c, v in enumerate(vals, start=1):
            cell = nx.cell(r, c, v)
            cell.border = BOX
            if row_bg is not None:
                cell.fill = row_bg
            cell.alignment = Alignment(wrap_text=True, vertical="center",
                                       horizontal="left" if c in (2, c_nx) else "center")
            if is_abs:
                cell.font = font(italic=True, color="64748B")
            elif c == 5:
                cell.font = font(bold=True, color="1B365D")
                cell.number_format = "0.00"
            elif c in (c_tong, c_nx) and tong == 0:
                cell.fill = GRN_FILL
                cell.font = font(bold=(c == c_tong), color="166534")
            elif c == c_tong and tong is not None and items:
                ratio = tong / len(items)
                if ratio >= 0.5:
                    cell.font = font(bold=True, color="9B1C1C")
                elif ratio >= 0.25:
                    cell.font = font(bold=True, color="92400E")
                else:
                    cell.font = font(bold=True, color="1E293B")
            else:
                cell.font = font()
        nx.row_dimensions[r].height = _estimate_row_height(text, col_width=82, min_h=22)

    nx_buf = nx_last_data + 1
    nx.row_dimensions[nx_buf].height = 6
    nx_sum = nx_buf + 1
    nx.row_dimensions[nx_sum].height = 24
    nx.cell(nx_sum, 1, "Trung bình cả lớp")
    nx.merge_cells(start_row=nx_sum, start_column=1, end_row=nx_sum, end_column=4)
    _style_merged_range(nx, nx_sum, 1, nx_sum, 4, fill=SUMMARY_FILL, border=SUMMARY_BORDER)
    nx.cell(nx_sum, 1).font = font(bold=True, color="1B365D")
    nx.cell(nx_sum, 1).alignment = Alignment(horizontal="right", vertical="center")
    _style_summary_cell(nx.cell(nx_sum, 5, avg_score), num_format="0.00")
    for pi in range(len(parts)):
        avg_p = part_wrong_totals[pi] / len(valid) if valid else None
        _style_summary_cell(nx.cell(nx_sum, 6 + pi, avg_p), num_format="0.0")
    _style_summary_cell(
        nx.cell(nx_sum, c_tong, total_wrong_sum / len(valid) if valid else None),
        num_format="0.0",
    )
    _style_summary_cell(nx.cell(nx_sum, c_nx, f"Tính trên {len(valid)} HS có bài làm"), align="left")

    for c in range(1, c_nx + 1):
        w = {1: 7, 2: 18, 3: 10, 4: 8.5, 5: 8.5}.get(c, 14)
        if c == c_tong:
            w = 13
        if c == c_nx:
            w = 82
        nx.column_dimensions[L(c)].width = w
    _setup_sheet(nx, freeze="C5", autofilter=f"A4:{L(c_nx)}{nx_last_data}",
                 tab_color=TAB_COLORS["Nhận xét HS"])

    # ---------- Theo kiến thức ----------
    tk = wb.create_sheet("Theo kiến thức")
    KC = 4
    c_weak, c_strong = KC + len(knowledges), KC + len(knowledges) + 1
    _apply_banner(
        tk, c_strong,
        "TỶ LỆ ĐẠT THEO TỪNG KIẾN THỨC CỦA MỖI HỌC SINH",
        f"Ngưỡng đánh giá — Cần củng cố: dưới {weak:.0%}  |  Đã vững: từ {strong:.0%} trở lên",
    )
    # Hàng 3: dải chú thích màu
    tk.cell(3, 1, "Chú thích màu:")
    tk.merge_cells(start_row=3, start_column=1, end_row=3, end_column=2)
    _style_merged_range(tk, 3, 1, 3, 2, fill=SUB_FILL, border=BOX)
    tk.cell(3, 1).font = font(bold=True, size=9, color="475569")
    tk.cell(3, 1).alignment = Alignment(horizontal="right", vertical="center")
    for col_idx, lbl_txt, fill_c, fg_c in (
        (3, f"Cần củng cố (< {weak:.0%})", RED_FILL, "9B1C1C"),
        (4, f"Trung bình ({weak:.0%} – <{strong:.0%})", YEL_FILL, "92400E"),
        (5, f"Đã vững (≥ {strong:.0%})", GRN_FILL, "166534"),
    ):
        lc = tk.cell(3, col_idx, lbl_txt)
        lc.fill = fill_c
        lc.font = font(bold=True, size=8.5, color=fg_c)
        lc.border = BOX
        lc.alignment = CENTER
    tk.row_dimensions[3].height = 22
    tk.row_dimensions[4].height = 6

    # Hàng 5: số câu/ý của mỗi kiến thức
    tk.cell(5, 1, "Số câu/ý của kiến thức →")
    tk.merge_cells(start_row=5, start_column=1, end_row=5, end_column=3)
    _style_merged_range(tk, 5, 1, 5, 3, fill=GREY_FILL, border=BOX)
    tk.cell(5, 1).font = font(italic=True, bold=True, size=9, color="1B365D")
    tk.cell(5, 1).alignment = Alignment(horizontal="right", vertical="center")
    for j, k in enumerate(knowledges):
        cnt_cell = tk.cell(5, KC + j, len(items_of[k]))
        cnt_cell.font = font(bold=True, size=9.5, color="1B365D")
        cnt_cell.fill = CARD_HDR_FILL
        cnt_cell.border = BOX
        cnt_cell.alignment = CENTER
    for c in (c_weak, c_strong):
        empty_c = tk.cell(5, c, "")
        empty_c.fill = GREY_FILL
        empty_c.border = BOX
    tk.row_dimensions[5].height = 21

    # Hàng 6: tiêu đề cột
    for c, t in enumerate(["STT", "Họ tên", "Điểm"], start=1):
        head(tk.cell(6, c), t)
    for j, k in enumerate(knowledges):
        head(tk.cell(6, KC + j), k)
        tk.column_dimensions[L(KC + j)].width = 16
    head(tk.cell(6, c_weak), "Cần củng cố")
    head(tk.cell(6, c_strong), "Đã vững")
    tk.column_dimensions[L(c_weak)].width = 44
    tk.column_dimensions[L(c_strong)].width = 44
    tk.row_dimensions[6].height = 34

    tk_last_data = 6 + len(students)
    for n, s in enumerate(students):
        r = 7 + n
        is_abs = not s["valid"]
        row_bg = ABSENT_FILL if is_abs else (ZEBRA_FILL if n % 2 else None)
        for c, v in enumerate([s["stt"], s["name"] or None, s["total"]], start=1):
            cell = tk.cell(r, c, v)
            cell.border = BOX
            if row_bg is not None:
                cell.fill = row_bg
            cell.alignment = Alignment(horizontal="left" if c == 2 else "center", vertical="center")
            if is_abs:
                cell.font = font(italic=True, color="64748B")
            elif c == 3:
                cell.font = font(bold=True, color="1B365D")
                cell.number_format = "0.00"
            else:
                cell.font = font()

        for j, k in enumerate(knowledges):
            cell = tk.cell(r, KC + j)
            cell.border = BOX
            cell.alignment = CENTER
            if s["valid"]:
                p = s["pct"][k]
                cell.value = p
                cell.number_format = "0%"
                fill, fg = _pct_style(p, weak, strong)
                cell.fill = fill
                cell.font = font(bold=True, color=fg)
            else:
                cell.fill = ABSENT_FILL
                cell.font = font(italic=True, color="64748B")

        if s["valid"]:
            w = [k for k in knowledges if s["pct"][k] < weak]
            v = [k for k in knowledges if s["pct"][k] >= strong]
            w_txt = "; ".join(w) if w else "Không có"
            v_txt = "; ".join(v) if v else "Không có"
            s["weak"], s["strong"] = w, v
        else:
            w_txt, v_txt = "Không có bài / vắng", ""
            s["weak"], s["strong"] = [], []

        cw = tk.cell(r, c_weak, w_txt)
        cs = tk.cell(r, c_strong, v_txt)
        for col_c, txt, active_fg in ((cw, w_txt, "9B1C1C"), (cs, v_txt, "166534")):
            col_c.border = BOX
            if row_bg is not None:
                col_c.fill = row_bg
            col_c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            if is_abs:
                col_c.font = font(italic=True, color="64748B")
            elif txt == "Không có":
                col_c.font = font(italic=True, color="64748B")
            else:
                col_c.font = font(color=active_fg)

        tk.row_dimensions[r].height = max(
            _estimate_row_height(w_txt, col_width=44, min_h=21),
            _estimate_row_height(v_txt, col_width=44, min_h=21),
        )

    tk_buf = tk_last_data + 1
    tk.row_dimensions[tk_buf].height = 6
    tk_sum = tk_buf + 1
    tk.row_dimensions[tk_sum].height = 24
    tk.cell(tk_sum, 1, "Trung bình cả lớp")
    tk.merge_cells(start_row=tk_sum, start_column=1, end_row=tk_sum, end_column=2)
    _style_merged_range(tk, tk_sum, 1, tk_sum, 2, fill=SUMMARY_FILL, border=SUMMARY_BORDER)
    tk.cell(tk_sum, 1).font = font(bold=True, color="1B365D")
    tk.cell(tk_sum, 1).alignment = Alignment(horizontal="right", vertical="center")
    _style_summary_cell(tk.cell(tk_sum, 3, avg_score), num_format="0.00")
    for j, k in enumerate(knowledges):
        avg_k = sum(s["pct"][k] for s in valid) / len(valid) if valid else None
        cell = tk.cell(tk_sum, KC + j, avg_k)
        _style_summary_cell(cell, num_format="0%")
        if avg_k is not None:
            fill, fg = _pct_style(avg_k, weak, strong)
            cell.fill = fill
            cell.font = font(bold=True, color=fg)
    n_need_weak = sum(1 for s in valid if s["weak"])
    n_all_strong = sum(1 for s in valid if s["strong"])
    _style_summary_cell(tk.cell(tk_sum, c_weak, f"{n_need_weak}/{len(valid)} HS có phần cần củng cố"), align="left")
    _style_summary_cell(tk.cell(tk_sum, c_strong, f"{n_all_strong}/{len(valid)} HS có phần đã vững"), align="left")

    for col, w in zip("ABC", [6.5, 20, 8.5]):
        tk.column_dimensions[col].width = w
    _setup_sheet(tk, freeze="D7", autofilter=f"A6:{L(c_strong)}{tk_last_data}",
                 tab_color=TAB_COLORS["Theo kiến thức"])

    # ---------- Cả lớp ----------
    cl = wb.create_sheet("Cả lớp")
    _apply_banner(
        cl, 6,
        "THỐNG KÊ CẢ LỚP THEO KIẾN THỨC",
        "Tổng hợp mức độ nắm kiến thức toàn lớp — giúp giáo viên xác định nhanh chuyên đề cần ôn tập",
    )
    cl.row_dimensions[3].height = 8

    # Hàng 4-5: 3 thẻ KPI tổng quan
    absent_cnt = len(students) - len(valid)
    kpi_cards = [
        (1, 2, "Sĩ số có bài / Tổng sĩ số",
         f"{len(valid)} / {len(students)} HS" + (f" (vắng {absent_cnt})" if absent_cnt else "")),
        (3, 4, "Điểm trung bình lớp", f"{avg_score:.2f}" if avg_score is not None else "—"),
        (5, 6, "Điểm cao nhất / thấp nhất",
         f"{max_score:.2f} / {min_score:.2f}" if max_score is not None else "—"),
    ]
    cl.row_dimensions[4].height = 20
    cl.row_dimensions[5].height = 28
    for c_start, c_end, kpi_lbl, kpi_val in kpi_cards:
        cl.cell(4, c_start, kpi_lbl)
        cl.merge_cells(start_row=4, start_column=c_start, end_row=4, end_column=c_end)
        _style_merged_range(cl, 4, c_start, 4, c_end, fill=CARD_HDR_FILL, border=BOX)
        cl.cell(4, c_start).font = font(bold=True, size=9.5, color="1B365D")
        cl.cell(4, c_start).alignment = CENTER

        cl.cell(5, c_start, kpi_val)
        cl.merge_cells(start_row=5, start_column=c_start, end_row=5, end_column=c_end)
        _style_merged_range(cl, 5, c_start, 5, c_end, fill=CARD_VAL_FILL, border=BOX)
        cl.cell(5, c_start).font = font(bold=True, size=14, color="1B365D")
        cl.cell(5, c_start).alignment = CENTER
    cl.row_dimensions[6].height = 10

    for c, t in enumerate(["Kiến thức", "Số câu/ý", "Số HS có bài", "Tỷ lệ đạt TB cả lớp",
                           "Số HS dưới ngưỡng", "% HS dưới ngưỡng"], start=1):
        head(cl.cell(7, c), t)
    cl.row_dimensions[7].height = 32

    cl_avgs, cl_belows, cl_below_pcts = [], [], []
    for j, k in enumerate(knowledges):
        r = 8 + j
        cl.row_dimensions[r].height = 24
        ps = [s["pct"][k] for s in valid]
        avg = sum(ps) / len(ps) if ps else None
        below = sum(1 for p in ps if p < weak)
        below_pct = below / len(ps) if ps else None
        if avg is not None:
            cl_avgs.append(avg)
            cl_belows.append(below)
            cl_below_pcts.append(below_pct)
        vals = [k, len(items_of[k]), len(ps), avg, below, below_pct]
        row_bg = ZEBRA_FILL if j % 2 else None
        for c, v in enumerate(vals, start=1):
            cell = cl.cell(r, c, v)
            cell.font = font(bold=(c == 1))
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center" if c > 1 else "left", vertical="center")
            if row_bg is not None and c not in (4, 6):
                cell.fill = row_bg
        c4 = cl.cell(r, 4)
        c6 = cl.cell(r, 6)
        c4.number_format = "0%"
        c6.number_format = "0%"
        if avg is not None:
            fill, fg = _pct_style(avg, weak, strong)
            c4.fill = fill
            c4.font = font(bold=True, color=fg)
        if below_pct is not None:
            if below_pct >= 0.3:
                c6.fill, c6.font = RED_FILL, font(bold=True, color="9B1C1C")
            elif below_pct >= 0.15:
                c6.fill, c6.font = YEL_FILL, font(bold=True, color="92400E")
            else:
                c6.fill, c6.font = GRN_FILL, font(color="166534")

    if knowledges:
        cl_sum = 8 + len(knowledges)
        cl.row_dimensions[cl_sum].height = 24
        _style_summary_cell(cl.cell(cl_sum, 1, "Trung bình / Tổng"), align="left")
        _style_summary_cell(cl.cell(cl_sum, 2, sum(len(items_of[k]) for k in knowledges)))
        _style_summary_cell(cl.cell(cl_sum, 3, len(valid)))
        _style_summary_cell(
            cl.cell(cl_sum, 4, sum(cl_avgs) / len(cl_avgs) if cl_avgs else None),
            num_format="0%",
        )
        _style_summary_cell(
            cl.cell(cl_sum, 5, sum(cl_belows) / len(cl_belows) if cl_belows else None),
            num_format="0.0",
        )
        _style_summary_cell(
            cl.cell(cl_sum, 6, sum(cl_below_pcts) / len(cl_below_pcts) if cl_below_pcts else None),
            num_format="0%",
        )
        note_row = cl_sum + 2
    else:
        note_row = 9

    note = f"Học sinh không có bài/vắng được loại khỏi thống kê. Ngưỡng cần củng cố: dưới {weak:.0%}  |  Đã vững: từ {strong:.0%} trở lên."
    cl.cell(note_row, 1, note).font = font(italic=True, size=9, color="475569")

    if knowledges and valid:
        cl_chart = _build_bar_chart(
            cl,
            title="Tỷ lệ đạt trung bình cả lớp theo kiến thức (%)",
            data_col=4,
            cat_col=1,
            header_row=7,
            first_data_row=8,
            last_data_row=7 + len(knowledges),
            color_hex="1B365D",
            width=20,
            height=10.5,
            show_labels=True,
        )
        cl.add_chart(cl_chart, f"A{note_row + 2}")

    cl.column_dimensions["A"].width = 34
    for c in "BCDEF":
        cl.column_dimensions[c].width = 17
    _setup_sheet(cl, freeze="A8", tab_color=TAB_COLORS["Cả lớp"])

    # ---------- Thống kê câu ----------
    tc = wb.create_sheet("Thống kê câu")
    _apply_banner(
        tc, 8,
        "THỐNG KÊ CHI TIẾT TỪNG CÂU / Ý",
        "Ánh xạ kiến thức, nhận xét khi sai và tỷ lệ học sinh làm đúng",
    )
    tc.row_dimensions[3].height = 6
    for c, t in enumerate(["Câu", "Phần", "Đáp án", "Kiến thức", "Nhận xét khi sai",
                           "Số HS đúng", "Số HS sai", "% đúng"], start=1):
        head(tc.cell(4, c), t)
    tc.row_dimensions[4].height = 30

    tc_last_data = 4 + len(items)
    dungs, sais, rates = [], [], []
    for i, it in enumerate(items):
        r = 5 + i
        dung = sum(s["res"][it["code"]] for s in valid)
        tong = len(valid)
        sai = tong - dung
        rate = dung / tong if tong else None
        if rate is not None:
            dungs.append(dung)
            sais.append(sai)
            rates.append(rate)
        kn_txt = kn.get(it["code"], "(chưa gán)")
        cm_txt = cm.get(it["code"], "")
        vals = [it["code"], f"Phần {it['part']}", it["key"], kn_txt, cm_txt, dung, sai, rate]
        row_bg = ZEBRA_FILL if i % 2 else None
        p_fill, p_fg = PART_STYLES.get(it["part"], (GREY_FILL, "334155"))
        for c, v in enumerate(vals, start=1):
            cell = tc.cell(r, c, v)
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="center",
                                       horizontal="left" if c in (4, 5) else "center")
            if c == 1:
                cell.font = font(bold=True, color="1B365D")
            elif c == 2:
                cell.fill = p_fill
                cell.font = font(bold=True, color=p_fg)
            elif c == 4 and kn_txt == "(chưa gán)":
                cell.font = font(italic=True, color="94A3B8")
            else:
                cell.font = font()
            if row_bg is not None and c not in (2, 8):
                cell.fill = row_bg
        c8 = tc.cell(r, 8)
        c8.number_format = "0%"
        if rate is not None:
            fill, fg = _pct_style(rate, 0.5, 0.8)
            c8.fill = fill
            c8.font = font(bold=True, color=fg)
        tc.row_dimensions[r].height = max(
            _estimate_row_height(kn_txt, col_width=28, min_h=21),
            _estimate_row_height(cm_txt, col_width=56, min_h=21),
        )

    tc_buf = tc_last_data + 1
    tc.row_dimensions[tc_buf].height = 6
    tc_sum = tc_buf + 1
    tc.row_dimensions[tc_sum].height = 24
    tc.cell(tc_sum, 1, "Tổng / Trung bình")
    tc.merge_cells(start_row=tc_sum, start_column=1, end_row=tc_sum, end_column=5)
    _style_merged_range(tc, tc_sum, 1, tc_sum, 5, fill=SUMMARY_FILL, border=SUMMARY_BORDER)
    tc.cell(tc_sum, 1).font = font(bold=True, color="1B365D")
    tc.cell(tc_sum, 1).alignment = Alignment(horizontal="right", vertical="center")
    _style_summary_cell(tc.cell(tc_sum, 6, sum(dungs) / len(dungs) if dungs else None), num_format="0.0")
    _style_summary_cell(tc.cell(tc_sum, 7, sum(sais) / len(sais) if sais else None), num_format="0.0")
    _style_summary_cell(tc.cell(tc_sum, 8, sum(rates) / len(rates) if rates else None), num_format="0%")

    if items and valid:
        tc_chart = _build_bar_chart(
            tc,
            title="Tỷ lệ làm đúng theo từng câu / ý (%)",
            data_col=8,
            cat_col=1,
            header_row=4,
            first_data_row=5,
            last_data_row=tc_last_data,
            color_hex="2B6CB0",
            width=20,
            height=11,
            show_labels=len(items) <= 18,
        )
        tc.add_chart(tc_chart, "J4")

    for col, w in zip("ABCDEFGH", [11, 10, 11, 28, 56, 12, 12, 11]):
        tc.column_dimensions[col].width = w
    _setup_sheet(tc, freeze="A5", autofilter=f"A4:H{tc_last_data}",
                 tab_color=TAB_COLORS["Thống kê câu"])

    # Đưa sheet gốc lên đầu, rồi các sheet kết quả
    ordered = [data["ws"].title] + OUT_SHEETS
    wb._sheets = [wb[n] for n in ordered] + [w for w in wb.worksheets if w.title not in ordered]
    wb.active = 0
    wb.save(out_path)

    if data["keys"] and len(data["keys"]) > 1:
        warns.append(f"File có nhiều mã đề ({', '.join(data['keys'])}). Template được áp dụng theo SỐ CÂU; "
                     "nếu đề đã trộn thứ tự câu giữa các mã đề thì cần làm riêng từng mã.")
    vang = [str(s["stt"]) for s in students if not s["valid"]]
    if vang:
        warns.append(f"Học sinh không có bài (STT {', '.join(vang)}) được bỏ qua khi thống kê.")
    return out_path, warns


# ----------------------------------------------------------------------------
# 4. GIAO DIỆN (tkinter) + DÒNG LỆNH
# ----------------------------------------------------------------------------
def _app_dir():
    """Thư mục chứa file .exe (khi đóng gói PyInstaller) hoặc file .py."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _find_local_file(base_dir, *rel_paths):
    """Tìm file tồn tại đầu tiên trong thư mục chạy chương trình."""
    for rel in rel_paths:
        p = os.path.join(base_dir, rel)
        if os.path.isfile(p):
            return p
    return ""


def _resource_path(rel_path):
    """Đường dẫn tới tài nguyên đóng gói trong PyInstaller (_MEIPASS) hoặc thư mục mã nguồn."""
    base = getattr(sys, "_MEIPASS", _app_dir())
    return os.path.join(base, rel_path)


def _enable_windows_dpi():
    """Bật High-DPI và AppUserModelID trên Windows để chữ và icon sắc nét."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("TLVP.PhanTichUnT.1")
    except Exception:
        pass


def chay_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    _enable_windows_dpi()
    base_dir = _app_dir()
    unt_default = _find_local_file(base_dir, "bangdiem.xlsx", "BangDiem.xlsx",
                                   os.path.join("BangDiem", "bangdiem.xlsx"))
    tpl_default = _find_local_file(base_dir, "Template.xlsx", "template.xlsx")
    out_default = (os.path.splitext(unt_default)[0] + "_Phan_tich_kien_thuc.xlsx") if unt_default else ""

    BG_APP = "#F1F5F9"
    BG_CARD = "#FFFFFF"
    NAVY = "#1B365D"
    BLUE = "#2B6CB0"
    SKY = "#38BDF8"
    BORDER_C = "#CBD5E1"
    TEXT_MAIN = "#1E293B"
    TEXT_MUTED = "#64748B"

    root = tk.Tk()
    root.title("Phân Tích Kiến Thức UnT")
    root.configure(bg=BG_APP)
    root.minsize(740, 560)

    icon_path = _resource_path(os.path.join("assets", "app_icon.ico"))
    if os.path.isfile(icon_path):
        try:
            root.iconbitmap(icon_path)
        except Exception:
            pass

    v_unt = tk.StringVar(value=unt_default)
    v_tpl = tk.StringVar(value=tpl_default)
    v_out = tk.StringVar(value=out_default)
    v_weak = tk.StringVar(value="50")
    v_strong = tk.StringVar(value="80")
    v_open_after = tk.BooleanVar(value=True)
    v_status = tk.StringVar(value="Sẵn sàng — kiểm tra đường dẫn tệp và bấm 'Tạo file phân tích'.")

    def make_flat_btn(parent, text, cmd, bg="#E2E8F0", fg=TEXT_MAIN, hover_bg="#CBD5E1",
                      bold=False, padx=14, pady=7):
        btn = tk.Button(
            parent,
            text=text,
            command=cmd,
            bg=bg,
            fg=fg,
            activebackground=hover_bg,
            activeforeground=fg,
            relief="flat",
            bd=0,
            cursor="hand2",
            font=("Segoe UI", 9, "bold" if bold else "normal"),
            padx=padx,
            pady=pady,
        )
        btn.bind("<Enter>", lambda _e: btn.configure(bg=hover_bg))
        btn.bind("<Leave>", lambda _e: btn.configure(bg=bg))
        return btn

    def chon_mo(var, title):
        p = filedialog.askopenfilename(title=title, initialdir=base_dir,
                                       filetypes=[("Excel", "*.xlsx")])
        if p:
            var.set(p)
            if var is v_unt and not v_out.get():
                v_out.set(os.path.splitext(p)[0] + "_Phan_tich_kien_thuc.xlsx")

    def chon_luu(var, title):
        p = filedialog.asksaveasfilename(title=title, initialdir=base_dir,
                                         defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            var.set(p)

    # ---------- Header Banner ----------
    header = tk.Frame(root, bg=NAVY, padx=20, pady=14)
    header.pack(fill="x")
    logo = tk.Canvas(header, width=44, height=44, bg=NAVY, highlightthickness=0)
    logo.pack(side="left", padx=(0, 14))
    logo.create_rectangle(2, 2, 42, 42, fill="#234575", outline=SKY, width=1)
    logo.create_line(8, 34, 36, 34, fill="#E2E8F0", width=2)
    logo.create_rectangle(10, 22, 16, 32, fill=SKY, outline="")
    logo.create_rectangle(19, 16, 25, 32, fill="#F59E0B", outline="")
    logo.create_rectangle(28, 10, 34, 32, fill="#22C55E", outline="")
    logo.create_oval(30, 4, 40, 14, fill="#22C55E", outline="#FFFFFF", width=1)

    hdr_txt = tk.Frame(header, bg=NAVY)
    hdr_txt.pack(side="left", fill="x", expand=True)
    tk.Label(
        hdr_txt,
        text="PHÂN TÍCH KIẾN THỨC BẢNG ĐIỂM UnT",
        bg=NAVY,
        fg="#FFFFFF",
        font=("Segoe UI", 13, "bold"),
        anchor="w",
    ).pack(fill="x")
    tk.Label(
        hdr_txt,
        text="Tự động tạo ma trận đúng/sai, thống kê chuyên đề và nhận xét từng học sinh",
        bg=NAVY,
        fg="#CBD5E1",
        font=("Segoe UI", 9),
        anchor="w",
    ).pack(fill="x", pady=(2, 0))
    tk.Frame(root, bg=SKY, height=3).pack(fill="x")

    # ---------- Vùng nội dung chính ----------
    body = tk.Frame(root, bg=BG_APP, padx=18, pady=14)
    body.pack(fill="both", expand=True)

    def make_card(title):
        outer = tk.Frame(body, bg=BG_CARD, highlightbackground=BORDER_C, highlightthickness=1)
        outer.pack(fill="x", pady=(0, 12))
        inner = tk.Frame(outer, bg=BG_CARD, padx=16, pady=12)
        inner.pack(fill="x")
        tk.Label(
            inner,
            text=title,
            bg=BG_CARD,
            fg=NAVY,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))
        return inner

    # Card 1: Tệp dữ liệu
    card_files = make_card("1. Tệp dữ liệu đầu vào & đầu ra")
    file_specs = [
        ("File bảng điểm UnT (.xlsx):", v_unt, "Chọn...", lambda: chon_mo(v_unt, "Chọn file UnT"), True),
        ("File Template kiến thức & nhận xét (.xlsx):", v_tpl, "Chọn...", lambda: chon_mo(v_tpl, "Chọn file Template"), True),
        ("File Excel kết quả xuất ra:", v_out, "Lưu tại...", lambda: chon_luu(v_out, "Lưu file kết quả"), False),
    ]
    for label_txt, var, btn_txt, cmd, must_exist in file_specs:
        row_box = tk.Frame(card_files, bg=BG_CARD)
        row_box.pack(fill="x", pady=(0, 8))
        top_line = tk.Frame(row_box, bg=BG_CARD)
        top_line.pack(fill="x")
        tk.Label(top_line, text=label_txt, bg=BG_CARD, fg=TEXT_MAIN,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(side="left")
        lbl_state = tk.Label(top_line, text="", bg=BG_CARD, font=("Segoe UI", 8), anchor="e")
        lbl_state.pack(side="right")

        inp_line = tk.Frame(row_box, bg=BG_CARD)
        inp_line.pack(fill="x", pady=(3, 0))
        entry_wrap = tk.Frame(inp_line, bg=BG_CARD, highlightbackground=BORDER_C, highlightthickness=1)
        entry_wrap.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ent = tk.Entry(entry_wrap, textvariable=var, relief="flat", bd=0,
                       bg="#FFFFFF", fg=TEXT_MAIN, font=("Segoe UI", 10))
        ent.pack(fill="x", padx=7, pady=5)
        ent.bind("<FocusIn>", lambda _e, w=entry_wrap: w.configure(highlightbackground=BLUE))
        ent.bind("<FocusOut>", lambda _e, w=entry_wrap: w.configure(highlightbackground=BORDER_C))
        make_flat_btn(inp_line, btn_txt, cmd, padx=12, pady=5).pack(side="right")

        def _update_file_state(*_args, v=var, lbl=lbl_state, check_exists=must_exist):
            path = v.get().strip()
            if not path:
                lbl.configure(text="• Chưa chọn tệp", fg="#B45309")
            elif check_exists and not os.path.isfile(path):
                lbl.configure(text="• Không tìm thấy tệp", fg="#B91C1C")
            elif check_exists:
                lbl.configure(text=f"✓ Sẵn sàng ({os.path.basename(path)})", fg="#15803D")
            else:
                lbl.configure(text=f"✓ Xuất tới {os.path.basename(path)}", fg="#1D4ED8")

        var.trace_add("write", _update_file_state)
        _update_file_state()

    # Card 2: Ngưỡng phân loại kiến thức
    card_thresh = make_card("2. Ngưỡng phân loại kiến thức (%)")
    thresh_row = tk.Frame(card_thresh, bg=BG_CARD)
    thresh_row.pack(fill="x")

    b_weak = tk.Frame(thresh_row, bg="#FDE2E1", highlightbackground="#FCA5A5", highlightthickness=1, padx=10, pady=6)
    b_weak.pack(side="left", padx=(0, 10))
    tk.Label(b_weak, text="Cần củng cố (<)", bg="#FDE2E1", fg="#9B1C1C",
             font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
    tk.Entry(b_weak, textvariable=v_weak, width=5, justify="center", relief="flat",
             bg="#FFFFFF", fg="#9B1C1C", font=("Segoe UI", 10, "bold")).pack(side="left")
    tk.Label(b_weak, text="%", bg="#FDE2E1", fg="#9B1C1C", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(4, 0))

    b_mid = tk.Frame(thresh_row, bg="#FEF3C7", highlightbackground="#FCD34D", highlightthickness=1, padx=12, pady=7)
    b_mid.pack(side="left", fill="x", expand=True, padx=(0, 10))
    lbl_mid = tk.Label(b_mid, text="", bg="#FEF3C7", fg="#92400E", font=("Segoe UI", 9, "bold"))
    lbl_mid.pack()

    b_strong = tk.Frame(thresh_row, bg="#DCFCE7", highlightbackground="#86EFAC", highlightthickness=1, padx=10, pady=6)
    b_strong.pack(side="right")
    tk.Label(b_strong, text="Đã vững (≥)", bg="#DCFCE7", fg="#166534",
             font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
    tk.Entry(b_strong, textvariable=v_strong, width=5, justify="center", relief="flat",
             bg="#FFFFFF", fg="#166534", font=("Segoe UI", 10, "bold")).pack(side="left")
    tk.Label(b_strong, text="%", bg="#DCFCE7", fg="#166534", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(4, 0))

    def _update_thresh_preview(*_args):
        try:
            w = float(v_weak.get())
            s = float(v_strong.get())
            if 0 < w < s <= 100:
                lbl_mid.configure(text=f"Trung bình: {w:g}% – < {s:g}%", fg="#92400E")
            else:
                lbl_mid.configure(text="Ngưỡng chưa hợp lệ (0 < yếu < vững ≤ 100)", fg="#B91C1C")
        except ValueError:
            lbl_mid.configure(text="Nhập số hợp lệ (vd: 50 và 80)", fg="#B91C1C")

    v_weak.trace_add("write", _update_thresh_preview)
    v_strong.trace_add("write", _update_thresh_preview)
    _update_thresh_preview()

    # ---------- Tùy chọn & Thanh nút tác vụ ----------
    opt_row = tk.Frame(body, bg=BG_APP)
    opt_row.pack(fill="x", pady=(2, 10))
    tk.Checkbutton(
        opt_row,
        text="Tự động mở file Excel sau khi tạo xong",
        variable=v_open_after,
        bg=BG_APP,
        activebackground=BG_APP,
        fg=TEXT_MAIN,
        font=("Segoe UI", 9),
        cursor="hand2",
    ).pack(side="left")

    def open_folder():
        out_p = v_out.get().strip()
        target = os.path.dirname(os.path.abspath(out_p)) if out_p else base_dir
        if not os.path.isdir(target):
            target = base_dir
        try:
            os.startfile(target)
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không mở được thư mục: {e}")

    def tao_mau():
        if not v_unt.get().strip():
            return messagebox.showwarning("Thiếu file", "Hãy chọn file bảng điểm UnT trước.")
        p = filedialog.asksaveasfilename(title="Lưu Template trống", initialdir=base_dir,
                                         defaultextension=".xlsx",
                                         initialfile="Template_kien_thuc_nhan_xet.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        v_status.set("Đang tạo file Template trống...")
        pbar.start(12)
        root.update_idletasks()
        try:
            tao_template(v_unt.get().strip(), p)
            v_tpl.set(p)
            v_status.set(f"Đã tạo Template: {os.path.basename(p)}")
            messagebox.showinfo("Xong", "Đã tạo Template trống.\nHãy mở ra, điền kiến thức và nhận xét vào cột B (ô vàng), "
                                        "lưu lại rồi bấm 'Tạo file phân tích'.")
        except Exception as e:
            v_status.set("Có lỗi khi tạo Template.")
            messagebox.showerror("Lỗi", str(e))
        finally:
            pbar.stop()

    def chay():
        unt_p, tpl_p, out_p = v_unt.get().strip(), v_tpl.get().strip(), v_out.get().strip()
        if not (unt_p and tpl_p and out_p):
            return messagebox.showwarning("Thiếu thông tin", "Hãy chọn đủ 3 file ở trên.")
        try:
            weak_v = float(v_weak.get())
            strong_v = float(v_strong.get())
            if not (0 < weak_v < strong_v <= 100):
                raise ValueError
        except ValueError:
            return messagebox.showwarning("Sai ngưỡng", "Ngưỡng % phải thỏa mãn: 0 < Cần củng cố < Đã vững ≤ 100.")

        v_status.set("Đang phân tích dữ liệu và xuất Excel...")
        pbar.start(12)
        root.update_idletasks()
        try:
            out, warns = phan_tich(unt_p, tpl_p, out_p, weak=weak_v / 100, strong=strong_v / 100)
            v_status.set(f"Hoàn tất! Đã lưu: {os.path.basename(out)}")
            msg = f"Đã tạo thành công:\n{out}"
            if warns:
                msg += "\n\nLưu ý:\n- " + "\n- ".join(warns)
            messagebox.showinfo("Hoàn tất", msg)
            if v_open_after.get():
                try:
                    os.startfile(out)
                except Exception:
                    pass
        except PermissionError:
            v_status.set("Lỗi: File kết quả đang được mở trong Excel.")
            messagebox.showerror("Lỗi", "Không ghi được file kết quả. Hãy đóng file Excel đang mở rồi thử lại.")
        except Exception as e:
            v_status.set("Có lỗi trong quá trình phân tích.")
            messagebox.showerror("Lỗi", str(e))
        finally:
            pbar.stop()

    bar = tk.Frame(body, bg=BG_APP)
    bar.pack(fill="x", pady=(0, 6))
    make_flat_btn(bar, "Tạo Template trống", tao_mau, padx=14, pady=9).pack(side="left", padx=(0, 8))
    make_flat_btn(bar, "Mở thư mục", open_folder, padx=14, pady=9).pack(side="left")
    make_flat_btn(bar, "Tạo file phân tích", chay, bg=NAVY, fg="#FFFFFF", hover_bg=BLUE,
                  bold=True, padx=22, pady=9).pack(side="right")

    # ---------- Thanh trạng thái cuối cửa sổ ----------
    status_bar = tk.Frame(root, bg="#E2E8F0", padx=16, pady=6)
    status_bar.pack(fill="x", side="bottom")
    tk.Label(status_bar, textvariable=v_status, bg="#E2E8F0", fg=TEXT_MUTED,
             font=("Segoe UI", 8), anchor="w").pack(side="left", fill="x", expand=True)
    pbar = ttk.Progressbar(status_bar, mode="indeterminate", length=110)
    pbar.pack(side="right")

    # Căn giữa cửa sổ trên màn hình
    root.update_idletasks()
    w, h = max(760, root.winfo_reqwidth()), max(580, root.winfo_reqheight())
    x = max(0, (root.winfo_screenwidth() - w) // 2)
    y = max(0, (root.winfo_screenheight() - h) // 2)
    root.geometry(f"{w}x{h}+{x}+{y}")
    root.mainloop()


def main(argv=None):
    ap = argparse.ArgumentParser(description="Phân tích kiến thức từ bảng điểm chi tiết UnT")
    ap.add_argument("--unt", help="File Excel bảng điểm chi tiết xuất từ UnT")
    ap.add_argument("--template", help="File Excel Template (kiến thức + nhận xét)")
    ap.add_argument("--out", help="File Excel kết quả (hoặc file Template khi dùng --tao-template)")
    ap.add_argument("--tao-template", action="store_true", help="Tạo Template trống từ file UnT")
    ap.add_argument("--weak", type=float, default=0.5, help="Ngưỡng cần củng cố (mặc định 0.5)")
    ap.add_argument("--strong", type=float, default=0.8, help="Ngưỡng đã vững (mặc định 0.8)")
    ap.add_argument("--sheet", help="Tên sheet bảng điểm (mặc định tự tìm)")
    args = ap.parse_args(argv)

    if not (args.unt or args.template or args.out or args.tao_template):
        try:
            return chay_gui()
        except Exception as e:  # không có tkinter / không có màn hình
            print(f"Không mở được giao diện ({e}). Dùng dòng lệnh, xem: python {sys.argv[0]} -h")
            return 1

    if args.tao_template:
        if not (args.unt and args.out):
            ap.error("--tao-template cần --unt và --out")
        print("Đã tạo template:", tao_template(args.unt, args.out, args.sheet))
        return 0
    if not (args.unt and args.template and args.out):
        ap.error("cần đủ --unt, --template và --out")
    out, warns = phan_tich(args.unt, args.template, args.out, args.weak, args.strong, args.sheet)
    print("Đã tạo:", out)
    for w in warns:
        print("Lưu ý:", w)
    return 0


if __name__ == "__main__":
    sys.exit(main())
