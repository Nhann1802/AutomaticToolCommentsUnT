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
import os
import re
import sys
from collections import OrderedDict

from openpyxl import Workbook, load_workbook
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
_thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
GREY_FILL = PatternFill("solid", fgColor="F2F2F2")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
YEL_FILL = PatternFill("solid", fgColor="FFEB9C")
GRN_FILL = PatternFill("solid", fgColor="C6EFCE")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def font(**kw):
    kw.setdefault("name", "Arial")
    kw.setdefault("size", 10)
    return Font(**kw)


def head(cell, text):
    cell.value = text
    cell.font = font(bold=True, color="FFFFFF")
    cell.fill = HDR_FILL
    cell.alignment = CENTER
    cell.border = BOX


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

    def build(ws, title, note1, note2, col_b_title, col_b_width, extra=None):
        ws["A1"] = title
        ws["A1"].font = font(bold=True, size=13)
        ws["A2"] = note1
        ws["A3"] = note2
        for a in ("A2", "A3"):
            ws[a].font = font(italic=True, size=9)
        h = 5
        if extra:  # các dòng lời nhận xét đặc biệt (ô vàng)
            for k, (label, default) in enumerate(extra):
                a = ws.cell(5 + k, 1, label)
                a.font = font(bold=True)
                a.border = BOX
                b = ws.cell(5 + k, 2, default)
                b.fill = INPUT_FILL
                b.font = font()
                b.border = BOX
                b.alignment = Alignment(wrap_text=True, vertical="center")
            h = 5 + len(extra) + 1
        for c, t in enumerate(["Câu", col_b_title, "Phần", "Đáp án (tham khảo)"], start=1):
            head(ws.cell(h, c), t)
        for i, it in enumerate(items):
            r = h + 1 + i
            ws.cell(r, 1, it["code"])
            ws.cell(r, 2).fill = INPUT_FILL
            ws.cell(r, 3, f"Phần {it['part']}")
            ws.cell(r, 4, it["key"])
            for c in range(1, 5):
                ws.cell(r, c).font = font(color="808080" if c in (3, 4) else "000000")
                ws.cell(r, c).border = BOX
            ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
            ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(r, 3).alignment = Alignment(horizontal="center")
            ws.cell(r, 4).alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 24 if extra else 12
        ws.column_dimensions["B"].width = col_b_width
        ws.column_dimensions["C"].width = 10
        ws.column_dimensions["D"].width = 18
        ws.freeze_panes = f"A{h + 1}"

    ws1 = wb.active
    ws1.title = T1_NAME
    build(ws1, "TEMPLATE 1 – KIẾN THỨC TƯƠNG ỨNG VỚI TỪNG CÂU",
          "Nhập tên kiến thức vào cột B (ô vàng). Các câu cùng kiến thức phải ghi giống nhau. "
          "Ví dụ: câu P1-C1 → \"Phương trình bậc nhất\" (chỉ là ví dụ minh họa).",
          "Mỗi kiến thức nên có ít nhất 2–3 câu/ý. Câu bỏ trống sẽ không được tính vào thống kê kiến thức.",
          "Kiến thức", 40)
    ws2 = wb.create_sheet(T2_NAME)
    build(ws2, "TEMPLATE 2 – NHẬN XÉT KHI HỌC SINH LÀM SAI TỪNG CÂU",
          "Nhập vào cột B (ô vàng) nội dung sẽ hiện TRONG NGOẶC sau tên câu sai, ví dụ nhận xét học sinh: "
          "\"Phần 1 sai: câu 1 (xem lại cách giải phương trình bậc nhất), câu 4 (xem lại ...)\". "
          "Chỉ cần viết phần trong ngoặc, ví dụ: xem lại cách giải phương trình bậc nhất.",
          "Câu để trống sẽ dùng \"xem lại <kiến thức>\" theo Template 1 (nếu đã gán kiến thức); "
          "nếu không có thì chỉ ghi tên câu. Hai dòng đầu (ô vàng) là lời nhận xét đặc biệt, sửa tùy ý.",
          "Nội dung trong ngoặc (xem lại ...)", 80,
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
def _fill_for(p, weak, strong):
    if p < weak:
        return RED_FILL
    if p >= strong:
        return GRN_FILL
    return YEL_FILL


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


def phan_tich(unt_path, template_path, out_path, weak=0.5, strong=0.8, sheet=None):
    data = doc_unt(unt_path, sheet)
    items, students, wb = data["items"], data["students"], data["wb"]
    kn, cm, warns, msgs = doc_template(template_path, items)

    # Danh sách kiến thức theo thứ tự xuất hiện
    knowledges = list(OrderedDict.fromkeys(kn[it["code"]] for it in items if it["code"] in kn))
    items_of = {k: [it["code"] for it in items if kn.get(it["code"]) == k] for k in knowledges}
    valid = [s for s in students if s["valid"]]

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
    mt.cell(1, 1, "Kiến thức →").font = font(bold=True)
    for c, t in enumerate(["STT", "Họ tên", "SBD", "Mã đề", "Điểm"], start=1):
        head(mt.cell(2, c), t)
    for i, it in enumerate(items):
        k = mt.cell(1, FC + i, kn.get(it["code"], ""))
        k.font = font(size=8, bold=True)
        k.fill = GREY_FILL
        k.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center", text_rotation=90)
        head(mt.cell(2, FC + i), it["code"])
        mt.column_dimensions[L(FC + i)].width = 7
    mt.row_dimensions[1].height = 80
    for n, s in enumerate(students):
        r = 3 + n
        for c, v in enumerate([s["stt"], s["name"], s["sbd"], s["made"], s["total"]], start=1):
            cell = mt.cell(r, c, v if v != "" else None)
            cell.font = font()
            cell.border = BOX
        for i, it in enumerate(items):
            cell = mt.cell(r, FC + i, s["res"].get(it["code"]))
            cell.font = font()
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center")
            if cell.value == 0:
                cell.fill = RED_FILL
    for col, w in zip("ABCDE", [6, 18, 9, 8, 7]):
        mt.column_dimensions[col].width = w
    mt.freeze_panes = "F3"

    # ---------- Theo kiến thức ----------
    tk = wb.create_sheet("Theo kiến thức")
    tk["A1"] = "TỶ LỆ ĐẠT THEO TỪNG KIẾN THỨC CỦA MỖI HỌC SINH"
    tk["A1"].font = font(bold=True, size=13)
    tk["A2"] = f"Cần củng cố: dưới {weak:.0%}  |  Đã vững: từ {strong:.0%} trở lên"
    tk["A2"].font = font(italic=True, size=9)
    KC = 4
    c_weak, c_strong = KC + len(knowledges), KC + len(knowledges) + 1
    tk.cell(4, 1, "Số câu/ý của kiến thức →").font = font(italic=True, size=9)
    for c, t in enumerate(["STT", "Họ tên", "Điểm"], start=1):
        head(tk.cell(5, c), t)
    for j, k in enumerate(knowledges):
        head(tk.cell(5, KC + j), k)
        n = tk.cell(4, KC + j, len(items_of[k]))
        n.font = font(italic=True, size=9)
        n.alignment = Alignment(horizontal="center")
        tk.column_dimensions[L(KC + j)].width = 14
    head(tk.cell(5, c_weak), "Cần củng cố")
    head(tk.cell(5, c_strong), "Đã vững")
    tk.column_dimensions[L(c_weak)].width = 45
    tk.column_dimensions[L(c_strong)].width = 45
    tk.row_dimensions[5].height = 34
    for n, s in enumerate(students):
        r = 6 + n
        for c, v in enumerate([s["stt"], s["name"] or None, s["total"]], start=1):
            tk.cell(r, c, v)
        for j, k in enumerate(knowledges):
            if s["valid"]:
                p = s["pct"][k]
                cell = tk.cell(r, KC + j, p)
                cell.number_format = "0%"
                cell.fill = _fill_for(p, weak, strong)
                cell.alignment = Alignment(horizontal="center")
        if s["valid"]:
            w = [k for k in knowledges if s["pct"][k] < weak]
            v = [k for k in knowledges if s["pct"][k] >= strong]
            tk.cell(r, c_weak, "; ".join(w) if w else "Không có")
            tk.cell(r, c_strong, "; ".join(v) if v else "Không có")
            s["weak"], s["strong"] = w, v
        else:
            tk.cell(r, c_weak, "Không có bài / vắng")
            s["weak"], s["strong"] = [], []
        for c in range(1, c_strong + 1):
            tk.cell(r, c).font = font()
            tk.cell(r, c).border = BOX
            if c >= c_weak:
                tk.cell(r, c).alignment = Alignment(wrap_text=True, vertical="center")
    for col, w in zip("ABC", [6, 18, 8]):
        tk.column_dimensions[col].width = w
    tk.freeze_panes = "D6"

    parts = sorted(OrderedDict.fromkeys(it["part"] for it in items))
    part_items = {p: [it for it in items if it["part"] == p] for p in parts}

    # ---------- Nhận xét câu sai ----------
    nc = wb.create_sheet("Nhận xét câu sai")
    nc["A1"] = "NHẬN XÉT TỰ ĐỘNG CHO TỪNG CÂU / Ý LÀM SAI"
    nc["A1"].font = font(bold=True, size=13)
    nc["A2"] = ("Nhận xét của mỗi học sinh có dạng: Phần 1 sai: câu 1 (xem lại ...), câu 2 (xem lại ...); "
                "Phần 2 sai: câu 1a (xem lại ...); Phần 3 sai: câu 3 (xem lại ...)")
    nc["A3"] = ("Phần chữ trong ngoặc lấy từ Template 2 (nếu để trống thì dùng \"xem lại <kiến thức>\" theo Template 1). "
                "Câu sai: Phần 1 và Phần 3 khi điểm = 0; Phần 2 tính theo từng ý a, b, c, d (ý sai khi khác đáp án).")
    for a in ("A2", "A3"):
        nc[a].font = font(italic=True, size=9)
    for r, (lbl, val) in ((5, (LBL_TOT, msgs["tot"])), (6, (LBL_VANG, msgs["vang"]))):
        a = nc.cell(r, 1, lbl)
        a.font = font(bold=True)
        a.border = BOX
        nc.cell(r, 2, val)
        nc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        for c in range(2, 6):
            nc.cell(r, c).border = BOX
        nc.cell(r, 2).font = font()
        nc.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="center")
    for c, t in enumerate(["Mã mục", "Tên câu trong nhận xét", "Đáp án đúng", "Số HS sai", "% HS sai"], start=1):
        head(nc.cell(8, c), t)
    for i, it in enumerate(items):
        r = 9 + i
        sai = sum(1 for s in valid if s["res"][it["code"]] == 0)
        vals = [it["code"], it["ten"], it["key"], sai, sai / len(valid) if valid else None]
        for c, v in enumerate(vals, start=1):
            cell = nc.cell(r, c, v)
            cell.font = font()
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center")
        nc.cell(r, 5).number_format = "0%"
        if valid and sai / len(valid) >= 0.5:
            nc.cell(r, 5).fill = RED_FILL
    for col, w in zip("ABCDE", [22, 24, 13, 11, 11]):
        nc.column_dimensions[col].width = w
    nc.freeze_panes = "A9"

    # ---------- Nhận xét HS (theo mẫu nhanxethocsinh.xlsm) ----------
    nx = wb.create_sheet("Nhận xét HS")
    nx["A1"] = "NHẬN XÉT TỔNG HỢP CHO TỪNG HỌC SINH"
    nx["A1"].font = font(bold=True, size=13)
    nx["A2"] = "Số câu/ý sai tính từ sheet 'Ma trận'; nội dung nhận xét lấy từ sheet 'Nhận xét câu sai'."
    nx["A2"].font = font(italic=True, size=9)
    heads = ["STT", "Họ tên", "SBD", "Mã đề", "Điểm"]
    for p in parts:
        loai = "ý" if part_items[p][0]["kind"] == "key" else "câu"
        heads.append(f"Số {loai} sai Phần {p} (/{len(part_items[p])})")
    heads += ["Tổng số câu/ý sai", "Nhận xét tổng hợp"]
    for c, t in enumerate(heads, start=1):
        head(nx.cell(4, c), t)
    nx.row_dimensions[4].height = 45
    c_tong, c_nx = len(heads) - 1, len(heads)
    for n, s in enumerate(students):
        r = 5 + n
        if s["valid"]:
            wrong = [it for it in items if s["res"][it["code"]] == 0]
            counts = [sum(1 for it in part_items[p] if s["res"][it["code"]] == 0) for p in parts]
            text = nhan_xet_hs(wrong, cm, kn) if wrong else msgs["tot"]
            tong = len(wrong)
        else:
            counts, tong, text = [None] * len(parts), None, msgs["vang"]
        vals = [s["stt"], s["name"] or None, s["sbd"] or None, s["made"] or None, s["total"]] \
            + counts + [tong, text]
        for c, v in enumerate(vals, start=1):
            cell = nx.cell(r, c, v)
            cell.font = font()
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="top",
                                       horizontal="left" if c in (2, c_nx) else "center")
    for c in range(1, c_nx + 1):
        w = {1: 7, 2: 16, 3: 10, 4: 8, 5: 8}.get(c, 13)
        if c == c_tong:
            w = 12
        if c == c_nx:
            w = 80
        nx.column_dimensions[L(c)].width = w
    nx.freeze_panes = "C5"

    # ---------- Cả lớp ----------
    cl = wb.create_sheet("Cả lớp")
    cl["A1"] = "THỐNG KÊ CẢ LỚP THEO KIẾN THỨC (để biết cần dạy lại phần nào)"
    cl["A1"].font = font(bold=True, size=13)
    for c, t in enumerate(["Kiến thức", "Số câu/ý", "Số HS có bài", "Tỷ lệ đạt TB cả lớp",
                           "Số HS dưới ngưỡng", "% HS dưới ngưỡng"], start=1):
        head(cl.cell(3, c), t)
    cl.row_dimensions[3].height = 32
    for j, k in enumerate(knowledges):
        r = 4 + j
        ps = [s["pct"][k] for s in valid]
        avg = sum(ps) / len(ps) if ps else None
        below = sum(1 for p in ps if p < weak)
        vals = [k, len(items_of[k]), len(ps), avg, below, below / len(ps) if ps else None]
        for c, v in enumerate(vals, start=1):
            cell = cl.cell(r, c, v)
            cell.font = font()
            cell.border = BOX
            cell.alignment = Alignment(horizontal="center" if c > 1 else "left")
        cl.cell(r, 4).number_format = "0%"
        cl.cell(r, 6).number_format = "0%"
        if avg is not None:
            cl.cell(r, 4).fill = _fill_for(avg, weak, strong)
    cl.column_dimensions["A"].width = 34
    for c in "BCDEF":
        cl.column_dimensions[c].width = 16
    note = f"Học sinh không có bài/vắng được loại khỏi thống kê. Ngưỡng cần củng cố: dưới {weak:.0%}."
    cl.cell(5 + len(knowledges), 1, note).font = font(italic=True, size=9)

    # ---------- Thống kê câu ----------
    tc = wb.create_sheet("Thống kê câu")
    tc["A1"] = "THỐNG KÊ TỪNG CÂU/Ý (ánh xạ kiến thức, nhận xét và tỷ lệ làm đúng)"
    tc["A1"].font = font(bold=True, size=13)
    for c, t in enumerate(["Câu", "Phần", "Đáp án", "Kiến thức", "Nhận xét khi sai",
                           "Số HS đúng", "Số HS sai", "% đúng"], start=1):
        head(tc.cell(3, c), t)
    for i, it in enumerate(items):
        r = 4 + i
        dung = sum(s["res"][it["code"]] for s in valid)
        tong = len(valid)
        vals = [it["code"], f"Phần {it['part']}", it["key"], kn.get(it["code"], "(chưa gán)"),
                cm.get(it["code"], ""), dung, tong - dung, dung / tong if tong else None]
        for c, v in enumerate(vals, start=1):
            cell = tc.cell(r, c, v)
            cell.font = font()
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="center",
                                       horizontal="left" if c in (4, 5) else "center")
        tc.cell(r, 8).number_format = "0%"
        if tong and dung / tong < 0.5:
            tc.cell(r, 8).fill = RED_FILL
    for col, w in zip("ABCDEFGH", [10, 9, 10, 28, 60, 11, 11, 9]):
        tc.column_dimensions[col].width = w
    tc.freeze_panes = "A4"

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


def chay_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    base_dir = _app_dir()
    unt_default = _find_local_file(base_dir, "bangdiem.xlsx", "BangDiem.xlsx",
                                   os.path.join("BangDiem", "bangdiem.xlsx"))
    tpl_default = _find_local_file(base_dir, "Template.xlsx", "template.xlsx")
    out_default = (os.path.splitext(unt_default)[0] + "_Phan_tich_kien_thuc.xlsx") if unt_default else ""

    root = tk.Tk()
    root.title("Phân tích kiến thức từ bảng điểm UnT")
    v_unt = tk.StringVar(value=unt_default)
    v_tpl = tk.StringVar(value=tpl_default)
    v_out = tk.StringVar(value=out_default)
    v_weak, v_strong = tk.StringVar(value="50"), tk.StringVar(value="80")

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

    rows = [("File UnT (bảng điểm chi tiết):", v_unt, lambda: chon_mo(v_unt, "Chọn file UnT")),
            ("File Template (kiến thức + nhận xét):", v_tpl, lambda: chon_mo(v_tpl, "Chọn file Template")),
            ("Nơi lưu file kết quả:", v_out, lambda: chon_luu(v_out, "Lưu file kết quả"))]
    for i, (text, var, cmd) in enumerate(rows):
        tk.Label(root, text=text, anchor="w").grid(row=i, column=0, sticky="w", padx=8, pady=4)
        tk.Entry(root, textvariable=var, width=60).grid(row=i, column=1, padx=4)
        tk.Button(root, text="Chọn...", command=cmd).grid(row=i, column=2, padx=8)

    tk.Label(root, text="Ngưỡng cần củng cố (dưới, %):").grid(row=3, column=0, sticky="w", padx=8)
    tk.Entry(root, textvariable=v_weak, width=8).grid(row=3, column=1, sticky="w", padx=4)
    tk.Label(root, text="Ngưỡng đã vững (từ, %):").grid(row=4, column=0, sticky="w", padx=8)
    tk.Entry(root, textvariable=v_strong, width=8).grid(row=4, column=1, sticky="w", padx=4)

    def tao_mau():
        if not v_unt.get():
            return messagebox.showwarning("Thiếu file", "Hãy chọn file UnT trước.")
        p = filedialog.asksaveasfilename(title="Lưu Template trống", initialdir=base_dir,
                                         defaultextension=".xlsx",
                                         initialfile="Template_kien_thuc_nhan_xet.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            tao_template(v_unt.get(), p)
            v_tpl.set(p)
            messagebox.showinfo("Xong", "Đã tạo Template trống.\nHãy mở ra, điền kiến thức và nhận xét, "
                                        "lưu lại rồi bấm 'Tạo file phân tích'.")
        except Exception as e:
            messagebox.showerror("Lỗi", str(e))

    def chay():
        if not (v_unt.get() and v_tpl.get() and v_out.get()):
            return messagebox.showwarning("Thiếu thông tin", "Hãy chọn đủ 3 file ở trên.")
        try:
            out, warns = phan_tich(v_unt.get(), v_tpl.get(), v_out.get(),
                                   weak=float(v_weak.get()) / 100, strong=float(v_strong.get()) / 100)
            msg = f"Đã tạo: {out}"
            if warns:
                msg += "\n\nLưu ý:\n- " + "\n- ".join(warns)
            messagebox.showinfo("Hoàn tất", msg)
        except PermissionError:
            messagebox.showerror("Lỗi", "Không ghi được file kết quả. Hãy đóng file Excel đang mở rồi thử lại.")
        except Exception as e:
            messagebox.showerror("Lỗi", str(e))

    bar = tk.Frame(root)
    bar.grid(row=5, column=0, columnspan=3, pady=12)
    tk.Button(bar, text="Tạo Template trống từ file UnT", command=tao_mau).pack(side="left", padx=8)
    tk.Button(bar, text="Tạo file phân tích", command=chay,
              bg="#1F4E78", fg="white").pack(side="left", padx=8)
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
