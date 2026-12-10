# -*- coding: utf-8 -*-
"""
Soát một bảng đo bóc ĐÃ CÓ theo mẫu KLQT (của người dùng, của nhà thầu, của người khác).
CHỈ ĐỌC file nguồn — không sửa, không lưu đè.

    python -I soat_klqt.py <file.xlsx> [ten_sheet] [bao_cao.xlsx]

Mặc định tìm sheet có ô "Nội dung công việc". Có bao_cao.xlsx thì ghi kết quả ra file đó.
"""
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Font

MA_RE = re.compile(r"(?<![\w'])(?:[A-ZĐ]{1,3}-?\d{1,3}[A-Z]?)(?![\w'])")
MM_RE = re.compile(r"(\d{2,5})\s*mm", re.I)
PHI_RE = re.compile(r"(?:phi|Φ|ф|ø|Ø)\s*(\d{1,2})", re.I)
STD_I = [r"^=\+?PRODUCT\(F(\d+):H\1\)(/100|/1000)?$", r"^=\+?F(\d+)\*G\1$", r"^=\+?\(F(\d+)\+G\1\)\*2\*H\1(/100)?$",
         r"^=\+?PRODUCT\(F(\d+):H\1\)/100$", r"^=\+?\(?3\.14\*F(\d+)\^2\)?/4$"]
STD_J = [r"^=\+?I(\d+)\*E\1$", r"^=\+?E(\d+)\*I\1$", r"^=\+?SUBTOTAL\(9,J\d+:J\d+\)$"]


def tim_sheet(wb, ten):
    if ten:
        return wb[ten]
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=20):
            for c in row:
                if isinstance(c.value, str) and "Nội dung công việc" in c.value:
                    return ws
    raise SystemExit("Không tìm thấy sheet có cột «Nội dung công việc»")


def main(path, ten_sheet=None, out=None):
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=False)
    ws = tim_sheet(wbf, ten_sheet)
    wv = wbv[ws.title]
    hdr = next(r for r in range(1, 25) if any(isinstance(ws.cell(r, c).value, str) and "Nội dung công việc" in ws.cell(r, c).value
                                              for c in range(1, 12)))
    start = hdr + 2
    parents, cur = [], None
    for r in range(start, ws.max_row + 1):
        a, c, j = ws.cell(r, 1).value, ws.cell(r, 3).value, ws.cell(r, 10).value
        is_parent = isinstance(a, (int, float)) and isinstance(c, str) and c.strip()
        if is_parent:
            cur = dict(row=r, stt=a, ten=" ".join(c.split()), kh=ws.cell(r, 2).value, jf=j, jv=wv.cell(r, 10).value, con=[])
            parents.append(cur)
        elif cur is not None and any(ws.cell(r, k).value not in (None, "", " ") for k in range(2, 11)):
            cur["con"].append(r)
    loi = []   # (mức, nhóm, dòng, chi tiết)

    def add(muc, nhom, row, chi):
        loi.append((muc, nhom, row, chi))

    bang_khong = []
    for p in parents:
        ten = p["ten"].lower()
        # 1. công tác = 0
        if isinstance(p["jv"], (int, float)) and abs(p["jv"]) < 1e-9:
            bang_khong.append(f"{p['stt']} (dòng {p['row']})")
        # 2. phạm vi SUBTOTAL đúng dòng con
        m = re.match(r"^=\+?SUBTOTAL\(9,J(\d+):J(\d+)\)$", str(p["jf"] or "").replace(" ", ""))
        if m and p["con"]:
            a, b = int(m.group(1)), int(m.group(2))
            co_so = [r for r in p["con"] if isinstance(wv.cell(r, 10).value, (int, float)) and wv.cell(r, 10).value != 0]
            ngoai = [r for r in co_so if r < a or r > b]
            if ngoai:
                add("LỖI", "SUBTOTAL không bao hết dòng con", p["row"], f"Mục {p['stt']}: dòng {ngoai} nằm ngoài J{a}:J{b}")
            if b >= (parents[parents.index(p) + 1]["row"] if p is not parents[-1] else 10 ** 9):
                add("LỖI", "SUBTOTAL lấn sang công tác sau", p["row"], f"Mục {p['stt']}: J{a}:J{b}")
        kh_chain = p["kh"]
        co_kh = bool(p["kh"])
        thieu_kh = 0
        for r in p["con"]:
            b = ws.cell(r, 2).value
            if b not in (None, "", " "):
                kh_chain = b; co_kh = True
            lbl = " ".join(str(ws.cell(r, 3).value or "").split())
            jv = wv.cell(r, 10).value
            co_so = isinstance(jv, (int, float)) and jv != 0
            if co_so and not kh_chain:
                thieu_kh += 1
            # 3. gộp mã
            ma = set(MA_RE.findall(lbl))
            if len(ma) >= 2:
                add("XEM", "Một dòng chứa nhiều mã cấu kiện", r, f"{lbl[:50]} → {sorted(ma)}")
            # 4. mm trong tên dòng
            dims = [wv.cell(r, k).value for k in (6, 7, 8)]
            dims = [x for x in dims if isinstance(x, (int, float))]
            for mm in MM_RE.findall(lbl):
                v = float(mm) / 1000
                if dims and not any(abs(x - v) < 1e-6 for x in dims):
                    add("LỖI", "Kích thước trong tên dòng ≠ ô số", r, f"«{lbl[:50]}» ghi {mm} mm, ô số {dims}")
            # 5. thép sai nhóm
            for d in PHI_RE.findall(lbl):
                d = int(d)
                if re.search(r"(<=|≤)\s*18\s*mm", ten) and d > 18:
                    add("LỖI", "Thép sai nhóm đường kính", r, f"Φ{d} nằm trong mục «≤18mm» (mục {p['stt']})")
                if re.search(r"(<=|≤)\s*10\s*mm", ten) and d > 10:
                    add("LỖI", "Thép sai nhóm đường kính", r, f"Φ{d} nằm trong mục «≤10mm» (mục {p['stt']})")
            # 6. phân loại cấu kiện lệch tên công tác
            if "xà dầm" in ten or "dầm, giằng" in ten:
                for kw in ("cột", "sàn", "văng", "thang"):
                    if re.search(rf"\b{kw}\b", lbl.lower()) and "dầm" not in lbl.lower().split(kw)[0][-6:]:
                        add("XEM", "Cấu kiện khác loại nằm trong mục dầm", r, f"«{lbl[:40]}» trong mục {p['stt']} ({p['ten'][:40]})")
                        break
            elif re.search(r"\bcột\b", ten) and re.search(r"\b(dầm|sàn)\b", lbl.lower()):
                add("XEM", "Cấu kiện khác loại nằm trong mục cột", r, f"«{lbl[:40]}» trong mục {p['stt']}")
            # 7. công thức lạ / số cứng
            for k in (6, 7, 8, 9):
                f = ws.cell(r, k).value
                if isinstance(f, str) and "3.14" in f:
                    add("XEM", "Dùng 3,14 thay PI()", r, f"{ws.cell(r, k).coordinate}: {f}")
            fi = str(ws.cell(r, 9).value or "").replace(" ", "")
            if fi.startswith("=") and not any(re.match(p_, fi) and (not re.match(p_, fi).groups() or re.match(p_, fi).group(1) == str(r))
                                              for p_ in STD_I):
                add("XEM", "Công thức cột I khác mẫu — đọc lại ý đồ", r, f"I{r}: {fi}  = {wv.cell(r, 9).value}")
            fj = str(ws.cell(r, 10).value or "").replace(" ", "")
            if co_so and not fj.startswith("="):
                add("LỖI", "Ô khối lượng toàn bộ nhập số cứng", r, f"J{r} = {fj}")
            elif fj.startswith("=") and not any(re.match(p_, fj) for p_ in STD_J):
                add("XEM", "Công thức cột J khác mẫu", r, f"J{r}: {fj}")
        if thieu_kh:
            add("LỖI" if not co_kh else "XEM", "Dòng có số không truy được ký hiệu bản vẽ", p["row"],
                f"Mục {p['stt']} ({p['ten'][:40]}): {thieu_kh} dòng" + (" — cả mục không có ký hiệu nào" if not co_kh else ""))
    if bang_khong:
        add("XEM", "Công tác có khối lượng = 0 — xác nhận không thi công", 0, f"{len(bang_khong)} mục: " + ", ".join(bang_khong))
    # 8. ghi chú ngoài vùng bảng (cột L trở đi)
    for r in range(start, ws.max_row + 1):
        for k in range(12, min(ws.max_column, 20) + 1):
            v = ws.cell(r, k).value
            if isinstance(v, str) and len(v.strip()) > 3 and not v.startswith("="):
                add("XEM", "Ghi chú ngoài vùng bảng", r, f"{ws.cell(r, k).coordinate}: {v.strip()[:80]}")

    loi.sort(key=lambda x: ({"LỖI": 0, "XEM": 1}[x[0]], x[1], x[2]))
    print(f"File: {path} | sheet: {ws.title} | {len(parents)} công tác")
    print(f"Kết quả: {sum(1 for x in loi if x[0] == 'LỖI')} LỖI, {sum(1 for x in loi if x[0] == 'XEM')} XEM")
    for m, n, r, c in loi:
        print(f"[{m}] {n} | dòng {r} | {c}")
    if out:
        wb = openpyxl.Workbook(); o = wb.active; o.title = "Ket qua soat"
        o.append([f"Soát {path} — sheet {ws.title}"]); o.append([])
        o.append(["Mức", "Nhóm lỗi", "Dòng", "Chi tiết", "Xử lý / ghi chú của người duyệt"])
        for x in loi:
            o.append(list(x))
        for col, w in zip("ABCDE", [7, 40, 8, 90, 40]):
            o.column_dimensions[col].width = w
        for row in o.iter_rows():
            for c in row:
                c.font = Font(name="Times New Roman", size=11, bold=(c.row == 3)); c.alignment = Alignment(wrap_text=True, vertical="top")
        wb.save(out); print("Đã ghi báo cáo:", out)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Cách dùng: python -I soat_klqt.py <file.xlsx> [ten_sheet] [bao_cao.xlsx]")
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 and sys.argv[2] else None, sys.argv[3] if len(sys.argv) > 3 else None)
