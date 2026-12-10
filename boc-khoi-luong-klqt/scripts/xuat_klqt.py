# -*- coding: utf-8 -*-
"""
Xuất bảng đo bóc khối lượng theo MẪU KLQT (BẢNG TÍNH TOÁN, ĐO BÓC KHỐI LƯỢNG).

    python -I xuat_klqt.py <du_lieu.json> <ket_qua.xlsx>

Đầu vào: file JSON (xem SKILL.md mục 5 và assets/vi-du-cong-trinh-mau.json).
Đầu ra : workbook 3 sheet
    KLQT      — bảng diễn giải đúng mẫu: dòng mẹ SUBTOTAL, dòng con I = PRODUCT(F:H), J = I*E
    THKL      — tổng hợp khối lượng, so với hợp đồng
    KIEM TRA  — kết quả soát tự động lúc xuất file
Chỉ dùng thư viện chuẩn + openpyxl. Không gửi gì ra ngoài, không đọc file nào khác.
"""
import ast
import json
import math
import operator
import re
import sys
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

TNR = "Times New Roman"
NF_KL = '_(* #,##0.000_);_(* \\(#,##0.000\\);_(* "-"??_);_(@_)'
NF_KT = "0.000"
TH, HA = Side(style="thin"), Side(style="hair")
B_CELL = Border(left=TH, right=TH, top=HA, bottom=HA)
B_HEAD = Border(left=TH, right=TH, top=TH, bottom=HA)
F_N = PatternFill("solid", fgColor="FCE4D6")   # dòng mức N
F_T = PatternFill("solid", fgColor="FFF2CC")   # dòng mức T
HE_SO_TXT = {1: "", 0.01: "/100", 0.001: "/1000", 100: "*100", 1000: "*1000"}

# ----------------------------------------------------------------- tính số an toàn (chỉ + - * / ^ ngoặc PI())
_OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv,
        ast.Pow: operator.pow, ast.USub: operator.neg, ast.UAdd: operator.pos}


def _ev(node):
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return node.value
    if isinstance(node, ast.BinOp) and type(node.op) in _OPS:
        return _OPS[type(node.op)](_ev(node.left), _ev(node.right))
    if isinstance(node, ast.UnaryOp) and type(node.op) in _OPS:
        return _OPS[type(node.op)](_ev(node.operand))
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "PI" and not node.args:
        return math.pi
    raise ValueError("không tính được")


def so(v):
    """Giá trị số của một ô nhập: số, hoặc chuỗi '=3.9-0.35'. Trả None nếu trống / không tính được."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s.startswith("="):
        s = s[1:].lstrip("+")
    s = s.replace("^", "**").replace("PI()", "PI()")
    try:
        return float(_ev(ast.parse(s, mode="eval").body))
    except Exception:
        return None


# ----------------------------------------------------------------- công thức cột I theo kiểu dòng
def cong_thuc_I(kieu, r, he_so, custom=None):
    hs = HE_SO_TXT.get(he_so, f"*{he_so}")
    if kieu == "tich":
        return f"=+PRODUCT(F{r}:H{r}){hs}"
    if kieu == "chu_vi":          # ván khuôn cột / móng: 2(a+b) × cao
        return f"=+(F{r}+G{r})*2*H{r}{hs}"
    if kieu == "hinh_thang":      # (đáy lớn + đáy nhỏ)/2 × cao
        return f"=+(F{r}+G{r})/2*H{r}{hs}"
    if kieu == "tam_giac":
        return f"=+F{r}*G{r}/2{hs}"
    if kieu == "tron":            # F = đường kính; H = chiều cao (bỏ trống = diện tích)
        return f"=+PI()*F{r}^2/4*IF(H{r}=\"\",1,H{r}){hs}"
    if kieu == "thep_thanh":      # F = Φ (mm), G = dài 1 thanh (m) → kg 1 thanh
        return f"=+PI()/4*F{r}^2*7850/1000000*G{r}{hs}"
    if kieu == "kg":              # F = khối lượng kg (lấy từ bảng thống kê)
        return f"=+F{r}{hs}"
    if kieu == "cong_thuc":
        return custom.replace("{r}", str(r))
    raise ValueError(f"Kiểu dòng không hỗ trợ: {kieu}")


def gia_tri_I(kieu, F, G, H, he_so):
    try:
        if kieu == "tich":
            v = 1.0
            for x in (F, G, H):
                if x is not None:
                    v *= x
            if F is None and G is None and H is None:
                v = 0.0
        elif kieu == "chu_vi":
            v = (F + G) * 2 * H
        elif kieu == "hinh_thang":
            v = (F + G) / 2 * H
        elif kieu == "tam_giac":
            v = F * G / 2
        elif kieu == "tron":
            v = math.pi * F ** 2 / 4 * (H if H is not None else 1)
        elif kieu == "thep_thanh":
            v = math.pi / 4 * F ** 2 * 7850 / 1e6 * G
        elif kieu == "kg":
            v = F
        else:
            return None
        return v * he_so
    except TypeError:
        return None


# ----------------------------------------------------------------- ghi file
def font(b=False, i=False, sz=12):
    return Font(name=TNR, size=sz, bold=b, italic=i)


def ke(ws, r, b=False):
    for c in range(1, 12):
        cell = ws.cell(r, c)
        cell.border = B_CELL
        if c == 3:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif c in (6, 7, 8):
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif c == 11:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = font(b=b, sz=10 if c == 11 else 12, i=(c == 11))
        cell.number_format = NF_KT if c in (6, 7, 8) else (NF_KL if c in (9, 10) else "General")
    for c in (12, 13):
        ws.cell(r, c).font = font(sz=10, i=True)
        ws.cell(r, c).alignment = Alignment(vertical="center", wrap_text=(c == 13))


def main(src, out):
    d = json.load(open(src, encoding="utf-8"))
    tt = d.get("thong_tin", {})
    wb = Workbook()
    ws = wb.active
    ws.title = "KLQT"
    for col, w in zip("ABCDEFGHIJKLM", [5, 9, 40, 7, 8, 9.5, 9.5, 9.5, 11, 12.5, 22, 6, 45]):
        ws.column_dimensions[col].width = w

    # ---- phần đầu (giống mẫu KLQT)
    ws.merge_cells("A1:C2"); ws.merge_cells("D1:H2"); ws.merge_cells("I1:K2")
    ws["A1"] = "Chủ đầu tư:\n" + tt.get("chu_dau_tu", "")
    ws["D1"] = "DỰ ÁN: " + tt.get("du_an", "") + ("\nGÓI THẦU: " + tt["goi_thau"] if tt.get("goi_thau") else "")
    ws["I1"] = "NHÀ THẦU THI CÔNG\n" + tt.get("nha_thau", "")
    for a in ("A1", "D1", "I1"):
        ws[a].font = font(b=True); ws[a].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in (1, 2):
        for c in range(1, 12):
            ws.cell(r, c).border = Border(left=TH, right=TH, top=TH, bottom=TH)
    ws.row_dimensions[1].height = 24; ws.row_dimensions[2].height = 24
    ws.merge_cells("A3:K3")
    ws["A3"] = tt.get("tieu_de", "BẢNG TÍNH TOÁN, ĐO BÓC KHỐI LƯỢNG")
    ws["A3"].font = font(b=True, sz=14); ws["A3"].alignment = Alignment(horizontal="center")
    ws["B6"] = "Gói thầu: " + tt.get("goi_thau", ""); ws["B6"].font = font(b=True)
    ws["H6"] = "Giai đoạn: " + tt.get("giai_doan", "…………"); ws["H6"].font = font(b=True, sz=11)
    ws["B7"] = "Hợp đồng số: " + tt.get("hop_dong", ""); ws["B7"].font = font()
    ws["H7"] = "Ngày phát hành: " + tt.get("ngay", "…………"); ws["H7"].font = font(b=True, sz=11)
    ws["B8"] = "Nhà thầu: " + tt.get("nha_thau", ""); ws["B8"].font = font()
    heads = {"A": "TT", "B": "Ký hiệu bản vẽ", "C": "Nội dung công việc", "D": "Đơn vị", "E": "Số bộ phận giống nhau",
             "I": "Khối lượng một bộ phận", "J": "Khối lượng toàn bộ", "K": "Ghi chú"}
    for col, h in heads.items():
        ws.merge_cells(f"{col}9:{col}10"); ws[f"{col}9"] = h
    ws.merge_cells("F9:H9"); ws["F9"] = "Kích thước (m)"
    ws["F10"], ws["G10"], ws["H10"] = "Dài", "Rộng", "Cao"
    ws["L9"], ws["M9"] = "Mức", "Nguồn chi tiết (sổ nội bộ — ngoài vùng in)"
    for r in (9, 10):
        for c in range(1, 14):
            cell = ws.cell(r, c)
            cell.font = font(b=True, sz=12 if c <= 11 else 10)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(left=TH, right=TH, top=TH, bottom=TH)
    ws.row_dimensions[10].height = 40
    r = 11
    if tt.get("hop_dong"):
        ws.merge_cells("C11:D11"); ws["C11"] = "Theo HĐKT số " + tt["hop_dong"]
        ke(ws, 11, b=True); r = 12

    # ---- thân bảng
    ct_list = d["cong_tac"]
    id_row, vals, notes = {}, {}, []
    pending_links = []
    for k, ct in enumerate(ct_list, 1):
        ct.setdefault("id", f"ct{k}")
        he_so = ct.get("he_so", 1)
        pr = r
        id_row[ct["id"]] = pr
        ws.cell(pr, 1, k); ws.cell(pr, 2, ct.get("ky_hieu")); ws.cell(pr, 3, ct["ten"]); ws.cell(pr, 4, ct["don_vi"])
        ke(ws, pr, b=True)
        ws.row_dimensions[pr].height = 31.2 if len(ct["ten"]) > 45 else 16.8
        if ct.get("ghi_chu"):
            ws.cell(pr, 11, ct["ghi_chu"])
        dongs = ct.get("dong", [])
        if ct.get("lay_tu"):                      # công tác lấy khối lượng từ công tác khác (vd tưới hồ dầu = trát)
            ws.cell(pr, 5, 1)
            pending_links.append((pr, ct["lay_tu"], ct.get("he_so_lay", 1)))
            ws.cell(pr, 9, f"=+PRODUCT(F{pr}:H{pr})"); ws.cell(pr, 10, f"=+I{pr}*E{pr}")
            vals[ct["id"]] = None
            r += 1
            continue
        if not dongs:
            ws.cell(pr, 10, 0); ws.cell(pr, 11, ct.get("ghi_chu") or "Không phát sinh")
            vals[ct["id"]] = 0.0
            r += 1
            continue
        r += 1
        first = r
        tong, ky_hieu_hien = 0.0, ct.get("ky_hieu")
        for dg in dongs:
            if dg.get("loai") == "nhom":          # dòng tiêu đề nhóm: Tầng 1, Khu mở rộng…
                ws.cell(r, 2, dg.get("ky_hieu")); ws.cell(r, 3, dg["noi_dung"])
                ke(ws, r); ws.cell(r, 3).font = Font(name=TNR, size=12, italic=True, underline="single")
                if dg.get("ky_hieu"):
                    ky_hieu_hien = dg["ky_hieu"]
                r += 1
                continue
            kieu = dg.get("kieu", "tich")
            ws.cell(r, 2, dg.get("ky_hieu")); ws.cell(r, 3, dg.get("noi_dung")); ws.cell(r, 4, ct["don_vi"])
            ws.cell(r, 5, dg.get("sl", 1))
            for c, key in ((6, "dai"), (7, "rong"), (8, "cao")):
                v = dg.get(key)
                if v is not None and v != "":
                    ws.cell(r, c, v)
            ws.cell(r, 9, cong_thuc_I(kieu, r, he_so, dg.get("cong_thuc")))
            muc = (dg.get("muc") or "").upper()
            ws.cell(r, 10, f"=IF(L{r}=\"N\",0,I{r}*E{r})" if muc == "N" else f"=+I{r}*E{r}")
            ws.cell(r, 11, dg.get("ghi_chu")); ws.cell(r, 12, muc or None); ws.cell(r, 13, dg.get("nguon"))
            ke(ws, r)
            if muc == "N":
                for c in range(1, 12): ws.cell(r, c).fill = F_N
                ws.cell(r, 11, (dg.get("ghi_chu") or "") + " [CHƯA ĐỦ CƠ SỞ — không cộng]")
            elif muc == "T":
                for c in range(1, 12): ws.cell(r, c).fill = F_T
            if dg.get("ky_hieu"):
                ky_hieu_hien = dg["ky_hieu"]
            F, G, H = so(dg.get("dai")), so(dg.get("rong")), so(dg.get("cao"))
            E = so(dg.get("sl", 1))
            Iv = gia_tri_I(kieu, F, G, H, he_so) if kieu != "cong_thuc" else None
            Jv = None if (Iv is None or E is None) else (0.0 if muc == "N" else Iv * E)
            if Jv is not None and tong is not None:
                tong += Jv
            else:
                tong = None
            notes.append(dict(ct=ct, row=r, dg=dg, kieu=kieu, F=F, E=E, Iv=Iv, muc=muc, kh=ky_hieu_hien))
            r += 1
        last = r - 1
        ws.cell(pr, 10, f"=+SUBTOTAL(9,J{first}:J{last})")
        vals[ct["id"]] = tong
    for pr, src_id, hs in pending_links:
        if src_id not in id_row:
            raise SystemExit(f"Công tác lay_tu = '{src_id}' không tồn tại")
        ws.cell(pr, 6, f"=+J{id_row[src_id]}" + ("" if hs == 1 else f"*{hs}"))
    for ct in ct_list:
        if ct.get("lay_tu"):
            v = vals.get(ct["lay_tu"])
            vals[ct["id"]] = None if v is None else v * ct.get("he_so_lay", 1)
    end_tbl = r - 1
    # chữ ký
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=11)
    ws.cell(r, 1, tt.get("ky_trai", "ĐẠI DIỆN CHỦ ĐẦU TƯ")); ws.cell(r, 6, tt.get("ky_phai", "ĐẠI DIỆN NHÀ THẦU"))
    for c in (1, 6):
        ws.cell(r, c).font = font(b=True); ws.cell(r, c).alignment = Alignment(horizontal="center")
    ws.print_area = f"A1:K{r + 5}"
    ws.print_title_rows = "9:10"
    ws.page_setup.orientation = "portrait"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.freeze_panes = "D11"

    # ---- THKL
    th = wb.create_sheet("THKL")
    for col, w in zip("ABCDEFGH", [5, 55, 9, 13, 14, 11, 30, 14]):
        th.column_dimensions[col].width = w
    th.merge_cells("A1:G1"); th["A1"] = "BẢNG TỔNG HỢP KHỐI LƯỢNG"; th["A1"].font = font(b=True, sz=14)
    th["A1"].alignment = Alignment(horizontal="center")
    hd = ["TT", "Tên công việc", "Đơn vị", "Khối lượng theo hợp đồng", "Khối lượng đo bóc", "Tỷ lệ so với HĐ", "Cảnh báo", "Mã định mức"]
    for i, h in enumerate(hd, 1):
        c = th.cell(3, i, h); c.font = font(b=True); c.border = Border(left=TH, right=TH, top=TH, bottom=TH)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    th.row_dimensions[3].height = 45
    for k, ct in enumerate(ct_list, 1):
        rr = 3 + k
        row_vals = [k, ct["ten"], ct["don_vi"], ct.get("kl_hop_dong"), f"=+KLQT!J{id_row[ct['id']]}",
                    f"=IF(OR(D{rr}=\"\",N(D{rr})=0),\"\",E{rr}/D{rr})",
                    f"=IF(D{rr}=\"\",\"\",IF(AND(N(D{rr})>0,N(E{rr})=0),\"HĐ có, đo bóc = 0 — xác nhận\","
                    f"IF(OR(F{rr}<0.9,F{rr}>1.1),\"Lệch >10% — giải trình\",\"\")))", ct.get("ma_dm")]
        for i, v in enumerate(row_vals, 1):
            c = th.cell(rr, i, v); c.font = font(); c.border = B_CELL
            c.alignment = Alignment(vertical="center", wrap_text=(i in (2, 7)), horizontal="left" if i in (2, 7) else "center")
        th.cell(rr, 4).number_format = NF_KL; th.cell(rr, 5).number_format = NF_KL; th.cell(rr, 6).number_format = "0.0%"
        th.cell(rr, 7).font = Font(name=TNR, size=11, bold=True, color="C00000")
    th.freeze_panes = "C4"

    # ---- KIỂM TRA (tính lúc xuất)
    kq = kiem_tra(ct_list, notes, vals)
    kt = wb.create_sheet("KIEM TRA")
    for col, w in zip("ABCDE", [5, 46, 10, 70, 12]):
        kt.column_dimensions[col].width = w
    kt["A1"] = "KẾT QUẢ SOÁT TỰ ĐỘNG LÚC XUẤT FILE"; kt["A1"].font = font(b=True, sz=14)
    kt["A2"] = ("Sửa số trong Excel sau khi xuất thì bảng này KHÔNG tự cập nhật — chạy lại chương trình hoặc soat_klqt.py. "
                "Mục LỖI phải xử lý trước khi giao; mục XEM phải đọc và ghi lý do.")
    kt["A2"].font = font(i=True, sz=10)
    for i, h in enumerate(["STT", "Phép kiểm", "Kết quả", "Chi tiết", "Số lượng"], 1):
        c = kt.cell(4, i, h); c.font = font(b=True); c.border = Border(left=TH, right=TH, top=TH, bottom=TH)
        c.alignment = Alignment(horizontal="center")
    for k, (ten, ket, chi, sl) in enumerate(kq, 1):
        rr = 4 + k
        for i, v in enumerate([k, ten, ket, chi, sl], 1):
            c = kt.cell(rr, i, v); c.font = font(sz=11); c.border = B_CELL
            c.alignment = Alignment(vertical="top", wrap_text=True, horizontal="center" if i in (1, 3, 5) else "left")
        col = {"ĐẠT": "00B050", "XEM": "C65911", "LỖI": "C00000"}.get(ket, "000000")
        kt.cell(rr, 3).font = Font(name=TNR, size=11, bold=True, color=col)
    wb.save(out)
    n_loi = sum(1 for x in kq if x[1] == "LỖI"); n_xem = sum(1 for x in kq if x[1] == "XEM")
    print(f"Đã ghi: {out}")
    print(f"Công tác: {len(ct_list)} | dòng diễn giải: {len(notes)} | dòng cuối bảng: {end_tbl}")
    print(f"Kiểm tra: {n_loi} LỖI, {n_xem} XEM, {len(kq) - n_loi - n_xem} ĐẠT")
    for ten, ket, chi, sl in kq:
        if ket != "ĐẠT":
            print(f"  [{ket}] {ten}: {chi}")


# ----------------------------------------------------------------- các phép kiểm
MA_RE = re.compile(r"(?<![\w'])(?:[A-ZĐ]{1,3}-?\d{1,3}[A-Z]?)(?![\w'])")
MM_RE = re.compile(r"(\d{2,5})\s*mm", re.I)


def kiem_tra(ct_list, notes, vals):
    kq = []

    def add(ten, loi_list, muc_loi="LỖI"):
        if loi_list:
            kq.append((ten, muc_loi, "; ".join(loi_list[:15]) + (" …" if len(loi_list) > 15 else ""), len(loi_list)))
        else:
            kq.append((ten, "ĐẠT", "", 0))

    # 1. nguồn bản vẽ
    add("Dòng có số nhưng không truy được ký hiệu bản vẽ (kể cả kế thừa từ dòng trên)",
        [f"KLQT dòng {n['row']} ({n['ct']['ten'][:30]})" for n in notes if not n["kh"]])
    # 2. mức tin cậy
    add("Dòng chưa ghi mức C/S/T/N", [f"dòng {n['row']}" for n in notes if n["muc"] not in ("C", "S", "T", "N")])
    add("Dòng mức N (không cộng vào tổng) — phải hỏi lại", [f"dòng {n['row']}: {n['dg'].get('noi_dung')}" for n in notes if n["muc"] == "N"], "XEM")
    add("Dòng mức T (tạm tính) — báo người duyệt", [f"dòng {n['row']}" for n in notes if n["muc"] == "T"], "XEM")
    # 3. gộp nhiều mã cấu kiện trong một dòng
    gop = []
    for n in notes:
        ma = set(MA_RE.findall(n["dg"].get("noi_dung") or ""))
        if len(ma) >= 2:
            gop.append(f"dòng {n['row']}: {', '.join(sorted(ma))}")
    add("Một dòng chứa từ 2 mã cấu kiện trở lên (gộp mã → mất khả năng kiểm)", gop, "XEM")
    # 4. kích thước ghi trong tên dòng phải khớp ô số
    lech = []
    for n in notes:
        txt = n["dg"].get("noi_dung") or ""
        dims = [so(n["dg"].get(k)) for k in ("dai", "rong", "cao")]
        for m in MM_RE.findall(txt):
            mm = float(m) / 1000
            if not any(x is not None and abs(x - mm) < 1e-6 for x in dims):
                lech.append(f"dòng {n['row']}: tên ghi {m} mm, ô số {[x for x in dims if x is not None]}")
    add("Kích thước ghi trong tên dòng không khớp ô kích thước", lech)
    # 5. thép đúng nhóm đường kính
    sai = []
    for n in notes:
        if n["kieu"] != "thep_thanh" or n["F"] is None:
            continue
        ten = n["ct"]["ten"].replace(" ", "")
        d = n["F"]
        if re.search(r"(<=|≤)10mm", ten) and d > 10: sai.append(f"dòng {n['row']}: Φ{d:g} trong mục ≤10 mm")
        if re.search(r"(<=|≤)18mm", ten) and d > 18: sai.append(f"dòng {n['row']}: Φ{d:g} trong mục ≤18 mm")
        if re.search(r"(>|trên)18mm", ten) and d <= 18: sai.append(f"dòng {n['row']}: Φ{d:g} trong mục >18 mm")
    add("Thép nằm sai nhóm đường kính của mã định mức", sai)
    # 6. đơn vị và hệ số quy đổi
    dv = []
    for ct in ct_list:
        u = ct["don_vi"].replace(" ", "").lower()
        hs = ct.get("he_so", 1)
        kieus = {dg.get("kieu", "tich") for dg in ct.get("dong", []) if dg.get("loai") != "nhom"}
        if u.startswith("100") and hs != 0.01 and kieus - {"cong_thuc"}:
            dv.append(f"«{ct['ten'][:35]}» đơn vị {ct['don_vi']} nhưng hệ số {hs}")
        if u == "tấn" and hs != 0.001 and kieus & {"thep_thanh", "kg"}:
            dv.append(f"«{ct['ten'][:35]}» đơn vị tấn nhưng hệ số {hs}")
    add("Đơn vị định mức và hệ số quy đổi (100 m², 100 m³, tấn)", dv)
    # 7. dùng 3,14 thay PI()
    pi = [f"dòng {n['row']}" for n in notes for k in ("dai", "rong", "cao") if "3.14" in str(n["dg"].get(k) or "")]
    add("Số 3,14 nhập tay (dùng PI())", pi, "XEM")
    # 8. ma trận sinh công tác: bê tông phải có ván khuôn + cốt thép cùng cấu kiện; xây phải có trát
    theo_ck = defaultdict(set)
    for ct in ct_list:
        if ct.get("cau_kien") and ct.get("nhom"):
            theo_ck[ct["cau_kien"]].add(ct["nhom"])
    thieu = []
    for ck, nh in theo_ck.items():
        if "Bê tông" in nh:
            for can in ("Ván khuôn", "Cốt thép"):
                if can not in nh and not (ck in ("Bê tông lót", "Bê tông nền") and can == "Ván khuôn"):
                    thieu.append(f"{ck}: có bê tông, chưa có {can.lower()}")
    nhoms = {ct.get("nhom") for ct in ct_list}
    if "Xây" in nhoms and "Trát" not in nhoms and "Hoàn thiện" not in nhoms:
        thieu.append("Có xây nhưng chưa có trát")
    add("Ma trận sinh công tác — công tác đi kèm còn thiếu", thieu, "XEM")
    # 9. tỷ lệ ván khuôn / bê tông và hàm lượng thép theo cấu kiện
    tong = defaultdict(float)
    for ct in ct_list:
        v = vals.get(ct["id"])
        if v is None or not ct.get("cau_kien") or not ct.get("nhom"):
            continue
        u = ct["don_vi"].replace(" ", "").lower()
        mul = 100 if u.startswith("100") else (1000 if u == "tấn" else 1)
        tong[(ct["cau_kien"], ct["nhom"])] += v * mul
    tl = []
    for ck in sorted({k[0] for k in tong}):
        bt = tong.get((ck, "Bê tông"), 0)
        if bt > 0:
            if (ck, "Ván khuôn") in tong:
                tl.append(f"{ck}: ván khuôn/bê tông = {tong[(ck, 'Ván khuôn')] / bt:.2f} m²/m³")
            if (ck, "Cốt thép") in tong:
                tl.append(f"{ck}: thép = {tong[(ck, 'Cốt thép')] / bt:.0f} kg/m³")
    kq.append(("Tỷ lệ theo cấu kiện (đối chiếu: cột 220×220 ≈ 18,2 m²/m³; sàn 100 ≈ 10 m²/m³; thép theo dải kinh nghiệm)",
               "XEM" if tl else "ĐẠT", "; ".join(tl), len(tl)))
    # 10. dòng trừ đặt sau dòng dương cùng công tác
    am = []
    for ct in ct_list:
        dd = [dg for dg in ct.get("dong", []) if dg.get("loai") != "nhom"]
        if dd and (so(dd[0].get("sl", 1)) or 0) < 0:
            am.append(f"«{ct['ten'][:35]}» bắt đầu bằng dòng trừ")
    add("Dòng trừ (số lượng âm) phải đặt ngay dưới dòng gốc", am, "XEM")
    return kq


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Cách dùng: python -I xuat_klqt.py <du_lieu.json> <ket_qua.xlsx>")
    main(sys.argv[1], sys.argv[2])
