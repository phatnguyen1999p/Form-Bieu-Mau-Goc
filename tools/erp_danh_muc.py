# -*- coding: utf-8 -*-
"""Kéo danh mục nền mẫu / chỉ tiêu / phương pháp / gói chỉ tiêu từ ERP QUATEST 3 (Odoo) về máy.

Chỉ ĐỌC dữ liệu (search_read qua phiên đăng nhập của Edge, dùng chung profile với tools/erp_tool.py).
Kết quả lưu ở thư mục `danh_muc_erp/` (không đưa lên git):
  - danh_muc_erp_YYYYMMDD.json : dữ liệu thô (nền mẫu, chỉ tiêu, gói)
  - danh_muc_erp_YYYYMMDD.xlsx : bảng tra offline (lọc theo nền mẫu, cột "Chọn" để đánh dấu)

Lệnh:
  python tools/erp_danh_muc.py                 # mặc định nền mẫu của phòng MT + VS
  python tools/erp_danh_muc.py --phong MT;VS;HO
  python tools/erp_danh_muc.py --tu-json danh_muc_erp/danh_muc_erp_20261201.json   # chỉ xuất lại Excel

Mô hình dữ liệu trên ERP (dò 01/12/2026):
  product.product, test_type = 'sample'  -> Nền mẫu (Mẫu TT3), vd "MT | Nước thải"
      product_sample_child_ids (product.template) -> các chỉ tiêu / gói của nền
  product.product, test_type = 'target'  -> Chỉ tiêu; mỗi phương pháp là 1 chỉ tiêu riêng
      testing_method_id, technical_ids, list_price, qt_uom_id, lod, loq, measure_range
      is_combo = True -> Gói chỉ số; chỉ tiêu con + giá từng dòng = combo.product.line
      (combo_product_line_ids, giống danh sách hiện ra khi tick "Combo chỉ tiêu")
  Hộp thoại "Chọn dữ liệu thử nghiệm" của YCTN = wizard.load.indicator.advance.
"""
import argparse
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from erp_tool import call_kw, ensure_login, log, open_driver  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(ROOT, "danh_muc_erp")
P = "product.product"
CHUNK = 400

SAMPLE_FIELDS = ["display_name", "name", "department_ids", "main_department_id",
                 "product_sample_child_ids", "technical_ids", "qt_type"]
TARGET_FIELDS = ["display_name", "name", "default_code", "product_tmpl_id", "main_department_id",
                 "testing_method_id", "technical_ids", "list_price", "qt_uom_id", "is_combo",
                 "combo_product_ids", "combo_product_line_ids", "name_full_search",
                 "lod", "loq", "measure_range", "active", "qt_type"]
LINE_FIELDS = ["combo_product_id", "product_id", "parent_indicator_id", "list_price", "sequence"]


def _name(v):
    return v[1] if isinstance(v, list) and len(v) == 2 else ""


def _code(t):
    """Mã hiển thị trên ERP, vd MT1.00041 (default_code lưu dạng MT10000000041)."""
    dn = t.get("display_name") or ""
    return dn[1:dn.index("]")] if dn.startswith("[") and "]" in dn else (t.get("default_code") or "")


def _full(t):
    """Tên đầy đủ như ô chọn trên ERP (name_full_search), bỏ phần [mã]."""
    n = t.get("name_full_search") or t.get("name") or ""
    return n.split("] ", 1)[1] if n.startswith("[") and "] " in n else n


def _chunks(ids, n=CHUNK):
    for i in range(0, len(ids), n):
        yield ids[i:i + n]


def fetch(driver, dept_codes):
    depts = call_kw(driver, "hr.department", "search_read", [[["name", "in", dept_codes]]],
                    {"fields": ["name"]})
    dept_ids = [d["id"] for d in depts]
    if not dept_ids:
        raise SystemExit(f"[LỖI] Không tìm thấy phòng {dept_codes} trên ERP")
    samples = call_kw(driver, P, "search_read",
                      [[["test_type", "=", "sample"], ["department_ids", "in", dept_ids]]],
                      {"fields": SAMPLE_FIELDS, "order": "name"})
    log(f"Nền mẫu: {len(samples)}")

    tmpl_ids = sorted({t for s in samples for t in s["product_sample_child_ids"]})
    targets = []
    for part in _chunks(tmpl_ids):
        targets += call_kw(driver, P, "search_read",
                           [[["product_tmpl_id", "in", part], ["test_type", "=", "target"]]],
                           {"fields": TARGET_FIELDS, "context": {"active_test": False}})
    log(f"Chỉ tiêu / gói thuộc các nền: {len(targets)}")

    line_ids = sorted({x for t in targets if t["is_combo"] for x in t["combo_product_line_ids"]})
    lines = []
    for part in _chunks(line_ids):
        lines += call_kw(driver, "combo.product.line", "read", [part, LINE_FIELDS])
    log(f"Dòng chỉ tiêu trong các gói: {len(lines)}")

    # chỉ tiêu con của gói có thể không nằm trong danh sách của nền -> đọc bổ sung
    known = {t["id"] for t in targets}
    extra = sorted(({c for t in targets if t["is_combo"] for c in t["combo_product_ids"]}
                    | {ln["product_id"][0] for ln in lines if ln["product_id"]}) - known)
    for part in _chunks(extra):
        targets += call_kw(driver, P, "read", [part, TARGET_FIELDS],
                           {"context": {"active_test": False}})
    if extra:
        log(f"Chỉ tiêu con của gói (bổ sung): {len(extra)}")

    std_ids = sorted({x for r in samples + targets for x in r["technical_ids"]})
    stds = {}
    for part in _chunks(std_ids):
        for r in call_kw(driver, "technical.standard", "read", [part, ["display_name"]]):
            stds[r["id"]] = r["display_name"]
    return {"ngay_keo": dt.datetime.now().isoformat(timespec="seconds"), "phong": dept_codes,
            "nen_mau": samples, "chi_tieu": targets, "dong_goi": lines, "tieu_chuan": stds}


def to_excel(data, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    tg = {t["id"]: t for t in data["chi_tieu"]}
    by_tmpl = {}
    for t in data["chi_tieu"]:
        by_tmpl.setdefault(t["product_tmpl_id"][0], []).append(t)
    stds = {int(k): v for k, v in data["tieu_chuan"].items()}
    glines = {}
    for ln in data.get("dong_goi", []):
        glines.setdefault(ln["combo_product_id"][0], []).append(ln)
    for v in glines.values():
        v.sort(key=lambda x: (x["sequence"], x["id"]))

    def goi_lines(g):
        return glines.get(g["product_tmpl_id"][0], [])

    def gia(t):
        return sum(x["list_price"] for x in goi_lines(t)) if t["is_combo"] else t["list_price"]
    std_txt = lambda ids: "; ".join(stds.get(i, str(i)) for i in ids)  # noqa: E731

    wb = Workbook()
    hfill = PatternFill("solid", fgColor="D9D9D9")

    def sheet(ws, headers, widths, rows):
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = hfill
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    # 1. Chỉ tiêu theo nền mẫu (bảng chính để chọn offline)
    rows = []
    for s in data["nen_mau"]:
        for tid in s["product_sample_child_ids"]:
            for t in by_tmpl.get(tid, []):
                if not t["active"]:
                    continue
                rows.append(["", s["display_name"], _code(t), _full(t),
                             f"Gói ({len(goi_lines(t))})" if t["is_combo"] else "",
                             _name(t["testing_method_id"]), std_txt(t["technical_ids"]),
                             _name(t["qt_uom_id"]), gia(t), t["lod"] or "", t["loq"] or "",
                             t["measure_range"] or "", _name(t["main_department_id"]), t["id"]])
    rows.sort(key=lambda r: (r[1], not r[4], r[2] if r[4] else r[3], r[5]))
    ws = wb.active
    ws.title = "Chi tieu"
    sheet(ws, ["Chọn (x)", "Nền mẫu (Mẫu TT3)", "Mã", "Chỉ tiêu", "Loại", "Phương pháp",
               "Tiêu chuẩn / Quy chuẩn", "ĐVT", "Đơn giá", "LOD", "LOQ", "Khoảng đo", "Phòng TN", "ID ERP"],
          [8, 34, 16, 48, 6, 30, 30, 10, 12, 10, 10, 14, 9, 9], rows)
    for r in ws.iter_rows(min_row=2, min_col=9, max_col=9):
        r[0].number_format = "#,##0"

    # 2. Gói chỉ tiêu: mỗi dòng 1 chỉ tiêu con
    rows = []
    for s in data["nen_mau"]:
        for tid in s["product_sample_child_ids"]:
            for g in by_tmpl.get(tid, []):
                if not (g["is_combo"] and g["active"]):
                    continue
                for ln in goi_lines(g):
                    c = tg.get(ln["product_id"][0]) if ln["product_id"] else None
                    if not c:
                        continue
                    grp = ln["parent_indicator_id"][1].split("]", 1)[-1].strip() if ln["parent_indicator_id"] else ""
                    rows.append([s["display_name"], f"[{_code(g)}] {_full(g)}", _code(c), c["name"],
                                 _name(c["testing_method_id"]), grp, ln["list_price"], c["id"]])
    sheet(wb.create_sheet("Goi chi tieu"),
          ["Nền mẫu", "Gói chỉ số", "Mã chỉ tiêu", "Chỉ tiêu", "Phương pháp", "Thuộc nhóm", "Giá trong gói", "ID ERP"],
          [26, 50, 13, 44, 30, 30, 12, 9], rows)
    for r in wb["Goi chi tieu"].iter_rows(min_row=2, min_col=7, max_col=7):
        r[0].number_format = "#,##0"

    # 3. Danh sách nền mẫu
    rows = []
    for s in data["nen_mau"]:
        kids = [t for tid in s["product_sample_child_ids"] for t in by_tmpl.get(tid, []) if t["active"]]
        rows.append([s["display_name"], sum(not t["is_combo"] for t in kids), sum(t["is_combo"] for t in kids),
                     std_txt(s["technical_ids"]), s["id"]])
    sheet(wb.create_sheet("Nen mau"), ["Nền mẫu (Mẫu TT3)", "Số chỉ tiêu", "Số gói", "Tiêu chuẩn / Quy chuẩn", "ID ERP"],
          [60, 11, 9, 50, 9], rows)

    info = wb.create_sheet("Thong tin")
    for line in [f"Kéo từ ERP lúc {data['ngay_keo']} — phòng: {', '.join(data['phong'])}",
                 "Sheet 'Chi tieu': lọc cột Nền mẫu, đánh 'x' cột Chọn cho chỉ tiêu cần đưa vào YCTN.",
                 "Một chỉ tiêu có nhiều phương pháp = nhiều dòng; chọn đúng dòng theo phương pháp.",
                 "Chỉ tiêu đo tại hiện trường (nhiệt độ, pH, clo dư...) không đưa vào YCTN.",
                 "Danh mục ERP có thể thay đổi: chạy lại `python tools/erp_danh_muc.py` để cập nhật."]:
        info.append([line])
    info.column_dimensions["A"].width = 110
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--phong", default="MT;VS", help="mã phòng TN, cách nhau ';' (mặc định MT;VS)")
    ap.add_argument("--tu-json", help="chỉ xuất lại Excel từ file JSON đã kéo")
    ap.add_argument("--hien", action="store_true", help="hiện cửa sổ Edge (mặc định chạy ẩn)")
    a = ap.parse_args()
    os.makedirs(OUT_DIR, exist_ok=True)
    if a.tu_json:
        data = json.load(open(a.tu_json, encoding="utf-8"))
        base = os.path.splitext(a.tu_json)[0]
    else:
        codes = [c.strip() for c in a.phong.split(";") if c.strip()]
        driver = open_driver(headless=not a.hien)
        try:
            ensure_login(driver, wait_seconds=600 if a.hien else 5)
            data = fetch(driver, codes)
        finally:
            driver.quit()
        base = os.path.join(OUT_DIR, f"danh_muc_erp_{dt.date.today():%Y%m%d}")
        with open(base + ".json", "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
    to_excel(data, base + ".xlsx")
    log(f"Đã lưu: {base}.json / .xlsx")


if __name__ == "__main__":
    main()
