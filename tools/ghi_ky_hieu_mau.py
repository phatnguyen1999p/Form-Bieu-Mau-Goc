# -*- coding: utf-8 -*-
r"""Điền mã mẫu Odoo (Kí hiệu mẫu) vào bảng lấy mẫu của ghi chép BM3030.01.

Khi phiếu YCTN được "Xác nhận & gửi cho PTN", Odoo đánh mã mẫu
(vd Q326DMT150277.N2.3.01 … .13). Script đọc mã các mẫu của mọi YCTN (chưa hủy) thuộc
hồ sơ, ghép theo chỉ tiêu (file chỉ tiêu đã học yctn_chi_tieu_da_hoc.json) và điền lần
lượt vào cột "Kí hiệu mẫu" các dòng cùng chỉ tiêu trong ghi chép (dòng 1 -> mẫu .01 ...).

  python tools/ghi_ky_hieu_mau.py Q326D150277                 # điền + xuất lại PDF
  python tools/ghi_ky_hieu_mau.py Q326D150277 --xem           # chỉ in ra sẽ điền gì
  python tools/ghi_ky_hieu_mau.py Q326D150277 --day-du        # ghi mã đầy đủ (mặc định: chỉ số mẫu,
                                                              #   vd .01; ô dạng cũ 3.01 tự đổi)
  python tools/ghi_ky_hieu_mau.py Q326D150277 --port 9333     # dùng Edge đang mở (debug port)

Phiếu chưa xác nhận (chưa có mã) -> điền mã DỰ KIẾN theo thứ tự mẫu trong phiếu (Odoo đánh
<phòng>.<số phiếu>.<01..n> theo thứ tự mẫu), người dùng chốt 05/12/2026 không cần chờ xác nhận.
Chạy lại sau khi phiếu xác nhận: ô đang ghi mã dự kiến mà khác mã thật thì tự thay bằng mã thật.
Ô có chữ khác giữ nguyên (trừ khi --ghi-de). Bản docx cũ lưu vào scratch/ky_hieu_backup/.
Xong thì tự thay ghi chép (.docx + .pdf) trong Z:\...\<thư mục hồ sơ>\Thuc hien — chỉ khi file trên
Z chưa bị sửa tay (giống bản local trước khi điền); --khong-z để bỏ qua. Không sửa gì trên ERP.
"""
import argparse
import glob
import json
import os
import re
import shutil
import sys
import time
import unicodedata

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, ROOT)

import erp_tool as E  # noqa: E402

LEARNED = os.path.join(ROOT, "plugin", "bieumau", "skills", "erp-nhan-ho-so", "yctn_chi_tieu_da_hoc.json")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def norm(s):
    s = unicodedata.normalize("NFC", s or "").lower()
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------------------
# ERP
# ---------------------------------------------------------------------------
def attach(port):
    from selenium import webdriver
    from selenium.webdriver.edge.options import Options
    o = Options()
    o.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
    d = webdriver.Edge(options=o)
    d.set_script_timeout(60)
    if "erp.quatest3" not in d.current_url:
        d.get(E.BASE_URL + "/odoo")
        time.sleep(4)
    return d


def read_samples(d, code):
    """Trả về [(tên phiếu YCTN, trạng thái, [mẫu...])] của hồ sơ, theo thứ tự phiếu."""
    kw = lambda m, meth, *a, **k: E.call_kw(d, m, meth, list(a), k)
    parents = kw("sale.order", "search_read", [["profile_id.name", "=", code]], fields=["name"])
    parents = [p for p in parents if "." not in p["name"]]
    if not parents:
        raise SystemExit(f"[LỖI] Không thấy hồ sơ {code} trên ERP.")
    out = []
    for p in parents:
        subs = kw("sale.order", "search_read", [["name", "=like", p["name"] + ".%"], ["state", "!=", "cancel"]],
                  fields=["name", "state", "sample_ids"], order="id")
        for s in subs:
            S = kw("sample.description", "read", s["sample_ids"],
                   fields=["code_sample", "name_in_result", "name", "sequence", "code_main_department"]) if s["sample_ids"] else []
            S.sort(key=lambda x: (x["sequence"], x["id"]))
            out.append((s["name"], s["state"], S))
    return out


# ---------------------------------------------------------------------------
# Ghép mẫu <-> dòng ghi chép
# ---------------------------------------------------------------------------
def learned_entries():
    try:
        return json.load(open(LEARNED, encoding="utf-8")).get("chi_tieu", [])
    except (OSError, ValueError):
        return []


def keywords_for(sample_name, entries):
    n = norm(sample_name)
    for e in entries:
        kws = [norm(k) for k in e.get("tu_khoa", [])]
        if any(k and k in n for k in kws):
            return kws
    base = re.sub(r"^(hơi|mẫu|lấy mẫu)\s+", "", n)
    return [base] if base else []


def shorten(c, day_du=False):
    """Q326DMT150277.N2.3.01 -> .01 (chỉ số mẫu, người dùng chốt 05/12/2026; cột Kí hiệu ~1,5 cm)."""
    if day_du:
        return c
    m = re.match(r"^Q3\d{2}D[A-Z]*\d+\.(?:N\d+\.)?(?:\d+\.)?(\d+)$", c)
    return "." + m.group(1) if m else c


def legacy_short(c):
    """Dạng ngắn cũ (trước 05/12/2026 chiều): Q326DMT150277.N2.3.01 -> 3.01."""
    m = re.match(r"^Q3\d{2}D[A-Z]*\d+\.(?:N\d+\.)?(.+)$", c or "")
    return m.group(1) if m else None


def find_table(doc):
    for t in doc.tables:
        if len(t.rows) < 2:
            continue
        hdr = [norm(c.text) for c in t.rows[0].cells]
        ki = [i for i, h in enumerate(hdr) if h.startswith("kí hiệu") or h.startswith("ký hiệu")]
        ct = [i for i, h in enumerate(hdr) if h.startswith("chỉ tiêu")]
        if ki and ct:
            return t, ct[0], ki[0]
    raise SystemExit("[LỖI] Ghi chép không có bảng lấy mẫu (cột 'Chỉ tiêu' + 'Kí hiệu mẫu').")


def set_cell_text(cell, text, ref_cell):
    """Ghi text vào ô, lấy font / cỡ chữ theo ô tham chiếu (cột Chỉ tiêu cùng dòng)."""
    from docx.shared import Pt
    font_name, size = "Times New Roman", Pt(11)
    for p in ref_cell.paragraphs:
        for r in p.runs:
            font_name = r.font.name or font_name
            size = r.font.size or size
            break
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    run = p.add_run(text)
    run.font.name = font_name
    run.font.size = size
    run.font.bold = False
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts")
    if rfonts is not None:
        rfonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", font_name)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("code", help="Mã hồ sơ Q326D…")
    ap.add_argument("--ghi-chep", help="Đường dẫn file ghi chép .docx (mặc định tìm trong output/<mã> - */)")
    ap.add_argument("--xem", action="store_true", help="Chỉ in ra, không sửa file")
    ap.add_argument("--day-du", action="store_true", help="Ghi mã mẫu đầy đủ (Q326DMT….N2.3.01)")
    ap.add_argument("--ghi-de", action="store_true", help="Ghi đè ô Kí hiệu đã có chữ")
    ap.add_argument("--port", type=int, help="Gắn vào Edge đang mở với --remote-debugging-port")
    ap.add_argument("--no-pdf", action="store_true", help="Không xuất lại PDF")
    ap.add_argument("--khong-z", action="store_true", help="Không thay file trên ổ Z")
    ap.add_argument("--khong-du-kien", action="store_true", help="Bỏ qua phiếu chưa có mã (không điền mã dự kiến)")
    args = ap.parse_args()
    code = args.code.strip().upper()

    path = args.ghi_chep
    if not path:
        cands = [p for p in glob.glob(os.path.join(ROOT, "output", f"{code} - *", "*BM3030.01*.docx"))
                 if not os.path.basename(p).startswith("~$")]
        if len(cands) != 1:
            raise SystemExit(f"[LỖI] Tìm thấy {len(cands)} file ghi chép cho {code}: {cands} — truyền --ghi-chep.")
        path = cands[0]
    print("Ghi chép:", path)

    if args.port:
        d, own = attach(args.port), False
    else:
        d, own = E.open_driver(headless=True), True
        E.ensure_login(d, wait_seconds=5)
    try:
        groups = read_samples(d, code)
    finally:
        if own:
            d.quit()

    import docx
    doc = docx.Document(path)
    table, col_ct, col_ki = find_table(doc)
    rows = list(table.rows)[1:]
    used = set()
    plan, warn = [], []
    entries = learned_entries()
    for yctn, state, samples in groups:
        if not samples:
            continue
        # mã dự kiến: Q326D<phòng mẫu><số>.<phòng YCTN>.<số phiếu>.<01..n> theo thứ tự mẫu trong phiếu
        m = re.match(r"^[A-Z]+\d", yctn)  # N2NV26005899.2 -> N2
        dept_req = m.group(0) if m else "N2"
        nphieu = yctn.rsplit(".", 1)[-1]
        for k, s in enumerate(samples, 1):
            s["du_kien"] = f"Q326D{s.get('code_main_department') or ''}{code[5:]}.{dept_req}.{nphieu}.{k:02d}"
        if not any(s["code_sample"] for s in samples):
            if args.khong_du_kien:
                warn.append(f"{yctn} ({state}): chưa có mã mẫu (phiếu chưa xác nhận) — bỏ qua.")
                continue
            warn.append(f"{yctn} ({state}): phiếu chưa xác nhận — điền mã DỰ KIẾN, chạy lại sau khi xác nhận để đối chiếu.")
        # gom các mẫu cùng tên thành nhóm, giữ thứ tự
        by_name = {}
        for s in samples:
            by_name.setdefault(s["name_in_result"] or s["name"], []).append(s)
        for name, ss in by_name.items():
            kws = keywords_for(name, entries)
            # mẫu blank (tên nhóm có "blank") chỉ ghép với dòng ghi chép có chữ "blank" (cột Ghi chú) và ngược lại
            is_blank = "blank" in norm(name)
            target = [i for i, r in enumerate(rows) if i not in used
                      and any(k in norm(r.cells[col_ct].text) for k in kws)
                      and ("blank" in norm(" ".join(c.text for c in r.cells))) == is_blank]
            if not target:
                warn.append(f"{yctn}: không thấy dòng ghi chép cho '{name}'.")
                continue
            if len(target) != len(ss):
                warn.append(f"{yctn}: '{name}' có {len(ss)} mẫu nhưng ghi chép có {len(target)} dòng — điền {min(len(ss), len(target))}.")
            for i, s in zip(target, ss):
                used.add(i)
                s["du_kien_ngan"] = shorten(s["du_kien"], args.day_du)
                plan.append((i, shorten(s["code_sample"] or s["du_kien"], args.day_du), s))

    changed = 0
    for i, text, s in plan:
        cell = rows[i].cells[col_ki]
        old = cell.text.strip()
        tt = rows[i].cells[0].text.strip()
        if old == text:
            status = "đã có"
        elif old and old == s.get("du_kien_ngan") and s["code_sample"]:
            status = f"thay mã dự kiến '{old}' bằng mã thật"
            if not args.xem:
                set_cell_text(cell, text, rows[i].cells[col_ct])
            changed += 1
        elif old and old in (legacy_short(s["du_kien"]), legacy_short(s["code_sample"])):
            status = f"đổi dạng cũ '{old}'"
            if not args.xem:
                set_cell_text(cell, text, rows[i].cells[col_ct])
            changed += 1
        elif old and not args.ghi_de:
            status = f"GIỮ NGUYÊN (ô đang có '{old}')"
        else:
            status = "điền"
            if not args.xem:
                set_cell_text(cell, text, rows[i].cells[col_ct])
            changed += 1
        print(f"  dòng {tt:>3} | {rows[i].cells[col_ct].text.strip()[:30]:30} | {text:24} | {s['code_sample'] or 'dự kiến'} | {status}")
    for w in warn:
        print("[!]", w)

    if args.xem or not changed:
        print("Không sửa file." if args.xem else "Không có ô nào cần điền.")
        return
    import hashlib
    md5 = lambda f: hashlib.md5(open(f, "rb").read()).hexdigest()
    old_md5 = md5(path)
    bdir = os.path.join(ROOT, "scratch", "ky_hieu_backup")
    os.makedirs(bdir, exist_ok=True)
    bak = os.path.join(bdir, time.strftime("%Y%m%d-%H%M%S - ") + os.path.basename(path))
    shutil.copy2(path, bak)
    doc.save(path)
    print(f"Đã điền {changed} ô. Bản cũ: {bak}")
    if not args.no_pdf:
        from core.pdf_exporter import convert_docx_to_pdf
        for lan in range(3):  # Word COM đôi khi lỗi thoáng qua
            try:
                pdf, pages = convert_docx_to_pdf(path)
                break
            except Exception as e:
                print(f"[!] Xuất PDF lỗi ({e}); thử lại...")
                time.sleep(5)
        else:
            raise SystemExit("[LỖI] Không xuất được PDF.")
        print(f"PDF: {pdf} ({pages} trang)")
    if not args.khong_z:
        copy_to_z(path, old_md5, md5, with_pdf=not args.no_pdf)


def copy_to_z(path, old_md5, md5, with_pdf=True):
    from core.config import Z_DRIVE_DIR
    folder = os.path.basename(os.path.dirname(path))
    zdir = os.path.join(Z_DRIVE_DIR, folder, "Thuc hien")
    zdoc = os.path.join(zdir, os.path.basename(path))
    if not os.path.isdir(zdir):
        print(f"[!] Không thấy {zdir} (ổ Z chưa kết nối?) — chưa chép lên Z.")
        return
    if os.path.exists(zdoc) and md5(zdoc) != old_md5:
        print(f"[!] File trên Z khác bản local trước khi điền (có thể đã sửa tay) — KHÔNG ghi đè: {zdoc}")
        return
    files = [path] + ([os.path.splitext(path)[0] + ".pdf"] if with_pdf else [])
    for f in files:
        shutil.copy2(f, zdir)
        assert md5(f) == md5(os.path.join(zdir, os.path.basename(f)))
    print(f"Đã thay trên Z: {zdir} ({', '.join(os.path.basename(f) for f in files)})")


if __name__ == "__main__":
    main()
