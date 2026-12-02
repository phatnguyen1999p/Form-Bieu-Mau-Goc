# -*- coding: utf-8 -*-
"""In tem mẫu từ file Excel ra máy in tem HPRT HT330 (ZPL, 300 dpi) qua mạng.

File Excel: sheet "Tem", hàng 1 là tiêu đề, mỗi hàng 1 loại tem:
  Mã hồ sơ | Mã mẫu | Chỉ tiêu | Vị trí | Ngày lấy mẫu | Ghi chú | Số tem
Tem chỉ in 2 dòng: tên mẫu "<Mã hồ sơ> - <Mã mẫu>" (vd "Q326D145330 - HK1") và tên chỉ tiêu,
chữ đậm, tự chọn cỡ lớn nhất vừa tem. Các cột Vị trí / Ngày lấy mẫu / Ghi chú chỉ để tra, không in.

Lệnh:
  python tools/in_tem.py tao-mau <file.xlsx>                 # tạo file Excel mẫu
  python tools/in_tem.py xem <file.xlsx>                     # chỉ xuất ảnh PNG xem trước (không in)
  python tools/in_tem.py in <file.xlsx> [--dong 2-5] [--thu] # in (--thu: chỉ in 1 tem đầu tiên)

Tiếng Việt được vẽ thành ảnh (font Arial của Windows) rồi gửi bằng lệnh ^GFA,
vì font có sẵn trong máy ZPL không có dấu tiếng Việt.
Khổ tem mặc định 50 x 40 mm (đổi bằng --rong / --cao, đơn vị mm).
"""
import argparse
import os
import socket
import sys

from PIL import Image, ImageDraw, ImageFont

PRINTER_IP = os.environ.get("QUATEST3_TEM_IP", "192.168.9.249")  # HPRT HT330 - ZPL (cổng RAW 9100)
PRINTER_PORT = 9100
DPI = 300
FONT = r"C:\Windows\Fonts\arial.ttf"
FONT_B = r"C:\Windows\Fonts\arialbd.ttf"
COLS = ["Mã hồ sơ", "Mã mẫu", "Chỉ tiêu", "Vị trí", "Ngày lấy mẫu", "Ghi chú", "Số tem"]
OLD_NAMES = {"Tên mẫu / Chỉ tiêu": "Chỉ tiêu"}
DOTS = "……………………"

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def mm(v):
    return int(round(v * DPI / 25.4))


def read_rows(path):
    from openpyxl import load_workbook
    ws = load_workbook(path, data_only=True)["Tem"]
    head = [OLD_NAMES.get(str(c.value or "").strip(), str(c.value or "").strip()) for c in ws[1]]
    idx = {h: head.index(h) for h in COLS if h in head}
    rows = []
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(v not in (None, "") for v in r):
            continue
        g = lambda k: ("" if r[idx[k]] is None else str(r[idx[k]]).strip()) if k in idx else ""  # noqa: E731
        try:
            qty = int(float(g("Số tem") or 1))
        except ValueError:
            qty = 1
        rec = {"row": n, **{k: g(k) for k in COLS[:-1]}, "qty": max(qty, 0)}
        rec["ten"] = " - ".join(x for x in [rec["Mã hồ sơ"] or "Q326D……………", rec["Mã mẫu"]] if x)
        rows.append(rec)
    return rows


def fit(draw, text, font_path, size, max_w):
    while size > 14:
        f = ImageFont.truetype(font_path, size)
        if draw.textlength(text, font=f) <= max_w:
            return f
        size -= 2
    return ImageFont.truetype(font_path, size)


def wrap(draw, text, font, max_w, max_lines):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if draw.textlength(t, font=font) <= max_w:
            cur = t
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines[:max_lines]


def best_fit(draw, text, font_path, max_w, max_h, max_size, min_size=24, line_gap=6):
    """Cỡ chữ lớn nhất để `text` (tự xuống dòng) nằm gọn trong khung max_w x max_h."""
    for size in range(max_size, min_size - 1, -2):
        f = ImageFont.truetype(font_path, size)
        lines = wrap(draw, text, f, max_w, 99)
        if all(draw.textlength(ln, font=f) <= max_w for ln in lines) and                 len(lines) * (size + line_gap) - line_gap <= max_h:
            return f, lines
    f = ImageFont.truetype(font_path, min_size)
    return f, wrap(draw, text, f, max_w, max(1, max_h // (min_size + line_gap)))


def render(rec, w_mm, h_mm):
    """Tem chỉ gồm tên mẫu và tên chỉ tiêu, chữ đậm cỡ lớn nhất vừa khung."""
    W, H = mm(w_mm), mm(h_mm)
    pad = mm(2)
    img = Image.new("1", (W, H), 1)
    d = ImageDraw.Draw(img)
    body_w = W - 2 * pad
    # Tên mẫu: tối đa ~40% chiều cao tem
    f, lines = best_fit(d, rec["ten"], FONT_B, body_w, int((H - 2 * pad) * 0.4), 72)
    y = pad
    for ln in lines:
        d.text((pad, y), ln, font=f, fill=0)
        y += f.size + 6
    y += mm(0.5)
    d.line((pad, y, W - pad, y), fill=0, width=3)
    y += mm(1.2)
    # Tên chỉ tiêu: phần còn lại
    f, lines = best_fit(d, rec["Chỉ tiêu"] or DOTS, FONT_B, body_w, H - pad - y, 64)
    for ln in lines:
        d.text((pad, y), ln, font=f, fill=0)
        y += f.size + 6
    return img


def to_zpl(img, w_mm, h_mm, qty):
    W, H = img.size
    bpr = (W + 7) // 8
    # ZPL ^GF: bit 1 = chấm đen -> đảo ảnh (PIL "1": 0 = đen)
    raw = img.convert("L").point(lambda p: 255 if p < 128 else 0).convert("1").tobytes()
    return (f"^XA^PW{mm(w_mm)}^LL{mm(h_mm)}^LH0,0"
            f"^FO0,0^GFA,{len(raw)},{len(raw)},{bpr},{raw.hex().upper()}^FS^PQ{qty}^XZ")


def send(zpl, tries=3):
    """Gửi 1 tem; máy hay ngắt kết nối khi nhận dồn dập -> thử lại sau vài giây."""
    import time
    for k in range(tries):
        try:
            with socket.create_connection((PRINTER_IP, PRINTER_PORT), timeout=15) as s:
                s.sendall(zpl.encode("utf-8"))
            time.sleep(1.0)  # cho máy xử lý xong ảnh trước tem kế tiếp
            return
        except OSError as e:
            if k == tries - 1:
                raise
            print(f"  (lỗi kết nối: {e}; thử lại)", flush=True)
            time.sleep(3)


def make_template(path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Tem"
    ws.append(COLS)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
    for i, w in enumerate([16, 16, 36, 34, 14, 16, 8], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


def parse_range(s, rows):
    if not s:
        return rows
    a, _, b = s.partition("-")
    lo, hi = int(a), int(b or a)
    return [r for r in rows if lo <= r["row"] <= hi]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("lenh", choices=["tao-mau", "xem", "in"])
    ap.add_argument("excel")
    ap.add_argument("--dong", help="chỉ in các hàng Excel, vd 2-5")
    ap.add_argument("--thu", action="store_true", help="in thử 1 tem (hàng đầu tiên, 1 bản)")
    ap.add_argument("--rong", type=float, default=50, help="chiều rộng tem (mm)")
    ap.add_argument("--cao", type=float, default=40, help="chiều cao tem (mm)")
    a = ap.parse_args()
    if a.lenh == "tao-mau":
        make_template(a.excel)
        print("Đã tạo", a.excel)
        return
    rows = parse_range(a.dong, read_rows(a.excel))
    if a.thu:
        rows = rows[:1]
    outdir = os.path.splitext(a.excel)[0] + "_tem"
    total = 0
    for r in rows:
        img = render(r, a.rong, a.cao)
        if a.lenh == "xem":
            os.makedirs(outdir, exist_ok=True)
            prev = img.convert("RGB")
            ImageDraw.Draw(prev).rectangle((0, 0, img.width - 1, img.height - 1), outline=(160, 160, 160))
            prev.save(os.path.join(outdir, f"hang{r['row']:03d}.png"))
        else:
            qty = 1 if a.thu else r["qty"]
            if qty:
                try:
                    send(to_zpl(img, a.rong, a.cao, qty))
                except OSError as e:
                    raise SystemExit(f"[LỖI] Dừng ở hàng {r['row']} ({r['ten']}): {e}. "
                                     f"Đã gửi {total} tem trước đó; in tiếp bằng --dong {r['row']}-…")
                print(f"  hàng {r['row']}: {r['ten']} x{qty}", flush=True)
            total += qty
    print(f"Xem trước: {outdir}" if a.lenh == "xem" else f"Đã gửi {total} tem tới {PRINTER_IP}:{PRINTER_PORT}")


if __name__ == "__main__":
    main()
