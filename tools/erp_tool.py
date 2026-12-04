# -*- coding: utf-8 -*-
"""Công cụ ERP QUATEST 3 (Odoo) bằng Selenium + Microsoft Edge.

Đăng nhập: script mở Edge với profile riêng (mặc định
%LOCALAPPDATA%\\bieumau-erp-profile). Lần đầu người dùng TỰ đăng nhập trong cửa sổ
Edge đó; phiên được lưu lại cho các lần sau. Script không lưu / không nhập mật khẩu.

Lệnh:
  python tools/erp_tool.py kiem-tra Q326D143231 [--khach-hang "Vedan"]
  python tools/erp_tool.py phan-cong Q326D143231 [--dry-run]
  python tools/erp_tool.py dang-nhap        # chỉ mở Edge để đăng nhập / làm mới phiên
  python tools/erp_tool.py truong           # liệt kê trường của model Hồ sơ yêu cầu (dò lỗi)

Phân công mặc định (GEMINI.md Quy tắc 15): nhóm "N2 - Môi trường",
người "N Tiến Phát - N2" và "N Xuân Nam - N2". Không tạo / gửi YCTN.
"""
import argparse
import ast
import json
import os
import sys
import time

from selenium import webdriver
from selenium.common.exceptions import (StaleElementReferenceException, TimeoutException,
                                        WebDriverException)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

BASE_URL = os.environ.get("QUATEST3_ERP_URL", "https://erp.quatest3.com.vn")
ACTION_ID = 1107  # Khối Nghiệp vụ > Hồ sơ yêu cầu
PROFILE_DIR = os.environ.get(
    "QUATEST3_ERP_PROFILE",
    os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "bieumau-erp-profile"),
)
DEFAULT_GROUP = "N2 - Môi trường"
DEFAULT_USERS = ["N Tiến Phát - N2", "N Xuân Nam - N2"]

BTN_CONFIRM_EVAL = "Xác nhận đánh giá"
BTN_ASSIGN = "Phân công công việc"
BTN_DIALOG_OK = "Xác nhận"
LABEL_GROUP = "Assign Groups"
LABEL_USERS = "Phân công cho"

# Tên trường trên model sale.order của ERP QUATEST 3 (dò bằng lệnh `truong`, 30/11/2026)
CODE_FIELDS = ["profile_id", "name"]  # Hồ sơ tổng (total.profile, Q326D…) / Số (N2NV…)
CUSTOMER_FIELDS = ["partner_id"]
STATE_FIELDS = ["state", "state_department"]  # Status / Trạng thái ROD
ASSIGN_FIELDS = ["group_employee_ids", "worker_ids"]  # Assign Groups / Assign To

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")


def log(msg):
    print(msg, flush=True)


# ----------------------------------------------------------------------------
# Trình duyệt & đăng nhập
# ----------------------------------------------------------------------------
def open_driver(headless=False):
    os.makedirs(PROFILE_DIR, exist_ok=True)
    opts = Options()
    opts.add_argument(f"--user-data-dir={PROFILE_DIR}")
    opts.add_argument("--window-size=1400,950")
    opts.add_argument("--no-first-run")
    if headless:
        opts.add_argument("--headless=new")
    try:
        driver = webdriver.Edge(options=opts)
    except WebDriverException as e:
        msg = str(e).splitlines()[0]
        if "user data directory is already in use" in str(e):
            msg = f"Profile {PROFILE_DIR} đang được 1 cửa sổ Edge khác dùng — đóng cửa sổ đó rồi chạy lại."
        raise SystemExit(f"[LỖI] Không mở được Edge: {msg}")
    driver.set_script_timeout(60)
    return driver


def _on_login_page(driver):
    return "/web/login" in driver.current_url


def ensure_login(driver, wait_seconds=600):
    driver.get(f"{BASE_URL}/odoo/action-{ACTION_ID}")
    time.sleep(1.5)
    if not _on_login_page(driver):
        return
    log("[ĐĂNG NHẬP] Phiên đã hết hạn / chưa đăng nhập. Hãy tự đăng nhập ERP trong cửa sổ Edge vừa mở…")
    end = time.time() + wait_seconds
    while time.time() < end:
        time.sleep(2)
        try:
            if not _on_login_page(driver):
                log("[ĐĂNG NHẬP] OK — phiên đã được lưu vào profile.")
                time.sleep(2)
                return
        except WebDriverException:
            raise SystemExit("[LỖI] Cửa sổ Edge đã bị đóng.")
    raise SystemExit("[LỖI] Hết thời gian chờ đăng nhập.")


# ----------------------------------------------------------------------------
# JSON-RPC qua phiên đăng nhập của trình duyệt (đọc dữ liệu)
# ----------------------------------------------------------------------------
_RPC_JS = """
const [url, params, cb] = [arguments[0], arguments[1], arguments[arguments.length - 1]];
fetch(url, {method: 'POST', credentials: 'same-origin',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({jsonrpc: '2.0', method: 'call', params: params})})
  .then(r => r.json()).then(cb).catch(e => cb({error: {message: String(e)}}));
"""


def rpc(driver, path, params):
    res = driver.execute_async_script(_RPC_JS, BASE_URL + path, params)
    if res.get("error"):
        err = res["error"]
        detail = (err.get("data") or {}).get("message") or err.get("message")
        raise RuntimeError(f"RPC {path}: {detail}")
    return res.get("result")


def call_kw(driver, model, method, args=None, kwargs=None):
    return rpc(driver, f"/web/dataset/call_kw/{model}/{method}", {
        "model": model, "method": method, "args": args or [], "kwargs": kwargs or {},
    })


class Meta:
    """Thông tin model của action Hồ sơ yêu cầu + các trường cần dùng (dò theo nhãn)."""

    def __init__(self, driver):
        info = rpc(driver, "/web/session/get_session_info", {}) or {}
        self.ctx = dict(info.get("user_context") or {})
        self.ctx.setdefault("lang", "vi_VN")
        action = rpc(driver, "/web/action/load", {"action_id": ACTION_ID, "context": self.ctx})
        self.model = action["res_model"]
        dom = action.get("domain") or []
        if isinstance(dom, str):
            try:
                dom = ast.literal_eval(dom)
            except (ValueError, SyntaxError):
                dom = []
        self.domain = [list(x) if isinstance(x, tuple) else x for x in dom]
        self.fields = call_kw(driver, self.model, "fields_get", [],
                              {"attributes": ["string", "type", "relation", "selection"],
                               "context": self.ctx})

    def existing(self, names):
        return [n for n in names if n in self.fields]

    def by_label(self, *labels, types=None):
        out = []
        for name, f in self.fields.items():
            if f.get("string") in labels and (types is None or f["type"] in types):
                out.append(name)
        return out

    def assign_fields(self):
        known = self.existing(ASSIGN_FIELDS)
        if known:
            return known
        keys = ("phân công", "assign", "người thực hiện")
        return [n for n, f in self.fields.items()
                if f["type"] in ("many2many", "many2one")
                and any(k in (f.get("string") or "").lower() for k in keys)]

    def selection_label(self, field, value):
        for k, v in self.fields.get(field, {}).get("selection") or []:
            if k == value:
                return v
        return value


def _fmt(val):
    if val is False or val is None:
        return ""
    if isinstance(val, list):
        if len(val) == 2 and isinstance(val[0], int) and isinstance(val[1], str):
            return val[1]  # many2one
        return ", ".join(str(v) for v in val)
    return str(val)


def find_records(driver, meta, code, customer=None):
    code_fields = meta.existing(CODE_FIELDS) or meta.by_label(
        "Hồ sơ tổng", "Số", "Số HS chính", "Số hồ sơ", types=("char", "many2one"))
    domain = []
    if code:
        conds = [[f, "ilike", code] for f in code_fields] or [["display_name", "ilike", code]]
        domain += ["|"] * (len(conds) - 1) + conds
    cust_fields = meta.existing(CUSTOMER_FIELDS) or meta.by_label("Khách hàng", types=("many2one", "char"))
    if customer and cust_fields:
        domain = domain + [[cust_fields[0], "ilike", customer]]
    if not domain:
        raise SystemExit("[LỖI] Cần mã hồ sơ hoặc --khach-hang.")
    domain = meta.domain + domain  # chỉ trong "Hồ sơ yêu cầu" của phòng N2
    states = meta.existing(STATE_FIELDS)
    state_f = states[0] if states else None
    read_f = list(dict.fromkeys(code_fields + cust_fields + states + meta.assign_fields()
                                + ["display_name"]))
    recs = call_kw(driver, meta.model, "search_read", [domain],
                   {"fields": read_f, "limit": 20, "order": "id desc",
                    "context": dict(meta.ctx, active_test=False)})
    return recs, read_f, state_f


def describe(meta, rec, read_f, state_f):
    lines = [f"  id={rec['id']}  {rec.get('display_name', '')}"]
    for f in read_f:
        if f in ("display_name", "id") or f in meta.assign_fields():
            continue  # trường phân công in tên ở resolve_m2m_names
        label = meta.fields[f].get("string", f)
        if meta.fields[f]["type"] == "selection":
            val = meta.selection_label(f, rec.get(f))
        else:
            val = rec.get(f)
        lines.append(f"    {label}: {_fmt(val)}")
    return "\n".join(lines)


def resolve_m2m_names(driver, meta, rec):
    """Đổi id many2many của các trường phân công sang tên hiển thị."""
    out = {}
    for f in meta.assign_fields():
        fdef = meta.fields[f]
        val = rec.get(f)
        if fdef["type"] == "many2many" and val:
            names = call_kw(driver, fdef["relation"], "read", [val, ["display_name"]],
                            {"context": meta.ctx})
            out[fdef["string"]] = [n["display_name"] for n in names]
        elif fdef["type"] == "many2one":
            out[fdef["string"]] = [val[1]] if val else []
        else:
            out[fdef["string"]] = []
    return out


# ----------------------------------------------------------------------------
# Thao tác giao diện (bấm nút)
# ----------------------------------------------------------------------------
def _xp_text(text):
    return f"normalize-space(.)='{text}'"


def find_button(driver, text, scope="//div[contains(@class,'o_form_view')]", timeout=5):
    xp = f"{scope}//button[{_xp_text(text)} and not(contains(@class,'d-none'))]"
    try:
        WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, xp)))
    except TimeoutException:
        return None
    for b in driver.find_elements(By.XPATH, xp):
        if b.is_displayed():
            return b
    return None


def wait_idle(driver, sec=1.0):
    time.sleep(sec)
    try:
        WebDriverWait(driver, 20).until(
            lambda d: not d.find_elements(By.CSS_SELECTOR, ".o_blockUI, .o_loading_indicator"))
    except TimeoutException:
        pass


def dialog_input_for_label(driver, dialog, label):
    lbls = dialog.find_elements(By.XPATH, f".//label[{_xp_text(label)}]")
    if not lbls:
        raise RuntimeError(f"Không thấy trường '{label}' trong hộp thoại phân công.")
    for_id = lbls[0].get_attribute("for")
    if for_id:
        el = dialog.find_elements(By.ID, for_id)
        if el:
            return el[0]
    # fallback: input ở ô kế bên nhãn
    return lbls[0].find_element(By.XPATH, "./ancestor::div[contains(@class,'o_cell')][1]"
                                          "/following-sibling::div[1]//input")


def search_term(text):
    """'N Tiến Phát - N2' -> 'Tiến Phát' (ô tìm của ERP không khớp khi gõ nguyên tên hiển thị)."""
    core = text.split(" - ")[0].strip()
    parts = core.split()
    if len(parts) > 1 and len(parts[0]) <= 3 and parts[0].replace(".", "").isupper():
        parts = parts[1:]  # bỏ chữ viết tắt họ: N, N.T, T.P
    return " ".join(parts)


def pick_autocomplete(driver, inp, text):
    inp.click()
    inp.send_keys(Keys.CONTROL, "a")
    inp.send_keys(search_term(text))
    xp = ("//ul[contains(@class,'o-autocomplete--dropdown-menu') or contains(@class,'ui-autocomplete')]"
          f"//a[contains(normalize-space(.), '{text}')]"
          f" | //ul[contains(@class,'o-autocomplete--dropdown-menu')]//li[contains(normalize-space(.), '{text}')]")
    time.sleep(1.2)  # chờ danh sách gợi ý tải xong (tránh phần tử bị vẽ lại)
    for _ in range(5):
        try:
            item = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.XPATH, xp)))
            item.click()
            break
        except StaleElementReferenceException:
            time.sleep(0.6)
        except TimeoutException:
            raise RuntimeError(f"Không tìm thấy lựa chọn '{text}' trong danh sách gợi ý.")
    else:
        raise RuntimeError(f"Không bấm được lựa chọn '{text}' (danh sách bị vẽ lại liên tục).")
    wait_idle(driver, 0.8)


def tags_text(dialog, label):
    lbl = dialog.find_elements(By.XPATH, f".//label[{_xp_text(label)}]")
    if not lbl:
        return ""
    for_id = lbl[0].get_attribute("for")
    try:
        inp = dialog.find_element(By.ID, for_id)
        cell = inp.find_element(By.XPATH, "./ancestor::div[contains(@class,'o_field_widget')][1]")
        return cell.text
    except Exception:
        return ""


def do_assign(driver, rec_id, group, users, dry_run=False):
    driver.get(f"{BASE_URL}/odoo/action-{ACTION_ID}/{rec_id}")
    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, ".o_form_view")))
    wait_idle(driver, 1.5)

    btn = find_button(driver, BTN_CONFIRM_EVAL, timeout=3)
    if btn:
        if dry_run:
            log(f"[DRY-RUN] Sẽ bấm '{BTN_CONFIRM_EVAL}'.")
        else:
            log(f"[BẤM] {BTN_CONFIRM_EVAL}")
            btn.click()
            wait_idle(driver, 2)
    else:
        log(f"[BỎ QUA] Không có nút '{BTN_CONFIRM_EVAL}' (đã xác nhận trước đó).")

    btn = find_button(driver, BTN_ASSIGN, timeout=5)
    if not btn:
        if dry_run and find_button(driver, BTN_CONFIRM_EVAL, timeout=1):
            log(f"[DRY-RUN] Sau khi xác nhận đánh giá sẽ bấm '{BTN_ASSIGN}'.")
            return "dry-run"
        log(f"[BỎ QUA] Không có nút '{BTN_ASSIGN}' — hồ sơ đã được phân công hoặc chưa đúng trạng thái.")
        return "skip"
    if dry_run:
        log(f"[DRY-RUN] Sẽ bấm '{BTN_ASSIGN}', chọn nhóm '{group}', người: {', '.join(users)}.")
        return "dry-run"

    log(f"[BẤM] {BTN_ASSIGN}")
    btn.click()
    dialog = WebDriverWait(driver, 15).until(
        EC.visibility_of_element_located((By.CSS_SELECTOR, ".modal-dialog, .o_dialog .modal-content")))
    wait_idle(driver, 1)

    if group:
        if group not in tags_text(dialog, LABEL_GROUP):
            pick_autocomplete(driver, dialog_input_for_label(driver, dialog, LABEL_GROUP), group)
    for u in users:
        if u not in tags_text(dialog, LABEL_USERS):
            pick_autocomplete(driver, dialog_input_for_label(driver, dialog, LABEL_USERS), u)

    missing = [u for u in users if u not in tags_text(dialog, LABEL_USERS)]
    if group and group not in tags_text(dialog, LABEL_GROUP):
        missing.append(group)
    if missing:
        raise RuntimeError(f"Chưa chọn được: {', '.join(missing)} — dừng, chưa bấm Xác nhận.")

    ok = find_button(driver, BTN_DIALOG_OK, scope="//div[contains(@class,'modal-content')]", timeout=5)
    if not ok:
        raise RuntimeError(f"Không thấy nút '{BTN_DIALOG_OK}' trong hộp thoại.")
    log(f"[BẤM] {BTN_DIALOG_OK} (phân công)")
    ok.click()
    wait_idle(driver, 2.5)
    return "done"


# ----------------------------------------------------------------------------
# Lệnh
# ----------------------------------------------------------------------------
def pick_one(recs, code):
    if not recs:
        raise SystemExit(f"[KHÔNG THẤY] Không có hồ sơ nào khớp '{code}'. Thử thêm --khach-hang.")
    if len(recs) > 1:
        log(f"[CHÚ Ý] Có {len(recs)} phiếu khớp — xử lý từng phiếu:")
    return recs


def cmd_check(driver, args, meta=None):
    meta = meta or Meta(driver)
    recs, read_f, state_f = find_records(driver, meta, args.code, args.khach_hang)
    pick_one(recs, args.code or args.khach_hang)
    result = []
    for r in recs:
        log(describe(meta, r, read_f, state_f))
        names = resolve_m2m_names(driver, meta, r)
        for k, v in names.items():
            log(f"    -> {k}: {', '.join(v) if v else '(trống)'}")
        result.append({"id": r["id"], "name": r.get("display_name"),
                       "state": meta.selection_label(state_f, r.get(state_f)) if state_f else None,
                       "assign": names})
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return meta, recs


def cmd_assign(driver, args):
    meta, recs = cmd_check(driver, args)
    users = [u.strip() for u in args.nguoi.split(";") if u.strip()]
    for r in recs:
        log(f"\n=== Phân công id={r['id']} {r.get('display_name', '')} ===")
        status = do_assign(driver, r["id"], args.nhom, users, args.dry_run)
        if status == "done":
            states = meta.existing(STATE_FIELDS)
            rec = call_kw(driver, meta.model, "read",
                          [[r["id"]], ["display_name"] + states + meta.assign_fields()],
                          {"context": meta.ctx})[0]
            st = " / ".join(_fmt(meta.selection_label(f, rec.get(f))) for f in states)
            log(f"[KẾT QUẢ] {rec['display_name']}: {st}")
            for k, v in resolve_m2m_names(driver, meta, rec).items():
                log(f"    -> {k}: {', '.join(v) if v else '(trống)'}")


def cmd_fields(driver, args):
    meta = Meta(driver)
    log(f"Model: {meta.model}")
    for n, f in sorted(meta.fields.items()):
        rel = f" -> {f['relation']}" if f.get("relation") else ""
        log(f"  {n:40s} {f['type']:10s} {f.get('string', '')}{rel}")


def main():
    ap = argparse.ArgumentParser(description="Công cụ ERP QUATEST 3 (Selenium + Edge)")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p):
        p.add_argument("code", nargs="?", help="Mã hồ sơ Q326D… (hoặc N2NV…)")
        p.add_argument("--khach-hang", dest="khach_hang", help="Lọc thêm theo tên khách hàng")
        p.add_argument("--json", action="store_true")

    p = sub.add_parser("kiem-tra", help="Xem trạng thái + người được phân công")
    common(p)
    p.add_argument("--headless", action="store_true", help="Chạy ẩn (chỉ khi phiên còn hạn)")
    p = sub.add_parser("phan-cong", help="Xác nhận đánh giá + Phân công công việc")
    common(p)
    p.add_argument("--nhom", default=DEFAULT_GROUP)
    p.add_argument("--nguoi", default=";".join(DEFAULT_USERS), help="Danh sách cách nhau bởi ;")
    p.add_argument("--dry-run", action="store_true", help="Chỉ in ra sẽ làm gì, không bấm")
    p.add_argument("--headless", action="store_true")
    p = sub.add_parser("dang-nhap", help="Mở Edge để đăng nhập / làm mới phiên")
    p.add_argument("--headless", action="store_true")
    p = sub.add_parser("truong", help="Liệt kê trường của model (dò lỗi)")
    p.add_argument("--headless", action="store_true")
    args = ap.parse_args()

    driver = open_driver(headless=getattr(args, "headless", False))
    try:
        ensure_login(driver)
        if args.cmd == "kiem-tra":
            cmd_check(driver, args)
        elif args.cmd == "phan-cong":
            cmd_assign(driver, args)
        elif args.cmd == "truong":
            cmd_fields(driver, args)
        else:
            log("[ĐĂNG NHẬP] Phiên hợp lệ.")
    except (RuntimeError, TimeoutException) as e:
        shot = os.path.join(os.environ.get("TEMP", "."), "erp_tool_loi.png")
        try:
            driver.save_screenshot(shot)
            log(f"[LỖI] {e}")
            log(f"       Ảnh màn hình lúc lỗi: {shot}")
        except WebDriverException:
            log(f"[LỖI] {e}")
        sys.exit(1)
    finally:
        driver.quit()


if __name__ == "__main__":
    main()
