"""Web app dong bo ton kho Sapo -> Haravan (chay tren VPS).

Chay:  python3 web.py           (mac dinh cong 8080, doi bang WEB_PORT trong .env)
Dang nhap bang WEB_USER / WEB_PASSWORD trong .env.
"""

import base64
import collections
import hmac
import json
import logging
import os
import threading
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, unquote, urlparse

import ads
import lark_base
import sales
import sync
import weekly
import weekly_xlsx

lark_push_lock = threading.Lock()

SETTINGS_FILE = os.path.join(sync.BASE_DIR, "settings.json")
REPORT_DIR = sync.REPORT_DIR
HISTORY_FILE = os.path.join(REPORT_DIR, "history.json")
KEEP_REPORTS = 50
KEEP_HISTORY = 200


def load_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


class State:
    def __init__(self):
        self.lock = threading.Lock()
        self.running = None  # (ten viec dang chay, [key web])
        self.last_error = {}  # key web -> loi de hieu cua lan chay gan nhat (khong co neu thanh cong)
        self.last_auto_run = None
        self.next_auto_run = None
        self.logs = collections.deque(maxlen=1000)
        self.settings = {"auto": False, "minutes": 30, **load_json(SETTINGS_FILE, {})}
        self.history = load_json(HISTORY_FILE, [])

    def migrate(self):
        """Du lieu cua ban cu (1 web) -> gan cho web dau tien. Goi sau khi doc .env."""
        first = sync.site_keys()[0]
        sync.migrate_legacy_reports()
        if isinstance(self.settings["auto"], bool):
            self.settings["auto"] = {first: True} if self.settings["auto"] else {}
        for e in self.history:
            if "site" not in e:
                e["site"] = first
                if e.get("report") and "/" not in e["report"]:
                    e["report"] = f"{first}/{e['report']}"

    def add_history(self, entry):
        self.history.insert(0, entry)
        del self.history[KEEP_HISTORY:]
        save_json(HISTORY_FILE, self.history)


state = State()
wake_scheduler = threading.Event()


class MemoryHandler(logging.Handler):
    def emit(self, record):
        state.logs.append(self.format(record))


def setup_logging():
    os.makedirs(os.path.join(sync.BASE_DIR, "logs"), exist_ok=True)
    mem = MemoryHandler()
    mem.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%d/%m %H:%M:%S"))
    file_handler = logging.FileHandler(os.path.join(sync.BASE_DIR, "logs", "sync.log"), encoding="utf-8")
    file_handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    console = logging.StreamHandler()
    console.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    for h in (mem, file_handler, console):
        sync.log.addHandler(h)
    sync.log.setLevel(logging.INFO)


def cleanup_reports():
    for site in sync.get_sites():
        if not os.path.isdir(site.dir):
            continue
        files = sorted(f for f in os.listdir(site.dir) if f.endswith(".csv"))
        for f in files[:-KEEP_REPORTS]:
            os.remove(os.path.join(site.dir, f))


def friendly_error(e):
    """Doi loi ky thuat thanh cau de hieu cho nguoi dung."""
    msg = str(e)
    if "Thieu cau hinh" in msg or "LOCATION_MAP" in msg:
        return "Hệ thống chưa được cấu hình đủ. Hãy báo David Dao."
    if "mysapo.net" in msg and ("HTTP 401" in msg or "HTTP 403" in msg):
        return "Sapo từ chối truy cập (key sai, hết hạn hoặc thiếu quyền). Hãy báo David Dao."
    if "haravan.com" in msg and ("HTTP 401" in msg or "HTTP 403" in msg):
        return "Haravan từ chối truy cập (token sai, hết hạn hoặc thiếu quyền). Hãy báo David Dao."
    if "that bai sau" in msg or "loi mang" in msg:
        return "Không kết nối được tới Sapo/Haravan. Hãy thử lại sau ít phút."
    return "Có lỗi xảy ra. Hãy thử lại; nếu vẫn lỗi, báo David Dao (chi tiết ở mục Thông tin kỹ thuật)."


# ---------------------------------------------------------------- jobs

# Moi viec nhan danh sach key web, tra ve {key: so dong | None | exception}
JOBS = {
    "check": ("Kiểm tra kết nối", lambda keys: sync.check(keys)),
    "preview": ("Kiểm tra tồn kho", lambda keys: sync.run_sync(apply=False, sites=keys)),
    "apply": ("Cập nhật lên Haravan", lambda keys: sync.run_sync(apply=True, sites=keys)),
    "auto": ("Tự động cập nhật", lambda keys: sync.run_sync(apply=True, sites=keys)),
    "zero": ("Đưa tồn về 0 (SP không khớp Sapo)", lambda keys: sync.run_sync(apply=True, sites=keys, zero=True)),
}


def result_message(name, total):
    if name == "check":
        return "Kết nối Sapo và Haravan bình thường"
    if name == "zero":
        return f"Đã đưa {total} dòng tồn về 0" if total else "Không có sản phẩm không khớp Sapo nào còn tồn"
    if not total:
        return "Tồn kho đã khớp, không có gì thay đổi"
    if name == "preview":
        return f"Phát hiện {total} thay đổi (chưa cập nhật)"
    return f"Đã cập nhật {total} thay đổi lên Haravan"


def start_job(name, keys):
    """Chay viec cho cac web trong luong nen. Tra ve False neu dang co viec khac chay."""
    with state.lock:
        if state.running:
            return False
        state.running = (name, keys)
    label, fn = JOBS[name]

    def worker():
        sites = sync.get_sites(keys)
        try:
            sync.log.info("===== %s: %s =====", label, ", ".join(s.name for s in sites))
            try:
                results = fn(keys)
            except BaseException as e:  # loi chung (vd Sapo); sync.require() dung sys.exit khi thieu cau hinh
                sync.log.error("LỖI: %s", e)
                results = {k: e for k in keys}
            # Moi web 1 dong lich su rieng
            for site in sites:
                r = results.get(site.key)
                entry = {"time": datetime.now().strftime("%H:%M %d/%m/%Y"), "site": site.key, "action": label,
                         "ok": True, "report": None}
                if isinstance(r, BaseException):
                    state.last_error[site.key] = friendly_error(r)
                    entry.update(ok=False, message=state.last_error[site.key])
                else:
                    state.last_error.pop(site.key, None)
                    entry["message"] = result_message(name, r)
                    if isinstance(r, int):
                        entry.update(total=r, applied=name in ("apply", "auto", "zero"),
                                     report=load_json(site.last_run_file, {}).get("report"))
                state.add_history(entry)
            cleanup_reports()
        finally:
            with state.lock:
                state.running = None

    threading.Thread(target=worker, daemon=True).start()
    return True


# ---------------------------------------------------------------- doanh thu san

class SalesJob:
    """Lay bao cao doanh thu San trong luong nen (1 lan lay ~30 trang don, mat 1-2 phut)."""
    def __init__(self):
        self.lock = threading.Lock()
        self.running = False
        self.range = None
        self.progress = (0, 0)
        self.error = None
        self.report = None

    def start(self, start, end, fresh):
        with self.lock:
            if self.running:
                return False
            self.running, self.range, self.progress, self.error = True, (start, end), (0, 0), None

        def worker():
            try:
                sync.log.info("===== Doanh thu sàn: %s → %s =====", start, end)
                self.report = sales.get_report(start, end, self.set_progress, fresh)
                t = self.report["total"]
                sync.log.info("Doanh thu sàn: %s gian hàng, %s đơn", t["shops"], t["orders"])
            except BaseException as e:
                sync.log.error("LỖI doanh thu sàn: %s", e)
                self.error = friendly_error(e).replace("Sapo/Haravan", "Sapo")
            finally:
                self.running = False

        threading.Thread(target=worker, daemon=True).start()
        return True

    def set_progress(self, done, total):
        self.progress = (done, total)

    def status(self):
        r = self.report
        return {"running": self.running, "progress": list(self.progress), "error": self.error,
                "range": [f"{d:%Y-%m-%d}" for d in self.range] if self.range else None,
                "report": r if r and not self.running else None}


sales_job = SalesJob()


class WeeklyJob:
    """Tab Bao cao tuan: lay doanh thu Sapo cac tuan con thieu (sales.get_report tu luu vao weekly), khong dung toi ky dang xem."""
    def __init__(self):
        self.lock = threading.Lock()
        self.running = False
        self.done = self.total = 0
        self.error = None

    def start(self, periods):
        with self.lock:
            if self.running:
                return False
            self.running, self.done, self.total, self.error = True, 0, len(periods), None

        def worker():
            try:
                for start, end in periods:
                    sync.log.info("Báo cáo tuần: lấy doanh thu Sapo %s → %s", start, end)
                    sales.get_report(start, end, fresh=True)
                    self.done += 1
            except BaseException as e:
                sync.log.error("LỖI báo cáo tuần: %s", e)
                self.error = friendly_error(e).replace("Sapo/Haravan", "Sapo")
            finally:
                self.running = False

        threading.Thread(target=worker, daemon=True).start()
        return True

    def status(self):
        return {"running": self.running, "done": self.done, "total": self.total, "error": self.error}


weekly_job = WeeklyJob()


def scheduler():
    while True:
        s = state.settings
        keys = [k for k in sync.site_keys() if s["auto"].get(k)]
        if keys:
            minutes = max(float(s["minutes"]), 5)
            due = (state.last_auto_run or datetime.min) + timedelta(minutes=minutes)
            if datetime.now() >= due and start_job("auto", keys):
                state.last_auto_run = datetime.now()
                due = state.last_auto_run + timedelta(minutes=minutes)
            state.next_auto_run = due
        else:
            state.next_auto_run = None
        wake_scheduler.wait(20)
        wake_scheduler.clear()


# ---------------------------------------------------------------- http

class Handler(BaseHTTPRequestHandler):
    server_version = "SyncTonKho"

    def log_message(self, fmt, *args):
        pass  # khong ghi log moi request

    def authorized(self):
        user, password = os.environ.get("WEB_USER", ""), os.environ.get("WEB_PASSWORD", "")
        expected = "Basic " + base64.b64encode(f"{user}:{password}".encode()).decode()
        return hmac.compare_digest(self.headers.get("Authorization", ""), expected)

    def send(self, code, body, content_type="application/json; charset=utf-8", extra=None):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, data, code=200):
        self.send(code, json.dumps(data, ensure_ascii=False))

    def site(self):
        """Web dang xem (?site=...), mac dinh web dau tien."""
        key = parse_qs(urlparse(self.path).query).get("site", [""])[0]
        return sync.Site(key if key in sync.site_keys() else sync.site_keys()[0])

    def guard(self):
        if self.authorized():
            return True
        self.send(401, "Can dang nhap", "text/plain; charset=utf-8",
                  {"WWW-Authenticate": 'Basic realm="Dong bo ton kho", charset="UTF-8"'})
        return False

    def do_GET(self):
        if not self.guard():
            return
        path = urlparse(self.path).path
        if path == "/":
            with open(UI_FILE, "rb") as f:  # doc moi lan de sua giao dien khong can khoi dong lai
                self.send(200, f.read(), "text/html; charset=utf-8")
        elif path == "/api/status":
            site, running = self.site(), state.running
            last = load_json(site.last_run_file, None)
            if last:
                last.pop("changes", None)
            self.send_json({
                "site": site.key,
                "sites": [{"key": s.key, "name": s.name, "auto": bool(state.settings["auto"].get(s.key)),
                           "error": s.key in state.last_error} for s in sync.get_sites()],
                "running": JOBS[running[0]][0] if running else None,
                "running_sites": [s.name for s in sync.get_sites(running[1])] if running else [],
                "error": state.last_error.get(site.key),
                "last_run": last,
                "settings": {"auto": bool(state.settings["auto"].get(site.key)),
                             "minutes": state.settings["minutes"]},
                "next_auto_run": state.next_auto_run.strftime("%H:%M") if state.next_auto_run else None,
                "logs": list(state.logs)[-300:],
            })
        elif path == "/api/last_run":
            self.send_json(load_json(self.site().last_run_file, {}))
        elif path == "/api/compare":
            self.send_json(load_json(self.site().compare_file, {}))
        elif path == "/api/history":
            key = self.site().key
            self.send_json([e for e in state.history if e.get("site") == key])
        elif path in ("/doanh-thu", "/doanh-thu/"):
            # Trang rieng, khong phu thuoc web Haravan dang chon (doanh thu San lay tu Sapo dung chung)
            with open(SALES_UI_FILE, "rb") as f:
                self.send(200, f.read(), "text/html; charset=utf-8")
        elif path == "/api/sales":
            self.send_json(sales_job.status())
        elif path == "/api/weekly":
            job = weekly_job.status()  # doc truoc build: job vua xong thi build chac chan co so moi
            self.send_json({**weekly.build(parse_qs(urlparse(self.path).query).get("month", [""])[0]), "job": job})
        elif path == "/api/weekly.xlsx":
            q = parse_qs(urlparse(self.path).query)
            try:  # ?sel={"ch", "weeks", "saleman", "shops", "sheets"} tu popup chon bo loc
                sel = json.loads(q.get("sel", ["{}"])[0])
                sel = sel if isinstance(sel, dict) else {}
            except ValueError:
                sel = {}
            try:
                name, data = weekly_xlsx.to_xlsx(q.get("month", [""])[0], sel)
            except ImportError:
                self.send(500, "May chu thieu thu vien openpyxl. Hay bao David Dao.", "text/plain; charset=utf-8")
                return
            self.send(200, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                      {"Content-Disposition": f'attachment; filename="{name}"'})
        elif path == "/api/ads":
            q = parse_qs(urlparse(self.path).query)
            start, end = q.get("from", [""])[0], q.get("to", [""])[0]
            plist = ads.periods()
            if not (start and end) and plist:
                start, end = plist[0]["from"], plist[0]["to"]
            report = None if sales_job.running else sales_job.report
            self.send_json({"periods": plist, "thresholds": ads.THRESHOLDS, "kinds": ads.KINDS,
                            "saleman_map": ads.salesmen(), "salesmen": sorted(set(ads.SALESMEN) | set(ads.salesmen().values())),
                            "analysis": ads.analyze(start, end, report) if start and end else None})
        elif path == "/api/lark":
            self.send_json({"configured": lark_base.configured(), "url": lark_base.base_url()})
        elif path == "/api/sales.xlsx/options":
            self.send_json(sales.xlsx_options())
        elif path == "/api/sales.xlsx":
            r = sales_job.report
            if not r or sales_job.running:
                self.send(404, "Chua co du lieu, hay bam Lay du lieu truoc", "text/plain; charset=utf-8")
                return
            try:  # ?sel={"sheets": [...], "hide": {sheet: [cot]}, "pie": bool} tu popup chon cot
                sel = json.loads(parse_qs(urlparse(self.path).query).get("sel", ["{}"])[0])
                sel = sel if isinstance(sel, dict) else {}
            except ValueError:
                sel = {}
            try:
                data = sales.to_xlsx(r, ads.analyze(r["from"], r["to"], r), sel)
            except ImportError:
                self.send(500, "May chu thieu thu vien openpyxl. Hay bao David Dao.", "text/plain; charset=utf-8")
                return
            self.send(200, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                      {"Content-Disposition": f'attachment; filename="{sales.xlsx_name(r, sel.get("lang"))}"'})
        elif path.startswith("/reports/"):
            parts = unquote(path).split("/")  # /reports/<web>/<file>.csv
            key, name = (parts[2], parts[3]) if len(parts) == 4 else ("", "")
            full = os.path.join(REPORT_DIR, key, name)
            if key not in sync.site_keys() or not name.endswith(".csv") or not os.path.isfile(full):
                self.send(404, "Khong tim thay", "text/plain; charset=utf-8")
                return
            with open(full, "rb") as f:
                self.send(200, f.read(), "text/csv; charset=utf-8",
                          {"Content-Disposition": f'attachment; filename="{name}"'})
        else:
            self.send(404, "Khong tim thay", "text/plain; charset=utf-8")

    def do_POST(self):
        if not self.guard():
            return
        path = urlparse(self.path).path
        length = int(self.headers.get("Content-Length") or 0)
        if length > 20 * 1024 * 1024:
            self.send_json({"ok": False, "error": "File quá lớn (tối đa 20 MB)"}, 413)
            return
        body = json.loads(self.rfile.read(length) or b"{}")
        if path.startswith("/api/run/") and path.rsplit("/", 1)[1] in ("check", "preview", "apply", "zero"):
            job = path.rsplit("/", 1)[1]
            # Kiem tra ket noi: tat ca cac web; kiem tra / cap nhat ton: web dang xem
            ok = start_job(job, sync.site_keys() if job == "check" else [self.site().key])
            self.send_json({"ok": ok}, 200 if ok else 409)
        elif path == "/api/sales":
            try:
                start, end = sales.parse_day(body.get("from", "")), sales.parse_day(body.get("to", ""))
            except ValueError:
                self.send_json({"ok": False, "error": "Ngày không hợp lệ"}, 400)
                return
            if start > end or (end - start).days > 366:
                self.send_json({"ok": False, "error": "Khoảng ngày không hợp lệ (tối đa 1 năm)"}, 400)
                return
            ok = sales_job.start(start, end, bool(body.get("fresh")))
            self.send_json({"ok": ok}, 200 if ok else 409)
        elif path == "/api/weekly":
            todo = weekly.periods(str(body.get("month", "")), missing_only=not body.get("fresh"))
            ok = bool(todo) and weekly_job.start(todo)
            self.send_json({"ok": ok}, 200 if ok else 409)
        elif path == "/api/ads/upload":
            try:
                parsed = ads.parse_csv(str(body.get("content", "")))
            except ValueError as e:
                self.send_json({"ok": False, "error": f"{body.get('name', 'File')}: {e}"}, 400)
                return
            replaced = ads.add_upload(parsed)
            sync.log.info("%s: tải lên %s (%s → %s, %s chiến dịch)%s", ads.KINDS[parsed["kind"]], parsed["shop"],
                          parsed["from"], parsed["to"], len(parsed["campaigns"]), " - thay bản cũ" if replaced else "")
            # Lark Base: tu cap nhat dong cua gian nay (chay nen); ky le (khong phai thu 2 - CN) -> bao lai
            lark_note = lark_base.auto_push(parsed["from"], parsed["to"], [parsed["shop"]], "tải file QC " + parsed["shop"])
            self.send_json({"ok": True, "lark_note": lark_note, "shop": parsed["shop"], "kind": parsed["kind"], "kind_label": ads.KINDS[parsed["kind"]],
                            "from": parsed["from"], "to": parsed["to"],
                            "campaigns": len(parsed["campaigns"]), "replaced": replaced,
                            # file loai kia (SP <-> Shop) cua cung gian dang o ky khac chong lan -> canh bao xuat lai cho cung ky
                            "mismatch": [{"kind_label": ads.KINDS["shop" if parsed["kind"] == "product" else "product"], "from": f, "to": t}
                                         for f, t in ads.kind_mismatch(parsed["shop"], parsed["kind"], parsed["from"], parsed["to"])]})
        elif path == "/api/ads/map":
            item, skus = str(body.get("item_id", "")), body.get("skus") or []
            if not item.isdigit() or not isinstance(skus, list):
                self.send_json({"ok": False, "error": "Dữ liệu không hợp lệ"}, 400)
                return
            ads.set_map(item, [str(x) for x in skus])
            lark_base.auto_push_latest("gán SKU")
            self.send_json({"ok": True})
        elif path == "/api/ads/delete":
            kind = body.get("kind") if body.get("kind") in ads.KINDS else None
            ok = ads.delete_upload(str(body.get("shop", "")), str(body.get("from", "")), str(body.get("to", "")), kind)
            self.send_json({"ok": ok}, 200 if ok else 404)
        elif path == "/api/lark":
            r = sales_job.report
            if not r or sales_job.running:
                self.send_json({"ok": False, "error": "Chưa có dữ liệu, hãy bấm Lấy dữ liệu trước"}, 409)
                return
            if not lark_push_lock.acquire(blocking=False):
                self.send_json({"ok": False, "error": "Đang chuyển lên Lark Base, chờ chút rồi thử lại"}, 409)
                return
            try:
                res = lark_base.push(r, ads.analyze(r["from"], r["to"], r))
            except Exception as e:  # loi Lark / mang -> bao len giao dien
                sync.log.error("Lark Base: %s", e)
                self.send_json({"ok": False, "error": str(e)[:300]}, 502)
                return
            finally:
                lark_push_lock.release()
            self.send_json({"ok": True, **res})
        elif path == "/api/saleman":
            shop, name = str(body.get("shop", "")).strip(), str(body.get("name", "")).strip()
            if not shop or len(name) > 60:
                self.send_json({"ok": False, "error": "Dữ liệu không hợp lệ"}, 400)
                return
            ads.set_salesman(shop, name)
            sync.log.info("Saleman: %s → %s", shop, name or "(bỏ trống)")
            lark_base.auto_push_latest("gán saleman")
            self.send_json({"ok": True})
        elif path == "/api/settings":
            site = self.site()
            minutes = max(float(body.get("minutes", state.settings["minutes"])), 5)
            auto = {**state.settings["auto"], site.key: bool(body.get("auto"))}
            turning_on = auto[site.key] and not state.settings["auto"].get(site.key)
            state.settings = {"auto": {k: v for k, v in auto.items() if v}, "minutes": minutes}
            save_json(SETTINGS_FILE, state.settings)
            if turning_on:
                state.last_auto_run = None  # chay ngay khi vua bat
            sync.log.info("Cài đặt: tự động %s cho %s, mỗi %g phút",
                          "BẬT" if auto[site.key] else "TẮT", site.name, minutes)
            wake_scheduler.set()
            self.send_json({"ok": True})
        else:
            self.send_json({"ok": False}, 404)


UI_FILE = os.path.join(sync.BASE_DIR, "ui.html")
SALES_UI_FILE = os.path.join(sync.BASE_DIR, "sales.html")


def main():
    sync.load_env(os.path.join(sync.BASE_DIR, ".env"))
    if not os.environ.get("WEB_USER") or not os.environ.get("WEB_PASSWORD"):
        raise SystemExit("Can dat WEB_USER va WEB_PASSWORD trong .env truoc khi chay web")
    setup_logging()
    state.migrate()
    threading.Thread(target=scheduler, daemon=True).start()
    threading.Thread(target=lark_base.weekly_loop, daemon=True).start()  # thu 2 8h tu chuyen tuan truoc len Lark Base
    host = os.environ.get("WEB_HOST", "0.0.0.0")
    port = int(os.environ.get("WEB_PORT", "8080"))
    sync.log.info("Web chay tai http://%s:%s", host, port)
    ThreadingHTTPServer((host, port), Handler).serve_forever()


if __name__ == "__main__":
    main()
