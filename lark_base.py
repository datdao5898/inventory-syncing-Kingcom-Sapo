"""Day bao cao Doanh thu san len Lark Base "Shopee Ads Weekly Report" (ten cot tieng Anh).

Bang (tool tao / quan ly, ghi theo ma bang nen doi ten / keo vao folder tren Lark van chay):
- This Week – Stores / Ad Details / Top Products: CHI tuan moi nhat. Dashboard doc 3 bang nay.
- History – Stores: moi tuan them 1 dong moi gian (ve xu huong qua cac tuan).

Quy tac ghi:
- Chi nhan ky tron 1 tuan thu 2 – Chu nhat.
- Tuan moi hon tuan dang co -> xoa sach 3 bang This Week roi ghi tuan moi; History them dong tuan moi.
- Cung tuan -> chi thay dong cua cac gian duoc chi dinh (shops), cac gian khac giu nguyen.
- Tuan cu hon -> chi sua History, khong dung This Week (Dashboard khong bi quay ve tuan cu).
- Khong day dong Tong (Base tu cong) va dong tu khoa (tranh cong trung chi phi QC Shop).

Tu dong (web.py): thu 2 8h day tuan truoc; tai file QC -> day lai gian do; gan SKU / saleman -> day lai tuan moi nhat.
App Lark: LARK_APP_ID / LARK_APP_SECRET (.env, cung app bao don Haravan). Chi chia se cho LARK_BASE_SHARE
(email hoac open_id ou_..., cach nhau dau phay), khong tu chia se cho group. Cau hinh: reports/lark_base.json.
So lieu lay tu cung ham voi file Excel (sales.tracker_table / ads_table / top_blocks) nen khop Excel.
"""
import json
import os
import threading
import time
from datetime import date, datetime, timedelta

import ads
import sales
import sync

log = sync.log
BASE_FILE = os.path.join(sync.REPORT_DIR, "lark_base.json")
BASE_NAME = "Shopee Ads Weekly Report"
BATCH = 500  # Lark: toi da 500 dong moi lan tao / xoa
_lock = threading.Lock()  # 1 lan day tai 1 thoi diem (nut bam + tu dong)

TEXT, NUMBER, SELECT, DATE, CHECKBOX = 1, 2, 3, 5, 7
STORE, PERIOD, WEEK_START, PERIOD_TYPE, AD_STATUS, UPDATED = "Store", "Period", "Week Start", "Period Type", "Ad Status", "Updated At"
AD_STATUS_NONE = "No ad file"

TABLES = {"week_stores": "This Week – Stores", "week_ads": "This Week – Ad Details",
          "week_top": "This Week – Top Products", "history": "History – Stores"}

# Ten cot Excel (tieng Viet) -> ten cot Lark (tieng Anh)
EN = {
    # Tong Quan
    "Gian hàng": STORE, "Saleman": "Salesperson", "Nền tảng": "Platform", "Tổng số đơn": "Orders",
    "Doanh thu gian hàng (đ)": "Store Revenue (VND)", "AOV (gian hàng)": "AOV (VND)",
    "Chi phí quảng cáo (đ)": "Ad Spend (VND)", "Đơn hàng từ Ads": "Ad Orders",
    "Doanh thu từ Shopee Ads (VNĐ)": "Ad Revenue (VND)", "CPO": "CPO (VND)",
    "Tỷ trọng đơn hàng từ Ads": "Ad Order Share", "Tỷ trọng DT Ads (%)": "Ad Revenue Share", "ROAS (Lần)": "ROAS",
    "ACOS (%)": "ACOS", "TACOS (%)": "TACOS (Store)", "Chi phí QC Sản phẩm (đ)": "Product Ad Spend (VND)",
    "Chi phí QC Shop (đ)": "Shop Ad Spend (VND)", "Lượt hiển thị": "Impressions", "Lượt click": "Clicks",
    "Doanh thu Sapo SP chạy QC (đ)": "Sapo Revenue of Advertised SKUs (VND)", "TACOS SP chạy QC": "TACOS (Advertised SKUs)",
    "Bán chạy nhất (số lượng)": "Best Seller (Units)", "Thương hiệu bán chạy (số lượng)": "Top Brands (Units)",
    f"Số SP bán ≥ {sales.TOP_QTY} cái": f"Products Sold ≥ {sales.TOP_QTY}", "Đánh giá tự động": "Auto Assessment",
    # Chi Tiet
    "Loại hình quảng cáo": "Ad Type", "Tên chiến dịch": "Campaign", "Sản phẩm đã bán": "Units Sold",
    "Doanh số": "Ad Revenue (VND)", "Chi phí": "Ad Spend (VND)", "Số lượt xem": "Impressions", "Số lượt click": "Clicks",
    "Tỷ Lệ Click": "CTR", "Thêm vào giỏ hàng": "Add to Cart", "Tỷ lệ Thêm vào giỏ hàng": "Add-to-Cart Rate",
    "Lượt chuyển đổi trực tiếp": "Direct Conversions", "Tỷ lệ chuyển đổi trực tiếp": "Direct CR",
    "Chi phí cho mỗi lượt chuyển đổi trực tiếp": "Cost per Direct Conversion (VND)", "ROAS trực tiếp": "Direct ROAS",
    "ACOS trực tiếp": "Direct ACOS", "Đơn từ QC (tổng)": "Ad Orders (Total)", "TACOS": "TACOS",
    # Top Sell
    "Tên Sản Phẩm": "Product", "Số Lượng": "Units", "Doanh Thu": "Revenue (VND)", "Thương hiệu": "Brand", "Hạng": "Rank",
    # cot phu (ban cu / demo)
    "Kỳ báo cáo": PERIOD, "Cập nhật lúc": UPDATED, "Tuần bắt đầu": WEEK_START, "Loại kỳ": PERIOD_TYPE,
    f"Bán ≥ {sales.TOP_QTY} cái": f"Sold ≥ {sales.TOP_QTY}",
}
OPTION_EN = {"Tuần": "Week", "Hiển thị sản phẩm": "Product Ads", "Quảng cáo Shop": "Shop Ads"}
AD_TYPE_EN = {sales.EXCEL_KINDS["product"]: "Product Ads", sales.EXCEL_KINDS["shop"]: "Shop Ads"}
SELECT_COLS = {"Salesperson", "Platform", "Ad Type", "Brand", PERIOD_TYPE, AD_STATUS}


def en(name):
    return EN.get(name, name)


def _domain():
    return (os.environ.get("LARK_DOMAIN") or "https://open.larksuite.com").rstrip("/")


def configured():
    return bool(os.environ.get("LARK_APP_ID") and os.environ.get("LARK_APP_SECRET"))


_token = [None, 0.0]


def _tenant_token():
    if _token[0] and time.time() < _token[1]:
        return _token[0]
    d = sync.http_json("POST", _domain() + "/open-apis/auth/v3/tenant_access_token/internal", {},
                       {"app_id": os.environ["LARK_APP_ID"], "app_secret": os.environ["LARK_APP_SECRET"]})
    if d.get("code") != 0:
        raise RuntimeError(f"Lark từ chối đăng nhập app: {d.get('msg')}")
    _token[:] = [d["tenant_access_token"], time.time() + int(d.get("expire", 7200)) - 300]
    return _token[0]


def _api(method, path, body=None):
    d = sync.http_json(method, _domain() + "/open-apis" + path, {"Authorization": "Bearer " + _tenant_token()}, body)
    if d.get("code") != 0:
        raise RuntimeError(f"Lark {method} {path.split('?')[0]}: {d.get('code')} {d.get('msg')}")
    return d.get("data") or {}


# ---------------------------------------------------------------- dinh nghia bang

def _field(name, fmt):
    """Cot Lark tu cot Excel (ten, dinh dang). Ty le Excel luu dang 0.05 -> Lark dinh dang %."""
    name = en(name)
    if name in SELECT_COLS:
        return {"field_name": name, "type": SELECT}
    if fmt is None:
        return {"field_name": name, "type": TEXT}
    formatter = {sales.MONEY: "1,000", sales.RATIO: "0.00"}.get(fmt, "0.00%" if "%" in fmt else "0.00")
    return {"field_name": name, "type": NUMBER, "property": {"formatter": formatter}}


def _meta(fields, status=False):
    """Cot dau (cot chinh cua Lark) giu nguyen; them Period, Week Start, Period Type (+ Ad Status) sau no, Updated At cuoi."""
    extra = [{"field_name": PERIOD, "type": TEXT},
             {"field_name": WEEK_START, "type": DATE, "property": {"date_formatter": "yyyy/MM/dd"}},
             {"field_name": PERIOD_TYPE, "type": SELECT}]
    if status:
        extra.append({"field_name": AD_STATUS, "type": SELECT})
    return fields[:1] + extra + fields[1:] + [{"field_name": UPDATED, "type": TEXT}]


def table_specs():
    """{khoa: (ten bang, [cot])} - cot lay tu dinh nghia cot Excel de 2 noi giong nhau."""
    tracker_cols, _, _ = sales.tracker_table({"shops": []}, {})
    ads_cols, _ = sales.ads_table({"shops": []})
    stores = _meta([_field(c[0], c[1]) for c in tracker_cols], status=True)
    top = [_field("Gian hàng", None), _field("Saleman", None), {"field_name": "Rank", "type": NUMBER, "property": {"formatter": "0"}}] + \
          [_field(c[0], c[1]) for c in sales.TOP_COLS] + [{"field_name": f"Sold ≥ {sales.TOP_QTY}", "type": CHECKBOX}]
    return {"week_stores": (TABLES["week_stores"], stores), "week_ads": (TABLES["week_ads"], _meta([_field(c[0], c[1]) for c in ads_cols])),
            "week_top": (TABLES["week_top"], _meta(top)), "history": (TABLES["history"], stores)}


# ---------------------------------------------------------------- tao / chia se Base

def _load():
    try:
        with open(BASE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save(cfg):
    os.makedirs(os.path.dirname(BASE_FILE), exist_ok=True)
    with open(BASE_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1)


def base_url():
    return _load().get("url", "")


def _share(cfg):
    """Chi chia se cho dung cac tai khoan trong LARK_BASE_SHARE. Da chia se thi ghi vao cfg de khong gui thong bao lai."""
    want = [e.strip() for e in os.environ.get("LARK_BASE_SHARE", "").split(",") if e.strip()]
    done = cfg.setdefault("shared", [])
    for who in want:
        if who in done:
            continue
        try:
            _api("POST", f"/drive/v1/permissions/{cfg['app_token']}/members?type=bitable&need_notification=true",
                 {"member_type": "openid" if who.startswith("ou_") else "email", "member_id": who, "perm": "full_access"})
            done.append(who)
            log.info("Lark Base: đã chia sẻ cho %s", who)
        except RuntimeError as e:
            log.warning("Lark Base: chưa chia sẻ được cho %s (%s)", who, e)
    _save(cfg)


def _add_missing_fields(token, tid, fields):
    """Cot moi them vao Excel sau nay -> tu them vao bang Lark cu."""
    have = {f["field_name"] for f in _api("GET", f"/bitable/v1/apps/{token}/tables/{tid}/fields?page_size=100").get("items", [])}
    for f in fields:
        if f["field_name"] not in have:
            _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/fields", f)


def ensure_base():
    """Base + 4 bang, tao khi chua co. Tra ve cfg {app_token, url, tables: {khoa: table_id}, latest_week}."""
    cfg = _load()
    if not cfg.get("app_token"):
        app = _api("POST", "/bitable/v1/apps", {"name": BASE_NAME})["app"]
        cfg = {"app_token": app["app_token"], "url": app.get("url", ""), "tables": {},
               "default_table": app.get("default_table_id", ""),
               "created_at": datetime.now(sales.VN).strftime("%Y-%m-%d %H:%M")}
        _save(cfg)
        log.info("Lark Base: đã tạo %s (%s)", BASE_NAME, cfg["url"])
    _share(cfg)
    token = cfg["app_token"]
    existing = {t["name"]: t["table_id"] for t in _api("GET", f"/bitable/v1/apps/{token}/tables?page_size=100").get("items", [])}
    cfg.setdefault("tables", {})
    for key, (name, fields) in table_specs().items():
        tid = cfg["tables"].get(key)
        if tid not in existing.values():
            tid = existing.get(name)
        if tid:
            _add_missing_fields(token, tid, fields)
        else:
            tid = _api("POST", f"/bitable/v1/apps/{token}/tables",
                       {"table": {"name": name, "default_view_name": "All", "fields": fields}})["table_id"]
        cfg["tables"][key] = tid
        _save(cfg)
    default = cfg.pop("default_table", "")  # bang trong Lark tao kem Base moi
    if default and default in existing.values() and default not in cfg["tables"].values():
        try:
            _api("DELETE", f"/bitable/v1/apps/{token}/tables/{default}")
        except RuntimeError as e:
            log.warning("Lark Base: không xoá được bảng mặc định (%s)", e)
    _save(cfg)
    return cfg


# ---------------------------------------------------------------- dong du lieu

def _value(v):
    """Gia tri Excel -> gia tri Lark (bo o trong, so giu nguyen, con lai thanh chu)."""
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return round(v, 6)
    return str(v)


def ad_status(a):
    kinds = set((a or {}).get("kinds") or [])
    if not kinds:
        return AD_STATUS_NONE
    if kinds == {"product", "shop"}:
        return "Product + Shop Ads"
    return "Product Ads only" if "product" in kinds else "Shop Ads only"


def build_rows(report, ads_analysis):
    """{khoa bang: [(ten gian, {cot: gia tri})]} cho 1 tuan (chua co Period / Week Start / Updated At)."""
    ad_shops = ads.by_shop(ads_analysis) if ads_analysis and ads_analysis.get("has_sales") else {}
    out = {}
    cols, rows, _ = sales.tracker_table(report, ad_shops)
    names = [en(c[0]) for c in cols]
    out["stores"] = [(r[0], {**dict(zip(names, r)), AD_STATUS: ad_status(ad_shops.get(ads.norm(r[0])))}) for r in rows]
    ad_rows = []
    if ad_shops:
        cols, shops = sales.ads_table(ads_analysis)
        names = [en(c[0]) for c in cols]
        for s, lines, _ in shops:
            for v, is_kw in lines:
                if not is_kw:
                    f = dict(zip(names, v))
                    f["Ad Type"] = AD_TYPE_EN.get(f.get("Ad Type"), f.get("Ad Type"))
                    ad_rows.append((s["shop"], f))
    out["ads"] = ad_rows
    top = []
    for b in sales.top_blocks(report, sales.brand_names(report["all_products"])):
        for i, v in enumerate(b["rows"]):
            top.append((b["shop"], {STORE: b["shop"], "Salesperson": b["saleman"], "Rank": i + 1, "SKU": v[0], "Product": v[1],
                                    "Units": v[2], "Revenue (VND)": v[3], "Brand": v[4], f"Sold ≥ {sales.TOP_QTY}": v[2] >= sales.TOP_QTY}))
    out["top"] = top
    return out


def _records(rows, meta):
    return [{"fields": {k: x for k, x in ((k, _value(v)) for k, v in {**f, **meta}.items()) if x is not None}} for _, f in rows]


def _ids(token, tid, period=None):
    """[(record_id, ten gian)] cua ca bang hoac cua 1 ky."""
    out, page = [], None
    while True:
        body = {"field_names": [STORE]}
        if period:
            body["filter"] = {"conjunction": "and", "conditions": [{"field_name": PERIOD, "operator": "is", "value": [period]}]}
        d = _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/search?page_size=500" + (f"&page_token={page}" if page else ""), body)
        for r in d.get("items") or []:
            s = (r.get("fields") or {}).get(STORE)
            if isinstance(s, list):  # cot chu tra ve dang [{text}]
                s = "".join(x.get("text", "") for x in s if isinstance(x, dict))
            out.append((r["record_id"], s or ""))
        if not d.get("has_more"):
            return out
        page = d.get("page_token")


def _write(token, tid, records, delete_ids):
    for i in range(0, len(delete_ids), BATCH):
        _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/batch_delete", {"records": delete_ids[i:i + BATCH]})
    for i in range(0, len(records), BATCH):
        _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/batch_create", {"records": records[i:i + BATCH]})


def _replace(token, tid, rows, meta, period=None, only=None):
    """Thay dong (cua ky period, cua cac gian trong only neu co) bang rows. Tra ve (so ghi, so xoa)."""
    if only is not None:
        rows = [r for r in rows if ads.norm(r[0]) in only]
    old = [rid for rid, shop in _ids(token, tid, period) if only is None or ads.norm(shop) in only]
    _write(token, tid, _records(rows, meta), old)
    return len(rows), len(old)


def week_of(report):
    """(thu 2, chu nhat) neu ky cua report la tron 1 tuan thu 2 – Chu nhat, nguoc lai loi de hieu."""
    d1, d2 = (datetime.strptime(report[k], "%Y-%m-%d").date() for k in ("from", "to"))
    if d1.weekday() != 0 or (d2 - d1).days != 6:
        raise RuntimeError(f"Lark Base chỉ nhận kỳ trọn 1 tuần thứ 2 – Chủ nhật (đang chọn {d1:%d/%m} – {d2:%d/%m}). "
                           "Bấm “Tuần trước” rồi Lấy dữ liệu, hoặc xuất file Quảng cáo Shopee đúng thứ 2 – Chủ nhật.")
    return d1, d2


def push(report, ads_analysis, shops=None):
    """Day tuan cua report theo quy tac o dau file. shops: chi thay dong cua cac gian nay (None = tat ca).
    Tra ve {url, period, mode: new_week|same_week|older_week, counts, shops}."""
    if not configured():
        raise RuntimeError("Chưa cấu hình LARK_APP_ID / LARK_APP_SECRET trong .env của app đồng bộ")
    d1, d2 = week_of(report)
    with _lock:
        cfg = ensure_base()
        token, t = cfg["app_token"], cfg["tables"]
        week = f"{d1:%Y-%m-%d}"
        latest = cfg.get("latest_week", "")
        period = f"{d1:%d/%m/%Y} - {d2:%d/%m/%Y}"
        meta = {PERIOD: period, WEEK_START: int(datetime(d1.year, d1.month, d1.day, tzinfo=sales.VN).timestamp() * 1000),
                PERIOD_TYPE: "Week", UPDATED: datetime.now(sales.VN).strftime("%d/%m/%Y %H:%M")}
        rows = build_rows(report, ads_analysis)
        mode = "new_week" if week > latest else "same_week" if week == latest else "older_week"
        only = None if mode == "new_week" or not shops else {ads.norm(s) for s in shops}
        counts = {}
        counts[TABLES["history"]] = _replace(token, t["history"], rows["stores"], meta, period, only)[0]
        if mode == "new_week":
            for key, data in (("week_stores", "stores"), ("week_ads", "ads"), ("week_top", "top")):
                old = [rid for rid, _ in _ids(token, t[key])]
                _write(token, t[key], _records(rows[data], meta), old)
                counts[TABLES[key]] = len(rows[data])
            cfg["latest_week"] = week
            _save(cfg)
        elif mode == "same_week":
            for key, data in (("week_stores", "stores"), ("week_ads", "ads"), ("week_top", "top")):
                counts[TABLES[key]] = _replace(token, t[key], rows[data], meta, None, only)[0]
    who = ", ".join(shops) if only is not None else "tất cả gian"
    log.info("Lark Base: tuần %s (%s, %s): %s", period, mode, who, ", ".join(f"{k} {v} dòng" for k, v in counts.items()))
    return {"url": cfg.get("url", ""), "period": period, "mode": mode, "counts": counts, "shops": who}


# ---------------------------------------------------------------- tu dong

def _auto(d1, d2, shops, reason):
    try:
        rep = sales.get_report(d1, d2)
        res = push(rep, ads.analyze(rep["from"], rep["to"], rep), shops)
        log.info("Lark Base tự động (%s): xong tuần %s", reason, res["period"])
    except Exception as e:  # khong lam hong viec khac cua web
        log.warning("Lark Base tự động (%s): %s", reason, e)


def auto_push(start, end, shops=None, reason=""):
    """Chay nen. Chi khi Base da duoc tao (bam nut lan dau) va ky la tron tuan thu 2 – CN. Tra ve ly do bo qua hoac ''."""
    if not configured() or not _load().get("app_token"):
        return "chưa bật Lark Base"
    try:
        d1, d2 = (datetime.strptime(x, "%Y-%m-%d").date() for x in (start, end))
        week_of({"from": start, "to": end})
    except (ValueError, RuntimeError):
        return f"kỳ {start} – {end} không phải tuần thứ 2 – Chủ nhật, không chuyển lên Lark"
    threading.Thread(target=_auto, args=(d1, d2, shops, reason), daemon=True).start()
    return ""


def auto_push_latest(reason):
    """Day lai tuan moi nhat dang co tren Base (sau khi gan SKU / saleman)."""
    w = _load().get("latest_week")
    if w:
        d1 = date.fromisoformat(w)
        auto_push(f"{d1:%Y-%m-%d}", f"{d1 + timedelta(days=6):%Y-%m-%d}", None, reason)


def weekly_loop():
    """Thu 2 tu 8h: day tuan truoc (doanh thu Sapo, cac file QC da co). Chay 1 lan moi tuan, loi thi thu lai sau 15 phut."""
    while True:
        try:
            cfg = _load()
            now = datetime.now(sales.VN)
            monday = now.date() - timedelta(days=now.weekday())
            if configured() and cfg.get("app_token") and now.hour >= 8:
                d1 = monday - timedelta(days=7)
                if cfg.get("auto_week") != f"{d1:%Y-%m-%d}":
                    rep = sales.get_report(d1, d1 + timedelta(days=6), fresh=True)
                    push(rep, ads.analyze(rep["from"], rep["to"], rep))
                    cfg = _load()
                    cfg["auto_week"] = f"{d1:%Y-%m-%d}"
                    _save(cfg)
                    log.info("Lark Base: đã tự chuyển tuần %s", d1)
        except Exception as e:
            log.warning("Lark Base tự động thứ 2: %s", e)
        time.sleep(900)
