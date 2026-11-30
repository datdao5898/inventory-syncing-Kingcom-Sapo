"""Day bao cao Doanh thu san len Lark Base (nut "Chuyen len Lark Base" tren trang Doanh thu san).

- Lan dau: app Lark (LARK_APP_ID / LARK_APP_SECRET trong .env, cung app bao don Haravan) tu tao Base
  "Báo cáo Shopee Ads" gom 3 bang Tong Quan / Chi tiet QC / Top Sell. Chi chia se cho cac email trong
  LARK_BASE_SHARE (khong tu chia se cho group). Thong tin Base luu reports/lark_base.json.
- Moi lan day: xoa cac dong cung "Kỳ báo cáo" roi ghi lai -> day lai cung ky khong bi trung.
- So lieu lay tu cung ham dung cho file Excel (sales.tracker_table / ads_table / top_blocks) nen khop Excel.
  Khong day dong Tong (Base tu cong duoc) va dong tu khoa (tranh cong trung chi phi QC Shop).
"""
import json
import os
import time
from datetime import datetime

import sales
import sync

log = sync.log
BASE_FILE = os.path.join(sync.REPORT_DIR, "lark_base.json")
BASE_NAME = "Báo cáo Shopee Ads"
PERIOD = "Kỳ báo cáo"
PUSHED = "Cập nhật lúc"
BATCH = 500  # Lark: toi da 500 dong moi lan tao / xoa

# Kieu cot Lark Base
TEXT, NUMBER, SELECT, CHECKBOX = 1, 2, 3, 7
# Cot chon nhanh (single select) de loc / nhom tren Base
SELECT_COLS = {"Saleman", "Nền tảng", "Loại hình quảng cáo", "Thương hiệu"}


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
    if name in SELECT_COLS:
        return {"field_name": name, "type": SELECT}
    if fmt is None:
        return {"field_name": name, "type": TEXT}
    formatter = {sales.MONEY: "1,000", sales.RATIO: "0.00"}.get(fmt, "0.00%" if "%" in fmt else "0.00")
    return {"field_name": name, "type": NUMBER, "property": {"formatter": formatter}}


def _with_meta(fields):
    """Cot dau (cot chinh cua Lark) giu nguyen; them Ky bao cao + Cap nhat luc ngay sau."""
    return fields[:1] + [{"field_name": PERIOD, "type": TEXT}] + fields[1:] + [{"field_name": PUSHED, "type": TEXT}]


def table_specs():
    """{khoa: (ten bang, [cot])} - cot lay tu dinh nghia cot Excel de 2 noi giong nhau."""
    tracker_cols, _, _ = sales.tracker_table({"shops": []}, {})
    ads_cols, _ = sales.ads_table({"shops": []})
    top = [{"field_name": "Gian hàng", "type": TEXT}, {"field_name": "Saleman", "type": SELECT},
           {"field_name": "Hạng", "type": NUMBER, "property": {"formatter": "0"}}] + \
          [_field(c[0], c[1]) for c in sales.TOP_COLS] + \
          [{"field_name": f"Bán ≥ {sales.TOP_QTY} cái", "type": CHECKBOX}]
    return {
        "tracker": ("Tổng Quan", _with_meta([_field(c[0], c[1]) for c in tracker_cols])),
        "ads": ("Chi tiết QC", _with_meta([_field(c[0], c[1]) for c in ads_cols])),
        "top": ("Top Sell", _with_meta(top)),
    }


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
    """Chi chia se cho dung cac tai khoan Lark ghi trong LARK_BASE_SHARE (email hoac open_id ou_..., cach nhau dau phay).
    Khong tu chia se cho group / ca cong ty. Ai da chia se thi ghi vao cfg de khong gui thong bao lai."""
    want = [e.strip() for e in os.environ.get("LARK_BASE_SHARE", "").split(",") if e.strip()]
    done = cfg.setdefault("shared", [])
    for email in want:
        if email in done:
            continue
        try:
            _api("POST", f"/drive/v1/permissions/{cfg['app_token']}/members?type=bitable&need_notification=true",
                 {"member_type": "openid" if email.startswith("ou_") else "email", "member_id": email, "perm": "full_access"})
            done.append(email)
            log.info("Lark Base: đã chia sẻ cho %s", email)
        except RuntimeError as e:
            log.warning("Lark Base: chưa chia sẻ được cho %s (%s)", email, e)
    _save(cfg)


def ensure_base():
    """Base + 3 bang, tao khi chua co. Tra ve cfg {app_token, url, tables: {khoa: table_id}}."""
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
    for key, (name, fields) in table_specs().items():
        tid = cfg["tables"].get(key)
        if tid in existing.values():
            _add_missing_fields(token, tid, fields)
            continue
        if name in existing:
            tid = existing[name]
            _add_missing_fields(token, tid, fields)
        else:
            tid = _api("POST", f"/bitable/v1/apps/{token}/tables",
                       {"table": {"name": name, "default_view_name": "Tất cả", "fields": fields}})["table_id"]
        cfg["tables"][key] = tid
        _save(cfg)
    # Base moi co san 1 bang trong -> xoa cho gon (chi bang do tool tao kem Base, khong dung bang nguoi dung them)
    default = cfg.pop("default_table", "")
    if default and default in existing.values() and default not in cfg["tables"].values():
        try:
            _api("DELETE", f"/bitable/v1/apps/{token}/tables/{default}")
        except RuntimeError as e:
            log.warning("Lark Base: không xoá được bảng mặc định (%s)", e)
    _save(cfg)
    return cfg


def _add_missing_fields(token, tid, fields):
    """Cot moi them vao Excel sau nay -> tu them vao bang Lark cu."""
    have = {f["field_name"] for f in _api("GET", f"/bitable/v1/apps/{token}/tables/{tid}/fields?page_size=100").get("items", [])}
    for f in fields:
        if f["field_name"] not in have:
            _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/fields", f)


# ---------------------------------------------------------------- ghi du lieu

def _value(v):
    """Gia tri Excel -> gia tri Lark (bo o trong, so giu nguyen, con lai thanh chu)."""
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return round(v, 6)
    return str(v)


def _record(names, values, period, pushed):
    fields = {n: _value(v) for n, v in zip(names, values)}
    fields[PERIOD], fields[PUSHED] = period, pushed
    return {"fields": {k: v for k, v in fields.items() if v is not None}}


def _replace_period(token, tid, period, records):
    """Xoa dong cung ky roi ghi records. Tra ve so dong da xoa."""
    old, page = [], None
    while True:
        body = {"filter": {"conjunction": "and", "conditions": [{"field_name": PERIOD, "operator": "is", "value": [period]}]},
                "field_names": [PERIOD]}
        d = _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/search?page_size=500"
                 + (f"&page_token={page}" if page else ""), body)
        old += [r["record_id"] for r in d.get("items") or []]
        if not d.get("has_more"):
            break
        page = d.get("page_token")
    for i in range(0, len(old), BATCH):
        _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/batch_delete", {"records": old[i:i + BATCH]})
    for i in range(0, len(records), BATCH):
        _api("POST", f"/bitable/v1/apps/{token}/tables/{tid}/records/batch_create", {"records": records[i:i + BATCH]})
    return len(old)


def push(report, ads_analysis):
    """Day ky cua report len Lark Base. Tra ve {url, period, counts: {bang: so dong}, replaced, no_ads}."""
    import ads
    if not configured():
        raise RuntimeError("Chưa cấu hình LARK_APP_ID / LARK_APP_SECRET trong .env của app đồng bộ")
    cfg = ensure_base()
    token, tables, specs = cfg["app_token"], cfg["tables"], table_specs()
    d1, d2 = (datetime.strptime(report[k], "%Y-%m-%d") for k in ("from", "to"))
    period = f"{d1:%d/%m/%Y} - {d2:%d/%m/%Y}"
    pushed = datetime.now(sales.VN).strftime("%d/%m/%Y %H:%M")
    names = lambda key: [f["field_name"] for f in specs[key][1] if f["field_name"] not in (PERIOD, PUSHED)]
    counts, replaced = {}, 0

    ad_shops = ads.by_shop(ads_analysis) if ads_analysis and ads_analysis.get("has_sales") else {}
    _, rows, _ = sales.tracker_table(report, ad_shops)
    recs = [_record(names("tracker"), r, period, pushed) for r in rows]
    replaced += _replace_period(token, tables["tracker"], period, recs)
    counts[specs["tracker"][0]] = len(recs)

    if ad_shops:
        _, shops = sales.ads_table(ads_analysis)
        recs = [_record(names("ads"), v, period, pushed) for _, lines, _ in shops for v, is_kw in lines if not is_kw]
        replaced += _replace_period(token, tables["ads"], period, recs)
        counts[specs["ads"][0]] = len(recs)

    top_names = names("top")
    recs = []
    for b in sales.top_blocks(report, sales.brand_names(report["all_products"])):
        for i, v in enumerate(b["rows"]):
            recs.append(_record(top_names, [b["shop"], b["saleman"], i + 1, *v, v[2] >= sales.TOP_QTY], period, pushed))
    replaced += _replace_period(token, tables["top"], period, recs)
    counts[specs["top"][0]] = len(recs)

    log.info("Lark Base: đã đẩy kỳ %s (%s)", period, ", ".join(f"{k} {v} dòng" for k, v in counts.items()))
    return {"url": cfg.get("url", ""), "period": period, "counts": counts, "replaced": replaced, "no_ads": not ad_shops}
