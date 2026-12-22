"""Bao cao doanh thu tuan (tab "Bao cao tuan" o trang Doanh thu san): cac tuan trong 1 thang.

- Tuan = thu 2 - CN, cat theo thang: thang 12/2026 co 01-06, 07-13, 14-20, 21-27, 28-31 -> cong cac tuan = dung ca thang.
- Doanh thu, so don: don hang Sapo (cung cach tinh voi sales.get_report). Moi lan lay 1 tuan thi luu tong tung gian vao
  reports/weekly_sales.json, lan sau mo len co ngay; tuan chua co / lay luc chua het tuan thi web.py lay bo sung.
- Chi phi, doanh thu, don tu Ads: cong tu file QC Shopee da tai len (ads.uploads). File khong trung khit tuan (vd 07-14/12)
  van dung neu gian do khong co file dung tuan, va danh dau exact=False de giao dien canh bao.
"""
import json
import os
import threading
from datetime import date, datetime, timedelta

import ads
import sales
import sync

SALES_FILE = os.path.join(sync.REPORT_DIR, "weekly_sales.json")
RUNNING_REFRESH = 3600       # giay: tuan dang chay lay lai neu so da cu hon muc nay
MIN_DAYS, MAX_DAYS = 4, 8    # file QC khong trung tuan: chi nhan ky dai khoang 1 tuan (bo file ca thang, file 1-3 ngay)
_lock = threading.Lock()


def _d(s):
    return date.fromisoformat(s)


def _days(start, end):
    return (_d(end) - _d(start)).days + 1


def month_weeks(month):
    """'2026-12' -> [('2026-12-01', '2026-12-06'), ('2026-12-07', '2026-12-13'), ...]"""
    d = _d(month + "-01")
    last = (d + timedelta(days=32)).replace(day=1) - timedelta(days=1)
    out = []
    while d <= last:
        end = min(d + timedelta(days=6 - d.weekday()), last)
        out.append((d.isoformat(), end.isoformat()))
        d = end + timedelta(days=1)
    return out


# ---------------------------------------------------------------- doanh thu Sapo da luu

def _load():
    try:
        with open(SALES_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_sales(report):
    """Goi sau moi lan sales.get_report: neu ky la dung 1 tuan trong thang thi luu tong tung gian."""
    start, end = report["from"], report["to"]
    if (start, end) not in month_weeks(start[:7]):
        return
    with _lock:
        store = _load()
        store[f"{start}_{end}"] = {"generated_at": report["generated_at"],
                                   "shops": [{k: r.get(k) for k in ("channel", "shop", "shop_id", "orders", "revenue")} for r in report["shops"]]}
        os.makedirs(os.path.dirname(SALES_FILE), exist_ok=True)
        tmp = SALES_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(store, f, ensure_ascii=False)
        os.replace(tmp, SALES_FILE)


def _needs_fetch(saved, start, end, now):
    if start > f"{now:%Y-%m-%d}":
        return False                                   # tuan chua toi
    if not saved:
        return True
    if saved["generated_at"][:10] > end:
        return False                                   # lay sau khi tuan ket thuc -> du don
    age = now - datetime.strptime(saved["generated_at"], "%Y-%m-%d %H:%M").replace(tzinfo=sales.VN)
    return age.total_seconds() > RUNNING_REFRESH


# ---------------------------------------------------------------- file QC theo tuan

def _ads_by_week(weeks):
    """([{ma gian: so lieu QC}] theo tung tuan, [(tu, den)] cac ky bo qua vi khong phai 1 tuan)."""
    found, ignored = [{} for _ in weeks], set()
    for u in ads.uploads():
        start, end = u["from"], u["to"]
        n = _days(start, end)
        mid = (_d(start) + timedelta(days=(n - 1) // 2)).isoformat()  # tuan chua ngay giua ky
        i = next((i for i, (f, t) in enumerate(weeks) if f <= mid <= t), None)
        if i is None:
            continue
        if (start, end) != weeks[i] and not MIN_DAYS <= n <= MAX_DAYS:
            ignored.add((start, end))
            continue
        key = str(u.get("seller_id") or "").strip() or ads.norm(u["shop"])  # ma Nguoi ban: gian doi ten van la 1 gian
        found[i].setdefault(key, {}).setdefault((start, end), []).append(u)
    out = []
    for i, shops in enumerate(found):
        row = {}
        for key, periods in shops.items():
            # 1 gian co nhieu ky trong cung tuan -> ky trung khit tuan, roi ky co so ngay gan nhat, roi file tai len sau
            best = max(periods, key=lambda p: (p == weeks[i], -abs(_days(*p) - _days(*weeks[i])), max(u["uploaded_at"] for u in periods[p])))
            files = periods[best]
            total = lambda f: sum(c.get(f, 0) for u in files for c in u["campaigns"])
            row[key] = {"shop": files[-1]["shop"], "from": best[0], "to": best[1], "days": _days(*best), "exact": best == weeks[i],
                        "kinds": sorted(u["kind"] for u in files), "cost": total("cost"), "gmv": total("gmv"), "conversions": total("conversions")}
        out.append(row)
    return out, sorted(ignored)


# ---------------------------------------------------------------- bao cao

def months():
    """Cac thang chon duoc: tu thang co file QC dau tien den thang nay, moi nhat truoc."""
    d = datetime.now(sales.VN).date().replace(day=1)
    first = min([u["from"][:7] for u in ads.uploads()] + [f"{d - timedelta(days=1):%Y-%m}"])
    out = []
    while f"{d:%Y-%m}" >= first:
        out.append(f"{d:%Y-%m}")
        d = (d - timedelta(days=1)).replace(day=1)
    return out


def build(month=""):
    """So lieu tho theo gian x tuan; giao dien tu cong tong, ROAS, saleman, % thay doi."""
    choices = months()
    if month not in choices:
        month = choices[0]
    now = datetime.now(sales.VN)
    today, store = f"{now:%Y-%m-%d}", _load()
    weeks = [w for w in month_weeks(month) if w[0] <= today]
    saved = [store.get(f"{f}_{t}") for f, t in weeks]
    ad_weeks, ignored = _ads_by_week(weeks)
    shops, by_name = {}, {}

    def shop(channel, ident, name):
        key = (channel, ident)
        if key not in shops and (channel, ads.norm(name)) in by_name:
            key = by_name[(channel, ads.norm(name))]    # ben Sapo thieu ma gian -> ghep theo ten
        s = shops.setdefault(key, {"channel": channel, "sales": [None] * len(weeks), "ads": [None] * len(weeks)})
        s["shop"] = name                                 # tuan sau ghi de -> ten moi nhat
        by_name[(channel, ads.norm(name))] = key
        return s

    for i, sv in enumerate(saved):
        for r in (sv or {}).get("shops", []):
            shop(r["channel"], r.get("shop_id") or ads.norm(r["shop"]), r["shop"])["sales"][i] = {"revenue": r["revenue"], "orders": r["orders"]}
    for i, row in enumerate(ad_weeks):
        for key, a in row.items():
            shop("Shopee", key, a.pop("shop"))["ads"][i] = a
    sm, rows = ads.salesmen(), []
    for s in shops.values():
        for i, sv in enumerate(saved):
            if sv and s["sales"][i] is None:
                s["sales"][i] = {"revenue": 0, "orders": 0}  # tuan da lay ma gian khong co don
        if any(x and x["orders"] for x in s["sales"]) or any(s["ads"]):
            rows.append(s | {"saleman": ads.salesman_of(s["shop"], sm)})
    rows.sort(key=lambda s: -sum(x["revenue"] for x in s["sales"] if x))
    return {"months": choices, "month": month, "shops": rows,
            "weeks": [{"n": i + 1, "from": f, "to": t, "days": _days(f, t), "running": t >= today, "sales_at": sv["generated_at"] if sv else None}
                      for i, ((f, t), sv) in enumerate(zip(weeks, saved))],
            "month_done": month_weeks(month)[-1][1] < today,
            "missing": [w for w, sv in zip(weeks, saved) if _needs_fetch(sv, *w, now)],
            "ignored": [{"from": f, "to": t} for f, t in ignored]}


def periods(month, missing_only=True):
    """Cac tuan can lay doanh thu Sapo -> [(date, date)]."""
    r = build(month)
    todo = r["missing"] if missing_only else [(w["from"], w["to"]) for w in r["weeks"]]
    return [(_d(f), _d(t)) for f, t in todo]
