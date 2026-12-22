"""File Excel cua tab "Bao cao tuan" (nut Tai Excel trong tab): 1 thang, 4 sheet theo mau "BAO CAO DOANH THU TUAN".

So lieu lay tu weekly.build() nhu giao dien web; cach cong tong, ROAS, % thay doi giong het sales.html (wkSum, wkChange).
Trinh bay dung chung class XL va bieu do tron pies_block cua sales.py. Chi co tieng Viet.
"""
import io
import re
import zipfile
from datetime import date

import sales
import weekly
from sales import BLUE, MONEY, MUTED, NAVY, PCT, RATIO, SLATE, TEAL

CHANGE = '[Color10]"▲ "0%;[Red]"▼ "0%;0%'   # tang xanh, giam do
CHANGE_GREY = '"▲ "0%;"▼ "0%;0%'            # chi phi: tang giam khong phai tot / xau
NO_SALEMAN = "Chưa gán"
SOURCE = {"revenue": "sales", "orders": "sales", "cost": "ads", "gmv": "ads", "conversions": "ads"}
TR = '[>=10000000]#,##0,," tr";[>0]#,##0.0,," tr";0'  # nhan bieu do: trieu dong
BAR, BAR_RUNNING = "3F3F46", "B4B4BB"
SERIES = ["2A78D6", "EB6834", "1BAF7A", "EDA100", "E87BA4", "008300", "6250D6", "E34948"]  # cung thu tu mau voi web


# ---------------------------------------------------------------- cong tong (giong wkSum / wkChange tren web)

def total(rows, i, key):
    """Tong 1 chi so cua nhieu gian trong tuan i; None = chua co so lieu."""
    if key == "roas":
        cost = total(rows, i, "cost")
        return total(rows, i, "gmv") / cost if cost else None
    xs = [s[SOURCE[key]][i] for s in rows if s[SOURCE[key]][i]]
    return sum(x[key] for x in xs) if xs else None


def change(weeks, rows, i, key):
    """Thay doi so voi tuan lien truoc (0.1 = +10%), theo trung binh moi ngay; Ads chi so cac gian co file ca 2 tuan."""
    if not i or weeks[i]["running"]:
        return None
    src = "ads" if key == "roas" else SOURCE[key]
    both = [s for s in rows if s[src][i] and s[src][i - 1]]

    def per_day(j, k):
        return sum(s[src][j][k] / (s["ads"][j]["days"] if src == "ads" else weeks[j]["days"]) for s in both)

    def value(j):
        if key != "roas":
            return per_day(j, key)
        cost = per_day(j, "cost")
        return per_day(j, "gmv") / cost if cost else 0

    now, before = value(i), value(i - 1)
    if not both or not before or (key == "roas" and not per_day(i, "cost")):
        return None
    return round(now / before - 1, 2)  # tron % nhu web (doi duoi 0,5% hien 0%, khong hien mui ten)


def _dm(s):
    return f"{date.fromisoformat(s):%d/%m}"


def _range(w):
    return _dm(w["from"]) if w["from"] == w["to"] else f"{_dm(w['from'])} – {_dm(w['to'])}"


def _week(w):
    return f"Tuần {w['n']}" + (" (đang chạy)" if w["running"] else "")


# ---------------------------------------------------------------- bieu do cot

def _anchor(ws, cm, row, width, height):
    """Neo bieu do cach mep trai cm (theo do rong cot that)."""
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.units import cm_to_EMU
    col = 1
    while True:
        w = sales._col_cm(ws.column_dimensions[get_column_letter(col)].width or 8.43)
        if cm < w:
            break
        cm, col = cm - w, col + 1
    return OneCellAnchor(_from=AnchorMarker(col=col - 1, colOff=cm_to_EMU(cm), row=row - 1),
                         ext=XDRPositiveSize2D(cm_to_EMU(width), cm_to_EMU(height)))


def _bar_chart(ws, title, series, cats, anchor, fmt, colors, running=None):
    """series: [(ten, Reference gia tri)], truc ngang = tuan; running: vi tri tuan dang chay (to nhat, khi chi co 1 series)."""
    from openpyxl.chart import BarChart, Series
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.marker import DataPoint
    c = BarChart()
    c.type, c.title, c.gapWidth, c.overlap = "col", title, 60, -5
    c.series = [Series(ref, title=name) for name, ref in series]
    c.set_categories(cats)
    for s, color in zip(c.series, colors):
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.noFill = True
        if running is not None and len(series) == 1:
            pt = DataPoint(idx=running)
            pt.graphicalProperties.solidFill = BAR_RUNNING
            pt.graphicalProperties.line.noFill = True
            s.dPt.append(pt)
    c.dataLabels = DataLabelList()
    c.dataLabels.showVal, c.dataLabels.numFmt, c.dataLabels.position = True, fmt, "outEnd"
    c.dataLabels.showSerName = c.dataLabels.showCatName = c.dataLabels.showLegendKey = c.dataLabels.showPercent = False
    c.title.overlay = False
    if len(series) == 1:
        c.legend = None
    else:
        c.legend.position, c.legend.overlay = "b", False
    c.x_axis.delete, c.y_axis.delete = False, True  # da co nhan so tren cot nen bo truc tung
    c.y_axis.majorGridlines, c.y_axis.scaling.min = None, 0
    c.anchor = anchor
    ws.add_chart(c)


# ---------------------------------------------------------------- 4 sheet

def _start(ws, x, title, ncols, r, extra):
    from openpyxl.worksheet.properties import PageSetupProperties
    x.bar(ws, 1, title, ncols)
    y, m = r["month"].split("-")
    x.info(ws, 2, ncols, "Tháng:", f"{m}/{y}", extra)
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9  # in ra giay A4 ngang, vua 1 trang theo chieu rong
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def dashboard(ws, x, r, rows, scope):
    from openpyxl.chart import Reference
    weeks, n = r["weeks"], len(r["weeks"])
    cols = [("Tuần", None, 24, "left", NAVY), ("Thời gian", None, 18, "center", NAVY), ("Doanh thu (đ)", MONEY, 18, "right", BLUE),
            ("Tỷ trọng tháng", PCT, 12, "right", BLUE), ("Số đơn", MONEY, 11, "right", BLUE), ("Đơn từ Ads", MONEY, 11, "right", TEAL),
            ("Doanh thu Ads (đ)", MONEY, 18, "right", TEAL), ("Chi phí Ads (đ)", MONEY, 16, "right", TEAL), ("ROAS (Lần)", RATIO, 11, "right", TEAL),
            ("Số gian có file QC", MONEY, 12, "right", SLATE)]
    _start(ws, x, "BÁO CÁO DOANH THU TUẦN", len(cols), r, scope)
    x.header(ws, 4, cols, height=40)
    month = sum(total(rows, i, "revenue") or 0 for i in range(n))
    keys = ("orders", "conversions", "gmv", "cost", "roas")
    for i, w in enumerate(weeks):
        rev = total(rows, i, "revenue")
        x.row(ws, 5 + i, cols, [_week(w), _range(w), rev, rev / month if rev is not None and month else None] + [total(rows, i, k) for k in keys]
              + [sum(1 for s in rows if s["ads"][i])], zebra=i % 2 == 1)
    last = 4 + n
    has_ads = any(any(s["ads"]) for s in rows)  # loc TikTok Shop / thang chua co file QC: de trong, khong ghi 0
    add = lambda k: sum(total(rows, i, k) or 0 for i in range(n)) if k == "orders" or has_ads else None
    x.row(ws, last + 1, cols, ["Cả tháng" if r["month_done"] else "Cả tháng (đến nay)", "", month, 1 if month else None, add("orders"), add("conversions"),
                               add("gmv"), add("cost"), add("gmv") / add("cost") if add("cost") else None, None], total=True)
    # Dong % so tuan truoc de doc nhanh su thay doi
    x.bar(ws, last + 3, "SO VỚI TUẦN TRƯỚC (theo trung bình mỗi ngày)", len(cols), size=11, height=28)
    k0 = last + 4
    ccols = [c if c[0] in ("Tuần", "Thời gian") else (c[0], CHANGE_GREY if "Chi phí" in c[0] else CHANGE) + c[2:] for c in cols]
    shown = [i for i in range(1, n) if not weeks[i]["running"]]
    for k, i in enumerate(shown):
        ch = lambda key: change(weeks, rows, i, key)
        x.row(ws, k0 + k, ccols, [f"Tuần {weeks[i]['n']} so với tuần {weeks[i - 1]['n']}", "", ch("revenue"), None] + [ch(key) for key in keys] + [None], zebra=k % 2 == 1)
    r0 = k0 + max(len(shown), 1) + 1

    cats = Reference(ws, min_col=1, min_row=5, max_row=last)
    col = lambda c: [(cols[c - 1][0], Reference(ws, min_col=c, min_row=5, max_row=last))]
    running = next((i for i, w in enumerate(weeks) if w["running"]), None)
    W, H, ROW = 9.5, 7.5, 15 * 2.54 / 72  # cm; 3 bieu do / hang, dong dat cao 15 pt
    per = int(H / ROW) + 2                # so dong Excel cho 1 hang bieu do
    charts = [("Doanh thu theo tuần", 3, TR), ("Số lượng đơn hàng / tuần", 5, "#,##0")]
    if has_ads:
        charts += [("Đơn hàng từ Ads / tuần", 6, "#,##0"), ("Doanh thu Ads / tuần", 7, TR), ("Chi phí Ads / tuần", 8, TR), ("ROAS / tuần", 9, "0.0")]
    for k, (title, c, fmt) in enumerate(charts):
        _bar_chart(ws, title, col(c), cats, _anchor(ws, k % 3 * (W + 0.35), r0 + k // 3 * per, W, H), fmt, [BAR], running)
    r2 = r0 + (len(charts) + 2) // 3 * per
    for k in range(r0, r2):
        ws.row_dimensions[k].height = 15
    shops = [(s["shop"] + ("" if s["channel"] == "Shopee" else " (TikTok)"), sum(v["revenue"] for v in s["sales"] if v)) for s in rows]
    end = sales.pies_block(ws, x, r2, [(shops, f"TỶ TRỌNG DOANH THU THÁNG {int(r['month'][5:])}", "Doanh thu (đ)")], [c[2] for c in cols])
    if month:
        ws._charts[-1].title.overlay = ws._charts[-1].legend.overlay = False
    notes = ["Tuần tính từ thứ 2 đến Chủ nhật, cắt theo tháng nên cộng các tuần bằng đúng cả tháng.",
             "Doanh thu, số đơn: đơn Sapo theo ngày tạo đơn, không tính đơn huỷ, đã trừ tiền hoàn. Số liệu Ads theo file Quảng cáo Shopee (chưa trừ huỷ, hoàn).",
             "▲▼ tính theo trung bình mỗi ngày vì các tuần có thể khác số ngày; số liệu Ads của dòng tổng chỉ so các gian có file ở cả 2 tuần."]
    no_sales = [w for w in weeks if not w["sales_at"]]
    if no_sales:
        notes.append("CHƯA LẤY ĐƯỢC doanh thu Sapo: " + ", ".join(f"tuần {w['n']}" for w in no_sales) + " → tổng tháng còn thiếu.")
    for i, w in enumerate(weeks):  # giong canh bao tren web
        lack = [s["shop"] for s in rows if not s["ads"][i] and any(a and a["cost"] for a in s["ads"])]
        if lack and not w["running"]:
            notes.append(f"Tuần {w['n']} ({_range(w)}): tổng Ads có thể thiếu, chưa có file QC của "
                         + ("gian nào." if not any(s["ads"][i] for s in rows) else ", ".join(lack) + "."))
    x.notes(ws, end + 2, len(cols), notes, "GHI CHÚ:")
    ws.freeze_panes = "B1"
    ws.page_setup.orientation, ws.page_setup.fitToHeight = "portrait", 1  # in gon 1 trang


def _long(ws, x, r, rows, title, cols, line, hint, groups):
    """Bang dai: moi gian x moi tuan 1 dong (loc duoc theo gian / saleman / tuan), cuoi bang la tong tung tuan."""
    weeks, w_col = r["weeks"], [c[0] for c in cols].index("Tuần")
    _start(ws, x, title, len(cols), r, hint)
    x.groups(ws, 3, groups)
    x.header(ws, 4, cols, height=40)
    k = 5
    for j, s in enumerate(rows):
        for i, w in enumerate(weeks):
            x.row(ws, k, cols, line([s], i, s), zebra=j % 2 == 1, height=21, styles={0: {"font": x.font(bold=True)}} if not i else {0: {"font": x.font(color=MUTED)}})
            k += 1
    ws.auto_filter.ref = f"A4:{x.col(len(cols))}{max(k - 1, 4)}"
    for i, w in enumerate(weeks):
        x.row(ws, k, cols, line(rows, i, None), total=True, height=22)
        k += 1
    ws.freeze_panes = ws.cell(5, w_col + 2)
    ws.print_title_rows = "3:4"


def shops_sheet(ws, x, r, rows):
    weeks = r["weeks"]
    cols = [("Gian hàng", None, 26, "left", NAVY), ("Sàn", None, 13, "center", NAVY), ("Saleman", None, 13, "center", NAVY), ("Tuần", None, 20, "center", NAVY),
            ("Thời gian", None, 16, "center", NAVY), ("Doanh thu (đ)", MONEY, 17, "right", BLUE), ("So tuần trước", CHANGE, 11, "right", BLUE),
            ("Số đơn", MONEY, 10, "right", BLUE), ("So tuần trước", CHANGE, 11, "right", BLUE),
            ("Doanh thu từ Ads (đ)", MONEY, 17, "right", TEAL), ("So tuần trước", CHANGE, 11, "right", TEAL)]

    def line(part, i, s):
        head = [s["shop"], s["channel"], s["saleman"] or NO_SALEMAN] if s else ["Tổng", "", ""]
        out = head + [_week(weeks[i]), _range(weeks[i])]
        for k in ("revenue", "orders", "gmv"):
            out += [total(part, i, k), change(weeks, part, i, k)]
        return out
    _long(ws, x, r, rows, "SO SÁNH DOANH THU THEO GIAN HÀNG", cols, line, "So tuần trước: theo trung bình mỗi ngày. Ô trống ở cột Ads = chưa có file QC tuần đó.",
          [("GIAN HÀNG", 5, NAVY), ("DOANH THU & ĐƠN HÀNG", 4, BLUE), ("SHOPEE ADS", 2, TEAL)])


def ads_sheet(ws, x, r, rows):
    weeks = r["weeks"]
    rows = sorted((s for s in rows if any(s["ads"])), key=lambda s: -sum(a["cost"] for a in s["ads"] if a))
    cols = [("Gian hàng", None, 26, "left", NAVY), ("Saleman", None, 13, "center", NAVY), ("Tuần", None, 20, "center", NAVY), ("Thời gian", None, 16, "center", NAVY),
            ("Chi phí Ads (đ)", MONEY, 16, "right", TEAL), ("So tuần trước", CHANGE_GREY, 11, "right", TEAL),
            ("Doanh thu Shopee Ads (đ)", MONEY, 18, "right", TEAL), ("So tuần trước", CHANGE, 11, "right", TEAL),
            ("ROAS (Lần)", RATIO, 10, "right", TEAL), ("So tuần trước", CHANGE, 11, "right", TEAL), ("Ghi chú", None, 30, "left", SLATE)]

    def note(i, s):
        if not s:
            have = sum(1 for q in rows if q["ads"][i])
            return f"{have}/{len(rows)} gian có file QC"
        a = s["ads"][i]
        if not a:
            return "" if weeks[i]["running"] else "Chưa có file QC"
        if not a["exact"]:
            return f"File QC kỳ {_dm(a['from'])} – {_dm(a['to'])}"
        return "" if a["cost"] else "Không phát sinh chi phí"

    def line(part, i, s):
        out = [s["shop"], s["saleman"] or NO_SALEMAN] if s else ["Tổng", ""]
        out += [_week(weeks[i]), _range(weeks[i])]
        for k in ("cost", "gmv", "roas"):
            out += [total(part, i, k), change(weeks, part, i, k)]
        return out + [note(i, s)]
    _long(ws, x, r, rows, "SO SÁNH HIỆU QUẢ SHOPEE ADS", cols, line, "ROAS = doanh thu Ads / chi phí Ads. Dòng Tổng chỉ so các gian có file QC ở cả 2 tuần.",
          [("GIAN HÀNG", 4, NAVY), ("HIỆU QUẢ SHOPEE ADS", 6, TEAL), ("", 1, SLATE)])


def saleman_sheet(ws, x, r, rows):
    from openpyxl.chart import Reference
    weeks, n = r["weeks"], len(r["weeks"])
    names = sorted({s["saleman"] or NO_SALEMAN for s in rows}, key=lambda s: (s == NO_SALEMAN, s.casefold()))
    all_names = sorted({s["saleman"] or NO_SALEMAN for s in r["shops"]}, key=lambda s: (s == NO_SALEMAN, s.casefold()))
    color = {s: BAR_RUNNING if s == NO_SALEMAN or i >= len(SERIES) else SERIES[i] for i, s in enumerate(all_names)}  # mau theo ten, khong doi khi loc san
    head = lambda w: f"Tuần {w['n']}\n{_range(w)}"
    cols = [("Saleman", None, 24, "left", NAVY), ("Số gian", MONEY, 10, "right", NAVY)] + [(head(w), MONEY, 17, "right", BLUE) for w in weeks] + \
           [("Cả tháng (đ)" if r["month_done"] else "Cả tháng (đ)\nđến nay", MONEY, 18, "right", BLUE), ("Tỷ trọng", PCT, 11, "right", BLUE)] + \
           [(head(w), CHANGE, 14, "right", TEAL) for w in weeks[1:]]
    _start(ws, x, "DOANH THU THEO SALEMAN / TUẦN", len(cols), r, "Theo Saleman đang gán cho gian hàng trên tool.")
    x.groups(ws, 3, [("SALEMAN", 2, NAVY), ("DOANH THU (đ)", n + 2, BLUE)] + ([("SO VỚI TUẦN TRƯỚC (TB / ngày)", n - 1, TEAL)] if n > 1 else []))
    x.header(ws, 4, cols, height=40)
    month = sum(total(rows, i, "revenue") or 0 for i in range(n))

    def line(label, part):
        vals = [total(part, i, "revenue") for i in range(n)]
        s = sum(v or 0 for v in vals)
        return [label, len(part)] + vals + [s, s / month if month else None] + [change(weeks, part, i, "revenue") for i in range(1, n)]
    for k, name in enumerate(names):
        x.row(ws, 5 + k, cols, line(name, [s for s in rows if (s["saleman"] or NO_SALEMAN) == name]), zebra=k % 2 == 1)
    end = 5 + len(names)
    x.row(ws, end, cols, line("Tổng", rows), total=True)
    if names:
        series = [(name, Reference(ws, min_col=3, max_col=2 + n, min_row=5 + k)) for k, name in enumerate(names)]
        _bar_chart(ws, "Doanh thu theo Saleman / tuần", series, Reference(ws, min_col=3, max_col=2 + n, min_row=4), _anchor(ws, 0, end + 2, 24, 10.5),
                   TR, [color[s] for s in names])
    ws.freeze_panes = "B5"


def _fix_labels(data):
    """openpyxl ghi dinh dang nhan bieu do thieu sourceLinked -> Excel bo qua va lay dinh dang cua o. Them sourceLinked="0"."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            raw = src.read(item.filename)
            if item.filename.startswith("xl/charts/chart"):
                raw = re.sub(rb'(<(?:\w+:)?numFmt formatCode="[^"]*")\s*/>', rb'\1 sourceLinked="0"/>', raw)
            dst.writestr(item, raw)
    return out.getvalue()


def to_xlsx(month="", channel=""):
    """-> (ten file, noi dung). channel: '' = tat ca san, hoac 'Shopee' / 'TikTok Shop' (theo nut loc tren web)."""
    from openpyxl import Workbook
    r = weekly.build(month)
    rows = [s for s in r["shops"] if channel in ("", s["channel"])]
    x, wb = sales.XL(), Workbook()
    wb.remove(wb.active)
    at = min((w["sales_at"] for w in r["weeks"] if w["sales_at"]), default="")
    scope = f"Sàn: {channel or 'Shopee + TikTok Shop'}. Nguồn: đơn hàng Sapo + file Quảng cáo Shopee." + (f" Lấy lúc {at[11:]} {at[8:10]}/{at[5:7]}/{at[:4]}." if at else "")
    dashboard(wb.create_sheet("Dashboard"), x, r, rows, scope)
    shops_sheet(wb.create_sheet("Theo gian hàng"), x, r, rows)
    if any(any(s["ads"]) for s in rows):  # loc TikTok Shop / thang chua co file QC -> bo sheet nay
        ads_sheet(wb.create_sheet("Shopee Ads"), x, r, rows)
    saleman_sheet(wb.create_sheet("Theo Saleman"), x, r, rows)
    buf = io.BytesIO()
    wb.save(buf)
    suffix = {"Shopee": "_shopee", "TikTok Shop": "_tiktok"}.get(channel, "")
    return f"bao_cao_doanh_thu_tuan_{r['month']}{suffix}.xlsx", _fix_labels(sales.fix_core_dates(buf.getvalue()))
