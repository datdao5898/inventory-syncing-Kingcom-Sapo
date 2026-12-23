"""File Excel cua tab "Bao cao tuan" (nut Tai Excel trong tab): 1 thang, 4 sheet theo mau "BAO CAO DOANH THU TUAN".

So lieu lay tu weekly.build() nhu giao dien web; cach cong tong, ROAS, % thay doi giong het sales.html (wkSum, wkChange).
Trinh bay dung chung class XL va bieu do tron pies_block cua sales.py. Ngon ngu file: tieng Viet / 中文
(ban dich o xl_lang._WEEKLY; sua chu trong file nay thi nho them ban dich).
"""
import io
import re
import zipfile
from datetime import date

import sales
import weekly
import xl_lang
from sales import BLUE, MONEY, MUTED, NAVY, PCT, RATIO, SLATE, TEAL

CHANGE = '[Color10]"▲ "0%;[Red]"▼ "0%;0%'   # tang xanh, giam do
CHANGE_GREY = '"▲ "0%;"▼ "0%;0%'            # chi phi: tang giam khong phai tot / xau
NO_SALEMAN = "Chưa gán"
SOURCE = {"revenue": "sales", "orders": "sales", "cost": "ads", "gmv": "ads", "conversions": "ads"}
TR = '[>=10000000]#,##0,," tr";[>0]#,##0.0,," tr";0'  # nhan bieu do: trieu dong
TR_ZH = TR.replace(" tr", " 百万")
GREY = "B4B4BB"
# Mau cot: tuan n = mau thu n; saleman = mau theo thu tu ten. Cung bang mau voi web (--c1.. trong sales.html)
SERIES = ["2A78D6", "EB6834", "1BAF7A", "EDA100", "E87BA4", "008300", "6250D6", "E34948"]  # cung thu tu mau voi web
PIE = SERIES + ["0094C6", "B8650A"]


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


def _dm(s, x):
    return f"{date.fromisoformat(s):{'%m/%d' if x.lang == 'zh' else '%d/%m'}}"  # tieng Trung: thang/ngay


def _range(w, x):
    return _dm(w["from"], x) if w["from"] == w["to"] else f"{_dm(w['from'], x)} – {_dm(w['to'], x)}"


def _week(w):
    return f"Tuần {w['n']}" + (" (đang chạy)" if w["running"] else "")


def _color(w):
    return SERIES[(w["n"] - 1) % len(SERIES)]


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


def _cjk(chart, x):
    """File tieng Trung: dat font co chu Han cho ca bieu do; nhan truc ngang khong xoay nghieng."""
    if x.lang != "zh":
        return
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Font, Paragraph, ParagraphProperties, RichTextProperties
    font = Font(typeface=x.font_name)

    def text(**body):
        return RichText(bodyPr=RichTextProperties(**body), p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=900, latin=font, ea=font)), endParaRPr=CharacterProperties())])
    for para in chart.title.tx.rich.p:
        for props in [para.pPr.defRPr] + [run.rPr for run in para.r or []]:
            props.latin = props.ea = font
    if chart.legend:
        chart.legend.txPr = text()
    if hasattr(chart, "x_axis"):
        chart.x_axis.txPr, chart.x_axis.tickLblSkip = text(rot=0), 1  # hien du nhan moi tuan


def _header(ws, x, cols):
    """Dong tieu de cot (dong 4); tieng Trung: don vi trong ngoac xuong dong rieng cho khoi bi cat chu."""
    x.header(ws, 4, cols, height=40)
    if x.lang == "zh":
        for c in ws[4]:
            name, sep, unit = str(c.value or "").replace("\n（", "（").rpartition("（")
            if sep:
                c.value = f"{name}\n（{unit}"


def _title(chart):
    """Co chu tieu de co dinh (ban openpyxl tren server mac dinh rat to) va khong de len bieu do."""
    from openpyxl.drawing.text import CharacterProperties, ParagraphProperties
    chart.title.overlay = False
    for para in chart.title.tx.rich.p:
        para.pPr = ParagraphProperties(defRPr=CharacterProperties(sz=1100, b=True))
        for run in para.r or []:
            run.rPr = CharacterProperties(sz=1100, b=True)


def _bar_chart(ws, x, title, series, cats, anchor, fmt, colors, weeks=None):
    """series: [(ten, Reference gia tri)], truc ngang = tuan. colors: mau tung series; khi co weeks (1 series) thi
    moi cot 1 mau theo tuan, tuan dang chay to soc nhu tren web."""
    from openpyxl.chart import BarChart, Series
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.marker import DataPoint
    from openpyxl.drawing.fill import ColorChoice, PatternFillProperties
    c = BarChart()
    c.type, c.title, c.gapWidth, c.overlap = "col", x.t(title), 60, -5
    c.series = [Series(ref, title=x.t(name)) for name, ref in series]
    c.set_categories(cats)
    for s, color in zip(c.series, colors):
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.noFill = True
        for k, w in enumerate(weeks or []):
            pt, own = DataPoint(idx=k), _color(w)
            if w["running"]:
                pt.graphicalProperties.pattFill = PatternFillProperties(prst="wdUpDiag", fgClr=ColorChoice(srgbClr=own), bgClr=ColorChoice(srgbClr="FFFFFF"))
            else:
                pt.graphicalProperties.solidFill = own
            pt.graphicalProperties.line.noFill = True
            s.dPt.append(pt)
    c.dataLabels = DataLabelList()
    c.dataLabels.showVal, c.dataLabels.numFmt, c.dataLabels.position = True, TR_ZH if fmt == TR and x.lang == "zh" else fmt, "outEnd"
    c.dataLabels.showSerName = c.dataLabels.showCatName = c.dataLabels.showLegendKey = c.dataLabels.showPercent = False
    _title(c)
    if len(series) == 1:
        c.legend = None
    else:
        c.legend.position, c.legend.overlay = "b", False
    c.x_axis.delete, c.y_axis.delete = False, True  # da co nhan so tren cot nen bo truc tung
    c.y_axis.majorGridlines, c.y_axis.scaling.min = None, 0
    _cjk(c, x)
    c.anchor = anchor
    ws.add_chart(c)


# ---------------------------------------------------------------- 4 sheet

def _start(ws, x, title, ncols, r, extra):
    from openpyxl.worksheet.properties import PageSetupProperties
    x.bar(ws, 1, title, ncols)
    y, m = r["month"].split("-")
    x.info(ws, 2, ncols, "Tháng:", f"{y}年{int(m)}月" if x.lang == "zh" else f"{m}/{y}", (f"ĐANG LỌC: {r['filter']}. " if r["filter"] else "") + extra)
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9  # in ra giay A4 ngang, vua 1 trang theo chieu rong
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def dashboard(ws, x, r, rows, scope):
    from openpyxl.chart import Reference
    from openpyxl.chart.marker import DataPoint
    weeks, pick, n = r["weeks"], r["pick"], len(r["pick"])
    part = n < len(weeks)  # chi xuat vai tuan
    cols = [("Tuần", None, 24, "left", NAVY), ("Thời gian", None, 18, "center", NAVY), ("Doanh thu (đ)", MONEY, 18, "right", BLUE),
            ("Tỷ trọng" if part else "Tỷ trọng tháng", PCT, 12, "right", BLUE), ("Số đơn", MONEY, 11, "right", BLUE), ("Đơn từ Ads", MONEY, 11, "right", TEAL),
            ("Doanh thu Ads (đ)", MONEY, 18, "right", TEAL), ("Chi phí Ads (đ)", MONEY, 16, "right", TEAL), ("ROAS (Lần)", RATIO, 11, "right", TEAL),
            ("Số gian có file QC", MONEY, 12, "right", SLATE)]
    _start(ws, x, "BÁO CÁO DOANH THU TUẦN", len(cols), r, scope)
    _header(ws, x, cols)
    month = sum(total(rows, i, "revenue") or 0 for i in pick)
    keys = ("orders", "conversions", "gmv", "cost", "roas")
    for k, i in enumerate(pick):
        w, rev = weeks[i], total(rows, i, "revenue")
        x.row(ws, 5 + k, cols, [_week(w), _range(w, x), rev, rev / month if rev is not None and month else None] + [total(rows, i, key) for key in keys]
              + [sum(1 for s in rows if s["ads"][i])], zebra=k % 2 == 1)
    last = 4 + n
    has_ads = _has_ads(r, rows)  # loc TikTok Shop / thang chua co file QC: de trong, khong ghi 0
    add = lambda k: sum(total(rows, i, k) or 0 for i in pick) if k == "orders" or has_ads else None
    x.row(ws, last + 1, cols, [r["total_label"], "", month, 1 if month else None, add("orders"), add("conversions"),
                               add("gmv"), add("cost"), add("gmv") / add("cost") if add("cost") else None, None], total=True)
    # Dong % so tuan truoc de doc nhanh su thay doi
    x.bar(ws, last + 3, "SO VỚI TUẦN TRƯỚC (theo trung bình mỗi ngày)", len(cols), size=11, height=28)
    k0 = last + 4
    ccols = [c if c[0] in ("Tuần", "Thời gian") else (c[0], CHANGE_GREY if "Chi phí" in c[0] else CHANGE) + c[2:] for c in cols]
    shown = [i for i in pick if i and not weeks[i]["running"]]
    for k, i in enumerate(shown):
        ch = lambda key: change(weeks, rows, i, key)
        x.row(ws, k0 + k, ccols, [f"Tuần {weeks[i]['n']} so với tuần {weeks[i - 1]['n']}", "", ch("revenue"), None] + [ch(key) for key in keys] + [None], zebra=k % 2 == 1)
    r0 = k0 + max(len(shown), 1) + 1

    cats = Reference(ws, min_col=1, min_row=5, max_row=last)
    col = lambda c: [(cols[c - 1][0], Reference(ws, min_col=c, min_row=5, max_row=last))]
    W, H, ROW = 9.5, 7.5, 15 * 2.54 / 72  # cm; 3 bieu do / hang, dong dat cao 15 pt
    per = int(H / ROW) + 2                # so dong Excel cho 1 hang bieu do
    charts = [("Doanh thu theo tuần", 3, TR), ("Số lượng đơn hàng / tuần", 5, "#,##0")]
    if has_ads:
        charts += [("Đơn hàng từ Ads / tuần", 6, "#,##0"), ("Doanh thu Ads / tuần", 7, TR), ("Chi phí Ads / tuần", 8, TR), ("ROAS / tuần", 9, "0.0")]
    for k, (title, c, fmt) in enumerate(charts):
        _bar_chart(ws, x, title, col(c), cats, _anchor(ws, k % 3 * (W + 0.35), r0 + k // 3 * per, W, H), fmt, [SERIES[0]], [weeks[i] for i in pick])
    r2 = r0 + (len(charts) + 2) // 3 * per
    for k in range(r0, r2):
        ws.row_dimensions[k].height = 15
    shops = [(s["shop"] + ("" if s["channel"] == "Shopee" else " (TikTok)"), sum(s["sales"][i]["revenue"] for i in pick if s["sales"][i])) for s in rows]
    end = sales.pies_block(ws, x, r2, [(shops, f"TỶ TRỌNG DOANH THU THÁNG {int(r['month'][5:])}" + (f" ({r['week_text'].upper()})" if part else ""), "Doanh thu (đ)")], [c[2] for c in cols])
    if month:
        pie = ws._charts[-1]
        pie.legend.overlay = False
        _title(pie)
        _cjk(pie, x)
        items = sum(1 for _, v in shops if v > 0)
        for k in range(min(items, 11)):  # 10 gian lon nhat + "Cac gian khac" (xam), cung mau voi web
            pt = DataPoint(idx=k)
            pt.graphicalProperties.solidFill = PIE[k] if k < 10 else GREY
            pt.graphicalProperties.line.solidFill = "FFFFFF"
            pie.series[0].dPt.append(pt)
    notes = ["Tuần tính từ thứ 2 đến Chủ nhật, cắt theo tháng nên cộng các tuần bằng đúng cả tháng.",
             "Doanh thu, số đơn: đơn Sapo theo ngày tạo đơn, không tính đơn huỷ, đã trừ tiền hoàn. Số liệu Ads theo file Quảng cáo Shopee (chưa trừ huỷ, hoàn).",
             "▲▼ tính theo trung bình mỗi ngày vì các tuần có thể khác số ngày; số liệu Ads của dòng tổng chỉ so các gian có file ở cả 2 tuần."]
    if r["filter"]:
        notes.insert(0, f"ĐANG LỌC: {r['filter']}. Tổng và tỷ trọng chỉ tính phần đã chọn" + (": " + ", ".join(s["shop"] for s in rows) if r["shops_cut"] else "") + ".")
    no_sales = [weeks[i] for i in pick if not weeks[i]["sales_at"]]
    if no_sales:
        notes.append("CHƯA LẤY ĐƯỢC doanh thu Sapo: " + ", ".join(f"tuần {w['n']}" for w in no_sales) + " → tổng tháng còn thiếu.")
    for i in pick:  # giong canh bao tren web
        w = weeks[i]
        lack = [s["shop"] for s in rows if not s["ads"][i] and any(a and a["cost"] for a in s["ads"])]
        if lack and not w["running"]:
            notes.append(f"Tuần {w['n']} ({_range(w, x)}): tổng Ads có thể thiếu, chưa có file QC của "
                         + ("gian nào." if not any(s["ads"][i] for s in rows) else ", ".join(lack) + "."))
    x.notes(ws, end + 2, len(cols), notes, "GHI CHÚ:")
    ws.freeze_panes = "B1"
    ws.page_setup.orientation, ws.page_setup.fitToHeight = "portrait", 1  # in gon 1 trang


def _long(ws, x, r, rows, title, cols, line, hint, groups):
    """Bang dai: moi gian x moi tuan 1 dong (loc duoc theo gian / saleman / tuan), cuoi bang la tong tung tuan."""
    w_col = [c[0] for c in cols].index("Tuần")
    _start(ws, x, title, len(cols), r, hint)
    x.groups(ws, 3, groups)
    _header(ws, x, cols)
    k = 5
    for j, s in enumerate(rows):
        for i in r["pick"]:
            x.row(ws, k, cols, line([s], i, s), zebra=j % 2 == 1, height=21, styles={0: {"font": x.font(bold=True)}} if i == r["pick"][0] else {0: {"font": x.font(color=MUTED)}})
            k += 1
    ws.auto_filter.ref = f"A4:{x.col(len(cols))}{max(k - 1, 4)}"
    for i in r["pick"]:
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
        out = head + [_week(weeks[i]), _range(weeks[i], x)]
        for k in ("revenue", "orders", "gmv"):
            out += [total(part, i, k), change(weeks, part, i, k)]
        return out
    _long(ws, x, r, rows, "SO SÁNH DOANH THU THEO GIAN HÀNG", cols, line, "So tuần trước: theo trung bình mỗi ngày. Ô trống ở cột Ads = chưa có file QC tuần đó.",
          [("GIAN HÀNG", 5, NAVY), ("DOANH THU & ĐƠN HÀNG", 4, BLUE), ("SHOPEE ADS", 2, TEAL)])


def ads_sheet(ws, x, r, rows):
    weeks = r["weeks"]
    rows = sorted((s for s in rows if _has_ads(r, [s])), key=lambda s: -sum(s["ads"][i]["cost"] for i in r["pick"] if s["ads"][i]))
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
            return f"File QC kỳ {_dm(a['from'], x)} – {_dm(a['to'], x)}"
        return "" if a["cost"] else "Không phát sinh chi phí"

    def line(part, i, s):
        out = [s["shop"], s["saleman"] or NO_SALEMAN] if s else ["Tổng", ""]
        out += [_week(weeks[i]), _range(weeks[i], x)]
        for k in ("cost", "gmv", "roas"):
            out += [total(part, i, k), change(weeks, part, i, k)]
        return out + [note(i, s)]
    _long(ws, x, r, rows, "SO SÁNH HIỆU QUẢ SHOPEE ADS", cols, line, "ROAS = doanh thu Ads / chi phí Ads. Dòng Tổng chỉ so các gian có file QC ở cả 2 tuần.",
          [("GIAN HÀNG", 4, NAVY), ("HIỆU QUẢ SHOPEE ADS", 6, TEAL), ("", 1, SLATE)])


def saleman_sheet(ws, x, r, rows):
    from openpyxl.chart import Reference
    weeks, pick, n = r["weeks"], r["pick"], len(r["pick"])
    prev = [i for i in pick if i]  # tuan dau thang khong co tuan truoc de so
    names = sorted({s["saleman"] or NO_SALEMAN for s in rows}, key=lambda s: (s == NO_SALEMAN, s.casefold()))
    all_names = sorted({s["saleman"] or NO_SALEMAN for s in r["shops"]}, key=lambda s: (s == NO_SALEMAN, s.casefold()))
    color = {s: GREY if s == NO_SALEMAN or i >= len(SERIES) else SERIES[i] for i, s in enumerate(all_names)}  # mau theo ten, khong doi khi loc san
    head = lambda w: f"Tuần {w['n']}\n{_range(w, x)}"
    cols = [("Saleman", None, 24, "left", NAVY), ("Số gian", MONEY, 10, "right", NAVY)] + [(head(weeks[i]), MONEY, 17, "right", BLUE) for i in pick] + \
           [(r["total_label"].replace(" (", "\n(") + " (đ)", MONEY, 18, "right", BLUE), ("Tỷ trọng", PCT, 11, "right", BLUE)] + \
           [(head(weeks[i]), CHANGE, 14, "right", TEAL) for i in prev]
    _start(ws, x, "DOANH THU THEO SALEMAN / TUẦN", len(cols), r, "Theo Saleman đang gán cho gian hàng trên tool.")
    x.groups(ws, 3, [("SALEMAN", 2, NAVY), ("DOANH THU (đ)", n + 2, BLUE)] + ([("SO VỚI TUẦN TRƯỚC (TB / ngày)", len(prev), TEAL)] if prev else []))
    _header(ws, x, cols)
    month = sum(total(rows, i, "revenue") or 0 for i in pick)

    def line(label, part):
        vals = [total(part, i, "revenue") for i in pick]
        s = sum(v or 0 for v in vals)
        return [label, len(part)] + vals + [s, s / month if month else None] + [change(weeks, part, i, "revenue") for i in prev]
    for k, name in enumerate(names):
        x.row(ws, 5 + k, cols, line(name, [s for s in rows if (s["saleman"] or NO_SALEMAN) == name]), zebra=k % 2 == 1)
    end = 5 + len(names)
    x.row(ws, end, cols, line("Tổng", rows), total=True)
    if names:
        series = [(name, Reference(ws, min_col=3, max_col=2 + n, min_row=5 + k)) for k, name in enumerate(names)]
        _bar_chart(ws, x, "Doanh thu theo Saleman / tuần", series, Reference(ws, min_col=3, max_col=2 + n, min_row=4), _anchor(ws, 0, end + 2, 24, 10.5),
                   TR, [color[s] for s in names])
    ws.freeze_panes = "B5"
    ws.page_setup.fitToHeight = 1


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


SHEETS = ["Dashboard", "Theo gian hàng", "Shopee Ads", "Theo Saleman"]


def _has_ads(r, rows):
    return any(s["ads"][i] for s in rows for i in r["pick"])


def _choose(r, sel):
    """Ap bo loc cua popup vao r, tra ve cac gian duoc chon. Muc nao khong gui len (hoac sai kieu) = lay het."""
    want = {k: set(map(str, sel[k])) for k in ("weeks", "saleman", "shops") if isinstance(sel.get(k), list)}
    channel = sel.get("ch") if sel.get("ch") in sales.CHANNEL_NAMES.values() else ""
    rows = [s for s in r["shops"] if channel in ("", s["channel"]) and ("saleman" not in want or (s["saleman"] or NO_SALEMAN) in want["saleman"])]
    kept = [s for s in rows if "shops" not in want or f"{s['channel']}|{s['shop']}" in want["shops"]]
    weeks = r["weeks"]
    r["pick"] = [i for i, w in enumerate(weeks) if "weeks" not in want or str(w["n"]) in want["weeks"]] or list(range(len(weeks)))
    all_weeks = len(r["pick"]) == len(weeks)
    r["week_text"] = "tuần " + ", ".join(str(weeks[i]["n"]) for i in r["pick"])
    r["total_label"] = ("Cả tháng" if r["month_done"] else "Cả tháng (đến nay)") if all_weeks else "Tổng " + r["week_text"]
    r["shops_cut"] = len(kept) < len(rows)
    r["filter"] = " · ".join(([] if all_weeks else [r["week_text"]])
                             + (["Saleman " + ", ".join(sorted(want["saleman"]))] if "saleman" in want else [])
                             + ([f"{len(kept)}/{len(rows)} gian hàng"] if r["shops_cut"] else []))
    return channel, kept


def to_xlsx(month="", sel=None):
    """-> (ten file, noi dung). sel (tu popup): {"ch": san, "weeks": [so tuan], "saleman": [ten], "shops": ["san|gian"],
    "sheets": [ten sheet], "lang": "vi" | "zh"}; thieu muc nao = lay het muc do."""
    from openpyxl import Workbook
    sel = sel or {}
    r = weekly.build(month)
    channel, rows = _choose(r, sel)
    sheets = [s for s in SHEETS if not isinstance(sel.get("sheets"), list) or s in sel["sheets"]] or SHEETS
    x, wb = sales.XL(sel.get("lang") if isinstance(sel.get("lang"), str) else "vi"), Workbook()
    if x.lang == "zh":
        x.t = xl_lang.weekly_translator(x.t)
    wb.remove(wb.active)
    at = min((r["weeks"][i]["sales_at"] for i in r["pick"] if r["weeks"][i]["sales_at"]), default="")
    scope = f"Sàn: {channel or 'Shopee + TikTok Shop'}. Nguồn: đơn hàng Sapo + file Quảng cáo Shopee." + (f" Lấy lúc {at[11:]} {at[8:10]}/{at[5:7]}/{at[:4]}." if at else "")
    if "Shopee Ads" in sheets and len(sheets) > 1 and not _has_ads(r, rows):  # loc TikTok Shop / chua co file QC -> bo sheet nay
        sheets = [s for s in sheets if s != "Shopee Ads"]
    for name in sheets:
        ws = wb.create_sheet(x.t(name))
        if name == "Dashboard":
            dashboard(ws, x, r, rows, scope)
        else:
            {"Theo gian hàng": shops_sheet, "Shopee Ads": ads_sheet, "Theo Saleman": saleman_sheet}[name](ws, x, r, rows)
    buf = io.BytesIO()
    wb.save(buf)
    suffix = {"Shopee": "_shopee", "TikTok Shop": "_tiktok"}.get(channel, "") + ("_loc" if r["filter"] else "") + ("_zh" if x.lang == "zh" else "")
    return f"bao_cao_doanh_thu_tuan_{r['month']}{suffix}.xlsx", _fix_labels(sales.fix_core_dates(buf.getvalue()))
