"""Ngon ngu file Excel doanh thu san: tieng Viet (mac dinh) hoac tieng Trung gian the (zh).

Chi dich chu co dinh cua file (ten sheet, tieu de, nhom cot, ten cot, chu thich, nhan dong, cau danh gia tu dong).
Ten gian hang, ten san pham, SKU, ten saleman, ten chien dich giu nguyen.
Lark Base khong dung module nay.
"""

import re

LANGS = {"vi": "Tiếng Việt", "zh": "中文"}


def _exact(top_qty, T):
    """Chu khop nguyen van -> tieng Trung."""
    return {
        # ten sheet
        "Tổng Quan": "总览", "Đánh giá": "评估", "Chi Tiết": "广告明细", "Top Sell": "畅销榜",
        "Thương hiệu": "品牌", "Ghi chú": "备注",
        # tieu de / thanh / nhom cot
        "TỔNG DOANH THU CÁC SÀN THƯƠNG MẠI ĐIỆN TỬ": "电商平台总营业额",
        "ĐÁNH GIÁ – CÁC GIAN SHOPEE": "评估 – SHOPEE 店铺",
        "CHI TIẾT CHIẾN DỊCH QUẢNG CÁO": "广告活动明细",
        "THƯƠNG HIỆU BÁN CHẠY": "畅销品牌",
        "THÔNG TIN GIAN HÀNG": "店铺信息", "HIỆU QUẢ KINH DOANH TỔNG": "整体经营效果",
        "HIỆU QUẢ SHOPEE ADS (QUẢNG CÁO)": "SHOPEE 广告效果", "CHI TIẾT BỔ SUNG (TOOL)": "补充明细（工具）",
        "CHÚ THÍCH CÔNG THỨC & CHỈ SỐ:": "公式与指标说明：", "GHI CHÚ:": "备注：",
        "TỶ TRỌNG DOANH THU THEO GIAN HÀNG": "各店铺营业额占比",
        "TỶ TRỌNG CHI PHÍ QUẢNG CÁO THEO GIAN HÀNG": "各店铺广告费用占比",
        "TỶ TRỌNG DOANH SỐ TỪ QUẢNG CÁO THEO GIAN HÀNG": "各店铺广告销售额占比",
        "TỶ TRỌNG SỐ LƯỢNG BÁN THEO THƯƠNG HIỆU": "各品牌销量占比",
        "TỶ TRỌNG DOANH THU THEO THƯƠNG HIỆU": "各品牌营业额占比",
        "Các thương hiệu khác": "其他品牌",
        "Kỳ báo cáo (Tuần):": "报告周期（周）：", "Kỳ báo cáo:": "报告周期：", "Thời gian:": "时间：",
        "Nguồn: đơn hàng Sapo (không tính đơn huỷ, đã trừ tiền hoàn) + file Quảng cáo Shopee cùng kỳ. Chỉ gian Shopee.":
            "数据来源：Sapo 订单（不含已取消订单，已扣除退款）+ 同期 Shopee 广告文件。仅含 Shopee 店铺。",
        "Cột tiêu đề xanh ngọc (từ “Đơn từ QC” trở đi): chỉ số bổ sung của tool (tính cả chuyển đổi gián tiếp, ghép doanh thu Sapo).":
            "青色表头列（从“广告订单（总）”起）：工具补充指标（含间接转化，并匹配 Sapo 营业额）。",
        # cot Tong Quan / Chi Tiet Bo Sung
        "Gian hàng": "店铺", "Saleman": "销售负责人", "Nền tảng": "平台", "Tổng số đơn": "总订单数",
        "Doanh thu gian hàng (đ)": "店铺营业额（越南盾）", "AOV (gian hàng)": "客单价 AOV（店铺）",
        "Chi phí quảng cáo (đ)": "广告费用（越南盾）", "Đơn hàng từ Ads": "广告订单数",
        "Doanh thu từ Shopee Ads (VNĐ)": "Shopee 广告销售额（越南盾）", "CPO": "CPO（单均广告成本）",
        "Tỷ trọng đơn hàng từ Ads": "广告订单占比", "Tỷ trọng DT Ads (%)": "广告销售额占比（%）",
        "ROAS (Lần)": "ROAS（倍）",
        "Chi phí QC Sản phẩm (đ)": "商品广告费用（越南盾）", "Chi phí QC Shop (đ)": "店铺广告费用（越南盾）",
        "Lượt hiển thị": "曝光量", "Lượt click": "点击量",
        "Doanh thu Sapo SP chạy QC (đ)": "投放商品 Sapo 营业额（越南盾）", "TACOS SP chạy QC": "投放商品 TACOS",
        "Bán chạy nhất (số lượng)": "最畅销商品（按数量）", "Thương hiệu bán chạy (số lượng)": "畅销品牌（按数量）",
        f"Số SP bán ≥ {top_qty} cái": f"销量 ≥ {top_qty} 件的商品数", "Đánh giá tự động": "自动评估",
        # cot Chi Tiet
        "Loại hình quảng cáo": "广告类型", "Tên chiến dịch": "广告活动名称", "Sản phẩm đã bán": "已售商品数",
        "Doanh số": "销售额", "Chi phí": "费用", "Số lượt xem": "浏览量", "Số lượt click": "点击量",
        "Tỷ Lệ Click": "点击率", "Thêm vào giỏ hàng": "加入购物车", "Tỷ lệ Thêm vào giỏ hàng": "加购率",
        "Lượt chuyển đổi trực tiếp": "直接转化数", "Tỷ lệ chuyển đổi trực tiếp": "直接转化率",
        "Chi phí cho mỗi lượt chuyển đổi trực tiếp": "每次直接转化成本", "ROAS trực tiếp": "直接 ROAS",
        "ACOS trực tiếp": "直接 ACOS", "Đơn từ QC (tổng)": "广告订单（总）",
        # cot Top Sell / Thuong hieu / bieu do
        "Tên Sản Phẩm": "商品名称", "Số Lượng": "数量", "Doanh Thu": "营业额", "Hạng": "排名", "Số lượng": "数量",
        "Doanh thu (đ)": "营业额（越南盾）", "Số sản phẩm": "商品数", "Tỷ trọng": "占比",
        "Chi phí QC (đ)": "广告费用（越南盾）", "Doanh số QC (đ)": "广告销售额（越南盾）",
        # nhan dong
        "Tổng": "合计", "Các gian khác": "其他店铺", "Khác": "其他", "TẤT CẢ GIAN SHOPEE": "全部 SHOPEE 店铺",
        "Hiển thị sản phẩm": "商品广告", "Quảng cáo Shop": "店铺广告", "(cả gian)": "（全店）",
        "Chưa có file Quảng cáo Shopee cùng kỳ": "尚无同期 Shopee 广告文件",
        "Không có sản phẩm bán ra trong kỳ": "本期无商品售出",
        "Không có dữ liệu cho các sheet đã chọn (sheet Chi Tiết cần file Quảng cáo Shopee cùng kỳ).":
            "所选工作表没有数据（“广告明细”需要同期 Shopee 广告文件）。",
        # chu thich Tong Quan
        "Giá trị đơn hàng bình quân (AOV) = Tổng doanh thu / Số lượng đơn hàng.": "客单价（AOV）= 总营业额 / 订单数。",
        "ROAS (Return on Ad Spend) = Doanh thu từ Shopee Ads / Ngân sách quảng cáo (chỉ số càng cao càng tốt).":
            "ROAS（广告支出回报率）= Shopee 广告销售额 / 广告预算（越高越好）。",
        "ACOS (Advertising Cost of Sales) = Chi phí quảng cáo / Doanh thu từ Shopee Ads (chỉ số càng thấp càng tốt).":
            "ACOS（广告销售成本比）= 广告费用 / Shopee 广告销售额（越低越好）。",
        "Tỷ trọng DT Ads (%) = Doanh thu từ Shopee Ads / Tổng doanh thu toàn gian hàng.  Tỷ trọng đơn hàng từ Ads = Đơn hàng từ Ads / Tổng số đơn.":
            "广告销售额占比（%）= Shopee 广告销售额 / 店铺总营业额。  广告订单占比 = 广告订单数 / 总订单数。",
        "CPO (Cost Per Order) – chi phí quảng cáo trên mỗi đơn hàng = Tổng chi phí Shopee Ads / Số đơn hàng từ Ads.":
            "CPO（单均广告成本）= Shopee 广告总费用 / 广告订单数。",
        "TACOS (Total Advertising Cost Of Sales) = Chi phí Shopee Ads / Tổng doanh thu gian hàng.":
            "TACOS（总广告销售成本比）= Shopee 广告费用 / 店铺总营业额。",
        "Doanh thu, số đơn: đơn Sapo, không tính đơn huỷ, đã trừ tiền hoàn. Số liệu quảng cáo theo file Shopee (chưa trừ huỷ, hoàn).":
            "营业额、订单数：来自 Sapo 订单，不含已取消订单，已扣除退款。广告数据来自 Shopee 文件（未扣除取消、退款）。",
        "Dòng Tổng: các tỷ lệ quảng cáo chỉ tính trên những gian đã có file Quảng cáo Shopee cùng kỳ.":
            "合计行：广告相关比率仅统计已上传同期 Shopee 广告文件的店铺。",
        "Các chỉ số bổ sung của tool (chi phí QC Sản phẩm / Shop, hiển thị, click, CTR, CR, TACOS SP chạy QC, bán chạy, đánh giá tự động): xem sheet “Đánh giá”.":
            "工具补充指标（商品/店铺广告费用、曝光、点击、CTR、CR、投放商品 TACOS、畅销、自动评估）：见“评估”工作表。",
        # chu thich Chi Tiet Bo Sung
        "Chi phí QC Sản phẩm / Shop: tách theo 2 loại file Quảng cáo Shopee (Quảng cáo Sản phẩm, Quảng cáo Shop).":
            "商品/店铺广告费用：按 Shopee 两类广告文件（商品广告、店铺广告）分别统计。",
        "CTR = Lượt click / Lượt hiển thị.  CR = Đơn hàng từ Ads / Lượt click.": "CTR = 点击量 / 曝光量。  CR = 广告订单数 / 点击量。",
        "TACOS SP chạy QC = chi phí QC Sản phẩm / doanh thu Sapo của các SP chạy QC (công thức Yu, tốt 8–12%; dùng cho đánh giá tự động).":
            "投放商品 TACOS = 商品广告费用 / 投放广告商品的 Sapo 营业额（Yu 的公式，理想 8–12%；用于自动评估）。",
        f"Bán chạy nhất, thương hiệu bán chạy: xếp theo số lượng bán (không tính đơn huỷ, đã trừ hoàn). Số SP bán ≥ {top_qty} cái: số sản phẩm đạt mốc trong kỳ.":
            f"最畅销商品、畅销品牌：按销量排序（不含已取消订单，已扣除退款）。销量 ≥ {top_qty} 件的商品数：本期达到该销量的商品数量。",
        "Đánh giá tự động: theo ngưỡng TACOS, ROAS, CTR, CR (xem trang Doanh thu sàn).":
            "自动评估：依据 TACOS、ROAS、CTR、CR 阈值（见“平台营业额”页面）。",
        # chu thich Chi Tiet
        "Tỷ Lệ Click = số lượt click / số lượt xem.  Tỷ lệ thêm vào giỏ hàng = thêm vào giỏ / số lượt click.":
            "点击率 = 点击量 / 浏览量。  加购率 = 加入购物车 / 点击量。",
        "Lượt chuyển đổi trực tiếp = đơn của chính sản phẩm được quảng cáo.  Tỷ lệ chuyển đổi trực tiếp = lượt chuyển đổi trực tiếp / số lượt click.":
            "直接转化数 = 被推广商品本身的订单。  直接转化率 = 直接转化数 / 点击量。",
        "Chi phí cho mỗi lượt chuyển đổi trực tiếp = chi phí / lượt chuyển đổi trực tiếp.  ROAS trực tiếp = doanh số trực tiếp / chi phí.  ACOS trực tiếp = chi phí / doanh số trực tiếp.":
            "每次直接转化成本 = 费用 / 直接转化数。  直接 ROAS = 直接销售额 / 费用。  直接 ACOS = 费用 / 直接销售额。",
        "Đơn từ QC (tổng), CR, ROAS, ACOS: tính cả chuyển đổi gián tiếp (khách bấm QC rồi mua sản phẩm khác của gian).":
            "广告订单（总）、CR、ROAS、ACOS：包含间接转化（顾客点击广告后购买了店铺的其他商品）。",
        f"TACOS = chi phí QC / doanh thu Sapo của SKU đã gán (tốt: {T['tacos_low']:g}–{T['tacos_high']:g}%); riêng Quảng cáo Shop chia cho doanh thu cả gian.":
            f"TACOS = 广告费用 / 已匹配 SKU 的 Sapo 营业额（理想：{T['tacos_low']:g}–{T['tacos_high']:g}%）；店铺广告按全店营业额计算。",
        "Doanh số QC lấy theo Shopee (chưa trừ huỷ, hoàn); doanh thu Sapo đã trừ.":
            "广告销售额以 Shopee 为准（未扣除取消、退款）；Sapo 营业额已扣除。",
        # Top Sell / Thuong hieu
        f"In đậm: sản phẩm bán ≥ {top_qty} cái trong kỳ. Xếp theo số lượng bán (không tính đơn huỷ, đã trừ hoàn).":
            f"加粗：本期销量 ≥ {top_qty} 件的商品。按销量排序（不含已取消订单，已扣除退款）。",
        "Xếp theo số lượng bán. Thương hiệu lấy theo chữ đầu tên sản phẩm (gộp các cách viết sai).":
            "按销量排序。品牌取自商品名称的第一个词（已合并错误拼写）。",
    }


# Chu ghep (co so lieu / ten gian) va cau danh gia tu dong (ads.flags): thay tung doan, theo thu tu
_PATTERNS = [
    (r"^TOP (\d+) SẢN PHẨM BÁN CHẠY", r"销量前 \1 名商品"),
    (r"  ·  Saleman: ", "  ·  销售负责人："),
    (r"^Tổng gian hàng", "店铺合计"),
    (r"^Tổng (?=\S)", "合计 "),
    (r"Từ khóa: ", "关键词："),
    (r"\(([\d.]+) cái\)", r"（\1 件）"),
    (r"QC Shop: ", "店铺广告："),
    (r"Quảng cáo Tự Động", "自动广告"),  # loai tu khoa trong file Shopee
    (r"(?i)khớp chính xác", "精确匹配"),
    (r"(?i)khớp rộng", "广泛匹配"),
    (r"Không phát sinh chi phí trong kỳ", "本期无广告费用"),
    (r"Tốn (.+?) nhưng chưa ra đơn → nên dừng chiến dịch", r"已花费 \1 但尚未出单 → 建议暂停该广告活动"),
    (r": chi phí QC cao so với doanh thu → giảm giá thầu / ngân sách", "：广告费用相对营业额偏高 → 降低出价 / 预算"),
    (r" trong ngưỡng tốt ", " 处于理想区间 "),
    (r" thấp, ROAS ", " 偏低，ROAS "),
    (r": hiệu quả cao → có thể tăng ngân sách", "：效果好 → 可增加预算"),
    (r"Sapo không có doanh thu của SKU đã gán trong kỳ → kiểm tra lại SKU", "本期 Sapo 无已匹配 SKU 的营业额 → 请检查 SKU"),
    (r"Chưa gán SKU Sapo → chưa tính được TACOS", "尚未匹配 Sapo SKU → 无法计算 TACOS"),
    (r": doanh số QC thấp so với chi phí", "：广告销售额相对费用偏低"),
    (r": ít người bấm → xem lại ảnh, tiêu đề", "：点击少 → 检查图片、标题"),
    (r": nhiều click ít mua → xem lại giá, mô tả", "：点击多但购买少 → 检查价格、描述"),
    (r"(\d) đ\b", r"\1 越南盾"),
]
_COMPILED = [(re.compile(p), r) for p, r in _PATTERNS]


def translator(lang, top_qty, thresholds):
    """Tra ve ham t(chuoi) -> chuoi theo ngon ngu. lang khac 'zh' -> giu nguyen."""
    if lang != "zh":
        return lambda s: s
    exact = _exact(top_qty, thresholds)

    def t(s):
        if not isinstance(s, str) or not s:
            return s
        if s in exact:
            return exact[s]
        out = s
        for rx, rep in _COMPILED:
            out = rx.sub(rep, out)
        return out
    return t


# ---------------------------------------------------------------- file "Bao cao tuan" (weekly_xlsx.py)

_WEEKLY = {
    # ten sheet
    "Dashboard": "总览", "Theo gian hàng": "按店铺", "Shopee Ads": "Shopee 广告", "Theo Saleman": "按销售负责人",
    # tieu de / thanh / nhom cot
    "BÁO CÁO DOANH THU TUẦN": "周营业额报告", "SO SÁNH DOANH THU THEO GIAN HÀNG": "各店铺营业额对比",
    "SO SÁNH HIỆU QUẢ SHOPEE ADS": "SHOPEE 广告效果对比", "DOANH THU THEO SALEMAN / TUẦN": "各销售负责人每周营业额",
    "SO VỚI TUẦN TRƯỚC (theo trung bình mỗi ngày)": "与上周对比（按日均）", "SO VỚI TUẦN TRƯỚC (TB / ngày)": "与上周对比（日均）",
    "GIAN HÀNG": "店铺", "DOANH THU & ĐƠN HÀNG": "营业额与订单", "SHOPEE ADS": "SHOPEE 广告", "HIỆU QUẢ SHOPEE ADS": "SHOPEE 广告效果",
    "SALEMAN": "销售负责人", "DOANH THU (đ)": "营业额（越南盾）", "Tháng:": "月份：",
    # cot
    "Tuần": "周次", "Thời gian": "日期（月/日）", "Tỷ trọng tháng": "占当月比重", "Số đơn": "订单数", "Đơn từ Ads": "广告订单数",
    "Doanh thu Ads (đ)": "广告销售额（越南盾）", "Doanh thu từ Ads (đ)": "广告销售额（越南盾）", "Doanh thu Shopee Ads (đ)": "Shopee 广告销售额（越南盾）",
    "Chi phí Ads (đ)": "广告费用（越南盾）", "Số gian có file QC": "有广告文件的店铺数", "So tuần trước": "较上周", "Sàn": "平台", "Số gian": "店铺数",
    # bieu do
    "Doanh thu theo tuần": "每周营业额", "Số lượng đơn hàng / tuần": "每周订单数", "Đơn hàng từ Ads / tuần": "每周广告订单数",
    "Doanh thu Ads / tuần": "每周广告销售额", "Chi phí Ads / tuần": "每周广告费用", "ROAS / tuần": "每周 ROAS",
    "Doanh thu theo Saleman / tuần": "各销售负责人每周营业额",
    # nhan dong / ghi chu tung dong
    "Chưa gán": "未分配", "Chưa có file QC": "尚无广告文件", "Không phát sinh chi phí": "无广告费用",
    # ghi chu cuoi Dashboard
    "Tuần tính từ thứ 2 đến Chủ nhật, cắt theo tháng nên cộng các tuần bằng đúng cả tháng.":
        "每周为周一至周日，并按月份截断，因此各周相加等于全月。",
    "Doanh thu, số đơn: đơn Sapo theo ngày tạo đơn, không tính đơn huỷ, đã trừ tiền hoàn. Số liệu Ads theo file Quảng cáo Shopee (chưa trừ huỷ, hoàn).":
        "营业额、订单数：Sapo 订单，按下单日期统计，不含已取消订单，已扣除退款。广告数据来自 Shopee 广告文件（未扣除取消、退款）。",
    "▲▼ tính theo trung bình mỗi ngày vì các tuần có thể khác số ngày; số liệu Ads của dòng tổng chỉ so các gian có file ở cả 2 tuần.":
        "▲▼ 按日均计算，因为各周天数可能不同；合计行的广告数据仅对比两周都有广告文件的店铺。",
}

# Chu ghep cua file tuan: thay tung doan, theo thu tu
_WEEKLY_PATTERNS = [(re.compile(p), r) for p, r in [
    (r"Tuần (\d+) so với tuần (\d+)", r"第\1周 对比 第\2周"),
    (r"(?i)\btuần (\d+(?:, \d+)*)", lambda m: "第" + m[1].replace(", ", "、") + "周"),
    (r" \(đang chạy\)", " （进行中）"),
    (r"^Cả tháng", "全月"),
    (r" ?\(đến nay\)", "（截至目前）"),
    (r"(?<=[周月）]) \(đ\)$", "（越南盾）"),
    (r"^TỶ TRỌNG DOANH THU THÁNG (\d+)", r"\1月营业额占比"),
    (r"ĐANG LỌC: ", "已筛选："),
    (r"(?<=[：·] )Saleman |(?<=：)Saleman ", "销售负责人 "),
    (r"(\d+/\d+) gian hàng", r"\1 家店铺"),
    (r"^(\d+/\d+) gian có file QC$", r"\1 家店铺有广告文件"),
    (r"^File QC kỳ ", "广告文件周期 "),
    (r"(已筛选：[^.]+)\. ", r"\1。"),
    (r"Tổng và tỷ trọng chỉ tính phần đã chọn(.*)\.$", r"合计与占比仅统计所选部分\1。"),
    (r"Sàn: ([^.]+)\. ", r"平台：\1。"),
    (r"Nguồn: đơn hàng Sapo \+ file Quảng cáo Shopee\.", "数据来源：Sapo 订单 + Shopee 广告文件。"),
    (r" Lấy lúc ([\d:]+) (\d\d)/(\d\d)/(\d{4})\.", r"数据时间：\4-\3-\2 \1。"),
    (r"So tuần trước: theo trung bình mỗi ngày\. Ô trống ở cột Ads = chưa có file QC tuần đó\.", "较上周：按日均计算。广告列为空 = 该周尚无广告文件。"),
    (r"ROAS = doanh thu Ads / chi phí Ads\. Dòng Tổng chỉ so các gian có file QC ở cả 2 tuần\.",
     "ROAS = 广告销售额 / 广告费用。合计行仅对比两周都有广告文件的店铺。"),
    (r"Theo Saleman đang gán cho gian hàng trên tool\.", "按工具中店铺当前分配的销售负责人统计。"),
    (r"CHƯA LẤY ĐƯỢC doanh thu Sapo: ", "未能获取 Sapo 营业额："),
    (r" → tổng tháng còn thiếu\.", " → 当月合计不完整。"),
    (r": tổng Ads có thể thiếu, chưa có file QC của gian nào\.", "：广告合计可能不完整，所有店铺均尚无广告文件。"),
    (r": tổng Ads có thể thiếu, chưa có file QC của ", "：广告合计可能不完整，以下店铺尚无广告文件："),
    (r"Chưa gán", "未分配"),
]]


def weekly_translator(t):
    """Boc them ban dich cua file Bao cao tuan quanh ham t (tieng Trung) cua translator()."""
    def tw(s):
        if not isinstance(s, str) or not s:
            return s
        if s in _WEEKLY:
            return _WEEKLY[s]
        for rx, rep in _WEEKLY_PATTERNS:
            s = rx.sub(rep, s)
        return t(s)
    return tw
