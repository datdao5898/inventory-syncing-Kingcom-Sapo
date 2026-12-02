# Đồng bộ tồn kho Sapo → Haravan

Lấy số tồn của từng SKU trên Sapo và ghi đè sang Haravan. Hai bên ghép với nhau bằng **SKU**. Chỉ dùng Python có sẵn, không cần cài thêm thư viện.

## Cài đặt
1. Copy `.env.example` thành `.env`, rồi điền key Sapo và token Haravan.
2. Token Haravan: vào Haravan Admin → Ứng dụng → Ứng dụng riêng (Private app) → tạo app với các quyền
   `com.read_products`, `com.read_inventories`, `com.write_inventories`.

## Dùng bằng app (giao diện)
Bấm đúp lối tắt **Dong bo ton kho** trên Desktop (hoặc chạy `pythonw app.py`).

## Dùng bằng dòng lệnh
```
python sync.py check              # kiểm tra kết nối, xem danh sách kho Haravan
python sync.py                    # CHẠY THỬ: chỉ in chênh lệch + xuất báo cáo CSV
python sync.py --apply            # cập nhật thật sang Haravan
python sync.py --apply --loop 15  # tự đồng bộ mỗi 15 phút
```

Báo cáo nằm trong `reports/`, chỉ gồm các sản phẩm cần/đã cập nhật tồn (tên, SKU, kho, tồn trước, tồn mới, chênh lệch). Danh sách SKU lệch nhau giữa 2 bên xem ở trang "Sản phẩm lệch nhau" trên web. Log ghi vào `logs/sync.log`.

## Lưu ý
- Sapo là nguồn chuẩn: tool không bao giờ ghi ngược về Sapo.
- SKU phải trùng nhau ở hai bên.
- **Nút "Đưa tồn về 0"** (trang Sản phẩm lệch nhau, 02/12/2026; chỉ chạy khi bấm, đồng bộ tự động KHÔNG làm việc này): tải mới Sapo + Haravan của web đang xem, đặt tồn = 0 ở các kho đã ghép cho variant Haravan có SKU mà SKU đó không có trên Sapo, đang còn tồn (variant chưa điền SKU không bị đụng tới), để khách không đặt + thanh toán online hàng không có thật. Việc này không đồng bộ tồn thường. Bảng thay đổi/báo cáo ghi chú lý do. Chặn an toàn: nếu > 40% variant web không khớp (nghi Sapo tải thiếu) thì báo lỗi, không ghi gì. Variant để "cho bán khi hết hàng" hoặc chưa bật quản lý tồn thì về 0 vẫn bán được → log cảnh báo để sửa tay. Dòng lệnh: `python sync.py --zero --apply [--site newlite]`.
- Đồng bộ theo từng chi nhánh qua `LOCATION_MAP` (Sapo Hà Nội → Haravan Hà Nội, Sapo HCM → Haravan HCM).
- Nhiều web Haravan dùng chung 1 Sapo: khai báo `SITES=kingcom,newlite` và `NEWLITE_HARAVAN_TOKEN`, `NEWLITE_LOCATION_MAP` (xem `.env.example`). Web đầu tiên vẫn dùng `HARAVAN_TOKEN` / `LOCATION_MAP`. Mỗi lần chạy tải Sapo 1 lần rồi cập nhật từng web; web lỗi không làm hỏng web khác. Báo cáo mỗi web nằm ở `reports/<web>/`. Chạy riêng 1 web: `python sync.py --site newlite`.
- Tồn âm trên Sapo được đẩy sang Haravan là 0.
- Sapo app chỉ cần quyền đọc Tồn kho + Chi nhánh (không cần quyền Sản phẩm).
- Trang **Doanh thu sàn** (`/doanh-thu`, file `sales.html` + `sales.py`) tách riêng khỏi phần đồng bộ, không phụ thuộc web Haravan đang chọn: lấy đơn Shopee/TikTok Shop từ Sapo theo khoảng ngày, tổng hợp theo gian hàng và theo sản phẩm, biểu đồ tròn (mặc định, 10 gian lớn nhất + "các gian khác") hoặc cột; chọn từng gian hàng để xem biểu đồ doanh thu theo tháng + tỷ trọng sản phẩm; xuất Excel theo yêu cầu Shopee Ads Weekly Tracker (xem mục Quảng cáo Shopee / Theo dõi tuần bên dưới). Giao diện và file Excel chỉ dùng tiếng Việt.
- **Tải Excel có popup chọn (02/12/2026)**: bấm "Tải Excel" ở trang Doanh thu sàn → popup tick sheet (Tổng Quan / Chi Tiết / Top Sell / Thương hiệu) và từng cột của mỗi sheet (cột tên gian / tên SP / tên chiến dịch / thương hiệu luôn có), lựa chọn nhớ theo trình duyệt (`localStorage xlsx-sel`), gửi lên `api/sales.xlsx?sel=...` (`sales.Pick`, `sales.xlsx_options`). Sheet Tổng Quan có thêm **biểu đồ tròn tỷ trọng doanh thu theo gian** (10 gian lớn nhất + các gian khác) ngay dưới bảng, bỏ được bằng ô tick. "Chuyển lên Lark Base" không bị ảnh hưởng (luôn đủ cột).
  - (02/12/2026, lần 2) Nhóm cột **CHI TIẾT BỔ SUNG (TOOL)** tách khỏi Tổng Quan thành sheet riêng **"Chi Tiết Bổ Sung"** (Gian hàng, Saleman + các cột bổ sung; `TRACKER_MAIN`, `extra_sheet`) — Tổng Quan còn đúng 15 cột file mẫu. Sheet **Chi Tiết** có thêm 2 biểu đồ tròn cuối sheet: tỷ trọng chi phí QC và doanh số QC theo gian (`pie_block`, bỏ được bằng ô tick, `sel.pie_ads`). Lark Base vẫn như cũ (bảng This Week đủ cột).
- **Quảng cáo Shopee** (mục 3 trang Doanh thu sàn, file `ads.py`): tải lên file CSV xuất từ Quảng cáo Shopee (Dịch vụ Hiển thị; mỗi file 1 gian hàng, 1 khoảng thời gian, kéo thả nhiều file cùng lúc). Tool tự nhận gian hàng theo tên trong file, gộp các chiến dịch cùng sản phẩm và tính theo file yêu cầu `BAO_CAO_SHOPEE_DEMO_AI`: chi phí, doanh số từ QC, lượt xem, click, đơn từ QC; ROAS = doanh số QC / chi phí; **TACOS = chi phí QC / doanh thu Sapo của SKU đã gán** (cần lấy doanh thu Sapo đúng cùng kỳ với file); CTR; CR; đánh giá tự động theo ngưỡng `THRESHOLDS` trong `ads.py` (TACOS tốt 8–12%). Mã sản phẩm Shopee khác SKU Sapo nên cần gán 1 lần (tool gợi ý theo tên, nhiều phân loại thì nhập nhiều SKU), lưu ở `reports/ads/map.json`; file đã tải lên lưu ở `reports/ads/uploads.json`. Khi có file cùng kỳ, Excel có thêm sheet "Quảng cáo Shopee" (chi tiết sản phẩm, QC Shop, từ khóa).
  - 2 loại file: **Quảng cáo Sản phẩm** (có cột Mã sản phẩm) và **Quảng cáo Shop** (không gắn sản phẩm); cùng gian + cùng kỳ + cùng loại thì file mới thay file cũ. QC Shop hiện thành dòng riêng, TACOS của nó chia cho doanh thu cả gian; dòng tổng gian cộng cả 2 loại nhưng TACOS chỉ tính QC Sản phẩm (công thức Yu chọn). File **theo từ khóa** (Keyword Level, có cột Loại từ khóa) là cùng số tiền chia nhỏ theo từ khóa: thay file chiến dịch cùng kỳ (tổng không đổi) và có thêm bảng từ khóa (bấm "Xem N từ khóa").
  - Ngưỡng đánh giá theo trả lời của Yu (24/11/2026): TACOS tốt 8–12%, ROAS < 8, CTR < 6%, CR < 3%, tốn tiền mà 0 đơn → nên dừng chiến dịch.
- **Theo dõi tuần** (nhóm 1 file yêu cầu): nút "Tuần trước" (thứ 2 – chủ nhật); bảng gian hàng có cột **Saleman** (gán ngay trên bảng, lưu `reports/saleman.json`), **bán chạy nhất** và **thương hiệu bán chạy** (xếp theo số lượng; thương hiệu = chữ đầu tên sản phẩm, gộp tên viết sai trong `BRAND_ALIASES`); lọc **SP bán ≥ 30 cái**. Excel (chỉ gian Shopee, đã bỏ mẫu Report_Yu từ 24/11/2026) gồm: **"Theo dõi tuần"** = Shopee Ads Weekly Tracker (mỗi gian Shopee 1 dòng: saleman, bán chạy, thương hiệu, chi phí QC SP/Shop, doanh số QC, ROAS, TACOS, hiển thị, click, CTR, đơn, CR, đánh giá), "Quảng cáo Shopee", **"Top sản phẩm"** (từng gian, theo số lượng, ✓ = bán ≥ 30 cái) và **"Thương hiệu"** (bán chạy theo số lượng, tất cả gian + từng gian). Không tính đơn huỷ; doanh thu đã trừ tiền hoàn. Cần quyền đọc Đơn hàng trên Sapo và thư viện `openpyxl` (`update.sh` tự cài). Chạy tay: `python sales.py 2026-09-01 2026-11-30`.
- **Tab Quảng cáo Shopee có 2 chế độ** (25/11/2026, nhớ theo trình duyệt): **"Gọn, dễ đọc"** (mặc định) – mỗi gian 1 thẻ: nhãn đánh giá chung, câu tóm tắt bằng lời, danh sách việc cần làm, 3 khối số liệu giống Excel (Kinh doanh cả gian / Hiệu quả Shopee Ads / Hiển thị & chuyển đổi) có chấm xanh/đỏ theo `THRESHOLDS`; bảng sản phẩm chỉ còn cột chính. **"Đầy đủ chỉ số"** – 2 bảng nhiều cột như trước.
- **Trình bày Excel theo file mẫu FORM_REPORT_SHOPEE_ADS_MAU (25/11/2026)**: 4 sheet **Tổng Quan / Chi Tiết / Top Sell / Thương hiệu** (tên sheet cũ "Theo dõi tuần", "Quảng cáo Shopee", "Top sản phẩm" đã đổi). Font Aptos, thanh tiêu đề xanh đậm, hàng "Kỳ báo cáo", hàng nhóm cột màu (Thông tin gian hàng / Hiệu quả kinh doanh tổng / Hiệu quả Shopee Ads / Chi tiết bổ sung), dòng xen kẽ, dòng Tổng, khối "Chú thích công thức & chỉ số". Tổng Quan và Chi Tiết giữ đúng thứ tự cột file mẫu, các cột thêm của tool nằm sau. Top Sell: mỗi gian 1 khối. Style dùng chung ở class `XL` trong `sales.py`.
- **Theo file FORM_REPORT_SHOPEE_ADS_MAU (25/11/2026)**: Excel thêm các cột của file mẫu sếp gửi.
  - Sheet "Theo dõi tuần" (= sheet "Tổng Quan"): Nền tảng, Tổng số đơn, AOV, Đơn hàng từ QC, CPO, Tỷ trọng đơn từ QC, Tỷ trọng DT QC, ACOS, **TACOS (QC / DT cả gian)** = tổng chi phí QC / doanh thu gian (công thức file mẫu; cột "TACOS SP chạy QC" công thức Yu vẫn giữ và dùng cho đánh giá tự động), dòng **TỔNG** và chú thích công thức.
  - Sheet "Quảng cáo Shopee" (= sheet "Chi Tiết"): Loại hình quảng cáo, Sản phẩm đã bán, Thêm vào giỏ hàng, Tỷ lệ thêm vào giỏ, Lượt chuyển đổi trực tiếp, Tỷ lệ chuyển đổi trực tiếp, Chi phí mỗi chuyển đổi trực tiếp, ROAS trực tiếp, ACOS, ACOS trực tiếp.
  - Sheet "Top sản phẩm" (= sheet "Top Sell"): mỗi gian ít nhất 10 sản phẩm (`TOP_N`).
  - Web (trang Doanh thu sàn) hiện cùng các chỉ số: bảng gian hàng thêm cột AOV; tab Quảng cáo Shopee thêm ACOS, CPO, nhóm "So với cả gian" (tổng đơn, DT cả gian, AOV, tỷ trọng đơn / DT QC, TACOS cả gian), thêm giỏ, SP đã bán, nhóm "Chuyển đổi trực tiếp" và dòng Tổng.
