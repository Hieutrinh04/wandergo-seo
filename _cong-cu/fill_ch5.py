# Điền số liệu GA4 / Search Console thật (lấy ngày 06/12/2026) vào Chương 5
# Dùng: python -I fill_ch5.py <thư mục dự án> <file.docx> [...]
import sys, os
sys.stdout.reconfigure(encoding='utf-8')
ROOT = sys.argv[1]
src = open(os.path.join(ROOT, '_cong-cu', 'insert_assets.py'), encoding='utf-8').read().split('def process')[0]
sys.argv = [sys.argv[0], ROOT] + sys.argv[2:]
exec(src)

GA = 'GA4, 28 ngày đến 05/12/2026'
PARS = [
    ('- Tổng số lượt hiển thị:', '- Tổng số lượt hiển thị: là số lần URL của website xuất hiện trên kết quả tìm kiếm Google mà người dùng có thể nhìn thấy. Website ghi nhận 2 lượt hiển thị (dữ liệu ngày 03 – 04/12/2026). Đánh giá: thấp so với mục tiêu vì website mới ra mắt ngày 04/12/2026, Google mới lập chỉ mục trang chủ và một số bài, còn Search Console thường trễ 2 – 3 ngày.'),
    ('- Tổng số lượt nhấp:', '- Tổng số lượt nhấp: là số lần người dùng nhấp vào kết quả tìm kiếm để truy cập website. Website ghi nhận 0 lượt nhấp. Đánh giá: thấp, do lượt hiển thị còn quá ít; lượt nhấp sẽ tăng khi các bài viết được lập chỉ mục và lên thứ hạng.'),
    ('- CTR trung bình:', '- CTR trung bình: là tỷ lệ nhấp, bằng số lượt nhấp chia cho số lượt hiển thị. Website ghi nhận 0% (0/2). Đánh giá: chưa đủ dữ liệu để đánh giá vì chỉ có 2 lượt hiển thị.'),
    ('- Vị trí trung bình:', '- Vị trí trung bình: là thứ hạng trung bình của website trên kết quả tìm kiếm cho tất cả truy vấn được ghi nhận. Website ghi nhận vị trí 1, do 2 lượt hiển thị đều ở vị trí đầu (nhiều khả năng là truy vấn tên thương hiệu WanderGo). Đánh giá: số mẫu quá nhỏ nên chưa phản ánh thứ hạng của các từ khóa mục tiêu.'),
    ('Website có ... trang đã được lập chỉ mục', 'Báo cáo Lập chỉ mục trang của Search Console chưa có số liệu (trạng thái "Đang xử lý dữ liệu" ngày 06/12/2026). Nhóm kiểm tra bằng công cụ Kiểm tra URL và tìm kiếm site:wandergo.shop: trang chủ, bài demo "Kinh nghiệm cắm trại Sơn Trà", bài "Thực đơn BBQ cắm trại", "Tổ chức sinh nhật ngoài trời", "Kinh nghiệm trekking cho người mới" đã được lập chỉ mục; 21 URL bài viết còn lại đã gửi yêu cầu lập chỉ mục ngày 05 – 06/12/2026 và đang ở trạng thái "Google không xác định được URL" do website mới, chưa có liên kết từ bên ngoài.'),
    ('Website có ... liên kết bên trong', 'Báo cáo Liên kết của Search Console chưa có số liệu (đang xử lý, 06/12/2026). Theo kết quả crawl ngày 05/12/2026, website có 2.836 liên kết nội bộ trên 49 trang HTML; chưa ghi nhận liên kết bên ngoài trỏ về website.'),
    ('- Người dùng:', f'- Người dùng: là tổng số người dùng riêng biệt đã truy cập website trong khoảng thời gian báo cáo. Website ghi nhận 27 người dùng ({GA}). Đánh giá: đạt 13,5% mục tiêu 200 người dùng; website mới hoạt động từ 04/12/2026 nên số người dùng còn thấp.'),
    ('- Người dùng mới:', '- Người dùng mới: là số người dùng lần đầu tiên truy cập website. Website ghi nhận 26 người dùng mới (96% tổng người dùng). Đánh giá: hợp lý với website mới ra mắt, gần như toàn bộ là người truy cập lần đầu.'),
    ('- Thời gian tương tác trung bình:', '- Thời gian tương tác trung bình: là thời gian trung bình website được hiển thị và người dùng thực sự tương tác. Website ghi nhận 0 giây trên mỗi người dùng (người dùng tại Việt Nam: 6 giây); chỉ 2 phiên có tương tác (tỷ lệ tương tác 7,41%). Đánh giá: chưa đạt mục tiêu 2 phút 30 giây, vì phần lớn lượt truy cập là truy cập tự động từ nước ngoài, mở trang rồi rời đi ngay.'),
    ('* Trang có lượt xem nhiều nhất', None),
    ('Trang có lượt xem cao nhất là', 'Trang có lượt xem cao nhất là trang chủ (/) với 16 lượt xem (48,5%), đứng thứ hai là /checkout với 6 lượt xem nhưng trả về trang 404 (đường dẫn thanh toán mặc định bằng tiếng Anh mà các công cụ quét tự động hay thử); tiếp theo là Cửa hàng, bài demo Kinh nghiệm cắm trại Sơn Trà, Liên hệ và sản phẩm Tour Camping Sơn Trà 1 ngày (mỗi trang 2 lượt). Lý do: trang chủ là điểm vào khi gõ trực tiếp tên miền; các bài viết mới đăng nên chưa có lượt xem từ tìm kiếm.'),
    ('Người dùng truy cập chủ yếu từ quốc gia', 'Người dùng đến từ 10 quốc gia: Hoa Kỳ 5, Iran 4, Pháp 3, Anh 3, Đức, Ba Lan, Romania, Singapore, Hàn Quốc và Việt Nam mỗi nước 2 người dùng; thành phố nhiều nhất là Tabriz (3), sau đó là Anyang-si, Apahida, Ashburn, Thành phố Hồ Chí Minh, Singapore, Warsaw (mỗi nơi 2). Điều này chưa trùng với khách hàng mục tiêu tại Đà Nẵng: chỉ 2 người dùng tại Việt Nam có tương tác thật (tỷ lệ tương tác 100%, 6 giây), các người dùng nước ngoài có thời gian tương tác 0 giây, cho thấy đây chủ yếu là công cụ quét tự động. Khi có traffic từ tìm kiếm và mạng xã hội trong nước, tỷ lệ người dùng Việt Nam sẽ tăng.'),
    ('Người dùng truy cập chủ yếu qua điện thoại', 'Người dùng truy cập chủ yếu qua máy tính (59,3%, 16 người dùng), điện thoại chiếm 40,7% (11 người dùng); hệ điều hành Windows 15, iOS 6, Android 5, macOS 1; trình duyệt Chrome 66,7%, Safari 22,2%, Firefox 7,4%, Edge 3,7%. Do điện thoại vẫn chiếm gần một nửa và là thiết bị chính của khách hàng trẻ, nhóm tiếp tục ưu tiên giao diện di động (PageSpeed di động 90 điểm).'),
]
SRC = [
    '(1) Người dùng truy cập qua nguồn Direct (truy cập trực tiếp) với 26 người dùng lần đầu, (direct) / (none). (2) Nguồn cao nhất là Direct với 26 người dùng. (3) Các nguồn Organic Search, Organic Social, Referral chưa ghi nhận người dùng. (4) Lý do: website mới ra mắt 04/12/2026, chưa có thứ hạng tìm kiếm và chưa đăng link lên mạng xã hội, backlink; lượt truy cập chủ yếu do gõ trực tiếp tên miền hoặc công cụ quét tự động.',
    '(1) Phiên truy cập theo nhóm kênh mặc định gồm Direct và Unassigned. (2) Nguồn cao nhất là Direct với 26 phiên. (3) Unassigned 2 phiên (GA4 chưa xác định được nguồn); Organic Search, Organic Social, Referral: 0. (4) Lý do: tương tự nguồn người dùng lần đầu, các kênh SEO, mạng xã hội và backlink mới bắt đầu triển khai nên chưa mang lại traffic.',
]
KPI = {
    'Người dùng': ('27', '13,5%'),
    'Thời gian tương tác trung bình': ('0 giây', '0%'),
    'Nguồn truy cập: Direct': ('26', '43,3%'),
    'Nguồn truy cập: Organic Search': ('0', '0%'),
    'Nguồn truy cập: Organic Social': ('0', '0%'),
    'Nguồn truy cập: Referral': ('0', '0%'),
}
CELL = [
    ('Website mới ra mắt (04/12/2026), Google chưa lập chỉ mục hết các trang',
     'Website mới ra mắt (04/12/2026), Google chưa lập chỉ mục hết các trang nên lượng người dùng còn thấp: GA4 ghi nhận 27 người dùng, chỉ 2 người dùng tại Việt Nam có tương tác; Search Console mới có 2 lượt hiển thị, 0 lượt nhấp.'),
    ('Dữ liệu nhân khẩu học, công nghệ cần thêm',
     'Dữ liệu còn ít và chủ yếu là truy cập tự động từ nước ngoài (Hoa Kỳ, Iran, Pháp, Anh…); người dùng Việt Nam mới 2/27. Thiết bị: máy tính 59,3%, điện thoại 40,7%; trình duyệt chính Chrome.'),
]


def process(path):
    d = docx.Document(path)
    pars = all_pars(d)
    n = 0
    for pre, new in PARS:
        if new is None:
            continue
        for p in pars:
            if p.text.startswith(pre) and ('...' in p.text or '….' in p.text or pre.startswith('Website có')):
                set_text(p, new); n += 1
                break
    srcs = [p for p in pars if p.text.startswith('(1) Người dùng truy cập qua các nguồn')]
    for p, t in zip(srcs, SRC):
        set_text(p, t); n += 1
    for t in d.tables:
        for r in t.rows:
            cs = r.cells
            if len(cs) == 5 and cs[1].text in KPI and cs[3].text.strip() == '...':
                a, b = KPI[cs[1].text]
                set_text(cs[3].paragraphs[0], a); set_text(cs[4].paragraphs[0], b); n += 1
    for p in pars:
        for pre, new in CELL:
            if p.text.startswith(pre):
                set_text(p, new); n += 1
    p = find(d, '[Chèn ảnh báo cáo công nghệ]')
    if p and os.path.exists(os.path.join(IMG, 'ga4-cong-nghe.jpg')):
        to_image(p, 'ga4-cong-nghe.jpg', 15.5); n += 1
    d.save(path)
    print(os.path.basename(path), n)


for f in sys.argv[2:]:
    process(os.path.join(ROOT, f))
