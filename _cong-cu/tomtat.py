import sys
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
OUT = sys.argv[1]
d = docx.Document()
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
st.element.rPr.rFonts.set(docx.oxml.ns.qn('w:eastAsia'), 'Times New Roman')
for s in d.sections: s.left_margin = s.right_margin = Cm(2); s.top_margin = s.bottom_margin = Cm(1.8)
def H(t, lv=1):
    p = d.add_heading(t, lv)
    for r in p.runs: r.font.name = 'Times New Roman'; r.font.color.rgb = RGBColor(0x12, 0x28, 0x3C)
def para(t, b=None):
    p = d.add_paragraph()
    if b: p.add_run(b).bold = True
    p.add_run(t); p.paragraph_format.space_after = Pt(4); return p
def bullets(items):
    for it in items:
        p = d.add_paragraph(style='List Bullet')
        if isinstance(it, tuple): p.add_run(it[0]).bold = True; p.add_run(it[1])
        else: p.add_run(it)
        p.paragraph_format.space_after = Pt(2)
t = d.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t.add_run('TÓM TẮT ÔN BẢO VỆ ĐỒ ÁN SEO – IS425\nNhóm 4 – WanderGo (wandergo.shop)'); r.bold = True; r.font.size = Pt(16)
para('Tài liệu dùng để cả nhóm ôn nhanh trước buổi bảo vệ: nắm số liệu chính, cách demo website và trả lời các câu hỏi thường gặp. '
     'Số liệu lấy từ báo cáo và website tại ngày 05/12/2026; trước buổi bảo vệ nên mở Google Analytics và Search Console để cập nhật số mới nhất.')

H('1. Thông tin chính cần nhớ')
bullets([('Thương hiệu: ', 'WanderGo – cho thuê đồ cắm trại và tour cắm trại, trekking, dã ngoại trọn gói tại Đà Nẵng.'),
         ('Website: ', 'https://wandergo.shop – WordPress + WooCommerce, theme Astra, hosting Hostinger, SSL miễn phí.'),
         ('Định vị: ', 'đối thủ (ĐiĐi Camping, Đivivu Camping) chủ yếu cho thuê/bán thiết bị giá rẻ; WanderGo bán trải nghiệm trọn gói: thiết bị + lịch trình + hướng dẫn + ăn uống.'),
         ('Khách hàng mục tiêu: ', 'nhóm 18 – 24 tuổi (sinh viên, nhóm bạn, thích check-in, giá rẻ) và 25 – 34 tuổi (gia đình trẻ, nhân viên văn phòng, team building).'),
         ('Sản phẩm trên web: ', '8 sản phẩm thuộc 6 danh mục – lều 4 người 150.000đ/ngày, bàn ghế 80.000đ, bếp BBQ 150.000đ, combo picnic 500.000đ, tour Sơn Trà 500.000đ, trekking Hải Vân 600.000đ, tour hồ Hòa Trung 2N1Đ 1.200.000đ, gói sự kiện 2.000.000đ.')])

H('2. Tóm tắt từng chương')
H('Chương I – Tổng quan', 2)
bullets(['Giới thiệu thương hiệu, logo, sản phẩm và khoảng giá.', 'Google Trends: nhu cầu "camping, cắm trại" tăng rõ từ 2024.', 'Business Model Canvas 9 thành phần: phân khúc, giá trị, kênh, quan hệ, doanh thu, nguồn lực, hoạt động, đối tác, chi phí.'])
H('Chương II – Chiến lược marketing', 2)
bullets(['Phân khúc 2 nhóm tuổi (18 – 24, 25 – 34) với sở thích, tiêu chí mua, mục đích mua khác nhau.', 'Đối thủ: ĐiĐi Camping, Đivivu Camping; so sánh chỉ số trên Semrush.',
         'SWOT: điểm mạnh là mô hình trọn gói, giá công khai; điểm yếu là website mới, thương hiệu chưa nhận diện.', '4P: sản phẩm trọn gói, giá theo giá trị, phân phối qua website + mạng xã hội, xúc tiến bằng SEO và nội dung cẩm nang.',
         'KPI: 10 từ khóa top 100; PageSpeed ≥ 90 cả máy tính và di động; 24 bài viết; 60 entity; 60 backlink/link social; ≥ 200 người dùng; thời gian tương tác ≥ 2 phút 30 giây; nguồn Direct 60, Organic Search 50, Organic Social 70, Referral 20.'])
H('Chương III – Thiết kế website', 2)
bullets(['Cấu trúc 4 tầng: Trang chủ → Trang (giới thiệu, cửa hàng, tin tức, liên hệ, giỏ hàng, thanh toán, wishlist) → Danh mục và 24 bài viết → 8 sản phẩm.',
         'Wireframe cho 11 trang; tối ưu UI (màu thương hiệu, font, nút CTA) và UX (menu, breadcrumb, tìm kiếm, mục lục bài viết).',
         'Cài Google Analytics 4 qua Site Kit (ID G-CBLSRGQ7BR); xác minh Search Console, gửi sitemap thành công.',
         'Plugin: Rank Math SEO, Site Kit, LiteSpeed Cache, Easy Table of Contents, YITH Wishlist, Contact Form 7, WooCommerce.'])
H('Chương IV – SEO', 2)
bullets(['Nghiên cứu 48 từ khóa (8 từ/người); plan content 24 bài (4 bài/người), mỗi bài 1 từ khóa chính.',
         'SEO onpage kỹ thuật: HTTPS, robots.txt, sitemap, URL thân thiện, schema (Organization, Product, BlogPosting, Breadcrumb), breadcrumb, tốc độ, favicon, 404, liên kết nội bộ.',
         'Bài demo "Kinh nghiệm cắm trại Sơn Trà": title 58 ký tự, meta 144 ký tự, 1 H1, 10 H2, 8 H3, 1.226 từ, 7 internal link, 1 external link (Wikipedia), mục lục, 3 ảnh WebP có alt.',
         'Đã đăng đủ 24/24 bài (3 bài ngày 04/12, 21 bài ngày 05/12/2026), mỗi bài có từ khóa chính, title ≤ 60 ký tự, meta ≤ 155 ký tự, mục lục, FAQ, liên kết nội bộ về sản phẩm và bài liên quan.',
         'Entity và backlink: kế hoạch 60 + 60 link, theo dõi trong file "Bộ entity - backlink WanderGo.xlsx".'])
H('Chương V – Đo lường và đánh giá', 2)
bullets(['Audit kỹ thuật 2 lần (04/12 và 05/12): lần 2 có 60 URL, 100% HTTPS, 100% mã 200, 0 lỗi title, meta, H1, URL; 0 ảnh trên 100KB.',
         'PageSpeed Insights: máy tính 98, di động 90; SEO 100 cả hai.', 'KPI đạt: hiệu suất máy tính 98 (109%), di động 90 (100%), tổng số bài viết 24 (100%).',
         'Các chỉ số traffic, từ khóa, backlink cập nhật từ GA4 và Search Console tại thời điểm bảo vệ.'])

H('3. Kịch bản demo website (3 – 5 phút)')
for i, s in enumerate(['Mở trang chủ: giới thiệu banner, dịch vụ nổi bật, nút "Đặt ngay", footer có thông tin liên hệ (NAP).',
                       'Vào Cửa hàng → một danh mục → một sản phẩm: breadcrumb, giá, nút thêm vào giỏ, wishlist.',
                       'Vào Tin tức → bài demo "Kinh nghiệm cắm trại Sơn Trà": chỉ mục lục, H2, ảnh có chú thích, liên kết nội bộ đến sản phẩm.',
                       'Bấm Ctrl + U (xem mã nguồn) để chỉ thẻ title, meta description, canonical; hoặc mở SEOquake.',
                       'Mở /sitemap_index.xml và /robots.txt.', 'Mở PageSpeed Insights (hoặc ảnh chụp sẵn) và GA4 Realtime / Search Console.'], 1):
    para(s, f'Bước {i}: ')

H('4. Câu hỏi thường gặp và gợi ý trả lời')
qa = [
 ('Vì sao chọn ngành cắm trại tại Đà Nẵng?', 'Nhu cầu cắm trại tăng (Google Trends), Đà Nẵng có nhiều điểm đẹp gần trung tâm (Sơn Trà, hồ Hòa Trung, Hải Vân); đối thủ chủ yếu cho thuê lẻ nên còn khoảng trống cho dịch vụ trọn gói.'),
 ('Từ khóa chính của website là gì, chọn thế nào?', 'Nhóm từ khóa thương mại "thuê lều cắm trại đà nẵng", "tour sơn trà 1 ngày" và từ khóa thông tin "kinh nghiệm cắm trại sơn trà". Chọn theo lượng tìm kiếm, độ cạnh tranh (Allintitle, KGR) và mức liên quan đến sản phẩm.'),
 ('KGR là gì?', 'Keyword Golden Ratio = số kết quả allintitle / lượng tìm kiếm tháng (khi volume < 250). KGR < 0,25 là từ khóa dễ lên top; 0,25 – 1 là trung bình.'),
 ('Vì sao title dưới 60 ký tự, meta 140 – 160 ký tự?', 'Để không bị Google cắt khi hiển thị trên kết quả tìm kiếm; title chứa từ khóa ở đầu, meta tóm tắt nội dung để tăng tỷ lệ nhấp.'),
 ('Liên kết nội bộ dùng để làm gì?', 'Giúp Google thu thập và hiểu cấu trúc website, phân bổ sức mạnh SEO đến trang quan trọng (danh mục, sản phẩm) và dẫn người đọc đến trang đặt dịch vụ.'),
 ('Schema markup là gì? Website dùng loại nào?', 'Dữ liệu có cấu trúc giúp Google hiểu nội dung. WanderGo dùng Organization, WebSite, WebPage, BreadcrumbList, BlogPosting, Product/Offer; kiểm tra bằng Schema Markup Validator 0 lỗi.'),
 ('Làm sao tăng tốc website lên 98/90 điểm?', 'LiteSpeed Cache (cache trang, nén CSS/JS, lazy load), ảnh WebP nén dưới 100KB, theme Astra nhẹ, hạn chế plugin.'),
 ('Entity khác backlink thế nào?', 'Entity là khai báo thông tin doanh nghiệp thống nhất (tên, website, SĐT, địa chỉ) trên nhiều nền tảng uy tín để Google xác nhận thương hiệu; backlink là liên kết từ trang khác trỏ về bài viết, sản phẩm để tăng uy tín và traffic.'),
 ('Vì sao Organic Search còn thấp?', 'Website mới ra mắt đầu tháng 12, Google cần thời gian thu thập, lập chỉ mục và đánh giá; nhóm đã gửi sitemap, yêu cầu lập chỉ mục và tiếp tục xây nội dung, backlink.'),
 ('Audit website phát hiện lỗi gì và xử lý ra sao?', 'Lần 1: title quá dài/ngắn, danh mục dùng title mặc định "Archives", trang Tin tức thiếu H1, 5 ảnh trên 100KB. Đã viết lại title/meta, thêm H1, nén ảnh. Lần 2 sau khi đăng đủ 24 bài: rút gọn 12 meta dài, bỏ phân trang trùng title, thay ảnh để mọi kích thước dưới 100KB.'),
 ('Ưu điểm và hạn chế lớn nhất của dự án?', 'Ưu điểm: kỹ thuật SEO và tốc độ tốt, nội dung đầy đủ 24 bài. Hạn chế: thời gian ngắn nên traffic và thứ hạng chưa cao; cần tiếp tục backlink và mạng xã hội.'),
 ('Nếu tiếp tục dự án, nhóm sẽ làm gì?', 'Đăng đều 2 – 3 bài/tuần theo cụm chủ đề, tăng backlink từ trang du lịch uy tín, xây kênh TikTok/Fanpage, theo dõi Search Console để tối ưu title các bài có hiển thị nhưng ít nhấp.'),
]
for q, a in qa:
    p = d.add_paragraph(); p.add_run('Hỏi: ' + q).bold = True; p.paragraph_format.space_after = Pt(0)
    para(a, 'Đáp: ')

H('5. Việc cần làm trước buổi bảo vệ')
bullets(['Điền các ô còn trống trong báo cáo (bìa, mã sinh viên, phân công, đánh giá thành viên, chữ ký).', 'Cập nhật số liệu GA4, Search Console, thứ hạng từ khóa mới nhất vào Chương V.',
         'Hoàn thành entity và backlink theo file Excel, dán link vào báo cáo.', 'Mỗi thành viên đọc kỹ 4 bài mình phụ trách và phần chương mình trình bày.', 'Kiểm tra website mở được, chuẩn bị sẵn tab demo.'])
d.save(OUT); print('ok')
