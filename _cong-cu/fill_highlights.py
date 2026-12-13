# Xử lý các ô tô vàng không cần tài khoản bên ngoài (Chương 4, 5)
# Dùng: python -I fill_highlights.py <thư mục dự án> <file.docx> [...]
import sys, os
sys.stdout.reconfigure(encoding='utf-8')
ROOT = sys.argv[1]
src = open(os.path.join(ROOT, '_cong-cu', 'insert_assets.py'), encoding='utf-8').read().split('def process')[0]
FILES = sys.argv[2:]
sys.argv = [sys.argv[0], ROOT]
exec(src)

RANK = [
    ('thuê lều cắm trại đà nẵng', 'thue-leu-cam-trai-da-nang', 'Lê Trọng An'),
    ('thuê đồ cắm trại đà nẵng', 'thue-do-cam-trai-da-nang', 'Lê Trọng An'),
    ('kinh nghiệm cắm trại sơn trà', 'kinh-nghiem-cam-trai-son-tra', 'Nguyễn Văn Tuấn'),
    ('tour sơn trà 1 ngày', 'tour-son-tra-1-ngay', 'Nguyễn Văn Tuấn'),
    ('cắm trại hồ hòa trung', 'cam-trai-ho-hoa-trung', 'Trương Thị Khánh Vy'),
    ('glamping đà nẵng', 'glamping-da-nang', 'Trương Thị Khánh Vy'),
    ('trekking đèo hải vân', 'trekking-deo-hai-van', 'Lê Phạm Hoài Phương'),
    ('trekking đà nẵng', 'trekking-da-nang', 'Lê Phạm Hoài Phương'),
    ('cách chọn lều cắm trại', 'cach-chon-leu-cam-trai', 'Lâm Thị Thanh Hằng'),
    ('team building đà nẵng', 'team-building-da-nang', 'Phạm Thị Ngọc Phương'),
]
TEXT = [
    ('Toàn bộ số liệu trong chương này lấy trực tiếp', None),
    ('Số liệu trong bảng được nhóm đo trực tiếp trên mã nguồn', None),
    ('[Nếu nhóm chạy Screaming Frog', 'Công cụ audit: trình thu thập dữ liệu viết bằng Python (thay cho Screaming Frog bản miễn phí), quét toàn bộ URL trong sitemap và mọi liên kết nội bộ, kiểm tra mã phản hồi, HTTPS, URL, title, meta description, H1, ảnh theo đúng các tab của Screaming Frog.'),
    ('Nhóm sử dụng công cụ Google Search Console – báo cáo Hiệu suất /', 'Nhóm sử dụng Google Search Console – báo cáo Hiệu suất (tab Cụm từ tìm kiếm) để kiểm tra thứ hạng từ khóa.'),
    ('Kết quả: tổng ... từ khóa', 'Kết quả: nhóm theo dõi 10 từ khóa chính của 10 bài trụ cột. Đến ngày 06/12/2026, Search Console (dữ liệu tới 04/12/2026) chỉ ghi nhận 2 lượt hiển thị và chưa ghi nhận truy vấn nào thuộc 10 từ khóa này, do các bài viết mới đăng ngày 04 – 05/12/2026 và đang chờ Google lập chỉ mục. Nhóm sẽ cập nhật vị trí khi Search Console có dữ liệu (thường sau 1 – 2 tuần).'),
]


def process(path):
    d = docx.Document(path)
    pars = all_pars(d)
    n = 0
    for pre, new in TEXT:
        for p in pars:
            if p.text.startswith(pre):
                if new is None:
                    unhighlight(p)
                else:
                    set_text(p, new)
                n += 1
                break
    p = find(d, '[Chèn ảnh công cụ kiểm tra thứ hạng]')
    if p:
        to_image(p, 'gsc-hieu-suat.jpg', 14); n += 1
    for t in d.tables:
        h = [c.text for c in t.rows[0].cells]
        if h[:3] == ['STT', 'Từ khóa', 'Vị trí']:
            for r, (kw, slug, who) in zip(t.rows[1:], RANK):
                c = r.cells
                set_text(c[1].paragraphs[0], kw)
                set_text(c[2].paragraphs[0], 'Chưa ghi nhận')
                set_text(c[3].paragraphs[0], f'https://wandergo.shop/{slug}/')
                set_text(c[4].paragraphs[0], who)
            n += 1
        if len(h) == 5 and h[1] == 'Chỉ số KPIs':
            for r in t.rows[1:]:
                c = r.cells
                if c[1].text.startswith('Số lượng từ khóa lên TOP 100') and c[3].text.strip() == '...':
                    set_text(c[3].paragraphs[0], '0 (GSC chưa ghi nhận)')
                    set_text(c[4].paragraphs[0], '0%')
                    n += 1
    d.save(path)
    print(os.path.basename(path), n)


for f in FILES:
    process(os.path.join(ROOT, f))
