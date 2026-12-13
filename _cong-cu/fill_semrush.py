# Điền số liệu Semrush (db Việt Nam, cập nhật 05/12/2026, tra ngày 06/12/2026) vào Chương 2 và 5.2.2
# Dùng: python -I fill_semrush.py <thư mục dự án> <file.docx> [...]
import sys, os, re
sys.stdout.reconfigure(encoding='utf-8')
ROOT = sys.argv[1]
FILES = sys.argv[2:]
src = open(os.path.join(ROOT, '_cong-cu', 'insert_assets.py'), encoding='utf-8').read().split('def process')[0]
sys.argv = [sys.argv[0], ROOT]
exec(src)

TABLE = {
    'Authority Score': ('8 (Low authority)', '7 (Low authority)'),
    'Organic Search Traffic': ('55 lượt/tháng', '13 lượt/tháng'),
    'Organic Keywords': ('46 (+2,2%)', '65 (+3,2%)'),
    'Paid Search Traffic': ('0 (0 từ khóa quảng cáo)', '0 (0 từ khóa quảng cáo)'),
    'Backlinks': ('3,1K', '2,4K'),
    'Referring Domains': ('2,3K', '2,1K'),
    'Top organic keywords': (
        'thuê lều cắm trại đà nẵng (vị trí 1), thuê lều cắm trại (5), thuê đồ cắm trại (5), bình ga mini đà nẵng (8), camping đà nẵng (13)',
        'cho thuê bếp nướng (vị trí 10), đèn bão vintage (9), ghế camping (13), đèn măng xông (27)'),
}
NOTE = ('Số liệu lấy từ Semrush > Domain Overview, cơ sở dữ liệu Việt Nam (cập nhật 05/12/2026, tra ngày 06/12/2026); '
        'Backlinks và Referring Domains tính trên toàn cầu.')
BULLETS = [
    '- Authority Score: ĐiĐi Camping 8 điểm, Đivivu Camping 7 điểm (thang 0 – 100), cả hai đều bị Semrush xếp mức thấp (Low authority), cho thấy chất lượng tổng thể tên miền và hiệu suất SEO của đối thủ còn yếu; WanderGo có cơ hội cạnh tranh nếu làm SEO bài bản.',
    '- Organic Search Traffic: ĐiĐi Camping khoảng 55 lượt/tháng, Đivivu Camping khoảng 13 lượt/tháng (ước tính tại Việt Nam). Biểu đồ 2 năm cho thấy số từ khóa có thứ hạng của cả hai tăng mạnh từ đầu năm 2026 rồi đi ngang trong các tháng gần đây.',
    '- Organic Keywords: ĐiĐi Camping có 46 từ khóa (+2,2%), chủ yếu là từ khóa dịch vụ cho thuê gắn địa danh như "thuê lều cắm trại đà nẵng" (vị trí 1), "thuê lều cắm trại" (vị trí 5, 590 lượt tìm/tháng); Đivivu Camping có 65 từ khóa (+3,2%), chủ yếu là từ khóa sản phẩm như "ghế camping" (2.400 lượt tìm/tháng, vị trí 13), "đèn măng xông".',
    '- Paid Search Traffic: Semrush chưa ghi nhận lượt truy cập và từ khóa quảng cáo nào của cả hai đối thủ, cho thấy đối thủ chưa chạy quảng cáo tìm kiếm Google. Đây là cơ hội cho WanderGo vì giá thầu các từ khóa này thấp (CPC khoảng 0,02 – 0,21 USD).',
    '- Backlinks: ĐiĐi Camping có khoảng 3.100 backlink, Đivivu Camping khoảng 2.400 backlink; số lượng lớn nhưng Authority Score chỉ 7 – 8 cho thấy phần lớn là liên kết có giá trị thấp.',
    '- Referring Domains: ĐiĐi Camping khoảng 2.300 domain, Đivivu Camping khoảng 2.100 domain, gần bằng số backlink (mỗi domain chỉ trỏ 1 – 2 liên kết), chất lượng domain giới thiệu thấp. WanderGo nên ưu tiên ít nhưng chất lượng: báo, trang du lịch, cộng đồng phượt tại Đà Nẵng.',
]
WG = ('Nhóm kiểm tra wandergo.shop trên Semrush > Domain Overview (cơ sở dữ liệu Việt Nam, cập nhật 05/12/2026): '
      'Authority Score 0; Organic Traffic và Organic Keywords chưa có số liệu (n/a) vì website mới ra mắt, chưa có từ khóa nằm trong dữ liệu của Semrush; '
      'Paid Traffic n/a; Backlinks 2; Referring Domains 2. Đánh giá: so với đối thủ (Authority Score 7 – 8, 46 – 65 từ khóa), WanderGo còn ở điểm xuất phát; '
      'nhóm tiếp tục đăng bài đều đặn và xây dựng backlink từ các trang uy tín để tăng điểm.')


def process(path):
    d = docx.Document(path)
    n = 0
    pars = all_pars(d)
    for p in pars:
        if p.text.startswith('Nhóm vào Semrush > Domain Overview'):
            set_text(p, NOTE); n += 1
            break
    for t in d.tables:
        h = [c.text for c in t.rows[0].cells]
        if h == ['Chỉ số', 'ĐiĐi Camping', 'Đivivu Camping']:
            for r in t.rows[1:]:
                c = r.cells
                if c[0].text in TABLE:
                    a, b = TABLE[c[0].text]
                    set_text(c[1].paragraphs[0], a); set_text(c[2].paragraphs[0], b)
            n += 1
    p = find(d, '[Chèn ảnh Domain Overview của 2 đối thủ')
    if p:
        to_image(p, 'semrush-doi-thu.jpg', 15.5)
        add_caption_after(d, p, 'Hình 2.1. Domain Overview của ĐiĐi Camping (trên) và Đivivu Camping (dưới) trên Semrush')
        n += 1
        # đánh số lại hình chương 2 theo thứ tự
        k = 0
        for q in d.paragraphs:
            if re.match(r'Hình 2\.\d+\. ', q.text) and not q.style.name.lower().startswith('toc'):
                k += 1
                new = re.sub(r'^Hình 2\.\d+\.', f'Hình 2.{k}.', q.text)
                if new != q.text:
                    set_text(q, new)
    keys = ['- Authority Score:', '- Organic Search Traffic:', '- Organic Keywords:', '- Paid Search Traffic:', '- Backlinks:', '- Referring Domains:']
    for k, new in zip(keys, BULLETS):
        for p in all_pars(d):
            if p.text.startswith(k) and any(r.font.highlight_color for r in p.runs):
                set_text(p, new); n += 1
                break
    p = find(d, 'Chỉ trình bày nếu Semrush đã có dữ liệu cho website')
    if p:
        set_text(p, WG)
        q = insert_par_after(p, '')
        to_image(q, 'semrush-wandergo.jpg', 15.5)
        n += 1
    d.save(path)
    print(os.path.basename(path), n)


for f in FILES:
    process(os.path.join(ROOT, f))
