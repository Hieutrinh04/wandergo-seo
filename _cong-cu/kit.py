import sys, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
OUT = sys.argv[1]
B = 'https://wandergo.shop'
M = ['Lê Trọng An', 'Nguyễn Văn Tuấn', 'Trương Thị Khánh Vy', 'Lê Phạm Hoài Phương', 'Lâm Thị Thanh Hằng', 'Phạm Thị Ngọc Phương']
HEAD = PatternFill('solid', fgColor='12283C'); HF = Font(bold=True, color='FFFFFF'); TH = Side(style='thin', color='BFC7D0')
def sheet(ws, header, rows, widths):
    ws.append(header)
    for r in rows: ws.append(r)
    for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]: c.fill = HEAD; c.font = HF; c.alignment = Alignment(vertical='center', wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = Alignment(vertical='top', wrap_text=True); c.border = Border(top=TH, bottom=TH, left=TH, right=TH)
    ws.freeze_panes = 'A2'
wb = Workbook()
# 1. Thông tin chuẩn
ws = wb.active; ws.title = '1. Thông tin khai báo'
info = [
 ['Tên thương hiệu', 'WanderGo'], ['Website', B], ['Hotline', '0793 532 379'], ['Email', 'tutrinh250220@gmail.com'],
 ['Địa chỉ', 'Đà Nẵng, Việt Nam'], ['Giờ làm việc', '07:00 – 21:00, tất cả các ngày trong tuần'], ['Ngày thành lập', '19/10/2026'],
 ['Lĩnh vực', 'Cho thuê đồ cắm trại, tour cắm trại – trekking, tổ chức sự kiện dã ngoại'],
 ['Username đề xuất', 'wandergo.danang (nếu đã có người dùng: wandergovn, wandergo_dn)'],
 ['Bio ngắn (≤ 80 ký tự)', 'Thuê đồ cắm trại & tour dã ngoại trọn gói tại Đà Nẵng'],
 ['Giới thiệu vừa (≤ 160 ký tự)', 'WanderGo – thuê lều, đồ cắm trại và tour cắm trại, trekking, dã ngoại trọn gói tại Đà Nẵng. Giá minh bạch, giao và dựng lều tận nơi.'],
 ['Giới thiệu dài (blog, about)', 'WanderGo là thương hiệu cho thuê đồ cắm trại và tổ chức tour dã ngoại tại Đà Nẵng. Chúng tôi cung cấp lều chống nước, bàn ghế, bếp nướng BBQ, combo picnic, '
  'cùng các tour camping Sơn Trà, cắm trại hồ Hòa Trung, trekking đèo Hải Vân và gói sự kiện team building. Mọi thiết bị được vệ sinh, kiểm tra trước khi giao; '
  'khách được hướng dẫn dựng lều và tư vấn lịch trình miễn phí. Website: https://wandergo.shop – Hotline: 0793 532 379.'],
 ['Hashtag', '#WanderGo #camtraidanang #thueleucamtrai #dangoaidanang #trekkingdanang'],
 ['Logo', 'Dùng file logo trong thư mục "Ảnh website/logo.png"'],
 ['Nguyên tắc', 'Mọi nền tảng phải khai báo GIỐNG HỆT tên, website, hotline, email, địa chỉ ở trên (NAP thống nhất) để Google nhận diện thực thể. Mỗi thành viên tự tạo tài khoản bằng email của mình, tự đặt mật khẩu, không chia sẻ mật khẩu.'],
]
sheet(ws, ['Trường', 'Nội dung (copy dán)'], info, [28, 110])
# 2. Entity 60
ent = ['facebook.com (Fanpage)', 'instagram.com', 'tiktok.com', 'youtube.com', 'x.com', 'pinterest.com', 'linkedin.com (Company page)', 'medium.com', 'about.me', 'linktr.ee',
       'threads.net', 'reddit.com', 'quora.com', 'tumblr.com', 'behance.net', 'dribbble.com', 'flickr.com', 'soundcloud.com', 'vimeo.com', 'dailymotion.com',
       'issuu.com', 'scribd.com', 'slideshare.net', 'github.com', 'gitlab.com', 'wordpress.com', 'blogger.com', 'sites.google.com', 'wix.com', 'weebly.com',
       'gravatar.com', 'disqus.com', 'trello.com', 'notion.so (trang public)', 'padlet.com', 'mixcloud.com', 'goodreads.com', 'imgur.com', 'deviantart.com', '500px.com',
       'mastodon.social', 'bsky.app (Bluesky)', 't.me (Telegram channel)', 'substack.com', 'ko-fi.com', 'buymeacoffee.com', 'hashnode.com', 'dev.to', 'producthunt.com', 'f6s.com',
       'gab.com', 'diigo.com', 'instapaper.com', 'pearltrees.com', 'scoop.it', 'flipboard.com', 'mix.com', 'bandcamp.com', 'wattpad.com', 'archive.org']
rows = []
for i, d in enumerate(ent):
    rows.append([i + 1, M[i // 10], d, 'Tên: WanderGo | Website: ' + B + ' | Bio/giới thiệu: copy sheet 1', '', '', 'Chưa làm'])
sheet(wb.create_sheet('2. Entity (60)'), ['STT', 'Thành viên', 'Nền tảng', 'Nội dung khai báo', 'Link profile (dán vào đây)', 'Ngày tạo', 'Trạng thái'], rows, [6, 22, 26, 60, 45, 12, 12])
# 3. Backlink & social 60
posts = json.load(open(sys.argv[2], encoding='utf-8'))
old = [dict(stt='5', slug='kinh-nghiem-cam-trai-son-tra', title='Kinh nghiệm cắm trại Sơn Trà', kw='kinh nghiệm cắm trại sơn trà', person='Nguyễn Văn Tuấn'),
       dict(stt='10', slug='dia-diem-cam-trai-da-nang', title='5 địa điểm cắm trại Đà Nẵng', kw='địa điểm cắm trại đà nẵng', person='Trương Thị Khánh Vy'),
       dict(stt='17', slug='checklist-do-cam-trai', title='Checklist đồ cắm trại', kw='checklist đồ cắm trại', person='Lâm Thị Thanh Hằng')]
allp = sorted(posts + old, key=lambda p: int(p['stt']))
person = {}
for p in allp:
    k = (int(p['stt']) - 1) // 4; p['person'] = M[k]
kinds = [('Bài blog Web 2.0 (Medium / Blogger / WordPress.com / Tumblr…)', 'Viết bài 300 – 500 từ tóm tắt nội dung, chèn 1 link đến bài với anchor là từ khóa'),
         ('Chia sẻ lên Fanpage / Facebook cá nhân', 'Ảnh + 2 – 3 câu giới thiệu + link bài'),
         ('Ghim Pinterest', 'Ảnh đại diện bài, tiêu đề = tiêu đề bài, link đích = URL bài'),
         ('Trả lời câu hỏi liên quan trên Quora / Reddit', 'Trả lời đúng câu hỏi, có ích; chỉ chèn link khi thực sự liên quan'),
         ('Chia sẻ trong nhóm cộng đồng du lịch, cắm trại (đúng nội quy nhóm)', 'Chia sẻ kinh nghiệm thật, không spam, không đăng lại cùng nội dung nhiều nhóm'),
         ('Video ngắn TikTok / YouTube Shorts', 'Video 15 – 60 giây, link bài trong mô tả hoặc bio'),
         ('Google Business Profile – bài đăng', 'Bài cập nhật kèm nút "Tìm hiểu thêm" trỏ về bài'),
         ('Threads / X', 'Một chuỗi 3 – 5 ý chính + link bài'),
         ('LinkedIn (bài viết)', 'Tóm tắt góc nhìn kinh doanh / sự kiện + link'),
         ('Bookmark xã hội (Diigo, Scoop.it, Flipboard)', 'Lưu link bài kèm mô tả 1 – 2 câu')]
rows = []; n = 0
for mi, m in enumerate(M):
    mine = [p for p in allp if p['person'] == m]
    for j in range(10):
        p = mine[j % len(mine)]; kd, how = kinds[j]; n += 1
        rows.append([n, m, kd, f"{B}/{p['slug']}/", p['kw'], how, '', '', 'Chưa làm'])
sheet(wb.create_sheet('3. Backlink & social (60)'), ['STT', 'Thành viên', 'Loại / nền tảng', 'Trang đích', 'Anchor text gợi ý', 'Cách làm', 'Link đã đăng (dán vào đây)', 'Ngày', 'Trạng thái'], rows, [6, 22, 40, 48, 30, 50, 45, 12, 12])
# 4. Danh sách bài viết
rows = [[int(p['stt']), p['person'], p['title'] if 'title' in p else '', p['kw'], f"{B}/{p['slug']}/", '04/12/2026' if p['stt'] in ('5', '10', '17') else '05/12/2026'] for p in allp]
sheet(wb.create_sheet('4. 24 bài viết'), ['STT', 'Người phụ trách', 'Tiêu đề', 'Từ khóa chính', 'URL', 'Ngày đăng'], rows, [6, 22, 70, 32, 55, 12])
wb.save(OUT)
print('saved', OUT)
