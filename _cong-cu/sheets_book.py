# Tạo workbook để tải lên Google Sheets (bảng từ khóa, plan content, entity, backlink)
import sys, json, openpyxl, docx
from openpyxl.styles import Font, PatternFill, Alignment
sys.stdout.reconfigure(encoding='utf-8')
ROOT = sys.argv[1]; OUT = sys.argv[2]
kit = openpyxl.load_workbook(f'{ROOT}/Bộ entity - backlink WanderGo.xlsx')
posts = json.load(open(f'{ROOT}/Nội dung bài viết/_posts.json', encoding='utf-8'))
d = docx.Document(f'{ROOT}/Đồ án SEO IS425 - Nhóm 4 - WanderGo (bản gộp).docx')
t = [t for t in d.tables if [c.text for c in t.rows[0].cells][:2] == ['STT', 'Từ khóa'] and 'KGR' in t.rows[0].cells[4].text][0]
topics = ['Thuê thiết bị cắm trại', 'Cắm trại Sơn Trà', 'Hồ Hòa Trung & điểm cắm trại', 'Trekking Đà Nẵng', 'Cẩm nang đồ & kỹ năng', 'Team building, BBQ, dã ngoại']
kw2url = {p['kw'].lower(): 'https://wandergo.shop/' + p['slug'] + '/' for p in posts}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Nghiên cứu từ khóa'
ws.append(['STT', 'Từ khóa', 'Chủ đề', 'Người phụ trách', 'Volume', 'Allintitle', 'KGR', 'Bài viết nhắm từ khóa'])
who = None
for i, r in enumerate(t.rows[1:]):
    c = [x.text for x in r.cells]
    who = c[5] or who
    v = lambda s: None if s.strip() in ('...', '') else s
    ws.append([int(c[0]), c[1], topics[i // 8], who, v(c[2]), v(c[3]), v(c[4]), kw2url.get(c[1].lower(), '')])
ws2 = wb.create_sheet('Plan content')
ws2.append(['STT', 'Tiêu đề bài viết', 'Từ khóa chính', 'Người thực hiện', 'Ngày đăng', 'Số từ', 'URL'])
src = kit['4. 24 bài viết']
for row in src.iter_rows(min_row=2, values_only=True):
    stt, person, title, kw, url, date = row[:6]
    words = next((p.get('words') for p in posts if url.rstrip('/').endswith(p['slug'])), None)
    ws2.append([stt, title, kw, person, date, words, url])
for name, title in [('1. Thông tin khai báo', 'Thông tin khai báo'), ('2. Entity (60)', 'Entity (60)'), ('3. Backlink & social (60)', 'Backlink & social (60)')]:
    s = kit[name]; w = wb.create_sheet(title)
    for row in s.iter_rows(values_only=True): w.append(list(row))
for w in wb:
    for c in w[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F5D3A'); c.alignment = Alignment(wrap_text=True, vertical='center')
    for col in w.columns:
        L = max(len(str(c.value or '')) for c in col)
        w.column_dimensions[col[0].column_letter].width = min(max(10, L * 0.9), 60)
    w.freeze_panes = 'A2'
wb.save(OUT); print('ok', [w.title for w in wb])
