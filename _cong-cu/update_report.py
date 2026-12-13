import sys, json, re, copy, glob
import docx
sys.stdout.reconfigure(encoding='utf-8')
ROOT = sys.argv[1]
B = 'https://wandergo.shop'
posts = json.load(open(ROOT + '/Nội dung bài viết/_posts.json', encoding='utf-8'))
P = {int(p['stt']): p for p in posts}
P[5] = dict(title='Kinh nghiệm cắm trại Sơn Trà: thời điểm, lịch trình và lưu ý quan trọng', kw='kinh nghiệm cắm trại sơn trà', slug='kinh-nghiem-cam-trai-son-tra')
P[10] = dict(title='5 địa điểm cắm trại Đà Nẵng đẹp, dễ đi cho cuối tuần', kw='địa điểm cắm trại đà nẵng', slug='dia-diem-cam-trai-da-nang')
P[17] = dict(title='Checklist đồ cắm trại đầy đủ cho người mới: chuẩn bị gì để không thiếu?', kw='checklist đồ cắm trại', slug='checklist-do-cam-trai')
date = lambda n: '04/12/2026' if n in (5, 10, 17) else '05/12/2026'
CR = json.load(open(ROOT + '/Ảnh website/_crawl.json', encoding='utf-8'))
fmt = lambda n: f'{n:,}'.replace(',', '.')

def set_cell(c, text):
    p = c.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]: r.text = ''
    else: p.add_run(text)
    for extra in c.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)

def sub_par(p, old, new):
    if old not in p.text: return False
    for r in p.runs:
        if old in r.text: r.text = r.text.replace(old, new); return True
    full = p.text.replace(old, new); p.runs[0].text = full
    for r in p.runs[1:]: r.text = ''
    return True

def table_by_header(d, *starts):
    for t in d.tables:
        h = [c.text.strip() for c in t.rows[0].cells]
        if all(any(x.startswith(s) for x in h) for s in starts): return t

def edit(path):
    d = docx.Document(path); log = []
    # structure table: rewrite post rows
    t = table_by_header(d, 'Tầng', 'Tên trang', 'URL')
    if t:
        rows = [r for r in t.rows if r.cells[1].text.startswith('Bài viết:')]
        if rows:
            first = rows[0]
            tmpl = copy.deepcopy(first._tr)
            for r in rows[1:]: r._tr.getparent().remove(r._tr)
            anchor = first._tr
            items = sorted(P)
            set_cell(first.cells[1], 'Bài viết: ' + P[items[0]]['title']); set_cell(first.cells[2], f"{B}/{P[items[0]]['slug']}/")
            for n in items[1:]:
                tr = copy.deepcopy(tmpl); anchor.addnext(tr); anchor = tr
                row = docx.table._Row(tr, t)
                set_cell(row.cells[0], ''); set_cell(row.cells[1], 'Bài viết: ' + P[n]['title']); set_cell(row.cells[2], f"{B}/{P[n]['slug']}/")
            log.append('structure %d posts' % len(items))
    # plan content
    t = table_by_header(d, 'STT', 'Tiêu đề bài viết', 'Từ khóa chính')
    if t:
        for r in t.rows[1:]:
            n = int(r.cells[0].text.strip()); set_cell(r.cells[1], P[n]['title']); set_cell(r.cells[2], P[n]['kw']); set_cell(r.cells[4], date(n))
        log.append('plan')
    t = table_by_header(d, 'STT', 'Người thực hiện', 'Link bài viết')
    if t:
        for r in t.rows[1:]:
            n = int(r.cells[0].text.strip()); set_cell(r.cells[2], f"{B}/{P[n]['slug']}/")
        log.append('links')
    t = table_by_header(d, 'Website', 'Chỉ số KPIs', 'Mục tiêu', 'Thực tế')
    if t:
        for r in t.rows:
            if r.cells[1].text.strip() == 'Tổng số bài viết': set_cell(r.cells[3], '24'); set_cell(r.cells[4], '100%'); log.append('kpi')
    t = table_by_header(d, 'Yếu tố', 'Ưu điểm', 'Nhược điểm')
    if t:
        for r in t.rows:
            c = r.cells[2]
            if 'Số bài viết mới đạt 3/24' in c.text:
                set_cell(c, 'Đã đăng đủ 24/24 bài nhưng các bài mới đăng ngày 04 – 05/12/2026 nên chưa có dữ liệu hiển thị, nhấp, thứ hạng; LCP trên di động 3,2 giây do CSS và font chặn hiển thị.')
                log.append('5.4')
    t = table_by_header(d, 'Tab', 'Kết quả audit lần 1')
    if t:
        hdr = t.rows[0].cells[3]; set_cell(hdr, 'Kết quả audit lần 2 (05/12, đủ 24 bài)')
        for r in t.rows[1:]:
            k = r.cells[0].text.strip()
            if k == 'Internal': set_cell(r.cells[3], f"{CR['crawled']} URL, {CR['html']} trang HTML, {CR['indexable']} trang index; {fmt(CR['internal_links_total'])} liên kết nội bộ, 0 trang mồ côi")
            if k == 'Security': set_cell(r.cells[3], f"{CR['https']}/{CR['crawled']} URL HTTPS, 0 URL HTTP")
            if k == 'Response Codes': set_cell(r.cells[3], f"2xx: {CR['crawled']}; 3xx, 4xx, 5xx: 0")
            if k == 'Page Titles': set_cell(r.cells[2], r.cells[2].text + '; trang 2 của chuyên mục trùng title trang 1 → tăng số bài mỗi trang lên 30, bỏ phân trang')
            if k == 'Meta Description': set_cell(r.cells[2], r.cells[2].text + '; sau khi đăng 21 bài mới, rút gọn 12 mô tả dài trên 155 ký tự')
            if k == 'Images':
                set_cell(r.cells[2], 'Nén lại WebP dưới 100KB; với ảnh dùng cho bài mới, tải bản rộng 1024px để mọi kích thước WordPress tự sinh cũng dưới 100KB')
                set_cell(r.cells[3], f"{CR['images']['total']} ảnh, 0 ảnh trên 100KB, 1 ảnh thiếu alt (avatar)")
        log.append('audit table')
    for p in d.paragraphs:
        if sub_par(p, 'Các bài viết có ghi chú "dự kiến" thuộc kế hoạch nội dung và sẽ được đăng dần trong quá trình SEO.', 'Tầng 3 gồm 2 chuyên mục và 24 bài viết đã đăng trên website.'): log.append('struct para')
        if sub_par(p, 'Audit được chạy 2 lần trong ngày 04/12/2026: lần 1 để tìm lỗi, lần 2 sau khi nhóm đã sửa để xác nhận kết quả.',
                   'Audit được chạy 2 lần: lần 1 ngày 04/12/2026 để tìm lỗi, lần 2 ngày 05/12/2026 sau khi nhóm đã sửa lỗi và đăng đủ 24 bài để xác nhận kết quả.'): log.append('audit intro')
        if sub_par(p, 'Tổng số internal link: 1.366 liên kết trên 28 trang HTML.', f"Tổng số internal link: {fmt(CR['internal_links_total'])} liên kết trên {CR['html']} trang HTML."): log.append('il')
        if sub_par(p, '8 sản phẩm, 3 bài viết, 2 danh mục bài viết', '8 sản phẩm, 24 bài viết, 2 danh mục bài viết'): log.append('il2')
        if sub_par(p, 'Số URL HTTPS: 39 / tổng 39 URL.', f"Số URL HTTPS: {CR['https']} / tổng {CR['crawled']} URL."): log.append('sec')
        if sub_par(p, '2xx: 39 URL.', f"2xx: {CR['crawled']} URL."): log.append('rc')
        if sub_par(p, '; các trang nhóm đổi đường dẫn trong quá trình làm được chuyển hướng 301 bằng Rank Math.', '.'): log.append('rm 301 claim')
        if sub_par(p, 'Tổng số URL: 39.', f"Tổng số URL: {CR['crawled']}."): log.append('url')
        for lab in ('Title', 'Meta description', 'H1'):
            sub_par(p, 'Tổng số: 24 trang được index', f"Tổng số: {CR['indexable']} trang được index")
            sub_par(p, 'Tổng số: 24.', f"Tổng số: {CR['indexable']}.")
        if sub_par(p, 'Tổng số ảnh: 36.', f"Tổng số ảnh: {CR['images']['total']}."): log.append('img')
    d.save(path); print(path.split('/')[-1], log)

for f in sorted(glob.glob(ROOT + '/*.docx')):
    if 'Chương 1' in f or 'Chương 2' in f: continue
    edit(f.replace('\\', '/'))
