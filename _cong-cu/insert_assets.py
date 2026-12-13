# Chèn ảnh minh chứng, QR và số liệu đã kiểm chứng vào báo cáo (bản gộp + file chương)
# Dùng: python -I insert_assets.py <thư mục dự án>
import sys, os, re, copy, glob
sys.stdout.reconfigure(encoding='utf-8')
import docx
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = sys.argv[1]
IMG = os.path.join(ROOT, 'Ảnh website')


def all_pars(d):
    out = list(d.paragraphs)
    for t in d.tables:
        for r in t.rows:
            for c in r.cells:
                out += c.paragraphs
    return out


def unhighlight(p):
    for r in p.runs:
        r.font.highlight_color = None


def set_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
    else:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    unhighlight(p)


def to_image(p, img, w):
    set_text(p, '')
    p.runs[0].add_picture(os.path.join(IMG, img), width=Cm(w))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)


def find(d, text, start=True):
    for p in all_pars(d):
        if (p.text.startswith(text) if start else p.text == text):
            return p
    return None


def caption_template(d):
    for p in d.paragraphs:
        if re.match(r'Hình \d+\.\d+\. ', p.text) and not p.style.name.lower().startswith('toc'):
            return p
    return None


def add_caption_after(d, p, text):
    tpl = caption_template(d)
    new = copy.deepcopy(tpl._p)
    p._p.addnext(new)
    cp = docx.text.paragraph.Paragraph(new, p._parent)
    set_text(cp, text)
    return cp


def insert_par_after(p, text=''):
    new = copy.deepcopy(p._p)
    p._p.addnext(new)
    np_ = docx.text.paragraph.Paragraph(new, p._parent)
    set_text(np_, text)
    return np_


def img_with_caption(d, placeholder, img, w, caption):
    p = find(d, placeholder)
    if not p:
        return False
    to_image(p, img, w)
    if caption:
        add_caption_after(d, p, caption)
    return True


def process(path):
    d = docx.Document(path)
    done = []
    # --- Chương 1: website + QR
    p = find(d, 'Website: (cập nhật')
    if p:
        p.runs[1].text = 'https://wandergo.shop (quét mã QR bên dưới để truy cập)'
        unhighlight(p)
        q = insert_par_after(p, '')
        to_image(q, 'qr-website.png', 3.2)
        done.append('ch1 website')
    # --- Chương 2: link website, QR đối thủ
    p = find(d, 'Kênh thực hiện chính:')
    if p and '(chèn link website)' in p.text:
        for r in p.runs:
            if r.text == '(chèn link website)':
                r.text = 'https://wandergo.shop'
        unhighlight(p)
        done.append('ch2 link')
    qrs = [p for p in all_pars(d) if p.text == '(chèn ảnh QR)']
    for p, img in zip(qrs, ['qr-didicamping.png', 'qr-divivucamping.png']):
        to_image(p, img, 2.6)
        done.append('ch2 ' + img)
    # --- Chương 3: hosting
    p = find(d, '- Hosting:')
    if p and 'ghi rõ tên gói' in p.text:
        for r in p.runs:
            if 'ghi rõ tên gói' in r.text:
                r.text = '– gói Single Web Hosting, thời hạn sử dụng đến 04/01/2027'
        unhighlight(p)
        done.append('ch3 hosting')
    if img_with_caption(d, '[Chèn ảnh chụp màn hình trang quản lý hosting', 'hpanel.jpg', 15.5, None):
        done.append('ch3 hpanel')
    # --- Chương 4: nghiên cứu từ khóa
    steps = {
        '[Chèn ảnh demo bước 1]': ('kw-buoc1-trends.jpg', 14.5, 'Hình 4.1. Bước 1 – So sánh mức độ quan tâm các từ khóa hạt giống trên Google Trends (Việt Nam, 12 tháng)'),
        '[Chèn ảnh demo bước 2]': ('kw-buoc2-suggest.jpg', 11, 'Hình 4.2. Bước 2 – Mở rộng từ khóa bằng Google Suggest'),
        '[Chèn ảnh demo bước 4]': ('kw-buoc4-allintitle.jpg', 15, 'Hình 4.3. Bước 4 – Kiểm tra allintitle:"kinh nghiệm cắm trại sơn trà" (khoảng 314 kết quả, 05/12/2026)'),
        '[Chèn ảnh demo bước 6]': ('kw-buoc6-phan-nhom.png', 15.5, 'Hình 4.4. Bước 6 – Phân nhóm từ khóa theo chủ đề và thành viên phụ trách'),
    }
    for ph, (img, w, cap) in steps.items():
        if img_with_caption(d, ph, img, w, cap):
            done.append(ph)
    p = find(d, '[Chèn ảnh demo bước 3]')
    if p:
        set_text(p, '[Nhóm chèn ảnh Google Keyword Planner – lượng tìm kiếm trung bình hằng tháng của từ khóa]')
    p = find(d, '[Chèn ảnh demo bước 5]')
    if p:
        set_text(p, '[Nhóm chèn ảnh bảng tính KGR sau khi có Volume ở bước 3]')
    # Allintitle trong bảng nghiên cứu và bảng bài demo
    for t in d.tables:
        h = [c.text for c in t.rows[0].cells]
        if len(h) >= 5 and h[1] == 'Từ khóa' and h[3] == 'Allintitle':
            for r in t.rows[1:]:
                if r.cells[1].text == 'kinh nghiệm cắm trại sơn trà':
                    set_text(r.cells[3].paragraphs[0], '314')
                    done.append('allintitle bảng 4.1')
    p = find(d, 'Allintitle: ...', start=False)
    if p:
        set_text(p, 'Allintitle: 314 (tra ngày 05/12/2026)')
    p = find(d, 'ảnh từ bảng nghiên cứu từ khóa', start=False)
    if p:
        to_image(p, 'kw-buoc4-allintitle.jpg', 5.2)
    # QR bài demo
    p = find(d, '[Ảnh QR bài demo]')
    if p:
        to_image(p, 'qr-bai-demo.png', 3.2)
        done.append('qr demo')
    # Mật độ từ khóa, số từ
    p = find(d, 'Cụm "kinh nghiệm cắm trại Sơn Trà" xuất hiện')
    if p:
        p.runs[0].text = ('Cụm "kinh nghiệm cắm trại Sơn Trà" xuất hiện 7 lần trong 1.226 từ nội dung bài (chưa tính title và H1), '
                          'rải ở câu mở bài, các thẻ H2, thân bài và kết bài; tính theo số từ của cụm (4 từ) mật độ khoảng 2,3%, '
                          'nằm trong khoảng khuyến nghị 1 – 3%. ')
        done.append('density')
    p = find(d, '1.362 từ (phần nội dung bài')
    if p:
        set_text(p, '1.226 từ (đếm bằng WordCounter ngày 05/12/2026, chỉ phần nội dung bài, không tính menu, mục lục, footer), đạt mức khuyến nghị từ 1.200 từ.')
    p = find(d, 'ảnh công cụ đếm từ', start=False)
    if p:
        to_image(p, 'seo-dem-tu.png', 5.2)
        done.append('word count img')
    # Google đã lập chỉ mục bài demo
    if img_with_caption(d, '[Chèn ảnh tìm kiếm site:wandergo.shop/kinh-nghiem', 'gsc-site-bai-demo.png', 14,
                        'Hình 4.7. Bài viết demo đã xuất hiện trên Google khi tìm site:wandergo.shop/kinh-nghiem-cam-trai-son-tra/ (05/12/2026)'):
        done.append('site: img')
    # HTTPS
    p = find(d, '[Chèn ảnh thanh địa chỉ trình duyệt')
    if p:
        to_image(p, 'seo-https.png', 15)
        done.append('https img')
    p = find(d, '- Chứng chỉ SSL (HTTPS):')
    if p and 'Let' not in p.text:
        p.runs[-1].text = (' Toàn bộ website chạy trên giao thức HTTPS với chứng chỉ SSL miễn phí Let\'s Encrypt do Hostinger cấp tự động '
                           '(hiệu lực 04/12/2026 – 04/03/2027, giao thức TLS 1.3); truy cập http:// được chuyển hướng 301 sang https://. '
                           'HTTPS bảo mật dữ liệu người dùng và là yếu tố xếp hạng của Google.')
        done.append('ssl text')
    # Đánh số lại hình chương 4 theo thứ tự xuất hiện
    n = 0
    for p in d.paragraphs:
        if re.match(r'Hình 4\.\d+\. ', p.text) and not p.style.name.lower().startswith('toc'):
            n += 1
            new = re.sub(r'^Hình 4\.\d+\.', f'Hình 4.{n}.', p.text)
            if new != p.text:
                set_text(p, new)
    d.save(path)
    print(os.path.basename(path), '| hình ch4:', n, '|', done)


files = [os.path.join(ROOT, 'Đồ án SEO IS425 - Nhóm 4 - WanderGo (bản gộp).docx')] + \
        [f for f in glob.glob(os.path.join(ROOT, 'Chương *.docx'))]
if len(sys.argv) > 2:
    files = [os.path.join(ROOT, a) for a in sys.argv[2:]]
for f in files:
    process(f)
