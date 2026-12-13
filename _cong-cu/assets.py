# Tạo ảnh minh chứng cho báo cáo: crop ảnh Google, QR, thẻ SSL, bảng phân nhóm từ khóa
import sys,os,ssl,socket,time,html; sys.stdout.reconfigure(encoding='utf-8')
from PIL import Image
import qrcode
W=sys.argv[1]; SCR=sys.argv[2]
def crop(src,dst,box):
    Image.open(os.path.join(W,src)).crop(box).save(os.path.join(W,dst),quality=90)
crop('kw-buoc1-trends.jpg','kw-buoc1-trends.jpg',(300,100,1260,660))
crop('kw-buoc2-suggest.jpg','kw-buoc2-suggest.jpg',(520,310,1100,700))
crop('kw-buoc4-allintitle.jpg','kw-buoc4-allintitle.jpg',(90,10,1140,560))
Image.open(os.path.join(SCR,'wc_full.png')).crop((130,60,1330,640)).save(os.path.join(W,'seo-dem-tu.png'))
for name,url in [('qr-website','https://wandergo.shop'),('qr-bai-demo','https://wandergo.shop/kinh-nghiem-cam-trai-son-tra/'),
                 ('qr-didicamping','https://didicamping.com'),('qr-divivucamping','https://divivucamping.com')]:
    q=qrcode.QRCode(box_size=10,border=2); q.add_data(url); q.make(fit=True)
    q.make_image(fill_color='black',back_color='white').save(os.path.join(W,name+'.png'))
# SSL
ctx=ssl.create_default_context()
with socket.create_connection(('wandergo.shop',443)) as s:
    with ctx.wrap_socket(s,server_hostname='wandergo.shop') as ss:
        c=ss.getpeercert(); ver=ss.version(); ciph=ss.cipher()[0]
iss=dict(x[0] for x in c['issuer']); sub=dict(x[0] for x in c['subject'])
san=', '.join(v for k,v in c['subjectAltName'])
import urllib.request
class NR(urllib.request.HTTPRedirectHandler):
    def redirect_request(self,*a): return None
try: urllib.request.build_opener(NR).open('http://wandergo.shop/'); red='-'
except urllib.error.HTTPError as e: red=f"{e.code} → {e.headers['Location']}"
rows=[('Tên miền (Common Name)',sub['commonName']),('Tên miền được bảo vệ',san),('Đơn vị cấp',f"{iss['organizationName']} ({iss['commonName']})"),
 ('Hiệu lực từ',c['notBefore']),('Hết hạn',c['notAfter']),('Giao thức / mã hóa',f'{ver} – {ciph}'),('Truy cập http://wandergo.shop/',red),
 ('Trạng thái','Chứng chỉ hợp lệ, trình duyệt hiển thị ổ khóa HTTPS')]
ssl_html='<div class=card><h2>&#128274; Kiểm tra chứng chỉ SSL – https://wandergo.shop</h2><table>'+''.join(f'<tr><th>{html.escape(a)}</th><td>{html.escape(b)}</td></tr>' for a,b in rows)+'</table><p class=n>Kiểm tra ngày '+time.strftime('%d/%m/%Y')+' bằng kết nối TLS trực tiếp tới máy chủ.</p></div>'
# Phân nhóm từ khóa
import docx
d=docx.Document(sys.argv[3]); t=[t for t in d.tables if t.rows[0].cells[1].text=='Từ khóa' and 'KGR' in t.rows[0].cells[4].text][0]
groups=[];cur=None
topic=['Thuê thiết bị cắm trại','Cắm trại Sơn Trà','Hồ Hòa Trung & điểm cắm trại','Trekking Đà Nẵng','Cẩm nang đồ & kỹ năng','Team building, BBQ, dã ngoại']
for r in t.rows[1:]:
    kw=r.cells[1].text; who=r.cells[5].text
    if who: cur=[who,[]]; groups.append(cur)
    cur[1].append(kw)
g_html='<div class=card><h2>Bước 6 – Phân nhóm từ khóa theo chủ đề và thành viên</h2><div class=grid>'+''.join(
 f'<div class=g><b>{i+1}. {topic[i]}</b><i>{html.escape(w)}</i><ul>'+''.join(f'<li{" class=m" if j==0 else ""}>{html.escape(k)}</li>' for j,k in enumerate(ks))+'</ul></div>'
 for i,(w,ks) in enumerate(groups))+'</div><p class=n>Dòng tô đậm là từ khóa chính của trụ cột; các từ khóa còn lại dùng làm bài vệ tinh hoặc từ khóa phụ. Mỗi nhóm chỉ thuộc 1 thành viên để tránh ăn thịt từ khóa.</p></div>'
css='''<style>body{margin:0;font-family:Segoe UI,Arial;background:#fff}.card{width:1100px;padding:28px;border:1px solid #d6dde3;border-radius:10px;margin:10px}
h2{margin:0 0 18px;color:#1f5d3a;font-size:24px}table{border-collapse:collapse;width:100%;font-size:17px}th,td{border:1px solid #dde3e8;padding:10px 14px;text-align:left}
th{background:#eef5f0;width:34%}.n{color:#555;font-size:14px;margin:14px 0 0}.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.g{border:1px solid #cfe0d4;border-radius:8px;padding:12px 14px;background:#f8fbf9;font-size:15px}.g b{color:#1f5d3a;display:block}.g i{color:#666;font-size:13px}
ul{margin:6px 0 0;padding-left:18px}li{margin:2px 0}li.m{font-weight:700;color:#c2571a}</style>'''
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(channel='chrome',headless=True); pg=b.new_page(viewport={'width':1160,'height':600},device_scale_factor=1.5)
    for name,body in [('seo-https',ssl_html),('kw-buoc6-phan-nhom',g_html)]:
        pg.set_content(css+body); pg.locator('.card').screenshot(path=os.path.join(W,name+'.png'))
print('done',groups[0])
