# Lấy phần nội dung bài demo, dán vào wordcounter.net và chụp kết quả
import sys,time; sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
OUT=sys.argv[1]; URL='https://wandergo.shop/kinh-nghiem-cam-trai-son-tra/'
with sync_playwright() as p:
    b=p.chromium.launch(channel='chrome',headless=True); pg=b.new_context(viewport={'width':1440,'height':900},locale='vi-VN').new_page()
    pg.goto(URL)
    for i in range(20):
        time.sleep(2)
        if 'Checking' not in pg.title(): break
    txt=pg.evaluate("""()=>{const e=document.querySelector('.entry-content')||document.querySelector('article');
      const c=e.cloneNode(true); c.querySelectorAll('.ez-toc-container,#ez-toc-container,script,style').forEach(x=>x.remove()); return c.innerText}""")
    print('local words',len(txt.split()))
    open(OUT+'/_demo.txt','w',encoding='utf-8').write(txt)
    pg.goto('https://wordcounter.net/'); time.sleep(4); print(pg.title())
    pg.fill('#box', txt); time.sleep(3)
    pg.screenshot(path=OUT+'/wc_full.png'); print(pg.inner_text('#word_count') if pg.query_selector('#word_count') else 'no id')
