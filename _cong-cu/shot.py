import sys,time; sys.stdout.reconfigure(encoding='utf-8')
from playwright.sync_api import sync_playwright
OUT=sys.argv[1]; jobs=[a.split('=',1) for a in sys.argv[2:]]
with sync_playwright() as p:
    b=p.chromium.launch(channel='chrome',headless=True); pg=b.new_context(viewport={'width':1440,'height':900},locale='vi-VN').new_page()
    for name,u in jobs:
        pg.goto(u)
        for i in range(20):
            time.sleep(2)
            if 'Checking' not in pg.title(): break
        pg.wait_for_load_state('networkidle'); time.sleep(1.5)
        pg.evaluate("window.scrollTo(0,document.body.scrollHeight)"); time.sleep(1.5); pg.evaluate("window.scrollTo(0,0)"); time.sleep(0.5)
        pg.screenshot(path=f'{OUT}/{name}.png',full_page=True); print(name, pg.title())
