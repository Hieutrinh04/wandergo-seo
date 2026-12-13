"""Site crawler for the technical audit (Screaming Frog-style numbers)."""
import sys, json, re, time, urllib.parse as up
from collections import Counter
import requests
from html.parser import HTMLParser
sys.stdout.reconfigure(encoding='utf-8')
OUT = sys.argv[1]
B = 'https://wandergo.shop'
S = requests.Session(); S.headers.update({'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36'})
class P(HTMLParser):
    def __init__(s):
        super().__init__(); s.links=[]; s.imgs=[]; s.title=''; s._t=False; s.meta=None; s.h1=[]; s._h1=False; s.canon=None; s.robots=''
    def handle_starttag(s, t, a):
        a = dict(a)
        if t == 'a' and a.get('href'): s.links.append(a['href'])
        elif t == 'img': s.imgs.append((a.get('src') or a.get('data-src') or '', a.get('alt')))
        elif t == 'title': s._t = True
        elif t == 'meta' and a.get('name') == 'description': s.meta = a.get('content', '')
        elif t == 'meta' and a.get('name') == 'robots': s.robots = a.get('content', '')
        elif t == 'link' and a.get('rel') == 'canonical': s.canon = a.get('href')
        elif t == 'h1': s._h1 = True; s.h1.append('')
    def handle_endtag(s, t):
        if t == 'title': s._t = False
        if t == 'h1': s._h1 = False
    def handle_data(s, d):
        if s._t: s.title += d
        if s._h1: s.h1[-1] += d
def norm(u, base):
    u = up.urljoin(base, u.strip()).split('#')[0]
    if u.rstrip('/') == B: u = B + '/'
    return u
def skip(u):
    return any(k in u for k in ('/wp-admin','add-to-cart','/wp-json','xmlrpc','/feed','wp-login','?replytocom','add_to_wishlist','remove_item','/cart/?','orderby=','?s=','/comments/'))
seeds = [B + '/']
for sub in re.findall(r'<loc>([^<]+)</loc>', S.get(B + '/sitemap_index.xml').text):
    seeds += re.findall(r'<loc>([^<]+?)</loc>', S.get(sub).text)
seeds = [u for u in dict.fromkeys(seeds) if not u.endswith(('.webp','.png','.jpg'))]
queue=list(seeds); seen=set(); pages={}; ext=Counter(); inlinks=Counter(); resp={}; img_seen={}
while queue and len(seen) < 300:
    u = queue.pop(0)
    if u in seen: continue
    seen.add(u)
    try: r = S.get(u, allow_redirects=False, timeout=30)
    except Exception: resp[u]='ERR'; continue
    resp[u] = r.status_code
    if r.status_code in (301,302,307,308):
        loc = norm(r.headers.get('location',''), u)
        if loc.startswith(B) and not skip(loc): queue.append(loc)
        continue
    if 'text/html' not in r.headers.get('content-type',''): continue
    p = P(); p.feed(r.text); il=el=0
    for h in p.links:
        if h.startswith(('mailto:','tel:','javascript:')): continue
        v = norm(h, u)
        if v.startswith(B):
            il += 1
            if not skip(v):
                inlinks[v] += 1
                if v not in seen: queue.append(v)
        elif v.startswith('http'): el += 1; ext[up.urlparse(v).netloc] += 1
    imgs=[]
    for src, alt in p.imgs:
        if not src or src.startswith('data:'): continue
        s = norm(src, u)
        if s not in img_seen:
            try: img_seen[s] = int(S.head(s, timeout=20).headers.get('content-length', 0))
            except Exception: img_seen[s] = 0
        imgs.append((s, alt))
    pages[u] = dict(title=p.title.strip(), meta=p.meta, h1=[x.strip() for x in p.h1], canon=p.canon, robots=p.robots, internal=il, external=el, imgs=imgs)
    time.sleep(0.15)
idx = {u:d for u,d in pages.items() if 'noindex' not in d['robots']}
t = Counter(d['title'] for d in idx.values()); m = Counter(d['meta'] for d in idx.values() if d['meta'])
alt_all = {}
for d in pages.values():
    for s,a in d['imgs']: alt_all.setdefault(s,a)
rep = {'crawled':len(resp),'html':len(pages),'indexable':len(idx),
 'codes_detail':Counter(resp.values()),'non2xx':{u:c for u,c in resp.items() if c!=200},
 'https':sum(1 for u in resp if u.startswith('https://')),'http':sum(1 for u in resp if u.startswith('http://')),
 'internal_links_total':sum(d['internal'] for d in pages.values()),'external_links_total':sum(d['external'] for d in pages.values()),
 'external_domains':ext.most_common(),'orphans':[u for u in seeds if inlinks[u]==0 and u!=B+'/'],
 'url_issues':{'over115':[u for u in resp if len(u)>115],'upper':[u for u in resp if re.search(r'[A-Z]',up.urlparse(u).path)],'underscore':[u for u in resp if '_' in up.urlparse(u).path and not u.endswith('.xml')],'params':[u for u in resp if '?' in u]},
 'title':{'missing':[u for u,d in idx.items() if not d['title']],'duplicate':[x for x,n in t.items() if n>1],'over60':[(u,len(d['title'])) for u,d in idx.items() if len(d['title'])>60],'below30':[(u,len(d['title'])) for u,d in idx.items() if len(d['title'])<30]},
 'meta':{'missing':[u for u,d in idx.items() if not d['meta']],'duplicate':[x for x,n in m.items() if n>1],'over155':[(u,len(d['meta'])) for u,d in idx.items() if d['meta'] and len(d['meta'])>155],'below70':[(u,len(d['meta'])) for u,d in idx.items() if d['meta'] and len(d['meta'])<70]},
 'h1':{'missing':[u for u,d in idx.items() if not d['h1']],'multiple':[u for u,d in idx.items() if len(d['h1'])>1],'duplicate':[x for x,n in Counter(d['h1'][0] for d in idx.values() if d['h1']).items() if n>1],'over70':[(u,len(d['h1'][0])) for u,d in idx.items() if d['h1'] and len(d['h1'][0])>70]},
 'images':{'total':len(alt_all),'over100kb':sorted([(s,img_seen[s]) for s in alt_all if img_seen.get(s,0)>100*1024],key=lambda x:-x[1]),'missing_alt':[s for s,a in alt_all.items() if a is None or not a.strip()],'alt_over100':[s for s,a in alt_all.items() if a and len(a)>100]},
 'pages':{u:{k:v for k,v in d.items() if k!='imgs'} for u,d in pages.items()}}
json.dump(rep, open(f'{OUT}/_crawl.json','w',encoding='utf-8'), ensure_ascii=False, indent=1, default=list)
for k in ('crawled','html','indexable','codes_detail','non2xx','https','http','internal_links_total','external_links_total','external_domains','orphans','url_issues','title','meta','h1'): print(k,':',rep[k])
print('images:',rep['images']['total'],'over100',len(rep['images']['over100kb']),'noalt',len(rep['images']['missing_alt']),'alt>100',len(rep['images']['alt_over100']))
