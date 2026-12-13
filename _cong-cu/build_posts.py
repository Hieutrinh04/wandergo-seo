import re, json, glob, sys, requests
sys.stdout.reconfigure(encoding='utf-8')
D = sys.argv[1]
H = {'User-Agent': 'Mozilla/5.0 Chrome/131'}
med = {m['id']: m['source_url'] for m in requests.get('https://wandergo.shop/wp-json/wp/v2/media?per_page=100&_fields=id,source_url', headers=H).json()}
posts = []
for f in sorted(glob.glob(D + '/bai-*.txt')):
    for chunk in open(f, encoding='utf-8').read().split('=====')[1:]:
        head, body = chunk.split('-----', 1)
        meta = dict(l.split(': ', 1) for l in head.strip().splitlines())
        out = []
        for blk in re.findall(r'(<(h2|h3|p|ul|ol|figure)[\s\S]*?</\2>)', body):
            html, tag = blk
            if tag == 'h2': out.append(f'<!-- wp:heading -->\n{html.replace("<h2>", "<h2 class=\"wp-block-heading\">")}\n<!-- /wp:heading -->')
            elif tag == 'h3': out.append(f'<!-- wp:heading {{"level":3}} -->\n{html.replace("<h3>", "<h3 class=\"wp-block-heading\">")}\n<!-- /wp:heading -->')
            elif tag == 'p': out.append(f'<!-- wp:paragraph -->\n{html}\n<!-- /wp:paragraph -->')
            elif tag == 'ul': out.append(f'<!-- wp:list -->\n{html.replace("<ul>", "<ul class=\"wp-block-list\">")}\n<!-- /wp:list -->')
            elif tag == 'ol': out.append(f'<!-- wp:list {{"ordered":true}} -->\n{html.replace("<ol>", "<ol class=\"wp-block-list\">")}\n<!-- /wp:list -->')
            elif tag == 'figure':
                i = int(meta['img2']); alt = re.search(r'alt="([^"]*)"', html).group(1); cap = re.search(r'<figcaption>(.*?)</figcaption>', html).group(1)
                url = med[i]
                out.append(f'<!-- wp:image {{"id":{i},"sizeSlug":"large","linkDestination":"none"}} -->\n<figure class="wp-block-image size-large"><img src="{url}" alt="{alt}" class="wp-image-{i}"/><figcaption class="wp-element-caption">{cap}</figcaption></figure>\n<!-- /wp:image -->')
        text = re.sub(r'<[^>]+>', ' ', body)
        words = len(text.split())
        kwc = text.lower().count(meta['kw'])
        posts.append(dict(meta, content='\n\n'.join(out), words=words, kwc=kwc))
        print(meta['stt'].rjust(2), words, 'kw', kwc, len(meta['seo_title']), len(meta['desc']), meta['slug'])
json.dump(posts, open(D + '/_posts.json', 'w', encoding='utf-8'), ensure_ascii=False)
print(len(posts))
