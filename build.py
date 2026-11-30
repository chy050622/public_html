"""단일 HTML(ebook-viewer-single.html)과 배포용 ZIP을 만듭니다.  사용: python3 test/build.py <출력폴더>"""
import sys, os, json, gzip, base64, zipfile, re
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
out = sys.argv[1]; os.makedirs(out, exist_ok=True)
rd = lambda p: open(os.path.join(root, p), encoding='utf-8').read()

# 1) 내장 리소스 묶음 (pdf.js 본체·워커·cmap·표준 글꼴·wasm)
files = []
for d in ['lib/pdf.min.mjs', 'lib/pdf.worker.min.mjs']: files.append(d)
for sub in ['cmaps', 'standard_fonts', 'wasm']:
    for f in sorted(os.listdir(os.path.join(root, 'assets/lib', sub))):
        if f.startswith('LICENSE') or f.endswith('.js') and 'fallback' not in f and 'quickjs' not in f: pass
        if f.startswith('LICENSE'): continue
        files.append(f'lib/{sub}/{f}')
head, blob, off = {}, bytearray(), 0
for f in files:
    b = open(os.path.join(root, 'assets', f), 'rb').read()
    head[f] = [off, len(b)]; blob += b; off += len(b)
hj = json.dumps(head).encode()
raw = len(hj).to_bytes(4, 'little') + hj + bytes(blob)
b64 = base64.b64encode(gzip.compress(raw, 9)).decode()

# 2) 단일 HTML
html = rd('index.html')
css = rd('style.css')
html = html.replace('<link rel="stylesheet" href="style.css">', '<style>\n' + css + '\n</style>')
def inline(path):
    return '<script>\n' + rd(path).replace('</script', '<\\/script') + '\n</script>'
html = re.sub(r'<script src="assets/lib/jszip.min.js"></script>\s*<script src="assets/docx-render.js"></script>\s*<script src="script.js"></script>',
    lambda m: '<script>window.__EBOOK_EMBED__={data:"' + b64 + '"};</script>\n' + inline('assets/lib/jszip.min.js') + '\n' + inline('assets/docx-render.js') + '\n' + inline('script.js'), html)
assert '__EBOOK_EMBED__' in html
open(os.path.join(out, 'ebook-viewer-single.html'), 'w', encoding='utf-8').write(html)

# 3) ZIP (index.html 이 최상위)
zp = os.path.join(out, 'ebook-viewer-source.zip')
with zipfile.ZipFile(zp, 'w', zipfile.ZIP_DEFLATED) as z:
    for n in ['index.html', 'style.css', 'script.js', 'README.md', '.nojekyll', 'netlify.toml']:
        p = os.path.join(root, n)
        if os.path.exists(p): z.write(p, n)
    for dp, _, fs in os.walk(os.path.join(root, 'assets')):
        for f in fs:
            full = os.path.join(dp, f); z.write(full, os.path.relpath(full, root))
    z.write(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'build.py'), 'tools/build.py')
    z.write(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'serve.py'), 'tools/serve.py')
print('ok', os.path.getsize(os.path.join(out, 'ebook-viewer-single.html')), os.path.getsize(zp))
