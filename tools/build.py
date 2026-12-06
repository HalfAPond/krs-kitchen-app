#!/usr/bin/env python3
"""Build the two deployable pieces from the source folders. Nothing here talks to the network.

  dist/Code.gs        one paste-ready Apps Script file (the .gs files in apps-script/ stitched together,
                      the two web pages embedded as strings, and the Worker's RPC allow-list filled in)
  worker/build/*      the Cloudflare Worker modules plus the page the iPad loads (app + fetch shim + PWA tags)

Run from the repo root:  python3 tools/build.py
"""
import hashlib, json, os, re, shutil, sys
R = os.path.normpath(os.path.dirname(os.path.abspath(__file__)) + '/..')
rd = lambda p: open(os.path.join(R, p), encoding='utf-8').read()
def wr(p, s):
    p = os.path.join(R, p); os.makedirs(os.path.dirname(p), exist_ok=True)
    open(p, 'wb' if isinstance(s, bytes) else 'w', **({} if isinstance(s, bytes) else {'encoding': 'utf-8'})).write(s)
md5 = lambda s: hashlib.md5(s.encode()).hexdigest()

html = rd('web/kitchen-app.html')

# 1) stitch the Apps Script project into one file
main = rd('apps-script/scan-station.gs')
def include(m):
    return rd('apps-script/' + m.group(1)).strip('\n') + '\n'
main = re.sub(r'/\*@INCLUDE ([A-Za-z0-9_.-]+)\*/', include, main)
def embed(m):
    return json.dumps(rd('web/' + m.group(1)))
main = re.sub(r'/\*@HTML ([A-Za-z0-9_.-]+)\*/', embed, main)

# 2) RPC allow-list: names the screen calls that also exist as top-level server functions
client = set(re.findall(r"['\"]((?:kitchen|s31)[A-Z][A-Za-z0-9_]*)['\"]", html))
server = set(re.findall(r"^\s*function ((?:kitchen|s31)[A-Za-z0-9_]*)\s*\(", main, re.M))
rpc = sorted(n for n in client & server if not n.endswith('_') and not n.endswith('Menu'))
m = re.search(r"const RPC_READS=/\^\(([^)]*)\)\$/", html)
reads = sorted((set(m.group(1).split('|')) & set(rpc)) | {n for n in rpc if re.match(r'kitchen(Preview|Recent|PhotoThumbs|InvoiceRows|ReceiptForEdit|VoidPreview|CopackOpenInventory)', n)})
for must in ('kitchenPost', 'kitchenBootstrap', 's31Login', 's31Recipe'):
    assert must in rpc, must
direct = set(re.findall(r"rpc\(\s*'([A-Za-z0-9_]+)'", html)) | set(re.findall(r"s31Call\(\s*'([A-Za-z0-9_]+)'", html))
missing = sorted(direct - set(rpc))
assert not missing, 'client calls with no server function: %s' % missing
main = main.replace('/*KRS_HOSTED_RPC*/[]', json.dumps(rpc)).replace('/*KRS_HOSTED_READS*/[]', json.dumps(reads))
wr('dist/Code.gs', main)

# 3) hosted page: shim + PWA tags injected after <meta charset>; the app code itself is untouched
shim = rd('worker/src/shim.js').replace('/*RPC*/[]', json.dumps(rpc)).replace('/*READS*/[]', json.dumps(reads))
assert '</script' not in shim.lower()
inj = ('<meta name="theme-color" content="#000000"><link rel="manifest" href="/manifest.webmanifest">'
       '<link rel="apple-touch-icon" sizes="180x180" href="/apple-touch-icon.png"><link rel="icon" type="image/png" sizes="192x192" href="/icon-192.png">'
       '<script>' + shim + '</script>')
mc = '<meta charset="utf-8">'
assert html.count(mc) == 1
hosted = html.replace(mc, mc + inj, 1)
assert hosted.count('__KRS_BUILD__') == 1
ver = md5(hosted)[:12]
hosted = hosted.replace('__KRS_BUILD__', ver)
B = os.path.join(R, 'worker/build'); shutil.rmtree(B, ignore_errors=True)
wr('worker/build/index.html', hosted)
wr('worker/build/sw.txt', rd('worker/src/sw.js').replace('/*BUILD*/', ver))
wr('worker/build/manifest.txt', json.dumps({'name': 'KRS Kitchen', 'short_name': 'KRS Kitchen', 'description': 'Kentucky Rebel Scum kitchen scan log',
    'id': '/', 'start_url': '/k/', 'scope': '/k/', 'display': 'standalone', 'orientation': 'any', 'background_color': '#000000', 'theme_color': '#000000',
    'icons': [{'src': '/icon-180.png', 'sizes': '180x180', 'type': 'image/png'}, {'src': '/icon-192.png', 'sizes': '192x192', 'type': 'image/png'},
              {'src': '/icon-512.png', 'sizes': '512x512', 'type': 'image/png', 'purpose': 'any maskable'}]}, indent=1))
for n in (180, 192, 512):
    shutil.copy(os.path.join(R, 'worker/assets/icon-%d.png' % n), os.path.join(B, 'icon-%d.png' % n))
wr('worker/build/rpc.js', 'export const RPC = ' + json.dumps(rpc) + ';\nexport const READS = ' + json.dumps(reads) + ';\nexport const VERSION = ' + json.dumps(ver) + ';\n')
for f in ('index.js', 'access.js'):
    shutil.copy(os.path.join(R, 'worker/src/' + f), os.path.join(B, f))
wr('worker/build/package.json', '{"type": "module"}\n')
print(json.dumps({'rpc_count': len(rpc), 'reads': len(reads), 'code_gs_bytes': len(main.encode()), 'page_version': ver}))
