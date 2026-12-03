# Builds index.html = your Mill Shift Log file (source.html) + Patch 5. Safe to run repeatedly.
import os, sys
D = os.path.dirname(os.path.abspath(__file__))
SRC, OUT, P5 = (os.path.join(D, n) for n in ('source.html', 'index.html', 'patch5.html'))
rd = lambda p: open(p, encoding='utf-8').read()
if os.path.exists(SRC):
    src = rd(SRC)
elif os.path.exists(OUT):
    src = rd(OUT)
else:
    print('\nPut your Mill Shift Log HTML file in this folder, name it  source.html  and run again.\n')
    sys.exit(1)
if 'PATCH 5' not in src:
    i = src.rfind('</body>')
    if i < 0:
        print('source.html has no </body> tag - is it the right file?')
        sys.exit(1)
    src = src[:i] + rd(P5) + '\n' + src[i:]
if 'href="apple-touch-icon.png"' not in src:
    src = src.replace('</head>', '<link rel="apple-touch-icon" href="apple-touch-icon.png">\n</head>', 1)
with open(OUT, 'w', encoding='utf-8', newline='') as f:
    f.write(src)
print('index.html is ready (%d KB).' % (len(src) // 1024))

# Static copy for hosting on any https web host (gives the iPhone a real offline-capable app)
import shutil
DIST = os.path.join(D, 'iphone_app')
os.makedirs(DIST, exist_ok=True)
for n in ('index.html', 'sw.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'apple-touch-icon.png'):
    shutil.copyfile(os.path.join(D, n), os.path.join(DIST, n))
print('iphone_app folder is ready (upload this folder to an https host).')
