# Mill Shift Log - local sync server (Python 3, standard library only).
# Run: py -3 server.py  (or double-click Start_Server.bat)
import json, os, socket, threading, shutil, base64, re, datetime, time
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

PORT = int(os.environ.get('PORT', '8080'))
D = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(D, 'data.json')
BK = os.path.join(D, 'backups')
LOCK = threading.Lock()
db = {'logs': {}, 'acts': {}, 'tombs': {}}
try:
    with open(DB, encoding='utf-8') as f:
        db.update(json.load(f))
except Exception:
    pass


def u(r):
    try:
        return float(r.get('_u') or 0)
    except Exception:
        return 0.0


def save():
    try:
        os.makedirs(BK, exist_ok=True)
        tmp = DB + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(db, f, ensure_ascii=False)
        os.replace(tmp, DB)
        shutil.copyfile(DB, os.path.join(BK, 'data-%s.json' % datetime.date.today().isoformat()))
        for x in sorted(os.listdir(BK))[:-30]:
            os.remove(os.path.join(BK, x))
    except Exception as e:
        print('Save failed:', e)


def merge(b):
    """Newest change wins per record (date|shift). Deletions kept as tombstones for 90 days."""
    ch = False
    tm = db['tombs']
    cut = (time.time() - 90 * 86400) * 1000
    for t, f in (('log', 'logs'), ('act', 'acts')):
        for r in b.get(f) or []:
            if not isinstance(r, dict) or not r.get('date') or not r.get('shift'):
                continue
            k = r['date'] + '|' + r['shift']
            tk = t + '|' + k
            ex = db[f].get(k)
            if tm.get(tk, 0) and tm[tk] >= u(r):
                continue
            if ex is None or u(r) > u(ex):
                db[f][k] = r
                tm.pop(tk, None)
                ch = True
    for x in b.get('tombs') or []:
        if not isinstance(x, dict) or not x.get('k'):
            continue
        f = 'logs' if x.get('t') == 'log' else 'acts'
        tk = '%s|%s' % (x.get('t'), x['k'])
        ex = db[f].get(x['k'])
        ts = float(x.get('_u') or 0)
        if ex is not None and u(ex) > ts:
            continue
        if ex is not None:
            del db[f][x['k']]
            ch = True
        if tm.get(tk, 0) < ts:
            tm[tk] = ts
            ch = True
    for k in [k for k, v in tm.items() if v < cut]:
        del tm[k]
        ch = True
    if ch:
        save()


def out():
    tombs = []
    for k, v in db['tombs'].items():
        t, _, key = k.partition('|')
        tombs.append({'t': t, 'k': key, '_u': v})
    return {'logs': list(db['logs'].values()), 'acts': list(db['acts'].values()), 'tombs': tombs}


def lan():
    ips = []
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('10.255.255.255', 1))
        ips.append(s.getsockname()[0])
        s.close()
    except Exception:
        pass
    try:
        for i in socket.gethostbyname_ex(socket.gethostname())[2]:
            if i not in ips:
                ips.append(i)
    except Exception:
        pass
    return ['http://%s:%d' % (i, PORT) for i in ips if not i.startswith(('127.', '169.254.', '0.'))]


MIME = {'.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.png': 'image/png',
        '.webmanifest': 'application/manifest+json'}
ALLOW = {'/': 'index.html', '/index.html': 'index.html', '/sw.js': 'sw.js',
         '/manifest.webmanifest': 'manifest.webmanifest', '/apple-touch-icon.png': 'apple-touch-icon.png',
         '/icon-192.png': 'icon-192.png', '/icon-512.png': 'icon-512.png'}
CORS = {'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'GET,POST,OPTIONS',
        'Access-Control-Allow-Headers': 'Content-Type'}


class H(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'

    def log_message(self, *a):
        pass

    def send(self, code, body=b'', ct='text/plain', extra=None):
        self.send_response(code)
        for k, v in CORS.items():
            self.send_header(k, v)
        self.send_header('Content-Type', ct)
        self.send_header('Content-Length', str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send(204)

    def do_POST(self):
        p = self.path.split('?')[0]
        try:
            n = int(self.headers.get('Content-Length') or 0)
            if n > 50_000_000:
                return self.send(413)
            b = json.loads(self.rfile.read(n).decode('utf-8'))
            if p == '/api/icon':
                m = re.match(r'^data:image/png;base64,(.+)$', b.get('png') or '')
                if not m:
                    raise ValueError
                with open(os.path.join(D, 'apple-touch-icon.png'), 'wb') as f:
                    f.write(base64.b64decode(m.group(1)))
                return self.send(200, b'ok')
            if p == '/api/sync':
                with LOCK:
                    merge(b)
                    body = json.dumps(out(), ensure_ascii=False).encode('utf-8')
                return self.send(200, body, 'application/json')
            self.send(404)
        except Exception:
            self.send(400, b'bad request')

    def do_GET(self):
        p = self.path.split('?')[0]
        if p == '/api/info':
            return self.send(200, json.dumps({'urls': lan()}).encode(), 'application/json')
        f = ALLOW.get(p)
        fp = f and os.path.join(D, f)
        if not fp or not os.path.isfile(fp):
            return self.send(404, b'Not found')
        with open(fp, 'rb') as fh:
            data = fh.read()
        self.send(200, data, MIME.get(os.path.splitext(fp)[1], 'application/octet-stream'), {'Cache-Control': 'no-cache'})


if __name__ == '__main__':
    srv = ThreadingHTTPServer(('0.0.0.0', PORT), H)
    print('Mill Shift Log server running.\n  On this PC:  http://localhost:%d' % PORT)
    for a in lan():
        print('  On phone:    ' + a)
    print('Data file: %s  (daily backups in /backups)\nKeep this window open. Press Ctrl+C to stop.' % DB)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
