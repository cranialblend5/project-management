"""Small stand in for SharePoint behind Microsoft Graph, for the automated tests only.
It mirrors what the real library did when the lock cycle was run against it on 2 Dec 2026:
check out blocks everyone else, uploads by the holder stay a draft, check in creates a version,
discard returns to the last version, a file open in Excel refuses the check out with 423."""
import json, sys, time, re, urllib.parse
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler

ROOT = '/home/claude/pm-app'
READERS = {'Rita Reader'}
now = lambda: time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())

class Item:
    def __init__(s, id, name, parent, folder=False, data=b'', by='System'):
        s.id, s.name, s.parent, s.folder = id, name, parent, folder
        s.versions = [] if folder else [dict(id='1.0', data=data, at=now(), by=by, comment='')]
        s.draft = None; s.lock = None; s.erev = 1; s.crev = 1; s.pub_crev = 1; s.excel = False; s.mod = now(); s.by = by

ITEMS = {}; SEQ = [100]; FLAGS = {'nourl': False}
def add(name, parent, folder=False, data=b'', by='System'):
    SEQ[0] += 1; i = Item('I%d' % SEQ[0], name, parent, folder, data, by); ITEMS[i.id] = i; return i
def child(parent, name):
    for i in ITEMS.values():
        if i.parent == parent and i.name.lower() == name.lower(): return i
def reset():
    ITEMS.clear(); SEQ[0] = 100
    f = Item('F', 'Control Tower', None, True); ITEMS['F'] = f
    add('Plan.xlsx', 'F', data=open(ROOT + '/test/out/synthetic_src.xlsx', 'rb').read())
    d = add('Dashboard', 'F', True); add('Project_Monitor.html', d.id, data=open(ROOT + '/test/fake_monitor.html', 'rb').read())
    add('History', 'F', True)
reset()

def view(i, user, selected=False):
    v = dict(id=i.id, name=i.name, eTag='"{%s},%d"' % (i.id, i.erev), lastModifiedDateTime=i.mod,
             lastModifiedBy=dict(user=dict(displayName=i.by)), parentReference=dict(driveId='d1', id=i.parent or 'ROOT'), webUrl='https://sim/' + i.name)
    if i.folder: v['folder'] = {}; return v
    mine = i.lock == user
    data = i.draft if (mine and i.draft is not None) else i.versions[-1]['data']
    v.update(size=len(data), cTag='"c:{%s},%d"' % (i.id, i.crev if mine else i.pub_crev), file={},
             publication=dict(level='checkout' if i.lock else 'published', versionId=i.versions[-1]['id']))
    if not (FLAGS['nourl'] and selected): v['@microsoft.graph.downloadUrl'] = '/dl/%s?u=%s&r=%d' % (i.id, urllib.parse.quote(user), i.erev)
    return v

class H(SimpleHTTPRequestHandler):
    def __init__(s, *a, **k): super().__init__(*a, directory=ROOT, **k)
    def log_message(s, *a): pass
    def end_headers(s): s.send_header('Cache-Control', 'no-store'); super().end_headers()
    def out(s, code, obj=None, raw=None, ctype='application/json'):
        body = raw if raw is not None else (json.dumps(obj).encode() if obj is not None else b'')
        s.send_response(code); s.send_header('Content-Type', ctype); s.send_header('Content-Length', str(len(body))); s.end_headers(); s.wfile.write(body)
    def err(s, code, c, m): s.out(code, dict(error=dict(code=c, message=m)))
    def user(s): return (s.headers.get('Authorization') or '').replace('Bearer ', '')
    def body(s): n = int(s.headers.get('Content-Length') or 0); return s.rfile.read(n) if n else b''
    def do_GET(s): s.route('GET')
    def do_POST(s): s.route('POST')
    def do_PUT(s): s.route('PUT')
    def route(s, method):
        u = urllib.parse.urlsplit(s.path); path = urllib.parse.unquote(u.path); q = urllib.parse.parse_qs(u.query)
        if path.startswith('/_sim/'):
            if path == '/_sim/reset': reset(); return s.out(200, {})
            if path == '/_sim/nourl': FLAGS['nourl'] = q.get('on', ['0'])[0] == '1'; return s.out(200, {})
            if path == '/_sim/excel': child('F', 'Plan.xlsx').excel = q.get('on', ['0'])[0] == '1'; return s.out(200, {})
            if path == '/_sim/state':
                w = child('F', 'Plan.xlsx'); h = child('F', 'History')
                return s.out(200, dict(lock=w.lock, draft=w.draft is not None, versions=[dict(id=v['id'], by=v['by'], comment=v['comment'], size=len(v['data'])) for v in w.versions],
                                       history=sorted(i.name for i in ITEMS.values() if i.parent == h.id)))
        if path.startswith('/dl/'):
            i = ITEMS.get(path[4:]); usr = q.get('u', [''])[0]
            if not i: return s.out(404, {})
            mine = i.lock == usr; return s.out(200, raw=i.draft if (mine and i.draft is not None) else i.versions[-1]['data'], ctype='application/octet-stream')
        if not path.startswith('/v1.0/'):
            return super().do_GET() if method == 'GET' else s.out(405, {})
        usr = s.user(); p = path[5:]
        if not usr: return s.err(401, 'InvalidAuthenticationToken', 'no token')
        if p == '/me': return s.out(200, dict(displayName=usr, mail=usr.lower().replace(' ', '.') + '@example.com'))
        if re.match(r'^/shares/[^/]+/driveItem$', p): return s.out(200, view(ITEMS['F'], usr))
        m = re.match(r'^/drives/d1/items/([^/:]+)(?::/(.+?))?(?::)?(/[a-zA-Z]+)?(?:/([^/]+)/(restoreVersion))?$', p)
        if not m: return s.err(400, 'invalidRequest', 'route ' + p)
        iid, rel, op, vid, vop = m.groups(); base = ITEMS.get(iid)
        if not base: return s.err(404, 'itemNotFound', 'no item')
        i = base
        if rel:
            parts = rel.split('/'); cur = base
            for k, part in enumerate(parts):
                nxt = child(cur.id, part)
                if not nxt:
                    if method == 'PUT' and k == len(parts) - 1 and op == '/content':
                        if usr in READERS: return s.err(403, 'accessDenied', 'read only')
                        n = add(part, cur.id, data=s.body(), by=usr); return s.out(201, view(n, usr))
                    return s.err(404, 'itemNotFound', 'no ' + rel)
                cur = nxt
            i = cur
        write = method != 'GET'
        if write and usr in READERS: return s.err(403, 'accessDenied', 'Access denied')
        sel = '$select' in q
        if method == 'GET' and not op: return s.out(200, view(i, usr, sel))
        if method == 'GET' and op == '/children': return s.out(200, dict(value=[view(x, usr, sel) for x in ITEMS.values() if x.parent == i.id]))
        if method == 'GET' and op == '/versions':
            return s.out(200, dict(value=[dict(id=v['id'], lastModifiedDateTime=v['at'], size=len(v['data']), lastModifiedBy=dict(user=dict(displayName=v['by'])), checkInComment=v['comment']) for v in reversed(i.versions)]))
        def newver(data, comment=''):
            i.versions.append(dict(id='%d.0' % (len(i.versions) + 1), data=data, at=now(), by=usr, comment=comment)); i.erev += 1; i.crev += 1; i.pub_crev = i.crev; i.mod = now(); i.by = usr
        if method == 'PUT' and op == '/content':
            if i.excel: return s.err(423, 'resourceLocked', 'The file is locked for shared use.')
            if i.lock and i.lock != usr: return s.err(423, 'resourceLocked', 'The file is checked out by another user.')
            data = s.body()
            if i.lock: i.draft = data; i.erev += 1; i.crev += 1; i.mod = now()
            else: newver(data)
            return s.out(200, view(i, usr))
        if method == 'POST' and vop == 'restoreVersion':
            if i.lock: return s.err(423, 'resourceLocked', 'The file is checked out.')
            v = next((v for v in i.versions if v['id'] == vid), None)
            if not v: return s.err(404, 'itemNotFound', 'no version')
            newver(v['data'], 'Restored from ' + vid); return s.out(204)
        if method == 'POST' and op == '/checkout':
            s.body()
            if i.excel: return s.err(423, 'resourceLocked', 'The file is locked for shared use by another user.')
            if i.lock: return s.err(423, 'resourceLocked', 'The file is checked out for editing by ' + i.lock)
            i.lock = usr; return s.out(204)
        if method == 'POST' and op == '/checkin':
            b = json.loads(s.body() or b'{}')
            if i.lock != usr: return s.err(400, 'invalidRequest', 'The file is not checked out by you.')
            data = i.draft if i.draft is not None else i.versions[-1]['data']; i.lock = None; i.draft = None; newver(data, b.get('comment', '')); return s.out(204)
        if method == 'POST' and op == '/discardCheckout':
            s.body()
            if i.lock != usr: return s.err(400, 'invalidRequest', 'The file is not checked out by you.')
            i.lock = None; i.draft = None; i.erev += 1; i.crev = i.pub_crev; return s.out(204)
        return s.err(400, 'invalidRequest', method + ' ' + p)

if __name__ == '__main__':
    ThreadingHTTPServer(('127.0.0.1', int(sys.argv[1]) if len(sys.argv) > 1 else 8766), H).serve_forever()
