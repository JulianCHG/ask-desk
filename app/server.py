# Ask Desk - local chat server (Python standard library only).
# Serves the chat page at http://localhost:<port> and answers questions with one of two engines:
#   claude = Claude Code on your own Claude plan (claude -p in the desk folder; rules in CLAUDE.md; read-only)
#   local  = a model running on this computer through Ollama (nothing leaves the computer)
# Both read the text copy of the source folder in data\mirror\ (kept fresh by app\mirror.mjs).
# Settings: config\desk.config.json + config\routes.json (or the files named in env ASK_DESK_CONFIG / ASK_DESK_ROUTES).
import json, os, re, shutil, subprocess, sys, threading, time, urllib.request
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path

APP = Path(__file__).resolve().parent
BASE = APP.parent                                   # desk folder: CLAUDE.md + .claude\settings.json live here
CFG_PATH = Path(os.environ.get('ASK_DESK_CONFIG') or BASE / 'config' / 'desk.config.json').resolve()
CFG = json.loads(CFG_PATH.read_text(encoding='utf-8-sig'))
ROUTES_PATH = Path(os.environ.get('ASK_DESK_ROUTES') or CFG_PATH.parent / 'routes.json').resolve()
DATA = (CFG_PATH.parent / CFG.get('data_folder', '../data')).resolve()
MIR = DATA / 'mirror'
FILES = MIR / 'files'
PORT = int(CFG.get('port', 8765))
HOST = '127.0.0.1'          # this computer only (Phase 1)
OLLAMA = 'http://127.0.0.1:11434'
LOCAL_MODEL = CFG.get('local_model', 'qwen3:8b')
THINK = os.environ.get('ASK_DESK_THINK', '1') == '1'   # small models answer much better when they think first
PYTHON = CFG.get('python') or shutil.which('python') or 'python'
NOWIN = 0x08000000 if os.name == 'nt' else 0
LOG = DATA / 'cache' / 'questions-log.txt'

def log(engine, q, a, secs):
    try:
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write(json.dumps({'t': time.strftime('%Y-%m-%d %H:%M'), 'engine': engine, 'q': q, 'a': a[:4000], 'secs': round(secs)}, ensure_ascii=False) + '\n')
    except OSError:
        pass

REPORTS = DATA / 'reports'

def status():
    lu = MIR / '_LAST UPDATE.txt'
    head = lu.read_text(encoding='utf-8').splitlines()[:2] if lu.exists() else ['', '']
    m = re.search(r'files: (\d+)', head[1] if len(head) > 1 else '')
    open_reports = len(list((REPORTS / 'open').glob('*.json'))) if (REPORTS / 'open').exists() else 0
    return {'updated': head[0].replace('Last updated: ', ''), 'files': int(m.group(1)) if m else None,
            'claude': bool(shutil.which('claude')), 'local': local_ready(), 'local_model': LOCAL_MODEL, 'open_reports': open_reports,
            'name': CFG.get('desk_name', 'Ask Desk'), 'examples': CFG.get('examples', [])}

def save_report(rep):
    """A viewer's 'Report a problem' on an answer -> reports\\open\\<time>.json, for the desk owner to review later."""
    (REPORTS / 'open').mkdir(parents=True, exist_ok=True)
    keep = {k: str(rep.get(k, ''))[:8000] for k in ('question', 'answer', 'engine', 'session', 'problem', 'correct_answer', 'data_as_of')}
    keep['steps'] = [str(s)[:200] for s in (rep.get('steps') or [])][:40]
    keep['reported'] = time.strftime('%Y-%m-%d %H:%M:%S')
    name = time.strftime('%Y%m%d-%H%M%S') + '.json'
    (REPORTS / 'open' / name).write_text(json.dumps(keep, ensure_ascii=False, indent=2), encoding='utf-8')
    return name

# ---------------- engine 1: Claude Code ----------------
CLAUDE_TOOLS = ['Read', 'Grep', 'Glob', f'PowerShell({PYTHON}:*)', f'PowerShell(& "{PYTHON}":*)']

def step_label(name, inp):
    p = inp.get('file_path') or inp.get('path') or ''
    short = Path(p).name.replace('.txt', '') if p else ''
    if name == 'Read': return f'Reading {short}'
    if name == 'Grep': return f'Searching for "{inp.get("pattern", "")[:60]}"'
    if name == 'Glob': return f'Looking for files {inp.get("pattern", "")[:60]}'
    if name in ('PowerShell', 'Bash'): return 'Calculating'
    return name

def ask_claude(question, session, send):
    exe = shutil.which('claude')
    if not exe:
        msg = 'Claude Code is not installed on this computer (the "claude" command was not found). Install and sign in to it, or switch to Local.'
        send({'type': 'answer', 'text': msg})
        return msg, session
    cmd = [exe, '-p', '--output-format', 'stream-json', '--verbose', '--allowedTools', *CLAUDE_TOOLS]
    if session: cmd += ['--resume', session]
    proc = subprocess.Popen(cmd, cwd=BASE, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, creationflags=NOWIN)
    proc.stdin.write(question.encode('utf-8')); proc.stdin.close()
    answer, sid = '', session
    try:
        for raw in proc.stdout:
            try: ev = json.loads(raw)
            except ValueError: continue
            if ev.get('session_id'): sid = ev['session_id']
            if ev.get('type') == 'assistant':
                for b in ev.get('message', {}).get('content', []):
                    if b.get('type') == 'tool_use': send({'type': 'step', 'text': step_label(b.get('name', ''), b.get('input') or {})})
            elif ev.get('type') == 'result':
                answer = ev.get('result') or ''
                if ev.get('is_error') and not answer: answer = 'Sorry, something went wrong (' + str(ev.get('subtype')) + ').'
    finally:
        if proc.poll() is None: proc.kill()
    if not answer: answer = 'No answer came back. If this keeps happening, your Claude usage limit may be reached for now; try again later or switch to Local.'
    send({'type': 'answer', 'text': answer})
    return answer, sid

# ---------------- engine 2: local model (Ollama) ----------------
def local_ready():
    try:
        with urllib.request.urlopen(OLLAMA + '/api/tags', timeout=2) as r:
            return any(m.get('name', '').startswith(LOCAL_MODEL.split(':')[0]) for m in json.load(r).get('models', []))
    except Exception:
        return False

def _txt_files():
    for root, dirs, files in os.walk(FILES):
        dirs[:] = [d for d in dirs if not d.endswith('.tables')]
        for f in files:
            if f.endswith('.txt'): yield Path(root) / f

def tool_search(query, folder=''):
    terms = [t.lower() for t in re.findall(r'[\w\u4e00-\u9fff./%-]+', query) if len(t) > 1][:8]
    if not terms: return 'Give some search words.'
    hits = []
    for p in _txt_files():
        rel = str(p.relative_to(FILES))[:-4]
        if folder and folder.lower() not in rel.lower(): continue
        try: text = p.read_text(encoding='utf-8')
        except OSError: continue
        low = text.lower()
        score = sum(low.count(t) for t in terms) + 5 * sum(t in rel.lower() for t in terms)
        if not score: continue
        matched = sum(t in low or t in rel.lower() for t in terms)
        lines = [f'  L{i+1}: {ln[:200]}' for i, ln in enumerate(text.splitlines()) if any(t in ln.lower() for t in terms)][:4]
        hits.append((matched, score, rel, lines))
    hits.sort(key=lambda h: (-h[0], -h[1]))
    if not hits: return 'No matches. Try other words (synonyms, Chinese term, week range like 1129-1205, W49).'
    return '\n'.join(f'{rel}  ({m}/{len(terms)} words)\n' + '\n'.join(ls) for m, _, rel, ls in hits[:8])

def tool_read(path, start_line=1, lines=150, find=''):
    rel = path.strip().strip('"').replace('/', '\\')
    if rel.lower().endswith('.txt'): rel = rel[:-4]
    p = (FILES / (rel + '.txt')).resolve()
    if FILES.resolve() not in p.parents or not p.exists(): return f'No such file: {path}. Use a path exactly as search or list_files gave it.'
    all_lines = p.read_text(encoding='utf-8').splitlines()
    s = max(1, int(start_line or 1)); n = min(int(lines or 150), 250)
    if find:  # jump to the first line holding all (else most) of the words, a few lines before it
        words = [w.lower() for w in str(find).split() if w]
        best = max(range(len(all_lines)), key=lambda i: (sum(w in all_lines[i].lower() for w in words), -i), default=0)
        if words and any(w in all_lines[best].lower() for w in words): s = max(1, best + 1 - 5); n = min(n, 80)
    chunk = '\n'.join(f'L{i}: {l[:400]}' for i, l in enumerate(all_lines[s-1:s-1+n], s))
    more = f'\n... file has {len(all_lines)} lines; read more with start_line={s+n}' if s - 1 + n < len(all_lines) else ''
    return chunk[:14000] + more

def tool_list_files(filter_words=''):
    rows = (MIR / '_FILE INDEX.tsv').read_text(encoding='utf-8').splitlines()
    head, rows = rows[0], [r for r in rows[1:] if 'working/old copy' not in r]
    words = [w for w in re.split(r'[\s,;]+', filter_words.lower()) if w]
    sel = [r for r in rows if all(w in r.lower() for w in words)] or \
          sorted((r for r in rows if any(w in r.lower() for w in words)), key=lambda r: -sum(w in r.lower() for w in words))
    return head + '\n' + '\n'.join(sel[:40]) + (f'\n... {len(sel)-40} more' if len(sel) > 40 else '')

# ---- passage search for the local engine: the server finds the passages, the small model only reads them ----
def load_routes():
    """config\\routes.json: 'routes' = where to look for common topics, 'glossary' = words that mean the same thing."""
    try: r = json.loads(ROUTES_PATH.read_text(encoding='utf-8-sig'))
    except (OSError, ValueError): r = {}
    routes = [(x['question'], [(t['file'], t['section']) for t in x.get('targets', [])]) for x in r.get('routes', [])]
    return routes, r.get('glossary', [])
ROUTES, GLOSSARY = load_routes()
LATEST = re.compile(r'\b(latest|current|currently|now|today|this week|last week|so far|newest|recent|most recent)\b|最新|目前|現在|本週|上週', re.I)
_TOK = re.compile(r'[a-z0-9]+(?:\.[0-9]+)?|[一-鿿]')
def toks(s): return _TOK.findall(s.lower())
_IDX = {'key': None}

def passage_index():
    lu = MIR / '_LAST UPDATE.txt'
    key = lu.stat().st_mtime if lu.exists() else 0
    if _IDX['key'] == key: return _IDX
    docs, df = [], {}
    for p in _txt_files():
        try: text = p.read_text(encoding='utf-8')
        except OSError: continue
        head, _, body = text.partition('\n=== ')
        if 'STATUS: working' in head: continue
        rel = str(p.relative_to(FILES))[:-4]
        m = re.search(r'\(ends (\d{4}-\d\d-\d\d)\)', head); end = m.group(1) if m else ''
        mod = (re.search(r'Modified: (.+)', head) or [None, ''])[1]
        for sec in ('=== ' + body).split('\n=== '):
            title, _, content = sec.lstrip('= ').partition('\n')
            title = title.rstrip('= ').strip()
            pieces, buf = [], ''
            for ln in content.splitlines():
                if len(buf) + len(ln) > 2500 and buf: pieces.append(buf); buf = ''
                buf += ln[:600] + '\n'
            if buf.strip(): pieces.append(buf)
            for k, piece in enumerate(pieces):
                t = toks(rel + ' ' + title + ' ' + piece)
                tf = {}
                for w in t: tf[w] = tf.get(w, 0) + 1
                for w in tf: df[w] = df.get(w, 0) + 1
                docs.append({'rel': rel, 'loc': title + (f' (part {k+1})' if len(pieces) > 1 else ''), 'text': piece, 'end': end, 'mod': mod, 'tf': tf, 'len': len(t), 'path_toks': set(toks(rel))})
    _IDX.update(key=key, docs=docs, df=df, avg=sum(d['len'] for d in docs) / max(1, len(docs)))
    return _IDX

# "Where to look" for common questions: config\routes.json (same knowledge as CLAUDE.md). The newest matching file is used.
def routed_passages(question):
    idx = passage_index(); out = []
    for qpat, targets in ROUTES:
        if not re.search(qpat, question, re.I): continue
        for fpat, spat in targets:
            cands = [d for d in idx['docs'] if re.search(fpat, d['rel'], re.I) and re.search(spat, d['loc'])]
            if not cands: continue
            newest = max((d['end'], d['mod']) for d in cands)
            out += [d for d in cands if (d['end'], d['mod']) == newest][:2]
    seen, uniq = set(), []
    for d in out:
        if id(d) not in seen: seen.add(id(d)); uniq.append(d)
    return uniq

def find_passages(question, k=6):
    import math
    routed = routed_passages(question)
    k = max(2, k - len(routed))
    idx = passage_index(); N = len(idx['docs'])
    low = question.lower(); w = {t: 1.0 for t in toks(question)}
    for g in GLOSSARY:
        if any(term in low for term in g):
            for term in g:
                for t in toks(term): w.setdefault(t, 0.5)
    for t in ('what', 'is', 'the', 'was', 'of', 'for', 'in', 'a', 'and', 'how', 'many', 'much', 'give', 'its', 'date', 'source', 'as', 'to', 'by', 'whole'):
        w.pop(t, None)
    scored = []
    for i, d in enumerate(idx['docs']):
        s = 0.0
        for t, wt in w.items():
            f = d['tf'].get(t)
            if not f: continue
            idf = math.log(1 + (N - idx['df'][t] + .5) / (idx['df'][t] + .5))
            s += wt * idf * f * 2.2 / (f + 1.2 * (.25 + .75 * d['len'] / idx['avg']))
            if t in d['path_toks']: s += wt * idf * .5
        if s: scored.append((s, i))
    scored.sort(reverse=True)
    top = [idx['docs'][i] | {'score': s} for s, i in scored[:60]]
    if LATEST.search(question) and top:
        # "latest" questions: among the strong matches, prefer the newest period (then newest modified)
        cut = top[0]['score'] * 0.45
        top = sorted([d for d in top if d['score'] >= cut], key=lambda d: (d['end'], d['mod'], d['score']), reverse=True) + [d for d in top if d['score'] < cut]
    out, per_file = list(routed), {}
    for d in routed: per_file[d['rel']] = per_file.get(d['rel'], 0) + 1
    k += len(routed)
    for d in top:
        if any(d['rel'] == r['rel'] and d['loc'] == r['loc'] for r in routed) or per_file.get(d['rel'], 0) >= 2: continue
        per_file[d['rel']] = per_file.get(d['rel'], 0) + 1; out.append(d)
        if len(out) == k: break
    return out

LOCAL_TOOLS = [
    {'type': 'function', 'function': {'name': 'list_files', 'description': 'List files in the team folder, newest period first, filtered by words in the path (e.g. "weekly_report", "MBR 202611", "hr policy"). Use this to find the latest file.', 'parameters': {'type': 'object', 'properties': {'filter_words': {'type': 'string'}}, 'required': ['filter_words']}}},
    {'type': 'function', 'function': {'name': 'search', 'description': 'Find which files mention some words. Returns file paths and matching lines.', 'parameters': {'type': 'object', 'properties': {'query': {'type': 'string'}, 'folder': {'type': 'string', 'description': 'optional: only paths containing this text'}}, 'required': ['query']}}},
    {'type': 'function', 'function': {'name': 'read', 'description': 'Read the text of one file (path as given by search/list_files). Use find="some words" to jump straight to the part that mentions them, or start_line to page through.', 'parameters': {'type': 'object', 'properties': {'path': {'type': 'string'}, 'find': {'type': 'string'}, 'start_line': {'type': 'integer'}, 'lines': {'type': 'integer'}}, 'required': ['path']}}},
]
TOOL_FN = {'list_files': tool_list_files, 'search': tool_search, 'read': tool_read}

def local_system():
    rules_path = (CFG_PATH.parent / CFG['rules_file']).resolve() if CFG.get('rules_file') else BASE / 'CLAUDE.md'
    rules = rules_path.read_text(encoding='utf-8') if rules_path.exists() else ''
    rules = rules.split('## How to work')[0]  # knowledge layout + HR words + sources; tool steps below are local-specific
    return (f'Today is {time.strftime("%Y-%m-%d")}.\n' + rules +
            '\nYou can only use the tools list_files, search and read (no calculator). Steps: 1) list_files or search to find the right file '
            '(for "latest" pick the newest period), 2) read the passage, 3) answer ONLY from what you read. Never guess a number. '
            'If you cannot find it, say so. Answer short: first line = the answer with its period, then the source as (file name > sheet/slide). '
            'Answer in the language of the question.')

NUM = re.compile(r'(?<![\w.])\d[\d,]*(?:\.\d+)?%?')
def _norm(n): return n.replace(',', '').rstrip('%').rstrip('0').rstrip('.') if '.' in n else n.replace(',', '').rstrip('%')
def unverified_numbers(answer, seen, question):
    """Numbers in the answer that appear nowhere in what the model read (dates, years, small counts and the question's own numbers excluded)."""
    pool = {_norm(x) for x in NUM.findall(seen)}
    # a rate like 7.1% may be written 0.0708 / 7.08 in the files: accept the fraction too
    for x in list(pool):
        try:
            v = float(x)
            if v < 1: pool.add(_norm(f'{v * 100:.1f}')); pool.add(_norm(f'{v * 100:.2f}'))
            pool.add(_norm(f'{v:.1f}'))
        except ValueError: pass
    skip = {_norm(x) for x in NUM.findall(question)}
    bad = []
    for n in NUM.findall(re.sub(r'\b20\d\d[-/]\d\d?[-/]\d\d?\b|\bW(?:K)?\s?\d+\b|\b\d{1,2}/\d{1,2}\b|\b\d{4}-\d{4}\b|\b\d{4}\b(?=\s*-\s*\d{4})', ' ', answer)):
        k = _norm(n)
        if k in pool or k in skip or (k.isdigit() and (int(k) <= 12 or 1990 <= int(k) <= 2100)): continue
        bad.append(n)
    return sorted(set(bad))

def ask_local(question, history, send):
    send({'type': 'step', 'text': 'Finding the most relevant passages'})
    ps = find_passages(question)
    ctx = '\n\n'.join(f'[{i+1}] {d["rel"]} > {d["loc"]}  (period: {d["end"] or "not in name"}, modified {d["mod"]})\n{d["text"]}' for i, d in enumerate(ps))
    for d in ps: send({'type': 'step', 'text': f'Reading {Path(d["rel"]).name} > {d["loc"][:50]}'})
    user = (f'Passages found in the team files for this question (the newest period first when the question asks for the latest):\n\n{ctx}\n\n'
            f'Question: {question}\n\nAnswer from these passages if they hold the answer (copy numbers exactly; a "Target" or "goal" line is not a result; '
            'in tables, the row label is followed by its values in column order). If they do not, use the tools to look further.')
    msgs = [{'role': 'system', 'content': local_system()}] + history[-6:] + [{'role': 'user', 'content': user}]
    seen, did_read, nudges = ctx, bool(ps), 0
    for _ in range(10):
        body = json.dumps({'model': LOCAL_MODEL, 'messages': msgs, 'tools': LOCAL_TOOLS, 'stream': False, 'think': THINK,
                           'options': {'num_ctx': 16384, 'temperature': 0.2}}).encode()
        req = urllib.request.Request(OLLAMA + '/api/chat', body, {'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=600) as r:
            msg = json.load(r)['message']
        msgs.append(msg)
        calls = msg.get('tool_calls') or []
        if not calls:
            answer = re.sub(r'<think>[\s\S]*?</think>', '', msg.get('content', '')).strip()
            # guard 1: no answer before reading an actual file
            if not did_read and nudges < 2:
                nudges += 1; send({'type': 'step', 'text': 'Checking: no file read yet, asking it to read first'})
                msgs.append({'role': 'user', 'content': 'You have not read any file yet, so you cannot know the answer. Use read (with find="...") on the right file first, then answer only from what you read.'})
                continue
            # guard 2: every number must come from what was read
            bad = unverified_numbers(answer, seen, question)
            if bad and nudges < 3:
                nudges += 1; send({'type': 'step', 'text': 'Checking: some numbers not found in the files, re-checking'})
                msgs.append({'role': 'user', 'content': f'These numbers in your answer do not appear in anything you read: {", ".join(bad)}. Find and read the passage that holds the real figure (read with find="..."), then answer again using only numbers copied from the files. Note: lines like "Target 10%" are goals, not results.'})
                continue
            if bad: answer = f'⚠ Could not verify {", ".join(bad)} in the files. Please double-check, or ask again with Claude.\n\n' + answer
            if not did_read: answer = '⚠ This answer is not based on any file it opened. Please ask again with Claude.\n\n' + answer
            send({'type': 'answer', 'text': answer or '(no answer)'})
            return answer
        for c in calls:
            fn, args = c['function']['name'], c['function'].get('arguments') or {}
            if isinstance(args, str):
                try: args = json.loads(args)
                except ValueError: args = {}
            send({'type': 'step', 'text': {'search': f'Searching for "{args.get("query", "")}"', 'read': f'Reading {Path(str(args.get("path", ""))).name}', 'list_files': f'Listing files "{args.get("filter_words", "")}"'}.get(fn, fn)})
            try: out = TOOL_FN[fn](**args)
            except Exception as e: out = f'Tool error: {e}'
            if fn == 'read' and not out.startswith('No such file'): did_read = True
            seen += '\n' + out
            msgs.append({'role': 'tool', 'content': out, 'tool_name': fn})
    send({'type': 'answer', 'text': 'I could not finish within 10 steps. Try a more specific question, or switch to Claude.'})
    return ''

# ---------------- web ----------------
ALLOWED_HOSTS = {f'localhost:{PORT}', f'127.0.0.1:{PORT}'}

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def _trusted(self):
        """Only this computer's own chat page may use the desk: refuse other websites (Origin) and DNS-rebinding tricks (Host)."""
        if self.headers.get('Host', '') not in ALLOWED_HOSTS: return False
        origin = self.headers.get('Origin')
        return origin is None or origin in {'http://' + h for h in ALLOWED_HOSTS}
    def _json(self, obj, code=200):
        b = json.dumps(obj).encode()
        self.send_response(code); self.send_header('Content-Type', 'application/json'); self.send_header('Content-Length', len(b)); self.end_headers(); self.wfile.write(b)
    def do_GET(self):
        if not self._trusted(): return self._json({'error': 'forbidden'}, 403)
        path = self.path.split('?', 1)[0]
        if path in ('/', '/index.html'):
            b = (APP / 'page.html').read_bytes()
            self.send_response(200); self.send_header('Content-Type', 'text/html; charset=utf-8'); self.send_header('Content-Length', len(b)); self.end_headers(); self.wfile.write(b)
        elif path == '/status': self._json(status())
        else: self._json({'error': 'not found'}, 404)
    def do_POST(self):
        if not self._trusted(): return self._json({'error': 'forbidden'}, 403)
        if self.path == '/report':
            rep = json.loads(self.rfile.read(int(self.headers.get('Content-Length', 0))) or b'{}')
            return self._json({'saved': save_report(rep)})
        if self.path != '/ask': return self._json({'error': 'not found'}, 404)
        req = json.loads(self.rfile.read(int(self.headers.get('Content-Length', 0))) or b'{}')
        q = str(req.get('question', '')).strip()[:4000]
        if not q: return self._json({'error': 'empty question'}, 400)
        self.send_response(200); self.send_header('Content-Type', 'text/event-stream; charset=utf-8'); self.send_header('Cache-Control', 'no-cache'); self.end_headers()
        lock = threading.Lock()
        def send(ev):
            with lock:
                self.wfile.write(('data: ' + json.dumps(ev, ensure_ascii=False) + '\n\n').encode('utf-8')); self.wfile.flush()
        t0 = time.time(); engine = req.get('engine', 'claude')
        try:
            if engine == 'local':
                if not local_ready(): send({'type': 'answer', 'text': f'The local model ({LOCAL_MODEL}) is not running. Start Ollama, or switch to Claude.'}); a = ''
                else: a = ask_local(q, req.get('history') or [], send)
                send({'type': 'done', 'secs': round(time.time() - t0)})
            else:
                a, sid = ask_claude(q, req.get('session'), send)
                send({'type': 'done', 'session': sid, 'secs': round(time.time() - t0)})
            log(engine, q, a, time.time() - t0)
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as e:
            try: send({'type': 'answer', 'text': f'Error: {e}'}); send({'type': 'done'})
            except Exception: pass

if __name__ == '__main__':
    if len(sys.argv) > 2 and sys.argv[1] == '--tool':  # test a local tool from the command line
        print(TOOL_FN[sys.argv[2]](*sys.argv[3:])); sys.exit()
    ThreadingHTTPServer((HOST, PORT), H).serve_forever()
