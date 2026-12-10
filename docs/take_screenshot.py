# Takes docs\screenshot.png of a real demo conversation: opens the page in headless Edge with ?ask=..., waits for the
# answer, then saves a picture. Needs: pip install websocket-client. Start the demo desk first (see README).
# Usage: python docs\take_screenshot.py [port] [question]
import json, subprocess, sys, time, urllib.parse, urllib.request, base64, os
from pathlib import Path
import websocket

port = sys.argv[1] if len(sys.argv) > 1 else '8765'
question = sys.argv[2] if len(sys.argv) > 2 else 'What was the unplanned absence rate last week, by department?'
edge = next(p for p in [os.path.expandvars(r'%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe'), os.path.expandvars(r'%ProgramFiles%\Microsoft\Edge\Application\msedge.exe')] if Path(p).exists())
url = f'http://localhost:{port}/?engine=local&ask=' + urllib.parse.quote(question)
prof = Path(os.environ.get('TEMP', '.')) / 'askdesk-shot'
tabs = None
proc = subprocess.Popen([edge, '--headless=new', '--disable-gpu', '--remote-debugging-port=9333', f'--user-data-dir={prof}', '--window-size=1100,900', '--hide-scrollbars', url])
try:
    for _ in range(30):
        try: tabs = json.load(urllib.request.urlopen('http://127.0.0.1:9333/json')); break
        except OSError: time.sleep(1)
    if tabs is None: sys.exit('Edge did not start its debugging port (9333) within 30 seconds.')
    tab = next(t for t in tabs if t.get('type') == 'page')
    ws = websocket.create_connection(tab['webSocketDebuggerUrl'], timeout=30)
    n = 0
    def call(method, **params):
        global n; n += 1; ws.send(json.dumps({'id': n, 'method': method, 'params': params}))
        while True:
            m = json.loads(ws.recv())
            if m.get('id') == n: return m.get('result', {})
    for _ in range(240):  # wait up to 4 minutes for the answer box
        r = call('Runtime.evaluate', expression="!!document.querySelector('.a')", returnByValue=True)
        if r.get('result', {}).get('value'): break
        time.sleep(1)
    time.sleep(1)
    shot = call('Page.captureScreenshot', format='png')
    out = Path(__file__).with_name('screenshot.png'); out.write_bytes(base64.b64decode(shot['data'])); print('saved', out)
finally:
    proc.terminate()
