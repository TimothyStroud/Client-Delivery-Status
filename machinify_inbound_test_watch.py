"""
Headless Machinify Inbound "Test" file watch (zero Claude tokens).

Run by Windows Scheduled Task "Machinify Inbound Test File Slack" every 10 min.
This RDP box can't reach \\dpmft1 (port 445 blocked), so the source is RAMP's
scan log: TRGUTIL10 RAMP.ramp.FileLog rows under ...\Clients\Machinify\Inbound
(any subfolder) whose FileName contains "test" (case-insensitive). Each new file
is posted to #data-operations-client-files via Tim's Workflow Builder webhook
(POST body key "Text").

State (machinify_inbound_test_watch_state.json): last FileLogId seen + recently
posted keys (path|name|DateCreated) so a RAMP re-log of the same file doesn't repost.
Started 2026-12-07: first run baselines at FileLogIds logged since midnight that day.
Webhook URL: machinify_inbound_test_webhook.txt next to this script.
"""
import sys, os, json, subprocess, urllib.request
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
URL_FILE = os.path.join(BASE, 'machinify_inbound_test_webhook.txt')
STATE_FILE = os.path.join(BASE, 'machinify_inbound_test_watch_state.json')
LOG_FILE = os.path.join(BASE, 'machinify_inbound_test_watch.log')
START_DATE = '2026-12-07'
SEP = '\x1f'


def log(msg):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}"
    try:
        with open(LOG_FILE, 'a', encoding='utf-8') as f:
            f.write(line + "\n")
    except Exception:
        pass
    print(line)


def post(url, text):
    data = json.dumps({'Text': text}).encode('utf-8')
    try:
        try:
            import truststore; truststore.inject_into_ssl()
        except ImportError:
            pass
        req = urllib.request.Request(url, data=data, headers={'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=30) as r:
            if r.status == 200:
                return 'urllib'
            raise RuntimeError(f'HTTP {r.status}')
    except Exception as e:
        r = subprocess.run(['curl.exe', '-s', '--ssl-no-revoke', '-o', 'NUL', '-w', '%{http_code}',
                            '-H', 'Content-Type: application/json', '--data-binary', '@-', url],
                           input=data, capture_output=True, timeout=60)
        code = r.stdout.decode().strip()
        if code != '200':
            raise RuntimeError(f'urllib failed ({e}); curl HTTP {code} {r.stderr.decode()[:200]}')
        return 'curl'


def query(last_id):
    where = (f"FileLogId > {int(last_id)}" if last_id else f"LogDate >= '{START_DATE}'")
    sql = ("SET NOCOUNT ON; SELECT FileLogId, FileName, SourcePath, "
           "CONVERT(varchar(19), DateCreated, 120), CONVERT(varchar(19), LogDate, 120), Status "
           "FROM ramp.FileLog WHERE " + where +
           " AND (SourcePath LIKE '\\\\dpmft1.root.rawlingscompany.dmz\\Clients\\Machinify\\Inbound%' "
           "OR SourcePath LIKE '\\\\dpmft1\\Clients\\Machinify\\Inbound%') "
           "AND LOWER(FileName) LIKE '%test%' ORDER BY FileLogId;")
    r = subprocess.run(['sqlcmd', '-S', 'TRGUTIL10', '-E', '-d', 'RAMP', '-h', '-1', '-W',
                        '-s', SEP, '-b', '-Q', sql], capture_output=True, text=True,
                       encoding='utf-8', errors='replace', timeout=120)
    if r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout)[:300])
    rows = []
    for ln in r.stdout.splitlines():
        p = ln.split(SEP)
        if len(p) == 6 and p[0].strip().isdigit():
            rows.append([x.strip() for x in p])
    return rows


def max_id_sql():
    r = subprocess.run(['sqlcmd', '-S', 'TRGUTIL10', '-E', '-d', 'RAMP', '-h', '-1', '-W', '-b', '-Q',
                        "SET NOCOUNT ON; SELECT MAX(FileLogId) FROM ramp.FileLog;"],
                       capture_output=True, text=True, timeout=60)
    v = r.stdout.strip().splitlines()
    return int(v[0]) if v and v[0].strip().isdigit() else 0


def fmt_dt(s):
    try:
        return datetime.strptime(s, '%Y-%m-%d %H:%M:%S').strftime('%m/%d/%y %I:%M %p')
    except Exception:
        return s


def main():
    try:
        url = open(URL_FILE, encoding='utf-8').read().strip()
    except Exception:
        url = ''
    if not url:
        log(f'INERT: no webhook URL in {URL_FILE}')
        return 0
    try:
        state = json.load(open(STATE_FILE, encoding='utf-8'))
    except Exception:
        state = {'last_id': 0, 'posted': []}
    try:
        rows = query(state.get('last_id', 0))
    except Exception as e:
        log(f'query failed: {e}')
        return 1
    posted = state.get('posted', [])
    sent = 0
    for fid, name, path, created, logged, status in rows:
        key = f'{path}|{name}|{created}'.lower()
        if key not in posted:
            sub = path.split('Machinify\\Inbound', 1)[-1].lstrip('\\') or '(Inbound root)'
            text = (f":test_tube: Test file arrived - Machinify Inbound\n"
                    f"File: {name}\n"
                    f"Folder: {sub}\n"
                    f"Full path: {path}\n"
                    f"File created: {fmt_dt(created)} | Picked up by RAMP: {fmt_dt(logged)}")
            try:
                how = post(url, text)
            except Exception as e:
                log(f'post error FileLogId {fid} {name}: {e}')
                json.dump(state, open(STATE_FILE, 'w', encoding='utf-8'), indent=1)
                return 1  # retry next run from last good id
            posted.append(key)
            sent += 1
            log(f'posted FileLogId {fid} {name} via {how}')
        state['last_id'] = max(int(state.get('last_id', 0)), int(fid))
        state['posted'] = posted[-1000:]
    if not state.get('last_id'):
        state['last_id'] = max_id_sql()  # no hits on first run: baseline at current max
    json.dump(state, open(STATE_FILE, 'w', encoding='utf-8'), indent=1)
    log(f'ok: {len(rows)} candidate rows, {sent} posted, last_id {state["last_id"]}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
