"""
Headless BCBSFL Incoming LogFile poster (zero Claude tokens). Replaces the Claude cron.

Run by Windows Scheduled Task "BCBSFL LogFile Slack" every 10 min. Gets not-yet-posted
completed runs from the ramp-logfile-slack skill helper in plain-text format, posts
each to #data-operations-bcbsfl-updates through Tim's Slack Workflow Builder webhook
(POST body key "Text"), then marks the run posted in the skill's shared state file
(~/.claude/ramp-logfile-slack/state_49.json), so a Claude cron and this task never
double-post the same QueueId.

Webhook URL is read from bcbsfl_logfile_webhook.txt next to this script.
"""
import sys, os, json, subprocess, urllib.request
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
HELPER = os.path.join(os.path.expanduser('~'), '.claude', 'skills', 'ramp-logfile-slack', 'logfile_slack.py')
URL_FILE = os.path.join(BASE, 'bcbsfl_logfile_webhook.txt')
LOG_FILE = os.path.join(BASE, 'bcbsfl_logfile_webhook_post.log')
JOB = 'BCBSFL Incoming LogFile'
PY = sys.executable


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
            import truststore; truststore.inject_into_ssl()  # corporate proxy CA
        except ImportError:
            pass
        req = urllib.request.Request(url, data=data, headers={'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=30) as r:
            if r.status == 200:
                return 'urllib'
            raise RuntimeError(f'HTTP {r.status}')
    except Exception as e:
        # fallback: Windows curl skipping the revocation check the proxy breaks
        r = subprocess.run(['curl.exe', '-s', '--ssl-no-revoke', '-o', 'NUL', '-w', '%{http_code}',
                            '-H', 'Content-Type: application/json', '--data-binary', '@-', url],
                           input=data, capture_output=True, timeout=60)
        code = r.stdout.decode().strip()
        if code != '200':
            raise RuntimeError(f'urllib failed ({e}); curl HTTP {code} {r.stderr.decode()[:200]}')
        return 'curl'


def main():
    try:
        url = open(URL_FILE, encoding='utf-8').read().strip()
    except Exception:
        url = ''
    if not url:
        log(f'INERT: no webhook URL in {URL_FILE}')
        return 0
    r = subprocess.run([PY, HELPER, 'pending', '--job', JOB, '--format', 'text'],
                       capture_output=True, text=True, encoding='utf-8', timeout=300)
    if r.returncode != 0:
        log(f'helper failed: {(r.stderr or r.stdout)[:300]}')
        return 1
    try:
        msgs = json.loads(r.stdout.strip() or '[]')
    except Exception as e:
        log(f'bad helper output: {e}: {r.stdout[:200]}')
        return 1
    for m in msgs:
        try:
            how = post(url, m['message'])
        except Exception as e:
            log(f"post error qid {m['qid']}: {e}")
            return 1  # retry next run; don't mark
        mk = subprocess.run([PY, HELPER, 'mark', '--job', JOB, m['qid']], capture_output=True, text=True)
        log(f"posted qid {m['qid']} via {how}; {mk.stdout.strip() or mk.stderr.strip()[:200]}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
