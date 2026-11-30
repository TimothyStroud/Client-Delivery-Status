"""
BCBSFL Incoming LogFile (RAMP job 49) -> #data-operations-bcbsfl-updates (C0CMQ2X2HP1).

Posted by a Claude cron (every 10 min) through the Slack MCP app, so each run's
LogFile step renders as a real Slack table (the Workflow Builder webhook can't).
Created 2026-11-30 at Tim's request; tested on the 11/25-11/30 runs.

  py bcbsfl_logfile_slack.py pending      -> JSON list [{"qid":..,"message":..}] of unposted runs
  py bcbsfl_logfile_slack.py mark <qid>   -> record a run as posted

A run qualifies once its LogFile task logged "Logged, Copied to TempBackup, and
Copied to targets." File names copied to dpmft1 Machinify Outbound BCBSFL are bold.
"""
import sys, os, re, json, html, subprocess
from datetime import datetime, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))
STATE = os.path.join(BASE, 'bcbsfl_logfile_slack_state.json')
HILITE = '\\\\dpmft1.root.rawlingscompany.dmz\\Clients\\Machinify\\Outbound\\BCBSFL'
LOOKBACK_DAYS = 3


def load_state():
    try:
        return set(json.load(open(STATE, encoding='utf-8')))
    except Exception:
        return set()


def save_state(s):
    json.dump(sorted(s), open(STATE, 'w', encoding='utf-8'))


def esc(s):
    return s.replace('_', '\\_')


def build(start):
    sql = f"""SET NOCOUNT ON;
SELECT CAST(q.QueueId AS varchar)+'~~'+q.Status+'~~'+CONVERT(varchar,q.EndDate,120)+'~~'
 +REPLACE(REPLACE(o.Message,CHAR(13),''),CHAR(10),' ')
FROM RAMP.ramp.OutputLog o JOIN RAMP.ramp.Queue q ON q.QueueId=o.QueueId
WHERE q.JobId=49 AND q.StartDate>='{start}'
  AND o.TaskName='LogFile' AND o.Message LIKE '<TABLE>%'
  AND EXISTS (SELECT 1 FROM RAMP.ramp.OutputLog d WHERE d.QueueId=q.QueueId AND d.TaskName='LogFile'
              AND d.Message LIKE 'Logged, Copied to TempBackup, and Copied to targets%')
ORDER BY q.QueueId"""
    r = subprocess.run(['sqlcmd', '-S', 'TRGUTIL10', '-E', '-y', '0', '-Q', sql],
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    if r.returncode != 0:
        raise SystemExit('sqlcmd failed: ' + (r.stderr or r.stdout)[:500])
    out = []
    for line in r.stdout.splitlines():
        if '~~' not in line:
            continue
        qid, status, end, tbl = line.split('~~', 3)
        files = [[html.unescape(x).strip() for x in re.findall(r'<TD>(.*?)</TD>', row, re.S)]
                 for row in re.findall(r'<TR>(.*?)</TR>', tbl, re.S)]
        files = [f for f in files if len(f) >= 7]
        if not files:
            continue
        ts = datetime.strptime(end.strip(), '%Y-%m-%d %H:%M:%S')
        rows, nhi = [], 0
        for st, fid, fn, src, tgt, tb, cl in files:
            tl = [t.strip() for t in re.split(r'[\r\n]+', tgt) if t.strip()]
            hi = any(t.lower() == HILITE.lower() for t in tl)
            nhi += hi
            name = f"**{esc(fn)}**" if hi else esc(fn)
            tcell = ' '.join(f'`{t}`' for t in tl) or '-'
            rows.append(f"| {st} | {fid} | {name} | `{src}` | {tcell} | {tb} | {cl} |")
        msg = (f"**:file_folder: BCBSFL Incoming LogFile - {ts:%m/%d/%y %I:%M %p} - {status.strip()}**\n"
               f"Logged, Copied to TempBackup, and Copied to targets. {len(files)} file(s), "
               f"**{nhi} sent to dpmft1 Machinify Outbound BCBSFL** (file names in bold)\n\n"
               "| Status | Id | File | Source | Targets | Temp Backup | Cleanup |\n"
               "|---|---|---|---|---|---|---|\n" + '\n'.join(rows))
        out.append({'qid': qid.strip(), 'message': msg})
    return out


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    cmd = sys.argv[1] if len(sys.argv) > 1 else 'pending'
    if cmd == 'mark':
        s = load_state(); s.update(sys.argv[2:]); save_state(s)
        print('marked', sys.argv[2:])
    elif cmd == 'preview':
        for m in build(sys.argv[2]):
            print(m['qid']); print(m['message']); print('-' * 40)
    else:
        start = (datetime.now() - timedelta(days=LOOKBACK_DAYS)).strftime('%Y-%m-%d')
        posted = load_state()
        pend = [m for m in build(start) if m['qid'] not in posted]
        print(json.dumps(pend, ensure_ascii=False))
