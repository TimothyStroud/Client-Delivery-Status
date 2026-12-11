"""Headless watch: post to #data-operations-client-files (C0CEHHQBUPR) when BCBSSC / BlueChoice HBM files land
in TRGUTIL10 ramp.FileLog. Requested by Tim 2026-12-11. Expected names (client spacing is irregular):
  test_BLUECHOICE_HBM_ MEDICAL_CLAIMS _yyyymmddhhmmss.txt.pgp / BLUECHOICE_HBM_ MEDICAL_CLAIMS _yyyymmddhhmmss.txt.pgp
  test_BLUECHOICE_HBM_ELIGIBILITY _yyyymmddhhmmss.txt.pgp     / BLUECHOICE_HBM_ELIGIBILITY _yyyymmddhhmmss.txt.pgp
"Similar names" = any BLUECHOICE / BLUE_CHOICE / BLUE CHOICE name, or HBM + MEDICAL/ELIG. One post per new file
(state file keeps posted names). Skips Decrypt and Unzip re-logs (JobId 10070, _Temp folders) and .filepart.
Windows task "BlueChoice HBM File Watch" every 30 min at :00/:30. Unregister when Tim says done.
"""
import json, os, subprocess, sys, urllib.request
import truststore; truststore.inject_into_ssl()

BASE = os.path.dirname(os.path.abspath(__file__))
STATE_FILE = os.path.join(BASE, "bluechoice_hbm_state.json")
WEBHOOK = open(os.path.join(BASE, "ramp_test_file_webhook.txt")).read().strip()
DRY_RUN = "--dry-run" in sys.argv
SINCE = "2026-12-11"

Q = ("SET NOCOUNT ON; SELECT f.FileName, MIN(CONVERT(varchar(16), f.DateCreated, 120)), MAX(f.FileSize), "
     "MAX(f.Status), MIN(f.SourcePath) FROM ramp.FileLog f LEFT JOIN ramp.Queue q ON q.QueueId = f.QueueId "
     f"WHERE f.LogDate >= '{SINCE}' AND ISNULL(q.JobId, 0) <> 10070 AND f.SourcePath NOT LIKE '%[_]Temp%' "
     "AND f.FileName NOT LIKE '%.filepart' AND (f.FileName LIKE '%BLUE%CHOICE%' "
     "OR (f.FileName LIKE '%HBM%' AND (f.FileName LIKE '%MEDICAL%' OR f.FileName LIKE '%ELIG%'))) "
     "GROUP BY f.FileName ORDER BY 2")


def main():
    out = subprocess.run(["sqlcmd", "-S", "TRGUTIL10", "-d", "RAMP", "-E", "-W", "-h", "-1",
                          "-s", "|", "-b", "-Q", Q], capture_output=True, text=True, check=True).stdout
    rows = [l.split("|") for l in out.splitlines() if l.strip()]
    posted = json.load(open(STATE_FILE)) if os.path.exists(STATE_FILE) else []
    new = [r for r in rows if r[0] not in posted]
    if not new:
        print(f"[idle] {len(rows)} matched, nothing new")
        return
    lines = []
    for name, created, size, status, path in new:
        kb = f"{int(size) / 1e3:,.0f} KB" if size not in ("", "NULL") else "size n/a"
        test = " (TEST)" if name.lower().startswith("test") else ""
        lines.append(f"- {name}{test} - created {created}, {kb}, RAMP status: {status}\n  {path}")
    text = ":inbox_tray: BCBSSC / BlueChoice HBM file received\n" + "\n".join(lines)
    if DRY_RUN:
        print("[dry-run] would post:\n" + text)
        return
    req = urllib.request.Request(WEBHOOK, data=json.dumps({"Text": text}).encode("utf-8"),
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        print("[done] posted", r.read().decode("utf-8", "replace"))
    json.dump(posted + [r[0] for r in new], open(STATE_FILE, "w"), indent=1)


if __name__ == "__main__":
    main()
