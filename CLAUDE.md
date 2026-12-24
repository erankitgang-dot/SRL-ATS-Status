# SRL ATS status - handover notes

Owner: Ankit Gangwar (UBY Australia). Dashboard of whether each SRL automated total station (ATS)
is still sending readings, built 21 Dec 2026.

## What it does
- `ats_status.py` reads every toponode in the SRL split projects (SP7, SP7A, SP8, SP9, SP10, SP10A)
  through the TopoEverywhere API (`https://uby-api.azure-api.net/topo`, header `Ocp-Apim-Subscription-Key`)
  and writes `ATS_Status_Dashboard.html`.
- It imports `topo_export.py` (Ankit's export script) for the API client, project list and toponode names.
- Status per ATS from the age of its newest reading: Working < 2 h, Late 2-6 h, Not working > 6 h
  (or nothing in 4 weeks).
- Columns: last reading (Melbourne), age, 24-hour readings strip, prisms in last cycle, references in last
  cycle "X of Y" (Y = every reference in `Log/ATS_References.csv` with Count = yes) plus the names missed.
  The API returns 7 days at most, so that file remembers references that have stopped; new ones are added
  automatically. To retire a reference, set its Count to `no`.
  "Last cycle" = readings within 90 min of the newest one.
- FTP feeds (`*_PRISMS`, `*_SMP`), disabled and decommissioned toponodes are hidden (`--all` shows feeds).
- Teams alert: one message per outage once an ATS has no reading for more than 3 h (`ALERT_AFTER_H`). Sent alerts
  are remembered in `Log/ATS_Alerts.csv`. Needs repository secret `TEAMS_WEBHOOK_URL`; without it nothing is sent.
- Every check appends to `Log/ATS_Status_History.csv` (logs always go in the `Log` subfolder).

## Where it runs
- GitHub Actions, `.github/workflows/ats-status.yml`, public repo erankitgang-dot/SRL-ATS-Status.
- Page: https://erankitgang-dot.github.io/SRL-ATS-Status/ (case-sensitive URL). Reloads itself every 30 min.
- API key: repository secret `UBY_API_KEY` (32 characters). Never put it in a file or a log.
- Timing: every 2 hours at 07 min past each even UTC hour (odd hours Melbourne summer time).
  Each run's `next` job waits for the next slot and dispatches the next run (GitHub's own schedule was
  unreliable). The `schedule` trigger is only a backup that runs if no run happened in the last 150 min.
  A manual "Run workflow" starts a new chain and the older chain stops itself.
- Publishing the page is tried up to 3 times (waits 1 min, then 3 min).
- Ankit's Claude Code clone of this repo: C:\Users\AnkitGANGWAR\Downloads\Claude Code\UBY\SRLD ATS Status
  (opened with Downloads\Claude Code\open_in_claude_code.bat).
- Keep the repo public: the waiting job runs ~24 h a day, free only for public repos.
- Ankit's local copy: C:\Users\AnkitGANGWAR\Downloads\Claude Code\UBY\Total Station Data (`run_ats_status.bat`
  checks every 30 min on his PC; key from `topo_config.ini`, which must never be committed).

## Ankit's preferences for this work
- Short, simple dashboards; evidence shown graphically, few words.
- Keep original filenames when editing; backups go to C:\Users\AnkitGANGWAR\Downloads\Claude Code\Claude Backup.
- Always work in the split projects (SP7-SP10A), never the old SRL-D project (855440f9-...).
- SPT1-3015 control prisms MONCNT06, 13, 14 and 19 are sometimes blocked by passing trains.

## Ideas not done yet
- Mark an ATS "Late" when references drop out, not only when all readings stop.
