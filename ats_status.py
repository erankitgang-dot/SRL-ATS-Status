#!/usr/bin/env python3
"""
SRL ATS status - is each total station (toponode) still sending readings?

Reads every toponode in the SRL split projects (SP7, SP7A, SP8, SP9, SP10, SP10A)
through the TopoEverywhere API, finds its last reading, and writes a one-page
dashboard:  ATS_Status_Dashboard.html  (next to this script).

    OK    last reading less than  2 h ago
    LATE  last reading  2 h - 6 h ago
    DOWN  last reading more than 6 h ago, or nothing in the last 28 days

Each ATS also shows a 24-hour strip (one cell per hour, filled when readings
arrived) and how many prisms / reference prisms came in on the last cycle.

Uses the same API client, key and project list as topo_export.py
(topo_config.ini must sit in this folder).

Usage
    python ats_status.py              # run once and open the dashboard
    python ats_status.py --every 30   # keep running, refresh every 30 minutes
    python ats_status.py --no-open    # run once, don't open the browser
    python ats_status.py --all        # also show the FTP feeds (*_PRISMS, *_SMP)

The API key comes from the UBY_API_KEY environment variable or topo_config.ini.
On GitHub Actions it is stored as the repository secret UBY_API_KEY.

Teams alert: when the TEAMS_WEBHOOK_URL environment variable is set, one message is
sent per outage once an ATS has had no reading for more than 3 h. Not set = no alerts.
"""

import argparse
import csv
import html
import os
import sys
import time
import webbrowser
from datetime import datetime, timedelta, timezone

import requests

import topo_export as te   # same folder: API client, config, project list

# ----------------------------------------------------------------- settings
LATE_AFTER_H = 2      # amber after this many hours without a reading
DOWN_AFTER_H = 6      # red after this many hours
ALERT_AFTER_H = 3     # Teams message after this many hours without a reading
LOOKBACK_WEEKS = 4    # how far back to search for a last reading when the last 7 days are empty
CYCLE_GAP_MIN = 90    # prisms within this many minutes of the last reading count as "last cycle"
OVERDUE_MIN = 150     # page warns when the workflow has not run for this long (it runs every 2 h)

HERE = te.HERE
OUT_HTML = os.path.join(HERE, "ATS_Status_Dashboard.html")
HISTORY_CSV = os.path.join(te.LOG_DIR, "ATS_Status_History.csv")
ALERTS_CSV = os.path.join(te.LOG_DIR, "ATS_Alerts.csv")     # Teams alerts already sent
PAGE_URL = "https://erankitgang-dot.github.io/SRL-ATS-Status/"
REFS_CSV = os.path.join(te.LOG_DIR, "ATS_References.csv")   # every reference ever seen, per ATS


def log(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {msg}"
    print(line, flush=True)
    try:
        with open(te.log_path("ats_status.log"), "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def is_feed(name):
    """FTP feeds and manual survey sets, not a physical ATS."""
    n = name.upper()
    return n.endswith("_PRISMS") or n.endswith("_SMP")


def collect_times(payload):
    """-> {prism name: (latest Melbourne datetime, observationType)} and list of all times."""
    per, all_times = {}, []

    def add(name, t, otype):
        d = te.parse_date(t)
        if d is None:
            return
        all_times.append(d)
        if name not in per or d > per[name][0]:
            per[name] = (d, otype)

    if isinstance(payload, dict) and isinstance(payload.get("targets"), list):
        for tg in payload["targets"]:
            if not isinstance(tg, dict):
                continue
            nm = str(tg.get("name", ""))
            for v in tg.get("values") or []:
                if isinstance(v, dict):
                    add(nm, v.get("time"), str(v.get("observationType", "")).lower())
        return per, all_times

    # unknown shape: walk it and take any "time"/"date" field
    def walk(o, nm=""):
        if isinstance(o, dict):
            nm = str(o.get("name", nm))
            t = te.pick(o, ["time", "date", "datetime", "timestamp", "measuredate"])
            if isinstance(t, (str, int, float)):
                add(nm, t, str(o.get("observationType", "")).lower())
            for v in o.values():
                if isinstance(v, (list, dict)):
                    walk(v, nm)
        elif isinstance(o, list):
            for v in o:
                walk(v, nm)
    walk(payload)
    return per, all_times


def check_station(client, st, now_utc):
    """Return a result dict for one toponode."""
    res = {"ws": st["ws"], "name": st["name"], "id": st["id"], "last": None,
           "hours": [0] * 24, "prisms_last": 0, "refs_last": 0, "refs_total": 0,
           "refs_missing": [], "ref_times": {}, "error": ""}
    try:
        # one call for the last 7 days (the API maximum): gives the full list of
        # references this ATS measures, the last reading and the 24 h strip
        payload = client.readings(st["wsid"], st["id"], now_utc - te.MAX_WINDOW, now_utc)
        per, times = collect_times(payload)
        now_mel = now_utc.astimezone(te.MEL).replace(tzinfo=None)
        for d in times:
            h = int((now_mel - d).total_seconds() // 3600)
            if 0 <= h < 24:
                res["hours"][23 - h] += 1
        if per:
            last = max(v[0] for v in per.values())
            res["last"] = last
            cyc = [v for v in per.values() if (last - v[0]) <= timedelta(minutes=CYCLE_GAP_MIN)]
            res["prisms_last"] = len(cyc)
            refs = {n for n, v in per.items() if v[1] == "reference"}
            in_cycle = {n for n, v in per.items()
                        if n in refs and (last - v[0]) <= timedelta(minutes=CYCLE_GAP_MIN)}
            res["refs_total"] = len(refs)
            res["refs_last"] = len(in_cycle)
            res["refs_missing"] = sorted(refs - in_cycle)
            res["ref_times"] = {n: per[n][0] for n in refs}
            return res
        # nothing in 7 days: step back week by week to find the last reading
        end = now_utc - te.MAX_WINDOW
        for _ in range(LOOKBACK_WEEKS):
            start = end - te.MAX_WINDOW
            per, _t = collect_times(client.readings(st["wsid"], st["id"], start, end))
            if per:
                res["last"] = max(v[0] for v in per.values())
                break
            end = start
    except SystemExit:
        raise
    except Exception as e:
        res["error"] = str(e)[:160]
    return res


def load_refs():
    """-> {(ATS, reference): {"last": datetime or None, "count": bool}} from REFS_CSV."""
    known = {}
    if os.path.isfile(REFS_CSV):
        with open(REFS_CSV, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                try:
                    last = datetime.strptime(row["Last reading"], "%Y-%m-%d %H:%M")
                except ValueError:
                    last = None
                known[row["ATS"], row["Reference"]] = {
                    "last": last, "count": row["Count"].strip().lower() != "no"}
    return known


def save_refs(known):
    with open(REFS_CSV, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ATS", "Reference", "Last reading", "Count"])
        for (ats, ref), k in sorted(known.items()):
            w.writerow([ats, ref, f"{k['last']:%Y-%m-%d %H:%M}" if k["last"] else "",
                        "yes" if k["count"] else "no"])


def apply_known_refs(r, known):
    """The API only returns 7 days, so a reference that stops reading would vanish from the
    count. Remember every reference and keep counting it until its Count is set to "no"."""
    for ref, last in r["ref_times"].items():
        known.setdefault((r["name"], ref), {"last": None, "count": True})["last"] = last
    if not r["ref_times"]:      # nothing in 7 days, or the check failed: no reference count
        return
    mine = {ref: k for (ats, ref), k in known.items() if ats == r["name"] and k["count"]}
    in_cycle = set(r["ref_times"]) - set(r["refs_missing"])
    r["refs_total"] = len(mine)
    r["refs_last"] = len(in_cycle & set(mine))
    r["refs_missing"] = sorted(set(mine) - in_cycle)
    # references with nothing in the last 7 days also show the date of their last reading
    r["refs_since"] = {ref: mine[ref]["last"] for ref in r["refs_missing"]
                       if ref not in r["ref_times"] and mine[ref]["last"]}


def status_of(r, now_mel):
    if r["error"]:
        return "ERROR"
    if r["last"] is None:
        return "DOWN"
    age_h = (now_mel - r["last"]).total_seconds() / 3600
    if age_h >= DOWN_AFTER_H:
        return "DOWN"
    if age_h >= LATE_AFTER_H:
        return "LATE"
    return "OK"


def age_text(r, now_mel):
    if r["last"] is None:
        return f"none in {LOOKBACK_WEEKS * 7 + 1} days"
    s = int((now_mel - r["last"]).total_seconds())
    if s < 3600:
        return f"{max(s // 60, 0)} min"
    if s < 48 * 3600:
        return f"{s // 3600} h {s % 3600 // 60:02d} min"
    return f"{s // 86400} days"


# ----------------------------------------------------------------- Teams alert
def teams_card(down, now_mel):
    """Message in the format a Teams "webhook request" workflow expects."""
    body = [{"type": "TextBlock", "size": "Medium", "weight": "Bolder", "color": "Attention",
             "wrap": True, "text": f"SRL ATS: no readings for more than {ALERT_AFTER_H} hours"}]
    for r in down:
        last = f"{r['last']:%a %d %b %H:%M}" if r["last"] else "-"
        body.append({"type": "FactSet", "facts": [
            {"title": "ATS", "value": f"{r['name']} ({r['ws']})"},
            {"title": "Last reading", "value": f"{last} (Melbourne)"},
            {"title": "Age", "value": age_text(r, now_mel)}]})
    return {"type": "message", "attachments": [{
        "contentType": "application/vnd.microsoft.card.adaptive", "contentUrl": None,
        "content": {"$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                    "type": "AdaptiveCard", "version": "1.4", "body": body,
                    "actions": [{"type": "Action.OpenUrl", "title": "Open dashboard",
                                 "url": PAGE_URL}]}}]}


def send_alerts(ats, now_mel):
    """One Teams message per outage. An outage is known by its last reading, so the same
    one is not sent again; if sending fails it is not recorded and the next check retries."""
    url = os.environ.get("TEAMS_WEBHOOK_URL", "").strip()
    if not url:
        return
    sent = set()
    if os.path.isfile(ALERTS_CSV):
        with open(ALERTS_CSV, newline="", encoding="utf-8-sig") as f:
            sent = {(row["ATS"], row["Last reading"]) for row in csv.DictReader(f)}

    def outage(r):
        return r["name"], f"{r['last']:%Y-%m-%d %H:%M}" if r["last"] else ""

    down = [r for r in ats if not r["error"] and outage(r) not in sent and
            (r["last"] is None or now_mel - r["last"] > timedelta(hours=ALERT_AFTER_H))]
    if not down:
        return
    names = ", ".join(r["name"] for r in down)
    try:
        code = requests.post(url, json=teams_card(down, now_mel), timeout=30).status_code
    except requests.RequestException as e:
        log(f"Teams alert NOT sent for {names}: {type(e).__name__}")   # never log the URL
        return
    if not 200 <= code < 300:
        log(f"Teams alert NOT sent for {names}: HTTP {code}")
        return
    new = not os.path.isfile(ALERTS_CSV)
    with open(ALERTS_CSV, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["Sent (Melbourne)", "ATS", "Last reading"])
        for r in down:
            w.writerow([f"{now_mel:%Y-%m-%d %H:%M}", *outage(r)])
    log(f"Teams alert sent for {names}")


# ----------------------------------------------------------------- HTML
COLORS = {"OK": "#1f9d55", "LATE": "#e3a008", "DOWN": "#d64545", "ERROR": "#6b7280"}
LABEL = {"OK": "Working", "LATE": "Late", "DOWN": "Not working", "ERROR": "Check failed"}


def build_html(results, feeds, now_utc, now_mel, refresh_min):
    esc = html.escape
    counts = {k: sum(1 for r in results if r["status"] == k) for k in COLORS}
    order = {"DOWN": 0, "ERROR": 1, "LATE": 2, "OK": 3}
    results = sorted(results, key=lambda r: (order[r["status"]], r["ws"], r["name"]))

    def strip(hours):
        top = max(hours) or 1
        cells = []
        for i, n in enumerate(hours):
            hr = (now_mel - timedelta(hours=23 - i)).strftime("%H:00")
            op = 0.25 + 0.75 * (n / top) if n else 0
            bg = f"rgba(31,157,85,{op:.2f})" if n else "#eceff3"
            cells.append(f'<i style="background:{bg}" title="{hr}: {n} readings"></i>')
        return '<div class="strip">' + "".join(cells) + "</div>"

    def row(r):
        st = r["status"]
        last = r["last"].strftime("%a %d %b %H:%M") if r["last"] else "-"
        prisms = f'{r["prisms_last"]}' if r["last"] and r["prisms_last"] else "-"
        if r["refs_total"]:
            ok = r["refs_last"] == r["refs_total"]
            refs = (f'<b style="color:{COLORS["OK"] if ok else COLORS["DOWN"]}">{r["refs_last"]}</b>'
                    f' of {r["refs_total"]}')
            if r["refs_missing"] and r["last"]:
                since = r.get("refs_since", {})
                names = [n + (f" (since {since[n].day} {since[n]:%b})" if n in since else "")
                         for n in r["refs_missing"]]
                refs += f'<div class="miss">missed: {esc(", ".join(names))}</div>'
        else:
            refs = "-"
        err = f'<div class="err">{esc(r["error"])}</div>' if r["error"] else ""
        return (f'<tr><td><span class="pill" style="background:{COLORS[st]}">{LABEL[st]}</span></td>'
                f'<td class="nm">{esc(r["name"])}{err}</td><td>{esc(r["ws"])}</td>'
                f'<td>{last}</td><td class="age">{age_text(r, now_mel)}</td>'
                f'<td>{strip(r["hours"])}</td><td class="n">{prisms}</td><td class="refs">{refs}</td></tr>')

    tiles = "".join(
        f'<div class="tile" style="border-top:5px solid {COLORS[k]}"><b>{counts[k]}</b>'
        f'<span>{LABEL[k]}</span></div>' for k in ("OK", "LATE", "DOWN") ) + (
        f'<div class="tile" style="border-top:5px solid {COLORS["ERROR"]}"><b>{counts["ERROR"]}</b>'
        f'<span>{LABEL["ERROR"]}</span></div>' if counts["ERROR"] else "")

    head = ("<tr><th>Status</th><th>ATS</th><th>Project</th><th>Last reading (Melb)</th>"
            "<th>Age</th><th>Readings per hour, last 24 h &rarr; now</th>"
            "<th>Prisms last cycle</th><th>References in last cycle</th></tr>")
    feed_html = ""
    if feeds:
        feed_html = ("<h2>FTP feeds</h2><table>" + head + "".join(row(r) for r in feeds) + "</table>")
    meta = f'<meta http-equiv="refresh" content="{refresh_min * 60}">' if refresh_min else ""
    return f"""<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">{meta}
<title>SRL ATS status</title><style>
body{{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1f2937;background:#f7f8fa}}
h1{{font-size:20px;margin:0}} h2{{font-size:15px;margin:28px 0 8px;color:#4b5563}}
.sub{{color:#6b7280;font-size:13px;margin:4px 0 18px}}
.tiles{{display:flex;gap:12px;margin-bottom:18px}}
.tile{{background:#fff;border-radius:8px;padding:12px 20px;min-width:110px;box-shadow:0 1px 2px #0001}}
.tile b{{display:block;font-size:28px}} .tile span{{color:#6b7280;font-size:13px}}
table{{border-collapse:collapse;background:#fff;width:100%;box-shadow:0 1px 2px #0001;border-radius:8px}}
th{{text-align:left;font-size:12px;color:#6b7280;font-weight:600;padding:8px 10px;border-bottom:1px solid #e5e7eb}}
td{{padding:8px 10px;border-bottom:1px solid #f0f1f3;font-size:13px;white-space:nowrap}}
td.nm{{font-weight:600}} td.n{{text-align:center}} td.age{{font-variant-numeric:tabular-nums}}
.pill{{color:#fff;border-radius:10px;padding:2px 10px;font-size:12px;font-weight:600}}
.strip{{display:flex;gap:2px}} .strip i{{display:block;width:9px;height:18px;border-radius:2px}}
.err{{color:#d64545;font-weight:400;font-size:11px;white-space:normal}}
td.refs{{white-space:normal;min-width:120px}} .miss{{color:#d64545;font-size:11px;margin-top:2px}}
table{{display:block;overflow-x:auto}} .tiles{{flex-wrap:wrap}}
.run{{font-size:14px;margin:8px 0 4px}} .run.late{{color:#d64545;font-weight:600}}
.foot{{color:#9ca3af;font-size:12px;margin-top:14px}}
</style></head><body>
<h1>SRL ATS status</h1>
<div class="run" id="run">Workflow last run: <b>{now_mel:%a %d %b %Y %H:%M}</b> (Melbourne)<span id="ago"></span></div>
<div class="sub">Working = reading in last {LATE_AFTER_H} h &middot; Late = {LATE_AFTER_H}&ndash;{DOWN_AFTER_H} h &middot; Not working = over {DOWN_AFTER_H} h</div>
<div class="tiles">{tiles}</div>
<table>{head}{"".join(row(r) for r in results)}</table>
{feed_html}
<div class="foot">References: all reference prisms known for the ATS; the number in colour is how many came in on its latest round. Source: TopoEverywhere API (SP7, SP7A, SP8, SP9, SP10, SP10A). Decommissioned and disabled toponodes are left out.{" Page reloads every " + str(refresh_min) + " min." if refresh_min else ""}</div>
<script>
// age of the last run, worked out in the browser so it stays right if the workflow stops
function ago(){{
  var m = Math.max(0, Math.floor((Date.now() - {int(now_utc.timestamp() * 1000)}) / 60000));
  var h = Math.floor(m / 60), late = m > {OVERDUE_MIN};
  var t = m < 60 ? m + " min" : h < 48 ? h + " h " + (m % 60) + " min" : Math.floor(h / 24) + " days";
  document.getElementById("ago").textContent = " \u00b7 " + t + " ago" + (late ? " \u00b7 overdue, statuses below may be out of date" : "");
  document.getElementById("run").className = late ? "run late" : "run";
}}
ago(); setInterval(ago, 30000);
</script>
</body></html>"""


# ----------------------------------------------------------------- run
def run_once(client, worksites, names, show_feeds, refresh_min):
    now_utc = datetime.now(timezone.utc)
    now_mel = now_utc.astimezone(te.MEL).replace(tzinfo=None, microsecond=0)
    stations = []
    for wname, wid in worksites.items():
        try:
            found, _raw = client.stations(wid)
        except RuntimeError as err:
            log(f"{wname}: could not read toponodes ({str(err)[:120]})")
            continue
        for st in found or []:
            st["ws"], st["wsid"] = wname, wid
            if st["name"] == st["id"] and st["id"].lower() in names:
                st["name"] = names[st["id"].lower()]
            if st.get("status", "").lower() == "disabled" or st["id"].lower() in te.DECOMMISSIONED:
                continue
            if "decommissioned" in st["name"].lower() or "disabled" in st["name"].lower():
                continue
            if is_feed(st["name"]) and not show_feeds:
                continue
            stations.append(st)
    if not stations:
        log("No toponodes found - run  python topo_export.py --list --debug  to check the API.")
        return

    results = []
    known = load_refs()
    for st in stations:
        r = check_station(client, st, now_utc)
        apply_known_refs(r, known)
        r["status"] = status_of(r, now_mel)
        results.append(r)
        log(f"{r['ws']:<6} {r['name']:<22} {r['status']:<5} last "
            f"{r['last']:%Y-%m-%d %H:%M}" if r["last"] else
            f"{r['ws']:<6} {r['name']:<22} {r['status']:<5} no reading {r['error']}")

    save_refs(known)
    ats = [r for r in results if not is_feed(r["name"])]
    feeds = [r for r in results if is_feed(r["name"])]
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(build_html(ats, feeds, now_utc, now_mel, refresh_min))

    header = ["Checked (Melbourne)", "Project", "ATS", "Status", "Last reading",
              "Prisms last cycle", "Refs last cycle", "Refs total", "Refs missed"]
    if os.path.isfile(HISTORY_CSV):   # older file with fewer columns: bring its header up to date
        with open(HISTORY_CSV, newline="", encoding="utf-8") as f:
            old = list(csv.reader(f))
        if old and old[0] != header:
            with open(HISTORY_CSV, "w", newline="", encoding="utf-8") as f:
                csv.writer(f).writerows([header] + old[1:])
    new = not os.path.isfile(HISTORY_CSV)
    with open(HISTORY_CSV, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(header)
        for r in results:
            w.writerow([f"{now_mel:%Y-%m-%d %H:%M}", r["ws"], r["name"], r["status"],
                        f"{r['last']:%Y-%m-%d %H:%M}" if r["last"] else "",
                        r["prisms_last"], r["refs_last"], r["refs_total"],
                        " ".join(r["refs_missing"])])
    bad = [r["name"] for r in ats if r["status"] != "OK"]
    log(f"Dashboard written: {OUT_HTML}  ({len(ats) - len(bad)}/{len(ats)} ATS working"
        + (f"; check {', '.join(bad)}" if bad else "") + ")")
    send_alerts(ats, now_mel)


def main():
    ap = argparse.ArgumentParser(description="SRL ATS last-reading status dashboard")
    ap.add_argument("--every", type=int, default=0, metavar="MIN",
                    help="keep running and refresh every MIN minutes")
    ap.add_argument("--all", action="store_true", help="also show the FTP feeds (*_PRISMS, *_SMP)")
    ap.add_argument("--no-open", action="store_true", help="don't open the dashboard in the browser")
    ap.add_argument("--refresh", type=int, default=0, metavar="MIN",
                    help="make the page reload itself every MIN minutes (default: same as --every)")
    a = ap.parse_args()

    cfg = te.load_config()
    key = os.environ.get("UBY_API_KEY") or cfg.get("key") or ""
    # tolerate a pasted "key = ...", quotes, spaces or line breaks around the key
    key = key.strip()
    if "=" in key and key.split("=", 1)[0].strip().lower() in ("key", "uby_api_key"):
        key = key.split("=", 1)[1]
    key = "".join(key.split()).strip("\"'")
    if key:
        print(f"API key: {len(key)} characters")   # length only, never the key itself
    if not key:
        sys.exit("No API key - put it in topo_config.ini under [uby] key = ...")
    worksites = cfg.get("_worksites") or te.WORKSITES
    names = {**{k.lower(): v for k, v in te.KNOWN_TOPONODES.items()}, **cfg.get("_names", {})}
    client = te.TopoClient(key)   # no disk cache: we always want the latest data

    opened = a.no_open
    while True:
        try:
            run_once(client, worksites, names, a.all, a.refresh or a.every)
        except Exception as e:
            log(f"Run failed: {e}")
        if not opened and os.path.isfile(OUT_HTML):
            webbrowser.open("file:///" + OUT_HTML.replace("\\", "/"))
            opened = True
        if not a.every:
            break
        log(f"Next check in {a.every} min (Ctrl+C to stop).")
        time.sleep(a.every * 60)


if __name__ == "__main__":
    main()
