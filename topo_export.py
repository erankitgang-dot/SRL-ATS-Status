#!/usr/bin/env python3
"""
UBY TopoEverywhere -> "Raw XYZ" Excel export (total station monitoring)

Asks which toponode (total station) you want, then exports every prism /
measure point on it, in the same layout as the platform's raw export:

The SRL project is split into six projects on the platform (SP7, SP7A, SP8,
SP9, SP10, SP10A). The script reads all six, shows every toponode with the
project it sits in, and looks for each prism's measure point in the toponode's
own project first and then in the other projects. The old SRL-D project is
no longer used.

    Sheet "Raw XYZ":  Name | X | Y | Z | Date Time (Melbourne)

API used (https://uby-api.azure-api.net/topo):
    GET /v1/toponodes/{worksiteId}                          -> toponodes + their prisms
    GET /v1/toponodes/{worksiteId}/{toponodeMeasurePointId} -> readings
        headers  from / to  (UTC, e.g. 2025-03-01T01:00:00.000Z, max 7 days apart)
    Auth header: Ocp-Apim-Subscription-Key

Usage examples
    # pick the toponode from a list, then enter dates
    python topo_export.py

    # list toponodes (all six projects) and their prisms
    python topo_export.py --list

    # only look at one or some projects
    python topo_export.py --list --project SP9
    python topo_export.py --project SP7A,SP8

    # no questions: toponode by name (or list number), dates in Melbourne time
    python topo_export.py --toponode SPT1-3015 --start 2026-04-16 --end 2026-10-20
    # a name that exists in more than one project: put the project in front
    python topo_export.py --toponode SP9:YT_ATS_3013 --start 2026-12-01 --end 2026-12-07

The subscription key is read from --key, the UBY_API_KEY environment variable,
or topo_config.ini (see topo_config.example.ini), or asked for at the prompt.
"""

import argparse
import configparser
import getpass
import hashlib
import json
import os
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone

try:
    import requests
    from openpyxl import Workbook
    from openpyxl.styles import Font
except ImportError:
    sys.exit("Missing packages. Run:  pip install requests openpyxl tzdata")

try:
    from zoneinfo import ZoneInfo
    MEL = ZoneInfo("Australia/Melbourne")
except Exception:
    sys.exit("Time-zone data missing. Run:  pip install tzdata")

BASE_URL = "https://uby-api.azure-api.net/topo"
MAX_WINDOW = timedelta(days=7)

# The SRL project is split into these projects (worksites) on the platform.
# Add or override in topo_config.ini under [worksites]:  <name> = <worksite id>
WORKSITES = {
    "SP7": "4ee5140b-0e57-43e7-a416-01b8b6e5f9d1",    # Glen Waverley
    "SP7A": "9c193ef4-9eed-421e-8d59-da8d145d9215",   # Glen Waverley incl. sleeper prisms
    "SP8": "0eae029f-0b97-45e3-a1f2-3b09f57b83fe",    # IVS shaft + South Tunnel
    "SP9": "f5848436-0a19-4ca9-81e2-4246388f5096",    # Burwood
    "SP10": "6448bcff-83c7-462d-b2cc-441ede3fe032",   # North Tunnel
    "SP10A": "48457f74-11cc-4b2f-8cfc-aa9c4f3d07f1",  # Box Hill
}
OLD_WORKSITE = "855440f9-109b-4c2d-8ced-5eb715e3280a"  # SRL-D before the split: not used any more

# Toponode names (read from the platform's deployments pages, 8 Dec 2026).
# Add or override in topo_config.ini under [toponodes]:  <id> = <name>
KNOWN_TOPONODES = {
    # SP7
    "d496c698-a9ed-4982-af1c-dafaf40980b9": "SP7_PRISMS",
    "e4f0e797-a805-45b6-9b0e-0bfa66750990": "SP7_SMP",
    # SP7A
    "e12f93fd-4c49-493f-9b4f-b9978b7a5b73": "NP-STN-E",
    "37453abb-318d-4a7e-8d51-4e1d288a7324": "NP-STN-W-3012",
    "4f48b8b4-da84-4d4d-9ef9-ba1b5b426668": "SPT1-3015",
    "aecd245c-d757-4abf-b6bd-eeed7b77e69d": "SP7A_PRISMS",
    "4d8976d0-4c97-499e-b7ec-430d65dda67a": "SP7A_SMP",
    # SP8
    "7e5e6702-5d61-4756-9e56-9d59d4e8f909": "IVS_ATS_3026",
    "90a706b3-8e94-4f8f-a11a-d3721d0b5a8e": "SP8_PRISMS",
    "c33c056e-a069-4caa-afb5-0c3992a8ab29": "SP8_SMP",
    # SP9
    "ab71ce17-3a2d-4693-ad88-e6195fb73603": "ATS_NTAS_EAST",
    "2f7f800f-62b9-46c6-b81c-3147c301165b": "ATS_NTAS_WEST",
    "a48a82a8-46ab-403c-8d5e-f86ee1d711d5": "ATS_TBM01_3020",
    "4ffb7478-5fc8-4d16-81e9-b09f5ac6f287": "ATS_TBM02_3021",
    "bdef424a-7e1a-4109-8522-2f1bf8fe0139": "YT_ATS_3013",
    "28c9af88-c068-40eb-a80d-5da3cd18f6b3": "SP9_PRISMS",
    "4b81b688-6808-4d36-97df-aa8103d4aed2": "SP9_SMP",
    "b04ad9e5-f4e0-4821-920c-bd6c16b60845": "ATS-BUR (disabled)",
    # SP10
    "6005c670-5119-4974-9718-1f0a00d25a0e": "SP10_PRISMS",
    "73a77cc7-61d0-4b4a-b1c0-f1db11a9d026": "SP10_SMP",
    "b4971a0b-fb25-42da-8a2c-15e2d1d9ca04": "BUWM_ATS_01 (decommissioned)",
    # SP10A
    "6757e47a-d9f9-4f51-ad03-5f1ac832bc9a": "SP10A_PRISMS",
    "7153d0a5-e483-4665-8394-71ce4e9593ac": "SP10A_SMP",
    # left over from the old SRL-D project, decommissioned in the split projects
    "291dc6e5-e74d-4481-8b58-cab79475fa3f": "SRL_SMP (decommissioned)",
}
# hidden from the list unless --include-disabled is given
DECOMMISSIONED = {"291dc6e5-e74d-4481-8b58-cab79475fa3f", "b4971a0b-fb25-42da-8a2c-15e2d1d9ca04"}
HERE = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(HERE, "Log")   # debug files go here


def log_path(name):
    os.makedirs(LOG_DIR, exist_ok=True)
    return os.path.join(LOG_DIR, name)


EXCEL_MAX_ROWS = 1_048_575  # data rows per sheet (one row kept for the header)
HEADERS = ["Name", "X", "Y", "Z", "Date Time (Melbourne)"]

# Field names we look for in the API JSON (case-insensitive). The API docs do
# not publish a response schema, so detection is deliberately flexible.
ID_KEYS = ["toponodemeasurepointid", "measurepointid", "id", "toponodeid", "uuid", "guid"]
NAME_KEYS = ["name", "measurepoint", "label", "code", "toponodename", "measurepointname", "title"]
X_KEYS = ["x", "east", "easting", "e", "coordx", "valuex"]
Y_KEYS = ["y", "north", "northing", "n", "coordy", "valuey"]
Z_KEYS = ["z", "height", "elevation", "altitude", "h", "coordz", "valuez"]
DATE_KEYS = ["date", "datetime", "measuredate", "measuredat", "timestamp", "time",
             "acquisitiondate", "readingdate", "datemeasure", "ts"]


# --------------------------------------------------------------------------- helpers
def pick(d, keys):
    """Return d[k] for the first key (case-insensitive) present in d."""
    low = {k.lower().replace("_", ""): k for k in d}
    for k in keys:
        if k in low:
            return d[low[k]]
    return None


def find_records(obj, must):
    """Find the first list of dicts in obj whose items contain one of `must` keys."""
    if isinstance(obj, list):
        if obj and isinstance(obj[0], dict) and pick(obj[0], must) is not None:
            return obj
        for item in obj:
            r = find_records(item, must)
            if r:
                return r
    elif isinstance(obj, dict):
        for v in obj.values():
            r = find_records(v, must)
            if r:
                return r
    return []


def to_float(v):
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def parse_date(v):
    """API date (ISO string or epoch s/ms) -> naive Melbourne datetime."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        ts = v / 1000 if v > 1e11 else v
        dt = datetime.fromtimestamp(ts, tz=timezone.utc)
    else:
        s = str(v).strip().replace("Z", "+00:00")
        s = re.sub(r"(\.\d{6})\d+", r"\1", s)  # trim >6 fractional digits
        dt = datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)  # API works in UTC
    return dt.astimezone(MEL).replace(tzinfo=None, microsecond=0)


def utc_str(dt):
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")


def windows(start, end):
    cur = start
    while cur < end:
        nxt = min(cur + MAX_WINDOW, end)
        yield cur, nxt
        cur = nxt


# --------------------------------------------------------------------------- API
class TopoClient:
    def __init__(self, key, verbose=False):
        self.verbose = verbose
        self.s = requests.Session()
        self.s.headers.update({"Ocp-Apim-Subscription-Key": key,
                               "Accept": "application/json",
                               "Cache-Control": "no-cache"})

    # ---- quota handling: all threads pause together until the quota refills
    _gate = threading.Lock()
    _resume_at = 0.0

    def _wait_gate(self):
        while True:
            delay = TopoClient._resume_at - time.time()
            if delay <= 0:
                return
            time.sleep(min(delay, 5))

    def _quota_pause(self, body):
        m = re.search(r"(\d+):(\d+):(\d+)", body or "")
        secs = (int(m[1]) * 3600 + int(m[2]) * 60 + int(m[3]) + 5) if m else 60
        with TopoClient._gate:
            if TopoClient._resume_at < time.time() + secs - 10:
                TopoClient._resume_at = time.time() + secs
                until = datetime.now() + timedelta(seconds=secs)
                print(f"\n  API call quota used up - waiting {secs // 60}m {secs % 60}s "
                      f"(resumes about {until:%H:%M}). Leave this window open.", flush=True)

    # ---- disk cache for completed (past) windows, so re-runs skip finished requests
    cache_dir = None

    def _cache_path(self, url):
        if not self.cache_dir:
            return None
        return os.path.join(self.cache_dir, hashlib.sha1(url.encode()).hexdigest() + ".json")

    def get(self, path, headers=None, cacheable=False):
        url = f"{BASE_URL}{path}"
        cpath = self._cache_path(url) if cacheable else None
        if cpath and os.path.isfile(cpath):
            try:
                with open(cpath, encoding="utf-8") as fh:
                    return json.load(fh)
            except Exception:
                pass
        quota_waits = 0
        attempt = 0
        while attempt < 6:
            self._wait_gate()
            try:
                r = self.s.get(url, headers=headers or {}, timeout=120)
            except requests.RequestException as e:
                err = str(e)
            else:
                if r.status_code == 200:
                    data = r.json() if r.text.strip() else []
                    if cpath:
                        try:
                            with open(cpath, "w", encoding="utf-8") as fh:
                                json.dump(data, fh)
                        except Exception:
                            pass
                    return data
                if r.status_code == 429 or (r.status_code == 403 and "quota" in r.text.lower()):
                    quota_waits += 1
                    if quota_waits > 60:
                        raise RuntimeError("API quota still exhausted after many waits")
                    self._quota_pause(r.text)
                    continue  # quota waits don't count as failed attempts
                if r.status_code in (401, 403):
                    sys.exit(f"\nAccess denied ({r.status_code}). Check the subscription key "
                             f"and that it is enabled for TopoEverywhere.\n{r.text[:300]}")
                if r.status_code == 404:
                    return None
                err = f"HTTP {r.status_code}: {r.text[:200]}"
                if r.status_code not in (429, 500, 502, 503, 504):
                    raise RuntimeError(f"{url} -> {err}")
            time.sleep(2 ** attempt)
            attempt += 1
        raise RuntimeError(f"{url} failed after retries: {err}")

    def stations(self, ws):
        """Return the toponodes of one project, each with its prisms / measure points.
        None when the project is not found."""
        data = self.get(f"/v1/toponodes/{ws}")
        if data is None:
            return None, None
        return parse_stations(data), data

    def measurepoints(self, ws):
        data = self.get(f"/v1/measurepoints/{ws}")
        items = [i for i in (as_item(r) for r in find_records(data, ID_KEYS)) if i]
        return items, data

    @staticmethod
    def _complete(end):
        # only cache windows that ended more than 2 hours ago (data won't change)
        return end < datetime.now(timezone.utc) - timedelta(hours=2)

    def mp_readings(self, ws, mp_id, start, end):
        f, t = utc_str(start), utc_str(end)
        return self.get(f"/v1/measurepoints/{ws}/{mp_id}?from={f}&to={t}",
                        cacheable=self._complete(end))

    def readings(self, ws, node_id, start, end):
        # The docs put from/to in headers for this endpoint (query string on others);
        # send both so the date range is honoured either way.
        f, t = utc_str(start), utc_str(end)
        path = f"/v1/toponodes/{ws}/{node_id}?from={f}&to={t}"
        return self.get(path, headers={"from": f, "to": t}, cacheable=self._complete(end))


def as_item(r):
    nid, name = pick(r, ID_KEYS), pick(r, NAME_KEYS)
    if not nid:
        return None
    status = r.get("status") if isinstance(r, dict) else None
    return {"id": str(nid), "name": str(name if name not in (None, "") else nid),
            "status": str(status) if status else ""}


def child_items(rec):
    """Prisms nested inside a toponode record (first list of dicts with IDs)."""
    for v in rec.values():
        if isinstance(v, (list, dict)):
            kids = find_records(v, ID_KEYS)
            items = [i for i in (as_item(k) for k in kids) if i]
            if items:
                return items
    return []


def parse_stations(data):
    stations = []
    for rec in find_records(data, ID_KEYS):
        st = as_item(rec)
        if st:
            st["prisms"] = child_items(rec)
            stations.append(st)
    return stations


def extract_targets(payload, types=None):
    """TopoEverywhere toponode readings:
       {"id", "toponodeName", "targets": [{"name", "values": [{"time","x","y","z","observationType"}]}]}
    Returns rows for every target (prism), or None if the payload isn't in that shape."""
    if not isinstance(payload, dict) or not isinstance(payload.get("targets"), list):
        return None
    rows = []
    for t in payload["targets"]:
        if not isinstance(t, dict):
            continue
        name = str(t.get("name", ""))
        for v in t.get("values") or []:
            if types and str(v.get("observationType", "")).lower() not in types:
                continue
            d = parse_date(v.get("time"))
            x, y, z = to_float(v.get("x")), to_float(v.get("y")), to_float(v.get("z"))
            if d is None or (x is None and y is None and z is None):
                continue
            rows.append((name, x, y, z, d))
    return rows


def extract_metrics(name, payload):
    """TopoEverywhere measure-point readings:
       {"id", "measurePointName", "metrics": [{"field": "x", "results": [{"time", "value"}]}, ...]}
    X, Y and Z come as separate series; join them on timestamp."""
    if not isinstance(payload, dict) or not isinstance(payload.get("metrics"), list):
        return None
    by_time = {}
    for m in payload["metrics"]:
        field = str(m.get("field", "")).strip().lower()
        if field not in ("x", "y", "z"):
            continue
        for r in m.get("results") or []:
            t = r.get("time")
            if t is not None:
                by_time.setdefault(t, {})[field] = to_float(r.get("value"))
    rows = []
    for t, v in by_time.items():
        d = parse_date(t)
        if d is not None and any(v.get(k) is not None for k in ("x", "y", "z")):
            rows.append((name, v.get("x"), v.get("y"), v.get("z"), d))
    return rows


def extract_rows(name, payload, use_record_name=False, types=None):
    """use_record_name: when a whole station is fetched in one call, each reading
    should carry its own prism name - use it if present."""
    known = extract_targets(payload, types)
    if known is not None:
        return known
    known = extract_metrics(name, payload)
    if known is not None:
        return known
    rows = []
    for rec in find_records(payload, X_KEYS):
        rec_name = pick(rec, NAME_KEYS) if use_record_name else None
        if rec_name in (None, ""):
            rec_name = name
        # coordinates may sit at top level or inside a nested object
        src = rec
        if pick(rec, X_KEYS) is not None and isinstance(pick(rec, X_KEYS), dict):
            src = pick(rec, X_KEYS)
        x, y, z = to_float(pick(src, X_KEYS)), to_float(pick(src, Y_KEYS)), to_float(pick(src, Z_KEYS))
        d = parse_date(pick(rec, DATE_KEYS))
        if d is None or (x is None and y is None and z is None):
            continue
        rows.append((str(rec_name), x, y, z, d))
    return rows


# --------------------------------------------------------------------------- Excel
def write_excel(rows, path):
    wb = Workbook(write_only=True)
    bold = Font(bold=True)
    from openpyxl.cell import WriteOnlyCell

    def new_sheet(i):
        ws = wb.create_sheet("Raw XYZ" if i == 0 else f"Raw XYZ ({i + 1})")
        for col, w in zip("ABCDE", (15, 20, 20, 20, 23)):
            ws.column_dimensions[col].width = w
        hdr = []
        for h in HEADERS:
            c = WriteOnlyCell(ws, value=h)
            c.font = bold
            hdr.append(c)
        ws.append(hdr)
        return ws

    sheet_i, ws, n = 0, new_sheet(0), 0
    for name, x, y, z, d in rows:
        if n >= EXCEL_MAX_ROWS:
            sheet_i += 1
            ws, n = new_sheet(sheet_i), 0
        dc = WriteOnlyCell(ws, value=d)
        dc.number_format = "YYYY-MM-DD HH:MM:SS"
        ws.append([name, x, y, z, dc])
        n += 1
    wb.save(path)
    return sheet_i + 1


# --------------------------------------------------------------------------- main
def load_config():
    """Find topo_config.ini next to the script (or in the current folder).
    Also accepts topo_config.ini.txt, which Windows/Notepad often creates
    because file extensions are hidden."""
    here = HERE
    names = ["topo_config.ini", "topo_config.ini.txt", "topo_config.txt",
             "topo_config_example.ini", "topo_config.example.ini",
             "topo_config_example.ini.txt", "topo_config.example.ini.txt"]
    candidates = [os.path.join(d, n) for d in (here, os.getcwd()) for n in names]
    path = next((p for p in candidates if os.path.isfile(p)), None)
    if not path:
        print(f"No topo_config.ini found in {here}")
        return {}

    text = open(path, encoding="utf-8-sig", errors="replace").read()  # strips Notepad BOM
    cfg = configparser.ConfigParser()
    try:
        cfg.read_string(text if re.search(r"^\s*\[", text, re.M) else "[uby]\n" + text)
    except configparser.Error as e:
        print(f"Could not read {path}: {e}")
        return {}

    # accept any section name / key case
    sec = next((cfg[s] for s in cfg.sections() if s.lower() == "uby"),
               cfg[cfg.sections()[0]] if cfg.sections() else {})
    vals = {k.lower(): v.strip().strip('"').strip("'") for k, v in sec.items()}
    # optional [toponodes] section:  <toponode id> = <name>
    tsec = next((cfg[s] for s in cfg.sections() if s.lower() == "toponodes"), None)
    if tsec is not None:
        vals["_names"] = {k.lower(): v.strip() for k, v in tsec.items() if v.strip()}
    # optional [worksites] section:  <project name> = <worksite id>
    wsec = next((cfg[s] for s in cfg.sections() if s.lower() in ("worksites", "projects")), None)
    if wsec is not None:
        vals["_worksites"] = {k.upper(): v.strip() for k, v in wsec.items() if v.strip()}
    for k in ("key", "worksite"):
        if vals.get(k, "").upper().startswith("YOUR"):
            vals.pop(k)  # placeholder not filled in
    found = ", ".join(k for k in ("key", "worksite", "projects") if vals.get(k)) or "nothing usable"
    print(f"Config: {path} ({found})")
    return vals


def parse_local(s, end_of_day=False):
    s = s.strip()
    fmt = "%Y-%m-%d %H:%M" if " " in s else "%Y-%m-%d"
    dt = datetime.strptime(s, fmt)
    if end_of_day and fmt == "%Y-%m-%d":
        dt += timedelta(days=1)  # include the whole end day
    return dt.replace(tzinfo=MEL)


def main():
    ap = argparse.ArgumentParser(description="Export UBY TopoEverywhere prism data to Raw XYZ Excel.")
    ap.add_argument("--key", help="APIM subscription key (or UBY_API_KEY env / topo_config.ini)")
    ap.add_argument("--project", "--worksite", dest="project",
                    help="Project(s) to use: SP7, SP7A, SP8, SP9, SP10, SP10A (several separated by "
                         "commas), 'all', or a worksite ID. Default: all six split projects")
    ap.add_argument("--start", help="Start, Melbourne time: YYYY-MM-DD or 'YYYY-MM-DD HH:MM'")
    ap.add_argument("--end", help="End, Melbourne time (date = whole day included)")
    ap.add_argument("--toponode", help="Toponode (total station) name, number from --list, or ID; "
                                       "several separated by commas. Put the project in front when "
                                       "a name is in more than one project, e.g. SP9:YT_ATS_3013. "
                                       "Asked for if omitted.")
    ap.add_argument("--no-raw-fallback", action="store_true",
                    help="Leave out prisms that are no longer measure points (instead of using "
                         "their uncorrected toponode coordinates)")
    ap.add_argument("--no-cache", action="store_true",
                    help="Don't reuse or save downloaded data in the 'cache' folder")
    ap.add_argument("--raw", action="store_true",
                    help="Use the toponode's uncorrected prism coordinates instead of the "
                         "measure-point values (the platform export uses measure-point values)")
    ap.add_argument("--extra", help="Extra measure-point names to add to the export, comma-separated, "
                                    "e.g. LBAR003 or LBAR001,LBAR002")
    ap.add_argument("--ats-only", action="store_true",
                    help="Export only the ATS's own position readings (no prisms)")
    ap.add_argument("--no-station", action="store_true",
                    help="Leave out the ATS's own position rows")
    ap.add_argument("--include-disabled", action="store_true",
                    help="Also show/export toponodes marked Disabled (hidden by default)")
    ap.add_argument("--filter", help="Optional regex to keep only some prisms, e.g. 'GWYM'")
    ap.add_argument("--type", choices=["all", "monitoring", "reference"], default="all",
                    help="Which targets: all (default), monitoring prisms only, or reference prisms only")
    ap.add_argument("--out", help="Output file name (saved in the 'exported' folder) or a full path")
    ap.add_argument("--outdir", help="Folder to save into (default: 'exported' next to this script)")
    ap.add_argument("--workers", type=int, default=4, help="Parallel requests (default 4)")
    ap.add_argument("--list", action="store_true", help="List prisms and exit")
    ap.add_argument("--debug", action="store_true", help="Save raw JSON responses for checking")
    a = ap.parse_args()

    cfg = load_config()
    interactive = len(sys.argv) == 1
    key = a.key or os.environ.get("UBY_API_KEY") or cfg.get("key")
    if not key:
        key = getpass.getpass("Subscription key (hidden): ").strip()

    # ---- which projects (worksites)
    all_ws = {**WORKSITES, **cfg.get("_worksites", {})}
    guid = re.compile(r"^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$", re.I)
    ask = a.project or cfg.get("projects") or ""
    legacy = cfg.get("worksite", "")
    if not ask and legacy:
        if legacy.lower() == OLD_WORKSITE:
            print("Note: topo_config.ini still names the old SRL-D project - ignored, "
                  "using the split projects.")
        elif legacy.lower() not in {v.lower() for v in all_ws.values()}:
            ask = legacy  # some other worksite: keep working as before
    worksites = {}  # name -> id
    if not ask or ask.strip().lower() == "all":
        worksites = dict(all_ws)
    else:
        by_id = {v.lower(): k for k, v in all_ws.items()}
        for part in [x.strip() for x in ask.split(",") if x.strip()]:
            if part.upper() in all_ws:
                worksites[part.upper()] = all_ws[part.upper()]
            elif guid.match(part):
                if part.lower() == OLD_WORKSITE:
                    sys.exit("That is the old SRL-D project, which is no longer used. "
                             "Use SP7, SP7A, SP8, SP9, SP10 or SP10A.")
                worksites[by_id.get(part.lower(), part[:8])] = part
            else:
                sys.exit(f"Unknown project '{part}'. Use one of: {', '.join(all_ws)} "
                         "(or a worksite ID).")
    ws_name = {v.lower(): k for k, v in worksites.items()}

    client = TopoClient(key)
    if not a.no_cache:
        TopoClient.cache_dir = os.path.join(HERE, "cache")
        os.makedirs(TopoClient.cache_dir, exist_ok=True)
    print(f"Fetching toponodes from {len(worksites)} project(s): {', '.join(worksites)} ...")
    stations, raw_defs = [], {}
    for wname, wid in worksites.items():
        try:
            found, raw = client.stations(wid)
        except RuntimeError as err:
            print(f"  {wname}: could not read the toponodes ({str(err)[:120]})")
            continue
        if found is None:
            print(f"  {wname}: project not found (404) - check its ID under [worksites] "
                  "in topo_config.ini")
            continue
        raw_defs[wname] = raw
        for st in found:
            st["ws"], st["wsid"] = wname, wid
        stations.extend(found)
    if a.debug:
        with open(log_path("debug_toponodes.json"), "w") as f:
            json.dump(raw_defs, f, indent=2, default=str)
        print(f"Saved {log_path('debug_toponodes.json')}")
        mp_dump = {}
        for wname, wid in worksites.items():
            try:
                mp_dump[wname] = client.get(f"/v1/measurepoints/{wid}")
            except Exception as err:
                print(f"Could not fetch measure points of {wname}: {err}")
        with open(log_path("debug_measurepoints.json"), "w") as f:
            json.dump(mp_dump, f, indent=2, default=str)
        print(f"Saved {log_path('debug_measurepoints.json')}")
    if not stations:
        sys.exit("No toponodes recognised in the response. Run with --debug and send "
                 "Log\\debug_toponodes.json so the field names can be matched.")
    # Names: the API definition may only return IDs, so fill names from the
    # built-in list / [toponodes] section of topo_config.ini
    names = {**KNOWN_TOPONODES, **cfg.get("_names", {})}
    for s in stations:
        if s["name"] == s["id"] and s["id"].lower() in names:
            s["name"] = names[s["id"].lower()]
    if not a.include_disabled:
        stations = [s for s in stations if s.get("status", "").lower() != "disabled"
                    and s["id"].lower() not in DECOMMISSIONED]
    order = list(worksites)
    stations.sort(key=lambda s: (order.index(s["ws"]), s["name"].lower()))

    def show_stations():
        print()
        for i, s in enumerate(stations, 1):
            n = len(s["prisms"])
            extra = f"{n} prisms" if n else ""
            print(f"  {i:>3}. {s['ws']:<6} {s['name']:<22} {s.get('status', ''):<9} {s['id']}  {extra}")
        print()

    if a.list:
        show_stations()
        for s in stations:
            if s["prisms"]:
                print(f"{s['ws']} / {s['name']}:")
                for p in sorted(s["prisms"], key=lambda p: p["name"]):
                    print(f"    {p['name']:<30} {p['id']}")
        return

    # ---- choose the toponode(s)
    choice = a.toponode
    if not choice:
        show_stations()
        choice = input("Toponode (number or name; several: 1,3): ").strip()
    if not choice:
        sys.exit("No toponode chosen.")
    chosen = []
    for part in [c.strip() for c in choice.split(",") if c.strip()]:
        if part.isdigit() and 1 <= int(part) <= len(stations):
            chosen.append(stations[int(part) - 1])
            continue
        pool, want = stations, part
        if ":" in part and part.split(":", 1)[0].strip().upper() in worksites:
            proj, want = part.split(":", 1)
            pool = [s for s in stations if s["ws"] == proj.strip().upper()]
            want = want.strip()
        exact = [s for s in pool if want.lower() in (s["name"].lower(), s["id"].lower())]
        partial = [s for s in pool if want.lower() in s["name"].lower()]
        match = exact or partial
        if len(match) == 1:
            chosen.append(match[0])
        elif not match:
            sys.exit(f"No toponode matches '{part}'. Run with --list to see them.")
        else:
            sys.exit(f"'{part}' matches several toponodes: "
                     + ", ".join(f"{s['ws']}:{s['name']}" for s in match)
                     + ". Be more specific, or put the project in front (e.g. "
                     + f"{match[0]['ws']}:{match[0]['name']}).")

    start_s = a.start or input("Start date (Melbourne, YYYY-MM-DD): ")
    end_s = a.end or input("End date   (Melbourne, YYYY-MM-DD): ")
    start, end = parse_local(start_s), parse_local(end_s, end_of_day=True)
    if end <= start:
        sys.exit("End must be after start.")

    tag = "_".join(re.sub(r"[^\w\-]+", "_", s["name"]).strip("_").lower() for s in chosen)[:60]
    if a.ats_only:
        tag += "_ats_only"
    out = a.out or f"{tag}_raw_export_{start:%Y%m%d}_{(end - timedelta(seconds=1)):%Y%m%d}.xlsx"
    if not os.path.dirname(out):
        # plain file name -> save into the "exported" folder next to this script
        outdir = a.outdir or os.path.join(HERE, "exported")
        os.makedirs(outdir, exist_ok=True)
        out = os.path.join(outdir, out)
    wins = list(windows(start, end))
    types = {"all": None, "monitoring": {"auscultation"}, "reference": {"reference"}}[a.type]
    rows, failed = [], []

    # ---- step 1: which prisms each ATS observed (toponode endpoint)
    jobs = [] if a.ats_only else [(st, s, e) for st in chosen for s, e in wins]
    if a.ats_only:
        print("ATS only: prisms skipped")
    else:
        print(f"Finding prisms: {len(jobs)} toponode requests ({len(wins)} week-windows)")
    seen = {}            # prism name -> (ATS name, observation type)
    raw_rows = []        # toponode (uncorrected) coordinates: used with --raw, or for prisms
                         # that are no longer measure points
    done, debug_saved = 0, False
    with ThreadPoolExecutor(max_workers=max(1, a.workers)) as ex:
        futs = {ex.submit(client.readings, st["wsid"], st["id"], s, e): (st, s, e) for st, s, e in jobs}
        for f in as_completed(futs):
            st, s, e = futs[f]
            done += 1
            try:
                payload = f.result()
                if a.debug and payload and not debug_saved:
                    with open(log_path("debug_readings_sample.json"), "w") as fh:
                        json.dump(payload, fh, indent=2, default=str)
                    debug_saved = True
                if isinstance(payload, dict):
                    for t in payload.get("targets") or []:
                        vals = t.get("values") or []
                        otype = str(vals[0].get("observationType", "")).lower() if vals else ""
                        seen.setdefault(str(t.get("name", "")), (st["name"], otype, st["wsid"]))
                if payload:
                    raw_rows.extend(extract_rows(st["name"], payload, use_record_name=True, types=types))
            except Exception as err:
                failed.append((st["name"], s, e, str(err)))
            print(f"\r  {done}/{len(jobs)} requests, {len(seen)} prisms found", end="", flush=True)
    if jobs:
        print()

    prism_names = sorted(n for n, v in seen.items() if n and (not types or v[1] in types))
    if a.filter:
        prism_names = [n for n in prism_names if re.search(a.filter, n, re.I)]

    # ---- step 2: coordinates from the MeasurePoints endpoint (same values as the platform export)
    if a.ats_only:
        a.no_station, a.raw, prism_names = False, False, []
    # the ATS has the same ID as a toponode and as a measure point, so the list is
    # only needed to look up prisms
    extras = [x.strip() for x in (a.extra or "").split(",") if x.strip()]
    need_mp = (bool(prism_names) and not a.raw) or bool(extras)
    mp_lists, mp_raw_all = {}, {}   # worksite id -> {lower name: (id, name)}

    def mp_list(wid):
        """Measure points of one project (fetched once)."""
        if wid not in mp_lists:
            try:
                mps, mp_raw = client.measurepoints(wid)
                mp_lists[wid] = {m["name"].strip().lower(): (m["id"], m["name"].strip()) for m in mps}
                mp_raw_all[ws_name.get(wid.lower(), wid)] = mp_raw
            except Exception as err:
                print(f"Could not read the measure-point list of "
                      f"{ws_name.get(wid.lower(), wid)}: {err}")
                mp_lists[wid] = {}
        return mp_lists[wid]

    def find_mp(name, first=None):
        """Look for a measure point by name: in the project given first, then in the
        other projects. Returns (worksite id, measure point id, name) or None."""
        order_ids = ([first] if first else []) + [w for w in worksites.values() if w != first]
        for wid in order_ids:
            hit = mp_list(wid).get(name.strip().lower())
            if hit:
                return wid, hit[0], hit[1]
        return None

    if need_mp:
        print("Fetching measure-point lists ...")

    wanted = []          # (worksite id, measure point id, name to write)
    if not a.no_station:
        for st in chosen:
            # the ATS has the same ID as a toponode and as a measure point
            wanted.append((st["wsid"], st["id"], st["name"]))
    if a.raw:
        rows.extend(raw_rows)
    else:
        missing, moved = [], {}
        for n in prism_names:
            home = seen[n][2]
            hit = find_mp(n, home)
            if not hit:
                missing.append(n)
                continue
            wanted.append((hit[0], hit[1], n))
            if hit[0] != home:
                moved.setdefault(ws_name.get(hit[0].lower(), hit[0]), []).append(n)
        for wname, names_ in moved.items():
            print(f"NOTE: {len(names_)} prisms have their measure point in project {wname} "
                  f"({', '.join(names_[:5])}{', ...' if len(names_) > 5 else ''}).")
        if missing and a.no_raw_fallback:
            print(f"NOTE: leaving out {len(missing)} prisms that are not measure points in any "
                  f"of the projects ({', '.join(missing[:5])}{', ...' if len(missing) > 5 else ''}).")
        elif missing:
            ms = set(missing)
            fallback = [r for r in raw_rows if r[0] in ms]
            rows.extend(fallback)
            print(f"NOTE: {len(missing)} prisms are not measure points in any of the projects "
                  f"({', '.join(missing[:5])}{', ...' if len(missing) > 5 else ''}).")
            print(f"      Using their toponode (uncorrected) coordinates: {len(fallback):,} readings.")

    have = {n.lower() for _, _, n in wanted}
    home0 = chosen[0]["wsid"] if chosen else None
    for x in extras:
        hit = find_mp(x, home0)
        if not hit:
            flat = x.lower().replace("-", "").replace("_", "")
            close = sorted({v[1] for lst in mp_lists.values() for k, v in lst.items()
                            if flat in k.replace("-", "").replace("_", "")})[:5]
            print(f"WARNING: extra point '{x}' not found in any project"
                  + (f" (similar: {', '.join(close)})" if close else ""))
        elif x.lower() not in have:
            wanted.append(hit)
            have.add(x.lower())
            print(f"Adding extra point {hit[2]} (project {ws_name.get(hit[0].lower(), hit[0])})")
    if a.debug and mp_raw_all:
        with open(log_path("debug_measurepoints.json"), "w") as fh:
            json.dump(mp_raw_all, fh, indent=2, default=str)

    if wanted:
        jobs = [(w, s, e) for w in wanted for s, e in wins]
        print(f"Downloading coordinates: {len(wanted)} points x {len(wins)} week-windows = {len(jobs)} requests")
        done, debug_saved = 0, False
        with ThreadPoolExecutor(max_workers=max(1, a.workers)) as ex:
            futs = {ex.submit(client.mp_readings, w[0], w[1], s, e): (w, s, e) for w, s, e in jobs}
            for f in as_completed(futs):
                (_wid, mid, name), s, e = futs[f]
                done += 1
                try:
                    payload = f.result()
                    if a.debug and payload and not debug_saved:
                        with open(log_path("debug_station_readings.json"), "w") as fh:
                            json.dump(payload, fh, indent=2, default=str)
                        debug_saved = True
                    if payload:
                        rows.extend((name,) + r[1:] for r in extract_rows(name, payload))
                except Exception as err:
                    failed.append((name, s, e, str(err)))
                print(f"\r  {done}/{len(jobs)} requests, {len(rows):,} readings", end="", flush=True)
        print()

    # de-duplicate (window edges) and sort like the platform export
    rows = sorted(set(rows), key=lambda r: (r[0], r[4]))
    if rows:
        s_naive, e_naive = start.replace(tzinfo=None), end.replace(tzinfo=None)
        inside = sum(1 for r in rows if s_naive <= r[4] <= e_naive)
        print(f"Readings from {min(r[4] for r in rows)} to {max(r[4] for r in rows)} (Melbourne)")
        if inside < len(rows):
            print(f"WARNING: {len(rows) - inside:,} readings are outside the dates you asked for - "
                  "the API may be ignoring the date range.")
    if not rows:
        print("No readings returned. If prisms do have data in that range, run again with "
              "--debug and check Log\\debug_readings_sample.json for the field names.")
    else:
        sheets = write_excel(rows, out)
        what = "ATS" if a.ats_only else "points (prisms + ATS)"
        print(f"Saved {len(rows):,} readings from {len({r[0] for r in rows})} {what} "
              f"to {out}" + (f" ({sheets} sheets)" if sheets > 1 else ""))

    if failed:
        print(f"\n{len(failed)} requests failed:")
        for name, s, e, err in failed[:20]:
            print(f"  {name} {s:%Y-%m-%d}..{e:%Y-%m-%d}: {err[:120]}")

    if interactive:
        input("\nPress Enter to close.")


if __name__ == "__main__":
    main()
