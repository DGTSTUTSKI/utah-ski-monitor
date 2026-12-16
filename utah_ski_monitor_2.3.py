#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Utah Ski Monitor 2.3  --  Solitude, Snowbird, Alta, Brighton

Watches lift, trail and gate/terrain-area status and emails you when something
changes. Needs only Python 3.9 or newer. Nothing to pip install.

  python utah_ski_monitor_2.3.py --status       show live status now (saves nothing, sends nothing)
  python utah_ski_monitor_2.3.py --status --all same, and list every trail
  python utah_ski_monitor_2.3.py --setup        choose resorts and enter email settings
  python utah_ski_monitor_2.3.py --test-email   send a sample alert
  python utah_ski_monitor_2.3.py                run continuously (checks every 5 minutes)
  python utah_ski_monitor_2.3.py --once         one check, then exit (Task Scheduler / cron)
  python utah_ski_monitor_2.3.py --summary-now  send today's summary email now

Files kept next to this script:
  utah_ski_config.json   settings (made by --setup, safe to edit by hand)
  utah_ski_state.json    last known status of every lift, trail and gate
  utah_ski_changes.csv   one row per status change (opens in Excel)
  utah_ski_monitor.log   activity log

Running it somewhere else (GitHub Actions, a server): keep the email details out
of the config file and pass them as environment variables instead:
  UTAH_SKI_EMAIL_USER      the address that sends the alerts
  UTAH_SKI_SMTP_PASSWORD   its app password
  UTAH_SKI_EMAIL_TO        who gets the alerts (comma separated)
--once exits with 0 after a normal check, 3 if no resort answered, 4 if an alert
email could not be sent (at most once an hour), 2 for a config problem.

Where the data comes from:
  Solitude  mtnpowder.com feed (Alterra), resortId=65
  Snowbird  api.snowbird.com  lifts / trails / terrains (JSON)
  Alta      window.Alta JSON embedded in alta.com/lift-terrain-status
  Brighton  brightonresort.com/api/reportpal (JSON)
"""

from __future__ import annotations

import argparse
import copy
import csv
import getpass
import gzip
import http.client
import json
import logging
import os
import re
import smtplib
import ssl
import sys
import time
import urllib.error
import urllib.request
import zlib
from datetime import datetime, timedelta
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from html import escape
from logging.handlers import RotatingFileHandler
from pathlib import Path
from urllib.parse import urlsplit

VERSION = "2.3"
log = logging.getLogger("utah_ski_monitor")

# ─── Sources ──────────────────────────────────────────────────────────────────

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

# Any of these can be overridden in the config file under "urls".
URLS = {
    "solitude":          "https://mtnpowder.com/feed?resortId=65",
    "snowbird_lifts":    "https://api.snowbird.com/api/v1/dor/drupal/lifts",
    "snowbird_trails":   "https://api.snowbird.com/api/v1/dor/drupal/trails",
    "snowbird_terrains": "https://api.snowbird.com/api/v1/dor/drupal/terrains",
    "alta":              "https://www.alta.com/lift-terrain-status",
    "brighton":          "https://www.brightonresort.com/api/reportpal?resortName=br&useReportPal=true",
}

RESORTS = {
    "solitude": {"name": "Solitude", "color": "#1d3557",
                 "report": "https://www.solitudemountain.com/mountain-and-village/conditions-and-maps"},
    "snowbird": {"name": "Snowbird", "color": "#003049",
                 "report": "https://www.snowbird.com/the-mountain/mountain-report/lift-trail-report/"},
    "alta":     {"name": "Alta", "color": "#6b2737",
                 "report": "https://www.alta.com/lift-terrain-status"},
    "brighton": {"name": "Brighton", "color": "#1b4332",
                 "report": "https://www.brightonresort.com/conditions"},
}

CATEGORIES = ("lifts", "gates", "trails")
CATEGORY_TITLE = {"lifts": "Lifts", "gates": "Gates & terrain areas", "trails": "Trails"}
CATEGORY_WORD = {"lifts": "lift", "gates": "gate", "trails": "trail"}

STATUSES = ("open", "hold", "expected", "closed", "unknown")
STATUS_TEXT = {"open": "OPEN", "hold": "ON HOLD", "expected": "EXPECTED",
               "closed": "CLOSED", "unknown": "UNKNOWN"}
STATUS_COLOR = {"open": "#2a9d5c", "hold": "#e9a23b", "expected": "#3a9fb5",
                "closed": "#d64545", "unknown": "#888888"}

DEFAULT_CONFIG = {
    "resorts": ["solitude", "snowbird", "alta", "brighton"],
    "categories": ["lifts", "gates", "trails"],        # what to send alerts about
    "alert_on": ["open", "hold", "closed"],            # add "expected" for Snowbird's Expected heads-up
    "interval_minutes": 5,
    "active_hours": ["05:00", "19:00"],                # continuous mode only checks between these; null = always
    "closed_alert_window": ["08:00", "15:30"],         # "closed" alerts only inside this window; null = always
    "daily_summary_time": "16:15",                     # null = no daily summary
    "failure_alert_after": 6,                          # consecutive failed checks before a "no data" email
    "include_nordic": False,                           # Solitude Nordic trails
    "email": {
        "smtp_host": "smtp.gmail.com",
        "smtp_port": 587,
        "username": "",
        "password": "",                                # or set the UTAH_SKI_SMTP_PASSWORD environment variable
        "from_addr": "",
        "to_addrs": [],
    },
    "urls": {},
}

KEEP_DAYS = 14           # how long day records and vanished items are kept
OUTBOX_HOURS = 12        # how long an unsent email is retried
AUTH_RETRY_MINUTES = 60  # after a refused login, wait this long before trying the same password again


class FetchError(Exception):
    """A source could not be read or did not look the way we expect."""


class ConfigError(Exception):
    pass


# ─── Time helpers ─────────────────────────────────────────────────────────────

def local_now():
    """Current Utah wall-clock time as a naive datetime."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Denver")).replace(tzinfo=None)
    except Exception:
        # Windows has no time-zone database unless the tzdata package is
        # installed, so fall back to this computer's own clock.
        return datetime.now()


def fmt_time(dt):
    return dt.strftime("%I:%M %p").lstrip("0")


def parse_hhmm(value):
    """'15:30' -> minutes after midnight, or None."""
    if not value or not isinstance(value, str):
        return None
    m = re.match(r"^\s*(\d{1,2}):(\d{2})\s*$", value)
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    if h > 24 or mi > 59 or (h == 24 and mi):
        return None
    return h * 60 + mi


def in_window(window, now):
    """True if now falls inside [start, end) given as ['HH:MM', 'HH:MM']. No window = always."""
    if not window:
        return True
    start, end = parse_hhmm(window[0]), parse_hhmm(window[1])
    if start is None or end is None:
        return True
    minute = now.hour * 60 + now.minute
    if start <= end:
        return start <= minute < end
    return minute >= start or minute < end          # window that wraps past midnight


# ─── Status normalization ─────────────────────────────────────────────────────

def _squash(text):
    return re.sub(r"[\s_\-]+", " ", str(text).lower()).strip()


def normalize_status(raw, label=None):
    """
    Map whatever a resort reports onto open / hold / expected / closed / unknown.
    Returns (status, label); label is the resort's own wording when it says more
    than the plain status does, e.g. ('closed', 'Wind Closure').
    """
    if isinstance(raw, bool):
        return ("open" if raw else "closed"), ""
    if raw is None:
        return "unknown", ""
    if isinstance(raw, (int, float)):
        return ("open" if raw else "closed"), ""
    text = str(raw).strip()
    if not text:
        return "unknown", ""
    low = _squash(text)
    # "closed" is tested before "open" on purpose: "Closed (opens tomorrow)"
    # contains the word open.
    if low in ("false", "no", "0"):
        status = "closed"
    elif low in ("true", "yes", "1"):
        status = "open"
    elif low.startswith("closed") or "closure" in low or low in ("close", "down", "not operating"):
        status = "closed"
    elif "school only" in low:
        status = "closed"
    elif "hold" in low or "delay" in low or low == "standby":
        status = "hold"
    elif low.startswith(("expected", "scheduled", "pending", "anticipated")):
        status = "expected"
    elif low.startswith("open") or low.endswith(" open") or low in ("groomed", "operating", "running"):
        status = "open"
    else:
        status = "unknown"
    shown = str(label).strip() if label not in (None, "") else text
    if "_" in shown and " " not in shown:
        shown = shown.replace("_", " ").capitalize()
    if _squash(shown) in (status, "on hold", "true", "false", "yes", "no", "0", "1"):
        shown = ""
    return status, shown


def status_phrase(status, label=""):
    text = STATUS_TEXT.get(status, str(status).upper())
    return "%s (%s)" % (text, label) if label else text


# ─── HTTP ─────────────────────────────────────────────────────────────────────

def source_url(cfg, key):
    return (cfg.get("urls") or {}).get(key) or URLS[key]


def http_get(url, extra_headers=None, timeout=25):
    """GET a URL and return its text. Retries once. Raises FetchError."""
    headers = {
        "User-Agent": USER_AGENT,
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-US,en;q=0.9",
        "Accept-Encoding": "gzip",
    }
    headers.update(extra_headers or {})
    host = urlsplit(url).netloc or url
    problem = None
    for attempt in (1, 2):
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
                if (resp.headers.get("Content-Encoding") or "").lower() == "gzip":
                    raw = gzip.decompress(raw)
                charset = resp.headers.get_content_charset() or "utf-8"
                return raw.decode(charset, errors="replace")
        except urllib.error.HTTPError as exc:
            problem = FetchError("HTTP %s from %s" % (exc.code, host))
            if exc.code in (400, 401, 403, 404, 410):
                break                               # asking again will not help
        except urllib.error.URLError as exc:
            problem = FetchError("could not reach %s (%s)" % (host, exc.reason))
        except (OSError, http.client.HTTPException, EOFError, zlib.error, LookupError) as exc:
            problem = FetchError("could not read %s (%s: %s)" % (host, type(exc).__name__, exc))
        if attempt == 1:
            time.sleep(2)
    raise problem


def get_json(url, extra_headers=None):
    text = http_get(url, extra_headers)
    try:
        return json.loads(text)
    except ValueError:
        host = urlsplit(url).netloc or url
        raise FetchError("%s did not return JSON (starts: %r)" % (host, text[:60]))


def extract_js_object(page, marker):
    """Find `marker = {...}` in a page's source and return the parsed object."""
    decoder = json.JSONDecoder()
    at = page.find(marker)
    while at != -1:
        m = re.match(r"\s*=\s*", page[at + len(marker): at + len(marker) + 40])
        if m:
            start = at + len(marker) + m.end()
            if page[start:start + 1] in ("{", "["):
                try:
                    obj, _ = decoder.raw_decode(page, start)
                    return obj
                except ValueError:
                    pass
        at = page.find(marker, at + 1)
    raise FetchError("%s data was not found in the page" % marker)


# ─── Fetchers ─────────────────────────────────────────────────────────────────
# Each returns {"lifts": {...}, "gates": {...}, "trails": {...}} where every
# value is {key: {"name": ..., "status": ..., "label": ..., "kind": ...}}.

def _empty():
    return {"lifts": {}, "gates": {}, "trails": {}}


def _add(bucket, key, name, raw_status, label=None, kind=None):
    name = " ".join(str(name or "").split())
    if not name:
        return
    status, shown = normalize_status(raw_status, label)
    item = {"name": name, "status": status}
    if shown:
        item["label"] = shown
    if kind:
        item["kind"] = kind
    bucket[str(key) if key not in (None, "") else "n:" + name.lower()] = item


def _key(prefix, ident):
    return "%s-%s" % (prefix, ident) if ident not in (None, "") else None


def _as_list(value, key=None):
    """Feeds sometimes give a list, a single object, or null. Always return a list."""
    if key is not None:
        value = value.get(key) if isinstance(value, dict) else None
    if value is None:
        return []
    if isinstance(value, dict):
        return [value]
    return [v for v in value if isinstance(v, dict)] if isinstance(value, list) else []


def fetch_solitude(cfg):
    data = get_json(source_url(cfg, "solitude"))
    resort = None
    if isinstance(data, dict) and isinstance(data.get("Resorts"), list):     # full feed
        for r in data["Resorts"]:
            if isinstance(r, dict) and str(r.get("Name", "")).strip().lower() == "solitude":
                resort = r
    elif isinstance(data, dict):                                             # ?resortId=65
        resort = data
    if not resort or not isinstance(resort.get("MountainAreas"), list):
        raise FetchError("Solitude was not found in the mtnpowder feed")
    if "solitude" not in str(resort.get("Name", "solitude")).lower():
        raise FetchError("the mtnpowder feed returned %r instead of Solitude" % resort.get("Name"))
    out = _empty()
    for area in _as_list(resort.get("MountainAreas")):
        area_name = str(area.get("Name") or "").strip().lower()
        for lift in _as_list(area.get("Lifts")):
            _add(out["lifts"], lift.get("Id"), lift.get("Name"),
                 lift.get("StatusEnglish") or lift.get("Status"), lift.get("Status"))
        for trail in _as_list(area.get("Trails")):
            nordic = area_name == "nordic" or str(trail.get("Nordic", "")).strip().lower() == "yes"
            if nordic and not cfg.get("include_nordic"):
                continue
            _add(out["trails"], trail.get("Id"), trail.get("Name"),
                 trail.get("StatusEnglish") or trail.get("Status"), trail.get("Status"))
        if area_name == "terrain areas":
            # Solitude has no separate gate entries; these area statuses
            # (Honeycomb Canyon, Fantasy Ridge, ...) are the closest thing.
            for act in _as_list(area.get("Activities")):
                _add(out["gates"], act.get("Id"), act.get("Name"),
                     act.get("StatusEnglish") or act.get("Status"), act.get("Status"), kind="area")
    return out


def fetch_snowbird(cfg):
    headers = {"Origin": "https://www.snowbird.com", "Referer": "https://www.snowbird.com/"}
    lifts = get_json(source_url(cfg, "snowbird_lifts"), headers)
    trails = get_json(source_url(cfg, "snowbird_trails"), headers)
    terrains = get_json(source_url(cfg, "snowbird_terrains"), headers)
    for label, value in (("lifts", lifts), ("trails", trails), ("terrains", terrains)):
        if not isinstance(value, list):
            raise FetchError("Snowbird %s came back in an unexpected format" % label)
    out = _empty()
    for lift in _as_list(lifts):
        if str(lift.get("season") or "").lower() == "summer":
            continue
        _add(out["lifts"], lift.get("id"), lift.get("name"), lift.get("status"))
    for trail in _as_list(trails):
        kind = str(trail.get("type") or "").lower()
        if str(trail.get("season") or "").lower() == "summer" or (kind and kind != "alpine_trail"):
            continue                                # hiking and bike trails
        _add(out["trails"], trail.get("id"), trail.get("name"), trail.get("status"))
    for gate in _as_list(terrains):
        _add(out["gates"], gate.get("id"), gate.get("name"), gate.get("status"))
    return out


def fetch_alta(cfg):
    page = http_get(source_url(cfg, "alta"),
                    {"Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"})
    data = extract_js_object(page, "window.Alta")
    status = data.get("liftStatus") if isinstance(data, dict) else None
    if not isinstance(status, dict) or not isinstance(status.get("lifts"), list):
        raise FetchError("Alta's page data no longer has liftStatus.lifts")
    out = _empty()
    for lift in _as_list(status.get("lifts")):
        _add(out["lifts"], _key("lift", lift.get("id")), lift.get("name"), lift.get("open"))
        for run in _as_list(lift.get("runs")):
            # A run reachable from two lifts is listed under both with the same id.
            _add(out["trails"], _key("run", run.get("id")), run.get("name"), run.get("open"))
    for gate in _as_list(status.get("accessGates")):
        _add(out["gates"], _key("gate", gate.get("id")), gate.get("name"), gate.get("open"))
    for area in _as_list(status.get("terrainAreas")):
        raw = area.get("status") if area.get("status") not in (None, "") else area.get("open")
        _add(out["gates"], _key("area", area.get("id")), area.get("name"), raw, kind="area")
    return out


def fetch_brighton(cfg):
    data = get_json(source_url(cfg, "brighton"),
                    {"Referer": "https://www.brightonresort.com/conditions"})
    facilities = data.get("facilities") if isinstance(data, dict) else None
    areas = _as_list((facilities or {}).get("areas"), "area")
    if not areas:
        raise FetchError("Brighton's report no longer has facilities.areas.area")
    out = _empty()
    for area in areas:
        for lift in _as_list(area.get("lifts"), "lift"):
            _add(out["lifts"], lift.get("id"), lift.get("name"),
                 lift.get("statusIcon") or lift.get("status"), lift.get("status"))
        for trail in _as_list(area.get("trails"), "trail"):
            _add(out["trails"], trail.get("id"), trail.get("name"),
                 trail.get("statusIcon") or trail.get("status"), trail.get("status"))
        # Empty today, but read them if Brighton starts filling them in.
        for field in ("gates", "specialTerrain", "nonDesignatedTrails"):
            box = area.get(field)
            groups = list(box.values()) if isinstance(box, dict) else [box]
            for group in groups:
                for gate in _as_list(group):
                    _add(out["gates"], gate.get("id"), gate.get("name"),
                         gate.get("statusIcon") or gate.get("status"), gate.get("status"))
    return out


FETCHERS = {"solitude": fetch_solitude, "snowbird": fetch_snowbird,
            "alta": fetch_alta, "brighton": fetch_brighton}


def fetch_resort(rid, cfg):
    data = FETCHERS[rid](cfg)
    if not data.get("lifts"):
        raise FetchError("the response contained no lifts")
    return data


# ─── Config ───────────────────────────────────────────────────────────────────

class Paths:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.config = self.folder / "utah_ski_config.json"
        self.state = self.folder / "utah_ski_state.json"
        self.changes = self.folder / "utah_ski_changes.csv"
        self.log = self.folder / "utah_ski_monitor.log"


def load_config(path):
    """Read the config file over the defaults. Returns (config, warnings)."""
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    warnings = []
    user = {}
    if Path(path).exists():
        try:
            with open(path, encoding="utf-8-sig") as fh:
                user = json.load(fh)
        except ValueError as exc:
            raise ConfigError("%s is not valid JSON: %s" % (Path(path).name, exc))
        except OSError as exc:
            raise ConfigError("could not read %s: %s" % (Path(path).name, exc))
        if not isinstance(user, dict):
            raise ConfigError("%s should contain a JSON object" % Path(path).name)
    for key, value in user.items():
        if key in ("email", "urls"):
            if isinstance(value, dict):
                cfg[key].update(value)
        else:
            cfg[key] = value
    if "interval_minutes" not in user and "check_interval" in user:      # 1.x name
        cfg["interval_minutes"] = user["check_interval"]

    resorts = cfg.get("resorts")
    resorts = [resorts] if isinstance(resorts, str) else (resorts or [])
    known = [str(r).lower() for r in resorts if str(r).lower() in RESORTS]
    for r in resorts:
        if str(r).lower() not in RESORTS:
            warnings.append("ignoring unknown resort %r in the config" % r)
    cfg["resorts"] = list(dict.fromkeys(known)) or list(DEFAULT_CONFIG["resorts"])

    alias = {"terrain": "trails", "runs": "trails", "trail": "trails", "lift": "lifts", "gate": "gates"}
    cats = cfg.get("categories")
    cats = [cats] if isinstance(cats, str) else (cats or [])
    cats = [alias.get(str(c).lower(), str(c).lower()) for c in cats]
    cfg["categories"] = [c for c in CATEGORIES if c in cats] or list(CATEGORIES)

    alert_on = cfg.get("alert_on")
    alert_on = [alert_on] if isinstance(alert_on, str) else (alert_on or [])
    alert_on = [{"on hold": "hold"}.get(str(s).lower(), str(s).lower()) for s in alert_on]
    cfg["alert_on"] = [s for s in STATUSES if s in alert_on] or list(DEFAULT_CONFIG["alert_on"])

    try:
        cfg["interval_minutes"] = min(max(float(cfg.get("interval_minutes", 5)), 1.0), 120.0)
    except (TypeError, ValueError):
        warnings.append("interval_minutes is not a number; using 5")
        cfg["interval_minutes"] = 5.0
    try:
        cfg["failure_alert_after"] = max(int(cfg.get("failure_alert_after", 6)), 1)
    except (TypeError, ValueError):
        cfg["failure_alert_after"] = 6
    for key in ("active_hours", "closed_alert_window"):
        win = cfg.get(key)
        ok = (isinstance(win, (list, tuple)) and len(win) == 2
              and parse_hhmm(win[0]) is not None and parse_hhmm(win[1]) is not None)
        if win and not ok:
            warnings.append("%s should look like [\"05:00\", \"19:00\"]; ignoring it" % key)
        cfg[key] = list(win) if ok else None
    if cfg.get("daily_summary_time") and parse_hhmm(cfg["daily_summary_time"]) is None:
        warnings.append("daily_summary_time should look like \"16:15\"; no summary will be sent")
        cfg["daily_summary_time"] = None

    em = cfg["email"]
    env = os.environ
    if env.get("UTAH_SKI_EMAIL_USER", "").strip():       # hosted runs keep these out of the config file
        em["username"] = em["from_addr"] = env["UTAH_SKI_EMAIL_USER"].strip()
    if env.get("UTAH_SKI_EMAIL_TO", "").strip():
        em["to_addrs"] = env["UTAH_SKI_EMAIL_TO"]
    if env.get("UTAH_SKI_SMTP_HOST", "").strip():
        em["smtp_host"] = env["UTAH_SKI_SMTP_HOST"].strip()
    if env.get("UTAH_SKI_SMTP_PORT", "").strip():
        em["smtp_port"] = env["UTAH_SKI_SMTP_PORT"].strip()
    to = em.get("to_addrs") or []
    if isinstance(to, str):
        to = to.replace(";", ",").split(",")
    em["to_addrs"] = [a.strip() for a in to if str(a).strip()]
    try:
        em["smtp_port"] = int(em.get("smtp_port") or 587)
    except (TypeError, ValueError):
        em["smtp_port"] = 587
    for key in ("smtp_host", "username", "password", "from_addr"):
        em[key] = str(em.get(key) or "").strip()
    return cfg, warnings


def smtp_password(cfg):
    pw = os.environ.get("UTAH_SKI_SMTP_PASSWORD") or cfg["email"].get("password") or ""
    if "gmail" in cfg["email"].get("smtp_host", "").lower():
        pw = pw.replace(" ", "")                    # Google shows app passwords in groups of four
    return pw


def looks_like_app_password(password):
    """A Gmail app password is 16 letters (Google shows it in four groups of four)."""
    bare = str(password or "").replace(" ", "")
    return len(bare) == 16 and bare.isalpha()


def email_ready(cfg):
    em = cfg["email"]
    if "gmail" in em.get("smtp_host", "").lower() and not smtp_password(cfg):
        return False                                # Gmail never accepts mail without a login
    return bool(em.get("smtp_host") and em.get("to_addrs") and (em.get("from_addr") or em.get("username")))


# ─── State ────────────────────────────────────────────────────────────────────

def new_state():
    return {"version": 2, "resorts": {}, "days": {}, "last_summary": "", "csv_pending": [], "outbox": []}


def load_state(path):
    path = Path(path)
    if path.exists():
        try:
            with open(path, encoding="utf-8") as fh:
                state = json.load(fh)
            if isinstance(state, dict) and state.get("version") == 2:
                for key, value in new_state().items():
                    state.setdefault(key, value)
                return state
            log.warning("%s is from an older version; starting a fresh baseline.", path.name)
        except (ValueError, OSError) as exc:
            log.warning("Could not read %s (%s); starting a fresh baseline.", path.name, exc)
    return new_state()


def save_state(path, state):
    path = Path(path)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(state, fh, indent=1, ensure_ascii=False)
    os.replace(tmp, path)


def apply_fetch(rstate, data, now):
    """
    Fold a fresh fetch into a resort's saved state.
    Returns (changes, csv_rows, is_baseline). Items missing from the fetch keep
    their last status, so a feed that drops a trail for a while causes no alert.
    """
    stamp = now.isoformat(timespec="seconds")
    seen = now.strftime("%Y-%m-%d")                 # by day: the saved file then barely changes between quiet checks
    is_baseline = not rstate.get("baseline")
    items = rstate.setdefault("items", {})
    changes, rows = [], []
    cutoff = (now - timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d")
    for cat in CATEGORIES:
        saved = items.setdefault(cat, {})
        fresh = data.get(cat) or {}
        for key, new in fresh.items():
            old = saved.get(key)
            label = new.get("label", "")
            if old is None:
                saved[key] = dict(new, since=stamp, seen=seen)
                rows.append((cat, new["name"], "", new["status"], label))
                continue
            if old.get("status") != new["status"]:
                changes.append({"category": cat, "key": key, "name": new["name"],
                                "old": old.get("status", "unknown"), "new": new["status"],
                                "label": label, "kind": new.get("kind") or CATEGORY_WORD[cat]})
                rows.append((cat, new["name"], old.get("status", ""), new["status"], label))
                old["since"] = stamp
            old.update(name=new["name"], status=new["status"], seen=seen)
            for extra in ("label", "kind"):
                if new.get(extra):
                    old[extra] = new[extra]
                else:
                    old.pop(extra, None)
        for key in [k for k, v in saved.items() if k not in fresh and str(v.get("seen", seen))[:10] < cutoff]:
            del saved[key]
    rstate["baseline"] = True
    return changes, rows, is_baseline


def count_open(items):
    return sum(1 for v in items.values() if v.get("status") == "open")


def prune_days(state, now):
    cutoff = (now - timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d")
    for day in [d for d in state["days"] if d < cutoff]:
        del state["days"][day]


# ─── Change log (CSV) ─────────────────────────────────────────────────────────

CSV_HEADER = ["timestamp", "resort", "category", "name", "old_status", "new_status", "detail"]


def flush_csv(paths, state, rows):
    """Append rows to the change log. If Excel has the file open, keep them for next time."""
    pending = state.get("csv_pending") or []
    pending.extend([list(r) for r in rows])
    state["csv_pending"] = pending
    if not pending:
        return
    try:
        is_new = not paths.changes.exists() or paths.changes.stat().st_size == 0
        with open(paths.changes, "a", newline="", encoding="utf-8-sig" if is_new else "utf-8") as fh:
            writer = csv.writer(fh)
            if is_new:
                writer.writerow(CSV_HEADER)
            writer.writerows(pending)
        state["csv_pending"] = []
    except OSError as exc:
        if len(pending) > 20000:
            state["csv_pending"] = pending[-20000:]
        log.warning("Could not write %s (%s). Is it open in Excel? Will try again next check.",
                    paths.changes.name, exc)


# ─── Email ────────────────────────────────────────────────────────────────────

SAVE_IT = ("run --setup again (on GitHub: update the SKI_EMAIL_APP_PASSWORD secret instead, "
           "then run the test-email task)")


def _login_hint(cfg, password):
    host = cfg["email"].get("smtp_host", "")
    if "gmail" in host.lower():
        if not looks_like_app_password(password):
            return ("The saved password is not a Gmail app password (those are 16 letters). Gmail does not accept "
                    "your normal password here. Create one at myaccount.google.com/apppasswords, then %s." % SAVE_IT)
        return ("Check that the app password was pasted completely and still exists in your Google account, "
                "or create a new one at myaccount.google.com/apppasswords, then %s." % SAVE_IT)
    return "Check the email address and password, then %s." % SAVE_IT


def deliver(cfg, subject, text, html=None):
    """
    Send one email. Returns "sent", "auth" (the mail server refused the login),
    "failed" (anything else went wrong) or "not_ready" (email is not set up).
    """
    em = cfg["email"]
    if not email_ready(cfg):
        return "not_ready"
    msg = EmailMessage()
    msg["Subject"] = " ".join(str(subject).split())      # a header must be a single line
    msg["From"] = em.get("from_addr") or em["username"]
    msg["To"] = ", ".join(em["to_addrs"])
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain="utah-ski-monitor.local")
    msg.set_content(text)
    if html:
        msg.add_alternative(html, subtype="html")
    host, port, password = em["smtp_host"], em["smtp_port"], smtp_password(cfg)
    where = "%s:%s" % (host, port)
    step, server = "connecting to " + where, None
    try:
        if port == 465:
            server = smtplib.SMTP_SSL(host, port, timeout=30, context=ssl.create_default_context())
        else:
            server = smtplib.SMTP(host, port, timeout=30)
        step = "greeting " + where
        server.ehlo()
        encrypted = port == 465
        if not encrypted and server.has_extn("starttls"):
            step = "switching to an encrypted connection"
            server.starttls(context=ssl.create_default_context())
            server.ehlo()
            encrypted = True
        if em.get("username") and password:
            if not encrypted:
                log.error("Email not sent: %s offers no encryption, so the password was not sent.", where)
                return "failed"
            step = "logging in"
            server.login(em["username"], password)
        step = "sending the message"
        server.send_message(msg)
        log.info("Email sent: %s", subject)
        return "sent"
    except smtplib.SMTPAuthenticationError:
        log.error("Email login was refused by %s. %s", host, _login_hint(cfg, password))
        return "auth"
    except (smtplib.SMTPException, OSError) as exc:
        if step == "logging in" and isinstance(exc, smtplib.SMTPServerDisconnected):
            # Some servers, Gmail included, hang up on a bad password instead of answering.
            log.error("%s hung up during login, which normally means it rejected the password. %s",
                      host, _login_hint(cfg, password))
            return "auth"
        hint = ""
        if step.startswith("connecting") and isinstance(exc, smtplib.SMTPServerDisconnected):
            hint = (" The server closed the connection before saying anything: check the SMTP port (Gmail uses 587)"
                    " and any security software that scans outgoing mail.")
        log.error("Email could not be sent: the problem came while %s (%s: %s).%s",
                  step, type(exc).__name__, " ".join(str(exc).split())[:200], hint)
        return "failed"
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                server.close()


def send_email(cfg, subject, text, html=None):
    return deliver(cfg, subject, text, html) == "sent"


def clear_email_pause(paths):
    """Forget a refused login so the next check tries the mail server again straight away."""
    if Path(paths.state).exists():
        state = load_state(paths.state)
        if state.pop("email_pause", None):
            save_state(paths.state, state)


def queue_email(state, subject, text, html, now):
    state["outbox"].append({"subject": subject, "text": text, "html": html,
                            "created": now.isoformat(timespec="seconds")})


def flush_outbox(cfg, state, now):
    """
    Send queued emails. Anything that fails is kept and retried for a few hours.
    Returns True if a send was tried on this call and did not get through.
    """
    if not state["outbox"]:
        return False
    if not email_ready(cfg):
        state["outbox"] = []
        return False
    stamp = now.isoformat(timespec="seconds")
    cutoff = (now - timedelta(hours=OUTBOX_HOURS)).isoformat(timespec="seconds")
    for mail in [m for m in state["outbox"] if m.get("created", "") < cutoff]:
        log.warning("Giving up on an unsent email: %s", mail.get("subject"))
    state["outbox"] = [m for m in state["outbox"] if m.get("created", "") >= cutoff]
    pause = state.get("email_pause") or {}
    if stamp < pause.get("until", ""):
        log.info("%d alert email(s) waiting. The mail login was refused; next try at %s, "
                 "or right after --setup or a --test-email that works.",
                 len(state["outbox"]), fmt_time(datetime.fromisoformat(pause["until"])))
        return False
    waiting = []
    for mail in state["outbox"]:
        if waiting:
            waiting.append(mail)                    # keep order; stop sending after the first failure
            continue
        try:
            outcome = deliver(cfg, mail["subject"], mail["text"], mail.get("html"))
        except Exception:
            log.exception("Dropping an email that could not be put together: %s", mail.get("subject"))
            continue
        if outcome != "sent":
            waiting.append(mail)
        if outcome == "auth":
            # Repeating a bad password every few minutes can get the account locked. Wait instead.
            until = now + timedelta(minutes=AUTH_RETRY_MINUTES)
            state["email_pause"] = {"until": until.isoformat(timespec="seconds")}
    state["outbox"] = waiting
    if not waiting:
        state.pop("email_pause", None)
    return bool(waiting)


def _priority(change):
    order = {"open": 0, "hold": 1, "expected": 2, "closed": 3, "unknown": 4}
    return (order.get(change["new"], 9), CATEGORIES.index(change["category"]), change["name"].lower())


def _page(title, subtitle, sections_html):
    return (
        '<!DOCTYPE html><html><head><meta charset="utf-8"></head>'
        '<body style="margin:0;padding:24px 8px;background:#eef2f7;'
        "font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Arial,sans-serif;color:#1f2933\">"
        '<div style="max-width:600px;margin:0 auto">'
        '<p style="margin:0 0 4px;font-size:20px;font-weight:700">%s</p>'
        '<p style="margin:0 0 16px;font-size:13px;color:#7b8794">%s</p>%s'
        '<p style="font-size:11px;color:#9aa5b1;margin:16px 0 0">Utah Ski Monitor %s</p>'
        "</div></body></html>" % (escape(title), escape(subtitle), sections_html, VERSION))


def _card(rid, inner_html):
    info = RESORTS[rid]
    return (
        '<div style="background:#ffffff;border-radius:10px;overflow:hidden;margin:0 0 16px;'
        'border:1px solid #d9e2ec">'
        '<div style="background:%s;color:#ffffff;padding:12px 18px;font-size:17px;font-weight:700">%s</div>'
        '<div style="padding:10px 18px 14px">%s'
        '<p style="margin:12px 0 0;font-size:12px"><a href="%s" style="color:#486581">Resort report</a></p>'
        "</div></div>" % (info["color"], escape(info["name"]), inner_html, escape(info["report"])))


def _badge(status, label=""):
    return ('<span style="display:inline-block;background:%s;color:#ffffff;border-radius:12px;'
            'padding:2px 10px;font-size:11px;font-weight:700;white-space:nowrap">%s</span>'
            % (STATUS_COLOR.get(status, "#888888"), escape(status_phrase(status, label))))


def noticed_line(now, previous):
    """'Noticed 10:42 AM. Check before that: 10:05 AM.'  previous is the ISO time of the last good check, or ''."""
    line = "Noticed %s." % fmt_time(now)
    try:
        before = datetime.fromisoformat(previous) if previous else None
    except ValueError:
        before = None
    if before:
        day = "" if before.date() == now.date() else before.strftime("%a %b ") + str(before.day) + ", "
        line += " Check before that: %s%s." % (day, fmt_time(before))
    return line


def build_alert_email(alerts, notices, now, previous=None):
    """
    alerts = {resort_id: [change, ...]}. previous = {resort_id: ISO time of the last good check before this one}.
    Returns (subject, text, html).
    """
    previous = previous or {}
    order = [rid for rid in RESORTS if alerts.get(rid)]
    everything = [(rid, c) for rid in order for c in alerts[rid]]
    lines, cards = [], []
    for rid in order:
        name = RESORTS[rid]["name"]
        when = noticed_line(now, previous.get(rid, ""))
        lines.append(name.upper())
        lines.append("  " + when)
        inner = ['<p style="margin:2px 0 0;font-size:13px;color:#486581">%s</p>' % escape(when)]
        for cat in CATEGORIES:
            group = sorted((c for c in alerts[rid] if c["category"] == cat), key=_priority)
            if not group:
                continue
            lines.append("  " + CATEGORY_TITLE[cat])
            inner.append('<p style="margin:10px 0 4px;font-size:11px;color:#7b8794;'
                         'text-transform:uppercase;letter-spacing:.5px">%s</p>'
                         '<table cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%%">'
                         % CATEGORY_TITLE[cat])
            for c in group:
                was = STATUS_TEXT.get(c["old"], c["old"]).lower()
                lines.append("    %-10s %s  (was %s)" % (status_phrase(c["new"], c.get("label", "")), c["name"], was))
                inner.append('<tr><td style="padding:4px 10px 4px 0;width:1%%">%s</td>'
                             '<td style="padding:4px 0;font-size:14px;font-weight:600">%s</td>'
                             '<td style="padding:4px 0;font-size:12px;color:#9aa5b1;text-align:right">was %s</td></tr>'
                             % (_badge(c["new"], c.get("label", "")), escape(c["name"]), escape(was)))
            inner.append("</table>")
        lines.append("  " + RESORTS[rid]["report"])
        lines.append("")
        cards.append(_card(rid, "".join(inner)))
    if notices:
        lines.append("NOTICES")
        lines.extend("  " + n for n in notices)
        cards.append('<div style="background:#fff8e6;border:1px solid #f0d9a0;border-radius:10px;'
                     'padding:12px 18px;font-size:13px;margin:0 0 16px">%s</div>'
                     % "<br>".join(escape(n) for n in notices))
    if everything:
        rid, lead = min(everything, key=lambda rc: _priority(rc[1]) + (order.index(rc[0]),))
        subject = "%s: %s %s %s" % (RESORTS[rid]["name"], lead["name"], lead.get("kind") or
                                    CATEGORY_WORD[lead["category"]], status_phrase(lead["new"], lead.get("label", "")))
        if len(everything) > 1:
            subject += " (+%d more)" % (len(everything) - 1)
        subject += " [%s]" % fmt_time(now)           # when the monitor noticed, not when the lift actually changed
        title = "%d status change%s" % (len(everything), "" if len(everything) == 1 else "s")
    else:
        subject = "Ski monitor: " + notices[0]
        title = "Ski monitor notice"
    subject = subject if len(subject) <= 140 else subject[:137] + "..."
    html = _page(title, now.strftime("%a %b ") + str(now.day) + ", " + fmt_time(now), "".join(cards))
    return subject, "\n".join(lines).rstrip() + "\n", html


def _day_note(record):
    parts = []
    if record and record.get("opened"):
        parts.append("opened " + record["opened"])
    if record and record.get("closed"):
        parts.append("closed " + record["closed"])
    return ", ".join(parts) or "no change today"


def build_summary_email(cfg, state, now):
    """Daily summary: where things stand now and what opened or closed today."""
    today = now.strftime("%Y-%m-%d")
    day = state["days"].get(today, {})
    lines, cards, heads = [], [], []
    for rid in cfg["resorts"]:
        name = RESORTS[rid]["name"]
        items = state["resorts"].get(rid, {}).get("items")
        if not items:
            lines += [name.upper(), "  no data yet", ""]
            cards.append(_card(rid, '<p style="font-size:13px;color:#7b8794">No data yet.</p>'))
            continue
        moved = day.get(rid, {})
        counts = []
        for cat in CATEGORIES:
            group = items.get(cat, {})
            if group:
                opened = sum(1 for k in group if moved.get(cat, {}).get(k, {}).get("opened"))
                counts.append("%s %d of %d open%s" % (CATEGORY_TITLE[cat].lower(), count_open(group), len(group),
                                                       (" (%d opened today)" % opened) if opened else ""))
        heads.append("%s %d/%d" % (name, count_open(items.get("lifts", {})), len(items.get("lifts", {}))))
        lines.append("%s: %s" % (name.upper(), "; ".join(counts)))
        inner = ['<p style="margin:8px 0;font-size:13px;color:#52606d">%s</p>' % escape("; ".join(counts))]
        for cat in ("lifts", "gates"):
            group = items.get(cat, {})
            if not group:
                continue
            lines.append("  " + CATEGORY_TITLE[cat])
            inner.append('<p style="margin:10px 0 4px;font-size:11px;color:#7b8794;text-transform:uppercase;'
                         'letter-spacing:.5px">%s</p><table cellpadding="0" cellspacing="0" '
                         'style="border-collapse:collapse;width:100%%">' % CATEGORY_TITLE[cat])
            for key, it in sorted(group.items(), key=lambda kv: kv[1]["name"].lower()):
                note = _day_note(moved.get(cat, {}).get(key))
                lines.append("    %-28s %-10s %s" % (it["name"][:28], status_phrase(it["status"], it.get("label", "")), note))
                inner.append('<tr><td style="padding:3px 0;font-size:13px;width:45%%">%s</td>'
                             '<td style="padding:3px 8px;width:1%%">%s</td>'
                             '<td style="padding:3px 0;font-size:12px;color:#7b8794;text-align:right">%s</td></tr>'
                             % (escape(it["name"]), _badge(it["status"], it.get("label", "")), escape(note)))
            inner.append("</table>")
        fail = state["resorts"][rid].get("fail_count", 0)
        if fail:
            warn = "No fresh data for the last %d checks (%s)." % (fail, state["resorts"][rid].get("last_error", ""))
            lines.append("  " + warn)
            inner.append('<p style="font-size:12px;color:#b7791f">%s</p>' % escape(warn))
        lines.append("")
        cards.append(_card(rid, "".join(inner)))
    date_text = now.strftime("%a %b ") + str(now.day)
    subject = "Ski summary %s: %s lifts open" % (date_text, ", ".join(heads)) if heads else "Ski summary %s" % date_text
    html = _page("Daily summary", date_text + ", " + fmt_time(now), "".join(cards))
    return subject, "\n".join(lines).rstrip() + "\n", html


def summary_due(cfg, state, now):
    due = parse_hhmm(cfg.get("daily_summary_time"))
    today = now.strftime("%Y-%m-%d")
    return (due is not None and now.hour * 60 + now.minute >= due
            and state.get("last_summary") != today and state["days"].get(today, {}).get("checks", 0) > 0)


# ─── One check of every resort ────────────────────────────────────────────────

def alert_worthy(change, cfg, now):
    if change["category"] not in cfg["categories"] or change["new"] not in cfg["alert_on"]:
        return False
    if change["new"] == "closed" and not in_window(cfg.get("closed_alert_window"), now):
        return False                                # end-of-day and overnight closures
    return True


def run_check(cfg, paths, now, live_clock=None):
    """
    Fetch every resort once, record changes, queue and send emails. Returns a summary dict.
    live_clock, when given, is called after each fetch so decisions use the time the data
    actually arrived: a laptop that sleeps in the middle of a check wakes up hours later.
    """
    state = load_state(paths.state)
    alerts, notices, rows, previous = {}, [], [], {}
    result = {"ok": [], "failed": {}, "changes": 0, "alerts": 0, "email_trouble": False}
    for rid in cfg["resorts"]:
        name = RESORTS[rid]["name"]
        rstate = state["resorts"].setdefault(rid, {})
        try:
            data = fetch_resort(rid, cfg)
        except Exception as exc:                    # a bad source must never stop the others
            data = exc
        if live_clock:
            now = live_clock()
        today = now.strftime("%Y-%m-%d")
        clock = fmt_time(now)
        day = state["days"].setdefault(today, {})
        if isinstance(data, Exception):
            exc = data
            reason = str(exc) if isinstance(exc, FetchError) else "%s: %s" % (type(exc).__name__, exc)
            reason = " ".join(reason.split())[:200]
            if not isinstance(exc, FetchError):
                log.debug("Unexpected error reading %s", name, exc_info=exc)
            rstate["fail_count"] = rstate.get("fail_count", 0) + 1
            rstate["last_error"] = reason
            result["failed"][rid] = reason
            log.warning("[%s] no data this check: %s (%d in a row)", name, reason, rstate["fail_count"])
            if rstate["fail_count"] >= cfg["failure_alert_after"] and not rstate.get("fail_alerted"):
                rstate["fail_alerted"] = True
                notices.append("%s: no data for the last %d checks (%s). Last good check: %s."
                               % (name, rstate["fail_count"], reason, rstate.get("last_ok_text") or "none yet"))
            continue
        if rstate.get("fail_alerted"):
            notices.append("%s: data is coming through again." % name)
        previous[rid] = rstate.get("last_ok", "")
        rstate.update(fail_count=0, fail_alerted=False, last_error="",
                      last_ok=now.isoformat(timespec="seconds"), last_ok_text=now.strftime("%b %d ") + clock)
        result["ok"].append(rid)
        odd = sorted({v.get("label") or "(blank)" for c in CATEGORIES for v in data[c].values()
                      if v["status"] == "unknown"})
        fresh_odd = [t for t in odd if t not in rstate.get("odd_statuses", [])]
        if fresh_odd:                                # say it once, not on every check
            log.warning("[%s] status wording not recognized (treated as unknown): %s", name, ", ".join(fresh_odd[:8]))
        rstate["odd_statuses"] = odd
        changes, new_rows, is_baseline = apply_fetch(rstate, data, now)
        rows.extend((now.strftime("%Y-%m-%d %H:%M:%S"), name, cat, n, old, new, label)
                    for cat, n, old, new, label in new_rows)
        items = rstate["items"]
        counts = ", ".join("%d %s (%d open)" % (len(items[c]), c, count_open(items[c])) for c in CATEGORIES)
        if is_baseline:
            log.info("[%s] baseline saved: %s. Alerts start with the next change.", name, counts)
            continue
        moved = day.setdefault(rid, {})
        for c in changes:
            log.info("[%s] %s %s: %s -> %s", name, c["kind"], c["name"], c["old"],
                     status_phrase(c["new"], c["label"]).lower())
            record = moved.setdefault(c["category"], {}).setdefault(c["key"], {})
            if c["new"] == "open":
                record.setdefault("opened", clock)
                record.pop("closed", None)
            elif c["old"] == "open":
                record["closed"] = clock
        result["changes"] += len(changes)
        worthy = [c for c in changes if alert_worthy(c, cfg, now)]
        if worthy:
            alerts[rid] = worthy
            result["alerts"] += len(worthy)
        if not changes:
            log.info("[%s] no changes. %s", name, counts)
    today = now.strftime("%Y-%m-%d")
    day = state["days"].setdefault(today, {})
    if result["ok"]:
        day["checks"] = day.get("checks", 0) + 1
    flush_csv(paths, state, rows)
    prune_days(state, now)
    if alerts or notices:
        subject, text, html = build_alert_email(alerts, notices, now, previous)
        if email_ready(cfg):
            queue_email(state, subject, text, html, now)
        else:
            log.info("Email is not set up (run --setup; on GitHub, add the SKI_EMAIL secrets), "
                     "so this alert is shown here only:\n%s", text.rstrip())
    if summary_due(cfg, state, now):
        state["last_summary"] = today
        if email_ready(cfg):
            queue_email(state, *build_summary_email(cfg, state, now), now)
    save_state(paths.state, state)                  # save before sending so nothing is lost if email hangs
    if flush_outbox(cfg, state, now):
        # Somewhere unattended, nobody reads the log. Say so through the exit code, but not on every check.
        hour_ago = (now - timedelta(minutes=AUTH_RETRY_MINUTES)).isoformat(timespec="seconds")
        if state.get("email_alarm", "") <= hour_ago:
            state["email_alarm"] = now.isoformat(timespec="seconds")
            result["email_trouble"] = True
    elif not state["outbox"]:
        state.pop("email_alarm", None)
    save_state(paths.state, state)
    return result


# ─── Commands ─────────────────────────────────────────────────────────────────

def show_status(cfg, show_all=False):
    """Print live status for each resort. Touches no files and sends nothing."""
    failures = 0
    for rid in cfg["resorts"]:
        name = RESORTS[rid]["name"]
        started = time.time()
        try:
            data = fetch_resort(rid, cfg)
        except Exception as exc:
            failures += 1
            print("\n%-9s FAILED: %s" % (name, exc if isinstance(exc, FetchError) else "%s: %s" % (type(exc).__name__, exc)))
            continue
        took = time.time() - started
        print("\n%-9s %s   (%.1fs)" % (name, " | ".join(
            "%d %s, %d open" % (len(data[c]), c, count_open(data[c])) for c in CATEGORIES), took))
        for cat in CATEGORIES:
            if cat == "trails" and not show_all:
                continue
            for status in STATUSES:
                names = sorted(("%s [%s]" % (v["name"], v["label"]) if v.get("label") else v["name"])
                               for v in data[cat].values() if v["status"] == status)
                if names:
                    print("  %-6s %-8s %s" % (cat, STATUS_TEXT[status], ", ".join(names)))
    if not show_all:
        print("\n(add --all to list every trail)")
    return 1 if failures else 0


def sample_alert(now):
    alerts = {
        "snowbird": [
            {"category": "lifts", "key": "x1", "name": "Mineral Basin", "old": "closed", "new": "open", "label": "", "kind": "lift"},
            {"category": "gates", "key": "x2", "name": "Road to Provo", "old": "closed", "new": "open", "label": "", "kind": "gate"},
            {"category": "lifts", "key": "x3", "name": "Gadzoom", "old": "open", "new": "hold", "label": "", "kind": "lift"},
        ],
        "alta": [
            {"category": "gates", "key": "x4", "name": "Ballroom", "old": "closed", "new": "open", "label": "", "kind": "area"},
        ],
    }
    subject, text, html = build_alert_email(alerts, [], now)
    return "[TEST] " + subject, "This is a test from Utah Ski Monitor. These changes are made up.\n\n" + text, html


def ask(question, default=""):
    answer = input("  %s%s: " % (question, " [%s]" % default if default else "")).strip()
    return answer or default


def run_setup(paths):
    print("\nUtah Ski Monitor %s setup\n%s" % (VERSION, "-" * 40))
    print("Press Enter to keep the value in [brackets].\n")
    try:
        cfg, _ = load_config(paths.config)
    except ConfigError as exc:
        print("  (existing config ignored: %s)" % exc)
        cfg = copy.deepcopy(DEFAULT_CONFIG)
    saved = {}
    if paths.config.exists():
        try:
            with open(paths.config, encoding="utf-8-sig") as fh:
                saved = json.load(fh)
        except (ValueError, OSError):
            saved = {}
    saved = saved if isinstance(saved, dict) else {}
    picked = ask("Resorts, comma separated (%s)" % ", ".join(RESORTS), ", ".join(cfg["resorts"]))
    resorts = [r.strip().lower() for r in picked.split(",") if r.strip().lower() in RESORTS]
    saved["resorts"] = resorts or cfg["resorts"]
    trails = ask("Alert on individual trails too? Lifts and gates are always included (y/n)",
                 "y" if "trails" in cfg["categories"] else "n").lower().startswith("y")
    saved["categories"] = ["lifts", "gates"] + (["trails"] if trails else [])
    try:
        saved["interval_minutes"] = max(1, int(float(ask("Minutes between checks", "%g" % cfg["interval_minutes"]))))
    except ValueError:
        saved["interval_minutes"] = 5
    em = dict(cfg["email"])
    print("\nEmail alerts. For Gmail you need an App Password: Google Account > Security >")
    print("2-Step Verification > App passwords. Leave the address blank to skip email.\n")
    em["username"] = ask("Your email address", em["username"])
    if em["username"]:
        em["smtp_host"] = ask("SMTP server", em["smtp_host"])
        try:
            em["smtp_port"] = int(ask("SMTP port", str(em["smtp_port"])))
        except ValueError:
            em["smtp_port"] = 587
        print("  The password is saved in %s as plain text. To keep it out of the file," % paths.config.name)
        print("  leave it blank here and set the UTAH_SKI_SMTP_PASSWORD environment variable instead.")
        typed = getpass.getpass("  App password (typing is hidden%s): " % (", Enter keeps the saved one" if em["password"] else ""))
        candidate = typed.strip() or em["password"]
        while "gmail" in em["smtp_host"].lower() and candidate and not looks_like_app_password(candidate):
            print("  That is not a Gmail app password. An app password is 16 letters, which Google shows in four")
            print("  groups of four. Gmail will not accept your normal password here.")
            print("  Create one at myaccount.google.com/apppasswords (2-Step Verification must be on).")
            candidate = getpass.getpass("  App password (typing is hidden, Enter to leave email off for now): ").strip()
        em["password"] = candidate
        em["from_addr"] = em["username"]
        to = ask("Send alerts to (comma separated)", ", ".join(em["to_addrs"]) or em["username"])
        em["to_addrs"] = [a.strip() for a in to.split(",") if a.strip()]
    saved["email"] = em
    for key in ("alert_on", "active_hours", "closed_alert_window", "daily_summary_time", "failure_alert_after"):
        saved.setdefault(key, DEFAULT_CONFIG[key])
    with open(paths.config, "w", encoding="utf-8") as fh:
        json.dump(saved, fh, indent=2)
    print("\nSaved %s" % paths.config)
    clear_email_pause(paths)
    cfg, _ = load_config(paths.config)
    if em["username"] and not email_ready(cfg):
        print("  Email is off until an app password is saved. Run --setup again when you have one.")
    if email_ready(cfg) and ask("Send a test email now? (y/n)", "y").lower().startswith("y"):
        ok = send_email(cfg, *sample_alert(local_now()))
        print("  Test email sent. Check your inbox." if ok else "  The test email did not go out; see the message above.")
    print("\nNext: python \"%s\" --status   then run it with no options to start monitoring.\n" % Path(sys.argv[0]).name)
    return cfg


def run_forever(paths, cfg, shown_warnings=()):
    log.info("Utah Ski Monitor %s running: %s every %g min. Press Ctrl+C to stop.", VERSION,
             ", ".join(RESORTS[r]["name"] for r in cfg["resorts"]), cfg["interval_minutes"])
    if not email_ready(cfg):
        log.info("Email is not set up yet, so changes are only logged here. Run --setup to add it.")
    sleeping_note = False
    shown_warnings = list(shown_warnings)
    while True:
        started = time.time()
        try:
            cfg, warnings = load_config(paths.config)       # pick up edits without a restart
            if warnings != shown_warnings:                  # only mention a config problem once
                for w in warnings:
                    log.warning("Config: %s", w)
                shown_warnings = warnings
        except ConfigError as exc:
            log.error("Config problem (%s). Still using the previous settings.", exc)
        now = local_now()
        if in_window(cfg.get("active_hours"), now):
            sleeping_note = False
            try:
                run_check(cfg, paths, now, live_clock=local_now)
            except Exception:
                log.exception("This check hit an unexpected error; trying again next time.")
            wait = cfg["interval_minutes"] * 60 - (time.time() - started)
        else:
            if not sleeping_note:
                log.info("Outside active hours (%s to %s). Waiting.", *cfg["active_hours"])
                sleeping_note = True
            wait = 60
        deadline = time.time() + max(wait, 5)
        while time.time() < deadline:
            time.sleep(min(5, max(deadline - time.time(), 0.1)))


def setup_logging(paths, verbose=False):
    log.setLevel(logging.DEBUG)
    log.handlers[:] = []
    try:
        sys.stdout.reconfigure(errors="replace")            # odd characters must not crash a Windows console
    except Exception:
        pass
    console = logging.StreamHandler(sys.stdout)
    console.setLevel(logging.DEBUG if verbose else logging.INFO)
    console.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S"))
    log.addHandler(console)
    try:
        to_file = RotatingFileHandler(paths.log, maxBytes=1_000_000, backupCount=3, encoding="utf-8")
        to_file.setLevel(logging.DEBUG)
        to_file.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        log.addHandler(to_file)
    except OSError as exc:
        log.warning("Could not open the log file (%s); logging to the screen only.", exc)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Utah Ski Monitor %s: lift, trail and gate alerts for "
                                                 "Solitude, Snowbird, Alta and Brighton." % VERSION)
    parser.add_argument("--status", action="store_true", help="show live status now and exit")
    parser.add_argument("--all", action="store_true", help="with --status, list every trail")
    parser.add_argument("--once", action="store_true", help="run one check and exit")
    parser.add_argument("--setup", action="store_true", help="choose resorts and email settings")
    parser.add_argument("--test-email", action="store_true", help="send a sample alert email and exit")
    parser.add_argument("--summary-now", action="store_true", help="send today's summary email and exit")
    parser.add_argument("--data-dir", default=os.environ.get("UTAH_SKI_DATA_DIR") or str(Path(__file__).resolve().parent),
                        help="folder for the config, state, CSV and log files (default: next to this script)")
    parser.add_argument("--verbose", action="store_true", help="more detail on screen")
    parser.add_argument("--now", help=argparse.SUPPRESS)       # testing aid: pretend it is this time
    args = parser.parse_args(argv)

    folder = Path(args.data_dir)
    folder.mkdir(parents=True, exist_ok=True)
    paths = Paths(folder)
    setup_logging(paths, args.verbose)
    now = datetime.fromisoformat(args.now) if args.now else local_now()

    if args.setup:
        run_setup(paths)
        return 0
    try:
        cfg, warnings = load_config(paths.config)
    except ConfigError as exc:
        log.error("Config problem: %s", exc)
        return 2
    for w in warnings:
        log.warning("Config: %s", w)
    if os.environ.get("GITHUB_ACTIONS") == "true" and cfg["email"].get("password"):
        log.error("STOP: %s in this repository contains an email password, and anyone can read a public repository. "
                  "Delete the file here, or remove its \"password\" line. Older versions of the file stay visible in "
                  "the repository's history, so treat the password as exposed: in the Google account delete that app "
                  "password, create a new one, and save the new one only as the SKI_EMAIL_APP_PASSWORD secret.",
                  paths.config.name)
        return 2

    if args.status:
        return show_status(cfg, args.all)
    if args.test_email:
        if not email_ready(cfg):
            log.error("Email is not set up yet. Run --setup first (on GitHub: add the three SKI_EMAIL secrets).")
            return 2
        if send_email(cfg, *sample_alert(now)):
            clear_email_pause(paths)
            return 0
        return 1
    if args.summary_now:
        state = load_state(paths.state)
        subject, text, html = build_summary_email(cfg, state, now)
        if email_ready(cfg):
            return 0 if send_email(cfg, subject, text, html) else 1
        print(subject + "\n\n" + text)
        return 0
    if args.once:
        result = run_check(cfg, paths, now, live_clock=None if args.now else local_now)
        if result["email_trouble"]:
            return 4                                 # an alert email is stuck
        return 0 if result["ok"] else 3              # 3 = no resort answered this time
    try:
        run_forever(paths, cfg, warnings)
    except KeyboardInterrupt:
        log.info("Stopped.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
