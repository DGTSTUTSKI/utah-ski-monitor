#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
utah_ski_probe_1.1.py -- can plain Python read each resort's data from where
this runs (your own computer, or GitHub)?

    python utah_ski_probe_1.1.py

Needs Python 3.9+ and nothing else. It only reads six public pages; nothing is
saved and nothing is sent. If any line says FAIL, paste the whole output back.

1.1: wording only. The closing line no longer names a monitor version.
"""

import gzip
import json
import platform
import re
import sys
import time
import urllib.error
import urllib.request

BROWSER = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip",
}
SNOWBIRD = {"Origin": "https://www.snowbird.com", "Referer": "https://www.snowbird.com/"}


def tally(items, is_open):
    items = [i for i in items if isinstance(i, dict)]
    return "%d (%d open)" % (len(items), sum(1 for i in items if is_open(i)))


def read_solitude(text):
    data = json.loads(text)
    if isinstance(data.get("Resorts"), list):
        data = next(r for r in data["Resorts"] if r.get("Name") == "Solitude")
    areas = data["MountainAreas"]
    is_open = lambda i: str(i.get("StatusEnglish", "")).lower().startswith("open")
    lifts = [x for a in areas for x in a.get("Lifts") or []]
    trails = [x for a in areas if a.get("Name") != "Nordic" for x in a.get("Trails") or []]
    zones = [x for a in areas if a.get("Name") == "Terrain Areas" for x in a.get("Activities") or []]
    return "%s: lifts %s, trails %s, terrain areas %s" % (data.get("Name"), tally(lifts, is_open),
                                                          tally(trails, is_open), tally(zones, is_open))


def read_snowbird(text):
    items = json.loads(text)
    if not isinstance(items, list):
        raise ValueError("expected a list, got %s" % type(items).__name__)
    statuses = sorted({str(i.get("status")) for i in items if isinstance(i, dict)})
    return "%s, statuses seen: %s" % (tally(items, lambda i: i.get("status") == "open"), ", ".join(statuses))


def read_alta(text):
    at = text.find("window.Alta")
    if at == -1:
        raise ValueError("window.Alta is not in the page")
    start = text.index("{", at)
    data, _ = json.JSONDecoder().raw_decode(text, start)
    status = data["liftStatus"]
    runs = {r["id"]: r for lift in status["lifts"] for r in lift.get("runs") or []}
    return "lifts %s, runs %s, gates %s, terrain areas %s" % (
        tally(status["lifts"], lambda i: i.get("open")), tally(list(runs.values()), lambda i: i.get("open")),
        tally(status.get("accessGates") or [], lambda i: i.get("open")),
        tally(status.get("terrainAreas") or [], lambda i: i.get("status") == "open"))


def read_brighton(text):
    areas = json.loads(text)["facilities"]["areas"]["area"]
    is_open = lambda i: i.get("statusIcon") == "open"
    lifts = [x for a in areas for x in ((a.get("lifts") or {}).get("lift") or [])]
    trails = [x for a in areas for x in ((a.get("trails") or {}).get("trail") or [])]
    return "lifts %s, trails %s" % (tally(lifts, is_open), tally(trails, is_open))


SOURCES = [
    ("Solitude", "https://mtnpowder.com/feed?resortId=65", {}, read_solitude),
    ("Snowbird lifts", "https://api.snowbird.com/api/v1/dor/drupal/lifts", SNOWBIRD, read_snowbird),
    ("Snowbird trails", "https://api.snowbird.com/api/v1/dor/drupal/trails", SNOWBIRD, read_snowbird),
    ("Snowbird gates", "https://api.snowbird.com/api/v1/dor/drupal/terrains", SNOWBIRD, read_snowbird),
    ("Alta", "https://www.alta.com/lift-terrain-status", {"Accept": "text/html,*/*;q=0.8"}, read_alta),
    ("Brighton", "https://www.brightonresort.com/api/reportpal?resortName=br&useReportPal=true",
     {"Referer": "https://www.brightonresort.com/conditions"}, read_brighton),
]


def fetch(url, headers):
    """Return (http_status, text, response_headers). Never raises for HTTP errors."""
    req = urllib.request.Request(url, headers=headers)
    try:
        resp = urllib.request.urlopen(req, timeout=30)
    except urllib.error.HTTPError as exc:
        resp = exc
    with resp:
        raw = resp.read()
        if (resp.headers.get("Content-Encoding") or "").lower() == "gzip":
            raw = gzip.decompress(raw)
        return resp.getcode(), raw.decode("utf-8", errors="replace"), resp.headers


def attempt(url, headers, reader):
    started = time.time()
    try:
        code, text, reply = fetch(url, headers)
    except Exception as exc:
        return False, "no answer (%s: %s)" % (type(exc).__name__, exc)
    took = "%.1fs, %d bytes" % (time.time() - started, len(text))
    if code != 200:
        clue = ", ".join("%s=%s" % (h, reply.get(h)) for h in ("Server", "cf-mitigated", "Content-Type") if reply.get(h))
        return False, "HTTP %s (%s; %s) body starts: %r" % (code, took, clue, re.sub(r"\s+", " ", text[:120]))
    try:
        return True, "%s  [%s]" % (reader(text), took)
    except Exception as exc:
        return False, "answered but unreadable (%s: %s) body starts: %r" % (
            type(exc).__name__, exc, re.sub(r"\s+", " ", text[:120]))


def main(sources=SOURCES):
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    print("Utah ski probe | Python %s on %s | %s" % (platform.python_version(), platform.system(),
                                                    time.strftime("%Y-%m-%d %H:%M")))
    print("-" * 78)
    failed = 0
    for name, url, extra, reader in sources:
        ok, detail = attempt(url, dict(BROWSER, **extra), reader)
        print("%-4s %-16s %s" % ("OK" if ok else "FAIL", name, detail))
        if not ok:
            failed += 1
            ok2, detail2 = attempt(url, {"Accept": "*/*"}, reader)        # does it matter how we introduce ourselves?
            print("     %-16s retry with bare headers: %s %s" % ("", "OK" if ok2 else "FAIL", detail2))
    print("-" * 78)
    if failed:
        print("%d of %d sources failed. Paste this whole output back so the monitor can be adjusted." % (failed, len(sources)))
    else:
        print("All %d sources answered. The monitor should work from here as is." % len(sources))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
