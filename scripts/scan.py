#!/usr/bin/env python3
"""
Grant Radar scanner
-------------------
Reads   data/sources.csv   (the funder list; edit it in Excel or Google Sheets)
        data/curated.json  (hand-checked opportunities with full "how to apply" steps)
        data/items.json    (history of notices found by earlier scans)
Visits  each funder's "Watch URL" (a web page or an RSS feed)
Finds   links that look like funding notices (calls, grants, fellowships, RFPs, EOIs ...)
Opens   new notices to pull a summary, a deadline and "how to apply" text
Writes  data/radar-data.js  (loaded by index.html)
        data/items.json     (updated history)
        data/new-items.md   (only when something new appeared; used for alerts)

Run locally:   python scripts/scan.py            (full scan)
               python scripts/scan.py --offline  (no internet; just rebuild radar-data.js)
               python scripts/scan.py --only "APN"   (scan sources whose name contains APN)
"""
import argparse, csv, datetime as dt, hashlib, json, os, re, sys, time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin, urlparse, urldefrag

import requests
from bs4 import BeautifulSoup

try:
    import feedparser
except ImportError:  # RSS support is optional
    feedparser = None

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
UA = "Mozilla/5.0 (compatible; GrantRadarBD/1.0; funding-opportunity tracker)"
TIMEOUT = 25
WORKERS = 8
MAX_LINKS_PER_SOURCE = 30
MAX_DETAIL_FETCH = 6          # new notices opened per source per run
KEEP_DAYS_NO_DEADLINE = 180   # forget undated notices after this many days
KEEP_DAYS_AFTER_DEADLINE = 30
NEW_DAYS = 7

TODAY = dt.date.today()

# ---------------------------------------------------------------- patterns
OPP = re.compile(
    r"call for (proposals?|applications?|concept notes?|nominations?|expressions? of interest)|"
    r"request for (proposals?|applications?|quotations?)|\bRFP\b|\bRFA\b|\bEOI\b|expression of interest|"
    r"\bgrants?\b|funding (opportunit|call|window|round)|fellowships?|scholarships?|\bawards?\b|\bprize\b|"
    r"challenge|accelerator|incubat|seed fund|apply now|applications? (are )?(now )?open|now accepting|"
    r"deadline|tender|consultan|terms of reference|\bToR\b|research proposal|innovation fund|"
    r"অনুদান|গবেষণা|প্রস্তাব|আবেদন|ফেলোশিপ|বৃত্তি|বিজ্ঞপ্তি",
    re.I)
STRONG = re.compile(
    r"\b20(2[6-9]|3[0-1])\b|call for|request for|\bRFP\b|\bEOI\b|expression of interest|deadline|"
    r"now open|applications? (are )?open|now accepting|apply by|closing|announc|launch|round \d|cycle|"
    r"invites?|inviting|opportunit|প্রস্তাব আহ্বান|আবেদন আহ্বান|২০২৬|২০২৭",
    re.I)
NAV = re.compile(
    r"^(home|about( us)?|contact( us)?|news|grants?|funding|apply( now)?|log ?in|sign ?in|register|donate|"
    r"careers?|jobs?|read more|learn more|more|faq|privacy( policy)?|terms|search|menu|subscribe|"
    r"our grants|grant ?making|funding opportunities|opportunities|awards?|fellowships?)$", re.I)
SKIP_EXT = re.compile(r"\.(jpg|jpeg|png|gif|svg|webp|mp4|mp3|zip)$", re.I)

TYPES = [
    ("Startup / innovation", r"start-?ups?|accelerat|incubat|venture|seed fund|entrepreneur|innovation (fund|challenge)|pitch"),
    ("Fellowship / scholarship", r"fellowship|scholarship|ph\.?d|postdoc|ফেলোশিপ|বৃত্তি"),
    ("Consultancy / RFP / EOI", r"\bRFP\b|\bEOI\b|expression of interest|request for (proposal|quotation)|tender|consultan|terms of reference|\bToR\b|procurement|দরপত্র"),
    ("Award / prize", r"\baward|\bprize|competition|contest"),
    ("Research grant", r"research|study|scientif|গবেষণা"),
    ("Grant / call for proposals", r"grant|call for|fund|অনুদান|প্রস্তাব"),
]
THEMES = {
    "Water & WASH": r"water|wash\b|sanitation|hygiene|river|flood|drought|groundwater|irrigation|haor|wetland|delta",
    "Climate": r"climate|adaptation|resilien|mitigation|carbon|emission|disaster|heat",
    "Biodiversity": r"biodiversity|conservation|species|wildlife|forest|mangrove|bird|marine|ocean|ecosystem|nature",
    "Agriculture & food": r"agricult|food|farm|crop|fisher|livestock|krishi|কৃষি",
    "Energy": r"energy|solar|renewable|electric|clean cooking",
    "Health": r"health|disease|nutrition",
    "Urban & waste": r"urban|city|cities|municipal|housing|waste|plastic",
}
RELEVANT_PLACE = re.compile(r"bangladesh|south asia|\basia\b|asia-pacific|developing countr|global south|worldwide|"
                            r"global|international|lmic|low- and middle|all countries|least developed", re.I)

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
MON = r"(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
DATE_RES = [
    (re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?[\s\-]+" + MON + r"[,\s\-]+(20\d\d)\b", re.I), "dmy_name"),
    (re.compile(r"\b" + MON + r"\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d\d)\b", re.I), "mdy_name"),
    (re.compile(r"\b(20\d\d)-(\d{1,2})-(\d{1,2})\b"), "iso"),
    (re.compile(r"\b(\d{1,2})[/.](\d{1,2})[/.](20\d\d)\b"), "dmy_num"),   # Bangladesh/UK order
]
DEADLINE_CUE = re.compile(r"deadline|closing date|closes|close on|due date|due by|last date|apply by|apply before|"
                          r"submission (deadline|date)|submit(ted)? (by|before|no later)|no later than|until|"
                          r"শেষ তারিখ|সর্বশেষ তারিখ", re.I)
APPLY_HEAD = re.compile(r"how to apply|application (process|procedure|guidelines?|instructions)|how to submit|"
                        r"submission (process|guidelines?|procedure)|to apply|apply online|eligibility and application|"
                        r"আবেদনের নিয়ম|আবেদন পদ্ধতি", re.I)


def clean(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


def item_id(url):
    return hashlib.sha1(url.encode("utf-8")).hexdigest()[:12]


def classify_type(text):
    for name, pat in TYPES:
        if re.search(pat, text, re.I):
            return name
    return "Grant / call for proposals"


def classify_themes(text):
    return [t for t, pat in THEMES.items() if re.search(pat, text, re.I)]


def to_date(kind, m):
    try:
        if kind == "dmy_name":
            d, mon, y = int(m.group(1)), MONTHS[m.group(2)[:3].lower()], int(m.group(3))
        elif kind == "mdy_name":
            mon, d, y = MONTHS[m.group(1)[:3].lower()], int(m.group(2)), int(m.group(3))
        elif kind == "iso":
            y, mon, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        else:
            d, mon, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return dt.date(y, mon, d)
    except (ValueError, KeyError):
        return None


def find_dates(text):
    out = []
    for rx, kind in DATE_RES:
        for m in rx.finditer(text):
            d = to_date(kind, m)
            if d:
                out.append((m.start(), d))
    return sorted(out)


def find_deadline(text):
    """Return the first plausible date that follows a deadline cue."""
    text = clean(text)
    best = None
    for cue in DEADLINE_CUE.finditer(text):
        window = text[cue.start(): cue.start() + 180]
        for _, d in find_dates(window):
            if TODAY - dt.timedelta(days=400) <= d <= TODAY + dt.timedelta(days=730):
                best = d
                break
        if best:
            break
    if not best and re.search(r"\bapply|application|submi|আবেদন", text, re.I):
        # no explicit cue: accept a single upcoming date on an application page
        future = sorted({d for _, d in find_dates(text) if TODAY <= d <= TODAY + dt.timedelta(days=400)})
        if len(future) == 1:
            best = future[0]
    return best.isoformat() if best else None


# ---------------------------------------------------------------- fetching
session = requests.Session()
session.headers.update({"User-Agent": UA, "Accept-Language": "en,bn;q=0.8"})


def fetch(url):
    r = session.get(url, timeout=TIMEOUT, allow_redirects=True)
    r.raise_for_status()
    ctype = r.headers.get("content-type", "")
    if "pdf" in ctype or url.lower().endswith(".pdf"):
        return r, None
    if "charset" not in ctype.lower():
        r.encoding = r.apparent_encoding or "utf-8"   # avoid garbled Bangla on pages without a charset
    return r, r.text


def looks_like_feed(url, text):
    head = (text or "")[:600].lower()
    return url.endswith(("/feed", "/feed/", ".rss", ".xml", "/rss")) or "<rss" in head or "<feed" in head


def links_from_html(base_url, html):
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    seen, out = set(), []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.startswith(("mailto:", "tel:", "javascript:", "#")):
            continue
        url = urldefrag(urljoin(base_url, href))[0]
        if SKIP_EXT.search(url) or url in seen:
            continue
        text = clean(a.get_text(" ")) or clean(a.get("title", ""))
        # use the surrounding block for context (dates often sit next to the link)
        parent = a.find_parent(["li", "tr", "article", "div", "p"])
        context = clean(parent.get_text(" "))[:400] if parent else text
        if len(text) < 12 or NAV.match(text):
            continue
        if not OPP.search(text + " " + url):
            continue
        if not STRONG.search(text + " " + context):
            continue
        seen.add(url)
        out.append({"title": text[:220], "url": url, "context": context})
    return out[:MAX_LINKS_PER_SOURCE]


def links_from_feed(text):
    if not feedparser:
        return []
    feed = feedparser.parse(text)
    out = []
    for e in feed.entries[:60]:
        title = clean(e.get("title", ""))
        summary = clean(BeautifulSoup(e.get("summary", ""), "html.parser").get_text(" "))
        out.append({"title": title[:220], "url": e.get("link", ""), "context": summary[:600],
                    "published": e.get("published", "")})
    return out


def detail(url):
    """Open a notice page: summary, deadline, how-to-apply text."""
    info = {"summary": "", "deadline": None, "howToApply": "", "pdf": False}
    try:
        r, html = fetch(url)
    except Exception as ex:  # noqa
        info["error"] = str(ex)[:120]
        return info
    if html is None:
        info["pdf"] = True
        return info
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "nav", "footer", "header"]):
        tag.decompose()
    meta = soup.find("meta", attrs={"name": "description"}) or soup.find("meta", attrs={"property": "og:description"})
    if meta and meta.get("content"):
        info["summary"] = clean(meta["content"])[:500]
    if not info["summary"]:
        for p in soup.find_all("p"):
            t = clean(p.get_text(" "))
            if len(t) > 90:
                info["summary"] = t[:500]
                break
    body = clean(soup.get_text(" "))
    info["deadline"] = find_deadline(body)
    # how to apply: the text under an "How to apply"-style heading
    for h in soup.find_all(["h1", "h2", "h3", "h4", "h5", "strong", "b"]):
        if APPLY_HEAD.search(h.get_text(" ")):
            parts = []
            for sib in h.find_all_next():
                if sib.name in ("h1", "h2", "h3", "h4") and sib is not h:
                    break
                if sib.name in ("p", "li"):
                    t = clean(sib.get_text(" "))
                    if t and t not in parts:
                        parts.append(t)
                if sum(len(x) for x in parts) > 900:
                    break
            if parts:
                info["howToApply"] = " • ".join(parts)[:1000]
                break
    if not info["howToApply"]:
        sents = re.split(r"(?<=[.!?])\s+", body)
        hits = [s for s in sents if re.search(r"\bapply\b|application|submi|আবেদন", s, re.I)
                and re.search(r"online|portal|email|e-mail|submit|form|via|through", s, re.I)]
        info["howToApply"] = " ".join(hits[:3])[:700]
    return info


# ---------------------------------------------------------------- per source
def scan_source(src, history):
    name, url = src["Organization"], (src.get("Watch URL") or src.get("Website") or "").strip()
    log = {"source": name, "url": url, "status": "ok", "found": 0, "new": 0, "message": ""}
    t0 = time.time()
    found = []
    if not url:
        log.update(status="skipped", message="No watch URL")
        return found, log
    try:
        r, text = fetch(url)
        if text is None:
            log.update(status="skipped", message="Watch URL is a PDF")
            return found, log
        cands = links_from_feed(text) if looks_like_feed(r.url, text) else links_from_html(r.url, text)
    except requests.HTTPError as ex:
        log.update(status="error", message=f"HTTP {ex.response.status_code}")
        return found, log
    except Exception as ex:  # noqa
        log.update(status="error", message=type(ex).__name__ + ": " + str(ex)[:100])
        return found, log

    aggregator = src.get("Category") == "Opportunity portal"
    opened = 0
    for c in cands:
        if not c.get("url"):
            continue
        blob = c["title"] + " " + c.get("context", "")
        if aggregator:
            # portals list everything; keep environment/climate items open to Bangladesh/Asia/global
            if not classify_themes(blob) or not RELEVANT_PLACE.search(blob):
                continue
        iid = item_id(c["url"])
        prev = history.get(iid)
        item = prev.copy() if prev else {
            "id": iid, "title": c["title"], "url": c["url"], "source": name,
            "firstSeen": TODAY.isoformat(), "summary": "", "deadline": None, "howToApply": "",
        }
        item["lastSeen"] = TODAY.isoformat()
        if not item.get("deadline"):
            item["deadline"] = find_deadline(blob)
        if not prev and opened < MAX_DETAIL_FETCH:
            d = detail(c["url"])
            opened += 1
            item["summary"] = d["summary"] or clean(c.get("context", ""))[:400]
            item["deadline"] = item["deadline"] or d["deadline"]
            item["howToApply"] = d["howToApply"]
            item["isPdf"] = d["pdf"]
        elif not item.get("summary"):
            item["summary"] = clean(c.get("context", ""))[:400]
        text_all = " ".join([item["title"], item.get("summary", "")])
        item["type"] = classify_type(text_all)
        item["themes"] = classify_themes(text_all)
        item["category"] = src.get("Category", "")
        if not prev:
            log["new"] += 1
        found.append(item)
    log["found"] = len(found)
    log["ms"] = int((time.time() - t0) * 1000)
    if not found and log["status"] == "ok":
        log["message"] = "Page read, no notices matched (try a more specific Watch URL)"
    return found, log


# ---------------------------------------------------------------- main
def read_sources():
    path = os.path.join(DATA, "sources.csv")
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [{k.strip(): (v or "").strip() for k, v in row.items() if k} for row in csv.DictReader(f)]


def load_json(name, default):
    p = os.path.join(DATA, name)
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    return default


def prune(items):
    keep = []
    for it in items:
        dl = it.get("deadline")
        last = dt.date.fromisoformat(it.get("lastSeen") or it["firstSeen"])
        if dl:
            if dt.date.fromisoformat(dl) < TODAY - dt.timedelta(days=KEEP_DAYS_AFTER_DEADLINE):
                continue
        elif last < TODAY - dt.timedelta(days=KEEP_DAYS_NO_DEADLINE):
            continue
        keep.append(it)
    return keep


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--offline", action="store_true", help="skip the internet; rebuild radar-data.js only")
    ap.add_argument("--only", help="scan only sources whose name contains this text")
    args = ap.parse_args()

    sources = read_sources()
    curated = load_json("curated.json", [])
    hist_list = load_json("items.json", None)
    history = {it["id"]: it for it in (hist_list or [])}
    scan_log = load_json("scan-log.json", [])
    first_run = not scan_log   # no alert on the very first scan (everything would look new)
    new_md = os.path.join(DATA, "new-items.md")
    if os.path.exists(new_md):
        os.remove(new_md)

    if not args.offline:
        targets = [s for s in sources if not args.only or args.only.lower() in s["Organization"].lower()]
        results, logs = {}, []
        with ThreadPoolExecutor(max_workers=WORKERS) as pool:
            futs = {pool.submit(scan_source, s, history): s for s in targets}
            for fut in as_completed(futs):
                found, log = fut.result()
                logs.append(log)
                for it in found:
                    prev = results.get(it["id"])
                    # the same notice seen on a funder's own site and on a portal: keep the funder's copy
                    if prev and prev.get("category") != "Opportunity portal" and it.get("category") == "Opportunity portal":
                        continue
                    results[it["id"]] = it
                print(f"[{log['status']:7}] {log['source'][:45]:45} found={log['found']:3} new={log['new']:3} {log['message']}")
        new_items = [it for iid, it in results.items() if iid not in history]
        history.update(results)
        scanned = {l["source"] for l in logs}
        scan_log = [l for l in scan_log if l["source"] not in scanned] + logs
        if new_items and not first_run:
            lines = [f"Grant Radar found **{len(new_items)} new notice(s)** on {TODAY.isoformat()}:\n"]
            for it in sorted(new_items, key=lambda x: x["source"]):
                dl = f" — deadline {it['deadline']}" if it.get("deadline") else ""
                lines.append(f"- **{it['source']}**: [{it['title']}]({it['url']}){dl}")
            with open(new_md, "w", encoding="utf-8") as f:
                f.write("\n".join(lines) + "\n")

    items = prune(list(history.values()))
    items.sort(key=lambda x: x["firstSeen"], reverse=True)
    with open(os.path.join(DATA, "items.json"), "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=1)
    with open(os.path.join(DATA, "scan-log.json"), "w", encoding="utf-8") as f:
        json.dump(scan_log, f, ensure_ascii=False, indent=1)

    payload = {
        "generated": dt.datetime.now(dt.timezone.utc).isoformat(timespec="minutes"),
        "scanned": not args.offline or bool(scan_log),
        "newDays": NEW_DAYS,
        "sources": sources,
        "curated": curated,
        "items": items,
        "scanLog": scan_log,
    }
    with open(os.path.join(DATA, "radar-data.js"), "w", encoding="utf-8") as f:
        f.write("/* Generated by scripts/scan.py — do not edit by hand */\nwindow.RADAR = ")
        json.dump(payload, f, ensure_ascii=False)
        f.write(";\n")
    print(f"\n{len(sources)} sources · {len(curated)} curated · {len(items)} scanned notices -> data/radar-data.js")


if __name__ == "__main__":
    sys.exit(main())
