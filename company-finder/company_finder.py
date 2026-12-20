"""
Company website + LinkedIn + Founder/Director finder (config-driven, GitHub Actions ready).

For each company:
1. Find the official website.
2. Find the company LinkedIn page (Website = GREEN cell, Search = YELLOW cell).
3. Extract all Directors/Founders via CIN & public records, then find their LinkedIn profiles.

It never opens linkedin.com directly and never logs in to any account.

Setup:
    pip install -r requirements.txt

Run:
    python company_finder.py
    python company_finder.py --config config.json
    python company_finder.py --input companies.xlsx --limit 5

All settings (input file, output file, batch size per run, delays, resume behavior,
and output column visibility) are controlled solely via config.json.
"""
import argparse
import html
import json
import os
import random
import re
import time
from datetime import datetime, timezone
from urllib.parse import unquote, urljoin, urlparse

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

DEFAULT_CONFIG_PATH = "config.json"
SERPER_URL = "https://google.serper.dev/search"
RANK = {"High": 3, "Medium": 2, "Low": 1}
QUERY_PAUSE = 0.25
UA = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}

# Sites that list companies but are NOT the company's own website
BLOCKED = {
    "zaubacorp.com", "tofler.in", "instafinancials.com", "falconebiz.com", "thecompanycheck.com",
    "companydetails.in", "tracxn.com", "crunchbase.com", "opencorporates.com", "quickcompany.in",
    "cleartax.in", "mca.gov.in", "indiamart.com", "tradeindia.com", "exportersindia.com",
    "justdial.com", "sulekha.com", "kompass.com", "ambitionbox.com", "glassdoor.com",
    "glassdoor.co.in", "indeed.com", "naukri.com", "linkedin.com", "facebook.com", "instagram.com",
    "twitter.com", "x.com", "youtube.com", "wikipedia.org", "economictimes.indiatimes.com",
    "zoominfo.com", "dnb.com", "apollo.io", "rocketreach.co", "bing.com", "google.com",
    "pinterest.com", "quora.com", "reddit.com", "medium.com", "mapquest.com", "yellowpages.in",
    "mouthshut.com", "business-standard.com", "moneycontrol.com", "screener.in",
    "bseindia.com", "nseindia.com", "indiafilings.com", "vakilsearch.com", "legalraasta.com",
    "registrationwala.com", "startupindia.gov.in", "pitchbook.com", "owler.com", "craft.co",
    "growjo.com", "globaldatabase.com", "dnbhoovers.com", "corporatedir.com", "ebizfiling.com",
    "filesure.in", "qorpiq.com", "kohere.in", "companyseekers.com", "mycorporateinfo.com",
    "bharatseal.io", "chemicalregister.com",
}

DIRECTORY_DOMAINS = (
    "tracxn.com", "falconebiz.com", "tofler.in", "zaubacorp.com",
    "instafinancials.com", "thecompanycheck.com", "companydetails.in",
    "quickcompany.in", "allindiaitr.com", "companiesinindia.net"
)

DIR_PHRASES = (
    "authorized capital", "authorised capital", "paid up capital", "paid-up capital",
    "date of incorporation", "registrar of companies", "roc code", "company status",
    "director identification", "listing status", "company category"
)

PARKED = (
    "domain is for sale", "buy this domain", "this domain may be for sale", "domain for sale",
    "domain name is available", "hugedomains", "sedo.com", "domain parking",
    "this domain is parked", "parked free"
)

SUFFIX_RE = re.compile(
    r"\b(PRIVATE LIMITED|PVT\.? ?LTD\.?|PRIVATE LTD\.?|LIMITED|LTD\.?|LLP|OPC|INC\.?)\b", re.I
)
GENERIC = {
    "technology", "technologies", "solution", "solutions", "system", "systems", "industry",
    "industries", "enterprise", "enterprises", "engineering", "service", "services",
    "project", "projects", "control", "controls", "electro", "electric", "electrical",
    "automation", "india", "group", "global", "infra", "trading", "tech", "and", "the", "of",
    "pvt", "ltd", "private", "limited", "llp", "opc"
}
TLD_RE = re.compile(r"\.(co\.in|com|in|net|org|co|biz|info|io|ai|tech|online|ltd|app)$")

GREEN = PatternFill("solid", fgColor="C6EFCE")
YELLOW = PatternFill("solid", fgColor="FFEB9C")

WEBSITE_COLS = [
    "Website", "Website Confidence", "Website Evidence", "Website Attempt", "Website Searched"
]
LINKEDIN_COLS = [
    "LinkedIn URL", "LinkedIn Source", "LinkedIn Confidence", "LinkedIn Searched"
]
PERSON_COLS = [
    "All Directors (MCA)", "Person Name", "Person LinkedIn URL", "Person Role",
    "Person Confidence", "Person Source", "Proof", "Person Searched"
]
ALL_GENERATED_COLS = WEBSITE_COLS + LINKEDIN_COLS + PERSON_COLS

LINK_RE = re.compile(r"linkedin\.com/company/([A-Za-z0-9_\-.%]+)", re.I)
PAGE_HINT = re.compile(r"contact|about", re.I)
PERSON_RE = re.compile(r"linkedin\.com/in/([A-Za-z0-9_\-%]+)", re.I)
ROLE = r"(co-?founder|founder|managing director|whole-?time director|director|proprietor|partner|owner|ceo)"
NOT_TOP = re.compile(r"\b(sales|marketing|hr|art|technical|creative|associate|assistant)\s+director", re.I)

DIR_PATTERNS = [
    re.compile(r"(?i:directors?(?:\s+of\s+[^.:\n]{2,90}?)?\s*(?:are|is|:|-))\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3}(?:\s*(?:,|and|&)\s*[A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3})*)"),
    re.compile(r"([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3})\s*(?:\(\s*DIN\s*[:\-]?\s*\d{6,8}\s*\)|\-\s*Director|\|\s*Director)", re.I),
]

BAD_DIRECTOR_WORDS = {
    "private", "limited", "company", "director", "directors", "board", "india",
    "gujarat", "maharashtra", "appointed", "september", "october", "november",
    "december", "january", "february", "march", "april", "may", "june", "july",
    "august", "date", "status", "active", "tracxn", "falcon", "ebiz", "tofler",
    "zauba", "corp", "records", "ministry", "corporate", "affairs", "details"
}


# ---------------- config & state helpers ----------------
def load_config(path):
    if not os.path.exists(path):
        raise SystemExit(f"Config file not found: {path}")
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def load_state(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {"next_index": 0, "total_rows": 0, "last_run_utc": "", "completed": False}


def save_state(path, next_index, total_rows, completed):
    state = {
        "next_index": int(next_index),
        "total_rows": int(total_rows),
        "last_run_utc": datetime.now(timezone.utc).isoformat(),
        "completed": bool(completed),
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2)


# ---------------- name & text helpers ----------------
def clean_name(name):
    name = re.sub(r"\(.*?\)", " ", str(name or ""))
    name = SUFFIX_RE.sub(" ", name)
    name = re.sub(r"[^A-Za-z0-9 ]+", " ", name)
    return re.sub(r"\s+", " ", name).strip().lower()


def compact(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def brand_words(name):
    words = clean_name(name).split()
    return [w for w in words if w not in GENERIC] or words


def short_names(name):
    words = clean_name(name).split()
    out = []
    for k in (1, 2, 3):
        v = compact("".join(words[:k]))
        if len(v) >= 5 and v not in out:
            out.append(v)
    return out


def root_domain(url):
    host = urlparse(url if "://" in url else "https://" + url).netloc.lower().split(":")[0]
    return re.sub(r"^www\d*\.", "", host)


def is_blocked(domain):
    return any(domain == b or domain.endswith("." + b) for b in BLOCKED)


def extract_city(address, state):
    parts = [p.strip() for p in str(address or "").split(",") if p.strip()]
    if len(parts) >= 4 and str(address).strip().upper() != "NA":
        return parts[-3]
    return str(state or "").strip().title()


def extract_pincode(address):
    m = re.search(r"\b(\d{6})\b", str(address or ""))
    return m.group(1) if m else ""


def short_person_name(full_name):
    """Convert 'First Middle Last' -> 'First Last' for LinkedIn matching."""
    parts = [p for p in re.sub(r"[^A-Za-z ]+", " ", str(full_name)).split() if len(p) > 1]
    if len(parts) >= 2:
        return f"{parts[0]} {parts[-1]}"
    return " ".join(parts)


# ---------------- search engines ----------------
def search_serper(q, key):
    for attempt in range(3):
        try:
            r = requests.post(
                SERPER_URL,
                headers={"X-API-KEY": key, "Content-Type": "application/json"},
                json={"q": q, "gl": "in", "hl": "en", "num": 10},
                timeout=30,
            )
            if r.status_code == 429:
                time.sleep(5 * (attempt + 1))
                continue
            r.raise_for_status()
            data = r.json()
            organic = [
                {"link": o.get("link", ""), "title": o.get("title", ""), "snippet": o.get("snippet", "")}
                for o in data.get("organic", [])
            ]
            kg = data.get("knowledgeGraph") or {}
            return organic, {"title": kg.get("title", ""), "website": kg.get("website", "")}
        except requests.RequestException as e:
            if attempt == 2:
                print(f"   Serper error: {e}")
            time.sleep(2 * (attempt + 1))
    return [], {}


def search_ddg(q, _key=None):
    from ddgs import DDGS
    for attempt in range(4):
        try:
            res = DDGS().text(q, max_results=10, region="in-en")
            return [
                {"link": r.get("href", ""), "title": r.get("title", ""), "snippet": r.get("body", "")}
                for r in res
            ], {}
        except Exception as e:
            msg = str(e).lower()
            if "no results" in msg:
                return [], {}
            if any(k in msg for k in ("ratelimit", "rate limit", "202", "429", "403", "timed out", "timeout")):
                wait = 20 * (attempt + 1)
                print(f"   DuckDuckGo rate-limit ({e}). Waiting {wait}s...")
                time.sleep(wait)
                continue
            print(f"   DuckDuckGo error: {e}")
            return [], {}
    return [], {}


# ---------------- grading of search results ----------------
def grade_kg(kg, name):
    site = (kg or {}).get("website", "")
    if not site:
        return None
    domain = root_domain(site)
    if not domain or is_blocked(domain):
        return None
    title = (kg.get("title") or "").lower()
    if all(w in title for w in brand_words(name)):
        return "High", domain, "Google knowledge panel"
    return None


def grade_result(r, cin, name, city):
    domain = root_domain(r["link"])
    if not domain or is_blocked(domain):
        return None
    text = (r["title"] + " " + r["snippet"]).lower()
    ctext = compact(text)
    label = compact(TLD_RE.sub("", domain))
    full = compact(clean_name(name))
    brand = brand_words(name)
    brand_c = compact("".join(brand))
    first_c = compact(brand[0]) if brand else ""
    gen_words = [w for w in clean_name(name).split() if w in GENERIC]
    allowed_tail = {"", compact("".join(gen_words))} | {compact(w) for w in gen_words}

    cin_hit = bool(cin) and cin.lower() in text
    city_hit = bool(city) and city.lower() in text
    name_in_text = (len(brand_c) >= 4 and brand_c in ctext) or (len(full) >= 4 and full in ctext)

    strong = bool(label) and bool(brand_c) and (
        label == full or (label.startswith(brand_c) and label[len(brand_c):] in allowed_tail)
    )
    short = (not strong) and any(
        label.startswith(v) and label[len(v):] in allowed_tail for v in short_names(name)
    )
    weak = bool(label) and len(first_c) >= 4 and first_c in label

    if strong and (cin_hit or city_hit):
        return "High", domain, "Domain matches name and " + ("CIN" if cin_hit else "city") + " matches"
    if strong:
        return "Medium", domain, "Domain matches company name"
    if short and (name_in_text or city_hit):
        return "Medium", domain, "Domain matches short name and name/city is in search result"
    if short:
        return "Low", domain, "Domain matches short name only"
    if weak:
        return "Low", domain, "Only part of name is in domain"
    return None


# ---------------- opening and checking web pages ----------------
def fetch_page(target):
    urls = [target] if target.startswith("http") else ["https://" + target, "http://" + target]
    for u in urls:
        try:
            r = requests.get(u, timeout=(5, 10), headers=UA)
            if r.status_code < 400 and r.text:
                return r
        except requests.RequestException:
            continue
    return None


def page_text(raw_html):
    raw_html = re.sub(r"(?is)<(script|style|noscript).*?</\1>", " ", raw_html[:600000])
    raw_html = re.sub(r"(?s)<[^>]+>", " ", raw_html)
    return re.sub(r"\s+", " ", html.unescape(raw_html)).lower()


def inspect_page(target, cin, name, city, pincode):
    r = fetch_page(target)
    if r is None:
        return None
    final = root_domain(r.url)
    text = page_text(r.text)
    if is_blocked(final) or any(p in text for p in PARKED):
        return None
    ctext = compact(text)
    keys = [k for k in (compact(clean_name(name)), compact("".join(brand_words(name)))) if len(k) >= 4]
    keys += [v for v in short_names(name) if len(v) >= 6]
    return {
        "domain": final,
        "cin": bool(cin) and cin.lower() in text,
        "name": any(k in ctext for k in keys),
        "city": bool(city) and city.lower() in text,
        "pin": bool(pincode) and pincode in text,
        "directory": sum(p in text for p in DIR_PHRASES) >= 3,
    }


def guess_domains(name, short=False):
    full = compact(clean_name(name))
    brand_c = compact("".join(brand_words(name)))
    if short:
        bases = [v for v in short_names(name) if v not in (full, brand_c)]
    else:
        bases = [b for b in dict.fromkeys([brand_c, full]) if len(b) >= 4]
    return [f"{b}.{t}" for b in bases for t in ("com", "in", "co.in")]


def guess_website(cin, name, city, pincode, short):
    seen = set()
    for d in guess_domains(name, short):
        info = inspect_page(d, cin, name, city, pincode)
        if info is None or info["directory"] or info["domain"] in seen:
            continue
        seen.add(info["domain"])
        if info["cin"]:
            return "High", info["domain"], "Guessed domain; CIN found on website"
        if info["name"] and (info["city"] or info["pin"]):
            return "Medium", info["domain"], "Guessed domain; name and city found on website"
        if info["name"]:
            return "Low", info["domain"], "Guessed domain; only name found on website"
    return None


# ---------------- website search attempts ----------------
def better(a, b, prefer_new=False):
    if a is None:
        return b
    if b is None:
        return a
    if RANK[b[0]] > RANK[a[0]] or (prefer_new and RANK[b[0]] == RANK[a[0]]):
        return b
    return a


def attempt1(cin, name, city, pincode, key, engine, cin_only, guess):
    qs = [f'"{cin}"']
    if not cin_only:
        qs.append(f'"{clean_name(name).upper()}" {city} official website'.strip())
    best = None
    for q in qs:
        results, kg = engine(q, key)
        for c in [grade_kg(kg, name)] + [grade_result(r, cin, name, city) for r in results]:
            best = better(best, c)
        if best and best[0] in ("High", "Medium"):
            return best
        time.sleep(QUERY_PAUSE)
    if guess:
        best = better(best, guess_website(cin, name, city, pincode, short=False), prefer_new=True)
    return best


def attempt2(cin, name, city, pincode, key, engine, guess):
    base = clean_name(name).upper()
    qs = [str(name).strip(), f"{base} pvt ltd", f"{base} {city} company".strip()]
    best = None
    for q in qs:
        results, kg = engine(q, key)
        for c in [grade_kg(kg, name)] + [grade_result(r, cin, name, city) for r in results]:
            best = better(best, c)
        if best and best[0] in ("High", "Medium"):
            return best
        time.sleep(QUERY_PAUSE)
    if guess:
        best = better(best, guess_website(cin, name, city, pincode, short=True), prefer_new=True)
    return best


def attempt3(cin, name, city, state, pincode, key, engine, max_check):
    base = clean_name(name).upper()
    qs = [
        f'"{base}" {city} website'.strip(),
        f"{base} {city} {state} official website contact".strip(),
    ]
    if pincode:
        qs.append(f'"{base}" {pincode}')
    links, seen = [], set()
    for q in qs:
        results, _ = engine(q, key)
        for r in results:
            d = root_domain(r["link"])
            if d and not is_blocked(d) and d not in seen:
                seen.add(d)
                links.append(r["link"])
        time.sleep(QUERY_PAUSE)
    links = links[:max_check]
    for i, link in enumerate(links, 1):
        print(f"      Checking {i}/{len(links)}: {link}")
        home = "https://" + root_domain(link)
        for target in dict.fromkeys([link, home]):
            info = inspect_page(target, cin, name, city, pincode)
            if info is None or info["directory"]:
                continue
            if info["cin"]:
                return "High", info["domain"], "Name + location search; CIN found on website"
            if info["name"] and (info["city"] or info["pin"]):
                what = "city" if info["city"] else "pincode"
                return "Low", info["domain"], f"Name + location search; name and {what} found"
    return None


def find_website(cin, name, city, state, pincode, key, engine, cin_only, guess, max_check):
    def upgrade(cur, hit, n):
        if hit and (cur is None or RANK[hit[0]] >= RANK[cur[0]]):
            return hit + (n,)
        return cur

    cur = upgrade(None, attempt1(cin, name, city, pincode, key, engine, cin_only, guess), 1)
    if cur and cur[0] in ("High", "Medium"):
        return cur
    cur = upgrade(cur, attempt2(cin, name, city, pincode, key, engine, guess), 2)
    if cur and cur[0] in ("High", "Medium"):
        return cur
    cur = upgrade(cur, attempt3(cin, name, city, state, pincode, key, engine, max_check), 3)
    return cur


# ---------------- Company LinkedIn ----------------
def linkedin_urls(text):
    text = html.unescape(text).replace("\\/", "/")
    urls = []
    for slug in LINK_RE.findall(text):
        url = "https://www.linkedin.com/company/" + slug.rstrip(".").lower()
        if url not in urls:
            urls.append(url)
    return urls


def name_matches(text, name):
    words = brand_words(name)
    brand = compact("".join(words))
    text = compact(unquote(text))
    first = compact(words[0]) if words else ""
    full = compact(clean_name(name))
    return (
        (len(full) >= 4 and full in text)
        or (len(brand) >= 4 and brand in text)
        or (len(first) >= 5 and first in text)
    )


def from_website(site, name):
    home = fetch_page(site)
    if home is None:
        return None
    pages = []
    for href in re.findall(r'href=["\']([^"\'#]+)', home.text):
        url = urljoin(home.url, html.unescape(href))
        if PAGE_HINT.search(href) and root_domain(url) == root_domain(home.url) and url not in pages:
            pages.append(url)
    found = linkedin_urls(home.text)
    for page in pages[:3]:
        if any(name_matches(u.rsplit("/", 1)[1], name) for u in found):
            break
        time.sleep(random.uniform(0.5, 1.2))
        r = fetch_page(page)
        if r is not None:
            found += [u for u in linkedin_urls(r.text) if u not in found]
    for url in found:
        if name_matches(url.rsplit("/", 1)[1], name):
            return url, "High"
    return (found[0], "Low") if len(found) == 1 else None


def from_search(site, name, city, address, engine, key):
    domain = root_domain(site) if site else ""
    clean = " ".join(str(name).split())
    brand = " ".join(brand_words(name))
    parts = [p.strip() for p in str(address).split(",") if p.strip()]
    area = " ".join(parts[1:] if len(parts) > 3 else parts).replace("-India", "")
    area = " ".join(area.split())

    queries = [
        f'site:linkedin.com/company "{clean}"',
        f"site:linkedin.com/company {brand} {city}".strip(),
    ]
    if domain:
        queries += [
            f'site:linkedin.com/company "{domain}"',
            f"site:linkedin.com/company {domain.split('.')[0]}",
            f"{site} linkedin",
        ]
    if area:
        queries.append(f"{clean} {area} linkedin")
    queries.append(f"{clean} {city} linkedin company".strip())

    fallback = None
    for q in queries:
        results, _ = engine(q, key)
        for r in results:
            urls = linkedin_urls(r["link"])
            if not urls:
                continue
            text = (r["title"] + " " + r["snippet"]).lower()
            slug = urls[0].rsplit("/", 1)[1]
            if not (name_matches(slug, name) or name_matches(r["title"], name)):
                continue
            if (
                (domain and domain in text)
                or (city and city.lower() in text)
                or (extract_pincode(address) and extract_pincode(address) in text)
            ):
                return urls[0], "Medium"
            if compact(clean_name(name)) in compact(slug):
                return urls[0], "Low"
            fallback = fallback or (urls[0], "Low")
        time.sleep(random.uniform(2, 4) if key is None else QUERY_PAUSE)
    return fallback


# ---------------- Founder / Director Finder ----------------
def is_valid_person_name(candidate):
    words = [w for w in candidate.strip().split() if w.isalpha()]
    if not (2 <= len(words) <= 4):
        return False
    if any(w.lower() in BAD_DIRECTOR_WORDS for w in words):
        return False
    return all(w[0].isupper() for w in words)


def extract_directors_from_text(raw_text):
    """Extract clean director names from search snippets or directory HTML."""
    found = []
    for pat in DIR_PATTERNS:
        for m in pat.finditer(raw_text):
            chunk = m.group(1)
            for part in re.split(r"\s*(?:,|and|&)\s*", chunk):
                name = re.sub(r"\s+", " ", part).strip(" .:-")
                if is_valid_person_name(name) and name not in found:
                    found.append(name)

    row_matches = re.findall(
        r"([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3})\s*(?:</td>|</th>|\n|\|)\s*(?:\d{6,8}|—|-)?\s*(?:</td>|</th>|\n|\|)?\s*(?:Managing Director|Whole-time Director|Director|Designated Partner)",
        raw_text
    )
    for name in row_matches:
        name = re.sub(r"\s+", " ", name).strip()
        if is_valid_person_name(name) and name not in found:
            found.append(name)

    return found


def get_directors_via_cin(cin, name, engine, key):
    """Search CIN + director and parse snippets + top directory page."""
    directors = []
    queries = [f'"{cin}" director', f'"{cin}" "{clean_name(name).upper()}" directors']
    dir_urls = []

    for q in queries:
        results, _ = engine(q, key)
        for r in results:
            snippet_blob = f"{r['title']} . {r['snippet']}"
            for d in extract_directors_from_text(snippet_blob):
                if d not in directors:
                    directors.append(d)
            link = r.get("link", "")
            if any(dom in link.lower() for dom in DIRECTORY_DOMAINS) and link not in dir_urls:
                dir_urls.append(link)
        if directors:
            break
        time.sleep(QUERY_PAUSE)

    if len(directors) < 2 and dir_urls:
        for url in dir_urls[:2]:
            page = fetch_page(url)
            if page is not None:
                clean_html = re.sub(r"(?is)<(script|style).*?</\1>", " ", page.text)
                for d in extract_directors_from_text(html.unescape(clean_html)):
                    if d not in directors:
                        directors.append(d)
            if directors:
                break

    return directors


def company_matches_profile(profile_text, name, city):
    """Flexible check: matches full name, brand words, or company word + city."""
    pt = compact(profile_text)
    full = compact(clean_name(name))
    b_words = [w for w in brand_words(name) if len(w) >= 3]
    brand_joined = compact("".join(b_words))

    if len(full) >= 5 and full in pt:
        return True
    if len(brand_joined) >= 5 and brand_joined in pt:
        return True
    if len(b_words) >= 2 and all(w in profile_text.lower() for w in b_words[:2]):
        return True
    if b_words and len(b_words[0]) >= 4 and b_words[0] in profile_text.lower() and city and city.lower() in profile_text.lower():
        return True
    return False


def person_from_website(site):
    home = fetch_page(site)
    if home is None:
        return None
    pages = [home]
    for href in re.findall(r'href=["\']([^"\'#]+)', home.text):
        url = urljoin(home.url, html.unescape(href))
        if (
            re.search(r"about|team|contact|leader|founder|director", href, re.I)
            and root_domain(url) == root_domain(home.url)
            and len(pages) < 5
        ):
            page = fetch_page(url)
            if page is not None:
                pages.append(page)
    for page in pages:
        parts = PERSON_RE.split(page.text)
        for k in range(1, len(parts), 2):
            near = page_text(">" + parts[k - 1][-600:]) + " " + page_text(parts[k + 1][:200] + "<")
            role = re.search(r"\b(co-?founder|founder|managing director|proprietor)\b", near)
            names = [w for w in re.split(r"[-_]", parts[k].lower()) if w.isalpha() and len(w) > 2]
            if role and names and all(w in near for w in names[:2]):
                return (
                    " ".join(names).title(),
                    "https://www.linkedin.com/in/" + parts[k],
                    role.group(1).title(),
                    "High",
                    "Website",
                    page.url,
                )
    return None


def find_person(name, cin, city, site, engine, key):
    """Return (all_directors_str, person, url, role, confidence, source, proof)."""
    directors = get_directors_via_cin(cin, name, engine, key) if cin else []
    all_dir_str = ", ".join(directors)

    if site:
        hit = person_from_website(site)
        if hit:
            return (all_dir_str,) + hit

    clean = clean_name(name).upper()
    brand = " ".join(brand_words(name)).upper()

    def search_profiles(query):
        results, _ = engine(query, key)
        time.sleep(random.uniform(2, 4) if key is None else QUERY_PAUSE)
        out = []
        for r in results:
            m = PERSON_RE.search(r["link"])
            if m:
                person_title = re.split(r"\s+[-|\u2013]\s+", r["title"])[0].strip()
                text = r["title"] + " " + r["snippet"]
                out.append((person_title, "https://www.linkedin.com/in/" + m.group(1), text))
        return out

    if cin:
        for person_title, url, text in search_profiles(f'site:linkedin.com/in "{cin}"'):
            return all_dir_str, person_title, url, "Founder/Director", "High", "CIN Search", text[:160]

    for director in directors:
        short_d = short_person_name(director)
        d_words = short_d.lower().split()
        if len(d_words) < 2:
            continue

        candidate_queries = [
            f'site:linkedin.com/in "{short_d}" "{brand}"',
            f'site:linkedin.com/in "{short_d}" {city}'.strip(),
        ]
        if short_d.lower() != director.lower():
            candidate_queries.insert(0, f'site:linkedin.com/in "{director}" {brand}'.strip())

        for q in candidate_queries:
            for person_title, url, text in search_profiles(q):
                pt_low = person_title.lower()
                if d_words[0] in pt_low and d_words[-1] in pt_low:
                    if company_matches_profile(text, name, city):
                        role_m = re.search(ROLE, NOT_TOP.sub(" ", text), re.I)
                        role_lbl = role_m.group(1).title() if role_m else "Director"
                        return (
                            all_dir_str,
                            person_title,
                            url,
                            role_lbl,
                            "High",
                            "Director + LinkedIn Search",
                            f"MCA Director: {director} | {text[:120]}",
                        )

    for q in [
        f'site:linkedin.com/in "{clean}" founder OR director',
        f'site:linkedin.com/in "{brand}" {city} founder OR director'.strip(),
    ]:
        for person_title, url, text in search_profiles(q):
            if company_matches_profile(text, name, city):
                role_m = re.search(ROLE, NOT_TOP.sub(" ", text), re.I)
                if role_m:
                    return (
                        all_dir_str,
                        person_title,
                        url,
                        role_m.group(1).title(),
                        "Medium",
                        "Company Search",
                        text[:150],
                    )

    if directors:
        return all_dir_str, directors[0], "", "Director (MCA)", "Low", "MCA Directory", f"Directors: {all_dir_str}"

    return "", "", "", "", "", "", ""


def select_output_columns(df, output_cols_cfg, input_cols, cin_col):
    """Filter columns for the exported Excel file based on output_columns in config.json."""
    if not output_cols_cfg:
        return df

    keep_input = bool(output_cols_cfg.get("keep_input_columns", True))
    selected = []

    if keep_input:
        for col in input_cols:
            if col in df.columns and col not in selected:
                selected.append(col)
    elif cin_col in df.columns:
        selected.append(cin_col)

    for col in ALL_GENERATED_COLS:
        if output_cols_cfg.get(col, True) and col in df.columns and col not in selected:
            selected.append(col)

    return df[selected] if selected else df


def save(df, path, output_cols_cfg, input_cols, cin_col):
    out_df = select_output_columns(df, output_cols_cfg, input_cols, cin_col)
    while True:
        try:
            out_df.to_excel(path, index=False)
            wb = load_workbook(path)
            ws = wb.active

            if "LinkedIn URL" in out_df.columns:
                col = list(out_df.columns).index("LinkedIn URL") + 1
                ws.column_dimensions[ws.cell(1, col).column_letter].width = 50
                sources = df["LinkedIn Source"] if "LinkedIn Source" in df.columns else [""] * len(out_df)
                for row, (url, source) in enumerate(zip(out_df["LinkedIn URL"], sources), 2):
                    if url:
                        cell = ws.cell(row, col)
                        cell.hyperlink = url
                        cell.fill = GREEN if source == "Website" else YELLOW

            if "Person LinkedIn URL" in out_df.columns:
                p_col = list(out_df.columns).index("Person LinkedIn URL") + 1
                ws.column_dimensions[ws.cell(1, p_col).column_letter].width = 50
                for row, p_url in enumerate(out_df["Person LinkedIn URL"], 2):
                    if p_url:
                        cell = ws.cell(row, p_col)
                        cell.hyperlink = p_url
                        cell.fill = GREEN

            wb.save(path)
            return
        except PermissionError:
            input(f"Close {path} in Excel and press Enter...")


def read_table(path):
    if not os.path.exists(path):
        raise SystemExit(f"File not found: {path}")
    with open(path, "rb") as f:
        start = f.read(8)
    if not start:
        raise SystemExit(f"{path} is empty (0 bytes).")
    if start.startswith((b"PK", b"\xd0\xcf\x11\xe0")):
        return pd.read_excel(path, dtype=str)
    encoding = "utf-16" if start.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
    try:
        return pd.read_csv(path, dtype=str, sep=None, engine="python", encoding=encoding)
    except UnicodeDecodeError:
        return pd.read_csv(path, dtype=str, sep=None, engine="python", encoding="cp1252")


def main():
    global QUERY_PAUSE
    ap = argparse.ArgumentParser(description="Find company websites, LinkedIn pages, and Founders/Directors.")
    ap.add_argument("--config", default=DEFAULT_CONFIG_PATH, help="Path to config.json")
    ap.add_argument("--input", dest="input_file", help="Override input file from config.json")
    ap.add_argument("--output", dest="output_file", help="Override output file from config.json")
    ap.add_argument("--limit", type=int, help="Override batch_size_per_run from config.json")
    a = ap.parse_args()

    cfg = load_config(a.config)
    files_cfg = cfg["files"]
    cols_cfg = cfg["columns"]
    exec_cfg = cfg["execution"]
    search_cfg = cfg["search"]
    cleanup_cfg = cfg["cleanup"]
    output_cols_cfg = cfg.get("output_columns", {})

    input_file = a.input_file or files_cfg["input_file"]
    output_file = a.output_file or files_cfg["output_file"]
    state_file = files_cfg["state_file"]

    cin_col = cols_cfg["cin"]
    name_col = cols_cfg["company_name"]
    address_col = cols_cfg["address"]
    state_col = cols_cfg["state"]

    batch_size = a.limit if a.limit is not None else int(exec_cfg["batch_size_per_run"])
    append_mode = bool(exec_cfg["append_mode"])
    skip_already_searched = bool(exec_cfg["skip_already_searched"])
    retry_not_found = bool(exec_cfg["retry_not_found"])
    reset_when_all_done = bool(exec_cfg["reset_when_all_done"])

    provider = str(search_cfg["provider"]).lower()
    env_key = os.environ.get("SERPER_API_KEY")
    if provider == "serper":
        if not env_key:
            raise SystemExit("Config provider is 'serper', but SERPER_API_KEY is not set.")
        key, engine = env_key, search_serper
    elif provider == "ddg":
        key, engine = None, search_ddg
    else:
        key = env_key
        engine = search_serper if key else search_ddg

    QUERY_PAUSE = float(
        search_cfg["query_pause_seconds_serper"] if key
        else search_cfg["query_pause_seconds_ddg"]
    )
    ddg_delay_min = float(search_cfg["delay_between_companies_ddg_min"])
    ddg_delay_max = float(search_cfg["delay_between_companies_ddg_max"])
    max_check = int(search_cfg["max_website_check_links"])
    enable_guess = bool(search_cfg["enable_domain_guessing"])
    cin_only = bool(search_cfg["cin_only_attempt1"])

    print("Search engine:", "Google via Serper API (Fast & Safe)" if key else "DuckDuckGo (Free, slower)")
    print(f"Input file   : {input_file}")
    print(f"Output file  : {output_file}")
    print(f"Batch size   : {batch_size} rows per run")

    df = read_table(input_file)
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")].fillna("")
    input_cols = list(df.columns)

    for col in (cin_col, name_col):
        if col not in df.columns:
            raise SystemExit(f"Column '{col}' not found. Found: {list(df.columns)}")

    for col in ALL_GENERATED_COLS:
        if col not in df.columns:
            df[col] = ""

    # Append / merge previously saved results from output_file
    if append_mode and os.path.exists(output_file):
        old = read_table(output_file).fillna("").drop_duplicates(cin_col).set_index(cin_col)
        for col in old.columns.intersection(df.columns):
            df[col] = df[cin_col].map(old[col]).fillna(df[col])

    total_rows = len(df)
    state = load_state(state_file)
    start_idx = int(state.get("next_index", 0))

    if start_idx >= total_rows:
        if reset_when_all_done:
            print("All rows were completed in a previous run. Resetting index to 0.")
            start_idx = 0
        else:
            print(f"All {total_rows} rows are already processed. Nothing to do.")
            save_state(state_file, total_rows, total_rows, True)
            return

    print(f"Resuming from row {start_idx + 1} of {total_rows}")

    processed_this_run = 0
    idx = start_idx

    while idx < total_rows and processed_this_run < batch_size:
        row = df.iloc[idx]
        cin, name = row[cin_col].strip(), row[name_col].strip()

        if not name:
            idx += 1
            continue

        already_done = (
            row["Website Searched"] == "Yes"
            and row["LinkedIn Searched"] == "Yes"
            and row["Person Searched"] == "Yes"
        )
        has_result = bool(row["LinkedIn URL"] or row["Person LinkedIn URL"])

        if skip_already_searched and already_done:
            if not (retry_not_found and not has_result):
                print(f"[{idx + 1}/{total_rows}] Skipping already searched: {name} ({cin})")
                idx += 1
                continue

        address = row.get(address_col, "")
        state_name = row.get(state_col, "").strip().title()
        city = extract_city(address, state_name)
        print(f"[{idx + 1}/{total_rows}] {name} ({cin})")

        try:
            # Step 1: Website
            if df.iat[idx, df.columns.get_loc("Website Searched")] != "Yes":
                hit = find_website(
                    cin, name, city, state_name, extract_pincode(address),
                    key, engine, cin_only, enable_guess, max_check
                )
                if hit:
                    label, domain, evidence, attempt = hit
                    df.loc[df.index[idx], ["Website", "Website Confidence", "Website Evidence", "Website Attempt"]] = [
                        "https://" + domain, label, evidence, str(attempt)
                    ]
                df.loc[df.index[idx], "Website Searched"] = "Yes"
            site = df.loc[df.index[idx], "Website"]
            print(f"   Website  : {site or 'not found'}")

            # Step 2: Company LinkedIn
            source = df.loc[df.index[idx], "LinkedIn Source"] or "Website"
            old_li = (df.loc[df.index[idx], "LinkedIn URL"], df.loc[df.index[idx], "LinkedIn Confidence"])
            hit = old_li if old_li[0] else None
            if hit is None:
                source = "Website"
                hit = from_website(site, name) if site else None
            if hit is None:
                source = "Search"
                hit = from_search(site, name, city, address, engine, key)

            if hit:
                df.loc[df.index[idx], ["LinkedIn URL", "LinkedIn Source", "LinkedIn Confidence"]] = [hit[0], source, hit[1]]
                print(f"   LinkedIn : {hit[0]} ({source}, {hit[1]})")
            else:
                print("   LinkedIn : not found")
            df.loc[df.index[idx], "LinkedIn Searched"] = "Yes"

            # Step 3: Founder / Director
            if df.loc[df.index[idx], "Person Searched"] != "Yes":
                res = find_person(name, cin, city, df.loc[df.index[idx], "Website"], engine, key)
                df.loc[df.index[idx], PERSON_COLS[:7]] = list(res)
                if res[2]:
                    print(f"   Founder  : {res[1]} ({res[3]}) -> {res[2]}")
                elif res[0]:
                    print(f"   Directors: {res[0]} (LinkedIn not public)")
                else:
                    print("   Founder  : not found")
                df.loc[df.index[idx], "Person Searched"] = "Yes"

        except requests.RequestException as e:
            print(f"   Network Error: {e}. Progress saved; next run will resume from this row.")
            save(df, output_file, output_cols_cfg, input_cols, cin_col)
            save_state(state_file, idx, total_rows, False)
            return

        processed_this_run += 1
        idx += 1
        save(df, output_file, output_cols_cfg, input_cols, cin_col)
        save_state(state_file, idx, total_rows, idx >= total_rows)

        if not key and processed_this_run < batch_size and idx < total_rows:
            time.sleep(random.uniform(ddg_delay_min, ddg_delay_max))

    if cleanup_cfg.get("remove_shared_directory_domains", True):
        threshold = int(cleanup_cfg.get("shared_domain_threshold", 3))
        counts = df.loc[df["Website"] != "", "Website"].value_counts()
        for site in counts[counts >= threshold].index:
            df.loc[
                df["Website"] == site,
                ["Website", "Website Confidence", "Website Evidence", "Website Attempt", "LinkedIn Searched"] + LINKEDIN_COLS[:3],
            ] = ""
            print(f"Removed shared directory domain: {site}")

    save(df, output_file, output_cols_cfg, input_cols, cin_col)
    completed = idx >= total_rows
    save_state(state_file, idx, total_rows, completed)
    print(f"Batch complete! Processed {processed_this_run} row(s). Next start row: {idx + 1 if not completed else 'DONE'}.")
    print(f"Saved to: {output_file}")


if __name__ == "__main__":
    main()