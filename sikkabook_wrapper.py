#!/usr/bin/env python3
"""Sikkabook lead pipeline (see sikkabook_skill.md) on top of the Google Maps scraper kit.

    py sikkabook_wrapper.py --input input/input_ghana.txt --dry-run
    py sikkabook_wrapper.py --input input/input_ghana.txt --city Accra --category Boutiques
    py sikkabook_wrapper.py --input input/input_global.txt --category "Dental Clinics" --country Kenya

Reuses scripts/scrape.py and scripts/engine.py without changing them. Standard library only.
Prints counts and paths, never scraped values.
"""
import argparse
import gzip
import importlib.util
import json
import math
import os
import re
import subprocess
import sys
import time
import urllib.parse
import zlib
from dataclasses import dataclass, field

sys.dont_write_bytecode = True  # keep __pycache__ out of scripts/
ROOT = os.path.dirname(os.path.abspath(__file__))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from sikkabook_countries import COUNTRIES, find_country, fold, normalize_phone  # noqa: E402
from sikkabook_xlsx import XlsxError, read_xlsx, write_xlsx  # noqa: E402

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

COLUMNS = ["Country", "City", "Category", "Business_Name", "Phone_WhatsApp",
           "Email", "Website", "Social_Link", "Source", "Lead_Key"]
WIDTHS = [16, 18, 20, 36, 18, 32, 36, 50, 18, 30]
NA = "N/A"
SEP = "; "
GOOGLE = "Google Maps"
SOCIALS = ("instagram", "facebook", "linkedin", "tiktok", "youtube", "x")
SOCIAL_HOSTS = ("instagram.com", "instagr.am", "facebook.com", "fb.com", "fb.me", "linkedin.com",
                "lnkd.in", "tiktok.com", "youtube.com", "youtu.be", "x.com", "twitter.com")

PRESET_FILE = os.path.join(ROOT, "engine", "presets", "cities.tsv.gz")
GLOBAL_PRESET = [("US", "New York City"), ("GB", "London"), ("NG", "Lagos"), ("KE", "Nairobi"),
                 ("ZA", "Johannesburg"), ("AE", "Dubai"), ("IN", "Mumbai"), ("SG", "Singapore"),
                 ("BR", "São Paulo"), ("AU", "Sydney"), ("CA", "Toronto"), ("DE", "Berlin")]
COUNTRY_PRESET = {"GH": ["Accra", "Kumasi", "Tamale", "Sekondi-Takoradi", "Ashaiman",
                         "Sunyani", "Cape Coast", "Obuasi", "Teshie", "Tema"]}
CITY_ALIASES = {("GH", "obuasi"): "obuase", ("GH", "teshie"): "teshi old town"}
WILDCARDS = {"all", "global", "all ghana"}
RUNTIME = "runtime_override"
DEFAULT_MAX_RESULTS = 40
PER_QUERY_CAP = 40
GOOGLE_CAP = 120
MAX_RESULTS_LIMIT = 1000
DEFAULT_MAX_QUERIES = 100

KEYS = {"project_name": "project", "project": "project", "country": "countries", "countries": "countries",
        "city": "cities", "cities": "cities", "category": "categories", "categories": "categories",
        "source": "sources", "sources": "sources", "fields": "fields", "field": "fields",
        "max_results": "max_results", "output_file": "output", "output": "output",
        "require_email": "require_email", "require_phone_whatsapp": "require_phone"}


class ConfigError(Exception):
    pass


@dataclass
class Query:
    country: dict
    city: str
    category: str
    source: str
    max_results: int
    coords: tuple = None

    @property
    def text(self):
        return f"{self.category} in {self.city} {self.country['name']}"


@dataclass
class Plan:
    input_path: str
    project: str
    output: str
    countries: list
    cities: list
    categories: list
    sources: list
    skipped_sources: list
    fields: list
    max_results: int
    require_email: bool = False
    require_phone: bool = False
    queries: list = field(default_factory=list)
    notes: list = field(default_factory=list)


# ── 1. Input ──────────────────────────────────────────────────────────────────

def resolve(path):
    """A path relative to the current folder, else to the repository root."""
    path = os.path.expanduser(path)
    if os.path.isabs(path):
        return path
    here = os.path.abspath(path)
    return here if os.path.exists(here) else os.path.join(ROOT, path)


def split_list(values):
    if values is None:
        return []
    out, seen = [], set()
    for v in [values] if isinstance(values, str) else values:
        for item in re.split(r"[,;]", v):
            item = " ".join(item.split())
            if item and item.lower() not in seen:
                seen.add(item.lower())
                out.append(item)
    return out


def read_config(path):
    """'Key: value' lines -> dict. Blank lines and # comments are ignored."""
    try:
        with open(path, encoding="utf-8-sig") as f:
            lines = f.read().splitlines()
    except (OSError, UnicodeDecodeError) as e:
        raise ConfigError(f"Cannot read input file {path}: {getattr(e, 'strerror', None) or e}")
    cfg = {}
    for n, line in enumerate(lines, 1):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        key, sep, value = line.partition(":")
        name = KEYS.get(re.sub(r"[\s-]+", "_", key.strip().lower()))
        if not sep or not name:
            raise ConfigError(f"{path}:{n}: unknown setting {key.strip()[:40]!r}. Expected 'Key: value' with one of "
                              "Project_Name, Country, Cities, Categories, Sources, Fields, Max_Results, "
                              "Output_File, Require_Email, Require_Phone_WhatsApp.")
        if name in cfg:
            raise ConfigError(f"{path}:{n}: {key.strip()} is set twice.")
        cfg[name] = value.strip()
    return cfg


def default_output(project):
    return os.path.normpath(os.path.join(ROOT, "output", f"{project}_leads.xlsx"))


def output_path(cfg, project, args):
    if args.output:
        path = os.path.abspath(os.path.expanduser(args.output))
    elif cfg.get("output") and not (args.project_name and project != cfg.get("project")):
        # A --project-name override always gets its own file, so two products never mix.
        path = os.path.normpath(os.path.join(ROOT, os.path.expanduser(cfg["output"])))
    else:
        path = default_output(project)
    if not path.lower().endswith(".xlsx"):
        raise ConfigError(f"Output file must end in .xlsx: {path}")
    return path


def needs_runtime(values):
    return not values or any(v.lower() == RUNTIME for v in values)


def pick(args, cfg, attr, name, flag, prompt):
    values = split_list(getattr(args, attr)) if getattr(args, attr) else split_list(cfg.get(name))
    if needs_runtime(values):
        if prompt:
            values = split_list(prompt(f"{name.capitalize()} for this run (comma-separated): "))
        if needs_runtime(values):
            raise ConfigError(f"This input needs {flag} at runtime, e.g. {flag} \"...\" (or use --prompt)")
    return values


def build_plan(args, prompt=None):
    path = resolve(args.input)
    cfg = read_config(path)
    project = (args.project_name or cfg.get("project") or "").strip()
    if not project and not (args.output or cfg.get("output")):
        raise ConfigError("Set Project_Name in the input file or pass --project-name.")
    if project and not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,79}", project):
        raise ConfigError(f"Invalid Project_Name {project!r}: use letters, digits, '_', '-' or '.'.")

    raw_max = args.max_results if args.max_results is not None else cfg.get("max_results") or DEFAULT_MAX_RESULTS
    try:
        max_results = int(raw_max)
    except ValueError:
        raise ConfigError(f"Max_Results must be a whole number, got {raw_max!r}.")
    if not 1 <= max_results <= MAX_RESULTS_LIMIT:
        raise ConfigError(f"Max_Results must be between 1 and {MAX_RESULTS_LIMIT}.")

    categories = pick(args, cfg, "category", "categories", "--category", prompt)
    countries = pick(args, cfg, "country", "countries", "--country", prompt)
    cities = split_list(args.city) if args.city else split_list(cfg.get("cities"))
    if needs_runtime(cities):
        cities = ["ALL"] if not cities else pick(args, cfg, "city", "cities", "--city", prompt)

    sources, skipped = [], []
    for s in split_list(cfg.get("sources")) or [GOOGLE]:
        if fold(s).replace(" ", "") in ("googlemaps", "googlemap", "gmaps", "maps"):
            if GOOGLE not in sources:
                sources.append(GOOGLE)
        else:
            skipped.append(s)
    if not sources:
        raise ConfigError(f"No supported source in {', '.join(skipped)}. Supported: {GOOGLE}.")

    fields = split_list(cfg.get("fields")) or COLUMNS[3:8]
    unknown = [f for f in fields if f not in COLUMNS]
    if unknown:
        raise ConfigError(f"Unknown Fields: {', '.join(unknown)}. Allowed: {', '.join(COLUMNS)}.")

    def flag(name, key):
        raw = (cfg.get(name) or "").strip().lower()
        if raw and raw not in ("true", "false", "yes", "no", "1", "0"):
            raise ConfigError(f"{key} must be true or false.")
        return raw in ("true", "yes", "1")

    require_email, require_phone = flag("require_email", "Require_Email"), flag("require_phone", "Require_Phone_WhatsApp")
    if require_email and "Email" not in fields:
        raise ConfigError("Require_Email needs Email in Fields.")
    if require_phone and "Phone_WhatsApp" not in fields:
        raise ConfigError("Require_Phone_WhatsApp needs Phone_WhatsApp in Fields.")

    plan = Plan(path, project, output_path(cfg, project, args), countries, cities, categories,
                sources, skipped, fields, max_results, require_email, require_phone)
    if max_results > GOOGLE_CAP:
        plan.notes.append(f"Google Maps returns about {GOOGLE_CAP} results per search at most.")
    if skipped:
        plan.notes.append(f"Skipping unsupported sources: {', '.join(skipped)} (no extractor available).")
    for country, city, coords in expand_places(countries, cities, args, plan.notes):
        for cat in categories:
            for src in sources:
                q = Query(country, city, cat, src, PER_QUERY_CAP, coords)
                if len(q.text) > 500:
                    raise ConfigError("A query is longer than 500 characters.")
                plan.queries.append(q)
    return plan


# ── 2. Queries ────────────────────────────────────────────────────────────────

_PRESETS = None


def presets():
    """{folded name: [(name, iso, (lat, lon))]}, biggest first."""
    global _PRESETS
    if _PRESETS is None:
        index = {}
        try:
            with gzip.open(PRESET_FILE, "rt", encoding="utf-8") as f:
                for line in f:
                    name, _, iso, lat, lon = line.rstrip("\r\n").split("\t")
                    if iso in COUNTRIES:
                        index.setdefault(fold(name), []).append((name, iso, (lat, lon)))
        except (OSError, EOFError, ValueError, zlib.error):
            pass
        _PRESETS = index
    return _PRESETS


def lookup_city(city, iso=None):
    """Biggest preset match for a city name, optionally inside one country."""
    key = fold(city)
    key = CITY_ALIASES.get((iso, key), key)
    return next((hit for hit in presets().get(key, []) if iso is None or hit[1] == iso), None)


def is_wild(values):
    wild = [v for v in values if v.lower() in WILDCARDS]
    if wild and len(values) > 1:
        raise ConfigError(f"{wild[0]} cannot be combined with other values in the same list.")
    return bool(wild)


def country_cities(iso, limit):
    if iso in COUNTRY_PRESET:
        names = COUNTRY_PRESET[iso]
        return [(n, (lookup_city(n, iso) or (None, None, None))[2]) for n in names]
    out = []
    try:
        with gzip.open(PRESET_FILE, "rt", encoding="utf-8") as f:
            seen = set()
            for line in f:
                name, _, cc, lat, lon = line.rstrip("\r\n").split("\t")
                if cc == iso and fold(name) not in seen:
                    seen.add(fold(name))
                    out.append((name, (lat, lon)))
                    if len(out) == limit:
                        break
    except (OSError, EOFError, ValueError, zlib.error):
        pass
    if not out:
        raise ConfigError(f"No preset cities for {COUNTRIES[iso]['name']}. Pass --city.")
    return out


def expand_places(countries, cities, args, notes):
    """[(country, city, coords)] with ALL/GLOBAL expanded to a bounded preset list."""
    places = []
    if is_wild(countries):
        if is_wild(cities):
            chosen = GLOBAL_PRESET[:args.preset_countries]
            notes.append(f"{countries[0]} expanded to {len(chosen)} preset cities worldwide "
                         f"(change with --preset-countries, max {len(GLOBAL_PRESET)}).")
            for iso, city in chosen:
                hit = lookup_city(city, iso)
                places.append((COUNTRIES[iso], city, hit[2] if hit else None))
        else:
            for city in cities:
                hit = lookup_city(city)
                if not hit:
                    raise ConfigError(f"Could not tell which country {city!r} is in. Pass --country.")
                notes.append(f"{city} resolved to {COUNTRIES[hit[1]]['name']} (pass --country to change).")
                places.append((COUNTRIES[hit[1]], city, hit[2]))
        return places

    chosen = []
    for name in countries:
        c = find_country(name)
        if not c:
            raise ConfigError(f"Unknown country {name!r}. Use an English name or a 2-letter code.")
        if c not in chosen:
            chosen.append(c)
    if is_wild(cities):
        for c in chosen:
            found = country_cities(c["iso"], args.preset_cities)
            notes.append(f"{cities[0]} cities in {c['name']} expanded to {len(found)} preset cities "
                         "(change with --preset-cities).")
            places += [(c, city, coords) for city, coords in found]
        return places
    for city in cities:
        hits = [(c, lookup_city(city, c["iso"])) for c in chosen]
        if len(chosen) > 1:
            hits = [h for h in hits if h[1]]
            if not hits:
                raise ConfigError(f"{city!r} was not found in any of the given countries. "
                                  "Run it with a single --country.")
        places += [(c, city, hit[2] if hit else None) for c, hit in hits]
    return places


# ── 3-4. Mapping, normalization, keys ─────────────────────────────────────────

def clean(v):
    """Stripped single-line text, or None when missing."""
    if v is None:
        return None
    s = " ".join(str(v).split())
    return None if not s or s.lower() in ("n/a", "none", "null", "nan") else s


def items(v, pattern=r"[;,]"):
    return [x for x in (clean(p) for p in re.split(pattern, v or "")) if x]


def join_unique(values):
    out, seen = [], set()
    for v in values:
        v = clean(v)
        if v and v.lower().rstrip("/") not in seen:
            seen.add(v.lower().rstrip("/"))
            out.append(v)
    return SEP.join(out) or None


def is_social_url(url):
    try:
        host = (urllib.parse.urlsplit(url if "//" in url else "//" + url).hostname or "").lower()
    except ValueError:
        return False
    return any(host == h or host.endswith("." + h) for h in SOCIAL_HOSTS)


def name_city_key(lead):
    name, city = clean(lead.get("Business_Name")), clean(lead.get("City"))
    return f"{name.lower()}|{city.lower()}" if name and city else None


def lead_key(lead):
    """1) phone  2) name|city  3) website or first social link."""
    if lead.get("Phone_WhatsApp"):
        return lead["Phone_WhatsApp"]
    key = name_city_key(lead)
    if key:
        return key
    link = clean(lead.get("Website")) or next(iter(items(lead.get("Social_Link"), ";")), None)
    return link.lower() if link else None


def address_country(raw):
    try:
        parts = json.loads(raw.get("complete_address") or "{}")
    except ValueError:
        return None
    return find_country(parts.get("country")) if isinstance(parts, dict) else None


def to_lead(raw, q, fields):
    """One scraper row -> a lead with None for missing values."""
    site = clean(raw.get("website"))
    socials = [raw.get(k) for k in SOCIALS]
    if site and is_social_url(site):
        if not any(clean(s) for s in socials):
            socials.append(site)
        site = None
    emails = join_unique(e.lower() for e in items(raw.get("emails")))
    lead = {"Country": q.country["name"], "City": q.city, "Category": q.category,
            "Business_Name": clean(raw.get("title")),
            "Phone_WhatsApp": normalize_phone(raw.get("phone"), q.country),
            "Email": emails, "Website": site, "Social_Link": join_unique(socials),
            "Source": q.source, "Lead_Key": None}
    for col in COLUMNS[3:8]:
        if col not in fields:
            lead[col] = None
    lead["Lead_Key"] = lead_key(lead)
    return lead


# ── 5. Merge and deduplicate ──────────────────────────────────────────────────

class LeadBook:
    """Existing rows keep their order and values; only Source grows on a duplicate."""

    def __init__(self, existing=()):
        self.rows, self.by_key, self.by_place = [], {}, {}
        self.added = self.duplicates = self.unkeyed = 0
        for lead in existing:
            self._add(dict(lead))

    @staticmethod
    def _place(lead):
        key = name_city_key(lead)
        return (fold(lead.get("Country")), key) if key else None

    def _index(self, lead, row):
        if lead.get("Lead_Key"):
            self.by_key.setdefault(lead["Lead_Key"], row)
        place = self._place(lead)
        if place:
            bucket = self.by_place.setdefault(place, [])
            if not any(r is row for r in bucket):
                bucket.append(row)

    def _add(self, lead):
        self.rows.append(lead)
        self._index(lead, lead)

    def find(self, lead):
        hit = self.by_key.get(lead.get("Lead_Key"))
        if hit is not None:
            return hit
        has_phone = bool(lead.get("Phone_WhatsApp"))
        for row in self.by_place.get(self._place(lead), []):
            if bool(row.get("Phone_WhatsApp")) != has_phone:
                return row
        return None

    def merge(self, leads):
        for lead in leads:
            if not lead.get("Lead_Key"):
                self.unkeyed += 1
                continue
            hit = self.find(lead)
            if hit is None:
                self._add(dict(lead))
                self.added += 1
                continue
            self.duplicates += 1
            hit["Source"] = join_unique(items(hit.get("Source")) + items(lead.get("Source")))
            if lead.get("Phone_WhatsApp") and not hit.get("Phone_WhatsApp"):
                self.by_key.setdefault(lead["Lead_Key"], hit)


def load_existing(path):
    if not os.path.exists(path):
        return []
    try:
        rows = read_xlsx(path)
    except XlsxError as e:
        raise ConfigError(f"{e}. The file was left untouched.")
    except OSError as e:
        raise ConfigError(f"Cannot open {path}: {e.strerror}. Close it in Excel and retry.")
    if not rows:
        return []
    header = [h.strip() for h in rows[0]]
    if header != COLUMNS:
        raise ConfigError(f"{path} does not have the expected columns ({', '.join(COLUMNS)}). "
                          "It was left untouched; choose another --output or --project-name.")
    leads = []
    for r in rows[1:]:
        if len(r) > len(COLUMNS):
            raise ConfigError(f"{path} has data outside the expected columns. It was left untouched.")
        r = r + [""] * (len(COLUMNS) - len(r))
        lead = {c: (v if clean(v) else None) for c, v in zip(COLUMNS, r)}
        if lead["Phone_WhatsApp"] and not lead["Phone_WhatsApp"].isdigit():
            lead["Phone_WhatsApp"] = normalize_phone(lead["Phone_WhatsApp"], lead["Country"]) or lead["Phone_WhatsApp"]
        lead["Lead_Key"] = lead["Lead_Key"] or lead_key(lead)
        leads.append(lead)
    return leads


# ── 6. Finalize ───────────────────────────────────────────────────────────────

def finalize(leads):
    return [[lead.get(c) or NA for c in COLUMNS] for lead in leads]


def save(path, leads):
    """Write the workbook; if it is locked, keep the data in a side file and return that path."""
    rows = finalize(leads)
    try:
        write_xlsx(path, COLUMNS, rows, WIDTHS)
        return path
    except PermissionError:
        side = f"{path[:-5]}_unsaved_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
        write_xlsx(side, COLUMNS, rows, WIDTHS)
        return side


# ── Scraper reuse ─────────────────────────────────────────────────────────────

def load_scraper():
    spec = importlib.util.spec_from_file_location("sikkabook_upstream_scrape",
                                                  os.path.join(ROOT, "scripts", "scrape.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def ensure_engine(scraper):
    if os.environ.get("SCRAPER_BASE_URL"):
        try:
            scraper.req("GET", "/api/v1/jobs")
        except OSError as e:
            raise ConfigError(f"Cannot reach the engine at {scraper.BASE}: {e}")
        return
    cmd = [sys.executable, "-B", os.path.join(ROOT, "scripts", "engine.py")]
    env = dict(os.environ, SCRAPER_NO_UPDATE_CHECK="1")
    st = subprocess.run(cmd + ["status"], capture_output=True, text=True, encoding="utf-8",
                        errors="replace", env=env, cwd=ROOT)
    if st.returncode == 0:
        return
    said = (st.stdout + st.stderr).strip()
    if "Not running" not in said or "none found" in said:
        raise ConfigError(said or "The scraper engine is not available.")
    if subprocess.run(cmd + ["start"], env=env, cwd=ROOT).returncode != 0:
        raise ConfigError("Could not start the scraper engine.")


def depth_for(n):
    return min(6, max(1, math.ceil(n / 20)))


def batches(queries):
    groups = {}
    for q in queries:
        groups.setdefault((q.country["iso"], q.city, q.source), []).append(q)
    return list(groups.values())


def scrape_batch(scraper, batch, args):
    """-> (rows, complete, blocked)."""
    q = batch[0]
    body = {"keywords": [b.text for b in batch], "lang": args.lang.lower(), "zoom": 15,
            "country": q.country["iso"].lower(), "depth": depth_for(q.max_results), "email": False,
            "max_time": min(86400, args.max_time or max(600, 180 * len(batch)))}
    if args.proxy:
        body["proxies"] = args.proxy
    lat, lon = q.coords or (None, None)
    ns = argparse.Namespace(lat=lat, lon=lon, grid=None, deep_scan=False, depth=body["depth"])
    city = None if q.coords else f"{q.city}, {q.country['name']}"
    try:
        job, rows, failed, _ = scraper.scrape_place(ns, body, city, body["keywords"])
    except scraper.Blocked as e:
        print(str(e))
        return e.rows, False, True
    return rows, bool(job) and not failed, False


def select_rows(scraper, rows, batch):
    """[(raw, query)]: at most PER_QUERY_CAP per query, inside the searched country."""
    by_text = {q.text: q for q in batch}
    taken, out = {}, []
    for r in scraper.dedupe(rows):
        q = by_text.get(r.get("input_id")) or (batch[0] if len(batch) == 1 else None)
        if q is None or taken.get(q.text, 0) >= q.max_results:
            continue
        found = address_country(r)
        if found and found["iso"] != q.country["iso"]:
            continue
        if re.search(r"permanently\s+closed", r.get("status") or "", re.I):
            continue
        r["website"] = scraper.clean_website(r.get("website") or "")
        taken[q.text] = taken.get(q.text, 0) + 1
        out.append((r, q))
    return out


def enrich(scraper, pairs, book, fields):
    todo = []
    for r, q in pairs:
        lead = to_lead(r, q, fields)
        # Rows keyed by phone or name|city that are already stored need no website crawl.
        if not (lead["Lead_Key"] and book.find(lead) is not None):
            todo.append(r)
    if not todo:
        return
    if "Email" in fields:
        print("  Finding emails…")
        scraper.enrich_emails(todo, deep=True)
    if "Social_Link" in fields:
        print("  Finding social links…")
        scraper.enrich_sites(todo, scraper._find_socials, scraper.SOCIAL_FIELDS, "socials", deep=True)


def qualifies(lead, plan):
    if plan.require_phone and not lead.get("Phone_WhatsApp"):
        return False
    if plan.require_email and not lead.get("Email"):
        return False
    return True


def qualified_count(rows, plan):
    return sum(1 for lead in rows if qualifies(lead, plan))


def plan_cities(plan):
    cities = []
    for q in plan.queries:
        if q.city not in cities:
            cities.append(q.city)
    return cities


def cover_all_cities(plan):
    """Multi-city runs search every city before keeping Max_Results."""
    return len(plan_cities(plan)) > 1


def round_robin(rows, limit, cities):
    """Take leads city by city so one city cannot fill the whole batch."""
    buckets = {city: [] for city in cities}
    leftover = []
    for row in rows:
        city = row.get("City")
        if city in buckets:
            buckets[city].append(row)
        else:
            leftover.append(row)
    picked = []
    while len(picked) < limit:
        moved = False
        for city in cities:
            if buckets[city] and len(picked) < limit:
                picked.append(buckets[city].pop(0))
                moved = True
        if not moved:
            break
    for row in leftover:
        if len(picked) >= limit:
            break
        picked.append(row)
    return picked


def spread_keep(rows, existing, limit, cities):
    """Keep earlier rows, then fill the rest round-robin across cities."""
    kept, seen = [], set()
    for row in existing:
        key = row.get("Lead_Key")
        if key and key not in seen:
            kept.append(row)
            seen.add(key)
    fresh = []
    for row in rows:
        key = row.get("Lead_Key")
        if key and key not in seen:
            fresh.append(row)
            seen.add(key)
    return kept + round_robin(fresh, max(0, limit - len(kept)), cities)


def run(plan, args):
    cover = cover_all_cities(plan)
    cities = plan_cities(plan)
    existing = [lead for lead in load_existing(plan.output) if qualifies(lead, plan)][:plan.max_results]
    book = LeadBook(existing)
    before = len(book.rows)
    scraper = load_scraper()
    ensure_engine(scraper)
    if len(plan.queries) >= 10:
        print(f"Note: {len(plan.queries)} searches. Heavy use can get this IP temporarily rate-limited "
              "by Google; --proxy helps.")
    if cover:
        print(f"Note: searching all {len(cities)} cities, then keeping {plan.max_results} leads spread across them.")
    groups = batches(plan.queries)
    target, incomplete, streak, code = plan.output, 0, 0, 0
    if before >= plan.max_results:
        saved = save(target, book.rows)
        print(f"Reached {plan.max_results} leads with email and phone.")
        print(f"\nExisting rows: {before} | added: 0 | duplicates skipped: 0 | qualified: {before}/{plan.max_results} | total: {before}")
        print(f"Output: {saved}")
        return 0
    try:
        for i, batch in enumerate(groups, 1):
            print(f"\n[{i}/{len(groups)}] {batch[0].city}, {batch[0].country['name']}: {len(batch)} queries")
            rows, ok, blocked = scrape_batch(scraper, batch, args)
            incomplete += not ok
            streak = streak + 1 if not ok and not rows else 0
            pairs = select_rows(scraper, rows, batch)
            try:
                enrich(scraper, pairs, book, plan.fields)
            finally:  # keep this batch even if interrupted during enrichment
                if pairs:
                    loaded = [lead for lead in load_existing(target) if qualifies(lead, plan)]
                    fresh = LeadBook(loaded if cover else loaded[:plan.max_results])
                    room = 10**9 if cover else max(0, plan.max_results - qualified_count(fresh.rows, plan))
                    ready, added_now = [], 0
                    for r, q in pairs:
                        lead = to_lead(r, q, plan.fields)
                        if not qualifies(lead, plan):
                            continue
                        if fresh.find(lead) is not None:
                            ready.append(lead)
                            continue
                        if added_now < room:
                            ready.append(lead)
                            added_now += 1
                    fresh.merge(ready)
                    changed = bool(fresh.added or fresh.duplicates)
                    fresh.added += book.added
                    fresh.duplicates += book.duplicates
                    fresh.unkeyed += book.unkeyed
                    book = fresh
                    if changed:
                        saved = save(target, book.rows)
                        if saved != target:
                            print(f"{target} is locked (open in Excel?). Saving to {saved} instead.")
                            target, code = saved, 1
            if not cover and qualified_count(book.rows, plan) >= plan.max_results:
                print(f"Reached {plan.max_results} leads with email and phone.")
                break
            if blocked:
                print("Stopped: Google is rate-limiting this IP. Wait before running again.")
                break
            if streak >= 3:
                print("Stopped after 3 failed cities in a row.")
                break
    except KeyboardInterrupt:
        print("\nInterrupted. Finished results are saved.")
        code = 130
    if cover:
        book.rows = spread_keep(book.rows, existing, plan.max_results, cities)
        if book.rows:
            saved = save(target, book.rows)
            if saved != target:
                print(f"{target} is locked (open in Excel?). Saving to {saved} instead.")
                target, code = saved, 1
        if qualified_count(book.rows, plan) >= plan.max_results:
            print(f"Reached {plan.max_results} leads with email and phone.")
    have = qualified_count(book.rows, plan)
    added = max(0, have - before)
    print(f"\nExisting rows: {before} | added: {added} | duplicates skipped: {book.duplicates}"
          + (f" | no usable key: {book.unkeyed}" if book.unkeyed else "")
          + f" | qualified: {have}/{plan.max_results} | total: {len(book.rows)}")
    if have < plan.max_results:
        print(f"Stopped with {have} of {plan.max_results}: remaining cities did not yield more leads with email and phone.")
    if os.path.exists(target):
        print(f"Output: {target}")
    else:
        print("No leads found; no file written.")
    if incomplete:
        print(f"Incomplete: {incomplete} of {len(groups)} cities failed or stopped early.")
        code = code or 1
    return code


# ── CLI ───────────────────────────────────────────────────────────────────────

def show_plan(plan, args):
    loaded = load_existing(plan.output)
    existing = min(plan.max_results, qualified_count(loaded, plan))
    print("DRY RUN - nothing will be scraped or written\n")
    print("Config")
    for k, v in [("Input", plan.input_path), ("Project_Name", plan.project or "-"),
                 ("Output", f"{plan.output} ({'append to %d rows' % existing if os.path.exists(plan.output) else 'new file'})"),
                 ("Country", ", ".join(plan.countries)), ("Cities", ", ".join(plan.cities)),
                 ("Categories", ", ".join(plan.categories)), ("Sources", ", ".join(plan.sources)),
                 ("Fields", ", ".join(plan.fields)),
                 ("Require_Email", str(plan.require_email).lower()),
                 ("Require_Phone_WhatsApp", str(plan.require_phone).lower()),
                 ("Max_Results", f"{plan.max_results} total with email and phone")]:
        print(f"  {k:<13} {v}")
    for n in plan.notes:
        print(f"  ! {n}")
    stop = (f"searches every city, then keeps {plan.max_results} qualified leads spread across them"
            if cover_all_cities(plan) else f"run stops at {plan.max_results} qualified leads")
    print(f"\nQueries ({len(plan.queries)}; {stop})")
    for i, q in enumerate(plan.queries, 1):
        print(f"  {i:>3}. [{q.source}] {q.text}")
    if len(plan.queries) > args.max_queries:
        print(f"  ! Over the --max-queries limit of {args.max_queries}; a live run would stop here.")
    print("\nSchema")
    print("  " + " | ".join(COLUMNS))
    print("  Lead_Key: 1) Phone_WhatsApp  2) business_name|city  3) website or social link")
    print(f"  Missing values become {NA} only after deduplication.")


def bounded(lo, hi):
    def conv(v):
        try:
            n = int(v)
        except ValueError:
            n = lo - 1
        if not lo <= n <= hi:
            raise argparse.ArgumentTypeError(f"must be a whole number from {lo} to {hi}")
        return n
    return conv


def parser():
    ap = argparse.ArgumentParser(description="Build a deduplicated Sikkabook leads workbook.")
    ap.add_argument("--input", "-i", required=True, help="input/input_ghana.txt or input/input_global.txt")
    ap.add_argument("--category", action="append", help="override categories (repeatable or comma-separated)")
    ap.add_argument("--country", action="append", help="override countries, or GLOBAL")
    ap.add_argument("--city", action="append", help="override cities, or ALL")
    ap.add_argument("--max-results", type=bounded(1, MAX_RESULTS_LIMIT), help="total qualified leads for the run")
    ap.add_argument("--project-name", help="override Project_Name")
    ap.add_argument("--output", "-o", help="explicit .xlsx path instead of output/{Project_Name}_leads.xlsx")
    ap.add_argument("--prompt", action="store_true", help="ask for RUNTIME_OVERRIDE values not given as flags")
    ap.add_argument("--dry-run", action="store_true", help="show config, queries and schema, then exit")
    ap.add_argument("--preset-cities", type=bounded(1, 50), default=5, help="cities used for City=ALL (default 5)")
    ap.add_argument("--preset-countries", type=bounded(1, len(GLOBAL_PRESET)), default=10,
                    help="cities used for Country=GLOBAL (default 10)")
    ap.add_argument("--max-queries", type=bounded(1, 5000), default=DEFAULT_MAX_QUERIES,
                    help=f"refuse larger live runs (default {DEFAULT_MAX_QUERIES})")
    ap.add_argument("--lang", default="en", help="2-letter Google language (default en)")
    ap.add_argument("--max-time", type=bounded(1, 86400), help="seconds allowed per city")
    ap.add_argument("--proxy", action="append", help="proxy URL passed to the scraper (repeatable)")
    return ap


def ask(text):
    try:
        return input(text)
    except EOFError:
        return ""


def main(argv=None):
    ap = parser()
    args = ap.parse_args(argv)
    if not re.fullmatch(r"[A-Za-z]{2}", args.lang):
        ap.error("--lang must be a 2-letter code")
    for attr in ("category", "country", "city"):
        if getattr(args, attr) and not split_list(getattr(args, attr)):
            ap.error(f"--{attr} is empty")
    try:
        # Opt-in: agent shells can look like a terminal, and an automatic prompt would hang there.
        plan = build_plan(args, ask if args.prompt else None)
        if args.dry_run:
            show_plan(plan, args)
            return 0
        if len(plan.queries) > args.max_queries:
            raise ConfigError(f"{len(plan.queries)} queries exceed --max-queries {args.max_queries}. "
                              "Narrow the input or raise the limit.")
        for n in plan.notes:
            print(f"Note: {n}")
        return run(plan, args)
    except ConfigError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    sys.exit(main())
