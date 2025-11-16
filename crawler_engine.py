# -*- coding: utf-8 -*-
"""
Domain & E-Mail Mega-Combiner v1.1 (Batch-Mode)
-----------------------------------------------
Erst **alle Domains sammeln**, DANN für jede Domain E-Mails crawlen.
Bewährte Logik aus Domain Finder V3.0 und E-Mail-Checker V2.1 bleibt erhalten.

Output (CSV/XLSX):
  1) Domain
  2) Wichtigster Link
  3) Wichtigste E-Mail-Adresse

Dateiname basiert auf den Keywords.

Nutzung (Beispiel):
    python domain_email_mega_batch.py --keywords "Agentur, Werbung, Full Stack Developer, Stuttgart" --min-comb 2 --max-results 50
"""
from __future__ import annotations

import argparse
import csv
import itertools
import os
import random
import time
import re
import requests
import datetime
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning
from urllib.parse import urlparse, parse_qs, urljoin, urldefrag, urlunparse
from typing import List, Tuple, Set, Dict, Optional

from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    from openpyxl import Workbook
except ImportError:
    Workbook = None

# ---- DDG Library Fallback ----
DDGS = None
try:
    from ddgs import DDGS  # type: ignore
except ImportError:
    try:
        from duckduckgo_search import DDGS  # type: ignore
    except ImportError:
        DDGS = None

# =============================================================================
# Gemeinsame Utils (aus Domain Finder 3.0)
# =============================================================================

DEFAULT_REGION = "de-de"
DEFAULT_SAFESEARCH = "off"

EXCLUDE_DOMAINS: set[str] = {
    "github.com",
    "gitlab.com",
    "facebook.com",
    "instagram.com",
    "youtube.com",
    "x.com",
    "twitter.com",
    "linkedin.com",
    "pinterest.com",
    "wikipedia.org",
    "reddit.com",
    "tiktok.com",
    "werbeagentur.de",
    "sortlist.de",
    "sortlist.com",
    "clutch.co",
    "goodfirms.co",
    "dasauge.de",
    "11880.com",
    "gelbeseiten.de",
    "yelp.de",
    "yelp.com",
    "cylex.de",
    "opendi.com",
    "opendi.de",
    "golocal.de",
    "yellowmap.de",
    "tripadvisor.de",
    "meinestadt.de",
    "werkenntdenbesten.de",
    "hotfrog.de",
    "amazon.com",
    "amazon.de",
    "ebay.com",
    "ebay.de",
    "idealo.de",
    "telefonbuch.de",
    "check24.de",
    "stebstone.com",
    "xing.com",
    "indeed.com",
    "bebee.com",
    "hetzner.de",
    "gitlab.metager.de",
    "shop.spreadshirt.de",
    "wecanhelp.de",
    "shop.spreadshirt.de",
    "workwise.io",
    "wecanhelp.de",
    "hetzner.com",
    "kununu.com",
    "dasoertliche.de",
    "tagblatt.de",
    "tagblatt-anzeiger.de",
    "dastelefonbuch.de",
    "yasni.de",
    "support.google.com",
    "discogs.com",
    "deezer.com",
    "arzt-auskunft.de",
    "lieferando.de",
    "subway.com",
}
STRIP_PREFIXES = ("www.", "m.", "de.", "en.")


def normalize_domain(netloc: str) -> str:
    d = (netloc or "").lower().strip()
    for p in STRIP_PREFIXES:
        if d.startswith(p):
            d = d[len(p) :]
    return d


def is_excluded_domain(domain: str) -> bool:
    d = normalize_domain(domain)
    if d in EXCLUDE_DOMAINS:
        return True
    return any(d.endswith("." + ex) for ex in EXCLUDE_DOMAINS)


def build_query(base_terms: tuple[str, ...]) -> str:
    return " ".join(base_terms).strip()


def safe_filename_from_keywords(keywords: str) -> str:
    base = re.sub(r"[^A-Za-z0-9]+", "-", keywords.strip())
    base = re.sub(r"-+", "-", base).strip("-")
    return base[:100]


def random_ua() -> str:
    return random.choice(
        [
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            "Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:125.0) Gecko/20100101 Firefox/125.0",
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_2) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.2 Safari/605.1.15",
        ]
    )


def safe_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "User-Agent": random_ua(),
            "Accept-Language": "de-DE,de;q=0.9,en;q=0.8",
            "Referer": "https://duckduckgo.com/",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        }
    )
    return s


# ----------------- DuckDuckGo -----------------
def ddg_text_search_lib(query: str, max_results: int, region: str, safesearch: str) -> list[dict]:
    results: list[dict] = []
    if DDGS is None:
        return results
    try:
        with DDGS() as ddgs:
            for item in ddgs.text(query, region=region, safesearch=safesearch, max_results=max_results):
                if not isinstance(item, dict):
                    continue
                href = item.get("href")
                title = item.get("title", "")
                if not href or not href.startswith("http"):
                    continue
                results.append({"title": title, "href": href})
    except Exception:
        return []
    return results


def decode_ddg_redirect(href: str) -> str | None:
    try:
        parsed = urlparse(href)
        if parsed.netloc and parsed.scheme in ("http", "https"):
            return href
        qs = parse_qs(parsed.query or "")
        return qs.get("uddg", [None])[0]
    except Exception:
        return None


def ddg_html_search(query: str, max_results: int, session: requests.Session | None = None) -> list[dict]:
    sess = session or safe_session()
    results: list[dict] = []
    per_page = 30
    pages = max(1, (max_results + per_page - 1) // per_page)
    for p in range(pages):
        params = {"q": query}
        if p > 0:
            params["s"] = str(p * per_page)
        try:
            resp = sess.get("https://duckduckgo.com/html/", params=params, timeout=20)
        except requests.RequestException:
            break
        if resp.status_code != 200 or not resp.text:
            break
        soup = BeautifulSoup(resp.text, "html.parser")
        added = 0
        for a in soup.select("a.result__a, a.result__url"):
            href = a.get("href")
            if not href:
                continue
            real = decode_ddg_redirect(href) or href
            if not real.startswith("http"):
                continue
            title = (a.get_text() or "").strip()
            results.append({"title": title, "href": real})
            added += 1
        if added < 3 and p == 0:
            break
        if len(results) >= max_results:
            break
        time.sleep(random.uniform(1.1, 2.2))
    return results[:max_results]


def ddg_text_search(query: str, max_results: int, region: str, safesearch: str) -> list[dict]:
    lib = ddg_text_search_lib(query, max_results, region, safesearch)
    if lib:
        return lib
    return ddg_html_search(query, max_results)


# ----------------- Startpage -----------------
def startpage_html_search(query: str, max_results: int, session: requests.Session | None = None) -> list[dict]:
    if max_results <= 0:
        return []
    sess = session or safe_session()
    results: list[dict] = []
    base = "https://www.startpage.com"
    url = f"{base}/sp/search"
    params = {"query": query}
    try:
        resp = sess.get(url, params=params, timeout=20)
        if resp.status_code != 200 or not resp.text:
            return results
        soup = BeautifulSoup(resp.text, "html.parser")
        anchors = soup.select('a.w-gl__result-title, a.result-title, h3 > a, a[href*="startpage.com/rd/"]')
        for a in anchors:
            href = a.get("href") or ""
            text = (a.get_text() or "").strip()
            if not href:
                continue
            real = href
            if "startpage.com" in (urlparse(href).netloc or ""):
                qs = parse_qs(urlparse(href).query or "")
                real = qs.get("url", [href])[0]
            if not real or not real.startswith("http"):
                continue
            results.append({"title": text, "href": real})
            if len(results) >= max_results:
                break
    except requests.RequestException:
        return results
    return results[:max_results]


# ----------------- Mojeek -----------------
def mojeek_html_search(query: str, max_results: int, session: requests.Session | None = None) -> list[dict]:
    if max_results <= 0:
        return []
    sess = session or safe_session()
    results: list[dict] = []
    url = "https://www.mojeek.com/search"
    params = {"q": query}
    try:
        resp = sess.get(url, params=params, timeout=20)
        if resp.status_code != 200 or not resp.text:
            return results
        soup = BeautifulSoup(resp.text, "html.parser")
        anchors = soup.select("a.result-title, h2 > a, a[href^='http']")
        for a in anchors:
            href = a.get("href") or ""
            text = (a.get_text() or "").strip()
            if not href.startswith("http"):
                continue
            if "mojeek.com" in (urlparse(href).netloc or ""):
                continue
            results.append({"title": text, "href": href})
            if len(results) >= max_results:
                break
    except requests.RequestException:
        return results
    return results[:max_results]


# ----------------- MetaGer -----------------
def metager_html_search(query: str, max_results: int, session: requests.Session | None = None) -> list[dict]:
    if max_results <= 0:
        return []
    sess = session or safe_session()
    results: list[dict] = []
    url = "https://metager.org/meta/meta.ger3"
    params = {"eingabe": query, "focus": "web"}
    try:
        resp = sess.get(url, params=params, timeout=20)
        if resp.status_code != 200 or not resp.text:
            return results
        soup = BeautifulSoup(resp.text, "html.parser")
        anchors = soup.select("a.result-link, h2 > a, a[href^='http']")
        for a in anchors:
            href = a.get("href") or ""
            text = (a.get_text() or "").strip()
            if not href.startswith("http"):
                continue
            if "metager.org" in (urlparse(href).netloc or ""):
                qs = parse_qs(urlparse(href).query or "")
                real = qs.get("url", [href])[0]
            else:
                real = href
            if not real.startswith("http"):
                continue
            results.append({"title": text, "href": real})
            if len(results) >= max_results:
                break
    except requests.RequestException:
        return results
    return results[:max_results]


# ----------------- Aggregator -----------------
def multi_engine_search(query: str, max_results: int, region: str, safesearch: str) -> list[dict]:
    combined: list[dict] = []
    seen_hrefs: set[str] = set()

    def add_unique(items: list[dict]) -> None:
        for it in items:
            href = it.get("href", "")
            if not href or href in seen_hrefs:
                continue
            seen_hrefs.add(href)
            combined.append(it)

    try:
        ddg_items = ddg_text_search(query, max_results=max_results, region=region, safesearch=safesearch)
    except Exception:
        ddg_items = []
    add_unique(ddg_items)

    try:
        sp_items = startpage_html_search(query, max_results=max_results)
    except Exception:
        sp_items = []
    add_unique(sp_items)

    try:
        mj_items = mojeek_html_search(query, max_results=max_results)
    except Exception:
        mj_items = []
    add_unique(mj_items)

    try:
        mg_items = metager_html_search(query, max_results=max_results)
    except Exception:
        mg_items = []
    add_unique(mg_items)

    return combined


# =============================================================================
# E-Mail Crawler (aus e-mail-checker_V2.1) — Kernlogik übernommen
# =============================================================================
import warnings

warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

MAX_PAGES_PER_DOMAIN = 100
MAX_DEPTH = 2
MAX_LINKS_PER_PAGE = 20
REQUEST_TIMEOUT = 15
SLEEP_BETWEEN_REQUESTS = 0.0

MAX_PER_DOMAIN_OUTPUT = 1
EARLY_STOP_PREFERRED_GOAL = 2

FALLBACK_MIN_ONE = True
FALLBACK_PREFIX_ORDER = ["info", "kontakt", "support", "hello", "office", "mail", "home"]

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; EmailFinder/2.1; +https://example.local)"}

SKIP_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".png",
    ".gif",
    ".webp",
    ".svg",
    ".pdf",
    ".zip",
    ".rar",
    ".7z",
    ".gz",
    ".tar",
    ".mp3",
    ".mp4",
    ".avi",
    ".mov",
    ".wmv",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".ics",
    ".woff",
    ".woff2",
    ".ttf",
    ".eot",
    ".ico",
}

PREFERRED_PREFIXES: List[str] = [
    # "jobs",
    # "job",
    # "bewerbungen",
    # "bewerbung",
    # "karriere",
    # "career",
    # "careers",
    # "hr",
    # "humanresources",
    # "personal",
    # "recruiting",
    # "recruitment",
    # "talent",
    # "people",
    # "apply",
    # "arbeiten",
    # "arbeit",
    # "stellen",
    # "stelle",
    # "join",
    # "joinus",
    # "hello",
    # "hallo",
    "info",
    "office",
    "mail",
    "kontakt",
    "contact",
    # "it",
    "admin",
    "support",
    "service",
    # "team",
    # "sales",
    # "marketing",
    # "presse",
]

PRIORITY_URL_KEYWORDS = [
    # "jobs",
    # "karriere",
    # "career",
    # "bewerb",
    # "stellen",
    "join",
    "team",
    "kontakt",
    "contact",
    "impressum",
    "about",
    "unternehmen",
    "ueber-uns",
    "uber-uns",
    "privacy",
    "datenschutz",
    "imprint",
]

EMAIL_REGEX = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")


def same_domain(url: str, domain: str) -> bool:
    try:
        host = urlparse(url).netloc.lower()
        return host.endswith(domain.lower())
    except Exception:
        return False


def is_skippable(url: str) -> bool:
    path = urlparse(url).path.lower()
    for ext in SKIP_EXTENSIONS:
        if path.endswith(ext):
            return True
    return False


def looks_like_xml(text: str) -> bool:
    if not text:
        return False
    head = text.lstrip()[:512].lower()
    return head.startswith("<?xml") or "<urlset" in head or "<rss" in head or "<feed" in head or "<sitemapindex" in head


def normalize_url(u: str) -> str:
    try:
        u, _ = urldefrag(u)
        p = urlparse(u)
        p = p._replace(query="")
        return urlunparse(p)
    except Exception:
        return u


def safe_urljoin(base_url: str, href: str) -> Optional[str]:
    if not href:
        return None
    href = href.strip()
    if href.startswith(("#", "mailto:", "tel:", "javascript:", "data:", "blob:")):
        return None
    try:
        abs_url = urljoin(base_url, href)
        abs_url = normalize_url(abs_url)
        p = urlparse(abs_url)
        if p.scheme not in ("http", "https"):
            return None
        if not p.netloc or "[" in p.netloc or "]" in p.netloc:
            return None
        if is_skippable(abs_url):
            return None
        return abs_url
    except Exception:
        return None


def get_links(base_url: str, html: str) -> List[Tuple[str, bool]]:
    out: List[Tuple[str, bool]] = []

    def add(u: Optional[str]):
        if not u:
            return
        lu = u.lower()
        is_prio = any(k in lu for k in PRIORITY_URL_KEYWORDS)
        out.append((u, is_prio))

    try:
        if looks_like_xml(html):
            soup = BeautifulSoup(html, "xml")
            for tag in soup.find_all(["loc", "link", "a"]):
                href = (tag.text if tag.name in ("loc", "link") else tag.get("href", "")).strip()
                add(safe_urljoin(base_url, href))
        else:
            soup = BeautifulSoup(html, "html.parser")
            for a in soup.find_all("a", href=True):
                add(safe_urljoin(base_url, a.get("href", "").strip()))
    except Exception:
        for m in re.finditer(r"href=[\"\']([^\"\']+)[\"\']", html or "", re.I):
            add(safe_urljoin(base_url, m.group(1).strip()))

    out = list({u: pr for u, pr in out}.items())
    out.sort(key=lambda kv: (not kv[1], kv[0]))
    return [(u, pr) for u, pr in out[:MAX_LINKS_PER_PAGE]]


def extract_emails(html: str) -> Set[str]:
    return set(EMAIL_REGEX.findall(html or ""))


class DomainCrawler:
    def __init__(self, domain: str):
        self.domain = domain
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.best_seen_url: Optional[str] = None

    def fetch(self, url: str):
        try:
            r = self.session.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True)
            if r.status_code >= 400:
                return url, ""
            r.encoding = r.apparent_encoding or r.encoding
            return r.url, (r.text or "")
        except requests.RequestException:
            return url, ""

    def maybe_update_best(self, url: str):
        if not url:
            return
        if self.best_seen_url is None:
            self.best_seen_url = url
        else:

            def s(u: str) -> int:
                lu2 = (u or "").lower()
                for i, kw in enumerate(PRIORITY_URL_KEYWORDS):
                    if kw in lu2:
                        return i
                return 999_999

            if s(url) < s(self.best_seen_url):
                self.best_seen_url = url

    def crawl(self, max_per_domain_output: int = 2, preferred_goal: int = 2) -> List[Tuple[str, str, str]]:
        found_urls_by_email: Dict[str, Set[str]] = {}
        visited: Set[str] = set()
        import queue

        prio_q: queue.Queue = queue.Queue()
        norm_q: queue.Queue = queue.Queue()

        def build_start_urls(domain: str) -> List[str]:
            seeds = [f"https://{domain}/", f"http://{domain}/"]
            prios = [
                "jobs",
                "karriere",
                "career",
                "careers",
                "kontakt",
                "contact",
                "impressum",
                "about",
                "unternehmen",
                "ueber-uns",
                "uber-uns",
                "privacy",
                "datenschutz",
                "stellen",
                "join",
                "team",
            ]
            for base in [f"https://{domain}", f"http://{domain}"]:
                for p in prios:
                    seeds.append(f"{base}/{p}")
            return seeds

        seeds = build_start_urls(self.domain)
        for s in seeds:
            (prio_q if any(k in s.lower() for k in PRIORITY_URL_KEYWORDS) else norm_q).put((s, 0))

        pages = 0
        preferred_count = 0

        def pop_next():
            if not prio_q.empty():
                return prio_q.get()
            if not norm_q.empty():
                return norm_q.get()
            return None

        while pages < MAX_PAGES_PER_DOMAIN:
            nxt = pop_next()
            if nxt is None:
                break
            url, depth = nxt
            if url in visited or depth > MAX_DEPTH:
                continue
            visited.add(url)

            if not same_domain(url, self.domain) or is_skippable(url):
                continue

            real_url, html = self.fetch(url)
            pages += 1
            if SLEEP_BETWEEN_REQUESTS:
                time.sleep(SLEEP_BETWEEN_REQUESTS)

            if not html:
                continue

            self.maybe_update_best(real_url)

            for e in extract_emails(html):
                was_new = e not in found_urls_by_email
                found_urls_by_email.setdefault(e, set()).add(real_url)
                if was_new:
                    prefix = e.split("@", 1)[0].lower()
                    if prefix in PREFERRED_PREFIXES:
                        preferred_count += 1

            if len(found_urls_by_email) >= max_per_domain_output and preferred_count >= min(
                preferred_goal, max_per_domain_output
            ):
                break

            if depth < MAX_DEPTH:
                for nurl, is_prio in get_links(real_url, html):
                    if nurl not in visited and same_domain(nurl, self.domain) and not is_skippable(nurl):
                        (prio_q if is_prio else norm_q).put((nurl, depth + 1))

        rows = []

        def url_rank(u: str) -> int:
            lu = (u or "").lower()
            for i, kw in enumerate(PRIORITY_URL_KEYWORDS):
                if kw in lu:
                    return i
            return 999_999

        for email, urls in found_urls_by_email.items():
            best = (
                sorted(set(urls), key=lambda u: (url_rank(u), len(u)))[0]
                if urls
                else (self.best_seen_url or f"https://{self.domain}/")
            )
            rows.append((self.domain, email, best))

        if not rows and FALLBACK_MIN_ONE:
            fallback_url = self.best_seen_url or f"https://{self.domain}/"
            for px in FALLBACK_PREFIX_ORDER:
                rows.append((self.domain, f"{px}@{self.domain}", fallback_url))
                break
        return rows


def prefix_rank(prefix: str) -> int:
    prefix = (prefix or "").lower()
    try:
        return PREFERRED_PREFIXES.index(prefix)
    except ValueError:
        return 10_000_000


def choose_best_email(rows: List[Tuple[str, str, str]]) -> Tuple[str, str]:
    if not rows:
        return ("", "")

    def url_rank(u: str) -> int:
        lu = (u or "").lower()
        for i, kw in enumerate(PRIORITY_URL_KEYWORDS):
            if kw in lu:
                return i
        return 999_999

    ranked = sorted(rows, key=lambda r: (prefix_rank(r[1].split("@", 1)[0]), url_rank(r[2]), len(r[2] or ""), r[1]))
    best = ranked[0]
    return best[1], best[2]


# ----------------- CLI / Prompts -----------------
def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        add_help=False, prefix_chars="-/", description="Domain+E-Mail Kombi Batch (alle Domains, dann Mailcrawl)"
    )
    p.add_argument("/?", action="help", help="Zeige Hilfe an.")
    p.add_argument("-h", "--help", action="help", help="Zeige Hilfe an.")
    p.add_argument("--keywords", type=str, required=False)
    p.add_argument("--min-comb", type=int, default=2)
    p.add_argument("--max-results", type=int, default=100)
    p.add_argument("--region", type=str, default=DEFAULT_REGION)
    p.add_argument("--safesearch", type=str, default=DEFAULT_SAFESEARCH, choices=["off", "moderate", "strict"])
    p.add_argument("--workers", type=int, default=6, help="Parallel crawls für E-Mails (Batch-Phase)")
    return p.parse_args()


def prompt_if_missing(args: argparse.Namespace) -> argparse.Namespace:
    def ask(t: str, d: str = "") -> str:
        try:
            s = input(f"{t} [{d}]: ").strip()
        except EOFError:
            s = ""
        return s or d

    def ask_int(t: str, d: int) -> int:
        while True:
            s = ask(t, str(d))
            try:
                return int(s)
            except ValueError:
                print("Bitte Zahl eingeben.")

    if not getattr(args, "keywords", None):
        kw_raw = ask("Keywords kommasepariert (z.B. Agentur, Full Stack Developer, Stuttgart)", "")
        args.keywords = kw_raw or ""
    args.min_comb = ask_int("Minimale Kombinationsgröße", getattr(args, "min_comb", 2))
    args.max_results = ask_int("Maximale Ergebnisse pro Query (pro Engine!)", getattr(args, "max_results", 100))
    return args


def run_batch(
    keywords: list[str], min_comb: int, max_results_per_engine: int, region: str, safesearch: str, workers: int
) -> None:
    # Keywords wie Domain Finder
    raw = keywords[0] if len(keywords) == 1 else ""
    if raw and "," in raw:
        reader = csv.reader([raw], skipinitialspace=True)
        terms = [t.strip() for row in reader for t in row if t and t.strip()]
    else:
        terms = [k.strip() for k in keywords if k and k.strip()]
    if len(terms) < min_comb:
        raise ValueError("Zu wenige Keywords.")

    # 1) Domains sammeln
    domains: Dict[str, str] = {}  # domain -> erster/Original-Link
    combos: list[tuple[str, ...]] = []
    for r in range(min_comb, len(terms) + 1):
        combos.extend(itertools.combinations(terms, r))

    print(f"Starte {len(combos)} Such-Queries (multi-engine, pro Engine bis zu {max_results_per_engine} Treffer)…\n")
    print("——————————————————————————————————————————————————————————————————————————————————————————————————————")
    for combo in combos:
        query = build_query(combo)
        print(f'  -> Suche: "{query}"')
        items = multi_engine_search(query, max_results=max_results_per_engine, region=region, safesearch=safesearch)

        found_this_query = 0
        for it in items:
            href = it["href"]
            netloc = urlparse(href).netloc
            domain = normalize_domain(netloc)
            if not domain or is_excluded_domain(domain):
                continue
            if domain not in domains:
                domains[domain] = href
                found_this_query += 1
                print(f"[DOMAIN FOUND] {domain}  <{href}>")
        print(
            f"     Raw-Treffer: {len(items)} | Neu-Domains (diese Query): {found_this_query} | Gesamt-Domains: {len(domains)}\n"
        )
        time.sleep(random.uniform(1.1, 2.2))

    # 2) Batch: für alle Domains E-Mails crawlen (parallel einstellbar)
    print(f"Starte Mail-Crawl für {len(domains)} Domains (workers={workers}) …")
    print("——————————————————————————————————————————————————————————————————————————————————————————————————————")
    combined_rows: List[Tuple[str, str, str]] = []  # (Domain, Wichtigster Link, Wichtigste E-Mail)

    def process(item):
        domain, href = item
        try:
            crawler = DomainCrawler(domain)
            rows = crawler.crawl(max_per_domain_output=MAX_PER_DOMAIN_OUTPUT, preferred_goal=EARLY_STOP_PREFERRED_GOAL)
            best_email, best_link = choose_best_email(rows)
            if not best_link:
                best_link = href
            if not best_email:
                best_email = f"info@{domain}"
            print(f"[MAIL FOUND] {domain} -> {best_email} | {best_link}")
            return (domain, best_link, best_email)
        except Exception as e:
            print(f"[WARN] Mail-Crawl für {domain} fehlgeschlagen: {e}")
            return (domain, href, f"info@{domain}")

    items = list(domains.items())
    if workers <= 1:
        for item in items:
            combined_rows.append(process(item))
    else:
        with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
            futs = {ex.submit(process, it): it for it in items}
            for fut in as_completed(futs):
                combined_rows.append(fut.result())

    # ----------------- Outputs -----------------
    out_dir = "output"
    os.makedirs(out_dir, exist_ok=True)
    keyword_name = safe_filename_from_keywords(raw or "-".join(terms))

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_xlsx = os.path.join(out_dir, f"E-MAILS--{keyword_name}--{timestamp}.xlsx")
    out_csv = os.path.join(out_dir, f"E-MAILS--{keyword_name}--{timestamp}.csv")

    with open(out_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Domain", "Wichtigster Link", "Wichtigste E-Mail-Adresse"])
        for d, link, mail in sorted(combined_rows, key=lambda r: r[0]):
            w.writerow([d, link, mail])

    if Workbook:
        wb = Workbook()
        ws = wb.active
        ws.title = "Domains+E-Mails"
        ws.append(["Domain", "Wichtigster Link", "Wichtigste E-Mail-Adresse"])
        for d, link, mail in sorted(combined_rows, key=lambda r: r[0]):
            ws.append([d, link, mail])
            link_cell = ws.cell(row=ws.max_row, column=2)
            link_cell.hyperlink = link
            link_cell.style = "Hyperlink"
        wb.save(out_xlsx)

    print(f"[OK] Kombinierte Dateien geschrieben:")
    print(f"     - {out_csv}")
    if Workbook:
        print(f"     - {out_xlsx}")

    # Domains-Only (Kompatibilität)
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_only_csv = os.path.join(out_dir, f"DOMAINS--{keyword_name}--{timestamp}.csv")
    out_only_xlsx = os.path.join(out_dir, f"DOMAINS--{keyword_name}--{timestamp}.xlsx")
    with open(out_only_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for d in sorted(domains.keys()):
            w.writerow([d])
    if Workbook:
        wb = Workbook()
        ws = wb.active
        ws.title = "Domains"
        ws.append(["Domain", "Original-Link"])
        for d in sorted(domains.keys()):
            link = domains[d]
            ws.append([d, link])
            cell = ws.cell(row=ws.max_row, column=2)
            cell.hyperlink = link
            cell.style = "Hyperlink"
        wb.save(out_only_xlsx)
    print("——————————————————————————————————————————————————————————————————————————————————————————————————————")
    print(f"Domains-Only Dateien ebenfalls gespeichert in {out_dir}")


# ----------------- Main -----------------
if __name__ == "__main__":
    args = parse_args()
    if not args.keywords:
        args = prompt_if_missing(args)
    kw_list = [args.keywords] if isinstance(args.keywords, str) else args.keywords
    run_batch(
        keywords=kw_list,
        min_comb=args.min_comb,
        max_results_per_engine=args.max_results,
        region=args.region,
        safesearch=args.safesearch,
        workers=args.workers,
    )
