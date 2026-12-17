from __future__ import annotations

import json
import os
import re
import time
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import quote_plus, urlsplit, urlunsplit, parse_qs
from zoneinfo import ZoneInfo

import feedparser
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
CONFIG = json.loads((ROOT / "config/search_terms.json").read_text(encoding="utf-8"))
TZ = ZoneInfo("Europe/Istanbul")
NOW = datetime.now(TZ)
CUTOFF = NOW - timedelta(hours=CONFIG["lookback_hours"])
REPORT_DIR = ROOT / "reports"
REPORT_DIR.mkdir(exist_ok=True)
HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; IstanbulJobReport/1.0; +https://github.com/cenkyilmaz687-coder/is-arama-robotu)",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}
SESSION = requests.Session()
SESSION.headers.update(HEADERS)
MAX_PAGES_PER_PLATFORM = 100
REQUEST_TIMEOUT = 12

def canonical_url(url: str) -> str:
    parts = urlsplit(url)
    return urlunsplit((parts.scheme, parts.netloc.lower(), parts.path.rstrip("/"), "", ""))

def parse_posted_datetime(value):
    if not value:
        return None
    raw = str(value).strip()
    # Date-only values are valid publication dates; represent them at local midnight.
    parsed = None
    try:
        parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
    except ValueError:
        for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y",
                    "%d %B %Y", "%d %b %Y"):
            try:
                parsed = datetime.strptime(raw, fmt)
                break
            except ValueError:
                continue
        if parsed is None:
            tr_months = {
                "ocak": "January", "şubat": "February", "mart": "March",
                "nisan": "April", "mayıs": "May", "haziran": "June",
                "temmuz": "July", "ağustos": "August", "eylül": "September",
                "ekim": "October", "kasım": "November", "aralık": "December",
            }
            translated = raw.casefold()
            for tr, en in tr_months.items():
                translated = re.sub(rf"\b{tr}\b", en, translated)
            for fmt in ("%d %B %Y", "%d %b %Y"):
                try:
                    parsed = datetime.strptime(translated, fmt)
                    break
                except ValueError:
                    continue
        if parsed is None:
            return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=TZ)
    return parsed.astimezone(TZ)

def jsonld_jobposting(soup):
    found = []
    def walk(node):
        if isinstance(node, dict):
            typ = node.get("@type", [])
            types = [typ] if isinstance(typ, str) else typ
            if "JobPosting" in types:
                found.append(node)
            for value in node.values():
                walk(value)
        elif isinstance(node, list):
            for value in node:
                walk(value)
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            walk(json.loads(script.string or script.get_text()))
        except (ValueError, TypeError):
            continue
    return found[0] if found else None

def normalize_text(value: str) -> str:
    value = str(value or "").casefold().translate(str.maketrans({"ı":"i","ç":"c","ğ":"g","ö":"o","ş":"s","ü":"u"}))
    value = re.sub(r"[^a-z0-9çğıöşü\s]", " ", value)
    return re.sub(r"\s+", " ", value).strip()

def title_matches_target(title: str) -> bool:
    """Broad CV-aligned title matching; avoid requiring exact configured title wording."""
    normalized = normalize_text(title)
    aliases = (
        "satis sonrasi", "after sales", "after-sales",
        "garanti", "warranty", "yedek parca", "spare parts",
        "servis planlama", "service planning", "servis operasyon",
        "service operations", "teknik servis", "teknik destek",
        "technical support", "teknik musteri", "musteri hizmet",
        "musteri temsilci", "musteri danisman", "customer service",
        "customer support", "cagri merkezi", "call center",
        "gelen cagri", "inbound", "crm", "musteri iliskileri",
        "bakim sozlesme", "maintenance contract", "satis destek",
        "sales support", "teklif uzman", "teklif operasyon",
        "servis danisman", "servis kabul", "atolye planlama",
        "tahsilat uzman", "cari hesap", "alacak takip",
        "parca satis", "parca operasyon", "parca planlama",
    )
    if any(alias in normalized for alias in aliases):
        return True
    roles = [normalize_text(x) for x in CONFIG["roles"]]
    return any(role in normalized for role in roles if len(role) > 5)

def looks_like_job_page(soup, job, candidate_title: str) -> bool:
    h1 = soup.find("h1")
    page_title = str(job.get("title") or "") if job else (h1.get_text(" ", strip=True) if h1 else candidate_title)
    if "is ilanlari" in normalize_text(page_title):
        return False
    if page_title and not title_matches_target(page_title):
        return False
    if not page_title and not title_matches_target(candidate_title):
        return False
    if job:
        return True
    text = normalize_text(soup.get_text(" ", strip=True))
    markers = (
        "basvuru", "is tanimi", "aranan nitelikler", "is ilan", "pozisyon",
        "calisma sekli", "aday", "cv gonder", "ise alim", "gorev ve sorumluluk",
        "apply", "job description", "qualifications", "employment"
    )
    return sum(1 for marker in markers if marker in text) >= 1

def extract_job_page(url: str, candidate_title: str = ""):
    response = SESSION.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True)
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    job = jsonld_jobposting(soup)
    if not looks_like_job_page(soup, job, candidate_title):
        return {
            "is_job": False, "posted": None,
            "evidence": "Sayfa gerçek iş ilanı olarak doğrulanamadı",
            "title": "", "company": "", "district": "", "final_url": response.url,
        }

    candidates = []
    if job:
        for key in ("datePosted", "datePublished"):
            value = job.get(key)
            if value:
                candidates.append((value, f"JSON-LD JobPosting.{key}"))

    meta_names = {
        "dateposted", "date-posted", "date_published", "datepublished",
        "publishdate", "publish-date", "datecreated", "pubdate",
        "dc.date.issued", "parsely-pub-date",
    }
    for element in soup.find_all("meta"):
        key = (element.get("itemprop") or element.get("name") or
               element.get("property") or "").strip().lower()
        if key in meta_names:
            value = element.get("content") or element.get("datetime")
            if value:
                candidates.append((value, f"meta:{key}"))

    for element in soup.find_all("time"):
        value = element.get("datetime") or element.get_text(" ", strip=True)
        if value:
            candidates.append((value, "HTML time element"))

    posted, evidence, posted_exact = None, "", False
    for value, source in candidates:
        parsed = parse_posted_datetime(value)
        if parsed:
            posted, evidence = parsed, source
            posted_exact = bool(re.search(r"(?:T|\s)\d{1,2}:\d{2}", str(value)))
            break

    if not posted:
        page_text = soup.get_text(" ", strip=True).lower()
        relative_patterns = [
            (r"\bbugün\b|\btoday\b", 0),
            (r"\bdün\b|\byesterday\b", 1),
        ]
        for pattern, days in relative_patterns:
            if re.search(pattern, page_text):
                posted = (NOW - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)
                evidence = "İlan sayfasındaki göreli tarih etiketi"
                break
        if not posted:
            match = re.search(r"\b(\d+)\s*(?:gün|day)s?\s*(?:önce|ago)\b", page_text)
            if match:
                days = int(match.group(1))
                posted = (NOW - timedelta(days=days)).replace(hour=0, minute=0, second=0, microsecond=0)
                evidence = "İlan sayfasındaki göreli tarih etiketi"

    title = str(job.get("title") or "") if job else ""
    company = ""
    district = ""
    if job:
        org = job.get("hiringOrganization") or {}
        if isinstance(org, dict):
            company = str(org.get("name") or "")
        location = job.get("jobLocation") or {}
        if isinstance(location, list):
            location = location[0] if location else {}
        if isinstance(location, dict):
            address = location.get("address") or {}
            if isinstance(address, dict):
                district = str(address.get("addressLocality") or "")
    if not title:
        h1 = soup.find("h1")
        title = h1.get_text(" ", strip=True) if h1 else candidate_title
    if not company:
        for selector in ['[itemprop="hiringOrganization"]', '[class*="company-name"]', '[class*="employer"]']:
            element = soup.select_one(selector)
            if element:
                company = element.get("content") or element.get_text(" ", strip=True)
                if company:
                    break
    return {
        "is_job": True, "posted": posted,
        "evidence": evidence or "İlan sayfasında yayın tarihi bulunamadı",
        "title": title, "company": company, "district": district,
        "final_url": response.url,
        "content": soup.get_text(" ", strip=True)[:6000],
        "posted_exact": posted_exact,
    }

def build_query(role: str, platform: dict) -> str:
    # Search grouped role families to keep public discovery fast.
    domain = platform["domain"]
    return f'site:{domain} ({role}) {CONFIG["location"]} iş ilanı'

ROLE_QUERY_GROUPS = [
    '"Satış Sonrası Hizmetleri" OR "Satış Sonrası Hizmetler Uzmanı" OR "After Sales"',
    '"Satış Sonrası Hizmetler Yetkilisi" OR "Satış Sonrası Hizmetler Sorumlusu"',
    '"Garanti Uzmanı" OR "Garanti İşlemleri Uzmanı" OR "Warranty Specialist"',
    '"Garanti Sorumlusu" OR "Garanti Takip" OR "Garanti Operasyon"',
    '"Yedek Parça Uzmanı" OR "Yedek Parça Sorumlusu" OR "Spare Parts"',
    '"Yedek Parça Satış" OR "Parça Operasyon" OR "Parça Planlama"',
    '"Servis Planlama Uzmanı" OR "Servis Planlama Sorumlusu" OR "Service Planning"',
    '"Servis Operasyonları Uzmanı" OR "Servis Operasyon Sorumlusu"',
    '"Teknik Servis Planlama" OR "Teknik Servis Operasyon"',
    '"Teknik Müşteri Hizmetleri" OR "Teknik Destek Uzmanı"',
    '"Müşteri Hizmetleri Uzmanı" OR "Müşteri Hizmetleri Yetkilisi"',
    '"Müşteri Temsilcisi" OR "Müşteri Danışmanı" OR "Customer Service"',
    '"Çağrı Merkezi Müşteri Temsilcisi" OR "Gelen Çağrı" OR "Inbound"',
    '"CRM Uzmanı" OR "CRM Yetkilisi" OR "Müşteri İlişkileri"',
    '"Bakım Sözleşmeleri Uzmanı" OR "Bakım Anlaşmaları" OR "Maintenance Contract"',
    '"Satış Destek Uzmanı" OR "Satış Operasyon Uzmanı"',
    '"Teknik Satış Destek" OR "Teklif Uzmanı" OR "Teklif Operasyon"',
    '"Tahsilat Uzmanı" OR "Cari Hesap Uzmanı" OR "Alacak Takip"',
    '"Servis Danışmanı" OR "Servis Kabul" OR "Atölye Planlama"',
    '"Operasyon Uzmanı" OR "Operasyon Yetkilisi" müşteri servis garanti yedek parça',
]

def candidate_belongs_to_platform(url: str, platform: dict) -> bool:
    parts = urlsplit(url)
    host = (parts.hostname or "").lower()
    allowed = platform["domain"].lower()
    if host != allowed and not host.endswith("." + allowed):
        return False
    path = parts.path.lower()
    if platform["name"] == "Secretcv":
        return bool(re.search(r"-is-ilanlari-\d+$", path))
    return any(path.startswith(prefix.lower()) for prefix in platform.get("job_path_prefixes", []))

def discover_duckduckgo(platform):
    # Secondary discovery path: DuckDuckGo HTML results, used when Bing RSS
    # returns no candidates for a source. No login or CAPTCHA bypass is used.
    roles = [
        '"Satış Sonrası Hizmetler" uzmanı',
        '"Garanti Uzmanı" OR "Garanti İşlemleri"',
        '"Yedek Parça Uzmanı" OR "Yedek Parça Sorumlusu"',
        '"Servis Planlama" OR "Servis Operasyonları"',
        '"Müşteri Hizmetleri Uzmanı" OR "Müşteri Temsilcisi"',
        '"Çağrı Merkezi Müşteri Temsilcisi" OR "CRM Uzmanı"',
    ]
    query = f'site:{platform["domain"]} ({" OR ".join(roles)}) İstanbul iş ilanı'
    response = SESSION.get(
        "https://html.duckduckgo.com/html/",
        params={"q": query},
        timeout=REQUEST_TIMEOUT,
    )
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    found = []
    for result in soup.select("a.result__a"):
        title = result.get_text(" ", strip=True)
        href = result.get("href", "")
        if "duckduckgo.com/l/?" in href:
            href = parse_qs(urlsplit(href).query).get("uddg", [href])[0]
        if not title or not href:
            continue
        if not candidate_belongs_to_platform(href, platform):
            continue
        if not title_matches_target(title):
            continue
        if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
            continue
        snippet_node = result.find_parent(class_="result")
        snippet = ""
        if snippet_node:
            node = snippet_node.select_one(".result__snippet")
            snippet = node.get_text(" ", strip=True) if node else ""
        found.append({"title": title, "link": href, "summary": snippet})
    return found


def slugify_tr(value: str) -> str:
    value = value.casefold().translate(str.maketrans({"ı":"i","ş":"s","ğ":"g","ü":"u","ö":"o","ç":"c"}))
    value = re.sub(r"[^a-z0-9]+", "-", value).strip("-")
    return value

def parse_listing_date(text: str):
    raw = normalize_text(text).replace("ü","u").replace("ö","o").replace("ş","s").replace("ç","c").replace("ğ","g")
    if re.search(r"\bbugun\b", raw):
        return NOW.replace(hour=0, minute=0, second=0, microsecond=0)
    if re.search(r"\bdun\b", raw):
        return (NOW - timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
    hours = re.search(r"\b(\d+)\s*(?:hours?|saat)\s*(?:ago|once)\b", raw)
    if hours:
        return NOW - timedelta(hours=int(hours.group(1)))
    minutes = re.search(r"\b(\d+)\s*(?:minutes?|dakika)\s*(?:ago|once)\b", raw)
    if minutes:
        return NOW - timedelta(minutes=int(minutes.group(1)))
    relative = re.search(r"\b(\d+)\s*(?:gun|day)s?\s*(?:once|ago)\b", raw)
    if relative:
        return (NOW - timedelta(days=int(relative.group(1)))).replace(hour=0, minute=0, second=0, microsecond=0)
    match = re.search(r"\b(\d{1,2}[./-]\d{1,2}[./-]\d{4})\b", text)
    return parse_posted_datetime(match.group(1)) if match else None

def discover_yenibiris_native(platform):
    """Read public Yenibiris category result pages; no account or CAPTCHA access."""
    found = []
    seen = set()
    for role in CONFIG["roles"]:
        url = "https://www.yenibiris.com/is-ilanlari/" + slugify_tr(role)
        try:
            response = SESSION.get(url, timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, "html.parser")
            for anchor in soup.find_all("a", href=True):
                href = anchor["href"].strip()
                if href.startswith("/"):
                    href = "https://www.yenibiris.com" + href
                if not candidate_belongs_to_platform(href, platform):
                    continue
                title = re.sub(r"\s+", " ", anchor.get_text(" ", strip=True)).strip()
                card = anchor.find_parent(class_="base-card") if platform["name"] == "LinkedIn" else anchor
                if card is None:
                    card = anchor
                if platform["name"] == "LinkedIn":
                    title_node = card.select_one(".base-search-card__title")
                    if title_node:
                        title = title_node.get_text(" ", strip=True)
                if not title or not title_matches_target(title):
                    continue
                if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
                    continue
                card_text = ""
                for _ in range(4):
                    if card.parent:
                        card = card.parent
                        card_text = card.get_text(" ", strip=True)
                        if len(card_text) > len(title) + 15:
                            break
                posted = parse_listing_date(card_text)
                key = canonical_url(href)
                if key not in seen:
                    seen.add(key)
                    found.append({"title": title, "link": href, "summary": card_text[:600], "listing_posted": posted, "discovery_method": "Yenibiris açık kategori sayfası"})
        except requests.RequestException:
            continue
    return found

def discover_google(platform):
    """Public Google HTML search fallback; blocked responses are reported, never bypassed."""
    found = []
    queries = [
        f'site:{platform["domain"]} ({role}) İstanbul iş ilanı'
        for role in ROLE_QUERY_GROUPS
    ]
    seen = set()
    for query in queries:
        try:
            response = SESSION.get("https://www.google.com/search", params={"q": query, "num": 20, "hl": "tr"}, timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, "html.parser")
            for heading in soup.find_all(["h3"]):
                anchor = heading.find_parent("a", href=True)
                if not anchor:
                    continue
                href = anchor["href"]
                if not candidate_belongs_to_platform(href, platform):
                    continue
                title = heading.get_text(" ", strip=True)
                if not title_matches_target(title):
                    continue
                if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
                    continue
                key = canonical_url(href)
                if key not in seen:
                    seen.add(key)
                    found.append({"title": title, "link": href, "summary": "", "listing_posted": None, "discovery_method": "Google açık arama"})
        except requests.RequestException:
            continue
    return found

def native_search_url(platform, role):
    name = platform["name"]
    if name == "LinkedIn":
        return "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search", {"keywords": role, "location": "Istanbul, Turkey", "f_TPR": "r86400", "sortBy": "DD", "start": 0}
    if name == "Kariyer.net":
        return "https://www.kariyer.net/is-ilanlari", {"kw": role, "ct": 6}
    if name == "Indeed":
        return "https://tr.indeed.com/jobs", {"q": role, "l": "Istanbul", "fromage": 1}
    if name == "Eleman.net":
        return "https://www.eleman.net/is-ilanlari/istanbul", {"aranan": role}
    if name == "Secretcv":
        return "https://www.secretcv.com/is-ilanlari/istanbul/" + slugify_tr(role) + "-is-ilanlari", {}
    if name == "Yenibiriş":
        return "https://www.yenibiris.com/is-ilanlari/" + slugify_tr(role), {}
    return None, {}

def discover_native_platform(platform):
    found, seen, diagnostics = [], set(), []
    if platform["name"] == "LinkedIn":
        roles = ['"Satış Sonrası" OR "After Sales" OR "Garanti" OR "Warranty" OR "Yedek Parça" OR "Spare Parts" OR "Servis Planlama" OR "Service Planning" OR "Müşteri Temsilcisi" OR "Customer Service" OR "Çağrı Merkezi" OR "Call Center" OR CRM']
    elif platform["name"] in ("Eleman.net", "Secretcv", "Yenibiriş"):
        roles = CONFIG["roles"]
    else:
        roles = ROLE_QUERY_GROUPS
    for role in roles:
        url, params = native_search_url(platform, role)
        if not url:
            continue
        try:
            response = SESSION.get(url, params=params, timeout=REQUEST_TIMEOUT, allow_redirects=True)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, "html.parser")
            links_before = len(soup.find_all("a", href=True))
            matched = 0
            for anchor in soup.find_all("a", href=True):
                href = anchor.get("href", "").strip()
                if href.startswith("/"):
                    host = urlsplit(response.url).hostname or urlsplit(url).hostname
                    href = "https://" + host + href
                if not candidate_belongs_to_platform(href, platform):
                    continue
                title = re.sub(r"\s+", " ", anchor.get_text(" ", strip=True)).strip()
                card = anchor
                if platform["name"] == "LinkedIn":
                    card = anchor.find_parent(class_="base-card") or anchor
                    title_node = card.select_one(".base-search-card__title")
                    if title_node:
                        title = title_node.get_text(" ", strip=True)
                    card_text = card.get_text(" ", strip=True)
                    company_node = card.select_one(".base-search-card__subtitle")
                    location_node = card.select_one(".job-search-card__location")
                    card_company = company_node.get_text(" ", strip=True) if company_node else ""
                    card_district = location_node.get_text(" ", strip=True) if location_node else ""
                else:
                    card_text = ""
                    for _ in range(5):
                        if card.parent:
                            card = card.parent
                            card_text = card.get_text(" ", strip=True)
                            if len(card_text) > len(title) + 20:
                                break
                if not title or not title_matches_target(title):
                    continue
                if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
                    continue
                key = canonical_url(href)
                if key not in seen:
                    seen.add(key)
                    found.append({"title": title, "link": href, "summary": card_text[:700], "listing_posted": parse_listing_date(card_text), "listing_posted_exact": bool(re.search(r"\b\d+\s*(?:hours?|minutes?|saat|dakika)\s*(?:ago|once)\b", normalize_text(card_text))), "company": card_company if platform["name"] == "LinkedIn" else "", "district": card_district if platform["name"] == "LinkedIn" else "", "discovery_method": platform["name"] + " açık arama sayfası"})
                    matched += 1
            diagnostics.append("HTTP " + str(response.status_code) + ", HTML " + str(len(response.text)) + ", link " + str(links_before) + ", eşleşme " + str(matched))
        except requests.RequestException as exc:
            diagnostics.append(type(exc).__name__ + ": " + str(exc)[:120])
            status = getattr(getattr(exc, "response", None), "status_code", None)
            if status in (401, 403, 429):
                break
    return found, diagnostics
def discover_kariyer_api(platform):
    """Kariyer.net'in belgelenmiş, herkese açık JSON arama servisi."""
    endpoint = "https://candidatewebapigw.kariyer.net/search"
    found, seen, diagnostics = [], set(), []
    page_size = 2000
    max_pages = 100
    title_count = istanbul_count = dated_count = 0
    samples = []
    for page_no in range(1, max_pages + 1):
        try:
            response = SESSION.post(
                endpoint,
                json={"currentPage": page_no, "size": page_size,
                      "sortType": "SortByDate", "sortDirection": "Ascending"},
                headers={"Accept": "application/json", "Content-Type": "application/json"},
                timeout=30,
            )
            response.raise_for_status()
            payload = response.json()
            items = payload.get("data", {}).get("jobs", {}).get("items")
            if not isinstance(items, list):
                raise ValueError("Beklenen data.jobs.items alanı bulunamadı")
            matched_page = 0
            for item in items:
                title = re.sub(r"\s+", " ", str(item.get("title") or "")).strip()
                if not title or not title_matches_target(title):
                    continue
                title_count += 1
                if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
                    continue
                locations = item.get("locations") or []
                location_text = str(item.get("locationText") or "")
                all_locations = str(item.get("allLocations") or "")
                location_names = " ".join(
                    str(x.get("cityName") or x.get("countryName") or "")
                    for x in locations if isinstance(x, dict)
                )
                location_all = normalize_text(" ".join((location_text, all_locations, location_names)))
                if "istanbul" not in location_all:
                    continue
                istanbul_count += 1
                raw_date = item.get("showTime") or item.get("postingDate")
                posted = parse_posted_datetime(raw_date)
                if not posted:
                    continue
                dated_count += 1
                path = str(item.get("jobUrl") or "").strip()
                if not path.startswith("/") or path.startswith("//") or path.startswith("/\\"):
                    continue
                url = "https://www.kariyer.net" + path
                key = canonical_url(url)
                if key in seen:
                    continue
                seen.add(key)
                company = str(item.get("companyName") or "")
                found.append({
                    "title": title, "link": url,
                    "summary": "Kariyer.net açık JSON ilan kaydı; " + (location_text or all_locations),
                    "listing_posted": posted,
                    "listing_posted_exact": bool(re.search(r"T\d{2}:\d{2}", str(item.get("showTime") or ""))),
                    "company": company, "district": location_text or all_locations,
                    "discovery_method": "Kariyer.net açık JSON ilan servisi",
                })
                matched_page += 1
                if len(samples) < 5:
                    samples.append(title)
            diagnostics.append(
                f"API sayfa {page_no}: {len(items)} kayıt; hedef başlık {title_count}, "
                f"İstanbul {istanbul_count}, tarihli {dated_count}, eklenen {len(found)}"
            )
            if len(items) < page_size:
                break
            time.sleep(0.2)
        except (requests.RequestException, ValueError, KeyError, TypeError) as exc:
            diagnostics.append(f"API sayfa {page_no}: {type(exc).__name__}: {str(exc)[:160]}")
            break
    diagnostics.append(
        "Toplam kontrol: hedef başlık=" + str(title_count) +
        ", İstanbul=" + str(istanbul_count) + ", tarihli=" + str(dated_count) +
        ", örnek=" + " | ".join(samples)
    )
    return found, diagnostics



APIFY_ACTORS = {
    "LinkedIn": "s-r/linkedin-jobs-scraper",
    "Kariyer.net": "automation-lab/kariyer-net-jobs-scraper",
    "Eleman.net": "andreis/eleman-jobs-scraper",
    "Secretcv": "bibian/secretcv-jobs-scraper",
    "İŞKUR": "bovi/iskur-scraper",
}

APIFY_KEYWORDS = [
    "satış sonrası hizmetler", "garanti uzmanı", "yedek parça",
    "servis planlama", "servis operasyonları", "müşteri hizmetleri",
    "müşteri temsilcisi", "çağrı merkezi", "CRM", "satış destek",
]

def run_apify_actor(actor, actor_input, max_items=20):
    """Run a public-listings Actor through Apify; never uses job-board credentials."""
    token = os.environ.get("APIFY_TOKEN", "").strip()
    if not token:
        raise RuntimeError("APIFY_TOKEN GitHub Actions ortamına aktarılmamış")
    actor_id = actor.replace("/", "~")
    endpoint = f"https://api.apify.com/v2/acts/{actor_id}/run-sync-get-dataset-items"
    # Free-plan guardrails: cap every Actor run at $0.02 and at most
    # max_items billable dataset records.
    response = requests.post(
        endpoint,
        params={"token": token, "maxTotalChargeUsd": 0.02,
                "maxItems": max_items, "timeout": 120},
        json=actor_input,
        timeout=(20, 180),
    )
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, list):
        raise ValueError("Apify veri kümesi liste biçiminde dönmedi")
    return payload

def discover_apify_platform(platform):
    name = platform["name"]
    actor = APIFY_ACTORS.get(name)
    if not actor:
        return [], ["Bu platform için doğrulanmış Apify Actor bulunamadı"]
    if name == "LinkedIn":
        actor_input = {
            "keywords": "satış sonrası hizmetler OR garanti OR yedek parça OR servis planlama OR müşteri hizmetleri OR çağrı merkezi OR CRM",
            "location": "Istanbul, Turkey", "limit": 20, "detail": False,
            "posted_within": "24h", "sort_by": "date",
        }
    elif name == "Kariyer.net":
        actor_input = {
            "keywords": APIFY_KEYWORDS, "cities": ["İstanbul"],
            "postedWithin": "today", "firstPublishedOnly": True,
            "includeDetails": True, "maxItems": 20,
        }
    elif name == "Eleman.net":
        actor_input = {"cities": ["istanbul"], "maxItems": 20,
                       "maxConcurrency": 1}
    elif name == "Secretcv":
        actor_input = {
            "city": "Istanbul", "maxItems": 20,
            "includeDescriptions": True,
        }
    else:  # İŞKUR: the Actor exposes deadlines, not publication dates.
        actor_input = {
            "keywords": "satış sonrası hizmetler garanti yedek parça servis planlama müşteri hizmetleri",
            "city": "İstanbul", "maxResults": 5,
        }

    items = run_apify_actor(actor, actor_input, max_items=5 if name == "İŞKUR" else 20)
    found, seen = [], set()
    diagnostics = [f"Apify {actor}: {len(items)} ham kayıt"]
    for item in items:
        if not isinstance(item, dict):
            continue
        # Actor schemas differ; accept common aliases and nested job/result payloads.
        record = item
        for nested_key in ("job", "data", "result", "listing", "attributes"):
            nested = record.get(nested_key) if isinstance(record, dict) else None
            if isinstance(nested, dict):
                record = {**item, **nested}
        def first_value(keys):
            for key in keys:
                value = record.get(key)
                if value not in (None, ""):
                    if isinstance(value, dict):
                        value = value.get("name") or value.get("value") or value.get("url")
                    if value not in (None, ""):
                        return str(value).strip()
            return ""
        title = first_value(("title", "jobTitle", "job_title", "position", "positionTitle", "name", "職位"))
        url = first_value(("url", "jobUrl", "job_url", "link", "jobLink", "detailUrl", "job_url_link", "canonicalUrl"))
        if not title or not url or not candidate_belongs_to_platform(url, platform):
            continue
        if not title_matches_target(title):
            continue
        if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
            continue
        key = canonical_url(url)
        if key in seen:
            continue
        seen.add(key)

        # Prefer first publication dates. Never substitute refreshed dates or deadlines.
        date_fields = (
            ("firstPublishedAt", "datePosted", "postedDate", "postedAt", "posted_at", "publishedAt", "publishedDate", "createdAt")
            if name == "Kariyer.net" else
            ("datePosted", "postedAt", "posted_at", "date_posted", "postedDate", "publishedAt", "publishedDate", "createdAt")
        )
        raw_date = next((record.get(k) for k in date_fields if record.get(k)), None)
        posted = parse_posted_datetime(raw_date)
        company = first_value(("companyName", "company_name", "company", "employer", "organization", "companyTitle"))
        location = first_value(("locality", "location", "city", "district", "locationName", "cityName"))
        summary = first_value(("description", "jobDescription", "descriptionText", "description_text", "summary", "text"))
        found.append({
            "title": title, "link": url, "summary": summary[:1200],
            "listing_posted": posted,
            "listing_posted_exact": bool(raw_date and re.search(r"(?:T|\s)\d{1,2}:\d{2}", str(raw_date))),
            "company": company, "district": location,
            "discovery_method": f"Apify public Actor: {actor}",
        })
    diagnostics.append(f"Filtre sonrası hedef başlık ve URL eşleşmesi: {len(found)}")
    return found, diagnostics

def discover_candidates():
    candidates = {}
    checks = []
    for platform in CONFIG["platforms"]:
        errors, examples = [], []
        if os.environ.get("APIFY_TOKEN") and platform["name"] in APIFY_ACTORS:
            try:
                native_entries, native_diagnostics = discover_apify_platform(platform)
                if not native_entries:
                    fallback, fallback_diagnostics = (
                        discover_kariyer_api(platform) if platform["name"] == "Kariyer.net"
                        else discover_native_platform(platform)
                    )
                    native_entries = fallback
                    native_diagnostics += ["Apify sonucu boş; açık kaynak taraması denendi"] + fallback_diagnostics[:2]
            except Exception as exc:
                native_entries = []
                native_diagnostics = [f"Apify hata: {type(exc).__name__}: {str(exc)[:180]}"]
                fallback, fallback_diagnostics = (
                    discover_kariyer_api(platform) if platform["name"] == "Kariyer.net"
                    else discover_native_platform(platform)
                )
                native_entries = fallback
                native_diagnostics += ["Apify başarısız; açık kaynak taraması denendi"] + fallback_diagnostics[:2]
        elif platform["name"] == "Kariyer.net":
            native_entries, native_diagnostics = discover_kariyer_api(platform)
        else:
            native_entries, native_diagnostics = discover_native_platform(platform)
        native_count = 0
        for entry in native_entries:
            key = canonical_url(entry["link"])
            if key not in candidates:
                candidates[key] = {"platform": platform["name"], "title": entry["title"], "url": entry["link"], "summary": entry["summary"], "rss_published": None, "listing_posted": entry["listing_posted"], "listing_posted_exact": entry.get("listing_posted_exact", False), "company": entry.get("company", ""), "district": entry.get("district", ""), "discovery_method": entry["discovery_method"]}
                native_count += 1
                if len(examples) < 5: examples.append(entry["title"])
        rss_count = 0
        if native_count == 0 and platform["name"] != "İŞKUR":
            for role in ROLE_QUERY_GROUPS:
                try:
                    query = build_query(role, platform)
                    response = SESSION.get("https://www.bing.com/search?format=rss&q=" + quote_plus(query), timeout=REQUEST_TIMEOUT)
                    response.raise_for_status()
                    for entry in feedparser.parse(response.content).entries:
                        title = re.sub(r"\s+", " ", entry.get("title", "")).strip()
                        link = entry.get("link", "").strip()
                        if not title or not link or not candidate_belongs_to_platform(link, platform) or not title_matches_target(title): continue
                        if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]): continue
                        key = canonical_url(link)
                        if key not in candidates:
                            candidates[key] = {"platform": platform["name"], "title": title, "url": link, "summary": entry.get("summary", ""), "rss_published": entry.get("published_parsed") or entry.get("updated_parsed"), "listing_posted": None, "listing_posted_exact": False, "discovery_method": "Bing RSS"}
                            rss_count += 1
                            if len(examples) < 5: examples.append(title)
                except Exception as exc:
                    errors.append("Bing RSS " + type(exc).__name__)
        ddg_count = 0
        if native_count + rss_count == 0 and platform["name"] != "İŞKUR":
            try:
                for entry in discover_duckduckgo(platform):
                    key = canonical_url(entry["link"])
                    if key not in candidates:
                        candidates[key] = {"platform": platform["name"], "title": entry["title"], "url": entry["link"], "summary": entry["summary"], "rss_published": None, "listing_posted": None, "listing_posted_exact": False, "discovery_method": "DuckDuckGo"}
                        ddg_count += 1
            except Exception as exc: errors.append("DuckDuckGo " + type(exc).__name__)
        if native_count + rss_count + ddg_count == 0 and platform["name"] != "İŞKUR":
            try:
                for entry in discover_google(platform):
                    key = canonical_url(entry["link"])
                    if key not in candidates:
                        candidates[key] = {"platform": platform["name"], "title": entry["title"], "url": entry["link"], "summary": entry["summary"], "rss_published": None, "listing_posted": None, "listing_posted_exact": False, "discovery_method": "Google"}
                        ddg_count += 1
            except Exception as exc: errors.append("Google " + type(exc).__name__)
        total = native_count + rss_count + ddg_count
        if platform["name"] == "İŞKUR":
            status = ("Apify açık ilan kayıtları bulundu; yayın tarihi detay sayfasından doğrulanacak"
                      if total else "Açık e-Şube / Apify taramasında aday bulunamadı")
        else:
            status = "Aday bulundu" if total else "Açık aramada aday bulunamadı"
        diagnostics = "; ".join(native_diagnostics[:3] + errors)
        checks.append({"Kaynak": platform["name"], "Keşfedilen Aday": total, "Örnek İlanlar": " | ".join(examples), "Sayfa Kontrolü": 0, "Tarih Doğrulandı": 0, "Son 24 Saat": 0, "Erişim / Tarih Sorunu": diagnostics, "Kontrol Durumu": status, "_errors": errors})
    return candidates, checks
def cv_match_score(title: str, evidence_text: str):
    text_value = normalize_text(title + " " + evidence_text)
    title_value = normalize_text(title)
    core_roles = ("satis sonrasi", "garanti", "yedek parca", "servis planlama", "servis operasyon")
    service_roles = ("musteri hizmet", "musteri temsilci", "cagri merkezi", "crm", "teknik musteri")
    if any(term in title_value for term in core_roles):
        score = 82
        family = "Satış sonrası / servis / garanti / yedek parça deneyimiyle doğrudan örtüşüyor"
    elif any(term in title_value for term in service_roles):
        score = 76
        family = "Müşteri hizmetleri / gelen hatlar / CRM deneyimiyle örtüşüyor"
    else:
        score = 66
        family = "Hedeflenen operasyon ve müşteri süreçleri grubunda"
    skills = ("sap", "c4c", "dynomo", "crm", "garanti", "yedek parca", "servis planlama",
              "stok", "fatura", "teklif", "gelen hat", "servis emri", "tahsilat")
    matched = [skill for skill in skills if skill in text_value]
    score = min(98, score + min(16, len(matched) * 2))
    reason = family
    if matched:
        reason += "; eşleşen içerik: " + ", ".join(matched[:6])
    return score, reason

def fetch_results():
    candidates, checks = discover_candidates()
    by_platform = {p["name"]: [] for p in CONFIG["platforms"]}
    for item in candidates.values():
        by_platform.setdefault(item["platform"], []).append(item)
    # Prioritize recently indexed, title-matching candidates rather than letting
    # the first role query consume the entire per-platform page-check limit.
    for platform_items in by_platform.values():
        platform_items.sort(
            key=lambda item: item.get("rss_published") or time.gmtime(0),
            reverse=True,
        )

    rows = []
    for check in checks:
        platform = check["Kaynak"]
        items = by_platform.get(platform, [])[:MAX_PAGES_PER_PLATFORM]
        verified = recent = visited = 0
        reasons = {}
        for item in items:
            try:
                try:
                    page = extract_job_page(item["url"], item["title"])
                    visited += 1
                except requests.HTTPError as exc:
                    if item.get("listing_posted") and item.get("discovery_method") not in ("Bing RSS", "DuckDuckGo", "Google"):
                        page = {"is_job": True, "posted": item["listing_posted"], "posted_exact": item.get("listing_posted_exact", False), "evidence": item.get("discovery_method", "Platform arama kartı") + " yayın tarihi etiketi (detay sayfası erişilemedi)", "title": item["title"], "company": item.get("company", ""), "district": item.get("district", ""), "final_url": item["url"]}
                        visited += 1
                    else:
                        raise
                if not page.get("is_job"):
                    reasons["İlan olmayan sayfa / arama sonucu"] = reasons.get("İlan olmayan sayfa / arama sonucu", 0) + 1
                    continue
                posted_from_detail = bool(page["posted"])
                posted = page["posted"] or item.get("listing_posted")
                posted_exact = page.get("posted_exact", False) if page["posted"] else item.get("listing_posted_exact", False)
                if not posted:
                    reasons["İlan sayfasında veya platform sonuç kartında yayın tarihi bulunamadı"] = reasons.get("İlan sayfasında veya platform sonuç kartında yayın tarihi bulunamadı", 0) + 1
                    continue
                if not page["posted"] and item.get("listing_posted"):
                    page["evidence"] = item.get("discovery_method", "Platform sonuç kartı") + " tarih etiketi"
                verified += 1
                # Exact timestamps use the rolling 24-hour cutoff; date-only labels use calendar dates.
                outside_window = (posted < CUTOFF or posted > NOW) if posted_exact else (posted.date() < CUTOFF.date() or posted.date() > NOW.date())
                if outside_window:
                    reasons["Güncel tarih aralığı dışında"] = reasons.get("Güncel tarih aralığı dışında", 0) + 1
                    continue
                recent += 1
                title = page["title"] or item["title"]
                if any(word.casefold() in title.casefold() for word in CONFIG["excluded_titles"]):
                    continue
                match_text = page.get("content") or item.get("summary", "")
                score, match_reason = cv_match_score(title, match_text)
                rows.append({
                    "Pozisyon": title,
                    "Şirket": page["company"],
                    "İlçe": page["district"],
                    "Platform": platform,
                    "Doğrudan Link": page["final_url"],
                    "Yayın Tarihi": posted.strftime("%d.%m.%Y"),
                    "Tarih Kanıtı": page["evidence"],
                    "Tarih Durumu": ("İlan detay sayfasından yayın tarihi doğrulandı" if posted_from_detail else "Platformun açık ilan kartındaki yayın tarihi etiketi") + "; saat zorunlu değil",
                    "CV Uyum Puanı": f"{score}/100 (kural bazlı)",
                    "Eşleşme Gerekçesi": match_reason + "; görev ve şartlar insan kontrolünden geçirilmeli.",
                    "CV'de Öne Çıkarılacak Deneyim": "Aksa Jeneratör satış sonrası, servis planlama, garanti/yedek parça, SAP/C4C ve CRM; Aksa Çözüm Merkezi gelen hatlar deneyimi."
                })
            except requests.HTTPError as exc:
                status = getattr(exc.response, "status_code", "HTTP")
                key = f"Sayfa erişim engeli / HTTP {status}"
                reasons[key] = reasons.get(key, 0) + 1
            except requests.RequestException:
                reasons["Sayfa zaman aşımı / bağlantı hatası"] = reasons.get("Sayfa zaman aşımı / bağlantı hatası", 0) + 1
            except Exception as exc:
                key = f"Sayfa ayrıştırma hatası: {type(exc).__name__}"
                reasons[key] = reasons.get(key, 0) + 1
            time.sleep(0.15)
        check["Sayfa Kontrolü"] = visited
        check["Tarih Doğrulandı"] = verified
        check["Son 24 Saat"] = recent
        discovery_info = check.get("Erişim / Tarih Sorunu", "")
        page_info = "; ".join(f"{k}: {v}" for k, v in reasons.items())
        check["Erişim / Tarih Sorunu"] = "; ".join(x for x in (discovery_info, page_info) if x) or "Kontrol edilen sayfalarda sorun yok"
        if not items:
            check["Kontrol Durumu"] = check.get("Kontrol Durumu") or "Açık aramada aday bulunamadı"
        elif check["_errors"]:
            check["Kontrol Durumu"] = "Kısmi / erişim hatası"
        else:
            check["Kontrol Durumu"] = "Aday sayfaları kontrol edildi"
        check.pop("_errors", None)

    unique, seen = [], set()
    for row in rows:
        key = canonical_url(row["Doğrudan Link"])
        if key in seen:
            continue
        seen.add(key)
        unique.append(row)
    return unique, checks, len(candidates)

def style_sheet(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        max_len = max((len(str(c.value or "")) for c in column), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 14), 52)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

def write_report(rows, checks, discovered):
    wb = Workbook()
    jobs = wb.active
    jobs.title = "İlanlar"
    headers = list(rows[0].keys()) if rows else [
        "Pozisyon","Şirket","İlçe","Platform","Doğrudan Link","Yayın Tarihi",
        "Tarih Kanıtı","Tarih Durumu","CV Uyum Puanı","Eşleşme Gerekçesi",
        "CV'de Öne Çıkarılacak Deneyim"
    ]
    jobs.append(headers)
    for row in rows:
        jobs.append([row.get(h, "") for h in headers])
    for row_num in range(2, jobs.max_row + 1):
        link_cell = jobs.cell(row_num, headers.index("Doğrudan Link") + 1)
        if link_cell.value:
            link_cell.hyperlink = link_cell.value
            link_cell.style = "Hyperlink"

    source = wb.create_sheet("Kaynak Kontrolü")
    source.append(["Kaynak","Keşfedilen Aday","Örnek İlanlar","Sayfa Kontrolü","Tarih Doğrulandı","Son 24 Saat","Kontrol Durumu","Erişim / Tarih Sorunu"])
    for check in checks:
        source.append([check.get(h, "") for h in ["Kaynak","Keşfedilen Aday","Örnek İlanlar","Sayfa Kontrolü","Tarih Doğrulandı","Son 24 Saat","Kontrol Durumu","Erişim / Tarih Sorunu"]])
    source.append([])
    source.append(["Toplam tekil keşif kaydı", discovered])
    source.append(["Rapor zamanı", NOW.strftime("%d.%m.%Y %H:%M %Z")])
    source.append(["Filtre", "Önce sayfanın gerçek iş ilanı olduğu doğrulanır; ardından ilan yayın tarihi alınır. Tarih bugün veya dün ise listelenir; saat zorunlu değildir."])
    source.append(["Sınır", f"Her platformda hedef başlıkla eşleşen adaylardan en fazla {MAX_PAGES_PER_PLATFORM} ilan sayfası kontrol edilir; erişim engeli olan sayfalar atlanır."])
    style_sheet(jobs)
    style_sheet(source)
    filename = REPORT_DIR / f"istanbul_is_ilanlari_{NOW:%Y%m%d_%H%M}.xlsx"
    wb.save(filename)
    return filename

def main():
    rows, checks, discovered = fetch_results()
    report = write_report(rows, checks, discovered)
    print(f"Rapor: {report}")
    print(f"Arama motorunda keşfedilen tekil kayıt: {discovered}")
    print(f"İlan sayfasından yayın tarihi doğrulanıp güncel tarih aralığında bulunan ilan: {len(rows)}")
    for check in checks:
        print(f'KAYNAK {check["Kaynak"]}: keşif={check["Keşfedilen Aday"]}, sayfa={check["Sayfa Kontrolü"]}, tarih={check["Tarih Doğrulandı"]}, son24s={check["Son 24 Saat"]}, durum={check["Kontrol Durumu"]}, sorun={check["Erişim / Tarih Sorunu"]}')
    if not rows:
        print("UYARI: Sıfır doğrulanmış ilan. Boş ilan listesi başarı olarak kabul edilmemelidir; kaynak kontrol sekmesini inceleyin.")

if __name__ == "__main__":
    main()
