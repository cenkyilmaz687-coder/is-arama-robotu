from __future__ import annotations

import json
import re
import sys
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import quote_plus
from zoneinfo import ZoneInfo

import feedparser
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

# Bing RSS is used only as a discovery index. Its pubDate is NOT treated as
# the job advertisement's publication date.
DATETIME_PATTERN = r"(20\d{2}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2})?(?:Z|[+-]\d{2}:\d{2}))"

def exact_datetime_in_text(text: str):
    match = re.search(DATETIME_PATTERN, text or "")
    if not match:
        return None
    raw = match.group(1).replace("Z", "+00:00")
    try:
        return datetime.fromisoformat(raw).astimezone(TZ)
    except ValueError:
        return None

def build_query(role: str, domain: str) -> str:
    return f'site:{domain} "{role}" "{CONFIG["location"]}"'

def fetch_results():
    rows, checks = [], []
    for platform in CONFIG["platforms"]:
        platform_count = 0
        discovered_count = 0
        unverified_count = 0
        errors = []
        for role in CONFIG["roles"]:
            query = build_query(role, platform["domain"])
            url = "https://www.bing.com/search?format=rss&q=" + quote_plus(query)
            try:
                feed = feedparser.parse(url)
                if getattr(feed, "bozo", False) and not feed.entries:
                    errors.append("RSS yanıtı okunamadı")
                    continue
                for entry in feed.entries:
                    title = re.sub(r"\s+", " ", entry.get("title", "")).strip()
                    link = entry.get("link", "").strip()
                    summary = re.sub(r"<[^>]+>", " ", entry.get("summary", ""))
                    summary = re.sub(r"\s+", " ", summary).strip()
                    if not title or not link:
                        continue
                    combined = f"{title} {summary}".lower()
                    if any(word.lower() in title.lower() for word in CONFIG["excluded_titles"]):
                        continue
                    if "istanbul" not in combined and "istanbul" not in query.lower():
                        continue
                    pub_date = exact_date_in_text(f"{title} {summary}")
                    date_status = "Doğrulanamadı"
                    if pub_date:
                        if CUTOFF <= pub_date <= NOW:
                            date_status = "Metinde son 24 saat tarih ibaresi var; ilan sayfasında teyit gerekli"
                        else:
                            date_status = "Son 24 saat dışında veya tarih eski"
                    discovered_count += 1
                    pub_date = exact_datetime_in_text(f"{title} {summary}")
                    if not pub_date:
                        unverified_count += 1
                        continue
                    if not (CUTOFF <= pub_date <= NOW):
                        continue
                    rows.append({
                        "Pozisyon": title,
                        "Şirket": "",
                        "İlçe": "",
                        "Platform": platform["name"],
                        "Doğrudan Link": link,
                        "Yayın Tarihi": pub_date.strftime("%d.%m.%Y %H:%M %z"),
                        "Tarih Durumu": "Son 24 saat: metinde açık tarih-saat bulundu; ilan sayfasında son kontrol gerekli",
                        "CV Uyum Puanı": "",
                        "Eşleşme Gerekçesi": "Arama terimi eşleşmesi; ilan şartları insan tarafından doğrulanmalı.",
                        "CV'de Öne Çıkarılacak Deneyim": "Satış sonrası hizmet, servis planlama, garanti/yedek parça, SAP/C4C, CRM ve gelen hatlar deneyiminden yalnızca ilandaki şartlarla örtüşenler.",
                    })
                    platform_count += 1
            except Exception as exc:
                errors.append(type(exc).__name__)
        checks.append({
            "Kaynak": platform["name"],
            "Kontrol Durumu": "Arama yapıldı" if not errors else "Kısmi / hata",
            "Bulunan Kayıt": platform_count,
            "Açıklama": (
                f"Bing RSS'te {discovered_count} kayıt görüldü; {unverified_count} kaydın ilan yayın tarih-saat bilgisi doğrulanamadığı için kesin listeye alınmadı. "
                + ("; ".join(sorted(set(errors))) if errors else "Platformun tüm ilan havuzu değildir.")
            )
        })
    # De-duplicate by canonical URL, then by normalized title.
    unique, seen_urls, seen_titles = [], set(), set()
    for row in rows:
        url = row["Doğrudan Link"].split("?")[0].rstrip("/")
        title = re.sub(r"[^a-z0-9çğıöşü]", "", row["Pozisyon"].lower())
        if url in seen_urls or title in seen_titles:
            continue
        seen_urls.add(url)
        seen_titles.add(title)
        unique.append(row)
    return unique, checks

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

def write_report(rows, checks):
    wb = Workbook()
    jobs = wb.active
    jobs.title = "İlanlar"
    headers = list(rows[0].keys()) if rows else [
        "Pozisyon","Şirket","İlçe","Platform","Doğrudan Link","Yayın Tarihi",
        "Tarih Durumu","CV Uyum Puanı","Eşleşme Gerekçesi","CV'de Öne Çıkarılacak Deneyim"
    ]
    jobs.append(headers)
    for row in rows:
        jobs.append([row.get(h, "") for h in headers])
    source = wb.create_sheet("Kaynak Kontrolü")
    source.append(["Kaynak","Kontrol Durumu","Bulunan Kayıt","Açıklama"])
    for check in checks:
        source.append([check["Kaynak"],check["Kontrol Durumu"],check["Bulunan Kayıt"],check["Açıklama"]])
    style_sheet(jobs)
    style_sheet(source)
    filename = REPORT_DIR / f"istanbul_is_ilanlari_{NOW:%Y%m%d_%H%M}.xlsx"
    wb.save(filename)
    return filename

def main():
    rows, checks = fetch_results()
    report = write_report(rows, checks)
    print(f"Rapor: {report}")
    print(f"Keşfedilen kayıt: {len(rows)}")
    print("Yalnızca metinde açık ISO tarih-saat bilgisi bulunan ve son 24 saate düşen kayıtlar listelenir.")
    print("Bing RSS keşif içindir; ilan sayfasında yayın tarihi ve başvuru durumu ayrıca teyit edilmelidir.")

if __name__ == "__main__":
    main()
