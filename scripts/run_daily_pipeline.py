#!/usr/bin/env python3
"""
DugDug Center — Automated Cloud Global Narcotics Intelligence Pipeline (GitHub Actions)
Runs daily at 08:00 ICT (01:00 UTC) without needing any local PC turned on.

Architecture:
  0. Sync master files from Google Drive (auto-backfills any missed days chronologically)
  1A. Layer 1: 23-Feed, 8-Language Google News RSS Sweeper (Executive Tier — Live On-the-Spot Only)
  1B. Layer 2: Gemini 2.5 Flash + Google Search Grounding (verify facts, resolve Direct URLs, deduplicate)
  2. Update Master Excel (.xlsx) with 11 standard Thai columns + clickable hyperlinks
  3. Render 1920x1080 Dark Tactical GIS World Map JPEG (Natural Earth landmass + glowing arcs)
  4. Update Dashboard HTML + LINE Bot JSON DB (narcotics_db.json & map_urls.json) & upload all back to Google Drive
  5. Broadcast Map JPEG + Dark Tactical Flex Card (zero Link Previews) to LINE OA DugDug Center
"""

import io
import json
import math
import os
import re
import shutil
import socket
import subprocess
import sys
import time
import urllib.parse

# Prevent any third-party library (googlenewsdecoder, googleapiclient, urllib) from hanging forever
socket.setdefaulttimeout(20)
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path

import feedparser
import requests
from google import genai
from google.genai import types
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageDraw, ImageFont

ICT = timezone(timedelta(hours=7))
WORK_DIR = Path("workdir")
WORK_DIR.mkdir(exist_ok=True)

XLSX_NAME = "ตารางบันทึกข้อมูลยาเสพติด.xlsx"
DASH_NAME = "Narcotics_Dashboard_Prototype.html"
DB_JSON_NAME = "narcotics_db.json"
MAP_URLS_NAME = "map_urls.json"

# ==============================================================================
# 1. GOOGLE DRIVE CLIENT
# ==============================================================================
def get_drive_service():
    raw_sa = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if not raw_sa:
        raise RuntimeError("Missing GOOGLE_SERVICE_ACCOUNT_JSON secret")
    info = json.loads(raw_sa)
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive"]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def drive_find_file(service, folder_id: str, filename: str):
    q = f"'{folder_id}' in parents and name = '{filename}' and trashed = false"
    res = service.files().list(q=q, fields="files(id, name, modifiedTime)", pageSize=5).execute()
    files = res.get("files", [])
    return files[0] if files else None


def drive_download(service, folder_id: str, filename: str, dest: Path) -> bool:
    f = drive_find_file(service, folder_id, filename)
    if not f:
        return False
    req = service.files().get_media(fileId=f["id"])
    with io.FileIO(dest, "wb") as fh:
        downloader = MediaIoBaseDownload(fh, req)
        done = False
        while not done:
            _, done = downloader.next_chunk()
    print(f"[DRIVE] Downloaded {filename} ({dest.stat().st_size:,} bytes)")
    return True


def drive_upload_or_update(service, folder_id: str, local_path: Path, mime_type: str) -> str:
    existing = drive_find_file(service, folder_id, local_path.name)
    media = MediaFileUpload(str(local_path), mimetype=mime_type, resumable=True)
    if existing:
        service.files().update(fileId=existing["id"], media_body=media).execute()
        print(f"[DRIVE] Updated {local_path.name} (id={existing['id']})")
        return existing["id"]
    else:
        meta = {"name": local_path.name, "parents": [folder_id]}
        created = service.files().create(body=meta, media_body=media, fields="id").execute()
        print(f"[DRIVE] Created {local_path.name} (id={created['id']})")
        return created["id"]


def drive_host_latest_map(service, folder_id: str, map_jpg: Path, date_str: str) -> str:
    """Update user-owned latest_daily_map.jpg in Google Drive and return Google's permanent CDN URL (0 THB, never blocks GitHub)."""
    try:
        latest_copy = WORK_DIR / "latest_daily_map.jpg"
        shutil.copy2(map_jpg, latest_copy)
        fid = drive_upload_or_update(service, folder_id, latest_copy, "image/jpeg")
        try:
            service.permissions().create(fileId=fid, body={"type": "anyone", "role": "reader"}).execute()
        except Exception:
            pass
        cdn_url = f"https://lh3.googleusercontent.com/d/{fid}=w1920?v={date_str}"
        print(f"[MAP HOST] Google Drive CDN ready: {cdn_url}")
        return cdn_url
    except Exception as exc:
        print(f"[MAP HOST WARN] Google Drive CDN fallback failed: {exc}")
        return ""


# ==============================================================================
# 2. LAYER 1 — 23-FEED, 8-LANGUAGE RSS SWEEPER (EXECUTIVE TIER — LIVE ONLY)
# ==============================================================================
FEEDS = [
    ("Airport-Global",    "en-US", "US", "US:en",      "airport (cocaine OR heroin OR methamphetamine OR ketamine OR etomidate) (seized OR seizes OR arrested OR busted OR busts)"),
    ("Port-Maritime",     "en-US", "US", "US:en",      '(port OR container OR vessel OR speedboat OR navy OR "coast guard") (cocaine OR heroin OR methamphetamine) (seized OR seizes OR intercepts)'),
    ("West-Africa",       "en-US", "US", "US:en",      '(Ghana OR Accra OR Nigeria OR Lagos OR NDLEA OR NACOC OR Senegal OR "Ivory Coast") (cocaine OR heroin OR meth OR ketamine)'),
    ("South-East-Africa", "en-US", "US", "US:en",      '("South Africa" OR Johannesburg OR Kenya OR Nairobi OR Ethiopia OR Uganda OR Tanzania OR Morocco OR Egypt) (cocaine OR heroin OR meth)'),
    ("South-Asia",        "en-US", "US", "US:en",      '(Bangladesh OR Dhaka OR "Sri Lanka" OR Katunayake OR Maldives OR India OR Pakistan OR Nepal) (cocaine OR heroin OR meth OR ketamine) (seized OR seizes OR arrested)'),
    ("Middle-East",       "en-US", "US", "US:en",      "(Dubai OR UAE OR Saudi OR Qatar OR Oman OR Jordan OR Turkey OR Iran) (cocaine OR heroin OR meth OR captagon) (seized OR seizes OR busts)"),
    ("ASEAN-EN",          "en-US", "US", "US:en",      "(Singapore OR Malaysia OR Indonesia OR Philippines OR Vietnam OR Cambodia OR Myanmar) (methamphetamine OR heroin OR ketamine OR cocaine OR etomidate) (seized OR seizes OR arrested)"),
    ("East-Asia-EN",      "en-US", "US", "US:en",      '("Hong Kong" OR Taiwan OR Japan OR Korea OR China) (cocaine OR methamphetamine OR ketamine OR heroin OR etomidate OR "space oil") (seized OR seizes OR arrested OR busts)'),
    ("Europe-UK-EN",      "en-US", "US", "US:en",      "(UK OR Ireland OR Spain OR Netherlands OR Belgium OR France OR Germany OR Italy OR Europol) (cocaine OR heroin OR ketamine OR meth) (seized OR seizes OR busts)"),
    ("North-America-EN",  "en-US", "US", "US:en",      "(USA OR Canada OR CBP OR DEA OR RCMP OR CBSA) (cocaine OR heroin OR methamphetamine OR ketamine) (seized OR seizes OR arrested)"),
    ("Oceania-EN",        "en-US", "US", "US:en",      '(Australia OR "New Zealand" OR AFP OR ABF OR Fiji) (cocaine OR methamphetamine OR heroin OR ketamine) (seized OR seizes OR arrested)'),
    ("Etomidate-Global",  "en-US", "US", "US:en",      '(etomidate OR "K-pods" OR "space oil" OR "zombie vape") (seized OR seizes OR arrested OR raid)'),
    ("Spanish-LatAm",     "es-419","CO", "CO:es-419",  "(incautan OR decomisan OR incautados) (cocaína OR metanfetamina OR heroína OR ketamina)"),
    ("Spanish-Spain",     "es",    "ES", "ES:es",      "(incautan OR intervenidos OR decomisan) (cocaína OR heroína OR metanfetamina OR ketamina) (policía OR guardia OR aduanas)"),
    ("French-Global",     "fr",    "FR", "FR:fr",      "(saisie OR saisis OR interpellé) (cocaïne OR héroïne OR méthamphétamine OR kétamine) (douanes OR police OR marine)"),
    ("Portuguese-BR",     "pt-BR", "BR", "BR:pt-419",  "(apreende OR apreendida OR apreensão) (cocaína OR heroína OR metanfetamina OR cetamina)"),
    ("Portuguese-PT",     "pt-PT", "PT", "PT:pt-150",  "(apreensão OR detido) (cocaína OR heroína) (PJ OR aeroporto OR porto)"),
    ("Chinese-HK-TW",     "zh-HK", "HK", "HK:zh-Hant", "(檢獲 OR 查獲 OR 破獲) (可卡因 OR 海洛因 OR 冰毒 OR 氯胺酮 OR 依托咪酯 OR 太空油)"),
    ("Chinese-CN",        "zh-CN", "CN", "CN:zh-Hans", "(查获 OR 缴获 OR 破获) (可卡因 OR 海洛因 OR 冰毒 OR 氯胺酮 OR 依托咪酯)"),
    ("Japanese",          "ja",    "JP", "JP:ja",      "(押収 OR 密輸 OR 逮捕) (覚醒剤 OR コカイン OR ヘロイン OR ケタミン OR エトミデート)"),
    ("Korean",            "ko",    "KR", "KR:ko",      "(적발 OR 압수 OR 밀수 OR 검거) (필로폰 OR 코카인 OR 헤로인 OR 케타민 OR 에토미데이트)"),
    ("Thai-Yaba-Ice",     "th",    "TH", "TH:th",      "(จับยาบ้า OR ยึดยาบ้า OR จับไอซ์ OR ยึดไอซ์) (บช.ปส. OR ป.ป.ส. OR ผาเมือง OR ตำรวจ OR ทหาร)"),
    ("Thai-Other-Air",    "th",    "TH", "TH:th",      "(เคตามีน OR เฮโรอีน OR โคเคน OR เอโทมิเดต OR พอตเค OR พัสดุยาเสพติด OR สนามบินสุวรรณภูมิ)"),
]

BLACKLIST_RE = re.compile(
    r"(tennis|kyrgios|football|soccer|olympic|election|presidency|fraud|human trafficking|"
    r"destruction|for destruction|destroy|destroyed|ทำลายทิ้ง|ทำลายของกลาง|how .* moves|"
    r"opinion|editorial|sentenced|jailed for|guilty plea|แถลงผลรอบ|2 เดือน|during 2026|"
    r"in 2026|em 2026|seizures hit|caem \d+%|rise \d+%|สรุปยอด|รอบปี|dismantl|indictment|"
    r"charged .* roles|after .* probe|months?-long|year-long|multi-month|desmantela|"
    r"entramado|desbaratada|mayor golpe|probe into|investiga tráfico|após apreensão|"
    r"ขยายผลเครือข่าย|แถลงผล|สรุปผล)",
    re.IGNORECASE,
)
SEIZE_RE = re.compile(
    r"(seiz|bust|arrest|intercept|catch|caught|nab|raid|incaut|decomis|interven|saisi|"
    r"interpell|apreend|apreens|detid|檢獲|查獲|破獲|查获|缴获|押収|密輸|逮捕|"
    r"적발|압수|검거|จับ|ยึด|รวบ|ทลาย|สกัด)",
    re.IGNORECASE,
)
DRUG_RE = re.compile(
    r"(cocain|coca[ií]n|heroin|hero[ií]n|héroïn|meth|metanfet|méthamph|ketamin|cetamin|"
    r"kétamin|etomidat|k-?pod|space oil|可卡因|海洛因|冰毒|氯胺酮|依托咪酯|太空油|"
    r"覚醒剤|コカイン|ヘロイン|ケタミン|필로폰|코카인|헤로인|케타민|"
    r"ยาบ้า|ไอซ์|เคตามีน|เฮโรอีน|โคเคน|เอโทมิเดต|พอตเค)",
    re.IGNORECASE,
)
CANNABIS_RE = re.compile(
    r"(cannabis|marijuana|marihuana|maconha|hashish|\bhash\b|hach[ií]s|haxixe|can[aá]bis|ganja|charas|weed|กัญชา|大麻|대마)",
    re.IGNORECASE,
)
ETOM_RE = re.compile(r"(etomidat|k-?pod|space oil|依托咪酯|太空油|พอตเค|เอโทมิเดต)", re.IGNORECASE)
AIRPORT_PORT_RE = re.compile(
    r"(airport|aeroporto|aeropuerto|aéroport|port|puerto|porto|container|vessel|speedboat|"
    r"navy|coast guard|guardacostas|maritime|caribbean|atlantic|pacific|parcel|mail|postal|空港|税関|공항)",
    re.IGNORECASE,
)
AIR_SIG_RE = re.compile(
    r"(\b[1-9]\d*(?:[.,]\d+)?\s*(kg|kilo|kilos|kilogram|ton|tons|tonne|tonnes|tonelada|toneladas|lb|lbs|キロ|公斤)\b|"
    r"una tonelada|dos toneladas|tres toneladas|million|millones|crore|lakh|억원|億円|萬|"
    r"\$[5-9]\d,\d{3}|\$\d{3,},|EUR [5-9]\d\d,000|1,?\d{3}\s*(錠|pills|เม็ด))",
    re.IGNORECASE,
)
FOREIGN_EXEC_RE = re.compile(
    r"(\b([1-9]\d{2,}(?:[.,]\d+)?|\d{1,3}[.,]\d{3})\s*(kg|kilo|kilos|kilogram|lb|lbs|キロ|公斤)\b|"
    r"\b[1-9]\d*(?:[.,]\d+)?\s*(ton|tons|tonne|tonnes|tonelada|toneladas)\b|"
    r"media tonelada|una tonelada|dos toneladas|tres toneladas|million|millones|crore|억원|億円|"
    r"clandestine|meth lab|drug lab|laboratorio)",
    re.IGNORECASE,
)


def fetch_rss_candidates(target_dt: datetime, when_days: int = 2):
    cutoff_end = datetime(target_dt.year, target_dt.month, target_dt.day, 8, 0, 0, tzinfo=ICT)
    cutoff_start = cutoff_end - timedelta(days=1) + timedelta(minutes=1)
    when_tag = f"when:{when_days}d"

    candidates = []
    seen_norm = set()

    sess = requests.Session()
    sess.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
            "Accept": "application/rss+xml, application/xml, text/xml;q=0.9, */*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9,th;q=0.8",
        }
    )

    ok_feeds = 0
    raw_entries = 0
    status_counts = {}

    def ingest_entries(feed_id: str, entries):
        nonlocal raw_entries
        for entry in entries:
            raw_entries += 1
            pub_raw = entry.get("published", "") or entry.get("updated", "")
            if not pub_raw:
                continue
            try:
                pub_dt = parsedate_to_datetime(pub_raw).astimezone(ICT)
            except Exception:
                continue
            if pub_dt < cutoff_start or pub_dt > cutoff_end:
                continue

            raw_title = (entry.get("title") or "").strip()
            clean_title = re.sub(r"\s+-\s+[^-]+$", "", raw_title)

            if not SEIZE_RE.search(clean_title):
                continue
            if not DRUG_RE.search(clean_title):
                continue
            if BLACKLIST_RE.search(clean_title):
                continue
            if CANNABIS_RE.search(clean_title) and not DRUG_RE.search(clean_title):
                continue

            is_thai = feed_id.startswith("Thai-") or feed_id in ("Direct-Thairath", "Direct-ChiangRaiTimes") or bool(
                re.search(r"(Thailand|Bangkok|Chiang Mai|Chiang Rai|Phuket|ไทย)", clean_title, re.IGNORECASE)
            )
            is_etom = bool(ETOM_RE.search(clean_title))
            is_airport_sig = bool(AIRPORT_PORT_RE.search(clean_title) and AIR_SIG_RE.search(clean_title))
            is_foreign_exec = bool(FOREIGN_EXEC_RE.search(clean_title))

            if not (is_thai or is_etom or is_airport_sig or is_foreign_exec):
                continue

            norm = re.sub(r"[^a-z0-9\u0E00-\u0E7F\u4E00-\u9FFF]", "", clean_title.lower())[:45]
            if norm in seen_norm:
                continue
            seen_norm.add(norm)

            candidates.append(
                {
                    "feed": feed_id,
                    "pubICT": pub_dt.strftime("%d-%m-%Y %H:%M"),
                    "title": clean_title,
                    "source": (entry.get("source", {}) or {}).get("title", feed_id),
                    "rssLink": entry.get("link", ""),
                }
            )

    for idx_f, (feed_id, hl, gl, ceid, query) in enumerate(FEEDS):
        q_enc = urllib.parse.quote(f"{query} {when_tag}")
        url = f"https://news.google.com/rss/search?q={q_enc}&hl={hl}&gl={gl}&ceid={ceid}"
        try:
            if idx_f > 0:
                time.sleep(0.45)  # Polite pacing prevents Google News 429 burst blocks
            resp = sess.get(url, timeout=10)
            if resp.status_code in (429, 503):
                time.sleep(3.0)
                resp = sess.get(url, timeout=10)
            status_counts[resp.status_code] = status_counts.get(resp.status_code, 0) + 1
            if resp.status_code != 200:
                continue
            ok_feeds += 1
            parsed = feedparser.parse(resp.text)
            ingest_entries(feed_id, parsed.entries)
        except Exception as exc:
            print(f"[RSS WARN] {feed_id}: {exc}")

    # Direct publisher RSS fallback (never blocked by Google News rate limits)
    if len(candidates) < 5:
        direct_feeds = [
            ("Direct-Thairath", "https://www.thairath.co.th/rss/news"),
            ("Direct-ChiangRaiTimes", "https://www.chiangraitimes.com/feed/"),
            ("Direct-MalayMail", "https://www.malaymail.com/feed/rss/malaysia"),
            ("Direct-BBC", "https://feeds.bbci.co.uk/news/world/rss.xml"),
        ]
        for df_id, df_url in direct_feeds:
            try:
                r = sess.get(df_url, timeout=10)
                if r.status_code == 200:
                    ingest_entries(df_id, feedparser.parse(r.text).entries)
            except Exception as exc:
                print(f"[DIRECT RSS WARN] {df_id}: {exc}")

    print(
        f"[RSS] {target_dt.strftime('%d-%m-%Y')} window=[{cutoff_start.strftime('%d-%m %H:%M')}..{cutoff_end.strftime('%d-%m %H:%M')} ICT] "
        f"ok_feeds={ok_feeds}/{len(FEEDS)} statuses={status_counts} raw_entries={raw_entries} candidates={len(candidates)}"
    )
    return candidates, cutoff_start, cutoff_end


# ==============================================================================
# 3. LAYER 2 — GEMINI 2.5 FLASH + GOOGLE SEARCH GROUNDING VERIFICATION
# ==============================================================================
def resolve_direct_url(url: str) -> str:
    """Resolve Google News RSS & vertexaisearch redirects into clean Direct Article URLs."""
    if not url:
        return ""
    if "news.google.com/rss/articles/" in url or "news.google.com/articles/" in url:
        try:
            from googlenewsdecoder import gnewsdecoder
            res = gnewsdecoder(url, interval=0.4)
            if isinstance(res, dict) and res.get("status") and res.get("decoded_url"):
                return str(res["decoded_url"]).strip()
        except Exception as exc:
            print(f"[URL DECODE WARN] {exc}")
    if "vertexaisearch.cloud.google.com" in url:
        try:
            r = requests.head(url, allow_redirects=False, timeout=8)
            loc = r.headers.get("Location")
            if loc and loc.startswith("http"):
                return loc
            r2 = requests.get(url, allow_redirects=True, timeout=10, stream=True)
            return r2.url
        except Exception:
            return url
    return url


def verify_url_live(url: str) -> bool:
    """Verify URL is reachable (HTTP 2xx/3xx/403-bot-wall allowed, 404/410/5xx/connection error rejected)."""
    if not url or not url.startswith("http"):
        return False
    if "vertexaisearch.cloud.google.com" in url:
        return False
    try:
        r = requests.head(
            url,
            allow_redirects=True,
            timeout=8,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"},
        )
        if r.status_code in (200, 201, 202, 204, 301, 302, 303, 307, 308, 401, 403):
            return True
        if r.status_code == 405:
            r2 = requests.get(
                url,
                allow_redirects=True,
                timeout=8,
                stream=True,
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"},
            )
            return r2.status_code in (200, 201, 202, 204, 301, 302, 303, 307, 308, 401, 403)
        print(f"[URL CHECK FAIL] HTTP {r.status_code} => {url[:90]}")
        return False
    except Exception as exc:
        print(f"[URL CHECK FAIL] {exc} => {url[:90]}")
        return False


def verify_and_extract_cases(date_str: str, cutoff_label: str, candidates: list, prev_links: set):
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("Missing GEMINI_API_KEY secret")

    cand_map = {}
    cand_lines = []
    for idx, c in enumerate(candidates[:40], start=1):
        cand_map[idx] = c.get("rssLink", "")
        cand_lines.append(f"- [ID={idx}] [{c['feed']}] ({c['pubICT']}) {c['title']} ({c['source']})")
    cand_text = "\n".join(cand_lines)

    prompt_with_search = f"""You are a Senior Global Narcotics Intelligence Analyst.
Target Date (T-0): {date_str}
24-Hour Rolling Cutoff (ICT): {cutoff_label}

Below are pre-filtered raw RSS candidates from 23 global/8-language feeds inside this 24-hour window:
{cand_text}

INSTRUCTIONS (STRICT):
1. Use Google Search to verify each genuine LIVE ON-THE-SPOT seizure/arrest from these candidates (and check if any major Thailand/Global airport/port live seizure in this 24h window was missed).
2. APPLY EXECUTIVE TIER — LIVE ON-THE-SPOT ONLY RULES:
   - ONLY 5 target drugs: Heroin, Cocaine, Ketamine, Methamphetamine, Etomidate.
   - EXCLUDE pure cannabis/hashish stories (KEEP only if co-seized with one of the 5 target drugs).
   - EXCLUDE multi-month cumulative investigation totals, court verdicts/sentencings, annual/monthly stats, and drug destruction events.
   - Thailand: keep all notable live busts.
   - Global Etomidate / K-pods / Space Oil: keep all live busts.
   - Global Airports / Seaports / Int'l Mail / Navy / Coast Guard: keep >= 1 kg (or >= $50,000 / >= 1,000 pills).
   - Foreign Domestic (non-Thailand, non-border): keep ONLY >= 100 kg (or >= 1 tonne / >= $1M / Clandestine Lab).
   - Deduplicate cross-language reports of the exact same incident into ONE record.
3. Return ONLY a valid JSON array (no markdown fences) where each object has:
   - "drug": one of ["Methamphetamine", "Cocaine", "Heroin", "Ketamine", "Etomidate"]
   - "drugLabel": Thai + English label, e.g. "Cocaine (โคเคน)" or "Methamphetamine (ยาบ้า)"
   - "amount": concise English-unit quantity string for both map & LINE, e.g. "1.5 tonnes (1,500 kg)", "148 kg", "4.8M pills"
   - "kg": numeric kg estimate (float, 0 if unknown)
   - "pods": numeric etomidate pods count (int, 0 if none)
   - "arrests": integer count of arrested suspects (0 if unknown)
   - "unit": Thai unit ("กิโลกรัม", "เม็ด", "กรัม", "หัวพอต", "หลายรายการ")
   - "origin": concise ENGLISH origin place / departure hub (e.g. "Ecuador", "Colombia", "Istanbul, Turkey", "Northern Border (Myanmar/Laos)", "Mexico")
   - "dest": concise ENGLISH seizure city + country for map label (NEVER Thai-only, e.g. "Durres Port, Albania", "Don Mueang, Bangkok, Thailand", "Auckland, New Zealand", "San Diego, USA", "Hong Kong Int'l Airport")
   - "country": specific arresting country/city in Thai for LINE headline — NEVER write "ต่างประเทศ" or "Overseas", e.g. "เม็กซิโก — ท่าเรือมันซานิโย", "ไนจีเรีย — สนามบินเอนูกู", "ประเทศไทย — ภาคใต้", "บราซิล"
   - "method": concise Thai smuggling/concealment method for LINE headline, e.g. "ตู้คอนเทนเนอร์ / ซุกในหินอ่อน", "เครื่องบินพาณิชย์ / ซุกในกระเป๋าเดินทาง", "เรือเดินทะเล", "รถบรรทุกพ่วง", "ลักลอบข้ามชายแดน"
   - "transportCat": one of ["Air", "Maritime", "Land", "Mail"]
   - "transport": concise ENGLISH transport/concealment mode for map sub-label (e.g. "Fruit Container", "Commercial Air", "Maritime Vessel", "Cross-Border Vehicle", "Clandestine Lab")
   - "suspect": Thai description of suspects
   - "agency": arresting agency name
   - "notes": concise Thai intelligence summary prefixed with "[{date_str} | รอบ {cutoff_label}] "
   - "link": DIRECT article URL (https://...) — NEVER vertexaisearch redirect, NEVER homepage
   - "oCoord": [lon, lat] float pair for REAL trafficking origin/departure hub (MUST differ from dCoord for international, airport, maritime, and cross-border seizures so route arcs render on the map!)
   - "dCoord": [lon, lat] float pair for seizure city/port/airport
"""

    prompt_rss_only = f"""You are a Senior Global Narcotics Intelligence Analyst.
Target Date (T-0): {date_str}
24-Hour Rolling Cutoff (ICT): {cutoff_label}

You DO NOT need web search. Extract and structure the genuine LIVE ON-THE-SPOT narcotics seizures directly from the verified RSS news candidates below (already filtered inside the exact 24-hour window from 23 global/8-language feeds):
{cand_text}

RULES (STRICT):
- ONLY 5 target drugs: Heroin, Cocaine, Ketamine, Methamphetamine, Etomidate.
- EXCLUDE pure cannabis/hashish stories (KEEP only if co-seized with one of the 5 target drugs).
- EXCLUDE multi-month cumulative investigation totals, court verdicts/sentencings, annual/monthly stats, opinion articles, and drug destruction events.
- Thailand: keep all notable live busts. Global Etomidate / K-pods / Space Oil: keep all live busts.
- Global Airports / Seaports / Int'l Mail / Navy / Coast Guard: keep >= 1 kg (or >= $50,000 / >= 1,000 pills).
- Foreign Domestic (non-Thailand, non-border): keep ONLY >= 100 kg (or >= 1 tonne / >= $1M / Clandestine Lab).
- Deduplicate cross-language reports of the exact same incident into ONE record.
- For "candId", return the EXACT integer ID number from "[ID=...]" of the matching candidate line above (DO NOT invent or type URLs manually).
- CRITICAL FOR MAP QUALITY:
  * "dest" MUST be in clear ENGLISH "City, Country" (e.g. "Durres Port, Albania", "Don Mueang, Bangkok, Thailand", "Auckland, New Zealand", "Costa Rica (Pacific)", "Hong Kong Int'l Airport") — NEVER Thai-only!
  * "origin" MUST be the specific ENGLISH origin country/city if stated or strongly implied in the report (e.g. "Brazil", "Ecuador", "Colombia", "Istanbul, Turkey", "Mexico", "Golden Triangle / Laos") — NEVER write vague labels like "International Flight" or "Overseas".
  * "amount" MUST use English units (e.g. "1.4 tonnes", "2 tonnes", "148 kg", "3.3 kg").
  * "transport" MUST be a short ENGLISH concealment/mode label (e.g. "Fruit Container", "Commercial Air", "Pacific Vessel", "Border Vehicle").
  * "oCoord" and "dCoord" MUST be accurate [lon, lat] pairs. ONLY set "oCoord" different from "dCoord" when the news report EXPLICITLY names a specific origin country/city/region (e.g. Brazil, Colombia, Belgium, Malaysia, Nigeria, Golden Triangle). NEVER guess or invent "oCoord" — and NEVER default to Bangkok/Thailand [100.5, 13.75] unless Thailand is explicitly named in the article! If the origin is unknown, generic ("International Mail", "Overseas", "Unknown"), or domestic, you MUST set "oCoord" EQUAL to "dCoord" (single pin, no fake route arc).
- Return ONLY a strict JSON array of objects with exact keys:
  "candId", "drug", "drugLabel", "amount", "kg", "pods", "arrests", "unit", "origin", "dest", "country" (specific Thai arresting country/city — NEVER "ต่างประเทศ" or "Overseas"), "method" (concise Thai smuggling/concealment method), "transportCat", "transport", "suspect", "agency", "notes" (prefixed with "[{date_str} | รอบ {cutoff_label}] "), "oCoord", "dCoord".
"""

    # Try v1beta first (supports newest Gemini 3.x / Flash-Lite + Google Search), then v1 fallback
    from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturesTimeoutError

    resp = None
    last_err = None
    # If RSS already yielded rich live candidates (>=8), try fast rss-only first to avoid wasting free-tier RPM on 429 search quota
    search_modes = (False, True) if len(candidates) >= 8 else (True, False)
    def _parse_gemini_json_array(raw_txt: str) -> list:
        txt = (raw_txt or "").strip()
        txt = re.sub(r"^```(?:json)?\s*", "", txt)
        txt = re.sub(r"\s*```$", "", txt)
        m_arr = re.search(r"\[[\s\S]*\]", txt)
        if not m_arr:
            raise ValueError(f"No JSON array returned. Preview: {txt[:220]}")
        arr_str = m_arr.group(0)
        try:
            res = json.loads(arr_str)
            if isinstance(res, list):
                return res
        except json.JSONDecodeError:
            pass

        # Attempt 2: repair common LLM JSON mistakes (trailing commas, NaN/None/undefined, raw control chars)
        repaired = re.sub(r",\s*([}\]])", r"\1", arr_str)
        repaired = re.sub(r":\s*(?:NaN|undefined|None)\b", ": null", repaired)
        repaired = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", repaired)
        try:
            res = json.loads(repaired)
            if isinstance(res, list):
                print("[GEMINI] Auto-repaired minor malformed JSON from model.")
                return res
        except json.JSONDecodeError:
            pass

        # Attempt 3: salvage every valid {...} object inside the array
        dec = json.JSONDecoder()
        salvaged = []
        idx = 0
        n = len(repaired)
        while idx < n:
            brace = repaired.find("{", idx)
            if brace == -1:
                break
            try:
                obj, end_idx = dec.raw_decode(repaired, brace)
                if isinstance(obj, dict):
                    salvaged.append(obj)
                idx = end_idx
            except json.JSONDecodeError:
                idx = brace + 1
        if salvaged:
            print(f"[GEMINI] Salvaged {len(salvaged)} valid JSON objects from malformed output.")
            return salvaged
        raise ValueError(f"Unparseable JSON array from model. Preview: {arr_str[:220]}")

    parsed = None
    for api_ver in ("v1beta", "v1"):
        ver_client = genai.Client(
            api_key=api_key,
            http_options=types.HttpOptions(api_version=api_ver, timeout=90_000),
        )
        discovered = []
        try:
            for m in ver_client.models.list():
                mname = (getattr(m, "name", "") or "").replace("models/", "")
                actions = getattr(m, "supported_actions", None) or []
                if "gemini" in mname and ("generateContent" in actions or not actions):
                    if not any(bad in mname for bad in ("embedding", "tts", "image", "audio", "robotics", "veo", "lyria")):
                        discovered.append(mname)
            print(f"[GEMINI:{api_ver}] Available models ({len(discovered)}): {discovered[:12]}")
        except Exception as exc:
            print(f"[GEMINI:{api_ver} WARN] models.list() failed: {exc}")

        preferred = [
            "gemini-3.5-flash",
            "gemini-3.5-flash-lite",
            "gemini-3.5-flash-preview",
            "gemini-3.5-flash-lite-preview",
            "gemini-3-flash-preview",
            "gemini-3-flash",
            "gemini-2.5-flash",
            "gemini-2.5-flash-lite",
        ]
        model_queue = [m for m in preferred if m in discovered] + [
            m for m in discovered if "flash" in m and m not in preferred
        ]
        if not model_queue:
            model_queue = ["gemini-3.5-flash", "gemini-2.5-flash", "gemini-2.5-flash-lite"]

        for model_name in model_queue[:6]:
            for use_search in search_modes:
                mode_lbl = "with-search" if use_search else "rss-only"
                try:
                    print(f"[GEMINI:{api_ver}] Trying model={model_name} ({mode_lbl}) ...")
                    if use_search:
                        cfg = types.GenerateContentConfig(
                            tools=[types.Tool(google_search=types.GoogleSearch())],
                            temperature=0.1,
                        )
                        cur_prompt = prompt_with_search
                    else:
                        cfg = types.GenerateContentConfig(
                            response_mime_type="application/json",
                            temperature=0.1,
                        )
                        cur_prompt = prompt_rss_only

                    # Hard 120s wall-clock guard so a stalled Gemini server never hangs GitHub Actions for 25 minutes
                    pool = ThreadPoolExecutor(max_workers=1)
                    fut = pool.submit(
                        ver_client.models.generate_content,
                        model=model_name,
                        contents=cur_prompt,
                        config=cfg,
                    )
                    try:
                        cur_resp = fut.result(timeout=120)
                    finally:
                        pool.shutdown(wait=False, cancel_futures=True)

                    parsed = _parse_gemini_json_array(cur_resp.text or "")
                    resp = cur_resp
                    print(f"[GEMINI:{api_ver}] Model {model_name} ({mode_lbl}) succeeded ({len(parsed)} items).")
                    break
                except FuturesTimeoutError:
                    err_msg = f"Timed out after 120s waiting for {model_name} ({mode_lbl}); falling back to next model"
                    print(f"[GEMINI:{api_ver} WARN] {err_msg}")
                    last_err = TimeoutError(err_msg)
                except Exception as exc:
                    print(f"[GEMINI:{api_ver} WARN] {model_name} ({mode_lbl}) failed: {exc}")
                    last_err = exc
            if parsed is not None:
                break
        if parsed is not None:
            break
    if parsed is None:
        raise RuntimeError(f"All Gemini models failed across v1beta & v1. Last error: {last_err}")

    clean_cases = []
    seen_links = set(prev_links)
    for item in parsed:
        # Never trust LLM-copied long base64 URLs: map directly from exact RSS candidate ID first
        cand_id = item.get("candId")
        raw_link = ""
        if cand_id is not None:
            try:
                raw_link = cand_map.get(int(cand_id), "")
            except Exception:
                raw_link = ""
        if not raw_link:
            raw_link = str(item.get("link", "")).strip()

        direct_link = resolve_direct_url(raw_link)
        if not verify_url_live(direct_link):
            # Fallback to exact uncorrupted RSS link if decoded publisher URL failed
            if raw_link and raw_link != direct_link and verify_url_live(raw_link):
                direct_link = raw_link
            else:
                print(f"[SKIP BROKEN LINK] {item.get('dest','')} => {direct_link[:90]}")
                continue

        if direct_link in seen_links:
            continue
        seen_links.add(direct_link)
        item.pop("candId", None)
        item["date"] = date_str
        item["drugs"] = item.get("drugs") or [item.get("drug", "Cocaine")]
        item["link"] = direct_link

        # ANTI-HALLUCINATION GUARD: never allow fabricated origin coordinates (especially Bangkok/Thailand)
        # when the news report does not explicitly state an origin country.
        orig_l = str(item.get("origin", "")).strip().lower()
        notes_l = str(item.get("notes", "")).strip().lower()
        dest_l = str(item.get("dest", "")).strip().lower()
        d_coord = item.get("dCoord")
        o_coord = item.get("oCoord")
        vague_origins = {
            "", "unknown", "overseas", "international", "international mail",
            "international flight", "international post", "international transit",
            "domestic", "local", "regional", "n/a", "unspecified", "ไม่ระบุ", "ต่างประเทศ",
        }
        is_vague = (orig_l in vague_origins) or any(
            v in orig_l for v in ("unknown", "overseas", "international mail", "international flight", "unspecified", "ไม่ระบุ")
        )
        if isinstance(d_coord, list) and len(d_coord) == 2:
            if is_vague:
                item["oCoord"] = list(d_coord)
            elif isinstance(o_coord, list) and len(o_coord) == 2:
                olon, olat = float(o_coord[0]), float(o_coord[1])
                dlon, dlat = float(d_coord[0]), float(d_coord[1])
                origin_is_thai_box = (97.0 <= olon <= 106.0) and (5.5 <= olat <= 21.0)
                dest_is_thai_box = (97.0 <= dlon <= 106.0) and (5.5 <= dlat <= 21.0)
                thai_mentioned = any(k in (orig_l + " " + notes_l) for k in ("thailand", "bangkok", "suvarnabhumi", "phuket", "chiang", "ไทย", "กรุงเทพ", "สุวรรณภูมิ"))
                if origin_is_thai_box and (not dest_is_thai_box) and (not thai_mentioned):
                    print(f"[GEO GUARD] Blocked hallucinated Thailand oCoord for '{item.get('origin')}' -> '{item.get('dest')}'")
                    item["oCoord"] = list(d_coord)

        clean_cases.append(item)

    print(f"[GEMINI] Verified {len(clean_cases)} clean live cases for {date_str}")
    return clean_cases


# ==============================================================================
# 4. UPDATE EXCEL (.xlsx) WITH OPENPYXL
# ==============================================================================
def update_excel(xlsx_path: Path, date_str: str, cases: list):
    wb = load_workbook(xlsx_path)
    if date_str in wb.sheetnames:
        del wb[date_str]
    ws = wb.create_sheet(title=date_str, index=0)

    headers = [
        "ลำดับ", "ประเภทยา", "ปริมาณยา", "หน่วยวัด", "ต้นทาง", "ปลายทาง",
        "ประเภทของการลำเลียง", "ชื่อผู้ถูกจับกุม", "หน่วยงานที่จับกุม", "ข้อมูลสำคัญอื่นๆ", "ลิงค์ต้นทาง",
    ]
    hdr_fill = PatternFill(start_color="162B4A", end_color="162B4A", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[1].height = 28

    for idx, item in enumerate(cases, start=1):
        r = idx + 1
        vals = [
            str(idx),
            item.get("drugLabel", item.get("drug", "")),
            item.get("amount", ""),
            item.get("unit", ""),
            item.get("origin", ""),
            item.get("dest", ""),
            item.get("transport", ""),
            item.get("suspect", ""),
            item.get("agency", ""),
            item.get("notes", ""),
            item.get("link", ""),
        ]
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
            if col_idx == 11 and str(val).startswith("http"):
                cell.hyperlink = str(val)
                cell.font = Font(color="0563C1", underline="single")

    widths = [8, 26, 28, 14, 30, 32, 32, 28, 30, 52, 42]
    for col_idx, w in enumerate(widths, start=1):
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = w

    wb.save(xlsx_path)
    print(f"[EXCEL] Added sheet {date_str} ({len(cases)} rows)")


# ==============================================================================
# 5. RENDER 1920x1080 HD DARK TACTICAL GIS WORLD MAP (2x SUPERSAMPLED PILLOW)
# ==============================================================================
def render_world_map(dash_html_path: Path, out_jpg: Path, date_str: str, cutoff_label: str, cases: list):
    W, H = 1920, 1080
    S = 2  # 2x supersampling (3840x2160 -> LANCZOS downsample to 1920x1080 for crisp anti-aliasing)
    SW, SH = W * S, H * S

    # Deep vertical navy gradient background
    img = Image.new("RGBA", (SW, SH), (7, 13, 25, 255))
    draw = ImageDraw.Draw(img, "RGBA")
    for y in range(0, SH, 4):
        t = y / float(SH)
        r = int(8 + (4 - 8) * t)
        g = int(16 + (9 - 16) * t)
        b = int(32 + (18 - 32) * t)
        draw.rectangle([0, y, SW, y + 4], fill=(r, g, b, 255))

    # Ultra-subtle tactical lat/lon grid (matching original HD map)
    for x in range(0, SW + 1, 96 * S):
        draw.line([(x, 0), (x, SH)], fill=(56, 189, 248, 12), width=1)
    for y in range(0, SH + 1, 90 * S):
        draw.line([(0, y), (SW, y)], fill=(56, 189, 248, 12), width=1)

    scale_x = SW / 1000.0
    scale_y = (SH - 80 * S) / 500.0
    offset_y = 60.0 * S

    # Parse real Natural Earth SVG path from Dashboard HTML
    html_text = dash_html_path.read_text(encoding="utf-8", errors="ignore")
    m = re.search(r'id="naturalEarthCountries"\s+d="([^"]+)"', html_text)
    if m:
        for poly_str in m.group(1).split("Z"):
            pts = [
                (float(x) * scale_x, float(y) * scale_y + offset_y)
                for x, y in re.findall(r"(-?\d+(?:\.\d+)?),(-?\d+(?:\.\d+)?)", poly_str)
            ]
            if len(pts) >= 3:
                draw.polygon(pts, fill=(21, 34, 56, 255), outline=(56, 189, 248, 125))

    def project(lon: float, lat: float):
        px = ((lon + 180.0) / 360.0) * 1000.0 * scale_x
        py = ((90.0 - lat) / 150.0) * 500.0 * scale_y + offset_y
        return px, py

    def load_font(size_1x: int, bold: bool = False):
        sz = int(size_1x * S)
        candidates = (
            [
                "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
                "C:/Windows/Fonts/segoeuib.ttf",
                "C:/Windows/Fonts/arialbd.ttf",
            ]
            if bold
            else [
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
                "C:/Windows/Fonts/segoeui.ttf",
                "C:/Windows/Fonts/arial.ttf",
            ]
        )
        for fp in candidates:
            if os.path.exists(fp):
                return ImageFont.truetype(fp, sz)
        return ImageFont.load_default()

    f_main = load_font(27, bold=True)
    f_sub_hdr = load_font(14, bold=False)
    f_leg_hdr = load_font(13, bold=True)
    f_leg = load_font(13, bold=False)
    f_pin_t = load_font(14, bold=True)
    f_pin_s = load_font(12, bold=False)
    f_wm = load_font(12, bold=True)

    colors = {
        "Methamphetamine": (249, 115, 22),
        "Cocaine": (56, 189, 248),
        "Heroin": (244, 63, 94),
        "Ketamine": (168, 85, 247),
        "Etomidate": (16, 185, 129),
    }
    legend_labels = {
        "Methamphetamine": "Methamphetamine (Yaba / Ice)",
        "Cocaine": "Cocaine",
        "Heroin": "Heroin",
        "Ketamine": "Ketamine",
        "Etomidate": "Etomidate (K-Pods)",
    }

    def ascii_clean(val: str, fallback: str = "") -> str:
        s = str(val or "")
        for th, en in [("ตัน", " tonnes"), ("กิโลกรัม", " kg"), ("กก.", " kg"), ("กรัม", " g"), ("เม็ด", " pills"), ("หัวพอต", " pods")]:
            s = s.replace(th, en)
        s = re.sub(r"[^\x20-\x7E]", "", s).strip(" ()-,/|")
        s = re.sub(r"\s+", " ", s)
        return s or fallback

    # 1. Draw all smooth glowing Bezier route arcs + origin/destination markers first
    present_drugs = []
    pin_items = []
    for item in cases:
        drug = item.get("drug", "Cocaine")
        if drug not in present_drugs and drug in colors:
            present_drugs.append(drug)
        col = colors.get(drug, (56, 189, 248))
        oc = item.get("oCoord") or [0, 0]
        dc = item.get("dCoord") or oc
        p1 = project(float(oc[0]), float(oc[1]))
        p2 = project(float(dc[0]), float(dc[1]))

        dist = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
        if dist > 18 * S:
            mx = (p1[0] + p2[0]) / 2.0
            my = (p1[1] + p2[1]) / 2.0 - min(145.0 * S, dist * 0.25)
            curve = []
            steps = 48
            for step in range(steps + 1):
                t = step / float(steps)
                cx = (1 - t) ** 2 * p1[0] + 2 * (1 - t) * t * mx + t ** 2 * p2[0]
                cy = (1 - t) ** 2 * p1[1] + 2 * (1 - t) * t * my + t ** 2 * p2[1]
                curve.append((cx, cy))
            draw.line(curve, fill=(col[0], col[1], col[2], 65), width=int(5.5 * S), joint="curve")
            draw.line(curve, fill=(col[0], col[1], col[2], 235), width=int(2.0 * S), joint="curve")

        # Destination glowing pin (delicate halo + crisp core matching original HD map)
        px, py = p2
        draw.ellipse([px - 11 * S, py - 11 * S, px + 11 * S, py + 11 * S], fill=(col[0], col[1], col[2], 85))
        draw.ellipse([px - 5.5 * S, py - 5.5 * S, px + 5.5 * S, py + 5.5 * S], fill=(col[0], col[1], col[2], 255))
        pin_items.append((px, py, col, item))

    # 2. Cluster nearby pins (within 70px @ 1x) so nearby hubs group cleanly without merging separate countries
    clusters = []
    cluster_radius = 70.0 * S
    for px, py, col, item in pin_items:
        merged = False
        for cl in clusters:
            if math.hypot(px - cl["px"], py - cl["py"]) <= cluster_radius:
                cl["items"].append(item)
                n = len(cl["items"])
                cl["px"] = (cl["px"] * (n - 1) + px) / n
                cl["py"] = (cl["py"] * (n - 1) + py) / n
                merged = True
                break
        if not merged:
            clusters.append({"px": px, "py": py, "col": col, "items": [item]})

    # 3. Reserved exclusion zones (Title banner top-left, Legend bottom-left)
    leg_drugs = present_drugs if present_drugs else list(colors.keys())
    leg_h = (42 + len(leg_drugs) * 24 + 14) * S
    banner_box = (28 * S, 22 * S, 948 * S, 104 * S)
    legend_box = (28 * S, SH - leg_h - 28 * S, 368 * S, SH - 28 * S)
    placed_boxes = [banner_box, legend_box]

    def boxes_overlap(a, b, pad=10 * S):
        return not (a[2] + pad < b[0] or a[0] - pad > b[2] or a[3] + pad < b[1] or a[1] - pad > b[3])

    def short_drug(d: str) -> str:
        return {"Methamphetamine": "Meth", "Etomidate": "Etomidate"}.get(d, d)

    th_to_en_place = [
        ("ประเทศไทย", "Thailand"), ("ไทย", "Thailand"), ("ฮ่องกง", "Hong Kong"),
        ("นิวซีแลนด์", "New Zealand"), ("ออสเตรเลีย", "Australia"), ("แอลเบเนีย", "Albania"),
        ("คอสตาริกา", "Costa Rica"), ("บราซิล", "Brazil"), ("สหรัฐอเมริกา", "USA"),
        ("เม็กซิโก", "Mexico"), ("โคลอมเบีย", "Colombia"), ("สเปน", "Spain"),
        ("เนเธอร์แลนด์", "Netherlands"), ("เบลเยียม", "Belgium"), ("ฝรั่งเศส", "France"),
        ("เยอรมนี", "Germany"), ("อิตาลี", "Italy"), ("อังกฤษ", "UK"),
        ("อินเดีย", "India"), ("มาเลเซีย", "Malaysia"), ("สิงคโปร์", "Singapore"),
        ("อินโดนีเซีย", "Indonesia"), ("ฟิลิปปินส์", "Philippines"), ("เวียดนาม", "Vietnam"),
        ("ญี่ปุ่น", "Japan"), ("เกาหลีใต้", "South Korea"), ("จีน", "China"), ("ไต้หวัน", "Taiwan"),
        ("มาเก๊า", "Macau"), ("เนปาล", "Nepal"), ("ศรีลังกา", "Sri Lanka"), ("บังกลาเทศ", "Bangladesh"),
        ("ไนจีเรีย", "Nigeria"), ("กานา", "Ghana"), ("แอฟริกาใต้", "South Africa"),
        ("ตุรกี", "Turkey"), ("ดูไบ", "Dubai, UAE"), ("แคนาดา", "Canada"), ("เปรู", "Peru"),
        ("เอกวาดอร์", "Ecuador"), ("ปานามา", "Panama"), ("ตรินิแดด", "Trinidad & Tobago"),
    ]

    def pick_cluster_label(items_list: list) -> str:
        for it in items_list:
            cand = ascii_clean(it.get("dest", ""), "")
            if cand and cand.lower() not in ("overseas", "international", "unknown"):
                return cand[:34]
        for it in items_list:
            ctry = str(it.get("country", ""))
            for th, en in th_to_en_place:
                if th in ctry:
                    ag = ascii_clean(it.get("agency", ""), "")
                    return f"{en} ({ag[:12]})" if ag else en
        for it in items_list:
            cand = ascii_clean(it.get("origin", ""), "")
            if cand and cand.lower() not in ("overseas", "international", "unknown"):
                return cand[:30]
        for it in items_list:
            cand = ascii_clean(it.get("agency", ""), "")
            if cand:
                return cand[:28]
        return "Global Operation"

    # 4. Draw crisp rounded callout boxes with smart 16-direction collision avoidance
    candidate_offsets = [
        (32, -54), (-32, -54), (32, 26), (-32, 26),
        (0, -82), (0, 56), (90, -90), (-90, -90),
        (90, 68), (-90, 68), (150, -30), (-150, -30),
        (0, -135), (0, 110), (160, -110), (-160, -110),
    ]

    for cl in clusters[:14]:
        px, py, col, cl_items = cl["px"], cl["py"], cl["col"], cl["items"]
        if len(cl_items) == 1:
            it = cl_items[0]
            title_txt = ascii_clean(it.get("dest", ""), pick_cluster_label(cl_items))[:38]
            amt = ascii_clean(it.get("amount", ""), "")
            drug_nm = ascii_clean(it.get("drug", ""), "")
            sub_txt = f"{amt} {drug_nm}".strip()[:48] if amt else drug_nm
        else:
            hub = pick_cluster_label(cl_items)
            title_txt = f"{hub} ({len(cl_items)} Ops)"
            parts = []
            for it in cl_items[:3]:
                a = ascii_clean(it.get("amount", ""), "")
                d = short_drug(ascii_clean(it.get("drug", ""), ""))
                piece = f"{a} {d}".strip() if a else d
                if piece and (not parts or len(" + ".join(parts + [piece])) <= 56):
                    parts.append(piece)
            sub_txt = " + ".join(parts) or f"{len(cl_items)} Seizures"

        tb1 = draw.textbbox((0, 0), title_txt, font=f_pin_t)
        tb2 = draw.textbbox((0, 0), sub_txt, font=f_pin_s)
        tw = max(tb1[2] - tb1[0], tb2[2] - tb2[0])
        bw = tw + 28 * S
        bh = 50 * S

        best_box = None
        for ox, oy in candidate_offsets:
            if ox < 0:
                bx = px + ox * S - bw
            elif ox == 0:
                bx = px - bw / 2.0
            else:
                bx = px + ox * S
            by = py + oy * S
            bx = max(22 * S, min(SW - bw - 22 * S, bx))
            by = max(122 * S, min(SH - bh - 22 * S, by))
            cand = (bx, by, bx + bw, by + bh)
            if not any(boxes_overlap(cand, pb) for pb in placed_boxes):
                best_box = cand
                break

        if best_box is None:
            bx = max(22 * S, min(SW - bw - 22 * S, px + 26 * S))
            by = max(122 * S, min(SH - bh - 22 * S, py - bh / 2.0))
            best_box = (bx, by, bx + bw, by + bh)

        placed_boxes.append(best_box)
        bx1, by1, bx2, by2 = best_box

        # Leader line from pin to closest edge of callout box
        cx = max(bx1, min(bx2, px))
        cy = max(by1, min(by2, py))
        draw.line([(px, py), (cx, cy)], fill=(col[0], col[1], col[2], 165), width=int(1.3 * S))

        # Sharp tactical rectangular callout box (exact match to original HD map)
        draw.rectangle([bx1, by1, bx2, by2], fill=(10, 18, 34, 228), outline=(col[0], col[1], col[2], 215), width=int(1.4 * S))
        draw.text((bx1 + 9 * S, by1 + 6 * S), title_txt, font=f_pin_t, fill=(255, 255, 255, 255))
        draw.text((bx1 + 9 * S, by1 + 25 * S), sub_txt, font=f_pin_s, fill=(203, 213, 225, 255))

    # 5. Executive Title Banner (Top-Left, sharp tactical rectangle)
    try:
        dt_disp = datetime.strptime(date_str, "%d-%m-%Y")
        prev_disp = dt_disp - timedelta(days=1)
        banner_sub = (
            f"{dt_disp.strftime('%d %B %Y').upper()}  |  "
            f"24H CUTOFF: {prev_disp.strftime('%d %b').upper()} 08:01 - {dt_disp.strftime('%d %b').upper()} 08:00 ICT  |  "
            f"{len(cases)} GLOBAL OPERATIONS"
        )
    except Exception:
        banner_sub = f"{date_str}  |  24H CUTOFF (ICT)  |  {len(cases)} GLOBAL OPERATIONS"

    bx1, by1, bx2, by2 = banner_box
    draw.rectangle([bx1, by1, bx2, by2], fill=(7, 13, 25, 225), outline=(56, 189, 248, 180), width=2 * S)
    draw.text((bx1 + 18 * S, by1 + 10 * S), "GLOBAL NARCOTICS INTELLIGENCE MAP", font=f_main, fill=(255, 255, 255, 255))
    draw.text((bx1 + 20 * S, by1 + 48 * S), banner_sub, font=f_sub_hdr, fill=(125, 211, 252, 255))

    # 6. Substance Classification Legend (Bottom-Left, sharp tactical rectangle)
    lx1, ly1, lx2, ly2 = legend_box
    draw.rectangle([lx1, ly1, lx2, ly2], fill=(7, 13, 25, 225), outline=(56, 189, 248, 180), width=2 * S)
    draw.text((lx1 + 16 * S, ly1 + 11 * S), "SUBSTANCE CLASSIFICATION", font=f_leg_hdr, fill=(125, 211, 252, 255))
    cy_leg = ly1 + 38 * S
    for dkey in leg_drugs:
        col = colors[dkey]
        draw.ellipse([lx1 + 18 * S, cy_leg + 3 * S, lx1 + 30 * S, cy_leg + 15 * S], fill=(col[0], col[1], col[2], 255))
        draw.text((lx1 + 40 * S, cy_leg), legend_labels.get(dkey, dkey), font=f_leg, fill=(255, 255, 255, 255))
        cy_leg += 24 * S

    # Downsample 2x -> 1920x1080 with LANCZOS for silky-smooth anti-aliasing
    final_img = img.convert("RGB").resize((W, H), Image.Resampling.LANCZOS)
    final_img.save(out_jpg, format="JPEG", quality=93, subsampling=0)
    print(f"[MAP] Saved HD 2x-supersampled {out_jpg.name} ({out_jpg.stat().st_size:,} bytes)")


# ==============================================================================
# 6. UPDATE DASHBOARD, JSON DB, CATBOX UPLOAD & LINE OA BROADCAST
# ==============================================================================
def prepend_dashboard_html(dash_path: Path, date_str: str, cutoff_label: str, cases: list):
    html = dash_path.read_text(encoding="utf-8")
    js_lines = [f"      // --- {date_str} (ล่าสุด: {len(cases)} cases | รอบ {cutoff_label}) ---"]
    for c in cases:
        js_lines.append("      " + json.dumps(c, ensure_ascii=False) + ",")
    block = "\n".join(js_lines) + "\n"

    m = re.search(r"const DATA = \[\s*\n", html)
    if not m:
        raise RuntimeError("Could not find 'const DATA = [' in Dashboard HTML")
    new_html = html[: m.end()] + block + html[m.end() :]
    dash_path.write_text(new_html, encoding="utf-8")
    print(f"[DASHBOARD] Prepended {len(cases)} cases for {date_str}")


def upload_catbox(jpg_path: Path) -> str:
    """Upload map JPEG using curl with hard --max-time wall-clock cap so it can NEVER hang the 25m job."""
    ua = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"

    # Host 1 (Primary): freeimage.host (permanent direct iili.io HTTPS URL, works reliably on GitHub Actions)
    try:
        res = subprocess.run(
            [
                "curl", "-4", "-sSL", "--connect-timeout", "10", "--max-time", "25",
                "-A", ua,
                "-F", "key=6d207e02198a847aa98d0a2a901485a5",
                "-F", "format=json",
                "-F", f"source=@{jpg_path}",
                "https://freeimage.host/api/1/upload",
            ],
            capture_output=True, text=True, timeout=30,
        )
        if res.returncode == 0 and res.stdout.strip().startswith("{"):
            url = json.loads(res.stdout).get("image", {}).get("url", "").strip()
            if url.startswith("https://"):
                print(f"[MAP HOST] Uploaded to freeimage.host: {url}")
                return url
        print(f"[FREEIMAGE WARN] rc={res.returncode} out={res.stdout[:120]!r} err={res.stderr[:120]!r}")
    except Exception as exc:
        print(f"[FREEIMAGE WARN] {exc}")

    # Host 2 (Fallback): catbox.moe via curl (hard 20s cap)
    try:
        res = subprocess.run(
            [
                "curl", "-4", "-sSL", "--connect-timeout", "10", "--max-time", "20",
                "-A", ua,
                "-F", "reqtype=fileupload",
                "-F", f"fileToUpload=@{jpg_path}",
                "https://catbox.moe/user/api.php",
            ],
            capture_output=True, text=True, timeout=25,
        )
        out = res.stdout.strip()
        if res.returncode == 0 and out.startswith("https://files.catbox.moe/"):
            print(f"[MAP HOST] Uploaded to catbox.moe: {out}")
            return out
        print(f"[CATBOX WARN] rc={res.returncode} out={out[:120]!r}")
    except Exception as exc:
        print(f"[CATBOX WARN] {exc}")

    # Host 3 (Last-resort fallback): litterbox.catbox.moe (72h direct HTTPS URL so LINE broadcast still has the map)
    try:
        res = subprocess.run(
            [
                "curl", "-4", "-sSL", "--connect-timeout", "10", "--max-time", "20",
                "-A", ua,
                "-F", "reqtype=fileupload",
                "-F", "time=72h",
                "-F", f"fileToUpload=@{jpg_path}",
                "https://litterbox.catbox.moe/resources/internals/api.php",
            ],
            capture_output=True, text=True, timeout=25,
        )
        out = res.stdout.strip()
        if res.returncode == 0 and out.startswith("https://"):
            print(f"[MAP HOST] Uploaded to litterbox fallback: {out}")
            return out
        print(f"[LITTERBOX WARN] rc={res.returncode} out={out[:120]!r}")
    except Exception as exc:
        print(f"[LITTERBOX WARN] {exc}")

    return ""


def send_line_broadcast(date_str: str, cutoff_label: str, cases: list, img_url: str):
    token = os.environ.get("LINE_CHANNEL_ACCESS_TOKEN", "").strip()
    if not token:
        print("[LINE] Skipped (missing LINE_CHANNEL_ACCESS_TOKEN)")
        return

    body_contents = []
    for i, c in enumerate(cases[:25], start=1):
        if i > 1:
            body_contents.append({"type": "separator", "margin": "sm", "color": "#1E293B"})
        row = {
            "type": "box",
            "layout": "horizontal",
            "spacing": "sm",
            "margin": "sm",
            "alignItems": "center",
            "contents": [
                {
                    "type": "box",
                    "layout": "vertical",
                    "flex": 4,
                    "contents": [
                        {
                            "type": "text",
                            "text": (
                                f"{i}. {c.get('country') or c.get('dest', '')} ({c.get('method') or c.get('transport', '')})"
                                if (c.get("method") or c.get("transport"))
                                else f"{i}. {c.get('country') or c.get('dest', '')}"
                            ),
                            "size": "xs",
                            "weight": "bold",
                            "color": "#F8FAFC",
                            "wrap": True,
                        },
                        {
                            "type": "text",
                            "text": (
                                f"{c.get('origin')} - {c.get('drugLabel', c.get('drug', ''))} | {c.get('amount', '')}"
                                if c.get("origin") and str(c.get("origin")).strip().lower() not in ("", "ไม่ระบุ", "unknown", "n/a", "-")
                                else f"{c.get('drugLabel', c.get('drug', ''))} | {c.get('amount', '')}"
                            ),
                            "size": "xxs",
                            "color": "#94A3B8",
                            "wrap": True,
                            "margin": "xs",
                        },
                    ],
                }
            ],
        }
        link = str(c.get("link", ""))
        if link.startswith("http"):
            row["contents"].append(
                {
                    "type": "box",
                    "layout": "vertical",
                    "flex": 0,
                    "backgroundColor": "#0284C7",
                    "cornerRadius": "md",
                    "paddingAll": "6px",
                    "paddingStart": "10px",
                    "paddingEnd": "10px",
                    "action": {"type": "uri", "label": "อ่านข่าว", "uri": link},
                    "contents": [{"type": "text", "text": "อ่านข่าว ↗", "size": "xxs", "weight": "bold", "color": "#FFFFFF", "align": "center"}],
                }
            )
        body_contents.append(row)

    flex_msg = {
        "type": "flex",
        "altText": f"รายงานยาเสพติดประจำวันที่ {date_str} ({len(cases)} คดี)",
        "contents": {
            "type": "bubble",
            "size": "giga",
            "header": {
                "type": "box",
                "layout": "vertical",
                "backgroundColor": "#0F172A",
                "paddingAll": "14px",
                "contents": [
                    {"type": "text", "text": "DUGDUG CENTER DAILY BRIEFING", "size": "xxs", "weight": "bold", "color": "#38BDF8"},
                    {"type": "text", "text": f"รายงานยาเสพติดวันที่ {date_str} ({len(cases)} คดี)", "size": "md", "weight": "bold", "color": "#FFFFFF", "margin": "xs", "wrap": True},
                    {"type": "text", "text": f"รอบตัดยอด: {cutoff_label}", "size": "xxs", "color": "#94A3B8", "margin": "xs", "wrap": True},
                ],
            },
            "body": {
                "type": "box",
                "layout": "vertical",
                "backgroundColor": "#0B1324",
                "paddingAll": "12px",
                "spacing": "xs",
                "contents": body_contents,
            },
        },
        "quickReply": {
            "items": [
                {"type": "action", "action": {"type": "message", "label": "⏪ ดูเมื่อวาน", "text": "เมื่อวาน"}},
                {"type": "action", "action": {"type": "message", "label": "🗂️ ย้อนหลังทั้งหมด", "text": "เลือกวันที่ย้อนหลัง"}},
                {"type": "action", "action": {"type": "message", "label": "📊 รายงาน ธ.ค.", "text": "รายงาน ธ.ค."}},
                {"type": "action", "action": {"type": "message", "label": "🇹🇭 สรุปไทย ธ.ค.", "text": "สรุป ไทย ธ.ค."}},
                {"type": "action", "action": {"type": "message", "label": "🧪 เอโทมิเดต", "text": "สรุป เอโทมิเดต"}},
                {"type": "action", "action": {"type": "message", "label": "📋 เมนูหลัก", "text": "เมนู"}},
            ]
        },
    }

    messages = []
    if img_url:
        messages.append({"type": "image", "originalContentUrl": img_url, "previewImageUrl": img_url})
    messages.append(flex_msg)

    r = requests.post(
        "https://api.line.me/v2/bot/message/broadcast",
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json; charset=utf-8"},
        json={"messages": messages},
        timeout=20,
    )
    r.raise_for_status()
    print(f"[LINE] Broadcast sent OK ({len(cases)} cases, imgUrl={img_url})")


# ==============================================================================
# MAIN ORCHESTRATOR
# ==============================================================================
def main():
    folder_id = os.environ.get("GDRIVE_FOLDER_ID", "").strip()
    if not folder_id:
        raise RuntimeError("Missing GDRIVE_FOLDER_ID secret")
    dry_run = os.environ.get("DRY_RUN", "false").lower() == "true"

    service = get_drive_service()
    xlsx_path = WORK_DIR / XLSX_NAME
    dash_path = WORK_DIR / DASH_NAME
    db_path = WORK_DIR / DB_JSON_NAME
    map_urls_path = WORK_DIR / MAP_URLS_NAME

    if not drive_download(service, folder_id, XLSX_NAME, xlsx_path):
        raise RuntimeError(f"Could not find {XLSX_NAME} in Google Drive folder {folder_id}")
    drive_download(service, folder_id, DASH_NAME, dash_path)
    drive_download(service, folder_id, DB_JSON_NAME, db_path)
    drive_download(service, folder_id, MAP_URLS_NAME, map_urls_path)

    wb = load_workbook(xlsx_path, read_only=True)
    existing_sheets = set(wb.sheetnames)
    wb.close()

    # Determine target dates (supports auto-backfill if any day was missed)
    target_env = os.environ.get("TARGET_DATE", "").strip()
    now_ict = datetime.now(ICT)

    # STRICT 08:00 ICT CUTOFF GUARD: never run early (e.g. 02:53 ICT from misconfigured trigger timezone)
    if not target_env and now_ict.hour < 8:
        if now_ict.hour == 7 and now_ict.minute >= 50:
            wait_sec = (8 * 60 - (now_ict.hour * 60 + now_ict.minute)) * 60 - now_ict.second + 30
            if wait_sec > 0:
                print(f"[GUARD] Now is {now_ict.strftime('%H:%M:%S ICT')}; waiting {wait_sec}s until 08:00:30 ICT cutoff completes...")
                time.sleep(wait_sec)
                now_ict = datetime.now(ICT)
        else:
            print(f"[GUARD] Current time {now_ict.strftime('%d-%m-%Y %H:%M ICT')} is before 08:00 ICT cutoff. Exiting cleanly to protect 24h window.")
            return

    end_dt = datetime.strptime(target_env, "%d-%m-%Y").replace(tzinfo=ICT) if target_env else now_ict

    # Find latest daily sheet DD-MM-YYYY
    daily_dates = []
    for s in existing_sheets:
        if re.match(r"^\d{2}-\d{2}-\d{4}$", s):
            daily_dates.append(datetime.strptime(s, "%d-%m-%Y").replace(tzinfo=ICT))
    latest_dt = max(daily_dates) if daily_dates else (end_dt - timedelta(days=1))

    pending_dates = []
    cur = latest_dt + timedelta(days=1)
    while cur.date() <= end_dt.date():
        pending_dates.append(cur)
        cur += timedelta(days=1)

    if not pending_dates:
        print(f"[INFO] Already up to date through {end_dt.strftime('%d-%m-%Y')}. Exiting cleanly.")
        return

    db_obj = json.loads(db_path.read_text(encoding="utf-8-sig")) if db_path.exists() else {"cases": []}
    map_urls = json.loads(map_urls_path.read_text(encoding="utf-8-sig")) if map_urls_path.exists() else {}
    prev_links = {c.get("link", "") for c in db_obj.get("cases", [])}

    for day_dt in pending_dates:
        date_str = day_dt.strftime("%d-%m-%Y")
        prev_str = (day_dt - timedelta(days=1)).strftime("%d-%m-%Y")
        cutoff_label = f"{prev_str} 08:01 น. – {date_str} 08:00 น."
        print(f"\n================ PROCESSING {date_str} ({cutoff_label}) ================")

        candidates, _, _ = fetch_rss_candidates(day_dt, when_days=max(2, (now_ict.date() - day_dt.date()).days + 2))
        if not candidates:
            raise RuntimeError(f"RSS sweeper returned 0 candidates for {date_str} (likely temporary Google News rate limit). Failing job so GitHub notifies instead of silent green.")
        cases = verify_and_extract_cases(date_str, cutoff_label, candidates, prev_links)
        if not cases:
            print(f"[WARN] No verified live cases found for {date_str}; skipping writes.")
            continue

        update_excel(xlsx_path, date_str, cases)
        map_jpg = WORK_DIR / f"แผนที่เส้นทางการลำเลียงยาเสพติด_{date_str}.jpeg"
        render_world_map(dash_path, map_jpg, date_str, cutoff_label, cases)
        prepend_dashboard_html(dash_path, date_str, cutoff_label, cases)

        db_obj["cases"] = cases + db_obj.get("cases", [])
        db_obj["totalCases"] = len(db_obj["cases"])
        db_obj["latestDate"] = date_str
        db_obj["updatedAt"] = datetime.now(ICT).isoformat()
        db_path.write_text(json.dumps(db_obj, ensure_ascii=False, indent=2), encoding="utf-8")

        img_url = ""
        if not dry_run:
            # Host 1 (Unblockable Google Infrastructure): update latest_daily_map.jpg on Google Drive CDN
            img_url = drive_host_latest_map(service, folder_id, map_jpg, date_str)
        if not img_url:
            img_url = upload_catbox(map_jpg)
        if img_url:
            map_urls[date_str] = img_url
            map_urls_path.write_text(json.dumps(map_urls, ensure_ascii=False, indent=2), encoding="utf-8")

        if not dry_run:
            drive_upload_or_update(
                service, folder_id, xlsx_path,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            drive_upload_or_update(service, folder_id, dash_path, "text/html")
            drive_upload_or_update(service, folder_id, db_path, "application/json")
            drive_upload_or_update(service, folder_id, map_urls_path, "application/json")
            try:
                send_line_broadcast(date_str, cutoff_label, cases, img_url)
            except Exception as line_err:
                print(f"[LINE WARN] Broadcast skipped/failed (likely monthly free quota 300/300): {line_err}")
                print("[LINE WARN] Excel, Dashboard, JSON, and latest_daily_map.jpg are already synced — LINE Rich Menu Reply API ('แผนที่ + ข่าววันนี้') works immediately.")
        else:
            print(f"[DRY_RUN] Skipped Drive upload & LINE broadcast for {date_str}")

        for c in cases:
            prev_links.add(c.get("link", ""))

    print("\n[SUCCESS] Cloud Narcotics Intelligence Pipeline finished.")


if __name__ == "__main__":
    main()
