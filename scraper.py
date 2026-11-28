# -*- coding: utf-8 -*-
"""Scraper history perawatan & perbaikan mesin PMP -> Excel + JSON GitHub Pages.

Sumber:
  - Job PMP (Selenium): pekerjaan berstatus Done, personil, mesin, submesin, jadwal.
  - AppSheet (API Find): detail pekerjaan, PIC, waktu, durasi.

Catatan:
  - Kolom Gejala / Temuan, Analisa Kerusakan, Penyebab / Root Cause,
    Tindakan Perbaikan, dan Saran Pemeriksaan sengaja dikosongkan agar diisi
    bertahap oleh PIC melalui pop-up / notifikasi periodik.
  - Menghasilkan file Excel bulanan dan `data/dashboard_data.json` untuk GitHub Pages.
"""

import os
import re
import sys
import json
import time
import shutil
import hashlib
from collections import defaultdict
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
from urllib.parse import urlencode

import requests
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(BASE_DIR, ".env")
load_dotenv(dotenv_path=ENV_PATH, override=False)

TZ = ZoneInfo("Asia/Jakarta")
LOGIN_URL = "http://job.pmp.web.id/login/"
BASE_URL = "http://job.pmp.web.id/"
APPSHEET_TABLE = os.getenv("APPSHEET_TABLE", "Trial").strip()
APPSHEET_APP_ID = os.getenv("APPSHEET_APP_ID", "").strip()
APPSHEET_ACCESS_KEY = os.getenv("APPSHEET_ACCESS_KEY", "").strip()
USERNAME = os.getenv("SCRAPER_USERNAME", "").strip()
PASSWORD = os.getenv("SCRAPER_PASSWORD", "").strip()
HEADLESS = os.getenv("HEADLESS", "true").strip().lower() in ("1", "true", "yes", "ya")
PAGE_LOAD_TIMEOUT = 30
WAIT_TIMEOUT = 25
MAX_PAGES = 100
OUTPUT_DIR = BASE_DIR
QUEUE_STATE_PATH = os.path.join(OUTPUT_DIR, "queue_pertanyaan_pic.json")
DASHBOARD_JSON_PATH = os.path.join(OUTPUT_DIR, "data", "dashboard_data.json")

DEFAULT_BATCH_SIZE = int(os.getenv("PIC_QUESTION_BATCH_SIZE", "3"))
DEFAULT_COOLDOWN_MINUTES = int(os.getenv("PIC_QUESTION_COOLDOWN_MINUTES", "120"))

PIC_INPUT_COLUMNS = [
    "Gejala / Temuan",
    "Analisa Kerusakan",
    "Penyebab / Root Cause",
    "Tindakan Perbaikan",
    "Saran Pemeriksaan",
]

FIELD_ALIASES = {
    "detail": ["Detil Pekerjaan", "Detail Pekerjaan", "Pekerjaan", "Uraian Pekerjaan", "Keterangan"],
    "date": ["Tanggal", "Tanggal Pekerjaan", "Tanggal Perbaikan", "Date"],
    "machine": ["Mesin", "Nama Mesin"],
    "submachine": ["Sub Mesin", "Submesin", "Nama Sub Mesin"],
    "person": ["PIC", "Personil", "Teknisi", "Pelaksana"],
    "start": ["Waktu Mulai Pekerjaan", "Jam Mulai", "Waktu Mulai", "Start Time"],
    "end": ["Waktu Selesai Pekerjaan", "Jam Selesai", "Waktu Selesai", "End Time"],
    "duration": ["Durasi Pekerjaan", "Durasi Pekerjaan (Menit)", "Durasi"],
    "status": ["Status", "Status Pekerjaan"],
}

MONTH_NAMES_ID = {
    1: "JAN", 2: "FEB", 3: "MAR", 4: "APR", 5: "MEI", 6: "JUN",
    7: "JUL", 8: "AGU", 9: "SEP", 10: "OKT", 11: "NOV", 12: "DES"
}

HISTORY_HEADERS = [
    "Tanggal", "Waktu Mulai", "Waktu Selesai", "Durasi (menit)", "Jenis Pekerjaan",
    "Mesin", "Sub Mesin", "Detail Pekerjaan", "Gejala / Temuan", "Analisa Kerusakan",
    "Penyebab / Root Cause", "Tindakan Perbaikan", "Saran Pemeriksaan",
    "Status Pengisian PIC", "Personil", "Status", "Sumber Data", "ID Sumber"
]

QUEUE_HEADERS = [
    "ID Sumber", "Tanggal", "Mesin", "Sub Mesin", "Jenis Pekerjaan",
    "Detail Pekerjaan", "PIC / Personil", "Kolom Kosong",
    "Status Pertanyaan", "Jumlah Terkirim", "Terakhir Dikirim",
    "Jadwal Kirim Berikutnya", "Draft Pesan Pertanyaan PIC", "Sumber Data"
]


def norm_key(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


def get_value(row, aliases, default=""):
    wanted = {norm_key(x) for x in aliases}
    for key, value in row.items():
        if norm_key(key) in wanted and value not in (None, ""):
            return value
    for key, value in row.items():
        nk = norm_key(key)
        if value not in (None, "") and any(nk.startswith(x) for x in wanted if len(x) >= 5):
            return value
    return default


def parse_date(value):
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    s = re.sub(r"\s*\((Done|Open|Selesai|Pending|Progress|In Progress)\)\s*", " ", s, flags=re.I)
    s = re.sub(r"^(senin|selasa|rabu|kamis|jumat|jum'at|sabtu|minggu|mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+", "", s, flags=re.I).strip()
    s_no_time = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:AM|PM|WIB|WITA|WIT))?$", "", s, flags=re.I).strip()

    month_map = {
        "januari": "January", "jan": "Jan",
        "februari": "February", "feb": "Feb",
        "maret": "March", "mar": "Mar",
        "april": "April", "apr": "Apr",
        "mei": "May",
        "juni": "June", "jun": "Jun",
        "juli": "July", "jul": "Jul",
        "agustus": "August", "agu": "Aug", "ags": "Aug",
        "september": "September", "sep": "Sep", "sept": "Sep",
        "oktober": "October", "okt": "Oct",
        "november": "November", "nov": "Nov",
        "desember": "December", "des": "Dec"
    }

    formats = [
        "%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f",
        "%d/%m/%Y", "%d/%m/%y", "%m/%d/%Y",
        "%d-%m-%Y", "%d-%m-%y",
        "%d %b %Y", "%d %B %Y", "%d %b %y", "%d %B %y",
        "%d %b", "%d %B"
    ]

    for candidate in (s, s_no_time):
        if not candidate:
            continue
        low = candidate.lower()
        for a, b in month_map.items():
            low = re.sub(rf"\b{re.escape(a)}\b", b, low)
        for fmt in formats:
            try:
                if fmt in ("%d %b", "%d %B"):
                    return datetime.strptime(f"{low} {datetime.now(TZ).year}", fmt + " %Y").date()
                target_str = s_no_time if ("%b" not in fmt and "%B" not in fmt and candidate == s_no_time) else low
                return datetime.strptime(target_str, fmt).date()
            except ValueError:
                pass

    m_iso = re.search(r"(\d{4}-\d{2}-\d{2})", s)
    if m_iso:
        try:
            return date.fromisoformat(m_iso.group(1))
        except ValueError:
            pass
    m_dmy = re.search(r"\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})\b", s)
    if m_dmy:
        d_val, m_val, y_val = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if y_val < 100:
            y_val += 2000
        try:
            return date(y_val, m_val, d_val)
        except ValueError:
            pass
    return None


def normalize_time(value):
    s = str(value or "").strip()
    if not s:
        return ""
    m = re.match(r"^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$", s, re.I)
    if not m:
        return s
    h, minute, ap = int(m.group(1)), int(m.group(2)), (m.group(3) or "").upper()
    if minute > 59:
        return s
    if ap:
        if h < 1 or h > 12:
            return s
        h = (0 if h == 12 else h) if ap == "AM" else (12 if h == 12 else h + 12)
    if h > 23:
        return s
    return f"{h:02d}:{minute:02d}"


def parse_duration(value):
    if value is None or isinstance(value, bool) or str(value).strip() == "":
        return None
    if isinstance(value, (int, float)):
        return float(value) if value > 0 else None
    s = re.sub(r"\s+", "", str(value)).replace(",", ".")
    if re.fullmatch(r"\d+(?:\.\d+)?", s):
        v = float(s)
        return v if v > 0 else None
    m = re.fullmatch(r"(\d+)\.(\d{1,2}):(\d{2}):(\d{2})", s)
    if m:
        d, h, mi, sec = map(int, m.groups())
        return d * 1440 + h * 60 + mi + sec / 60
    m = re.fullmatch(r"(\d{1,3}):(\d{1,2})(?::(\d{1,2}))?", s)
    if m:
        h, mi, sec = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
        if mi < 60 and sec < 60:
            return h * 60 + mi + sec / 60
    return None


def normalize_machine(value):
    s = str(value or "").strip()
    if not s:
        return ""
    m = re.search(r"\bFS\s*0*(\d{1,2})\b", s, re.I)
    return f"FS {int(m.group(1))}" if m else s.upper()


def sanitize_sheet_title(title, used_titles):
    clean = re.sub(r'[\\/?*\[\]:]', ' ', str(title or "")).strip()
    clean = re.sub(r"\s+", " ", clean) or "Tanpa Nama Mesin"
    base = clean[:31]
    candidate = base
    counter = 2
    while candidate.lower() in used_titles:
        suffix = f" ({counter})"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_titles.add(candidate.lower())
    return candidate


def format_mmm_yy(dt):
    return f"{MONTH_NAMES_ID[dt.month]}{dt.strftime('%y')}"


def normalize_person_text(value):
    s = str(value or "").strip()
    if not s:
        return ""
    s = re.sub(r"[\r\n]+", ",", s)
    s = re.sub(r"\s*([,;|/])\s*", r"\1", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def split_people(value, source=""):
    normalized = normalize_person_text(value)
    if not normalized:
        return []

    is_job_pmp = "jobpmp" in norm_key(source)
    if is_job_pmp:
        protected = re.sub(r"\s+(\([^)]+\))", r"_\1", normalized)
        raw_parts = re.split(r"(?:[,;|/]|\s+dan\s+|\s*&\s*|\s+)", protected, flags=re.I)
        parts = [p.replace("_", " ") for p in raw_parts]
    else:
        parts = re.split(r"(?:[,;|/]|\s+dan\s+|\s*&\s*)", normalized, flags=re.I)

    cleaned = []
    seen = set()
    for p in parts:
        name = re.sub(r"\s+", " ", p).strip(" ,.-")
        if not name or name == "-":
            continue
        key = name.lower()
        if key not in seen:
            seen.add(key)
            cleaned.append(name)
    return cleaned


def classify_job_type(detail):
    text = str(detail or "").lower()
    repair_words = ("perbaikan", "repair", "rusak", "kerusakan", "ganti", "replace", "troubleshoot", "trouble", "macet", "bocor")
    maintenance_words = ("preventive", "berkala", "inspeksi", "inspection", "lubrikasi", "pelumasan", "cleaning", "pembersihan", "check", "cek", "pemeriksaan")
    if any(w in text for w in repair_words):
        return "Perbaikan"
    if any(w in text for w in maintenance_words):
        return "Perawatan Berkala"
    return "Pekerjaan Mesin"


def ask_date_range():
    env_from = os.getenv("DATE_FROM", "").strip()
    env_to = os.getenv("DATE_TO", "").strip()
    if env_from and env_to:
        return date.fromisoformat(env_from), date.fromisoformat(env_to)
    if not sys.stdin.isatty():
        today = datetime.now(TZ).date()
        return today - timedelta(days=3), today

    today = datetime.now(TZ).date()
    print("\nPilih rentang pengambilan data")
    a = input("Tanggal mulai (YYYY-MM-DD): ").strip()
    b = input("Tanggal akhir (YYYY-MM-DD): ").strip()
    if not a and not b:
        return today - timedelta(days=3), today
    if not a or not b:
        raise ValueError("Tanggal mulai dan tanggal akhir harus diisi bersamaan.")
    start, end = date.fromisoformat(a), date.fromisoformat(b)
    if start > end:
        raise ValueError("Tanggal mulai tidak boleh melewati tanggal akhir.")
    return start, end


def extract_cell_text(td_element):
    try:
        items = td_element.find_elements(By.XPATH, ".//*[self::span or self::div or self::li or self::p or self::a or self::small]")
        leaf_texts = []
        for el in items:
            if not el.find_elements(By.XPATH, "./*"):
                t = re.sub(r"\s+", " ", el.text or "").strip()
                if t:
                    leaf_texts.append(t)
        if len(leaf_texts) >= 2:
            return " ".join(leaf_texts)
    except Exception:
        pass
    return re.sub(r"\s+", " ", td_element.text or "").strip()


def scrape_job_pmp(date_from, date_to):
    print("\n[1/3] Mengambil history Job PMP...")
    if not USERNAME or not PASSWORD:
        raise ValueError(f"SCRAPER_USERNAME atau SCRAPER_PASSWORD belum diisi. Periksa: {ENV_PATH}")

    common_args = [
        "--headless=new" if HEADLESS else "",
        "--disable-gpu",
        "--no-sandbox",
        "--disable-dev-shm-usage",
        "--window-size=1920,1080",
        "--lang=id-ID",
        "--disable-extensions",
        "--disable-notifications",
        "--disable-background-networking",
        "--disable-popup-blocking",
        "--no-first-run",
        "--no-default-browser-check",
    ]
    common_args = [a for a in common_args if a]

    chrome_bin = (
        os.getenv("CHROME_PATH")
        or shutil.which("google-chrome")
        or shutil.which("chromium")
        or shutil.which("chromium-browser")
    )

    driver = None
    last_err = None
    if chrome_bin:
        try:
            c_opts = ChromeOptions()
            c_opts.page_load_strategy = "eager"
            c_opts.binary_location = chrome_bin
            for arg in common_args:
                c_opts.add_argument(arg)
            driver = webdriver.Chrome(options=c_opts)
        except Exception as exc:
            last_err = exc

    if driver is None:
        try:
            e_opts = EdgeOptions()
            e_opts.page_load_strategy = "eager"
            for arg in common_args:
                e_opts.add_argument(arg)
            driver = webdriver.Edge(options=e_opts)
        except Exception as exc:
            raise RuntimeError(
                f"Gagal inisialisasi browser WebDriver (Chrome={chrome_bin}, Edge error={exc}, last_err={last_err})"
            ) from exc

    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)
    driver.set_script_timeout(30)
    results, seen = [], set()
    try:
        wait = WebDriverWait(driver, WAIT_TIMEOUT)
        try:
            driver.get(LOGIN_URL)
        except TimeoutException:
            driver.execute_script("window.stop();")
        wait.until(EC.presence_of_element_located((By.ID, "id_username")))
        driver.find_element(By.ID, "id_username").send_keys(USERNAME)
        driver.find_element(By.ID, "id_password").send_keys(PASSWORD)
        driver.find_element(By.XPATH, "//button[@type='submit']").click()
        time.sleep(3)
        if "login" in driver.current_url.lower():
            raise RuntimeError("Login Job PMP gagal.")

        params = {
            "date_from": date_from.isoformat(), "date_to": date_to.isoformat(),
            "pic": "", "line": "", "mesin": "", "sub_mesin": "", "departemen": "",
            "bagian": "", "sub_bagian": "", "search": "", "page_size": "100"
        }
        try:
            driver.get(BASE_URL + "?" + urlencode(params))
        except TimeoutException:
            driver.execute_script("window.stop();")
        wait.until(EC.presence_of_element_located((By.XPATH, "//table")))
        time.sleep(1)

        for _ in range(1, MAX_PAGES + 1):
            tables = driver.find_elements(By.XPATH, "//table")
            table = next((t for t in tables if t.find_elements(By.XPATH, ".//tbody/tr")), None)
            if table is None:
                break
            headers = table.find_elements(By.XPATH, ".//thead//th") or table.find_elements(By.XPATH, ".//tr[1]/*")
            header_names = [h.text.strip() for h in headers]
            rows = table.find_elements(By.XPATH, ".//tbody/tr")
            page_signature = "|".join([r.text for r in rows[:3]])
            if page_signature in seen:
                break
            seen.add(page_signature)

            for tr in rows:
                td_elems = tr.find_elements(By.TAG_NAME, "td")
                cells = [extract_cell_text(c) for c in td_elems]
                if not cells or all(not c for c in cells):
                    continue
                row = {header_names[i]: cells[i] for i in range(min(len(header_names), len(cells)))}
                raw_date = next((val for _, val in row.items() if "done" in str(val).lower()), "")
                dt = parse_date(raw_date)
                if not dt:
                    for key, val in row.items():
                        if any(x in norm_key(key) for x in ("tanggal", "jadwal", "date", "selesai", "done", "waktu")):
                            dt = parse_date(val)
                            if dt:
                                break
                if not dt:
                    for val in cells:
                        dt = parse_date(val)
                        if dt:
                            break
                if not dt or not (date_from <= dt <= date_to):
                    continue

                job = next((val for key, val in row.items() if any(x in norm_key(key) for x in ("pekerjaan", "job", "aktivitas", "detail", "uraian", "keterangan")) and val), "")
                if not job:
                    candidates = [v for v in cells if len(v) >= 4 and not re.search(r"^(done|selesai|open)$", v, re.I) and not parse_date(v)]
                    job = max(candidates, key=len) if candidates else ""
                if not job:
                    continue

                status = next((v for k, v in row.items() if "status" in norm_key(k)), "")
                if status and not re.search(r"done|selesai|complete", status, re.I):
                    continue

                machine = next((v for k, v in row.items() if norm_key(k) in ("mesin", "namamesin") and str(v).strip()), "")
                sub = next((v for k, v in row.items() if "submesin" in norm_key(k)), "")
                person = next((v for k, v in row.items() if norm_key(k) == "personil"), "")
                key = hashlib.sha256(("JOB|" + "|".join(cells)).encode("utf-8")).hexdigest()[:24]
                results.append({
                    "Sumber Data": "Job PMP",
                    "ID Sumber": key,
                    "Tanggal": dt,
                    "Waktu Mulai": "",
                    "Waktu Selesai": "",
                    "Durasi (menit)": None,
                    "Jenis Pekerjaan": classify_job_type(job),
                    "Mesin": normalize_machine(machine),
                    "Sub Mesin": str(sub or "").strip().upper(),
                    "Detail Pekerjaan": job,
                    "Gejala / Temuan": "",
                    "Analisa Kerusakan": "",
                    "Penyebab / Root Cause": "",
                    "Tindakan Perbaikan": "",
                    "Saran Pemeriksaan": "",
                    "Status Pengisian PIC": "Menunggu Jawaban PIC",
                    "Personil": str(person or "").strip(),
                    "Status": status or "Done",
                })

            next_btn = None
            for xp in ["//a[contains(normalize-space(.),'Selanjutnya')]", "//a[contains(normalize-space(.),'Next')]",
                       "//a[@aria-label='Next']", "//li[contains(@class,'next')]/a", "//a[contains(@class,'next')]"]:
                for el in driver.find_elements(By.XPATH, xp):
                    if el.is_displayed():
                        next_btn = el
                        break
                if next_btn:
                    break
            if not next_btn:
                break
            cls = ((next_btn.get_attribute("class") or "") + " " + (next_btn.get_attribute("aria-disabled") or "")).lower()
            if "disabled" in cls or cls.strip().endswith("true"):
                break
            old_signature = page_signature
            try:
                driver.execute_script("arguments[0].click();", next_btn)
                WebDriverWait(driver, 12).until(
                    lambda d: "|".join([r.text for r in d.find_elements(By.XPATH, "//table//tbody/tr")[:3]]) != old_signature
                )
            except TimeoutException:
                break
    finally:
        driver.quit()
    print(f"    Data Job PMP terkumpul: {len(results)}")
    return results


def scrape_appsheet(date_from, date_to):
    print("\n[2/3] Mengambil history AppSheet...")
    if not APPSHEET_APP_ID or not APPSHEET_ACCESS_KEY:
        raise ValueError(f"APPSHEET_APP_ID atau APPSHEET_ACCESS_KEY belum diisi. Periksa: {ENV_PATH}")
    url = f"https://api.appsheet.com/api/v2/apps/{APPSHEET_APP_ID}/tables/{APPSHEET_TABLE}/Action"
    headers = {"ApplicationAccessKey": APPSHEET_ACCESS_KEY, "Content-Type": "application/json"}
    payload = {"Action": "Find", "Properties": {"Locale": "id-ID", "Timezone": "Asia/Jakarta"}, "Rows": []}
    response = requests.post(url, headers=headers, json=payload, timeout=180)
    response.raise_for_status()
    data = response.json()
    rows = data if isinstance(data, list) else data.get("Rows", []) if isinstance(data, dict) else []
    results = []
    for item in rows:
        if not isinstance(item, dict):
            continue
        dt = parse_date(get_value(item, FIELD_ALIASES["date"]))
        if not dt or not (date_from <= dt <= date_to):
            continue
        detail = str(get_value(item, FIELD_ALIASES["detail"]) or "").strip()
        machine = normalize_machine(get_value(item, FIELD_ALIASES["machine"]))
        sub = str(get_value(item, FIELD_ALIASES["submachine"]) or "").strip().upper()
        person = str(get_value(item, FIELD_ALIASES["person"]) or "").strip()
        start = normalize_time(get_value(item, FIELD_ALIASES["start"]))
        end = normalize_time(get_value(item, FIELD_ALIASES["end"]))
        duration = parse_duration(get_value(item, FIELD_ALIASES["duration"]))
        status = str(get_value(item, FIELD_ALIASES["status"]) or "").strip()
        source_id = get_value(item, ["ID", "Key", "_RowNumber"], "")
        key = hashlib.sha256("|".join([str(source_id), dt.isoformat(), machine, sub, detail, person, start, end]).encode("utf-8")).hexdigest()[:24]
        results.append({
            "Sumber Data": "AppSheet",
            "ID Sumber": key,
            "Tanggal": dt,
            "Waktu Mulai": start,
            "Waktu Selesai": end,
            "Durasi (menit)": duration,
            "Jenis Pekerjaan": classify_job_type(detail),
            "Mesin": machine,
            "Sub Mesin": sub,
            "Detail Pekerjaan": detail,
            "Gejala / Temuan": "",
            "Analisa Kerusakan": "",
            "Penyebab / Root Cause": "",
            "Tindakan Perbaikan": "",
            "Saran Pemeriksaan": "",
            "Status Pengisian PIC": "Menunggu Jawaban PIC",
            "Personil": person,
            "Status": status,
        })
    print(f"    Data AppSheet lolos rentang tanggal: {len(results)}")
    return results


def enrich_rows(rows):
    for r in rows:
        for col in PIC_INPUT_COLUMNS:
            r[col] = ""
        r["Status Pengisian PIC"] = "Menunggu Jawaban PIC"
        r["Personil"] = str(r.get("Personil") or "").strip()
        r["Jenis Pekerjaan"] = r.get("Jenis Pekerjaan") or "Pekerjaan Mesin"

    unique, seen = [], set()
    for r in rows:
        k = (r.get("Sumber Data"), r.get("ID Sumber"))
        if k in seen:
            continue
        seen.add(k)
        unique.append(r)
    return sorted(unique, key=lambda x: (x.get("Tanggal") or date.min, x.get("Mesin", ""), x.get("Waktu Mulai", "")))


def get_missing_pic_columns(row):
    return [col for col in PIC_INPUT_COLUMNS if not str(row.get(col) or "").strip()]


def build_pic_question_message(row, missing_cols):
    pic_list = split_people(row.get("Personil", ""), row.get("Sumber Data", ""))
    pic_label = ", ".join(pic_list) if pic_list else "PIC Terkait"
    tgl = row.get("Tanggal")
    tgl_str = tgl.strftime("%d-%m-%Y") if isinstance(tgl, (date, datetime)) else str(tgl or "-")
    bullet_questions = "\n".join(f"{i}. {col}: ..." for i, col in enumerate(missing_cols, 1))
    return (
        f"Halo {pic_label}, mohon lengkapi laporan pekerjaan berikut:\n"
        f"- Tanggal: {tgl_str}\n"
        f"- Mesin / Sub Mesin: {row.get('Mesin') or '-'} / {row.get('Sub Mesin') or '-'}\n"
        f"- Pekerjaan: {row.get('Detail Pekerjaan') or '-'}\n"
        f"Mohon isi data berikut:\n{bullet_questions}"
    )


def load_queue_state():
    if not os.path.exists(QUEUE_STATE_PATH):
        return {}
    try:
        with open(QUEUE_STATE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_queue_state(state):
    with open(QUEUE_STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def update_and_select_periodic_questions(all_rows, batch_size=DEFAULT_BATCH_SIZE, cooldown_minutes=DEFAULT_COOLDOWN_MINUTES):
    now = datetime.now(TZ)
    state = load_queue_state()
    queue_records = []
    due_candidates = []

    for r in all_rows:
        sid = str(r.get("ID Sumber") or "").strip()
        src = str(r.get("Sumber Data") or "").strip()
        q_key = f"{src}:{sid}"
        missing_cols = get_missing_pic_columns(r)

        entry = state.get(q_key, {
            "id_sumber": sid,
            "sumber_data": src,
            "sent_count": 0,
            "last_sent_at": "",
            "next_due_at": now.isoformat(),
            "answered": False,
        })

        if not missing_cols:
            entry["answered"] = True
            entry["status"] = "Lengkap"
            entry["next_due_at"] = ""
            state[q_key] = entry
            continue

        entry["answered"] = False
        next_due_str = entry.get("next_due_at") or now.isoformat()
        try:
            next_due_dt = datetime.fromisoformat(next_due_str)
            if next_due_dt.tzinfo is None:
                next_due_dt = next_due_dt.replace(tzinfo=TZ)
        except ValueError:
            next_due_dt = now

        is_due = now >= next_due_dt
        state[q_key] = entry
        queue_records.append((q_key, r, missing_cols, entry, is_due))
        if is_due:
            due_candidates.append((q_key, r, missing_cols, entry))

    due_candidates.sort(key=lambda item: (item[3].get("sent_count", 0), item[3].get("last_sent_at", "")))
    selected_batch = due_candidates[:max(1, batch_size)]
    selected_keys = {item[0] for item in selected_batch}

    for q_key, r, missing_cols, entry in selected_batch:
        entry["sent_count"] = int(entry.get("sent_count", 0)) + 1
        entry["last_sent_at"] = now.strftime("%Y-%m-%d %H:%M:%S")
        entry["next_due_at"] = (now + timedelta(minutes=cooldown_minutes)).isoformat()
        entry["status"] = "Siap Dikirim / Pop-up Batch Ini"
        state[q_key] = entry

    save_queue_state(state)

    excel_queue_rows = []
    for q_key, r, missing_cols, entry, is_due in queue_records:
        tgl = r.get("Tanggal")
        tgl_str = tgl.strftime("%d-%m-%Y") if isinstance(tgl, (date, datetime)) else str(tgl or "")
        pic_names = ", ".join(split_people(r.get("Personil", ""), r.get("Sumber Data", ""))) or str(r.get("Personil") or "")
        if q_key in selected_keys:
            status_q = "Batch Aktif (Tampilkan / Kirim Sekarang)"
        elif is_due:
            status_q = "Antri Batch Berikutnya"
        else:
            status_q = "Menunggu Jeda Periodik"

        next_due_disp = ""
        if entry.get("next_due_at"):
            try:
                nd = datetime.fromisoformat(entry["next_due_at"])
                next_due_disp = nd.strftime("%d-%m-%Y %H:%M")
            except ValueError:
                next_due_disp = entry["next_due_at"]

        excel_queue_rows.append({
            "ID Sumber": r.get("ID Sumber", ""),
            "Sumber Data": r.get("Sumber Data", ""),
            "Tanggal": tgl_str,
            "Mesin": r.get("Mesin", ""),
            "Sub Mesin": r.get("Sub Mesin", ""),
            "Jenis Pekerjaan": r.get("Jenis Pekerjaan", ""),
            "Detail Pekerjaan": r.get("Detail Pekerjaan", ""),
            "PIC / Personil": pic_names,
            "Kolom Kosong": ", ".join(missing_cols),
            "Status Pertanyaan": status_q,
            "Jumlah Terkirim": entry.get("sent_count", 0),
            "Terakhir Dikirim": entry.get("last_sent_at", ""),
            "Jadwal Kirim Berikutnya": next_due_disp,
            "Draft Pesan Pertanyaan PIC": build_pic_question_message(r, missing_cols),
        })

    return selected_batch, excel_queue_rows


def write_excel_workbook(history_rows, queue_rows, date_from, date_to):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    period_label = format_mmm_yy(date_to)
    excel_path = os.path.join(OUTPUT_DIR, f"History_Mesin_PMP_{period_label}.xlsx")

    wb = Workbook()
    ws_all = wb.active
    ws_all.title = sanitize_sheet_title("Semua History", set())

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)

    def populate_sheet(ws, rows):
        ws.append(HISTORY_HEADERS)
        for col_idx in range(1, len(HISTORY_HEADERS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"

        for r in rows:
            tgl = r.get("Tanggal")
            tgl_val = tgl if isinstance(tgl, (date, datetime)) else str(tgl or "")
            row_vals = [
                tgl_val,
                r.get("Waktu Mulai", ""),
                r.get("Waktu Selesai", ""),
                r.get("Durasi (menit)", None),
                r.get("Jenis Pekerjaan", ""),
                r.get("Mesin", ""),
                r.get("Sub Mesin", ""),
                r.get("Detail Pekerjaan", ""),
                r.get("Gejala / Temuan", ""),
                r.get("Analisa Kerusakan", ""),
                r.get("Penyebab / Root Cause", ""),
                r.get("Tindakan Perbaikan", ""),
                r.get("Saran Pemeriksaan", ""),
                r.get("Status Pengisian PIC", "Menunggu Jawaban PIC"),
                r.get("Personil", ""),
                r.get("Status", ""),
                r.get("Sumber Data", ""),
                r.get("ID Sumber", ""),
            ]
            ws.append(row_vals)

        for col_idx in range(1, len(HISTORY_HEADERS) + 1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = 20

    populate_sheet(ws_all, history_rows)

    used_titles = {ws_all.title.lower()}
    by_machine = defaultdict(list)
    for r in history_rows:
        by_machine[r.get("Mesin") or "Tanpa Mesin"].append(r)

    for machine_name in sorted(by_machine.keys()):
        ws_m = wb.create_sheet(title=sanitize_sheet_title(machine_name, used_titles))
        populate_sheet(ws_m, by_machine[machine_name])

    ws_q = wb.create_sheet(title=sanitize_sheet_title("Antrian PIC", used_titles))
    ws_q.append(QUEUE_HEADERS)
    for col_idx in range(1, len(QUEUE_HEADERS) + 1):
        c = ws_q.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
    ws_q.freeze_panes = "A2"
    for qr in queue_rows:
        ws_q.append([qr.get(h, "") for h in QUEUE_HEADERS])

    wb.save(excel_path)
    print(f"    File Excel tersimpan: {excel_path}")
    return excel_path


def build_summaries(history_rows):
    person_stats = defaultdict(lambda: {
        "Personil": "",
        "Jumlah Pekerjaan": 0,
        "Perawatan": 0,
        "Perbaikan": 0,
        "Mesin Ditangani": set(),
    })
    machine_stats = defaultdict(lambda: {
        "Mesin": "",
        "Jumlah Pekerjaan": 0,
        "Perawatan": 0,
        "Perbaikan": 0,
        "Sub Mesin": set(),
        "Belum Diisi PIC": 0,
    })

    for r in history_rows:
        jtype = str(r.get("Jenis Pekerjaan") or "")
        is_repair = "perbaikan" in jtype.lower()
        machine = str(r.get("Mesin") or "").strip() or "Tanpa Mesin"
        sub = str(r.get("Sub Mesin") or "").strip()
        missing = bool(get_missing_pic_columns(r))

        m_entry = machine_stats[machine]
        m_entry["Mesin"] = machine
        m_entry["Jumlah Pekerjaan"] += 1
        if is_repair:
            m_entry["Perbaikan"] += 1
        else:
            m_entry["Perawatan"] += 1
        if sub:
            m_entry["Sub Mesin"].add(sub)
        if missing:
            m_entry["Belum Diisi PIC"] += 1

        people = split_people(r.get("Personil", ""), r.get("Sumber Data", ""))
        for p_name in people:
            p_entry = person_stats[p_name]
            p_entry["Personil"] = p_name
            p_entry["Jumlah Pekerjaan"] += 1
            if is_repair:
                p_entry["Perbaikan"] += 1
            else:
                p_entry["Perawatan"] += 1
            if machine:
                p_entry["Mesin Ditangani"].add(machine)

    summary_personnel = sorted(
        [
            {
                "Personil": v["Personil"],
                "Jumlah Pekerjaan": v["Jumlah Pekerjaan"],
                "Perawatan": v["Perawatan"],
                "Perbaikan": v["Perbaikan"],
                "Mesin Ditangani": sorted(v["Mesin Ditangani"]),
            }
            for v in person_stats.values()
        ],
        key=lambda x: (-x["Jumlah Pekerjaan"], x["Personil"]),
    )

    summary_machines = sorted(
        [
            {
                "Mesin": v["Mesin"],
                "Jumlah Pekerjaan": v["Jumlah Pekerjaan"],
                "Perawatan": v["Perawatan"],
                "Perbaikan": v["Perbaikan"],
                "Sub Mesin": sorted(v["Sub Mesin"]),
                "Belum Diisi PIC": v["Belum Diisi PIC"],
            }
            for v in machine_stats.values()
        ],
        key=lambda x: (-x["Jumlah Pekerjaan"], x["Mesin"]),
    )

    return summary_personnel, summary_machines


def export_dashboard_json(history_rows, date_from, date_to):
    data_dir = os.path.dirname(DASHBOARD_JSON_PATH)
    os.makedirs(data_dir, exist_ok=True)

    serialized_records = []
    for r in history_rows:
        tgl = r.get("Tanggal")
        tgl_str = tgl.isoformat() if isinstance(tgl, (date, datetime)) else str(tgl or "")
        people_list = split_people(r.get("Personil", ""), r.get("Sumber Data", ""))
        serialized_records.append({
            "Tanggal": tgl_str,
            "Waktu Mulai": r.get("Waktu Mulai", ""),
            "Waktu Selesai": r.get("Waktu Selesai", ""),
            "Durasi (menit)": r.get("Durasi (menit)", None),
            "Jenis Pekerjaan": r.get("Jenis Pekerjaan", ""),
            "Mesin": r.get("Mesin", ""),
            "Sub Mesin": r.get("Sub Mesin", ""),
            "Detail Pekerjaan": r.get("Detail Pekerjaan", ""),
            "Gejala / Temuan": r.get("Gejala / Temuan", ""),
            "Analisa Kerusakan": r.get("Analisa Kerusakan", ""),
            "Penyebab / Root Cause": r.get("Penyebab / Root Cause", ""),
            "Tindakan Perbaikan": r.get("Tindakan Perbaikan", ""),
            "Saran Pemeriksaan": r.get("Saran Pemeriksaan", ""),
            "Status Pengisian PIC": r.get("Status Pengisian PIC", "Menunggu Jawaban PIC"),
            "Personil": r.get("Personil", ""),
            "Personil List": people_list,
            "Status": r.get("Status", ""),
            "Sumber Data": r.get("Sumber Data", ""),
            "ID Sumber": r.get("ID Sumber", ""),
        })

    summary_personnel, summary_machines = build_summaries(history_rows)

    payload = {
        "meta": {
            "generated_at": datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S WIB"),
            "date_from": date_from.isoformat(),
            "date_to": date_to.isoformat(),
            "total_records": len(serialized_records),
        },
        "records": serialized_records,
        "summary_personnel": summary_personnel,
        "summary_machines": summary_machines,
    }

    with open(DASHBOARD_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    history_json_path = os.path.join(data_dir, "history_data.json")
    with open(history_json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print(f"    JSON tersimpan: {DASHBOARD_JSON_PATH} & {history_json_path}")


def sync_jobs_to_apps_script(history_rows):
    webhook_url = os.getenv("APPS_SCRIPT_WEBHOOK_URL", "").strip()
    if not webhook_url or not history_rows:
        return
    try:
        payload_rows = []
        for r in history_rows:
            tgl = r.get("Tanggal")
            tgl_str = tgl.isoformat() if isinstance(tgl, (date, datetime)) else str(tgl or "")
            payload_rows.append({
                "Sumber Data": r.get("Sumber Data", ""),
                "ID Sumber": r.get("ID Sumber", ""),
                "Tanggal": tgl_str,
                "Waktu Mulai": r.get("Waktu Mulai", ""),
                "Waktu Selesai": r.get("Waktu Selesai", ""),
                "Durasi (menit)": r.get("Durasi (menit)", ""),
                "Jenis Pekerjaan": r.get("Jenis Pekerjaan", ""),
                "Mesin": r.get("Mesin", ""),
                "Sub Mesin": r.get("Sub Mesin", ""),
                "Detail Pekerjaan": r.get("Detail Pekerjaan", ""),
                "Gejala / Temuan": r.get("Gejala / Temuan", ""),
                "Analisa Kerusakan": r.get("Analisa Kerusakan", ""),
                "Penyebab / Root Cause": r.get("Penyebab / Root Cause", ""),
                "Tindakan Perbaikan": r.get("Tindakan Perbaikan", ""),
                "Saran Pemeriksaan": r.get("Saran Pemeriksaan", ""),
                "Status Pengisian PIC": r.get("Status Pengisian PIC", "Menunggu Jawaban PIC"),
                "Personil": r.get("Personil", ""),
                "Status": r.get("Status", ""),
            })

        resp = requests.post(
            webhook_url,
            json={"action": "sync_jobs", "records": payload_rows},
            timeout=60,
        )
        print(f"    Sinkronisasi ke Apps Script: HTTP {resp.status_code}")
    except Exception as exc:
        print(f"    Peringatan sinkronisasi Apps Script: {exc}")


def main():
    date_from, date_to = ask_date_range()
    print(f"Rentang tanggal aktif: {date_from.isoformat()} s.d. {date_to.isoformat()}")

    job_rows = scrape_job_pmp(date_from, date_to)
    appsheet_rows = scrape_appsheet(date_from, date_to)

    print("\n[3/3] Mengolah data, antrian pertanyaan PIC & mengekspor hasil...")
    history_rows = enrich_rows(job_rows + appsheet_rows)
    _, queue_rows = update_and_select_periodic_questions(history_rows)

    write_excel_workbook(history_rows, queue_rows, date_from, date_to)
    export_dashboard_json(history_rows, date_from, date_to)
    sync_jobs_to_apps_script(history_rows)
    print("\nSelesai!")


if __name__ == "__main__":
    main()
