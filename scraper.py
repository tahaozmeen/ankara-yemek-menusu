import json
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
import urllib3
from bs4 import BeautifulSoup

SKS_LUNCH_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aylikmenu.php"
SKS_DINNER_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aksammenu.php"
KYK_URLS = [
    "https://kykyemek.net/ankara/",
    "https://yurtmenu.net/ankara",
]

OUTPUT_PATH = Path("docs/menu.json")
EXCEL_EPOCH = datetime(1899, 12, 30)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8",
}

TURKISH_MONTHS = {
    "ocak": 1,
    "şubat": 2,
    "subat": 2,
    "mart": 3,
    "nisan": 4,
    "mayıs": 5,
    "mayis": 5,
    "haziran": 6,
    "temmuz": 7,
    "ağustos": 8,
    "agustos": 8,
    "eylül": 9,
    "eylul": 9,
    "ekim": 10,
    "kasım": 11,
    "kasim": 11,
    "aralık": 12,
    "aralik": 12,
}


def fetch_html(url: str, timeout: int = 25) -> str | None:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout)
        print(f"[HTTP] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
        resp.raise_for_status()
        if not resp.encoding or resp.encoding.lower() in ("iso-8859-1", "ascii"):
            resp.encoding = resp.apparent_encoding or "utf-8"
        return resp.text
    except requests.exceptions.SSLError as ssl_exc:
        print(f"[WARN] SSL error for {url}: {ssl_exc} -> retrying with verify=False")
        try:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            resp = requests.get(url, headers=HEADERS, timeout=timeout, verify=False)
            print(f"[HTTP-NOSSL] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
            resp.raise_for_status()
            if not resp.encoding or resp.encoding.lower() in ("iso-8859-1", "ascii"):
                resp.encoding = resp.apparent_encoding or "utf-8"
            return resp.text
        except requests.RequestException as exc2:
            print(f"[WARN] Retry failed for {url}: {exc2}")
            return None
    except requests.RequestException as exc:
        print(f"[WARN] Fetch failed for {url}: {exc}")
        return None


def clean_lines(text: str) -> list[str]:
    parts = re.split(r"[\r\n]+", text)
    cleaned: list[str] = []
    for p in parts:
        item = re.sub(r"\s+", " ", p).strip(" \t\r\n-|•·*")
        if item:
            cleaned.append(item)
    return cleaned


def parse_excel_serial_date(raw: str) -> str | None:
    m = re.search(r"\b(4\d{4}|5\d{4})\b", raw)
    if m:
        serial = int(m.group(1))
        dt = EXCEL_EPOCH + timedelta(days=serial)
        return dt.strftime("%Y-%m-%d")
    return None


def parse_date_anywhere(text: str, default_year: int) -> str | None:
    serial_date = parse_excel_serial_date(text)
    if serial_date:
        return serial_date

    m_tr = re.search(
        r"\b(\d{1,2})\s+(ocak|şubat|subat|mart|nisan|mayıs|mayis|haziran|temmuz|ağustos|agustos|eylül|eylul|ekim|kasım|kasim|aralık|aralik)(?:\s+(\d{4}))?\b",
        text.lower(),
    )
    if m_tr:
        day = int(m_tr.group(1))
        month = TURKISH_MONTHS[m_tr.group(2)]
        year = int(m_tr.group(3)) if m_tr.group(3) else default_year
        try:
            return datetime(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            pass

    m_dmy = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b", text)
    if m_dmy:
        d, m, y = map(int, m_dmy.groups())
        try:
            return datetime(y, m, d).strftime("%Y-%m-%d")
        except ValueError:
            pass

    m_dm = re.search(r"\b(\d{1,2})[./-](\d{1,2})\b", text)
    if m_dm:
        d, m = map(int, m_dm.groups())
        try:
            return datetime(default_year, m, d).strftime("%Y-%m-%d")
        except ValueError:
            pass

    return None


def extract_sks_meals_from_cells(meal_cells: list) -> list[str]:
    meals: list[str] = []
    for cell in meal_cells:
        raw_text = cell.get_text("\n", strip=True)
        for line in clean_lines(raw_text):
            low = line.lower()
            if re.fullmatch(r"\d+(?:[.,]\d+)?\s*(?:kcal|kal)?", low):
                continue
            if line not in meals:
                meals.append(line)
    return meals


def log_sks_diagnostics(soup: BeautifulSoup, label: str) -> None:
    visible_text = " ".join(clean_lines(soup.get_text("\n", strip=True)))
    print(f"[DIAG] {label} text sample: {visible_text[:350]}")

    scripts = soup.find_all("script")
    print(f"[DIAG] {label} script count: {len(scripts)}")
    for idx, sc in enumerate(scripts):
        src = sc.get("src")
        body = (sc.string or sc.get_text() or "").strip()
        if src:
            print(f"[DIAG] {label} script[{idx}] src={src}")
        elif body:
            endpoints = re.findall(r"""['"]([^'"]*(?:\.php|menu|yemek|api|json)[^'"]*)['"]""", body, re.I)
            snippet = re.sub(r"\s+", " ", body)[:220]
            print(f"[DIAG] {label} script[{idx}] endpoints={endpoints[:8]} body={snippet}")


def parse_sks_page(html: str, default_year: int, label: str) -> dict[str, list[str]]:
    soup = BeautifulSoup(html, "html.parser")
    results: dict[str, list[str]] = {}
    tables = soup.find_all("table")
    print(f"[DEBUG] {label}: found {len(tables)} <table> elements.")

    for table in tables:
        for row in table.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 2:
                continue

            iso_date = None
            meal_cells = []

            for idx, cell in enumerate(cells):
                cell_text = cell.get_text(" ", strip=True)
                found_date = parse_date_anywhere(cell_text, default_year)
                if found_date:
                    iso_date = found_date
                    meal_cells = cells[idx + 1 :]
                    break

            if not iso_date:
                continue

            meals = extract_sks_meals_from_cells(meal_cells)
            if meals:
                results[iso_date] = meals

    if not results:
        candidates = soup.find_all(["article", "section", "tr", "li", "div"])
        for el in candidates:
            if el.name == "div" and len(el.find_all(["div", "article", "section"])) > 3:
                continue
            text = el.get_text("\n", strip=True)
            if len(text) < 15 or len(text) > 1000:
                continue
            iso_date = parse_date_anywhere(text, default_year)
            if not iso_date:
                continue
            lines = []
            for line in clean_lines(text):
                low = line.lower()
                if parse_date_anywhere(line, default_year):
                    continue
                if re.fullmatch(r"\d+(?:[.,]\d+)?\s*(?:kcal|kal)?", low):
                    continue
                if line not in lines:
                    lines.append(line)
            if lines:
                results[iso_date] = lines

    if not results:
        log_sks_diagnostics(soup, label)

    sample_keys = sorted(results.keys())[:5]
    print(f"[INFO] {label}: parsed {len(results)} days. Sample dates: {sample_keys}")
    return results


def extract_kyk_meals(block_text: str, default_year: int) -> dict[str, list[str]]:
    lines = clean_lines(block_text)
    breakfast: list[str] = []
    dinner: list[str] = []
    current_meal: str | None = None

    for line in lines:
        low = line.lower()
        if any(k in low for k in ("kahvaltı", "kahvalti", "sabah")):
            current_meal = "breakfast"
            if ":" in line:
                after = line.split(":", 1)[1].strip()
                if after:
                    for part in re.split(r",|/|\+", after):
                        item = part.strip(" -•·")
                        if item and item not in breakfast:
                            breakfast.append(item)
            continue

        if any(k in low for k in ("akşam", "aksam")):
            current_meal = "dinner"
            if ":" in line:
                after = line.split(":", 1)[1].strip()
                if after:
                    for part in re.split(r",|/|\+", after):
                        item = part.strip(" -•·")
                        if item and item not in dinner:
                            dinner.append(item)
            continue

        if re.fullmatch(
            r"(pazartesi|salı|sali|çarşamba|carsamba|perşembe|persembe|cuma|cumartesi|pazar)",
            low,
        ):
            continue
        if parse_date_anywhere(line, default_year):
            continue

        if current_meal == "breakfast" and line not in breakfast:
            breakfast.append(line)
        elif current_meal == "dinner" and line not in dinner:
            dinner.append(line)

    return {"breakfast": breakfast, "dinner": dinner}


def scrape_kyk(default_year: int) -> dict[str, dict[str, list[str]]]:
    for url in KYK_URLS:
        html = fetch_html(url)
        if not html:
            continue

        soup = BeautifulSoup(html, "html.parser")
        parsed_days: dict[str, dict[str, list[str]]] = {}

        candidates = soup.find_all(["article", "section", "tr", "li", "div"])
        for el in candidates:
            if el.name == "div" and len(el.find_all(["div", "article", "section"])) > 3:
                continue

            text = el.get_text("\n", strip=True)
            if len(text) < 20 or len(text) > 1000:
                continue

            iso_date = parse_date_anywhere(text, default_year)
            if not iso_date:
                continue

            meals = extract_kyk_meals(text, default_year)
            if meals["breakfast"] or meals["dinner"]:
                existing = parsed_days.get(iso_date, {"breakfast": [], "dinner": []})
                for k in ("breakfast", "dinner"):
                    for item in meals[k]:
                        if item not in existing[k]:
                            existing[k].append(item)
                parsed_days[iso_date] = existing

        if parsed_days:
            sample_keys = sorted(parsed_days.keys())[:5]
            print(f"[INFO] KYK parsed {len(parsed_days)} days from {url}. Sample dates: {sample_keys}")
            return parsed_days

    print("[WARN] KYK could not be parsed from configured URLs.")
    return {}


def load_existing_data() -> dict:
    if OUTPUT_PATH.exists():
        try:
            with OUTPUT_PATH.open("r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {"updated_at": None, "days": {}}


def main() -> None:
    now_tr = datetime.now(timezone(timedelta(hours=3)))
    default_year = now_tr.year

    existing = load_existing_data()
    days_map: dict[str, dict] = existing.get("days", {})

    def ensure_day(d_str: str) -> dict:
        if d_str not in days_map:
            days_map[d_str] = {
                "sks": {"lunch": [], "dinner": []},
                "kyk": {"breakfast": [], "dinner": []},
            }
        days_map[d_str].setdefault("sks", {"lunch": [], "dinner": []})
        days_map[d_str].setdefault("kyk", {"breakfast": [], "dinner": []})
        return days_map[d_str]

    lunch_html = fetch_html(SKS_LUNCH_URL)
    if lunch_html:
        lunch_map = parse_sks_page(lunch_html, default_year, "SKS Lunch")
        for d_str, items in lunch_map.items():
            ensure_day(d_str)["sks"]["lunch"] = items

    dinner_html = fetch_html(SKS_DINNER_URL)
    if dinner_html:
        dinner_map = parse_sks_page(dinner_html, default_year, "SKS Dinner")
        for d_str, items in dinner_map.items():
            ensure_day(d_str)["sks"]["dinner"] = items

    kyk_map = scrape_kyk(default_year)
    for d_str, meals in kyk_map.items():
        day_entry = ensure_day(d_str)
        if meals["breakfast"]:
            day_entry["kyk"]["breakfast"] = meals["breakfast"]
        if meals["dinner"]:
            day_entry["kyk"]["dinner"] = meals["dinner"]

    sorted_days: dict[str, dict] = {}
    for d_str in sorted(days_map.keys()):
        entry = days_map[d_str]
        has_any = (
            entry["sks"]["lunch"]
            or entry["sks"]["dinner"]
            or entry["kyk"]["breakfast"]
            or entry["kyk"]["dinner"]
        )
        if has_any:
            sorted_days[d_str] = entry

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "updated_at": now_tr.isoformat(),
        "timezone": "Europe/Istanbul",
        "days": sorted_days,
    }

    with OUTPUT_PATH.open("w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print(f"[SUCCESS] Wrote {len(sorted_days)} days to {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
