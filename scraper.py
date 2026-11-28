import json
import os
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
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
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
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


def fetch_html(url: str, timeout: int = 20) -> str | None:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout)
        resp.raise_for_status()
        if not resp.encoding or resp.encoding.lower() in ("iso-8859-1", "ascii"):
            resp.apparent_encoding and resp.encoding  # fallback below
            resp.encoding = resp.apparent_encoding or "utf-8"
        return resp.text
    except requests.RequestException as exc:
        print(f"[WARN] Fetch failed for {url}: {exc}")
        return None


def clean_lines(text: str) -> list[str]:
    parts = re.split(r"[\r\n]+", text)
    cleaned: list[str] = []
    for p in parts:
        item = re.sub(r"\s+", " ", p).strip(" \t\r\n-|•·")
        if item:
            cleaned.append(item)
    return cleaned


def parse_excel_serial_date(raw: str) -> str | None:
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 5:
        serial = int(digits)
        if 40000 <= serial <= 60000:
            dt = EXCEL_EPOCH + timedelta(days=serial)
            return dt.strftime("%Y-%m-%d")
    return None


def parse_sks_table(html: str, default_year: int) -> dict[str, list[str]]:
    """
    SKS aylık/akşam tablosunu parse eder.
    Tarih hücresi 5 haneli Excel seri numarası veya DD.MM.YYYY olabilir.
    """
    soup = BeautifulSoup(html, "html.parser")
    results: dict[str, list[str]] = {}

    for table in soup.find_all("table"):
        for row in table.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 2:
                continue

            first_text = cells[0].get_text(" ", strip=True)
            iso_date = parse_excel_serial_date(first_text)

            if not iso_date:
                m_dmy = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b", first_text)
                if m_dmy:
                    d, m, y = map(int, m_dmy.groups())
                    try:
                        iso_date = datetime(y, m, d).strftime("%Y-%m-%d")
                    except ValueError:
                        iso_date = None

            if not iso_date:
                m_dm = re.search(r"\b(\d{1,2})[./-](\d{1,2})\b", first_text)
                if m_dm:
                    d, m = map(int, m_dm.groups())
                    try:
                        iso_date = datetime(default_year, m, d).strftime("%Y-%m-%d")
                    except ValueError:
                        iso_date = None

            if not iso_date:
                continue

            meal_lines: list[str] = []
            for cell in cells[1:]:
                raw_html_lines = cell.get_text("\n", strip=True)
                for line in clean_lines(raw_html_lines):
                    # Kalori satırlarını (ör. "850 kcal" veya sadece sayı) ayıklamak istersen burayı özelleştirebilirsin
                    if line.lower() not in meal_lines:
                        meal_lines.append(line)

            if meal_lines:
                results[iso_date] = meal_lines

    return results


def parse_turkish_date_from_text(text: str, default_year: int) -> str | None:
    # Örn: "28 Kasım 2026" veya "28 Kasım"
    m = re.search(
        r"\b(\d{1,2})\s+(ocak|şubat|subat|mart|nisan|mayıs|mayis|haziran|temmuz|ağustos|agustos|eylül|eylul|ekim|kasım|kasim|aralık|aralik)(?:\s+(\d{4}))?\b",
        text.lower(),
    )
    if m:
        day = int(m.group(1))
        month = TURKISH_MONTHS[m.group(2)]
        year = int(m.group(3)) if m.group(3) else default_year
        try:
            return datetime(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return None

    m_num = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](\d{4}))?\b", text)
    if m_num:
        day = int(m_num.group(1))
        month = int(m_num.group(2))
        year = int(m_num.group(3)) if m_num.group(3) else default_year
        try:
            return datetime(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return None

    return None


def extract_kyk_meals(block_text: str) -> dict[str, list[str]]:
    """
    Bir gün bloğundaki metinden Kahvaltı ve Akşam yemeği kalemlerini ayırır.
    """
    lines = clean_lines(block_text)
    breakfast: list[str] = []
    dinner: list[str] = []
    current_meal: str | None = None

    for line in lines:
        low = line.lower()
        if any(k in low for k in ("kahvaltı", "kahvalti", "sabah")):
            current_meal = "breakfast"
            # Aynı satırda ":" sonrası yemek adı varsa ekle
            if ":" in line:
                after = line.split(":", 1)[1].strip()
                if after:
                    breakfast.extend([x.strip() for x in re.split(r",|/", after) if x.strip()])
            continue

        if any(k in low for k in ("akşam", "aksam")):
            current_meal = "dinner"
            if ":" in line:
                after = line.split(":", 1)[1].strip()
                if after:
                    dinner.extend([x.strip() for x in re.split(r",|/", after) if x.strip()])
            continue

        # Tarih veya gün adı satırlarını yemek listesine katma
        if re.fullmatch(
            r"(pazartesi|salı|sali|çarşamba|carsamba|perşembe|persembe|cuma|cumartesi|pazar)",
            low,
        ):
            continue
        if parse_turkish_date_from_text(line, 2026):
            continue

        if current_meal == "breakfast":
            breakfast.append(line)
        elif current_meal == "dinner":
            dinner.append(line)

    return {"breakfast": breakfast, "dinner": dinner}


def scrape_kyk(default_year: int) -> dict[str, dict[str, list[str]]]:
    for url in KYK_URLS:
        html = fetch_html(url)
        if not html:
            continue

        soup = BeautifulSoup(html, "html.parser")
        parsed_days: dict[str, dict[str, list[str]]] = {}

        # Kart, bölüm veya tablo satırı adaylarını tara
        candidates = soup.find_all(["article", "section", "tr", "li", "div"])
        for el in candidates:
            # Çok büyük kapsayıcı div'leri atla
            if el.name == "div" and len(el.find_all(["div", "article", "section"])) > 4:
                continue

            text = el.get_text("\n", strip=True)
            if len(text) < 15 or len(text) > 1200:
                continue

            iso_date = parse_turkish_date_from_text(text, default_year)
            if not iso_date:
                continue

            meals = extract_kyk_meals(text)
            if meals["breakfast"] or meals["dinner"]:
                existing = parsed_days.get(iso_date, {"breakfast": [], "dinner": []})
                for k in ("breakfast", "dinner"):
                    for item in meals[k]:
                        if item not in existing[k]:
                            existing[k].append(item)
                parsed_days[iso_date] = existing

        if parsed_days:
            print(f"[INFO] KYK parsed {len(parsed_days)} days from {url}")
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
        lunch_map = parse_sks_table(lunch_html, default_year)
        print(f"[INFO] SKS lunch parsed {len(lunch_map)} days.")
        for d_str, items in lunch_map.items():
            ensure_day(d_str)["sks"]["lunch"] = items

    dinner_html = fetch_html(SKS_DINNER_URL)
    if dinner_html:
        dinner_map = parse_sks_table(dinner_html, default_year)
        print(f"[INFO] SKS dinner parsed {len(dinner_map)} days.")
        for d_str, items in dinner_map.items():
            ensure_day(d_str)["sks"]["dinner"] = items

    kyk_map = scrape_kyk(default_year)
    for d_str, meals in kyk_map.items():
        day_entry = ensure_day(d_str)
        if meals["breakfast"]:
            day_entry["kyk"]["breakfast"] = meals["breakfast"]
        if meals["dinner"]:
            day_entry["kyk"]["dinner"] = meals["dinner"]

    # Sadece en az bir öğün verisi bulunan günleri sıralı tut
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
