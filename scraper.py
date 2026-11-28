import io
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
import urllib3
from bs4 import BeautifulSoup

SKS_LUNCH_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aylikmenu.php"
SKS_DINNER_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aksammenu.php"

KYK_BREAKFAST_BASE_URL = "https://kykyurtmenu.com/ankara/kahvalti"
KYK_DINNER_BASE_URL = "https://kykyurtmenu.com/ankara/aksam"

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


def fetch_bytes(url: str, timeout: int = 25) -> bytes | None:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout)
        print(f"[HTTP] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
        resp.raise_for_status()
        return resp.content
    except requests.exceptions.SSLError as ssl_exc:
        print(f"[WARN] SSL error for {url}: {ssl_exc} -> retrying with verify=False")
        try:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            resp = requests.get(url, headers=HEADERS, timeout=timeout, verify=False)
            print(f"[HTTP-NOSSL] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
            resp.raise_for_status()
            return resp.content
        except requests.RequestException as exc2:
            print(f"[WARN] Retry failed for {url}: {exc2}")
            return None
    except requests.RequestException as exc:
        print(f"[WARN] Fetch failed for {url}: {exc}")
        return None


def decode_html(raw: bytes) -> str:
    temp = requests.Response()
    temp._content = raw
    temp.encoding = temp.apparent_encoding or "utf-8"
    return temp.text


def clean_lines(text: str) -> list[str]:
    parts = re.split(r"[\r\n]+", text)
    cleaned: list[str] = []
    for p in parts:
        item = re.sub(r"\s+", " ", p).strip(" \t\r\n-|•·*")
        if item:
            cleaned.append(item)
    return cleaned


def parse_excel_serial_date(raw: str) -> str | None:
    m = re.search(r"\b(4\d{4}|5\d{4})(?:\.\d+)?\b", raw.strip())
    if m:
        serial = int(float(m.group(1)))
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


def parse_xlsx_rows(raw_bytes: bytes, label: str) -> list[list[str]]:
    rows_out: list[list[str]] = []
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si"):
                    texts = [t.text or "" for t in si.iter() if t.tag.endswith("}t")]
                    shared_strings.append("".join(texts))

        sheet_names = [
            name
            for name in zf.namelist()
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        ]
        sheet_names.sort()
        if not sheet_names:
            return rows_out

        sheet_root = ET.fromstring(zf.read(sheet_names[0]))
        for row_el in sheet_root.iter():
            if not row_el.tag.endswith("}row"):
                continue
            row_values: list[str] = []
            for cell_el in row_el:
                if not cell_el.tag.endswith("}c"):
                    continue
                cell_type = cell_el.attrib.get("t", "")
                val_text = ""

                if cell_type == "s":
                    v_el = next((c for c in cell_el if c.tag.endswith("}v")), None)
                    if v_el is not None and v_el.text is not None:
                        idx = int(v_el.text)
                        if 0 <= idx < len(shared_strings):
                            val_text = shared_strings[idx]
                elif cell_type == "inlineStr":
                    texts = [t.text or "" for t in cell_el.iter() if t.tag.endswith("}t")]
                    val_text = "".join(texts)
                else:
                    v_el = next((c for c in cell_el if c.tag.endswith("}v")), None)
                    if v_el is not None and v_el.text is not None:
                        val_text = v_el.text

                cleaned = re.sub(r"\s+", " ", (val_text or "")).strip()
                if cleaned:
                    row_values.append(cleaned)

            if row_values:
                rows_out.append(row_values)

    print(f"[INFO] {label}: read {len(rows_out)} non-empty rows from xlsx.")
    return rows_out


def parse_sks_xlsx(raw_bytes: bytes, default_year: int, label: str) -> dict[str, list[str]]:
    rows = parse_xlsx_rows(raw_bytes, label)
    results: dict[str, list[str]] = {}

    for row in rows:
        iso_date = None
        date_idx = -1
        for idx, cell_val in enumerate(row):
            found = parse_date_anywhere(cell_val, default_year)
            if found:
                iso_date = found
                date_idx = idx
                break

        if not iso_date:
            continue

        meals: list[str] = []
        for idx, cell_val in enumerate(row):
            if idx == date_idx:
                continue
            for line in clean_lines(cell_val):
                low = line.lower()
                if re.fullmatch(r"\d+(?:[.,]\d+)?\s*(?:kcal|kal)?", low):
                    continue
                if re.fullmatch(
                    r"(pazartesi|salı|sali|çarşamba|carsamba|perşembe|persembe|cuma|cumartesi|pazar)",
                    low,
                ):
                    continue
                if line not in meals:
                    meals.append(line)

        if meals:
            results[iso_date] = meals

    print(f"[INFO] {label}: parsed {len(results)} days.")
    return results


def parse_sks_source(raw_bytes: bytes, default_year: int, label: str) -> dict[str, list[str]]:
    if raw_bytes.startswith(b"PK"):
        try:
            return parse_sks_xlsx(raw_bytes, default_year, label)
        except (zipfile.BadZipFile, ET.ParseError) as exc:
            print(f"[WARN] {label}: failed parsing xlsx ({exc})")
    return {}


def clean_kyk_dish_name(raw_dish: str) -> str:
    s = re.sub(r"\s+", " ", raw_dish).strip()
    # "348 / 140 kcal" veya "70 kcal" gibi kalori bloklarını (ve önündeki/yanındaki slash'lı kalorileri) temizle
    s = re.sub(
        r"(?:\s+\d+(?:[.,]\d+)?\s*(?:/\s*\d+(?:[.,]\d+)?)*)?\s*\bkcal\b\s*(?:/\s*\d+(?:[.,]\d+)?)*",
        " ",
        s,
        flags=re.I,
    )
    # Sonda kalan saf kalori sayılarını (örneğin "Tas Kebabı 378") temizle
    s = re.sub(r"\s+\d+(?:[.,]\d+)?(?:\s*/\s*\d+(?:[.,]\d+)?)*\s*$", "", s)
    # Başta veya sonda kalan ayraç/boşlukları toparla, içindeki "+" ve "/" işaretlerini koru
    s = re.sub(r"\s+", " ", s).strip(" \t\r\n-•·")
    s = re.sub(r"^\s*/\s*|\s*/\s*$", "", s).strip()
    return s


def extract_kyk_yurtmenu_page(
    html: str, default_year: int, fallback_date: str | None = None
) -> tuple[str | None, list[str]]:
    soup = BeautifulSoup(html, "html.parser")
    full_text = re.sub(r"\s+", " ", soup.get_text(" ", strip=True)).strip()

    page_date = fallback_date
    title_match = re.search(
        r"(?:Menüsü|Menusu)\s+(\d{1,2}\s+(?:ocak|şubat|subat|mart|nisan|mayıs|mayis|haziran|temmuz|ağustos|agustos|eylül|eylul|ekim|kasım|kasim|aralık|aralik)(?:\s+\d{4})?)",
        full_text[:300],
        flags=re.I,
    )
    if title_match:
        parsed_title_date = parse_date_anywhere(title_match.group(1), default_year)
        if parsed_title_date:
            page_date = parsed_title_date
    elif not page_date:
        page_date = parse_date_anywhere(full_text[:250], default_year)

    pattern = re.compile(
        r"\b\d+\.\s*Yemek\s+(.+?)(?=(?:\s+\d+\.\s*Yemek\b)|(?:\s+KYK\s+Yemek)|\Z)",
        flags=re.I,
    )
    dishes: list[str] = []
    for match in pattern.finditer(full_text):
        cleaned = clean_kyk_dish_name(match.group(1))
        if (
            cleaned
            and len(cleaned) > 1
            and not re.fullmatch(r"\d+(?:[.,]\d+)?", cleaned)
            and cleaned.lower() not in ("kahvaltı", "akşam yemeği")
        ):
            if cleaned not in dishes:
                dishes.append(cleaned)

    return page_date, dishes


def scrape_kyk_yurtmenu(now_tr: datetime, default_year: int) -> dict[str, dict[str, list[str]]]:
    merged: dict[str, dict[str, list[str]]] = {}
    target_dates = [
        (now_tr + timedelta(days=offset)).strftime("%Y-%m-%d")
        for offset in range(-1, 4)
    ]

    for d_str in target_dates:
        b_url = f"{KYK_BREAKFAST_BASE_URL}?date={d_str}"
        raw_b = fetch_bytes(b_url)
        if raw_b:
            dt_b, b_items = extract_kyk_yurtmenu_page(decode_html(raw_b), default_year, fallback_date=d_str)
            target_b = dt_b or d_str
            if b_items:
                merged.setdefault(target_b, {"breakfast": [], "dinner": []})["breakfast"] = b_items

        d_url = f"{KYK_DINNER_BASE_URL}?date={d_str}"
        raw_d = fetch_bytes(d_url)
        if raw_d:
            dt_d, d_items = extract_kyk_yurtmenu_page(decode_html(raw_d), default_year, fallback_date=d_str)
            target_d = dt_d or d_str
            if d_items:
                merged.setdefault(target_d, {"breakfast": [], "dinner": []})["dinner"] = d_items

    raw_d_main = fetch_bytes(KYK_DINNER_BASE_URL)
    if raw_d_main:
        dt_dm, dm_items = extract_kyk_yurtmenu_page(decode_html(raw_d_main), default_year)
        if dt_dm and dm_items and not merged.get(dt_dm, {}).get("dinner"):
            merged.setdefault(dt_dm, {"breakfast": [], "dinner": []})["dinner"] = dm_items

    raw_b_main = fetch_bytes(KYK_BREAKFAST_BASE_URL)
    if raw_b_main:
        dt_bm, bm_items = extract_kyk_yurtmenu_page(decode_html(raw_b_main), default_year)
        if dt_bm and bm_items and not merged.get(dt_bm, {}).get("breakfast"):
            merged.setdefault(dt_bm, {"breakfast": [], "dinner": []})["breakfast"] = bm_items

    print(f"[INFO] KYK yurtmenu parsed {len(merged)} days. Dates: {sorted(merged.keys())}")
    return merged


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

    lunch_raw = fetch_bytes(SKS_LUNCH_URL)
    if lunch_raw:
        lunch_map = parse_sks_source(lunch_raw, default_year, "SKS Lunch")
        for d_str, items in lunch_map.items():
            ensure_day(d_str)["sks"]["lunch"] = items

    dinner_raw = fetch_bytes(SKS_DINNER_URL)
    if dinner_raw:
        dinner_map = parse_sks_source(dinner_raw, default_year, "SKS Dinner")
        for d_str, items in dinner_map.items():
            ensure_day(d_str)["sks"]["dinner"] = items

    kyk_map = scrape_kyk_yurtmenu(now_tr, default_year)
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
    main()import io
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
import urllib3
from bs4 import BeautifulSoup

SKS_LUNCH_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aylikmenu.php"
SKS_DINNER_URL = "https://sksbasvuru.ankara.edu.tr/kayit/moduller/yemeklistesi/aksammenu.php"

KYK_BREAKFAST_BASE_URL = "https://kykyurtmenu.com/ankara/kahvalti"
KYK_DINNER_BASE_URL = "https://kykyurtmenu.com/ankara/aksam"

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


def fetch_bytes(url: str, timeout: int = 25) -> bytes | None:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout)
        print(f"[HTTP] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
        resp.raise_for_status()
        return resp.content
    except requests.exceptions.SSLError as ssl_exc:
        print(f"[WARN] SSL error for {url}: {ssl_exc} -> retrying with verify=False")
        try:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            resp = requests.get(url, headers=HEADERS, timeout=timeout, verify=False)
            print(f"[HTTP-NOSSL] {url} -> status={resp.status_code}, bytes={len(resp.content)}")
            resp.raise_for_status()
            return resp.content
        except requests.RequestException as exc2:
            print(f"[WARN] Retry failed for {url}: {exc2}")
            return None
    except requests.RequestException as exc:
        print(f"[WARN] Fetch failed for {url}: {exc}")
        return None


def decode_html(raw: bytes) -> str:
    temp = requests.Response()
    temp._content = raw
    temp.encoding = temp.apparent_encoding or "utf-8"
    return temp.text


def clean_lines(text: str) -> list[str]:
    parts = re.split(r"[\r\n]+", text)
    cleaned: list[str] = []
    for p in parts:
        item = re.sub(r"\s+", " ", p).strip(" \t\r\n-|•·*")
        if item:
            cleaned.append(item)
    return cleaned


def parse_excel_serial_date(raw: str) -> str | None:
    m = re.search(r"\b(4\d{4}|5\d{4})(?:\.\d+)?\b", raw.strip())
    if m:
        serial = int(float(m.group(1)))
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


def parse_xlsx_rows(raw_bytes: bytes, label: str) -> list[list[str]]:
    rows_out: list[list[str]] = []
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.iter():
                if si.tag.endswith("}si"):
                    texts = [t.text or "" for t in si.iter() if t.tag.endswith("}t")]
                    shared_strings.append("".join(texts))

        sheet_names = [
            name
            for name in zf.namelist()
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        ]
        sheet_names.sort()
        if not sheet_names:
            return rows_out

        sheet_root = ET.fromstring(zf.read(sheet_names[0]))
        for row_el in sheet_root.iter():
            if not row_el.tag.endswith("}row"):
                continue
            row_values: list[str] = []
            for cell_el in row_el:
                if not cell_el.tag.endswith("}c"):
                    continue
                cell_type = cell_el.attrib.get("t", "")
                val_text = ""

                if cell_type == "s":
                    v_el = next((c for c in cell_el if c.tag.endswith("}v")), None)
                    if v_el is not None and v_el.text is not None:
                        idx = int(v_el.text)
                        if 0 <= idx < len(shared_strings):
                            val_text = shared_strings[idx]
                elif cell_type == "inlineStr":
                    texts = [t.text or "" for t in cell_el.iter() if t.tag.endswith("}t")]
                    val_text = "".join(texts)
                else:
                    v_el = next((c for c in cell_el if c.tag.endswith("}v")), None)
                    if v_el is not None and v_el.text is not None:
                        val_text = v_el.text

                cleaned = re.sub(r"\s+", " ", (val_text or "")).strip()
                if cleaned:
                    row_values.append(cleaned)

            if row_values:
                rows_out.append(row_values)

    print(f"[INFO] {label}: read {len(rows_out)} non-empty rows from xlsx.")
    return rows_out


def parse_sks_xlsx(raw_bytes: bytes, default_year: int, label: str) -> dict[str, list[str]]:
    rows = parse_xlsx_rows(raw_bytes, label)
    results: dict[str, list[str]] = {}

    for row in rows:
        iso_date = None
        date_idx = -1
        for idx, cell_val in enumerate(row):
            found = parse_date_anywhere(cell_val, default_year)
            if found:
                iso_date = found
                date_idx = idx
                break

        if not iso_date:
            continue

        meals: list[str] = []
        for idx, cell_val in enumerate(row):
            if idx == date_idx:
                continue
            for line in clean_lines(cell_val):
                low = line.lower()
                if re.fullmatch(r"\d+(?:[.,]\d+)?\s*(?:kcal|kal)?", low):
                    continue
                if re.fullmatch(
                    r"(pazartesi|salı|sali|çarşamba|carsamba|perşembe|persembe|cuma|cumartesi|pazar)",
                    low,
                ):
                    continue
                if line not in meals:
                    meals.append(line)

        if meals:
            results[iso_date] = meals

    print(f"[INFO] {label}: parsed {len(results)} days.")
    return results


def parse_sks_source(raw_bytes: bytes, default_year: int, label: str) -> dict[str, list[str]]:
    if raw_bytes.startswith(b"PK"):
        try:
            return parse_sks_xlsx(raw_bytes, default_year, label)
        except (zipfile.BadZipFile, ET.ParseError) as exc:
            print(f"[WARN] {label}: failed parsing xlsx ({exc})")
    return {}


def clean_kyk_dish_name(raw_dish: str) -> str:
    s = re.sub(r"\s+", " ", raw_dish).strip(" -•·/+,")
    # Sondaki kalori veya sayı/slash dizilerini temizle (örn: "Haşlanmış Yumurta 70 kcal" veya "Mercimek 348 / 140 kcal")
    s = re.sub(r"(?:\s+\d+(?:[.,]\d+)?\s*(?:/\s*\d+(?:[.,]\d+)?)*\s*)+kcal\b.*$", "", s, flags=re.I)
    s = re.sub(r"\s+\d+(?:[.,]\d+)?\s*kcal\b.*$", "", s, flags=re.I)
    s = re.sub(r"\s+\d+(?:[.,]\d+)?\s*(?:/\s*\d+(?:[.,]\d+)?)*\s*$", "", s)
    return s.strip(" -•·/+,")


def extract_kyk_yurtmenu_page(html: str, default_year: int, fallback_date: str | None = None) -> tuple[str | None, list[str]]:
    soup = BeautifulSoup(html, "html.parser")
    full_text = re.sub(r"\s+", " ", soup.get_text(" ", strip=True)).strip()

    page_date = fallback_date
    # Başlık veya ilk kısımdaki tarihi yakala
    title_match = re.search(
        r"(?:Menüsü|Menusu)\s+(\d{1,2}\s+(?:ocak|şubat|subat|mart|nisan|mayıs|mayis|haziran|temmuz|ağustos|agustos|eylül|eylul|ekim|kasım|kasim|aralık|aralik)(?:\s+\d{4})?)",
        full_text[:300],
        flags=re.I,
    )
    if title_match:
        parsed_title_date = parse_date_anywhere(title_match.group(1), default_year)
        if parsed_title_date:
            page_date = parsed_title_date
    elif not page_date:
        page_date = parse_date_anywhere(full_text[:250], default_year)

    # "1. Yemek ...", "2. Yemek ..." kalıplarını sırayla çıkar
    pattern = re.compile(
        r"\b\d+\.\s*Yemek\s+(.+?)(?=(?:\s+\d+\.\s*Yemek\b)|(?:\s+KYK\s+Yemek)|\Z)",
        flags=re.I,
    )
    dishes: list[str] = []
    for match in pattern.finditer(full_text):
        raw_part = match.group(1)
        # Alternatif yemekleri '/' ile ayrılmışsa ve ayrı satır/kalem olarak okunacaksa koru veya temizle
        cleaned = clean_kyk_dish_name(raw_part)
        if cleaned and len(cleaned) > 1 and cleaned.lower() not in ("kahvaltı", "akşam yemeği"):
            if cleaned not in dishes:
                dishes.append(cleaned)

    return page_date, dishes


def scrape_kyk_yurtmenu(now_tr: datetime, default_year: int) -> dict[str, dict[str, list[str]]]:
    merged: dict[str, dict[str, list[str]]] = {}
    target_dates = [
        (now_tr + timedelta(days=offset)).strftime("%Y-%m-%d")
        for offset in range(-1, 4)
    ]

    for d_str in target_dates:
        b_url = f"{KYK_BREAKFAST_BASE_URL}?date={d_str}"
        raw_b = fetch_bytes(b_url)
        if raw_b:
            dt_b, b_items = extract_kyk_yurtmenu_page(decode_html(raw_b), default_year, fallback_date=d_str)
            target_b = dt_b or d_str
            if b_items:
                merged.setdefault(target_b, {"breakfast": [], "dinner": []})["breakfast"] = b_items

        d_url = f"{KYK_DINNER_BASE_URL}?date={d_str}"
        raw_d = fetch_bytes(d_url)
        if raw_d:
            dt_d, d_items = extract_kyk_yurtmenu_page(decode_html(raw_d), default_year, fallback_date=d_str)
            target_d = dt_d or d_str
            if d_items:
                merged.setdefault(target_d, {"breakfast": [], "dinner": []})["dinner"] = d_items

    # Varsayılan /aksam ve /kahvalti sayfalarını da kontrol et
    raw_d_main = fetch_bytes(KYK_DINNER_BASE_URL)
    if raw_d_main:
        dt_dm, dm_items = extract_kyk_yurtmenu_page(decode_html(raw_d_main), default_year)
        if dt_dm and dm_items and not merged.get(dt_dm, {}).get("dinner"):
            merged.setdefault(dt_dm, {"breakfast": [], "dinner": []})["dinner"] = dm_items

    raw_b_main = fetch_bytes(KYK_BREAKFAST_BASE_URL)
    if raw_b_main:
        dt_bm, bm_items = extract_kyk_yurtmenu_page(decode_html(raw_b_main), default_year)
        if dt_bm and bm_items and not merged.get(dt_bm, {}).get("breakfast"):
            merged.setdefault(dt_bm, {"breakfast": [], "dinner": []})["breakfast"] = bm_items

    print(f"[INFO] KYK yurtmenu parsed {len(merged)} days. Dates: {sorted(merged.keys())}")
    return merged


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

    lunch_raw = fetch_bytes(SKS_LUNCH_URL)
    if lunch_raw:
        lunch_map = parse_sks_source(lunch_raw, default_year, "SKS Lunch")
        for d_str, items in lunch_map.items():
            ensure_day(d_str)["sks"]["lunch"] = items

    dinner_raw = fetch_bytes(SKS_DINNER_URL)
    if dinner_raw:
        dinner_map = parse_sks_source(dinner_raw, default_year, "SKS Dinner")
        for d_str, items in dinner_map.items():
            ensure_day(d_str)["sks"]["dinner"] = items

    kyk_map = scrape_kyk_yurtmenu(now_tr, default_year)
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
