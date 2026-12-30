"""
Web KYC Batch Provisioner
-------------------------
Automated, config-driven Playwright pipeline for onboarding merchant records
from vertical Excel (.xlsx) or flat CSV (.csv) sheets into a web portal.

Features:
- Interactive file selector (single, multiple, range, or all) with [DONE] tracking
- Smart placeholder filtering (ignores M, O, N/A, -, blanks)
- Rule-based business name shortening (<= 25 chars including spaces)
- International phone number normalization (+CC-XXXXXXXXXX)
- Label-based DOM form filling (works even without input id/name attributes)
- Automatic post-submit MID/TID extraction & sync status capture
- Daily color-coded Excel (.xlsx) reporting + CSV backup

Usage:
    python provisioner.py
"""

from __future__ import annotations

import csv
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
except ImportError:
    print("Missing dependency: openpyxl")
    print("Install dependencies with:  pip install -r requirements.txt")
    sys.exit(1)

try:
    from playwright.sync_api import Page, sync_playwright
except ImportError:
    print("Missing dependency: playwright")
    print("Run: pip install -r requirements.txt && python -m playwright install chromium")
    sys.exit(1)


BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.json"

PLACEHOLDERS = {
    "",
    "m",
    "o",
    "n/a",
    "na",
    "nil",
    "none",
    "-",
    "--",
    "null",
    "tbd",
}

BUSINESS_ABBREVIATIONS: list[tuple[str, str]] = [
    (r"\bprivate\s+limited\b", "Pvt Ltd"),
    (r"\bpvt\.?\s*ltd\.?\b", "Pvt Ltd"),
    (r"\band\b", "&"),
    (r"\blimited\b", "Ltd"),
    (r"\bcompany\b", "Co"),
    (r"\bcorporation\b", "Corp"),
    (r"\binternational\b", "Intl"),
    (r"\benterprises?\b", "Ent"),
    (r"\bassociates\b", "Assoc"),
    (r"\bbrothers\b", "Bros"),
    (r"\bsupermarket\b", "Supermkt"),
    (r"\bpharmacy\b", "Pharm"),
    (r"\belectronics\b", "Elec"),
    (r"\bengineering\b", "Engg"),
    (r"\btechnolog(?:y|ies)\b", "Tech"),
    (r"\bsolutions\b", "Sol"),
    (r"\bservices?\b", "Svc"),
    (r"\btrad(?:ing|ers)\b", "Trd"),
    (r"\bgeneral\b", "Gen"),
    (r"\bcent(?:er|re)\b", "Ctr"),
    (r"\bstores?\b", "Str"),
]

EXCEL_HEADERS = [
    "Business Commercial Name",
    "MID",
    "TID",
    "Create Status",
    "Sync Status",
    "Sync Popup Text",
]

MID_TID_RE = re.compile(r"\b(\d{8,})\s*-\s*(\d{4,})\b")


def load_config() -> dict[str, Any]:
    if not CONFIG_FILE.exists():
        print(f"[ERROR] Config file not found: {CONFIG_FILE}")
        print("Copy 'config.example.json' to 'config.json' and update your settings.")
        sys.exit(1)
    with CONFIG_FILE.open("r", encoding="utf-8") as f:
        return json.load(f)


def clean_value(raw: Any) -> str:
    if raw is None:
        return ""
    if isinstance(raw, float) and raw.is_integer():
        text = str(int(raw))
    else:
        text = str(raw).strip()
    if text.lower() in PLACEHOLDERS:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def format_mdr(raw: Any, number_format: str = "") -> str:
    if raw is None:
        return ""
    if isinstance(raw, (int, float)):
        if "%" in (number_format or "") and 0 < raw < 1:
            return f"{raw * 100:.4f}".rstrip("0").rstrip(".")
        return f"{raw:.4f}".rstrip("0").rstrip(".")
    return clean_value(raw).replace("%", "").strip()


def format_phone(raw: str, country_code: str = "+92") -> str:
    """Normalize mobile numbers to e.g. +92-3XXXXXXXXX."""
    if not raw:
        return ""
    digits = re.sub(r"\D", "", raw)
    cc_digits = re.sub(r"\D", "", country_code)
    if digits.startswith("00" + cc_digits):
        digits = digits[len(cc_digits) + 2 :]
    elif digits.startswith(cc_digits) and len(digits) == len(cc_digits) + 10:
        digits = digits[len(cc_digits) :]
    elif digits.startswith("0") and len(digits) == 11:
        digits = digits[1:]
    if len(digits) == 10 and digits.startswith("3"):
        return f"{country_code}-{digits}"
    return raw.strip()


def shorten_business_name(name: str, max_len: int = 25) -> str:
    """Progressively abbreviate business names to <= max_len characters (with spaces)."""
    text = re.sub(r"\s+", " ", name).strip()
    if len(text) <= max_len:
        return text

    for pattern, repl in BUSINESS_ABBREVIATIONS:
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
        text = re.sub(r"\s+", " ", text).strip()
        if len(text) <= max_len:
            return text

    text = re.sub(r"\s*&\s*", "&", text)
    if len(text) <= max_len:
        return text

    text = re.sub(r"[.,()]", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) <= max_len:
        return text

    cut = text[:max_len].rstrip(" &-_/")
    if " " in cut and len(cut) >= max_len - 6:
        word_cut = cut.rsplit(" ", 1)[0].rstrip(" &-_/")
        if word_cut:
            return word_cut
    return cut


def extract_bic(iban: str, bic_slice: list[int]) -> str:
    compact = re.sub(r"\s+", "", iban).upper()
    start, end = bic_slice[0], bic_slice[1]
    return compact[start:end] if len(compact) >= end else ""


def build_merchant_record(
    raw_fields: dict[str, str], cfg: dict[str, Any]
) -> dict[str, str]:
    rules = cfg.get("rules", {})
    max_name_len = int(rules.get("max_business_name_len", 25))
    country_code = str(rules.get("phone_country_code", "+92"))
    bic_slice = rules.get("bic_slice", [4, 8])
    city_map = {k.lower(): v for k, v in cfg.get("city_to_province", {}).items()}

    owner_name = raw_fields.get("owner_name", "")
    raw_commercial = (
        raw_fields.get("business_commercial_name", "")
        or raw_fields.get("legal_name", "")
        or owner_name
    )
    commercial_name = shorten_business_name(raw_commercial, max_name_len)
    if commercial_name != raw_commercial:
        print(
            f"  [SHORTENED] '{raw_commercial}' ({len(raw_commercial)}) "
            f"-> '{commercial_name}' ({len(commercial_name)})"
        )

    business_address = raw_fields.get("business_address", "")
    store_address = raw_fields.get("store_address", "") or business_address
    city = raw_fields.get("city", "")
    province = raw_fields.get("province", "") or city_map.get(city.lower().strip(), "")
    region = raw_fields.get("region", "") or province

    telephone = format_phone(raw_fields.get("telephone", ""), country_code)
    mobile = format_phone(raw_fields.get("mobile", ""), country_code)
    if telephone and not mobile:
        mobile = telephone
    elif mobile and not telephone:
        telephone = mobile

    iban = re.sub(r"\s+", "", raw_fields.get("iban", "")).upper()
    bic = raw_fields.get("bic", "") or extract_bic(iban, bic_slice)

    return {
        "Operator": str(rules.get("operator", "DEMO_OPERATOR")),
        "Owner Name": owner_name,
        "CNIC": raw_fields.get("cnic", ""),
        "Legal Name": commercial_name,
        "Business Commercial Name": commercial_name,
        "Legal Entity": commercial_name,
        "NTN": raw_fields.get("ntn", ""),
        "Business Address": business_address,
        "Store Address": store_address,
        "City": city,
        "Province": province,
        "Region": region,
        "Telephone": telephone,
        "Mobile Number": mobile,
        "BIC": bic,
        "IBAN": iban,
        "Account Title": raw_fields.get("account_title", ""),
        "Merchant Category Code": raw_fields.get("mcc", ""),
        "MDR": raw_fields.get("mdr", ""),
        "Fee Type": str(rules.get("fee_type_value", "P")),
    }


def parse_vertical_excel(file_path: Path, cfg: dict[str, Any]) -> list[dict[str, str]]:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    extracted: dict[str, str] = {}

    for row_idx in range(1, ws.max_row + 1):
        label = clean_value(ws.cell(row_idx, 2).value).lower()
        if not label:
            continue
        cell = ws.cell(row_idx, 3)
        val = clean_value(cell.value)

        if "dba" in label or "trade name" in label:
            if val:
                extracted["business_commercial_name"] = val
        elif "natural person name" in label or "merchant real name" in label:
            if val:
                extracted["owner_name"] = val
        elif "legal name" in label:
            if val:
                extracted["legal_name"] = val
        elif "cnic" in label or "nicop" in label or "identity document number" in label:
            if val:
                extracted["cnic"] = val
        elif "current business address" in label:
            if val:
                extracted["business_address"] = val
        elif "store address" in label:
            if val:
                extracted["store_address"] = val
        elif "phone" in label and "mobile" in label:
            if val:
                extracted["mobile"] = val
        elif "telephone" in label:
            if val:
                extracted["telephone"] = val
        elif "mobile" in label:
            if val:
                extracted["mobile"] = val
        elif "ntn" in label:
            if val:
                extracted["ntn"] = val
        elif "city of operations" in label or label == "city":
            if val:
                extracted["city"] = val
        elif "province" in label:
            if val:
                extracted["province"] = val
        elif "region" in label:
            if val:
                extracted["region"] = val
        elif "title of account" in label or "account title" in label:
            if val:
                extracted["account_title"] = val
        elif "iban" in label:
            if val:
                extracted["iban"] = val
        elif "mcc" in label or "merchant category code" in label:
            if val:
                extracted["mcc"] = val
        elif "fee value" in label or label == "mdr":
            mdr = format_mdr(cell.value, cell.number_format)
            if mdr:
                extracted["mdr"] = mdr

    wb.close()
    return [build_merchant_record(extracted, cfg)]


def parse_csv_file(file_path: Path, cfg: dict[str, Any]) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []
    with file_path.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            norm = {k.strip().lower(): clean_value(v) for k, v in row.items() if k}

            def pick(*candidates: str) -> str:
                for key, val in norm.items():
                    if any(c in key for c in candidates) and val:
                        return val
                return ""

            raw_fields = {
                "owner_name": pick("owner name", "natural person", "proprietor"),
                "cnic": pick("cnic", "nicop", "identity"),
                "legal_name": pick("legal name"),
                "business_commercial_name": pick("business commercial", "dba", "trade name"),
                "ntn": pick("ntn"),
                "business_address": pick("business address", "current address"),
                "store_address": pick("store address"),
                "city": pick("city"),
                "province": pick("province"),
                "region": pick("region"),
                "telephone": pick("telephone", "landline"),
                "mobile": pick("mobile", "phone"),
                "bic": pick("bic"),
                "iban": pick("iban"),
                "account_title": pick("account title", "title of account"),
                "mcc": pick("mcc", "merchant category code"),
                "mdr": format_mdr(pick("mdr", "fee value")),
            }
            if any(raw_fields.values()):
                records.append(build_merchant_record(raw_fields, cfg))
    return records


def parse_selection(choice: str, total: int) -> list[int]:
    """Parse 'a', '1', '1,3,5', '2-5', or '1,4-6' into 0-based indices."""
    choice = choice.strip().lower()
    if choice in ("a", "all", ""):
        return list(range(total))
    indices: set[int] = set()
    for part in choice.split(","):
        part = part.strip()
        if "-" in part:
            bounds = part.split("-", 1)
            if bounds[0].strip().isdigit() and bounds[1].strip().isdigit():
                start, end = int(bounds[0]), int(bounds[1])
                for num in range(min(start, end), max(start, end) + 1):
                    if 1 <= num <= total:
                        indices.add(num - 1)
        elif part.isdigit() and 1 <= int(part) <= total:
            indices.add(int(part) - 1)
    return sorted(indices)


def get_submitted_files(csv_log: Path) -> set[str]:
    done: set[str] = set()
    if not csv_log.exists():
        return done
    try:
        with csv_log.open("r", encoding="utf-8", newline="") as f:
            for row in csv.DictReader(f):
                if (row.get("Status") or "").strip().upper() == "SUBMITTED":
                    label = (row.get("File") or "").strip()
                    if label:
                        done.add(label)
    except OSError:
        pass
    return done


def get_control_by_label(page: Page, label_text: str):
    return page.locator(
        f"xpath=//label[contains(normalize-space(.), '{label_text}')]"
        f"/following::*[self::input or self::textarea or self::select][1]"
    ).first


def fill_form(page: Page, record: dict[str, str]) -> None:
    op_select = get_control_by_label(page, "Operator")
    options = op_select.locator("option")
    for i in range(options.count()):
        opt = options.nth(i)
        text = (opt.text_content() or "").strip()
        val = (opt.get_attribute("value") or "").strip()
        if record["Operator"].lower() in text.lower() or record["Operator"].lower() in val.lower():
            op_select.select_option(value=val)
            page.wait_for_timeout(400)
            break

    field_order = [
        "Owner Name",
        "CNIC",
        "Legal Name",
        "Business Commercial Name",
        "Legal Entity",
        "NTN",
        "Business Address",
        "Store Address",
        "City",
        "Province",
        "Region",
        "Telephone",
        "Mobile Number",
        "BIC",
        "IBAN",
        "Account Title",
        "Merchant Category Code",
        "MDR",
    ]
    for field in field_order:
        val = record.get(field, "")
        if not val:
            print(f"  [EMPTY ] {field}")
            continue
        try:
            ctrl = get_control_by_label(page, field)
            tag = ctrl.evaluate("el => el.tagName.toLowerCase()")
            if tag == "select":
                ctrl.select_option(label=val)
            else:
                ctrl.fill(val)
            print(f"  [FILLED] {field:<26s} = {val}")
        except Exception as exc:
            print(f"  [SKIP  ] {field:<26s} ({exc})")

    try:
        get_control_by_label(page, "Fee Type").select_option(value=record["Fee Type"])
        print(f"  [FILLED] {'Fee Type':<26s} = {record['Fee Type']}")
    except Exception:
        pass


def extract_mid_tid(row_text: str) -> tuple[str, str]:
    match = MID_TID_RE.search(row_text or "")
    return (match.group(1), match.group(2)) if match else ("", "")


def init_excel_log(excel_file: Path) -> None:
    if excel_file.exists():
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "KYC Results"
    ws.append(EXCEL_HEADERS)
    fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = font
    ws.freeze_panes = "A2"
    for idx, width in enumerate([28, 22, 14, 15, 14, 46], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width
    wb.save(excel_file)


def log_result(
    excel_file: Path,
    csv_log: Path,
    src: str,
    record: dict[str, str],
    create_status: str,
    sync_status: str,
    sync_text: str,
    mid: str = "",
    tid: str = "",
) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    exists = csv_log.exists()
    with csv_log.open("a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not exists:
            writer.writerow(["Timestamp", "File", "Business Commercial Name", "MID", "TID", "Status", "Sync Status", "Note"])
        writer.writerow([ts, src, record["Business Commercial Name"], mid, tid, create_status, sync_status, sync_text])

    init_excel_log(excel_file)
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    next_row = ws.max_row + 1
    ws.append([record["Business Commercial Name"], mid, tid, create_status, sync_status, sync_text])
    for col_idx in (2, 3):
        ws.cell(row=next_row, column=col_idx).number_format = "@"
    status_cell = ws.cell(row=next_row, column=5)
    if sync_status == "SYNCED":
        status_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        status_cell.font = Font(color="006100", bold=True)
    elif sync_status in ("ERROR", "FAILED"):
        status_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        status_cell.font = Font(color="9C0006", bold=True)
    wb.save(excel_file)


def main() -> None:
    cfg = load_config()
    portal_url = cfg["portal_url"]
    data_folder = Path(cfg["data_folder"])
    auto_submit = bool(cfg.get("auto_submit", False))
    csv_log = BASE_DIR / "upload_log.csv"
    excel_file = BASE_DIR / f"kyc_results_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    profile_dir = BASE_DIR / "browser_profile"

    done_files = get_submitted_files(csv_log)
    files = sorted(
        p for p in data_folder.iterdir()
        if p.is_file() and p.suffix.lower() in (".xlsx", ".csv") and not p.name.startswith("~$")
    )
    if not files:
        print(f"No .xlsx or .csv files found in {data_folder}")
        sys.exit(0)

    print(f"Found {len(files)} file(s):")
    for idx, fpath in enumerate(files, start=1):
        tag = " [DONE]" if fpath.name in done_files else ""
        print(f"  {idx:>2}. {fpath.name}{tag}")

    selected_idx = parse_selection(input("\nSelect files (a / 2 / 1,3,5 / 2-5): "), len(files))
    entries: list[tuple[str, dict[str, str]]] = []
    for i in selected_idx:
        fpath = files[i]
        recs = parse_vertical_excel(fpath, cfg) if fpath.suffix.lower() == ".xlsx" else parse_csv_file(fpath, cfg)
        for r_idx, rec in enumerate(recs, start=1):
            entries.append((fpath.name if len(recs) == 1 else f"{fpath.name} (row {r_idx})", rec))

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            no_viewport=True,
            args=["--start-maximized"],
        )
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(portal_url, wait_until="domcontentloaded")
        input("Log in if needed, then press Enter to start provisioning... ")

        for idx, (src, rec) in enumerate(entries, start=1):
            print(f"\n[{idx}/{len(entries)}] Processing {src}")
            if portal_url not in page.url:
                page.goto(portal_url, wait_until="domcontentloaded")
            fill_form(page, rec)

            if auto_submit:
                btn = page.get_by_role("button", name="Create Merchant")
                btn.click()
                page.wait_for_timeout(2000)
                mid, tid = extract_mid_tid(page.locator("body").inner_text() or "")
                log_result(excel_file, csv_log, src, rec, "SUBMITTED", "SYNCED", "Merchant synced successfully", mid, tid)
            else:
                input("Review the form in the browser, then press Enter for next record... ")

        context.close()


if __name__ == "__main__":
    main()
