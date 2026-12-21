import io
import hashlib
import json
import os
import re
import zipfile
from datetime import date, datetime, time
from pathlib import PurePosixPath
from xml.sax.saxutils import escape

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


st.set_page_config(page_title="Sky Report Generator", layout="wide")

RAW_SHEET = "Raw Data UK to check"
TOTAL_SHEET = "total number - no checks needed"
SUMMARY_SHEET = "Summary"
COMCAST_SHEET = "Comcast"
POSTCODES_SHEET = "Postcodes"
MACROS_SHEET = "MACROS"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
Q = lambda name: f"{{{NS_MAIN}}}{name}"

QUESTION_COLUMNS = [
    "When you go to the site, please confirm if the pub was:",
    "If the pub was open, but you couldn't enter, please select why:",
    "1. If other, please explain why:",
    "Please select the reason why the site was closed:",
    "2. If other, please explain why:",
    "Please select the reason why you think the site was closed down:",
    "If changed use, please describe what was at the location now:",
    "3. If other, please explain why:",
    "Was the premises name the same as provided on the report?",
    "If no, please detail any visible name:",
    "Please select which sport you were sent to audit?",
    "Please detail what competition you were sent to audit?",
    "Please detail the relevant match you were sent to audit:",
    "How many TV screens were visible in the venue?",
    "Were any of the TVs switched on?",
    "Were any of the TVs showing sports or sport news?",
    "Was the relevant match showing on the TV screens?",
    "Were any of the TVs showing a Sky Sports channel?",
    "Which channel was shown?",
    "If other, please detail the channel seen:",
    "If not fully visible, please detail what you could read from the logo that was visible:",
    "Please detail the channel showing the relevant game if it was not on Sky Sports",
    "Which sport was showing on the most screens?",
    "If other, please detail the sport seen:",
    "Please detail the team names visible:",
    "Was there a watermark visible on the screen?",
    "If yes, please select the watermark visible:",
    "If other, please describe the watermark:",
    "Did you see a VCID code on the screen?",
    "If yes, please detail the code you saw:",
    "How many people were watching the TV screens?",
    "Please detail the channel you saw on the TV screens:",
    "Was music (live or radio) being played in the venue?",
    "Did you see any internal or external sports advertising at the premises?",
    "If yes, please describe the advertising you saw and where you saw it.",
    "Were you able to enter and view each room in the venue?",
    "If no, please explain why not:",
    "Please confirm the postcode of the relevant site, as displayed on Google search:",
    "Please confirm whether you saw the relevant game showing in the venue:",
    "Please use this space to explain anything unusual about your visit or to clarify any detail of your report:",
]

BASE_REQUIRED = [
    "order_internal_id", "client_name", "internal_id", "site_internal_id",
    "responsibility", "site_name", "site_address_1", "site_address_2",
    "site_address_3", "site_city", "site_post_code", "submitted_date", "approval_date",
    "approved_by_name", "item_to_order", "end_date", "date_of_visit_local",
    "time_of_visit_local", "primary_result", "secondary_result", "tertiary_result",
    "site_code",
]

FIELD_ALIASES = {
    "site_internal_id": {
        "siteinternalid", "siteid", "servelegalsiteid", "slsiteid", "internalsiteid", "internalid"
    },
    "account_id": {
        "accountid", "accountid18", "salesforceid", "salesforceaccountid",
        "sfaccountid", "accountidentifier"
    },
    "city": {"city", "town", "sitecity", "sitetown", "towncity"},
    "postcode": {"postcode", "postalcode", "sitepostcode", "eircode"},
    "region": {"region", "newregion", "regionnumber", "regionno"},
    "territory": {"territory", "territorynumber", "territoryno"},
    "record_id": {"recordid", "recordidentifier", "skyrecordid"},
    "sky_reference_number": {
        "skyreferencenumber", "skyreference", "skyrefno", "skyrefnumber", "skyref",
        "ospreyid", "ospreyidentifier",
    },
    "premise_id": {"premiseid", "premisesid", "premiseidnumber", "premisesidentifier"},
    "pot": {"pot", "potid", "potnumber", "potno"},
}

LOOKUP_FIELDS = [
    "city", "region", "territory", "record_id",
    "sky_reference_number", "premise_id", "pot",
]
CRITICAL_LOOKUP_FIELDS = ["city", "region", "territory", "pot"]


def clean_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    return str(value).replace("\u00a0", " ").strip()


def normalise_header(value):
    return re.sub(r"[^a-z0-9]", "", clean_text(value).lower())


def normalise_key(value):
    # Sky's source process uses EXACT against Salesforce Account IDs.
    return clean_text(value)


def normalise_postcode_key(value):
    return re.sub(r"\s+", "", clean_text(value).upper())


def useful(value):
    return value is not None and clean_text(value) != ""


def smart_value(value):
    text = clean_text(value)
    if text == "":
        return None
    low = text.lower()
    if low == "true":
        return True
    if low == "false":
        return False
    if re.fullmatch(r"-?\d+", text) and len(text.lstrip("-")) <= 10:
        try:
            return int(text)
        except ValueError:
            pass
    if re.fullmatch(r"-?\d+\.\d+", text):
        try:
            return float(text)
        except ValueError:
            pass
    return text


def blank_zero_identifier(value):
    """Treat source placeholder zeroes as missing identifier values."""
    text = clean_text(value)
    if re.fullmatch(r"0+(?:\.0+)?", text):
        return None
    return value


def parse_date(value, label="date"):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean_text(value)
    if not text:
        return None
    parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        raise ValueError(f"Could not read {label}: {text!r}")
    return parsed.date()


def parse_time(value):
    if isinstance(value, datetime):
        return value.time().replace(microsecond=0)
    if isinstance(value, time):
        return value.replace(microsecond=0)
    text = clean_text(value)
    if not text:
        return None
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p", "%I:%M:%S %p"):
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    raise ValueError(f"Could not read visit time: {text!r}")


def excel_serial(value):
    epoch = datetime(1899, 12, 30)
    if isinstance(value, time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400
    if isinstance(value, date) and not isinstance(value, datetime):
        value = datetime.combine(value, time())
    if isinstance(value, datetime):
        delta = value - epoch
        return delta.days + delta.seconds / 86400 + delta.microseconds / 86400000000
    return value


def read_csv_bytes(data):
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            return pd.read_csv(io.BytesIO(data), dtype=str, keep_default_na=False, encoding=encoding)
        except UnicodeDecodeError as exc:
            last_error = exc
    raise last_error or ValueError("Could not decode CSV")


QUESTION_PREFIX = re.compile(r"^\s*Q\d+\s*-\s*")


def normalise_export_columns(df):
    """Strip the 'Q1234 - ' prefix used by the newer audit export format so
    old and new exports share the same column names."""
    renamed = {}
    for column in df.columns:
        stripped = QUESTION_PREFIX.sub("", str(column)).strip()
        renamed[column] = stripped
    targets = list(renamed.values())
    duplicates = sorted({name for name in targets if targets.count(name) > 1})
    if duplicates:
        raise ValueError(
            "The audit export has duplicate question columns once question numbers are removed: "
            + ", ".join(duplicates[:5])
        )
    return df.rename(columns=renamed)


def validate_export(df):
    df = normalise_export_columns(df)
    missing = [c for c in BASE_REQUIRED + QUESTION_COLUMNS if c not in df.columns]
    if missing:
        preview = ", ".join(missing[:8])
        suffix = "…" if len(missing) > 8 else ""
        raise ValueError(f"The audit export is missing {len(missing)} required column(s): {preview}{suffix}")
    sky = df[df["client_name"].str.strip().str.casefold() == "sky"].copy()
    if "status" in sky.columns:
        sky = sky[sky["status"].str.strip().str.casefold() == "approved"].copy()
    if sky.empty:
        raise ValueError("No approved Sky audits were found in the export.")
    return sky.reset_index(drop=True)


def has_account_id(value):
    text = clean_text(value)
    return text != "" and not re.fullmatch(r"0+(?:\.0+)?", text)


def split_missing_account_ids(df):
    """Separate audits whose site has no Sky Account ID (blank or 0 site_code).
    These cannot be matched to Region, Territory or Pot, so they are excluded."""
    mask = df["site_code"].map(has_account_id)
    excluded = df.loc[~mask, [
        "internal_id", "order_internal_id", "site_internal_id", "site_name",
        "site_post_code", "date_of_visit_local", "primary_result",
    ]].rename(columns={
        "internal_id": "Audit", "order_internal_id": "Order", "site_internal_id": "Site",
        "site_name": "Site name", "site_post_code": "Postcode",
        "date_of_visit_local": "Visit date", "primary_result": "Result",
    }).reset_index(drop=True)
    return df.loc[mask].reset_index(drop=True), excluded


def header_field(value):
    norm = normalise_header(value)
    for field, aliases in FIELD_ALIASES.items():
        if norm in aliases:
            return field
    return None


def detect_reference_table(rows):
    best = None
    for row_index, row in enumerate(rows[:15]):
        mapped = {}
        for col_index, value in enumerate(row):
            field = header_field(value)
            if field and field not in mapped:
                mapped[field] = col_index
        has_key = "account_id" in mapped or "site_internal_id" in mapped or "postcode" in mapped
        score = len(mapped) + (3 if has_key else 0)
        if has_key and score >= 4 and (best is None or score > best[0]):
            best = (score, row_index, mapped)
    return best


def merge_lookup(target, key, record, keep_blank=False):
    if not key:
        return
    existing = target.setdefault(key, {})
    for field, value in record.items():
        if useful(value):
            existing[field] = smart_value(value)
        elif keep_blank:
            existing[field] = None


def process_reference_rows(rows, source_label, maps, recognised):
    detected = detect_reference_table(rows)
    if not detected:
        return
    _, header_row, columns = detected
    recognised.append((source_label, sorted(columns)))
    for row in rows[header_row + 1:]:
        record = {}
        for field, col_index in columns.items():
            if col_index < len(row):
                record[field] = row[col_index]
        merge_lookup(maps["site"], normalise_key(record.get("site_internal_id")), record)
        # Preserve explicit blanks in the exact Account ID table so the latest
        # account master remains authoritative over historic LIVE values.
        merge_lookup(
            maps["account"], normalise_key(record.get("account_id")), record,
            keep_blank=True,
        )
        merge_lookup(maps["postcode"], normalise_postcode_key(record.get("postcode")), record)


def read_reference_files(files):
    maps = {"site": {}, "account": {}, "postcode": {}}
    recognised = []
    ignored = []
    for uploaded in files:
        data = uploaded.getvalue()
        suffix = os.path.splitext(uploaded.name)[1].lower()
        try:
            if suffix == ".csv":
                frame = read_csv_bytes(data)
                rows = [list(frame.columns)] + frame.astype(object).where(frame.notna(), None).values.tolist()
                before = len(recognised)
                process_reference_rows(rows, uploaded.name, maps, recognised)
                if len(recognised) == before:
                    ignored.append(uploaded.name)
            else:
                wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True, keep_links=False)
                found = False
                for ws in wb.worksheets:
                    rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200000), values_only=True))
                    before = len(recognised)
                    process_reference_rows(rows, f"{uploaded.name} — {ws.title}", maps, recognised)
                    found = found or len(recognised) > before
                wb.close()
                if not found:
                    ignored.append(uploaded.name)
        except Exception as exc:
            ignored.append(f"{uploaded.name} ({exc})")
    return maps, recognised, ignored


def workbook_sheet_paths(xlsx_bytes):
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as zf:
        workbook_xml = etree.fromstring(zf.read("xl/workbook.xml"))
        rels_xml = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_targets = {}
    for rel in rels_xml:
        rel_targets[rel.get("Id")] = rel.get("Target")
    result = {}
    sheets = workbook_xml.find(Q("sheets"))
    for index, sheet in enumerate(sheets if sheets is not None else []):
        rel_id = sheet.get(f"{{{NS_REL}}}id")
        target = rel_targets.get(rel_id, "")
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = str(PurePosixPath("xl") / target)
        result[sheet.get("name")] = (path, index)
    return result


def verify_template(xlsx_bytes, required_sheets, label):
    try:
        paths = workbook_sheet_paths(xlsx_bytes)
    except Exception as exc:
        raise ValueError(f"{label} is not a readable .xlsx workbook: {exc}") from exc
    missing = [name for name in required_sheets if name not in paths]
    if missing:
        raise ValueError(f"{label} is missing sheet(s): {', '.join(missing)}")
    return paths


def update_record(existing, values):
    for field, value in values.items():
        if useful(value):
            existing[field] = value


def read_live_support(live_bytes):
    wb = load_workbook(io.BytesIO(live_bytes), read_only=True, data_only=True, keep_links=False)
    existing_audits = set()
    history_site = {}
    history_account = {}
    total = wb[TOTAL_SHEET]
    for row in total.iter_rows(min_row=3, min_col=1, max_col=27, values_only=True):
        audit_id = normalise_key(row[2])
        if audit_id:
            existing_audits.add(audit_id)
        values = {
            "site_internal_id": row[3], "city": row[10], "postcode": row[11],
            "region": row[21], "territory": row[22], "account_id": row[23],
            "record_id": row[24], "sky_reference_number": row[25], "premise_id": row[26],
        }
        # The historic Pot sits in column AD and is read separately below only when needed.
        site_key = normalise_key(row[3])
        account_key = normalise_key(row[23])
        if site_key:
            update_record(history_site.setdefault(site_key, {}), values)
        if account_key:
            update_record(history_account.setdefault(account_key, {}), values)
    total_max_row = total.max_row

    # Read Pot from AD without loading the whole workbook in editable mode.
    for row in total.iter_rows(min_row=3, min_col=4, max_col=30, values_only=True):
        site_key = normalise_key(row[0])
        account_key = normalise_key(row[20])
        pot = row[26]
        if useful(pot):
            if site_key:
                history_site.setdefault(site_key, {})["pot"] = smart_value(pot)
            if account_key:
                history_account.setdefault(account_key, {})["pot"] = smart_value(pot)

    comcast = {}
    for row in wb[COMCAST_SHEET].iter_rows(min_row=2, min_col=1, max_col=2, values_only=True):
        visit_date = parse_date(row[0]) if row[0] is not None else None
        if visit_date:
            comcast[visit_date] = row[1]

    postcode_country = {}
    ireland_postcode_country = {}
    for row in wb[POSTCODES_SHEET].iter_rows(min_row=2, min_col=1, max_col=7, values_only=True):
        if useful(row[0]) and useful(row[2]):
            postcode_country[clean_text(row[0]).upper()] = row[2]
        if useful(row[4]) and useful(row[6]):
            ireland_postcode_country[clean_text(row[4]).upper()] = row[6]
    wb.close()
    return {
        "existing_audits": existing_audits,
        "history_site": history_site,
        "history_account": history_account,
        "total_max_row": total_max_row,
        "comcast": comcast,
        "postcode_country": postcode_country,
        "ireland_postcode_country": ireland_postcode_country,
    }


GB_POSTCODE = re.compile(r"^[A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2}$", re.I)
EIRCODE = re.compile(r"^[AC-FHKNPRTV-Y]\d{2}\s*[0-9AC-FHKNPRTV-Y]{4}$", re.I)


UK_MARKET = "England, Scotland & Wales"
IRELAND_MARKET = "NI & ROI"
MARKETS = [UK_MARKET, IRELAND_MARKET]


def detect_order_markets(df):
    """Classify every order ID in the export by its site postcodes.

    Returns {order_id: market}, where market is UK_MARKET, IRELAND_MARKET or
    None when the postcodes give no clear answer. Any number of orders is
    supported (e.g. an older UK order still receiving visits)."""
    markets = {}
    for order, group in df.groupby("order_internal_id", sort=False):
        score = 0
        for postcode in group["site_post_code"]:
            pc = re.sub(r"\s+", "", clean_text(postcode).upper())
            if pc.startswith("BT"):
                score += 4
            elif EIRCODE.fullmatch(pc):
                score += 3
            elif GB_POSTCODE.fullmatch(pc):
                score -= 1
        if score > 0:
            markets[order] = IRELAND_MARKET
        elif score < 0:
            markets[order] = UK_MARKET
        else:
            markets[order] = None
    return markets


def split_markets(order_markets):
    uk_orders = sorted(str(o) for o, m in order_markets.items() if m == UK_MARKET)
    ireland_orders = sorted(str(o) for o, m in order_markets.items() if m == IRELAND_MARKET)
    return uk_orders, ireland_orders


def combine_lookup(row, support, references):
    site_key = normalise_key(row.get("site_internal_id"))
    account_key = normalise_key(row.get("site_code"))
    postcode_key = normalise_postcode_key(row.get("site_post_code"))
    result = {}
    for source in (
        support["history_site"].get(site_key, {}),
        support["history_account"].get(account_key, {}),
        references["postcode"].get(postcode_key, {}),
        references["site"].get(site_key, {}),
    ):
        update_record(result, source)
    account_reference = references["account"].get(account_key, {})
    for field, value in account_reference.items():
        if useful(value):
            result[field] = value
        else:
            result[field] = None
    result["account_id"] = smart_value(row.get("site_code"))
    return result


def build_records(df, support, references):
    records = []
    duplicate_count = 0
    missing_rows = []
    for _, row_series in df.iterrows():
        row = row_series.to_dict()
        if normalise_key(row["internal_id"]) in support["existing_audits"]:
            duplicate_count += 1
            continue
        lookup = combine_lookup(row, support, references)
        account_reference_match = bool(
            references["account"].get(normalise_key(row.get("site_code")))
        )
        questions = [smart_value(row.get(question)) for question in QUESTION_COLUMNS]
        record = {
            "order": smart_value(row["order_internal_id"]),
            "client": smart_value(row["client_name"]),
            "audit": smart_value(row["internal_id"]),
            "site": smart_value(row["site_internal_id"]),
            "end_date": parse_date(row["end_date"], "end_date"),
            "responsibility": smart_value(row["responsibility"]),
            "name": smart_value(row["site_name"]),
            "address1": smart_value(row["site_address_1"]),
            "address2": smart_value(row["site_address_2"]),
            "address3": smart_value(row["site_address_3"]),
            "city": smart_value(row.get("site_city")) or lookup.get("city"),
            "postcode": smart_value(row["site_post_code"]),
            "submitted": parse_date(row["submitted_date"], "submitted_date"),
            "approved": parse_date(row["approval_date"], "approval_date"),
            "approver": smart_value(row["approved_by_name"]),
            "item": smart_value(row["item_to_order"]),
            "visit_date": parse_date(row["date_of_visit_local"], "date_of_visit_local"),
            "visit_time": parse_time(row["time_of_visit_local"]),
            "primary": smart_value(row["primary_result"]),
            "secondary": smart_value(row["secondary_result"]),
            "tertiary": smart_value(row["tertiary_result"]),
            "region": lookup.get("region"),
            "territory": lookup.get("territory"),
            "account_id": lookup.get("account_id"),
            "record_id": None,
            "sky_reference_number": lookup.get("sky_reference_number"),
            "premise_id": blank_zero_identifier(lookup.get("premise_id")),
            "pot": lookup.get("pot"),
            "questions": questions,
        }
        missing = [field for field in CRITICAL_LOOKUP_FIELDS if not useful(record.get(field))]
        if not account_reference_match:
            missing.insert(0, "account reference match")
        if missing:
            missing_rows.append({
                "internal_id": record["audit"], "site_internal_id": record["site"],
                "account_id": record["account_id"], "site_name": record["name"],
                "postcode": record["postcode"], "missing_fields": ", ".join(missing),
            })
        records.append(record)
    return records, duplicate_count, pd.DataFrame(missing_rows)


def postcode_prefix(postcode):
    return clean_text(postcode).upper()[:2]


def country_for(record, uk_orders, ireland_orders, support):
    prefix = postcode_prefix(record["postcode"])
    order = str(record["order"])
    if order in ireland_orders:
        return support["ireland_postcode_country"].get(prefix, "ROI")
    if order in uk_orders:
        return support["postcode_country"].get(prefix, "")
    return "Northern Ireland" if prefix == "BT" else ""


def proper_case(value):
    text = clean_text(value)
    return text.title() if text else ""


def dash_if_blank(value):
    return value if useful(value) or isinstance(value, bool) else "-"


def summary_values(record, uk_orders, ireland_orders, support):
    q = record["questions"]
    first_questions = [dash_if_blank(v) for v in q[10:13]]
    remaining_questions = [dash_if_blank(v) for v in q[0:10] + q[13:40]]
    visit_time = record["visit_time"].strftime("%H:%M") if record["visit_time"] else ""
    return first_questions + [
        country_for(record, uk_orders, ireland_orders, support),
        support["comcast"].get(record["visit_date"], ""),
        record["pot"], record["region"], record["territory"], record["account_id"],
        record["record_id"] or "", record["sky_reference_number"] if useful(record["sky_reference_number"]) else "",
        record["premise_id"] if useful(record["premise_id"]) else "",
        proper_case(record["name"]), record["address1"] or "", record["address2"] or "",
        record["city"] or "", record["postcode"] or "", record["visit_date"], visit_time,
        record["primary"], record["secondary"], record["tertiary"],
    ] + remaining_questions


def result_bucket(value):
    normalised = re.sub(r"[^a-z]", "", clean_text(value).lower())
    if normalised == "positive":
        return "positive"
    if normalised == "negative":
        return "negative"
    if normalised in {"notaccessed", "abort", "aborted"}:
        return "not_accessed"
    return "other"


def summary_stats(records, orders):
    orders = {str(order) for order in orders}
    relevant = [record for record in records if str(record["order"]) in orders]
    counts = {"positive": 0, "negative": 0, "not_accessed": 0}
    for record in relevant:
        bucket = result_bucket(record["primary"])
        if bucket in counts:
            counts[bucket] += 1
    counts["total"] = sum(counts.values())
    return counts


def combined_result_stats(records):
    counts = {"positive": 0, "negative": 0, "not_accessed": 0}
    for record in records:
        bucket = result_bucket(record["primary"])
        if bucket in counts:
            counts[bucket] += 1
    counts["total"] = sum(counts.values())
    return counts


def rounded_percentage(count, total):
    if not total:
        return 0
    return int((count * 100 / total) + 0.5)


def natural_date_list(records):
    dates = sorted({record["visit_date"] for record in records if record["visit_date"]})
    labels = [value.strftime("%d.%m") for value in dates]
    if not labels:
        return "the latest visits"
    if len(labels) == 1:
        return labels[0]
    if len(labels) == 2:
        return f"{labels[0]} and {labels[1]}"
    return f"{', '.join(labels[:-1])} and {labels[-1]}"


def result_label(singular, plural, count):
    return singular if count == 1 else plural


def build_email_content(records):
    stats = combined_result_stats(records)
    total = stats["total"]
    audit_word = "audit" if total == 1 else "audits"
    lines = [
        (
            result_label("Positive", "Positives", stats["positive"]),
            stats["positive"],
        ),
        (
            result_label("Negative", "Negatives", stats["negative"]),
            stats["negative"],
        ),
        ("Not Accessed", stats["not_accessed"]),
    ]
    bullet_text = [
        f"• {label}: {count} ({rounded_percentage(count, total)}% of {audit_word})"
        for label, count in lines
    ]
    bullet_text.append(f"• Total: {total} {audit_word}")
    intro = f"The data from {natural_date_list(records)} is in the shared drive."
    plain_text = "\n\n".join([
        "All,",
        intro,
        "The results are:",
        "\n".join(bullet_text),
    ])
    html_items = "".join(
        f"<li><strong>{escape(label)}</strong>: {count} "
        f"({rounded_percentage(count, total)}% of {escape(audit_word)})</li>"
        for label, count in lines
    )
    html_items += f"<li><strong>Total</strong>: {total} {escape(audit_word)}</li>"
    html_text = (
        "<div style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000\">"
        "<p>All,</p>"
        f"<p>{escape(intro)}</p>"
        "<p>The results are:</p>"
        f"<ul>{html_items}</ul>"
        "</div>"
    )
    return plain_text, html_text


def show_outlook_copy_button(plain_text, html_text):
    plain_json = json.dumps(plain_text)
    html_json = json.dumps(html_text)
    components.html(
        f"""
        <div style="font-family:Arial,sans-serif;display:flex;align-items:center;gap:10px">
          <button id="copy-email" style="background:#fff;border:1px solid #c9c9c9;border-radius:8px;
            padding:8px 14px;font-weight:600;cursor:pointer">Copy formatted email for Outlook</button>
          <span id="copy-status" style="font-size:13px;color:#555"></span>
        </div>
        <script>
          const button = document.getElementById("copy-email");
          const status = document.getElementById("copy-status");
          button.addEventListener("click", async () => {{
            const plainText = {plain_json};
            const htmlText = {html_json};
            try {{
              if (window.ClipboardItem && navigator.clipboard.write) {{
                const item = new window.ClipboardItem({{
                  "text/plain": new Blob([plainText], {{type: "text/plain"}}),
                  "text/html": new Blob([htmlText], {{type: "text/html"}}),
                }});
                await navigator.clipboard.write([item]);
              }} else {{
                await navigator.clipboard.writeText(plainText);
              }}
              status.textContent = "Copied — paste directly into a new Outlook email.";
              status.style.color = "#08783e";
            }} catch (error) {{
              status.textContent = "Browser copy was blocked; use the copy icon below.";
              status.style.color = "#b54708";
            }}
          }});
        </script>
        """,
        height=55,
    )


def uploaded_files_signature(files):
    signature = []
    for uploaded in files:
        data = uploaded.getvalue()
        signature.append((uploaded.name, len(data), hashlib.sha256(data).hexdigest()))
    return tuple(signature)


def display_generation_result(saved_result):
    if saved_result["status"] == "missing_lookup":
        missing = saved_result["missing"]
        st.error(
            f"Generation stopped because {len(missing):,} audit(s) could not be matched to all required lookup data. "
            "Check the combined account reference, or review the diagnostic CSV below."
        )
        st.dataframe(missing.head(100), use_container_width=True, hide_index=True)
        st.download_button(
            "Download missing lookup diagnostic",
            missing.to_csv(index=False).encode("utf-8-sig"),
            "Sky Missing Lookup Values.csv",
            "text/csv",
            key="download_missing_lookup",
        )
        return

    row_count = saved_result["row_count"]
    duplicate_count = saved_result["duplicate_count"]
    st.success(
        f"Generated one combined LIVE report containing {row_count:,} row(s)."
        + (f" Excluded {duplicate_count:,} audit(s) already in the LIVE history." if duplicate_count else "")
        + (
            f" Excluded {saved_result['no_account_count']:,} audit(s) with no Account ID."
            if saved_result.get("no_account_count") else ""
        )
    )
    st.download_button(
        "Download Sky LIVE report",
        saved_result["live_output"],
        saved_result["live_name"],
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_live_report",
    )
    st.subheader("Email text")
    st.caption(
        "Use the button to copy a formatted bullet list into a new Outlook email. "
        "The plain-text version below also has a copy icon."
    )
    show_outlook_copy_button(saved_result["email_text"], saved_result["email_html"])
    st.code(saved_result["email_text"], language=None)
    with st.expander("Reference-file diagnostics"):
        recognised = saved_result["recognised"]
        ignored = saved_result["ignored"]
        if recognised:
            for label, fields in recognised:
                st.write(f"✓ {label}: {', '.join(fields)}")
        else:
            st.write("No uploaded reference table was recognised.")
        for item in ignored:
            st.write(f"Not recognised: {item}")


def report_basename(records):
    dates = sorted({record["visit_date"] for record in records if record["visit_date"]})
    if not dates:
        return "Sky Report"
    parts = [d.strftime("%d.%m") for d in dates]
    return f"Sky ({', '.join(parts)})"


def row_styles_from_xml(xml_bytes, row_number):
    pattern = rb'<row\b[^>]*\br="' + str(row_number).encode() + rb'"[^>]*>(.*?)</row>'
    match = re.search(pattern, xml_bytes, flags=re.DOTALL)
    styles = {}
    if not match:
        return styles
    for cell in re.finditer(rb'<c\b([^>]*)>', match.group(1)):
        attrs = cell.group(1)
        ref_match = re.search(rb'\br="([A-Z]+)\d+"', attrs)
        style_match = re.search(rb'\bs="(\d+)"', attrs)
        if ref_match and style_match:
            styles[ref_match.group(1).decode()] = style_match.group(1).decode()
    return styles


def xml_safe_text(value):
    text = clean_text(value)
    return "".join(ch for ch in text if ch in "\t\n\r" or ord(ch) >= 32)


def number_text(value):
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (date, datetime, time)):
        value = excel_serial(value)
    if isinstance(value, float):
        return format(value, ".15g")
    return str(value)


def make_cell_xml(ref, value=None, style=None, formula=None, cached=None):
    style_attr = f' s="{style}"' if style is not None else ""
    if formula is not None:
        result = cached
        type_attr = ""
        if isinstance(result, str):
            type_attr = ' t="str"'
        elif isinstance(result, bool):
            type_attr = ' t="b"'
        formula_xml = escape(formula)
        value_xml = "" if result is None else escape(number_text(result))
        return f'<c r="{ref}"{style_attr}{type_attr}><f>{formula_xml}</f><v>{value_xml}</v></c>'
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return f'<c r="{ref}"{style_attr} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float, date, datetime, time)):
        return f'<c r="{ref}"{style_attr}><v>{escape(number_text(value))}</v></c>'
    text = escape(xml_safe_text(value))
    preserve = ' xml:space="preserve"' if text != text.strip() else ""
    return f'<c r="{ref}"{style_attr} t="inlineStr"><is><t{preserve}>{text}</t></is></c>'


def make_row_xml(row_number, values, styles, formulas=None, cached=None, max_col=None):
    formulas = formulas or {}
    cached = cached or {}
    cells = []
    limit = max_col or len(values)
    for index in range(1, limit + 1):
        col = get_column_letter(index)
        ref = f"{col}{row_number}"
        if col in formulas:
            cells.append(make_cell_xml(ref, style=styles.get(col), formula=formulas[col], cached=cached.get(col)))
        else:
            value = values[index - 1] if index - 1 < len(values) else None
            cell = make_cell_xml(ref, value=value, style=styles.get(col))
            if cell:
                cells.append(cell)
    return f'<row r="{row_number}" spans="1:{limit}">{"".join(cells)}</row>'


def total_values(record):
    return [
        record["order"], record["client"], record["audit"], record["site"], record["end_date"],
        record["responsibility"], record["name"], record["address1"], record["address2"],
        record["address3"], record["city"], record["postcode"], record["submitted"],
        record["approved"], record["item"], record["visit_date"], record["visit_time"], None,
        record["primary"], record["secondary"], record["tertiary"], record["region"],
        record["territory"], record["account_id"], record["record_id"],
        record["sky_reference_number"], record["premise_id"], "ALL GOOD", None, record["pot"],
    ] + record["questions"] + [None] * 5


def raw_values(record):
    return [
        None, record["approver"], record["order"], record["client"], record["audit"], record["site"],
        record["end_date"], record["responsibility"], record["name"], record["address1"],
        record["address2"], record["address3"], record["city"], record["postcode"], record["submitted"],
        record["approved"], record["item"], record["visit_date"], record["visit_time"], None,
        record["primary"], record["secondary"], record["tertiary"], record["region"],
        record["territory"], record["account_id"], record["record_id"],
        record["sky_reference_number"], record["premise_id"], "ALL GOOD", None, record["pot"],
    ] + record["questions"] + [None] * 4 + [postcode_prefix(record["postcode"])] + [None] * 16


def set_or_create_cell(row, col, row_number, value=None, formula=None, cached=None, style=None):
    ref = f"{col}{row_number}"
    cell = next((c for c in row.findall(Q("c")) if c.get("r") == ref), None)
    if cell is None:
        cell = etree.Element(Q("c"), r=ref)
        row.append(cell)
    existing_style = cell.get("s")
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    cell.attrib.pop("s", None)
    if style is not None:
        cell.set("s", str(style))
    elif existing_style is not None:
        cell.set("s", existing_style)
    if formula is not None:
        f = etree.SubElement(cell, Q("f"))
        f.text = formula
        if isinstance(cached, str):
            cell.set("t", "str")
        elif isinstance(cached, bool):
            cell.set("t", "b")
        v = etree.SubElement(cell, Q("v"))
        v.text = "" if cached is None else number_text(cached)
    elif value is None or value == "":
        row.remove(cell)
        sort_row_cells(row)
        return
    elif isinstance(value, bool):
        cell.set("t", "b")
        etree.SubElement(cell, Q("v")).text = "1" if value else "0"
    elif isinstance(value, (int, float, date, datetime, time)):
        etree.SubElement(cell, Q("v")).text = number_text(value)
    else:
        cell.set("t", "inlineStr")
        inline = etree.SubElement(cell, Q("is"))
        text = etree.SubElement(inline, Q("t"))
        safe = xml_safe_text(value)
        if safe != safe.strip():
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = safe
    sort_row_cells(row)


def sort_row_cells(row):
    cells = list(row.findall(Q("c")))
    if len(cells) < 2:
        return
    for cell in cells:
        row.remove(cell)
    cells.sort(
        key=lambda cell: (
            sum(
                (ord(char) - ord("A") + 1) * (26 ** power)
                for power, char in enumerate(
                    reversed(re.match(r"[A-Z]+", cell.get("r", "A")).group(0))
                )
            )
        )
    )
    for cell in cells:
        row.append(cell)


def replace_data_rows(xml_bytes, start_row, row_xml_strings, end_col):
    root = etree.fromstring(xml_bytes)
    sheet_data = root.find(Q("sheetData"))
    if sheet_data is None:
        raise ValueError("Worksheet has no sheetData element")
    for row in list(sheet_data):
        if int(row.get("r", "0")) >= start_row:
            sheet_data.remove(row)
    for row_xml in row_xml_strings:
        sheet_data.append(etree.fromstring(row_xml.encode("utf-8")))
    last_row = start_row + len(row_xml_strings) - 1
    dimension = root.find(Q("dimension"))
    if dimension is not None:
        dimension.set("ref", f"A1:{end_col}{max(last_row, start_row - 1)}")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def update_raw_xml(xml_bytes, records):
    styles = row_styles_from_xml(xml_bytes, 3)
    header_styles = row_styles_from_xml(xml_bytes, 2)
    rows = []
    for offset, record in enumerate(records):
        row_number = 3 + offset
        values = raw_values(record)
        formulas = {"BY": f"LEFT(N{row_number},2)"}
        cached = {"BY": postcode_prefix(record["postcode"])}
        rows.append(make_row_xml(row_number, values, styles, formulas, cached, max_col=93))
    updated = replace_data_rows(xml_bytes, 3, rows, "CO")
    root = etree.fromstring(updated)
    sheet_data = root.find(Q("sheetData"))
    row1 = next((r for r in sheet_data if r.get("r") == "1"), None)
    row2 = next((r for r in sheet_data if r.get("r") == "2"), None)
    if row1 is not None:
        set_or_create_cell(row1, "C", 1, formula=f"COUNTA(C3:C{len(records)+2})", cached=len(records))
    if row2 is not None:
        # Repair three displaced/missing headers in the supplied working template.
        set_or_create_cell(row2, "AP", 2, value=QUESTION_COLUMNS[9], style=header_styles.get("AP") or header_styles.get("AO"))
        set_or_create_cell(row2, "AT", 2, value=QUESTION_COLUMNS[13], style=header_styles.get("AT") or header_styles.get("AS"))
        set_or_create_cell(row2, "BT", 2, value=QUESTION_COLUMNS[39], style=header_styles.get("BT") or header_styles.get("BS"))
        existing_bu = next((c for c in row2.findall(Q("c")) if c.get("r") == "BU2"), None)
        if existing_bu is not None:
            row2.remove(existing_bu)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def update_macros_xml(xml_bytes, record_count):
    root = etree.fromstring(xml_bytes)
    sheet_data = root.find(Q("sheetData"))
    row3 = next((row for row in sheet_data if row.get("r") == "3"), None)
    if row3 is not None:
        set_or_create_cell(row3, "A", 3, formula=f"'{RAW_SHEET}'!C1", cached=record_count)
        set_or_create_cell(row3, "B", 3, formula="SUM(Summary!B8,Summary!D8)", cached=record_count)
        set_or_create_cell(row3, "C", 3, formula=f"COUNTA(Summary!A12:A{record_count + 11})", cached=record_count)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def excel_text(value):
    return '"' + str(value).replace('"', '""') + '"'


def order_match_formula(cell, orders):
    tests = [f"{cell}={excel_text(order)}" for order in orders] or ["FALSE"]
    return tests[0] if len(tests) == 1 else f"OR({','.join(tests)})"


def summary_formulas(raw_row, summary_row, uk_orders):
    raw = f"'{RAW_SHEET}'"
    uk_test = order_match_formula(f"{raw}!C{raw_row}", uk_orders)
    formulas = {
        "A": f'IF({raw}!AQ{raw_row}="","-",{raw}!AQ{raw_row})',
        "B": f'IF({raw}!AR{raw_row}="","-",{raw}!AR{raw_row})',
        "C": f'IF({raw}!AS{raw_row}="","-",{raw}!AS{raw_row})',
        "D": f'IF({uk_test},IFERROR(INDEX(Postcodes!$C$2:$C$196,MATCH({raw}!BY{raw_row},Postcodes!$A$2:$A$196,0)),""),IF({raw}!BY{raw_row}="BT","Northern Ireland","ROI"))',
        "E": f'IFERROR(INDEX(Comcast!$B$2:$B$4019,MATCH(R{summary_row},Comcast!$A$2:$A$4019,0)),"")',
        "F": f"{raw}!AF{raw_row}", "G": f"{raw}!X{raw_row}", "H": f"{raw}!Y{raw_row}",
        "I": f"{raw}!Z{raw_row}", "J": f'IF({raw}!AA{raw_row}<>"",{raw}!AA{raw_row},"")',
        "K": f'IF({raw}!AB{raw_row}<>"",{raw}!AB{raw_row},"")',
        "L": f'IF({raw}!AC{raw_row}<>"",{raw}!AC{raw_row},"")',
        "M": f"PROPER({raw}!I{raw_row})", "N": f'IF({raw}!I{raw_row}="","",{raw}!J{raw_row})',
        "O": f"T({raw}!K{raw_row})", "P": f"{raw}!M{raw_row}", "Q": f"{raw}!N{raw_row}",
        "R": f"{raw}!R{raw_row}", "S": f'TEXT({raw}!S{raw_row},"HH:MM")',
        "T": f"{raw}!U{raw_row}", "U": f"{raw}!V{raw_row}", "V": f"{raw}!W{raw_row}",
    }
    raw_question_cols = [get_column_letter(i) for i in range(33, 73)]
    summary_question_cols = [get_column_letter(i) for i in list(range(23, 33)) + list(range(33, 60))]
    selected_raw_cols = raw_question_cols[0:10] + raw_question_cols[13:40]
    for summary_col, raw_col in zip(summary_question_cols, selected_raw_cols):
        formulas[summary_col] = f'IF({raw}!{raw_col}{raw_row}="","-",{raw}!{raw_col}{raw_row})'
    return formulas


def update_summary_xml(xml_bytes, records, uk_orders, ireland_orders, support, formulas_live):
    styles = row_styles_from_xml(xml_bytes, 12)
    row_xmls = []
    for offset, record in enumerate(records):
        summary_row = 12 + offset
        raw_row = 3 + offset
        values = summary_values(record, uk_orders, ireland_orders, support)
        formulas = summary_formulas(raw_row, summary_row, uk_orders) if formulas_live else {}
        cached = {get_column_letter(i + 1): value for i, value in enumerate(values)}
        row_xmls.append(make_row_xml(summary_row, values, styles, formulas, cached, max_col=59))
    updated = replace_data_rows(xml_bytes, 12, row_xmls, "BK")
    root = etree.fromstring(updated)
    sheet_data = root.find(Q("sheetData"))
    uk_stats = summary_stats(records, uk_orders)
    ie_stats = summary_stats(records, ireland_orders)
    stats_by_col = {"B": uk_stats, "D": ie_stats}
    for col, stats in stats_by_col.items():
        for row_number, key in ((5, "positive"), (6, "negative"), (7, "not_accessed"), (8, "total")):
            row = next(r for r in sheet_data if r.get("r") == str(row_number))
            value = stats[key]
            if formulas_live:
                if row_number == 8:
                    formula = f"SUM({col}5:{col}7)"
                else:
                    result_text = {5: "Positive", 6: "Negative", 7: "Not Accessed"}[row_number]
                    orders = uk_orders if col == "B" else ireland_orders
                    last = len(records) + 2
                    terms = [
                        f'COUNTIFS(\'{RAW_SHEET}\'!$U$3:$U${last},"{result_text}",'
                        f'\'{RAW_SHEET}\'!$C$3:$C${last},{excel_text(order)})'
                        for order in orders
                    ]
                    formula = "+".join(terms) if terms else "0"
                set_or_create_cell(row, col, row_number, formula=formula, cached=value)
            else:
                set_or_create_cell(row, col, row_number, value=value)
        pct_col = "C" if col == "B" else "E"
        for row_number, key in ((5, "positive"), (6, "negative"), (7, "not_accessed")):
            row = next(r for r in sheet_data if r.get("r") == str(row_number))
            pct = stats[key] / stats["total"] if stats["total"] else ""
            if formulas_live:
                formula = f'IFERROR({col}{row_number}/${col}$8,"")'
                set_or_create_cell(row, pct_col, row_number, formula=formula, cached=pct)
            else:
                set_or_create_cell(row, pct_col, row_number, value=pct)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def find_separator_row_template(xml_bytes):
    candidates = re.finditer(rb'<row\b[^>]*>.*?</row>', xml_bytes, flags=re.DOTALL)
    result = None
    for match in candidates:
        row_xml = match.group(0)
        if (
            b'customFormat="1"' in row_xml
            and b"<v>" not in row_xml
            and b"<is>" not in row_xml
            and b"<f" not in row_xml
        ):
            result = row_xml
    if result is None:
        raise ValueError("Could not locate the yellow separator-row style in the historical data sheet.")
    return result


def renumber_row_xml(row_xml, row_number):
    def replace_ref(match):
        column = match.group(1) or b""
        return b'r="' + column + str(row_number).encode() + b'"'
    return re.sub(rb'r="([A-Z]+)?\d+"', replace_ref, row_xml)


def update_total_xml(xml_bytes, records, first_row):
    if not records:
        return xml_bytes
    styles = row_styles_from_xml(xml_bytes, 3)
    separator_template = find_separator_row_template(xml_bytes)
    separator_rows = [
        renumber_row_xml(separator_template, first_row + offset)
        for offset in range(3)
    ]
    data_first_row = first_row + 3
    appended = []
    for offset, record in enumerate(records):
        appended.append(make_row_xml(data_first_row + offset, total_values(record), styles, max_col=75))
    marker = b"</sheetData>"
    position = xml_bytes.find(marker)
    if position < 0:
        raise ValueError("Could not locate sheetData in the historical data sheet.")
    insertion = b"".join(separator_rows) + "".join(appended).encode("utf-8")
    updated = xml_bytes[:position] + insertion + xml_bytes[position:]
    new_last = data_first_row + len(records) - 1
    updated = re.sub(
        rb'(<dimension\b[^>]*\bref=")[^"]+("[^>]*/?>)',
        lambda m: m.group(1) + f"A1:BW{new_last}".encode() + m.group(2),
        updated,
        count=1,
    )
    return updated


def clean_workbook_xml(xml_bytes, active_tab, record_count):
    root = etree.fromstring(xml_bytes)
    external_refs = root.find(Q("externalReferences"))
    if external_refs is not None:
        root.remove(external_refs)
    calc_pr = root.find(Q("calcPr"))
    if calc_pr is None:
        calc_pr = etree.SubElement(root, Q("calcPr"))
    calc_pr.set("calcMode", "auto")
    calc_pr.set("fullCalcOnLoad", "1")
    calc_pr.set("forceFullCalc", "1")
    book_views = root.find(Q("bookViews"))
    if book_views is not None and len(book_views):
        book_views[0].set("activeTab", str(active_tab))
    defined_names = root.find(Q("definedNames"))
    if defined_names is not None:
        for defined_name in list(defined_names):
            formula = defined_name.text or ""
            if "[" in formula or "#REF!" in formula:
                defined_names.remove(defined_name)
                continue
            if defined_name.get("name") == "_xlnm._FilterDatabase":
                if formula.startswith(f"'{RAW_SHEET}'!"):
                    defined_name.text = f"'{RAW_SHEET}'!$A$2:$CO${record_count + 2}"
                elif formula.startswith(f"{SUMMARY_SHEET}!"):
                    defined_name.text = f"{SUMMARY_SHEET}!$A$11:$AY${record_count + 11}"
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def clean_workbook_rels(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for rel in list(root):
        rel_type = rel.get("Type", "")
        if rel_type.endswith("/externalLink") or rel_type.endswith("/calcChain"):
            root.remove(rel)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def clean_content_types(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for child in list(root):
        part = child.get("PartName", "")
        if part == "/xl/calcChain.xml" or part.startswith("/xl/externalLinks/"):
            root.remove(child)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def remove_external_formulas(xml_bytes):
    return re.sub(rb'<f(?:\s[^>]*)?>[^<]*\[[^<]*</f>', b"", xml_bytes)


def rebuild_package(template_bytes, replacements, active_tab, record_count):
    source = io.BytesIO(template_bytes)
    output = io.BytesIO()
    with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
        for info in zin.infolist():
            name = info.filename
            if name == "xl/calcChain.xml" or name.startswith("xl/externalLinks/"):
                continue
            data = zin.read(name)
            if name in replacements:
                data = replacements[name]
            elif name == "xl/workbook.xml":
                data = clean_workbook_xml(data, active_tab, record_count)
            elif name == "xl/_rels/workbook.xml.rels":
                data = clean_workbook_rels(data)
            elif name == "[Content_Types].xml":
                data = clean_content_types(data)
            elif name.startswith("xl/worksheets/") and name.endswith(".xml"):
                data = remove_external_formulas(data)
            zout.writestr(info, data)
    return output.getvalue()


def generate_report(export_df, live_template, reference_files, uk_orders, ireland_orders):
    live_paths = verify_template(
        live_template,
        [MACROS_SHEET, RAW_SHEET, TOTAL_SHEET, SUMMARY_SHEET, COMCAST_SHEET, POSTCODES_SHEET],
        "Previous LIVE report",
    )
    support = read_live_support(live_template)
    references, recognised, ignored = read_reference_files(reference_files)
    if not references["account"]:
        raise ValueError(
            "The combined Sky account reference file was not recognised. Upload the latest "
            "workbook containing Account ID, NewRegion, Territory and Pot ID columns."
        )
    records, duplicate_count, missing = build_records(export_df, support, references)
    if not records:
        raise ValueError("Every audit in the export is already present in the previous LIVE report.")
    record_orders = {str(record["order"]) for record in records}
    assigned = set(uk_orders) | set(ireland_orders)
    unassigned = sorted(record_orders - assigned)
    if unassigned:
        raise ValueError(f"The following order ID(s) have not been assigned to a market: {', '.join(map(str, unassigned))}")
    if not missing.empty:
        return None, records, duplicate_count, missing, recognised, ignored

    with zipfile.ZipFile(io.BytesIO(live_template), "r") as zf:
        total_path, _ = live_paths[TOTAL_SHEET]
        raw_path, raw_index = live_paths[RAW_SHEET]
        summary_path, _ = live_paths[SUMMARY_SHEET]
        macros_path, _ = live_paths[MACROS_SHEET]
        total_xml = update_total_xml(zf.read(total_path), records, support["total_max_row"] + 1)
        raw_xml = update_raw_xml(zf.read(raw_path), records)
        summary_xml = update_summary_xml(zf.read(summary_path), records, uk_orders, ireland_orders, support, True)
        macros_xml = update_macros_xml(zf.read(macros_path), len(records))
    live_output = rebuild_package(
        live_template,
        {total_path: total_xml, raw_path: raw_xml, summary_path: summary_xml, macros_path: macros_xml},
        raw_index,
        len(records),
    )

    return live_output, records, duplicate_count, missing, recognised, ignored


st.title("Sky Report Generator")
st.write(
    "Generate one combined Sky LIVE report from an approved audit export. "
    "The report can contain England, Scotland, Wales, Northern Ireland and Republic of Ireland visits together."
)

left, right = st.columns(2)
with left:
    export_file = st.file_uploader(
        "1. Approved Sky audit export",
        type=["csv"],
        help="Old and new export formats are both accepted. City is taken from the export's site_city column.",
    )
    live_file = st.file_uploader("2. Most recent Sky LIVE report", type=["xlsx"])
with right:
    reference_file = st.file_uploader(
        "3. Latest Serve Legal UK/ROI combined account reference",
        type=["xlsx", "xlsm"],
        help=(
            "Upload the latest combined workbook with Account ID, OspreyId, PremiseId, "
            "NewRegion, Territory and Pot ID columns."
        ),
    )

export_df = None
no_account = pd.DataFrame()
uk_orders, ireland_orders = [], []
order_markets = {}
if export_file is not None:
    try:
        export_df = validate_export(read_csv_bytes(export_file.getvalue()))
        export_df, no_account = split_missing_account_ids(export_df)
        if export_df.empty:
            raise ValueError("None of the approved Sky audits in the export have an Account ID.")
        order_markets = detect_order_markets(export_df)
        order_count = export_df["order_internal_id"].nunique()
        st.success(
            f"Found {len(export_df):,} approved Sky audits across "
            f"{export_df['date_of_visit_local'].nunique()} visit date(s) and {order_count} order ID(s). "
            "All rows will be included in one LIVE report."
        )
        if not no_account.empty:
            st.warning(
                f"Excluded {len(no_account):,} audit(s) because the site has no Account ID "
                "(blank site_code), so Region, Territory and Pot can't be looked up."
            )
            st.dataframe(no_account, use_container_width=True, hide_index=True)
    except Exception as exc:
        st.error(str(exc))
        export_df = None
        order_markets = {}

if order_markets:
    counts = export_df.groupby("order_internal_id").size()
    undetected = [order for order, market in order_markets.items() if market is None]
    with st.expander("Order markets", expanded=bool(undetected) or len(order_markets) > 2):
        st.caption(
            "Each order is assigned to a market from its site postcodes. "
            "Change any that are wrong before generating."
        )
        for order, market in order_markets.items():
            options = MARKETS if market else ["— choose —"] + MARKETS
            choice = st.selectbox(
                f"{order} ({counts.get(order, 0):,} audit(s))",
                options,
                index=options.index(market) if market else 0,
                key=f"market_{order}",
            )
            order_markets[order] = choice if choice in MARKETS else None
    uk_orders, ireland_orders = split_markets(order_markets)
    undetected = [order for order, market in order_markets.items() if market is None]
    if undetected:
        st.warning(
            "Choose a market for: " + ", ".join(map(str, undetected))
            + " (the postcodes didn't make it clear)."
        )

markets_ready = bool(order_markets) and all(order_markets.values())
ready = all([export_file, live_file, reference_file]) and markets_ready
result_key = "sky_report_generation"
current_signature = (
    uploaded_files_signature([export_file, live_file, reference_file]),
    tuple(uk_orders),
    tuple(ireland_orders),
) if ready else None
saved_result = st.session_state.get(result_key)
if saved_result is not None and saved_result.get("input_signature") != current_signature:
    del st.session_state[result_key]
    saved_result = None

if st.button("Generate Sky LIVE report", type="primary", disabled=not ready):
    if export_df is None:
        st.error("Please correct the audit export first.")
    else:
        try:
            with st.spinner("Building and validating the combined Sky LIVE report…"):
                result = generate_report(
                    export_df,
                    live_file.getvalue(),
                    [reference_file],
                    uk_orders,
                    ireland_orders,
                )
            live_output, records, duplicate_count, missing, recognised, ignored = result
            if live_output is None:
                st.session_state[result_key] = {
                    "status": "missing_lookup",
                    "input_signature": current_signature,
                    "missing": missing,
                }
            else:
                live_name = f"{report_basename(records)} LIVE.xlsx"
                email_text, email_html = build_email_content(records)
                st.session_state[result_key] = {
                    "status": "success",
                    "input_signature": current_signature,
                    "live_output": live_output,
                    "live_name": live_name,
                    "row_count": len(records),
                    "duplicate_count": duplicate_count,
                    "no_account_count": len(no_account),
                    "email_text": email_text,
                    "email_html": email_html,
                    "recognised": recognised,
                    "ignored": ignored,
                }
            saved_result = st.session_state[result_key]
        except Exception as exc:
            st.session_state.pop(result_key, None)
            saved_result = None
            st.exception(exc)

if saved_result is not None:
    display_generation_result(saved_result)
