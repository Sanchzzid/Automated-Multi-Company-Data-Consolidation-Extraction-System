# requirements.txt: openpyxl>=3.1, pandas, streamlit>=1.32
# Python 3.10+. Only openpyxl is required for the terminal interface.
# Reading order: start at the entry point near the bottom. Both interfaces call build_master_workbook.
from collections import Counter, defaultdict
from contextlib import ExitStack, closing
from copy import copy
from datetime import date, datetime
from decimal import Decimal
from itertools import groupby, zip_longest
import math
import os
from pathlib import Path
import pickle
import re
import sqlite3
from tempfile import TemporaryDirectory

# openpyxl reads source cells and writes the master workbook one row at a time.
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# List any additional output columns by worksheet name. An empty dictionary uses the standard layout.
EXTRA_COLUMNS = {}  # e.g. {"Income_Statement_and_Earnings": ["auditor_name"]}
# For unusual headers on scaled sheets, classify them here using their exact names.
MONEY_COLUMNS = set()
UNSCALED_COLUMNS = set()
# These three columns link a merged row back to its workbook, company and year.
SOURCE = ["source_file_name", "source_company_code", "source_year"]
REPORTS = ["Merge_Log", "Company_Summary", "Validation_Report"]
# Count the header and optional scale row against Excel's worksheet limit.
LIMIT = 1_048_576
FLAG = "DUPLICATE - CONFLICT - CHECK"
# Recognize numeric text, four-digit years and common financial field names.
NUM = re.compile(r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?")
YEAR = re.compile(r"(?<!\d)((?:19|20|21)\d{2})(?!\d)")
MONEY = re.compile(
    r"value|amount|revenue|profit|loss|income|asset|liabilit|equity|debt|cash|expense|cost|"
    r"capital|premium|dividend|turnover|expenditure|balance|investment|earnings|tax|deposit|loan|sales|reserve"
)
OTHER = re.compile(
    r"percent|ratio|margin|rate|per_share|count|number|headcount|employees|quantity|"
    r"intensity|score|rank|duration|volume|tonnes|kwh|int\b"
)
TEXT = re.compile(
    r"(^|_)(id|code|phone|postal|account_number|reference|isin|identifier|page|name|notes|"
    r"description|address|location|text|status|title|label|line_item|reporting_period)($|_)"
)
SCALE_NOTE_RE = re.compile(
    r"^(?:source\s+scale(?:\s+found)?|scale(?:\s+info)?(?:\s+row)?\s*[:=]?|amounts?\s+in\b)",
    re.I,
)
# Accept alternative field labels while retaining the original headers for output.
ALIASES = {
    "company_name": ("company_name", "legal_name"),
    "company_code": ("company_code",),
    "fiscal_year": ("fiscal_year", "financial_year", "fy"),
    "reporting_period": ("reporting_period",),
    "line_item": ("line_item", "line_item_name"),
}


def clean(v):
    """Normalize bullet characters without stripping source descriptions."""
    return v.replace("•", "-") if isinstance(v, str) else v


def norm(v):
    """Make a comparison key for headers and labels."""
    return re.sub(r"[^\w]+", "_", str(v).strip().casefold()).strip("_")


def get(row, field):
    """Read the first populated supported alias."""
    return next(
        (row[k] for k in ALIASES.get(field, (field,)) if row.get(k) not in (None, "")),
        None,
    )


def is_scale_or_note_row(r):
    """Return True if a record is a scale/metadata annotation row rather than a data record."""
    for field in ("company_name", "legal_name", "line_item", "line_item_name", "scale"):
        val = r.get(field)
        if isinstance(val, str) and SCALE_NOTE_RE.match(val.strip()):
            return True
    return False


def apply_negative_sign_rule(value):
    """Parse signed numeric strings, including accounting parentheses."""
    if not isinstance(value, str):
        return value
    s = value.strip()
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1].strip()
    if not NUM.fullmatch(s):
        return value
    n = Decimal(s.replace(",", ""))
    return -abs(n) if neg else n


def factor(scale):
    """Recognize scale declarations (including currency symbols and basis notes like (COMPANY))."""
    s = str(scale or "units").casefold().replace("’", "'")
    s = re.sub(r"\([^)]*\)", " ", s)
    s = re.sub(r"[₦$£€¥]", " ", s).strip()
    s = re.sub(r"^(?:scale(?: info)?|amounts? in)\s*[:=]?\s*", "", s)
    s = re.sub(r"^(ngn|naira|usd|us|gbp|eur|zar|kes|ghs|n)(?=\W|\d|$)", "", s).strip(" :().'")
    choices = {
        1: ("", "units", "unit", "actual", "actual units", "1"),
        1000: ("000", "000s", "thousand", "thousands", "1,000", "1000"),
        10**6: ("million", "millions", "mn", "m", "1,000,000", "1000000"),
        10**9: ("billion", "billions", "bn", "b", "1,000,000,000", "1000000000"),
    }
    for n, labels in choices.items():
        if s in labels:
            return n
    raise ValueError(f"Unrecognized scale {scale!r}")


def apply_conversion(value, scale):
    """Convert numeric amounts to actual units without changing nulls or text."""
    n = apply_negative_sign_rule(value)
    if isinstance(n, (int, float, Decimal)) and not isinstance(n, bool):
        d = Decimal(str(n)) * factor(scale)
        return int(d) if d.is_finite() and d == d.to_integral_value() else d
    return n


def get_input_files(folder):
    """Discover workbooks recursively, excluding Excel locks and generated masters."""
    return sorted(
        p
        for p in Path(folder).rglob("*")
        if p.is_file()
        and p.suffix.lower() == ".xlsx"
        and not p.name.startswith("~$")
        and not p.name.casefold().startswith("master-all-companies-all-years-")
    )


def cell_value(cell, cached, key, uncached_log=None, sheet_title=""):
    """Read cached formula results, falling back to raw formula text if uncached."""
    if cell.data_type == "f":
        if cached is not None and cached.value is not None:
            v = cached.value
        else:
            v = cell.value
            if uncached_log is not None:
                uncached_log.append((sheet_title, cell.coordinate, str(cell.value or "")))
    else:
        v = cell.value

    if (
        v is not None
        and TEXT.search(key)
        and isinstance(v, (int, float))
        and not isinstance(v, bool)
    ):
        fmt = cell.number_format or ""
        return str(int(v)).zfill(len(fmt)) if re.fullmatch("0+", fmt) else str(v)
    return clean(v)


def table(path, sheet=None, uncached_log=None, strict_headers=False):
    """Yield header mapping, optional scale row, then sparse records from two streams."""
    with ExitStack() as stack:
        books = [load_workbook(path, read_only=True, data_only=d) for d in (False, True)]
        for b in books:
            stack.callback(b.close)
        title = sheet or books[0].sheetnames[0]
        a, b = [book[title] for book in books]
        for ws in (a, b):
            ws.reset_dimensions()
        raw, cache = a.iter_rows(), b.iter_rows()
        head = next(raw, ())
        next(cache, None)
        labels = [str(clean(c.value)).strip() if c.value is not None else "" for c in head]
        keys = [norm(h) for h in labels]
        col_map = {k: h for k, h in zip(keys, labels) if k}
        if not col_map:
            yield {}
            yield {}
            return
        if len(set(col_map)) != sum(bool(k) for k in keys):
            if strict_headers:
                raise ValueError(f"{path.name}/{title}: duplicate headers")
            yield {}
            yield {}
            return
        yield col_map
        first = True
        for rr, cc in zip(raw, cache):
            row, formats = {}, {}
            for key, cell, cached in zip_longest(keys, rr, cc):
                if cell is None or cell.value is None:
                    continue
                if not key:
                    if strict_headers:
                        raise ValueError(
                            f"{path.name}/{title}/{cell.coordinate}: missing column header"
                        )
                    continue
                row[key] = cell_value(
                    cell, cached, key, uncached_log=uncached_log, sheet_title=title
                )
                if "%" in (cell.number_format or "") or cell.is_date:
                    formats[key] = cell.number_format
            if first:
                first = False
                scale_row = {}
                if row and all(isinstance(v, str) for v in row.values()):
                    try:
                        for k, v in row.items():
                            if norm(v) not in ("scale", "scale_info", "scale_info_row"):
                                factor(v)
                                scale_row[k] = v
                    except ValueError:
                        if any(
                            norm(v) in ("scale", "scale_info", "scale_info_row")
                            or str(v).lower().startswith("scale:")
                            for v in row.values()
                        ):
                            raise
                        scale_row = {}
                yield scale_row
                if scale_row:
                    continue
            if row:
                row[None] = formats
                yield row
        if first:
            yield {}


def year(v):
    """Return a year only when the source contains one distinct four-digit year."""
    years = set(YEAR.findall(str(v)))
    return int(years.pop()) if len(years) == 1 else None


def _filename_company_and_years(stem):
    """Extract fallback display name and years from a workbook filename."""
    prefix = re.split(
        r"(?i)[ _-]+(?:FY[ _-]*)?(?:19|20|21)\d{2}(?=$|[^0-9])", stem, maxsplit=1
    )[0]
    fallback_name = re.sub(r"[_]+", " ", prefix).strip() or stem
    fy_years = {int(y) for y in YEAR.findall(stem)}
    return fallback_name, fy_years


def identify_company_and_year(path, label=None):
    """Inspect workbook sheets and collect one or many companies, periods, and years as-is."""
    with load_book(path) as book:
        sheets = book.sheetnames

    profile = next(
        (s for s in sheets if s.casefold() in ("company_profiles", "company_profile")),
        None,
    )
    first_sheet = profile or sheets[0]
    stream = table(path, first_sheet)
    headers = next(stream)
    next(stream)  # skip scale map
    has_static_id_col = "static_company_id" in headers

    stem = Path(label or path).stem
    fallback_name, filename_years = _filename_company_and_years(stem)

    names, codes, periods, years = set(), set(), set(), set()
    static_id_to_name = {}
    static_id_to_code = {}
    code_to_name = {}
    companies = {}

    for r in stream:
        if is_scale_or_note_row(r):
            continue
        sid_raw = r.get("static_company_id")
        sid = str(sid_raw).strip() if sid_raw not in (None, "", "N/A") else None
        cname_raw = get(r, "company_name")
        cname = str(cname_raw).strip() if cname_raw is not None else None
        ccode_raw = get(r, "company_code")
        ccode = str(ccode_raw).strip() if ccode_raw is not None else None
        period_raw = get(r, "reporting_period")

        if cname:
            names.add(cname)
        if ccode:
            codes.add(ccode)
        if period_raw is not None:
            periods.add(str(period_raw).strip())

        y = year(get(r, "fiscal_year")) or year(period_raw)
        if y:
            years.add(y)

        if sid:
            if cname:
                static_id_to_name.setdefault(sid, cname)
            if ccode:
                static_id_to_code.setdefault(sid, ccode)
            key = ("static_id", sid)
            companies.setdefault(
                key,
                {
                    "name": static_id_to_name.get(sid) or cname or fallback_name,
                    "code": static_id_to_code.get(sid) or ccode,
                    "static_id": sid,
                },
            )
        elif ccode:
            if cname:
                code_to_name.setdefault(ccode, cname)
            key = ("code", ccode)
            companies.setdefault(
                key,
                {
                    "name": code_to_name.get(ccode) or cname or fallback_name,
                    "code": ccode,
                    "static_id": None,
                },
            )
        elif cname:
            key = ("name", cname.casefold())
            companies.setdefault(
                key,
                {
                    "name": cname,
                    "code": None,
                    "static_id": None,
                },
            )

    if not companies:
        if not names:
            names.add(fallback_name)
        default_name = next(iter(names))
        default_code = next(iter(codes), None)
        default_key = (
            ("code", default_code) if default_code else ("name", default_name.casefold())
        )
        companies[default_key] = {
            "name": default_name,
            "code": default_code,
            "static_id": None,
        }

    if not years and filename_years:
        years.update(filename_years)
    if not years:
        for s in sheets:
            if s == first_sheet:
                continue
            sub_stream = table(path, s)
            next(sub_stream)
            next(sub_stream)
            for r in sub_stream:
                if is_scale_or_note_row(r):
                    continue
                y = year(get(r, "fiscal_year")) or year(get(r, "reporting_period"))
                if y:
                    years.add(y)

    if len(companies) == 1:
        only_key, only_info = next(iter(companies.items()))
        file_name = only_info["name"]
        file_code = only_info["code"]
        file_static_id = only_info["static_id"]
        file_key = only_key
    else:
        ordered_names = sorted({info["name"] for info in companies.values()})
        file_name = (
            ordered_names[0]
            if len(ordered_names) == 1
            else f"{fallback_name} ({len(companies)} entities)"
        )
        ordered_codes = sorted({info["code"] for info in companies.values() if info["code"]})
        file_code = ordered_codes[0] if len(ordered_codes) == 1 else None
        file_static_id = None
        file_key = ("multi", str(path))

    return dict(
        path=path,
        name=file_name,
        code=file_code,
        static_id=file_static_id,
        profile=profile or has_static_id_col,
        key=file_key,
        companies=companies,
        static_id_to_name=static_id_to_name,
        static_id_to_code=static_id_to_code,
        code_to_name=code_to_name,
        missing_years=Counter(),
        sheets=sheets,
        years=years,
        base_years=years.copy(),
        periods=periods,
        found=0,
        kept=0,
        duplicates=0,
        conflicts=0,
    )


def load_book(path):
    """Close a read-only workbook after inspecting its catalogue."""
    return closing(load_workbook(path, read_only=True))


def build_master_sheet_list(files):
    """Keep only common sheet names across files (all sheets if single file), skipping reserved report tabs."""
    reserved_report_names = {x.casefold() for x in REPORTS}
    filtered_sheets_per_file = [
        {s.casefold() for s in f["sheets"] if s.casefold() not in reserved_report_names}
        for f in files
    ]

    if len(files) <= 1:
        titles = {}
        for f in files:
            for s in f["sheets"]:
                if s.casefold() not in reserved_report_names:
                    titles.setdefault(s.casefold(), s)
        return list(titles.values())

    sheet_file_counts = Counter()
    for sset in filtered_sheets_per_file:
        for s in sset:
            sheet_file_counts[s] += 1

    common_keys = {k for k, cnt in sheet_file_counts.items() if cnt >= 2}
    titles = {}
    for f in files:
        for s in f["sheets"]:
            k = s.casefold()
            if k in common_keys:
                titles.setdefault(k, s)
    return list(titles.values())


def period_sort(v):
    """Sort Excel dates, ISO periods, years and common quarter labels chronologically."""
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    s = str(v or "").strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d %B %Y", "%B %Y", "%b %Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    y = year(s)
    q = re.search(r"q([1-4])", s, re.I)
    if y and q:
        return f"{y}-{int(q[1])*3:02d}"
    if y and re.fullmatch(r"(?:FY\s*)?\d{4}", s, re.I):
        return str(y)
    return s.casefold()


def resolve_row_company(r, f, masters):
    """Resolve the company identity for a single row (supports multi-company workbooks)."""
    sid_raw = r.get("static_company_id")
    sid = str(sid_raw).strip() if sid_raw not in (None, "", "N/A") else None
    code_raw = get(r, "company_code")
    code = str(code_raw).strip() if code_raw is not None else None
    name_raw = get(r, "company_name")
    name = str(name_raw).strip() if name_raw is not None else None

    if sid:
        key = ("static_id", sid)
        resolved_code = code or f["static_id_to_code"].get(sid) or f["code"]
        fallback_name = (
            name
            or f["static_id_to_name"].get(sid)
            or (f["companies"][key]["name"] if key in f["companies"] else f["name"])
        )
    elif code:
        key = ("code", code)
        resolved_code = code
        fallback_name = (
            name
            or f["code_to_name"].get(code)
            or (f["companies"][key]["name"] if key in f["companies"] else f["name"])
        )
    elif name:
        key = ("name", name.casefold())
        resolved_code = f["code"]
        fallback_name = name
    elif len(f["companies"]) == 1:
        key, info = next(iter(f["companies"].items()))
        resolved_code = info["code"]
        fallback_name = info["name"]
    else:
        key = f["key"]
        resolved_code = f["code"]
        fallback_name = f["name"]

    master_name = masters.setdefault(key, fallback_name)
    return key, master_name, resolved_code


def normalized_row(r, scales, f, masters):
    """Normalize one record, preserving each row's own company identity when multi-company."""
    row_key, master, row_code = resolve_row_company(r, f, masters)

    p = get(r, "reporting_period")
    y = year(get(r, "fiscal_year")) or year(p)
    if y is None and len(f["base_years"]) == 1:
        y = next(iter(f["base_years"]))
    if y is None and f["profile"]:
        evidence = " ".join(
            str(r.get(k) or "")
            for k in ("source_code", "source_location", "source_page_or_section")
        )
        cited = set(re.findall(r"(?i)\bFY[ _-]*((?:19|20|21)\d{2})\b", evidence))
        if len(cited) == 1 and int(next(iter(cited))) in f["base_years"]:
            y = int(next(iter(cited)))
    if y is not None:
        f["years"].add(y)

    if p is None:
        only = next(iter(f["periods"])) if len(f["periods"]) == 1 else None
        p = only if only and year(only) in (None, y) else y

    single = next(iter(scales.values())) if len(scales) == 1 else None
    row_scale = r.get("scale") or r.get("reporting_scale") or r.get("unit_scale")
    applied, measures = {}, {}
    for k, v in list(r.items()):
        if (
            k is None
            or TEXT.search(k)
            or k in SOURCE
            or k in ("scale", "reporting_scale", "unit_scale")
        ):
            continue
        n = apply_negative_sign_rule(v)
        if not isinstance(n, (int, float, Decimal)) or isinstance(n, bool):
            continue
        scale = row_scale or scales.get(k) or single or "units"
        explicit_money = k in MONEY_COLUMNS or bool(MONEY.search(k))
        independent = (
            k in UNSCALED_COLUMNS
            or bool(OTHER.search(k))
            or ("date" in k and not explicit_money)
            or ("year" in k and not explicit_money)
            or "%" in r.get(None, {}).get(k, "")
        )
        if k in ("value", "amount", "reported_value"):
            descriptor = norm(f"{get(r, 'line_item') or ''} {r.get('unit') or ''}")
            independent = (
                independent
                or bool(OTHER.search(descriptor))
                or "%" in str(r.get("unit", ""))
            )
        monetary = explicit_money or k in scales or bool(year(k))
        if factor(scale) != 1 and not independent and not monetary:
            raise ValueError(
                f"{f['path']}: classify scaled numeric column {k!r} in MONEY_COLUMNS or UNSCALED_COLUMNS"
            )
        use = scale if monetary and not independent else "units"
        r[k] = apply_conversion(n, use)
        if not (independent and ("year" in k or "date" in k)):
            measures[k] = r[k]
            applied[k] = factor(use)

    factors = set(applied.values())
    r["conversion_applied"] = (
        f"x {next(iter(factors)):,}"
        if len(factors) == 1
        else ", ".join(f"{k} x {v:,}" for k, v in applied.items()) or None
    )
    for k in ("scale", "reporting_scale", "unit_scale"):
        if k in r and applied:
            r[k] = "actual units"

    if "company_name" in r and r["company_name"] not in (None, ""):
        r["company_name"] = master
    if "legal_name" in r and r["legal_name"] not in (None, ""):
        r["legal_name"] = master

    r.update(source_file_name=f["label"], source_company_code=row_code, source_year=y)
    if "company_code" in r and r["company_code"] not in (None, ""):
        r["company_code"] = row_code

    item = get(r, "line_item")
    value = tuple((k, str(Decimal(str(v)).normalize())) for k, v in sorted(measures.items()))
    for k in ("value", "reported_value", "amount"):
        if r.get(k) is not None:
            v = r[k]
            value = (
                (
                    k,
                    str(Decimal(str(v)).normalize())
                    if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)
                    else str(v),
                ),
            )
            break

    signature = (
        repr((value, r.get("currency"), r.get("unit")))
        if value and item and p is not None
        else None
    )
    order = period_sort(p)
    if y is not None and not year(p):
        order = f"{y}-{order}"
    return row_key, master, order, str(item or "").strip().casefold(), signature


def deduplicate_rows(group, files, sheet, events):
    """Keep the largest same-file multiplicity per value and flag all conflicting survivors."""
    counts, maxima, first_file = Counter(), Counter(), {}
    for idx, sig, conflict, blob in group:
        f = files[idx]
        row = pickle.loads(blob)
        if sig is not None:
            counts[idx, sig] += 1
            first_file.setdefault(sig, idx)
            if counts[idx, sig] <= maxima[sig] and idx != first_file[sig]:
                f["duplicates"] += 1
                events[idx, sheet, "DUPLICATE REMOVED"] += 1
                continue
            maxima[sig] = max(maxima[sig], counts[idx, sig])
            if conflict:
                row["notes"] = " | ".join(filter(None, [str(row.get("notes") or ""), FLAG]))
                f["conflicts"] += 1
                events[idx, sheet, FLAG] += 1
        f["kept"] += 1
        yield row


def _is_finite_number(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, int):
        return True
    if isinstance(v, float):
        return math.isfinite(v)
    if isinstance(v, Decimal):
        return v.is_finite()
    return False


def write_row(ws, values, header=False, formats=()):
    """Write literal text safely and give numbers Excel numeric display formats."""
    cells = []
    for v, fmt in zip_longest(values, formats):
        c = WriteOnlyCell(ws, value=v)
        if isinstance(v, str):
            if len(v) > 32767:
                raise ValueError(f"{ws.title}: text exceeds Excel's cell limit")
            c.data_type = "s"
        if _is_finite_number(v):
            num = Decimal(str(v))
            c.number_format = (
                "#,##0;-#,##0;0"
                if num == num.to_integral_value()
                else "#,##0.###############;-#,##0.###############;0"
            )
        if fmt:
            c.number_format = fmt
        if header:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="264766")
        cells.append(c)
    ws.append(cells)


def merge_sheet_all_companies(
    db, wb, sheet, files, masters, company_stats, events, check, reserved
):
    """Stage one logical sheet on disk, sort records and stream its deduplicated output."""
    db.execute("DROP TABLE IF EXISTS stage")
    db.execute(
        "CREATE TABLE stage(name, period, item, company, file INTEGER, sig, data BLOB)"
    )
    headers, has_scale = {}, False
    uncached_log = []
    layout = next(
        (
            f["template"][t]
            for f in files
            if f.get("template")
            for t in f["sheets"]
            if t.casefold() == sheet.casefold()
        ),
        None,
    )
    for idx, f in enumerate(files):
        title = next((s for s in f["sheets"] if s.casefold() == sheet.casefold()), None)
        if title is None:
            events[idx, sheet, "MISSING SHEET"] += 1
            continue
        stream = table(f["path"], title, uncached_log=uncached_log)
        sheet_headers = next(stream)
        scales = next(stream)
        if not sheet_headers:
            events[idx, sheet, "SKIPPED NON-TABULAR SHEET"] += 1
            continue
        for k, label in sheet_headers.items():
            headers.setdefault(k, label)
        has_scale |= bool(scales)
        for r in stream:
            if is_scale_or_note_row(r):
                continue
            row_key, master, p, item, sig = normalized_row(r, scales, f, masters)
            stat = company_stats.setdefault(
                row_key,
                {
                    "code": r.get("source_company_code"),
                    "files": set(),
                    "years": set(),
                    "sheets": set(),
                    "kept": 0,
                },
            )
            stat["files"].add(idx)
            stat["sheets"].add(sheet.casefold())
            if r["source_year"] is not None:
                stat["years"].add(r["source_year"])
            if r.get("source_company_code") and not stat["code"]:
                stat["code"] = r["source_company_code"]

            db.execute(
                "INSERT INTO stage VALUES(?,?,?,?,?,?,?)",
                (master.casefold(), p, item, repr(row_key), idx, sig, pickle.dumps(r)),
            )
            f["found"] += 1
            if r["source_year"] is None:
                f["missing_years"][sheet] += 1

    for src_sheet, coord, expr in uncached_log:
        check(
            "Uncached Formula",
            "",
            "Cached value in Excel",
            coord,
            "UNCACHED FORMULA",
            f"{src_sheet} | {expr}",
        )

    db.execute("CREATE INDEX stage_key ON stage(company,period,item,file)")
    db.execute("DROP TABLE IF EXISTS conflicts")
    db.execute(
        """CREATE TEMP TABLE conflicts AS SELECT company,period,item FROM stage
           WHERE sig IS NOT NULL GROUP BY company,period,item
           HAVING COUNT(DISTINCT sig)>1 AND COUNT(DISTINCT file)>1"""
    )
    db.execute("CREATE UNIQUE INDEX conflict_key ON conflicts(company,period,item)")
    if db.execute("SELECT 1 FROM conflicts LIMIT 1").fetchone():
        headers.setdefault("notes", "notes")
    headers.setdefault("conversion_applied", "conversion_applied")
    extras = {norm(x): x for x in EXTRA_COLUMNS.get(sheet, []) if norm(x) not in SOURCE}
    for k in [*SOURCE, *extras]:
        headers.pop(k, None)
    headers.update({k: k for k in SOURCE})
    headers.update(extras)
    if len(headers) > 16384:
        raise ValueError(f"{sheet}: header union exceeds Excel's column limit")

    query = """SELECT s.company,s.period,s.item,s.file,s.sig,c.company IS NOT NULL,s.data
               FROM stage s LEFT JOIN conflicts c USING(company,period,item)
               ORDER BY s.name,s.period,s.item,s.company,s.file,s.rowid"""
    count, part, capacity = 0, 1, LIMIT - 1 - int(has_scale)
    groups = groupby(db.execute(query), key=lambda rec: rec[:3])

    def new_sheet(title):
        target = wb.create_sheet(title)
        target.freeze_panes = (
            layout.freeze_panes if layout is not None else ("A3" if has_scale else "A2")
        )
        if layout is None:
            write_row(target, headers.values(), True)
        else:
            source_headers = {norm(c.value): c for c in layout[1] if c.value is not None}
            header_cells = []
            for index, (field, label) in enumerate(headers.items(), 1):
                original = source_headers.get(field, layout["A1"])
                dest_cell = WriteOnlyCell(target, value=label)
                for attr in ("font", "fill", "border", "alignment", "protection"):
                    setattr(dest_cell, attr, copy(getattr(original, attr)))
                dimension = layout.column_dimensions.get(original.column_letter)
                target.column_dimensions[get_column_letter(index)].width = (
                    dimension.width
                    if dimension and field in source_headers
                    else max(18, min(48, len(label) + 3))
                )
                header_cells.append(dest_cell)
            target.row_dimensions[1].height = layout.row_dimensions[1].height
            target.append(header_cells)
        if has_scale:
            write_row(target, ["Scale: actual units"])
        return target

    ws = new_sheet(sheet)
    repr_to_key = {repr(k_cand): k_cand for k_cand in masters}
    for (company_repr, _, _), group in groups:
        for row in deduplicate_rows((rec[3:] for rec in group), files, sheet, events):
            if count and count % capacity == 0:
                while True:
                    part += 1
                    suffix = f"~{part}"
                    title = sheet[: 31 - len(suffix)] + suffix
                    if title.casefold() not in reserved:
                        break
                reserved.add(title.casefold())
                if layout is not None and layout.auto_filter.ref:
                    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{LIMIT}"
                ws = new_sheet(title)
                check(
                    "Excel row limit",
                    "",
                    sheet,
                    title,
                    "OVERFLOW",
                    "Continuation in this workbook",
                )
            formats = row.get(None, {})
            write_row(
                ws,
                (row.get(k) for k in headers),
                formats=(formats.get(k, "0" if "year" in k else None) for k in headers),
            )
            count += 1
            k_cand = repr_to_key.get(company_repr)
            if k_cand is not None and k_cand in company_stats:
                company_stats[k_cand]["kept"] += 1

    if layout is not None and layout.auto_filter.ref:
        last = (count - 1) % capacity + 1 if count else 0
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last + 1 + int(has_scale)}"
    if count > 1_000_000:
        check("Sheet size", "", 1_000_000, count, "SHEET TOO LARGE - CONSIDER SPLIT", sheet)
    found = db.execute("SELECT COUNT(*) FROM stage").fetchone()[0]
    removed = sum(
        n for (_, s, status), n in events.items() if s == sheet and status == "DUPLICATE REMOVED"
    )
    if count != found - removed:
        raise RuntimeError(f"{sheet}: row reconciliation failed")
    check("Total Rows Merged Per Sheet", "", found - removed, count, "OK", sheet)
    db.commit()


def build_master_workbook(paths, output, progress=print, labels=None):
    """Build and atomically publish one workbook. Return its path and company summary."""
    if not paths:
        raise ValueError("No input .xlsx files found.")
    output = Path(output)
    output.mkdir(parents=True, exist_ok=True)
    files, validation, events = [], [], Counter()

    def check(*fields):
        validation.append(fields)

    for i, p in enumerate(paths, 1):
        progress(f"Merging File {i} of {len(paths)}")
        f = identify_company_and_year(p, labels[p] if labels else p.name)
        f["label"] = labels[p] if labels else p.name
        files.append(f)

    files.sort(
        key=lambda f: (
            f["name"].casefold(),
            min(f["years"]) if f["years"] else 0,
            f["label"],
        )
    )

    reserved_report_names = {x.casefold() for x in REPORTS}
    for idx, f in enumerate(files):
        for s in f["sheets"]:
            if s.casefold() in reserved_report_names:
                events[idx, s, "SKIPPED RESERVED REPORT TAB"] += 1

    names = defaultdict(Counter)
    company_stats = {}
    for idx, f in enumerate(files):
        for key, info in f["companies"].items():
            names[key][info["name"]] += 1
            stat = company_stats.setdefault(
                key,
                {
                    "code": info["code"],
                    "files": set(),
                    "years": set(),
                    "sheets": set(),
                    "kept": 0,
                },
            )
            stat["files"].add(idx)
            stat["years"].update(f["years"])
            stat["sheets"].update(s.casefold() for s in f["sheets"])
            if info["code"] and not stat["code"]:
                stat["code"] = info["code"]

    masters = {k: counter.most_common(1)[0][0] for k, counter in names.items()}

    reference_files = sorted(files, key=lambda f: paths.index(f["path"]))
    sheets = build_master_sheet_list(reference_files)
    reserved = {s.casefold() for s in sheets + REPORTS}

    with TemporaryDirectory(dir=output) as tmp, ExitStack() as stack:
        db = sqlite3.connect(Path(tmp) / "stage.sqlite")
        stack.callback(db.close)
        if reference_files[0]["profile"]:
            ref = reference_files[0]
            ref["template"] = load_workbook(ref["path"])
            stack.callback(ref["template"].close)
        wb = Workbook(write_only=True)

        for i, sheet in enumerate(sheets, 1):
            progress(f"Merging Sheet {i} of {len(sheets)}: {sheet}")
            merge_sheet_all_companies(
                db, wb, sheet, files, masters, company_stats, events, check, reserved
            )

        log = wb.create_sheet(REPORTS[0])
        write_row(
            log,
            "source_file_name company_name company_code sheets_found rows_found years_found status".split(),
            True,
        )
        for idx, f in enumerate(files):
            years = ", ".join(map(str, sorted(f["years"])))
            base = [f["label"], f["name"], f["code"], len(f["sheets"]), f["found"], years]
            write_row(log, base + ["FILE PROCESSED"])
            for (j, sheet, status), n in events.items():
                if j == idx:
                    write_row(log, base + [f"{status} | {sheet} | {n}"])
            for title, count_missing in f["missing_years"].items():
                check(
                    "Unassigned source year",
                    f["name"],
                    "Row FY or unambiguous source FY",
                    count_missing,
                    "YEAR UNAVAILABLE",
                    f"{f['label']} | {title} | Rows retained with blank source_year",
                )
            if not f["code"] and len(f["companies"]) == 1:
                check(
                    "Missing Company Code",
                    f["name"],
                    "company_code",
                    None,
                    "MISSING CODE",
                    f"{f['label']} | merge key: {f['key'][1]}",
                )
            missing = [s for s in sheets if (idx, s, "MISSING SHEET") in events]
            check(
                "Missing Sheets Per File",
                f["name"],
                0,
                len(missing),
                "MISSING SHEET" if missing else "OK",
                f"{f['label']} ({years}) | {', '.join(missing)}",
            )
            progress(
                f"File processed: {f['label']} | Company: {f['name']} | Year: {years} | "
                f"Rows merged: {f['kept']} | Duplicates removed: {f['duplicates']} | Conflict rows: {f['conflicts']}"
            )

        for key, counter in names.items():
            if len(counter) > 1:
                for variant in counter:
                    check(
                        "Name Variants",
                        masters[key],
                        masters[key],
                        variant,
                        "NAME VARIANT",
                        f"key: {key[1]}",
                    )

        summary = wb.create_sheet(REPORTS[1])
        cols = (
            "company_name company_code total_files total_years years_list "
            "total_rows_merged sheets_present sheets_missing".split()
        )
        write_row(summary, cols, True)
        records = []
        for key, master in sorted(masters.items(), key=lambda pair: pair[1].casefold()):
            stat = company_stats[key]
            ys = sorted(stat["years"])
            present = stat["sheets"]
            values = [
                master,
                stat["code"],
                len(stat["files"]),
                len(ys),
                ", ".join(map(str, ys)),
                stat["kept"],
                ", ".join(s for s in sheets if s.casefold() in present),
                ", ".join(s for s in sheets if s.casefold() not in present),
            ]
            write_row(summary, values)
            records.append(dict(zip(cols, values)))

        all_years = set.union(*(f["years"] for f in files)) if files else set()
        for title, value in [
            ("Total Companies Merged", len(masters)),
            ("Total Years Merged", len(all_years)),
            ("Duplicates Removed", sum(f["duplicates"] for f in files)),
            ("Duplicates With Conflict", sum(f["conflicts"] for f in files)),
            ("Name Variants", sum(len(c) > 1 for c in names.values())),
            ("Missing Company Code", sum(not stat["code"] for stat in company_stats.values())),
        ]:
            check(
                title,
                "",
                None,
                value,
                "SUMMARY",
                "Conflict counts refer to retained rows." if "Conflict" in title else "",
            )

        report = wb.create_sheet(REPORTS[2])
        write_row(
            report,
            "check_name company_name expected_value actual_value status notes".split(),
            True,
        )
        for row in validation:
            write_row(report, row)

        year_span = f"{min(all_years)}-{max(all_years)}" if all_years else "undated"
        dest = output / f"Master-All-Companies-All-Years-{year_span}.xlsx"
        staged = Path(tmp) / "master.xlsx"
        wb.save(staged)
        os.replace(staged, dest)
    return dest, records


def terminal():
    """Prompt for paths and show stage progress in the terminal."""
    default = Path.cwd() / "input_workbooks"
    if not default.is_dir():
        default = Path(__file__).resolve().parent / "input_workbooks"

    while True:
        entry = input(f"Input folder [{default}] (or Q to quit): ").strip().strip('"')
        if entry.casefold() == "q":
            return
        folder = Path(os.path.expandvars(entry)).expanduser().resolve() if entry else default
        print(f"Searching for .xlsx files in {folder} and its subfolders.")
        if not folder.is_dir():
            print("Folder not found. Paste the full folder path from File Explorer.")
            continue
        paths = get_input_files(folder)
        if paths:
            print(f"Found {len(paths)} input workbook(s).")
            break
        print("No eligible .xlsx files here. Paste the folder containing the original workbooks.")
        print(
            "Excel lock files (~$...) and generated Master-All-Companies-All-Years-* files are skipped."
        )

    output = Path(input(f"Output folder [{Path.cwd()}]: ").strip().strip('"') or ".")

    def display(msg):
        match = re.match(r"Merging (?:File|Sheet) (\d+) of (\d+)", msg)
        if match:
            done = 20 * int(match[1]) // int(match[2])
            msg = "[" + "#" * done + "-" * (20 - done) + "] " + msg
        print(msg, flush=True)

    dest, _ = build_master_workbook(
        paths, output, display, {p: str(p.relative_to(folder)) for p in paths}
    )
    print(f"Saved {dest.resolve()}")


def web():
    """Run the upload, merge, preview and download workflow in Streamlit."""
    import streamlit as st

    st.title("Merge all companies and years")
    uploads = st.file_uploader(
        "Upload multiple files",
        type=["xlsx"],
        accept_multiple_files=True,
        on_change=lambda: st.session_state.pop("merged_result", None),
    )
    if st.button("Merge workbooks", disabled=not uploads):
        st.session_state.pop("merged_result", None)
        bar = st.progress(0)
        details = st.expander("File log")

        def display(msg):
            m = re.match(r"Merging (?:File|Sheet) (\d+) of (\d+)", msg)
            if m:
                bar.progress(int(m[1]) / int(m[2]), text=msg)
            else:
                details.write(msg)
                print(msg)

        try:
            with TemporaryDirectory() as tmp:
                paths, labels = [], {}
                for i, upload in enumerate(uploads, 1):
                    p = Path(tmp) / f"{i}.xlsx"
                    p.write_bytes(upload.getbuffer())
                    paths.append(p)
                    labels[p] = upload.name
                dest, records = build_master_workbook(paths, tmp, display, labels)
                st.session_state.merged_result = dest.name, dest.read_bytes(), records
        except Exception as exc:
            st.error(str(exc))
    if "merged_result" in st.session_state:
        filename, data, records = st.session_state.merged_result
        st.dataframe(records)
        st.download_button(
            "Download Master Workbook",
            data,
            filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx

        in_web = get_script_run_ctx(suppress_warning=True) is not None
    except ImportError:
        in_web = False
    if in_web:
        web()
    else:
        try:
            terminal()
        except (ValueError, OSError) as error:
            raise SystemExit(str(error)) from error