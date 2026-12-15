"""
Core data processing, validation, deduplication, batching, and Excel export engine
for JnT Auto Data (Stage 1: Scan & Batching, Stage 2: Merge & Validate Raw -> FIX DATA).
"""

import csv
import datetime
import os
import re
import tempfile
import time
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# Known non-data header keywords to ignore when unpivoting Stage 1 sheets
STAGE1_HEADER_KEYWORDS = (
    "kolian",
    "otw",
    "sisa",
    "keranjang",
    "jo/jj",
    "hv",
    "waybill",
    "resi",
    "value",
    "scan sampai",
    "cek monitoring",
    "no.",
    "nomor",
    "keterangan",
    "status",
    "sprinter",
    "penerima",
)

DELIVERY_OUTPUT_COLS = [
    "No. Waybill",
    "Alasan Paket Bermasalah",
    "Sprinter Delivery",
    "Waktu Paket Bermasalah",
    "Penerima",
    "COD",
    "SCAN SAMPAI",
    "STUCK",
    "KETERANGAN",
]

SAMPAI_OUTPUT_COLS = [
    "No. Waybill",
    "Waktu Sampai",
    "DP Outgoing",
    "Tujuan",
    "Jenis Layanan",
    "Sumber Order",
    "Berat Bayar",
    "Lokasi Sebelumnya",
    "Waktu Kirim Station Sblm",
    "Kode Tugas  Kirim Station Sblm",
    "Drop Point",
    "Kode Tugas Sampai",
    "Discan oleh",
]


@dataclass
class AnomalyRecord:
    category: str
    value: str
    source: str
    detail: str


@dataclass
class ExistingFixDataset:
    source_label: str
    file_path: str
    sheet_name: str
    waybills: set = field(default_factory=set)
    ordered_waybills: List[str] = field(default_factory=list)
    records: Dict[str, Dict[str, Any]] = field(default_factory=dict)


@dataclass
class Stage1Result:
    source_label: str
    total_scanned: int = 0
    valid_waybills: List[str] = field(default_factory=list)
    all_valid_waybills: List[str] = field(default_factory=list)
    existing_skipped: List[str] = field(default_factory=list)
    new_waybills: List[str] = field(default_factory=list)
    exclude_source_label: str = ""
    only_new_mode: bool = True
    duplicates: List[Tuple[str, int, str]] = field(default_factory=list)
    anomalies: List[AnomalyRecord] = field(default_factory=list)
    batches_status_terupdate: List[List[str]] = field(default_factory=list)
    batches_sampai: List[List[str]] = field(default_factory=list)
    batches_delivery: List[List[str]] = field(default_factory=list)
    column_counts: Dict[str, int] = field(default_factory=dict)
    sheet_stats: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class Stage2Result:
    delivery_files: List[Tuple[str, int]] = field(default_factory=list)
    sampai_files: List[Tuple[str, int]] = field(default_factory=list)
    unknown_files: List[str] = field(default_factory=list)
    raw_delivery_rows: int = 0
    raw_sampai_rows: int = 0
    fix_rows: List[Dict[str, Any]] = field(default_factory=list)
    sampai_rows: List[Dict[str, Any]] = field(default_factory=list)
    anomalies: List[AnomalyRecord] = field(default_factory=list)
    summary: Dict[str, Any] = field(default_factory=dict)
    reason_stats: List[Dict[str, Any]] = field(default_factory=list)
    sprinter_stats: List[Dict[str, Any]] = field(default_factory=list)
    processed_at: datetime.datetime = field(default_factory=datetime.datetime.now)


def normalize_waybill(val: Any) -> str:
    """Normalize any waybill cell value to a clean string without trailing '.0'."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val).strip()
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val != val:  # NaN
            return ""
        if abs(val) < 1e16 and val.is_integer():
            return str(int(val))
        return str(val).strip()

    s = str(val)
    # Remove invisible characters and trim
    s = s.replace("\ufeff", "").replace("\u200b", "").strip()
    if not s:
        return ""
    # Convert '1369689826.0' -> '1369689826'
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    # Keep URLs lowercase/original for detection, uppercase normal codes
    if "://" not in s.lower() and not s.lower().startswith("http"):
        s = s.upper()
    return s


def validate_waybill(code: str, config: dict) -> Tuple[bool, str]:
    """
    Validate whether a normalized code looks like a legitimate waybill.
    Returns (is_valid, rejection_reason).
    """
    if not code:
        return False, "Nilai kosong"

    if not config.get("enable_smart_filter", True):
        return True, ""

    low = code.lower()
    if "http://" in low or "https://" in low or "://" in low or "wa.me/" in low:
        return False, "URL / Link QR bukan resi"

    if " " in code:
        return False, "Mengandung spasi (bukan resi)"

    if "e+" in low or "e-" in low or re.search(r"\d+\.\d+e", low):
        return False, "Format notasi ilmiah (e+) rusak"

    if "-" in code:
        return False, "Mengandung tanda hubung (-) / bukan format resi"

    if not any(ch.isdigit() for ch in code):
        return False, "Teks huruf saja tanpa angka (salah scan)"

    # Pure numeric waybill check
    if code.isdigit():
        if not config.get("allow_numeric_waybill", True):
            return False, "Resi angka murni dinonaktifkan di Pengaturan"
        min_d = int(config.get("numeric_min_digits", 10))
        max_d = int(config.get("numeric_max_digits", 12))
        if min_d <= len(code) <= max_d:
            return True, ""
        return False, f"Resi angka {len(code)} digit (di luar batas {min_d}-{max_d} digit)"

    # Prefix + digits check
    prefixes = [p.strip().upper() for p in config.get("allowed_prefixes", []) if p.strip()]
    if prefixes:
        for pref in prefixes:
            if code.startswith(pref):
                rest = code[len(pref):]
                if rest.isdigit() and len(rest) >= 6:
                    return True, ""
                return False, f"Format setelah prefix {pref} tidak valid"
        m = re.match(r"^([A-Z]+)", code)
        found_pref = m.group(1) if m else code[:2]
        return False, f"Prefix '{found_pref}' tidak termasuk daftar izin ({', '.join(prefixes)})"

    # If no prefixes specified, allow alphanumeric with digits length >= 8
    if re.fullmatch(r"[A-Z0-9]{8,20}", code):
        return True, ""
    return False, "Format kode tidak valid"


def _looks_like_stage1_header(val: Any, config: dict) -> bool:
    s = normalize_waybill(val)
    if not s:
        return True
    low = s.lower()
    for kw in STAGE1_HEADER_KEYWORDS:
        if kw in low:
            return True
    ok, _ = validate_waybill(s, config)
    return not ok


def list_excel_sheets(path: str) -> List[str]:
    if not path.lower().endswith(".xlsx"):
        return []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        names = list(wb.sheetnames)
        wb.close()
    return names


def read_excel_sheet_rows(path: str, sheet_name: Optional[str] = None) -> Tuple[str, List[Tuple[Any, ...]]]:
    """
    Read all rows from an .xlsx sheet with read_only=False so exported files
    with broken <dimension ref="A1"/> tags are read completely.
    """
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.active
        actual_name = ws.title
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    return actual_name, rows


def read_excel_multi_sheets(path: str, sheet_names: List[str]) -> List[Tuple[str, List[Tuple[Any, ...]]]]:
    """Read multiple sheets from an .xlsx workbook in a single open (read_only=False)."""
    results: List[Tuple[str, List[Tuple[Any, ...]]]] = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
        for name in sheet_names:
            if name in wb.sheetnames:
                ws = wb[name]
                results.append((ws.title, list(ws.iter_rows(values_only=True))))
        wb.close()
    return results


def read_csv_rows(path: str) -> List[Tuple[Any, ...]]:
    rows = []
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        sample = f.read(2048)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except Exception:
            dialect = csv.excel
        reader = csv.reader(f, dialect)
        for r in reader:
            rows.append(tuple(r))
    return rows


def chunk_list(items: List[str], size: int) -> List[List[str]]:
    size = max(1, int(size))
    return [items[i:i + size] for i in range(0, len(items), size)]


def find_likely_fix_sheet(sheet_names: List[str]) -> Optional[str]:
    """Suggest a sheet that likely holds existing FIX DATA (e.g. 'DATA FIKS', 'FIX DATA')."""
    for s in sheet_names:
        low = s.strip().lower()
        if any(k in low for k in ("data fiks", "fix data", "data fix", "fiks", "fix")):
            return s
    return None


def load_existing_fix_data(
    path: str,
    config: dict,
    sheet_name: Optional[str] = None,
) -> ExistingFixDataset:
    """
    Load an existing FIX DATA / DATA FIKS sheet (from the same workbook or another file).
    Supports both structured 9-column FIX DATA tables (preserving manual keterangan & SCAN SAMPAI)
    and simple waybill-only lists.
    """
    fname = os.path.basename(path)
    if path.lower().endswith(".csv"):
        rows = read_csv_rows(path)
        actual_sheet = "CSV"
    else:
        if sheet_name is None:
            sheets = list_excel_sheets(path)
            sheet_name = find_likely_fix_sheet(sheets) or (sheets[0] if sheets else None)
        actual_sheet, rows = read_excel_sheet_rows(path, sheet_name=sheet_name)

    ds = ExistingFixDataset(
        source_label=f"{fname} [{actual_sheet}]",
        file_path=path,
        sheet_name=actual_sheet,
    )
    non_empty = [r for r in rows if any(c is not None and str(c).strip() != "" for c in r)]
    if not non_empty:
        return ds

    headers = list(non_empty[0])
    header_map = {_normalize_header(h): i for i, h in enumerate(headers) if h is not None and str(h).strip()}
    has_wb_header = ("no. waybill" in header_map) or ("no waybill" in header_map)

    auto_status_labels = {"aman", "perhatian", "stuck", "belum scan sampai", ""}

    if has_wb_header:
        for row in non_empty[1:]:
            raw_wb = _get_col_value(row, header_map, "no. waybill", "no waybill")
            wb_str = normalize_waybill(raw_wb)
            if not wb_str:
                continue
            ok, _ = validate_waybill(wb_str, config)
            if not ok:
                continue
            if wb_str in ds.waybills:
                continue

            dt_prob = _parse_datetime(_get_col_value(row, header_map, "waktu paket bermasalah"))
            dt_scan = _parse_datetime(_get_col_value(row, header_map, "scan sampai", "waktu sampai"))
            cod_val = _parse_number(_get_col_value(row, header_map, "cod"))
            raw_ket = _get_col_value(row, header_map, "keterangan", "ket")
            ket_str = str(raw_ket).strip() if raw_ket is not None else ""
            is_manual_ket = bool(ket_str) and (ket_str.lower() not in auto_status_labels)

            rec = {
                "No. Waybill": wb_str,
                "Alasan Paket Bermasalah": str(
                    _get_col_value(row, header_map, "alasan paket bermasalah") or ""
                ).strip(),
                "Sprinter Delivery": str(
                    _get_col_value(row, header_map, "sprinter delivery") or ""
                ).strip(),
                "Waktu Paket Bermasalah": dt_prob,
                "Penerima": str(_get_col_value(row, header_map, "penerima") or "").strip(),
                "COD": int(cod_val) if float(cod_val).is_integer() else round(cod_val, 2),
                "SCAN SAMPAI": dt_scan,
                "KETERANGAN_MANUAL": ket_str if is_manual_ket else "",
                "__is_existing__": True,
                "__manual_ket__": is_manual_ket,
                "__source__": ds.source_label,
            }
            ds.waybills.add(wb_str)
            ds.ordered_waybills.append(wb_str)
            ds.records[wb_str] = rec
    else:
        # Fallback: extract all valid waybills from any column (e.g. plain list)
        for row in non_empty:
            for cell in row:
                wb_str = normalize_waybill(cell)
                if not wb_str or wb_str in ds.waybills:
                    continue
                ok, _ = validate_waybill(wb_str, config)
                if ok:
                    ds.waybills.add(wb_str)
                    ds.ordered_waybills.append(wb_str)
                    ds.records[wb_str] = {
                        "No. Waybill": wb_str,
                        "Alasan Paket Bermasalah": "",
                        "Sprinter Delivery": "",
                        "Waktu Paket Bermasalah": None,
                        "Penerima": "",
                        "COD": 0,
                        "SCAN SAMPAI": None,
                        "KETERANGAN_MANUAL": "",
                        "__is_existing__": True,
                        "__manual_ket__": False,
                        "__source__": ds.source_label,
                    }
    return ds


def process_stage1_from_sheet_datasets(
    datasets: List[Tuple[str, List[Tuple[Any, ...]]]],
    source_label: str,
    config: dict,
    existing_waybills: Optional[set] = None,
    exclude_source_label: str = "",
    only_new_mode: bool = True,
) -> Stage1Result:
    """
    Unpivot, normalize, smart-filter, deduplicate across ALL selected sheets,
    optionally exclude waybills that already exist in DATA FIKS / FIX DATA,
    track per-sheet statistics, and batch Stage 1 scan data.
    """
    res = Stage1Result(
        source_label=source_label,
        exclude_source_label=exclude_source_label if existing_waybills else "",
        only_new_mode=only_new_mode,
    )
    if not datasets:
        return res

    seen_valid = set()
    dup_counter = Counter()
    dup_sources = defaultdict(list)
    multi_sheet = len(datasets) > 1
    existing_set = existing_waybills or set()

    for sheet_title, rows in datasets:
        st_scanned = 0
        st_valid_added = 0
        st_skipped_existing = 0
        st_new_added = 0
        st_dups = 0
        st_noise = 0

        non_empty_rows = [r for r in rows if any(c is not None and str(c).strip() != "" for c in r)]
        if not non_empty_rows:
            if sheet_title:
                res.sheet_stats.append(
                    {
                        "sheet": sheet_title,
                        "scanned": 0,
                        "valid_added": 0,
                        "skipped_existing": 0,
                        "new_added": 0,
                        "dups": 0,
                        "noise": 0,
                    }
                )
            continue

        max_cols = max(len(r) for r in non_empty_rows)
        first_row = list(non_empty_rows[0]) + [None] * (max_cols - len(non_empty_rows[0]))
        src_prefix = f"{source_label} [{sheet_title}]" if sheet_title else source_label

        # Per-column header detection so sheets mixing headerless waybill columns
        # and titled columns (like 'SISA' with waybills in A-C and headers in E-N) never lose Row 1!
        for c_idx in range(max_cols):
            first_cell = first_row[c_idx]
            first_code = normalize_waybill(first_cell)
            first_is_valid_wb = bool(first_code) and validate_waybill(first_code, config)[0]

            if first_is_valid_wb:
                cname = f"Kolom {c_idx + 1}"
                col_rows = non_empty_rows
                start_row_num = 1
            else:
                cname = (
                    str(first_cell).strip()
                    if first_cell is not None and str(first_cell).strip()
                    else f"Kolom {c_idx + 1}"
                )
                col_rows = non_empty_rows[1:]
                start_row_num = 2

            col_count = 0
            for r_offset, row in enumerate(col_rows):
                if c_idx >= len(row):
                    continue
                raw_val = row[c_idx]
                if raw_val is None or str(raw_val).strip() == "":
                    continue
                row_num = start_row_num + r_offset
                code = normalize_waybill(raw_val)
                if not code:
                    continue
                res.total_scanned += 1
                st_scanned += 1
                col_count += 1

                ok, reason = validate_waybill(code, config)
                if not ok:
                    st_noise += 1
                    res.anomalies.append(
                        AnomalyRecord(
                            category="Noise / Salah Scan (Tahap 1)",
                            value=str(raw_val).strip(),
                            source=f"{src_prefix} | {cname} (Baris {row_num})",
                            detail=reason,
                        )
                    )
                    continue

                if code in seen_valid:
                    st_dups += 1
                    dup_counter[code] += 1
                    loc = f"[{sheet_title}] {cname} (Baris {row_num})" if multi_sheet and sheet_title else f"{cname} (Baris {row_num})"
                    dup_sources[code].append(loc)
                else:
                    seen_valid.add(code)
                    res.all_valid_waybills.append(code)
                    st_valid_added += 1
                    if existing_set and code in existing_set:
                        res.existing_skipped.append(code)
                        st_skipped_existing += 1
                    else:
                        res.new_waybills.append(code)
                        st_new_added += 1

            if col_count > 0:
                col_key = f"[{sheet_title}] {cname}" if multi_sheet and sheet_title else cname
                res.column_counts[col_key] = col_count

        if sheet_title:
            res.sheet_stats.append(
                {
                    "sheet": sheet_title,
                    "scanned": st_scanned,
                    "valid_added": st_valid_added,
                    "skipped_existing": st_skipped_existing,
                    "new_added": st_new_added,
                    "dups": st_dups,
                    "noise": st_noise,
                }
            )

    for code, extra_cnt in dup_counter.items():
        loc_text = ", ".join(dup_sources[code][:3])
        if len(dup_sources[code]) > 3:
            loc_text += f" (+{len(dup_sources[code]) - 3} lainnya)"
        res.duplicates.append((code, extra_cnt + 1, loc_text))
        res.anomalies.append(
            AnomalyRecord(
                category="Duplikat Scan (Tahap 1)",
                value=code,
                source=source_label,
                detail=f"Muncul {extra_cnt + 1}x (duplikat di: {loc_text})",
            )
        )

    # Choose active list for batching depending on exclusion & toggle mode
    if existing_set and only_new_mode:
        res.valid_waybills = list(res.new_waybills)
    else:
        res.valid_waybills = list(res.all_valid_waybills)

    res.batches_status_terupdate = chunk_list(res.valid_waybills, config.get("batch_status_terupdate", 1000))
    res.batches_sampai = chunk_list(res.valid_waybills, config.get("batch_scan_sampai", 500))
    res.batches_delivery = chunk_list(res.valid_waybills, config.get("batch_monitoring_delivery", 200))
    return res


def process_stage1_from_rows(
    rows: List[Tuple[Any, ...]],
    source_label: str,
    config: dict,
    existing_waybills: Optional[set] = None,
    exclude_source_label: str = "",
    only_new_mode: bool = True,
) -> Stage1Result:
    """Unpivot, normalize, smart-filter, deduplicate, and batch Stage 1 scan data."""
    return process_stage1_from_sheet_datasets(
        [("", rows)],
        source_label,
        config,
        existing_waybills=existing_waybills,
        exclude_source_label=exclude_source_label,
        only_new_mode=only_new_mode,
    )


def process_stage1_from_file(
    path: str,
    config: dict,
    sheet_name: Optional[str] = None,
    sheet_names: Optional[List[str]] = None,
    existing_waybills: Optional[set] = None,
    exclude_source_label: str = "",
    only_new_mode: bool = True,
) -> Stage1Result:
    fname = os.path.basename(path)
    if path.lower().endswith(".csv"):
        rows = read_csv_rows(path)
        return process_stage1_from_sheet_datasets(
            [("", rows)],
            fname,
            config,
            existing_waybills=existing_waybills,
            exclude_source_label=exclude_source_label,
            only_new_mode=only_new_mode,
        )

    # Multi-sheet selection takes priority when provided
    if sheet_names:
        datasets = read_excel_multi_sheets(path, sheet_names)
        return process_stage1_from_sheet_datasets(
            datasets,
            fname,
            config,
            existing_waybills=existing_waybills,
            exclude_source_label=exclude_source_label,
            only_new_mode=only_new_mode,
        )

    # Smart default: prefer 'Sheet1' if exists and no sheet explicitly chosen
    if sheet_name is None:
        sheets = list_excel_sheets(path)
        if "Sheet1" in sheets:
            sheet_name = "Sheet1"
        elif sheets:
            sheet_name = sheets[0]
    actual_sheet, rows = read_excel_sheet_rows(path, sheet_name=sheet_name)
    return process_stage1_from_sheet_datasets(
        [(actual_sheet, rows)],
        fname,
        config,
        existing_waybills=existing_waybills,
        exclude_source_label=exclude_source_label,
        only_new_mode=only_new_mode,
    )


def process_stage1_from_text(
    text: str,
    config: dict,
    existing_waybills: Optional[set] = None,
    exclude_source_label: str = "",
    only_new_mode: bool = True,
) -> Stage1Result:
    """Parse pasted text (tab/comma/newline separated) from Excel or barcode scanner."""
    lines = text.splitlines()
    rows = []
    for line in lines:
        if not line.strip():
            continue
        if "\t" in line:
            parts = line.split("\t")
        elif "," in line and "http" not in line.lower():
            parts = line.split(",")
        elif ";" in line:
            parts = line.split(";")
        else:
            parts = [line]
        rows.append(tuple(p.strip() for p in parts))
    return process_stage1_from_rows(
        rows,
        "Paste Manual",
        config,
        existing_waybills=existing_waybills,
        exclude_source_label=exclude_source_label,
        only_new_mode=only_new_mode,
    )


def expand_input_paths(paths: List[str]) -> List[str]:
    """Expand dropped files and folders into a sorted unique list of supported Excel/CSV files."""
    collected = []
    seen = set()
    for p in paths:
        if not p:
            continue
        p = os.path.normpath(p)
        if os.path.isdir(p):
            for dirpath, _, filenames in os.walk(p):
                for fn in sorted(filenames):
                    if fn.startswith("~$"):
                        continue
                    if fn.lower().endswith((".xlsx", ".csv")):
                        full = os.path.normpath(os.path.join(dirpath, fn))
                        if full.lower() not in seen:
                            seen.add(full.lower())
                            collected.append(full)
        elif os.path.isfile(p):
            bn = os.path.basename(p)
            if bn.startswith("~$"):
                continue
            if bn.lower().endswith((".xlsx", ".csv")):
                if p.lower() not in seen:
                    seen.add(p.lower())
                    collected.append(p)
    return collected


def _normalize_header(h: Any) -> str:
    if h is None:
        return ""
    return re.sub(r"\s+", " ", str(h).strip().lower())


def _parse_datetime(val: Any) -> Optional[datetime.datetime]:
    if val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val
    if isinstance(val, datetime.date):
        return datetime.datetime(val.year, val.month, val.day)
    s = str(val).strip()
    if not s:
        return None
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H.%M.%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H.%M",
        "%Y-%m-%d",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H.%M.%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %H.%M",
        "%d/%m/%Y",
        "%d-%m-%Y %H:%M:%S",
        "%d-%m-%Y %H.%M.%S",
        "%d-%m-%Y %H:%M",
        "%d-%m-%Y",
    ):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def _parse_number(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    # Strip currency text
    s = re.sub(r"[^\d.,-]", "", s)
    if not s:
        return 0.0
    # Handle Indonesian thousands vs decimal
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 3 and len(parts[0]) >= 1:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def detect_file_type(headers: List[Any]) -> str:
    """Detect whether a raw file is 'delivery', 'sampai', or 'unknown' by header names."""
    norm = {_normalize_header(h) for h in headers if h is not None and str(h).strip()}
    if "no. waybill" not in norm and "no waybill" not in norm:
        return "unknown"
    if (
        "alasan paket bermasalah" in norm
        or "sprinter delivery" in norm
        or "waktu paket bermasalah" in norm
    ):
        return "delivery"
    if (
        "waktu sampai" in norm
        or "dp outgoing" in norm
        or "discan oleh" in norm
    ):
        return "sampai"
    return "unknown"


def _get_col_value(row: Tuple[Any, ...], header_map: Dict[str, int], *candidates: str) -> Any:
    for cand in candidates:
        idx = header_map.get(cand)
        if idx is not None and idx < len(row):
            return row[idx]
    return None


def process_stage2_merge(
    file_paths: List[str],
    config: dict,
    stage1_result: Optional[Stage1Result] = None,
    progress_callback=None,
    existing_fix: Optional[ExistingFixDataset] = None,
    merge_with_existing: bool = False,
) -> Stage2Result:
    """
    Merge multiple Monitor Delivery and Monitor Sampai raw files,
    normalize all waybills to text, deduplicate keeping latest timestamp,
    cross-check with Stage 1 (if available), compute STUCK & KETERANGAN,
    and build complete summary statistics + anomaly logs.
    """
    res = Stage2Result()
    paths = expand_input_paths(file_paths)
    total_files = max(1, len(paths))

    # Map waybill -> (record_dict, sort_key, source_file)
    delivery_best: Dict[str, Tuple[Dict[str, Any], Tuple, str]] = {}
    sampai_best: Dict[str, Tuple[Dict[str, Any], Tuple, str]] = {}

    # Track duplicates for reporting
    delivery_dup_logs: List[AnomalyRecord] = []
    sampai_dup_logs: List[AnomalyRecord] = []

    for f_idx, fp in enumerate(paths):
        fname = os.path.basename(fp)
        if progress_callback:
            progress_callback(f"Membaca ({f_idx + 1}/{len(paths)}): {fname}", (f_idx / total_files) * 70)

        try:
            if fp.lower().endswith(".csv"):
                rows = read_csv_rows(fp)
            else:
                _, rows = read_excel_sheet_rows(fp)
        except Exception as exc:
            res.unknown_files.append(fname)
            res.anomalies.append(
                AnomalyRecord(
                    category="File Gagal Dibaca",
                    value=fname,
                    source=fp,
                    detail=str(exc),
                )
            )
            continue

        non_empty = [r for r in rows if any(c is not None and str(c).strip() != "" for c in r)]
        if not non_empty:
            res.unknown_files.append(fname)
            res.anomalies.append(
                AnomalyRecord(
                    category="File Kosong",
                    value=fname,
                    source=fp,
                    detail="File tidak memiliki data",
                )
            )
            continue

        headers = list(non_empty[0])
        ftype = detect_file_type(headers)
        header_map = {_normalize_header(h): i for i, h in enumerate(headers) if h is not None}
        data_rows = non_empty[1:]
        mtime = os.path.getmtime(fp) if os.path.exists(fp) else 0.0

        if ftype == "delivery":
            res.delivery_files.append((fname, len(data_rows)))
            res.raw_delivery_rows += len(data_rows)

            for r_idx, row in enumerate(data_rows, start=2):
                raw_wb = _get_col_value(row, header_map, "no. waybill", "no waybill")
                wb_str = normalize_waybill(raw_wb)
                if not wb_str:
                    continue

                dt_problem = _parse_datetime(
                    _get_col_value(row, header_map, "waktu paket bermasalah")
                )
                cod_val = _parse_number(_get_col_value(row, header_map, "cod"))

                rec = {
                    "No. Waybill": wb_str,
                    "Alasan Paket Bermasalah": str(
                        _get_col_value(row, header_map, "alasan paket bermasalah") or ""
                    ).strip(),
                    "Sprinter Delivery": str(
                        _get_col_value(row, header_map, "sprinter delivery") or ""
                    ).strip(),
                    "Waktu Paket Bermasalah": dt_problem,
                    "Penerima": str(
                        _get_col_value(row, header_map, "penerima") or ""
                    ).strip(),
                    "COD": int(cod_val) if float(cod_val).is_integer() else round(cod_val, 2),
                    "__source__": fname,
                }
                sort_key = (
                    dt_problem or datetime.datetime.min,
                    mtime,
                    f_idx,
                    r_idx,
                )

                if wb_str in delivery_best:
                    prev_rec, prev_key, prev_file = delivery_best[wb_str]
                    if sort_key >= prev_key:
                        delivery_best[wb_str] = (rec, sort_key, fname)
                        kept, dropped = fname, prev_file
                    else:
                        kept, dropped = prev_file, fname
                    delivery_dup_logs.append(
                        AnomalyRecord(
                            category="Duplikat Raw Delivery",
                            value=wb_str,
                            source=dropped,
                            detail=f"Tumpang tindih antar file raw; dipakai data terbaru dari {kept}",
                        )
                    )
                else:
                    delivery_best[wb_str] = (rec, sort_key, fname)

        elif ftype == "sampai":
            res.sampai_files.append((fname, len(data_rows)))
            res.raw_sampai_rows += len(data_rows)

            for r_idx, row in enumerate(data_rows, start=2):
                raw_wb = _get_col_value(row, header_map, "no. waybill", "no waybill")
                wb_str = normalize_waybill(raw_wb)
                if not wb_str:
                    continue

                dt_sampai = _parse_datetime(_get_col_value(row, header_map, "waktu sampai"))
                dt_kirim = _parse_datetime(
                    _get_col_value(row, header_map, "waktu kirim station sblm")
                )

                rec = {
                    "No. Waybill": wb_str,
                    "Waktu Sampai": dt_sampai,
                    "DP Outgoing": str(_get_col_value(row, header_map, "dp outgoing") or "").strip(),
                    "Tujuan": str(_get_col_value(row, header_map, "tujuan") or "").strip(),
                    "Jenis Layanan": str(_get_col_value(row, header_map, "jenis layanan") or "").strip(),
                    "Sumber Order": str(_get_col_value(row, header_map, "sumber order") or "").strip(),
                    "Berat Bayar": _get_col_value(row, header_map, "berat bayar") or "",
                    "Lokasi Sebelumnya": str(_get_col_value(row, header_map, "lokasi sebelumnya") or "").strip(),
                    "Waktu Kirim Station Sblm": dt_kirim,
                    "Kode Tugas  Kirim Station Sblm": str(
                        _get_col_value(
                            row,
                            header_map,
                            "kode tugas kirim station sblm",
                            "kode tugas  kirim station sblm",
                        )
                        or ""
                    ).strip(),
                    "Drop Point": str(_get_col_value(row, header_map, "drop point") or "").strip(),
                    "Kode Tugas Sampai": str(_get_col_value(row, header_map, "kode tugas sampai") or "").strip(),
                    "Discan oleh": str(_get_col_value(row, header_map, "discan oleh") or "").strip(),
                    "__source__": fname,
                }
                sort_key = (
                    dt_sampai or datetime.datetime.min,
                    mtime,
                    f_idx,
                    r_idx,
                )

                if wb_str in sampai_best:
                    prev_rec, prev_key, prev_file = sampai_best[wb_str]
                    if sort_key >= prev_key:
                        sampai_best[wb_str] = (rec, sort_key, fname)
                        kept, dropped = fname, prev_file
                    else:
                        kept, dropped = prev_file, fname
                    sampai_dup_logs.append(
                        AnomalyRecord(
                            category="Duplikat Raw Scan Sampai",
                            value=wb_str,
                            source=dropped,
                            detail=f"Tumpang tindih antar file raw; dipakai data terbaru dari {kept}",
                        )
                    )
                else:
                    sampai_best[wb_str] = (rec, sort_key, fname)
        else:
            res.unknown_files.append(fname)
            res.anomalies.append(
                AnomalyRecord(
                    category="Format File Tidak Dikenali",
                    value=fname,
                    source=fp,
                    detail="Header tidak cocok dengan Monitor Delivery maupun Monitor Sampai",
                )
            )

    if progress_callback:
        progress_callback("Menggabungkan Delivery + Scan Sampai & menghitung STUCK...", 80)

    # Sort SCAN SAMPAI rows by No. Waybill
    sampai_lookup: Dict[str, Dict[str, Any]] = {}
    for wb_str in sorted(sampai_best.keys()):
        rec = sampai_best[wb_str][0]
        res.sampai_rows.append(rec)
        sampai_lookup[wb_str] = rec

    today = datetime.date.today()
    safe_max = int(config.get("stuck_safe_max", 2))
    warn_max = int(config.get("stuck_warn_max", 4))

    status_counts = Counter()
    reason_counts = Counter()
    reason_cod = defaultdict(float)
    sprinter_counts = Counter()
    sprinter_stuck = Counter()
    sprinter_cod = defaultdict(float)
    total_cod = 0.0
    missing_scan_anomalies: List[AnomalyRecord] = []
    existing_overlap_logs: List[AnomalyRecord] = []

    existing_rows_kept = 0
    new_rows_added = 0
    existing_wb_set = existing_fix.waybills if existing_fix else set()

    def _compute_stuck_and_ket(dt_sampai, manual_ket: str = ""):
        if dt_sampai is not None:
            stuck_days = (today - dt_sampai.date()).days + 1
            if stuck_days <= safe_max:
                auto_ket = "Aman"
            elif stuck_days <= warn_max:
                auto_ket = "Perhatian"
            else:
                auto_ket = "STUCK"
        else:
            stuck_days = None
            auto_ket = "Belum Scan Sampai"
        ket_display = manual_ket if manual_ket else auto_ket
        return stuck_days, ket_display, auto_ket

    def _tally_row(rec: Dict[str, Any], auto_ket: str):
        nonlocal total_cod
        status_counts[auto_ket] += 1
        reason = rec["Alasan Paket Bermasalah"] or "(Kosong)"
        sprinter = rec["Sprinter Delivery"] or "(Kosong)"
        cod = float(rec["COD"] or 0)
        total_cod += cod
        reason_counts[reason] += 1
        reason_cod[reason] += cod
        sprinter_counts[sprinter] += 1
        sprinter_cod[sprinter] += cod
        if auto_ket == "STUCK":
            sprinter_stuck[sprinter] += 1

    # 1. If merging with existing DATA FIKS lama, preserve existing rows first (keeping manual keterangan!)
    if existing_fix is not None and merge_with_existing:
        for wb_str in existing_fix.ordered_waybills:
            old_rec = dict(existing_fix.records[wb_str])
            sampai_rec = sampai_lookup.get(wb_str)
            # Keep existing SCAN SAMPAI if present, else fill from newly pulled Monitor Sampai
            dt_sampai = old_rec.get("SCAN SAMPAI")
            scan_in_sampai_sheet = wb_str in sampai_lookup
            if dt_sampai is None and sampai_rec is not None:
                dt_sampai = sampai_rec["Waktu Sampai"]

            if wb_str in delivery_best:
                existing_overlap_logs.append(
                    AnomalyRecord(
                        category="Sudah Ada di DATA FIKS Lama",
                        value=wb_str,
                        source=delivery_best[wb_str][2],
                        detail="Data & keterangan manual dari DATA FIKS lama dipertahankan (SCAN SAMPAI dilengkapi jika sebelumnya kosong)",
                    )
                )

            manual_ket = old_rec.get("KETERANGAN_MANUAL", "")
            stuck_days, ket_display, auto_ket = _compute_stuck_and_ket(dt_sampai, manual_ket)
            if dt_sampai is None:
                missing_scan_anomalies.append(
                    AnomalyRecord(
                        category="Belum Scan Sampai",
                        value=wb_str,
                        source=old_rec.get("__source__", "DATA FIKS Lama"),
                        detail="Tidak memiliki tanggal SCAN SAMPAI (baik di DATA FIKS lama maupun raw baru)",
                    )
                )

            old_rec["SCAN SAMPAI"] = dt_sampai
            old_rec["STUCK"] = stuck_days
            old_rec["KETERANGAN"] = ket_display
            old_rec["__auto_status__"] = auto_ket
            old_rec["__scan_in_sheet__"] = scan_in_sampai_sheet
            old_rec["__is_existing__"] = True
            res.fix_rows.append(old_rec)
            _tally_row(old_rec, auto_ket)
            existing_rows_kept += 1

    # 2. Process newly pulled Monitor Delivery rows
    for wb_str in sorted(delivery_best.keys()):
        if existing_wb_set and wb_str in existing_wb_set:
            if not merge_with_existing:
                existing_overlap_logs.append(
                    AnomalyRecord(
                        category="Dilewati (Sudah Ada di DATA FIKS)",
                        value=wb_str,
                        source=delivery_best[wb_str][2],
                        detail=f"Sudah ada di {existing_fix.source_label}; tidak dimasukkan ke output data baru",
                    )
                )
            continue

        rec = dict(delivery_best[wb_str][0])
        sampai_rec = sampai_lookup.get(wb_str)
        dt_sampai = sampai_rec["Waktu Sampai"] if sampai_rec else None
        stuck_days, ket_display, auto_ket = _compute_stuck_and_ket(dt_sampai)

        if dt_sampai is None:
            missing_scan_anomalies.append(
                AnomalyRecord(
                    category="Belum Scan Sampai",
                    value=wb_str,
                    source=rec.get("__source__", "Monitor Delivery"),
                    detail="Ada di Monitor Delivery tetapi tidak ditemukan di file Monitor Sampai",
                )
            )

        rec["SCAN SAMPAI"] = dt_sampai
        rec["STUCK"] = stuck_days
        rec["KETERANGAN"] = ket_display
        rec["__auto_status__"] = auto_ket
        rec["__scan_in_sheet__"] = True
        rec["__is_existing__"] = False
        rec["__manual_ket__"] = False
        res.fix_rows.append(rec)
        _tally_row(rec, auto_ket)
        new_rows_added += 1

    # Order anomalies by priority: missing scan -> stage1 missing -> existing overlap -> noise -> duplicates
    res.anomalies.extend(missing_scan_anomalies)
    res.anomalies.extend(existing_overlap_logs)

    # Cross-check with Stage 1 if user ran Stage 1 in this session
    if stage1_result is not None:
        s1_set = set(stage1_result.valid_waybills)
        covered_set = set(delivery_best.keys()) | (existing_wb_set if merge_with_existing else set())
        missing_in_deliv = sorted(s1_set - covered_set)
        for wb_str in missing_in_deliv:
            res.anomalies.append(
                AnomalyRecord(
                    category="Tidak Ada di Raw Delivery",
                    value=wb_str,
                    source=stage1_result.source_label,
                    detail="Resi valid di Tahap 1 tetapi tidak muncul di hasil export Monitor Delivery",
                )
            )
        # Include Stage 1 noise/duplicate logs
        res.anomalies.extend(stage1_result.anomalies)

    res.anomalies.extend(delivery_dup_logs)
    res.anomalies.extend(sampai_dup_logs)

    total_fix = len(res.fix_rows)
    res.reason_stats = [
        {
            "alasan": k,
            "jumlah": v,
            "persen": (v / total_fix * 100.0) if total_fix else 0.0,
            "cod": reason_cod[k],
        }
        for k, v in reason_counts.most_common()
    ]
    res.sprinter_stats = [
        {
            "sprinter": k,
            "jumlah": v,
            "stuck": sprinter_stuck[k],
            "cod": sprinter_cod[k],
        }
        for k, v in sprinter_counts.most_common()
    ]

    res.summary = {
        "total_fix": total_fix,
        "existing_rows_kept": existing_rows_kept,
        "new_rows_added": new_rows_added,
        "overlap_with_existing": len(existing_overlap_logs),
        "merge_with_existing": bool(existing_fix is not None and merge_with_existing),
        "existing_source": existing_fix.source_label if existing_fix else "",
        "total_sampai": len(res.sampai_rows),
        "raw_delivery_rows": res.raw_delivery_rows,
        "raw_sampai_rows": res.raw_sampai_rows,
        "delivery_dups_removed": len(delivery_dup_logs),
        "sampai_dups_removed": len(sampai_dup_logs),
        "aman": status_counts["Aman"],
        "perhatian": status_counts["Perhatian"],
        "stuck": status_counts["STUCK"],
        "belum_scan": status_counts["Belum Scan Sampai"],
        "total_cod": total_cod,
        "total_sprinter": len(sprinter_counts),
        "total_anomalies": len(res.anomalies),
        "safe_max": safe_max,
        "warn_max": warn_max,
    }

    if progress_callback:
        progress_callback("Selesai memproses data.", 100)
    return res


def _style_header_row(ws, row_idx: int, col_count: int, fill_hex: str = "1E3A5F"):
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[row_idx].height = 26
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = border


def _autofit_columns(ws, min_width: int = 10, max_width: int = 44):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        best = min_width
        for cell in col:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                continue
            best = max(best, len(s) + 3)
        ws.column_dimensions[col_letter].width = min(best, max_width)


def export_stage2_excel(
    result: Stage2Result,
    output_path: str,
    config: dict,
) -> str:
    """
    Export clean multi-sheet Excel workbook:
      1. FIX DATA (active INDEX/MATCH, TODAY()+1 STUCK formula, dynamic KETERANGAN + conditional formatting)
      2. SCAN SAMPAI (normalized text waybills, styled & auto-filtered)
      3. RINGKASAN (KPIs, Reason breakdown, Sprinter breakdown)
      4. LOG ANOMALI (all anomalies, missing scan, noise, duplicates)
    """
    wb = openpyxl.Workbook()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    thin = Side(style="thin", color="E5E7EB")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="Calibri", size=10, color="111827")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111827")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")

    safe_max = int(config.get("stuck_safe_max", 2))
    warn_max = int(config.get("stuck_warn_max", 4))

    # ================= SHEET 1: FIX DATA =================
    ws_fix = wb.active
    ws_fix.title = "FIX DATA"
    ws_fix.views.sheetView[0].showGridLines = True

    ws_fix.append(DELIVERY_OUTPUT_COLS)
    _style_header_row(ws_fix, 1, len(DELIVERY_OUTPUT_COLS), fill_hex="0F172A")

    for idx, rec in enumerate(result.fix_rows, start=2):
        # For existing rows whose SCAN SAMPAI came from old DATA FIKS (not in new SCAN SAMPAI sheet),
        # keep the existing datetime directly; otherwise use live INDEX/MATCH lookup!
        if rec.get("__is_existing__") and not rec.get("__scan_in_sheet__", True) and rec.get("SCAN SAMPAI") is not None:
            col_scan = rec["SCAN SAMPAI"]
        else:
            col_scan = f"=IFERROR(INDEX('SCAN SAMPAI'!$B:$B,MATCH(A{idx},'SCAN SAMPAI'!$A:$A,0)),\"\")"

        f_stuck = f"=IF(G{idx}=\"\",\"\",(TODAY()+1)-INT(G{idx}))"

        # Preserve manual keterangan from existing DATA FIKS lama (e.g. TOLAK RETUR, TIDAK/BELUM RETUR)
        if rec.get("__manual_ket__") and rec.get("KETERANGAN"):
            col_ket = rec["KETERANGAN"]
        else:
            col_ket = (
                f"=IF(G{idx}=\"\",\"Belum Scan Sampai\","
                f"IF(H{idx}<={safe_max},\"Aman\","
                f"IF(H{idx}<={warn_max},\"Perhatian\",\"STUCK\")))"
            )

        row_vals = [
            rec["No. Waybill"],
            rec["Alasan Paket Bermasalah"],
            rec["Sprinter Delivery"],
            rec["Waktu Paket Bermasalah"],
            rec["Penerima"],
            rec["COD"],
            col_scan,
            f_stuck,
            col_ket,
        ]
        ws_fix.append(row_vals)
        is_zebra = (idx % 2 == 1)

        for c in range(1, len(DELIVERY_OUTPUT_COLS) + 1):
            cell = ws_fix.cell(row=idx, column=c)
            cell.font = body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill

        # Exact number/text formats
        ws_fix.cell(row=idx, column=1).number_format = "@"
        ws_fix.cell(row=idx, column=4).number_format = "yyyy-mm-dd hh:mm:ss"
        ws_fix.cell(row=idx, column=6).number_format = "#,##0"
        ws_fix.cell(row=idx, column=6).alignment = Alignment(horizontal="right")
        ws_fix.cell(row=idx, column=7).number_format = "yyyy-mm-dd hh:mm:ss"
        ws_fix.cell(row=idx, column=8).number_format = "0"
        ws_fix.cell(row=idx, column=8).alignment = Alignment(horizontal="center")
        ws_fix.cell(row=idx, column=9).alignment = Alignment(horizontal="center")

    last_fix_row = max(2, len(result.fix_rows) + 1)
    ws_fix.freeze_panes = "A2"
    ws_fix.auto_filter.ref = f"A1:I{last_fix_row}"

    # Conditional formatting for dynamic KETERANGAN status colors
    if result.fix_rows:
        ket_range = f"I2:I{last_fix_row}"
        ws_fix.conditional_formatting.add(
            ket_range,
            CellIsRule(
                operator="equal",
                formula=['"Aman"'],
                fill=PatternFill("solid", fgColor="DCFCE7"),
                font=Font(name="Calibri", size=10, bold=True, color="166534"),
            ),
        )
        ws_fix.conditional_formatting.add(
            ket_range,
            CellIsRule(
                operator="equal",
                formula=['"Perhatian"'],
                fill=PatternFill("solid", fgColor="FEF3C7"),
                font=Font(name="Calibri", size=10, bold=True, color="92400E"),
            ),
        )
        ws_fix.conditional_formatting.add(
            ket_range,
            CellIsRule(
                operator="equal",
                formula=['"STUCK"'],
                fill=PatternFill("solid", fgColor="FEE2E2"),
                font=Font(name="Calibri", size=10, bold=True, color="991B1B"),
            ),
        )
        ws_fix.conditional_formatting.add(
            ket_range,
            CellIsRule(
                operator="equal",
                formula=['"Belum Scan Sampai"'],
                fill=PatternFill("solid", fgColor="F3E8FF"),
                font=Font(name="Calibri", size=10, bold=True, color="6B21A8"),
            ),
        )

    # Set clean column widths for FIX DATA
    fix_widths = {1: 18, 2: 38, 3: 26, 4: 21, 5: 24, 6: 14, 7: 21, 8: 10, 9: 20}
    for col_i, w in fix_widths.items():
        ws_fix.column_dimensions[get_column_letter(col_i)].width = w

    # ================= SHEET 2: SCAN SAMPAI =================
    ws_scan = wb.create_sheet("SCAN SAMPAI")
    ws_scan.append(SAMPAI_OUTPUT_COLS)
    _style_header_row(ws_scan, 1, len(SAMPAI_OUTPUT_COLS), fill_hex="1E3A5F")

    for idx, rec in enumerate(result.sampai_rows, start=2):
        ws_scan.append([rec.get(col, "") for col in SAMPAI_OUTPUT_COLS])
        is_zebra = (idx % 2 == 1)
        for c in range(1, len(SAMPAI_OUTPUT_COLS) + 1):
            cell = ws_scan.cell(row=idx, column=c)
            cell.font = body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill
        ws_scan.cell(row=idx, column=1).number_format = "@"
        ws_scan.cell(row=idx, column=2).number_format = "yyyy-mm-dd hh:mm:ss"
        ws_scan.cell(row=idx, column=9).number_format = "yyyy-mm-dd hh:mm:ss"

    last_scan_row = max(2, len(result.sampai_rows) + 1)
    ws_scan.freeze_panes = "A2"
    ws_scan.auto_filter.ref = f"A1:{get_column_letter(len(SAMPAI_OUTPUT_COLS))}{last_scan_row}"
    _autofit_columns(ws_scan, min_width=13, max_width=30)
    ws_scan.column_dimensions["A"].width = 18
    ws_scan.column_dimensions["B"].width = 21
    ws_scan.column_dimensions["I"].width = 21

    # ================= SHEET 3: RINGKASAN =================
    ws_sum = wb.create_sheet("RINGKASAN")
    ws_sum.merge_cells("A1:E1")
    ws_sum["A1"] = "RINGKASAN HASIL VALIDASI — JnT AUTO DATA"
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = PatternFill("solid", fgColor="0F172A")
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 32

    ws_sum["A2"] = f"Waktu Proses: {result.processed_at.strftime('%Y-%m-%d %H:%M:%S')}"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws_sum["D2"] = f"Aturan STUCK: <= {safe_max} Aman | <= {warn_max} Perhatian | > {warn_max} STUCK"
    ws_sum["D2"].font = Font(name="Calibri", size=10, italic=True, color="475569")

    s = result.summary
    kpi_rows = [
        ("Metrik Utama", "Nilai"),
        ("Total Resi Unik (FIX DATA)", s.get("total_fix", 0)),
    ]
    if s.get("existing_source"):
        kpi_rows.append(("Baris Dipertahankan dari DATA FIKS Lama", s.get("existing_rows_kept", 0)))
        kpi_rows.append(("Baris Baru Ditambahkan", s.get("new_rows_added", 0)))
    kpi_rows.extend([
        ("Total Resi Scan Sampai", s.get("total_sampai", 0)),
        (f"Status Aman (<= {safe_max} hari)", s.get("aman", 0)),
        (f"Status Perhatian ({safe_max + 1}-{warn_max} hari)", s.get("perhatian", 0)),
        (f"Status STUCK (>= {warn_max + 1} hari)", s.get("stuck", 0)),
        ("Belum Scan Sampai", s.get("belum_scan", 0)),
        ("Total Nilai COD (Rp)", s.get("total_cod", 0)),
        ("Jumlah Sprinter Delivery", s.get("total_sprinter", 0)),
        ("Duplikat Raw Dibersihkan", s.get("delivery_dups_removed", 0) + s.get("sampai_dups_removed", 0)),
        ("Total Catatan Log Anomali", s.get("total_anomalies", 0)),
    ])

    r_ptr = 4
    ws_sum.cell(row=r_ptr, column=1, value=kpi_rows[0][0])
    ws_sum.cell(row=r_ptr, column=2, value=kpi_rows[0][1])
    _style_header_row(ws_sum, r_ptr, 2, fill_hex="1E3A5F")
    r_ptr += 1
    for label, val in kpi_rows[1:]:
        c1 = ws_sum.cell(row=r_ptr, column=1, value=label)
        c2 = ws_sum.cell(row=r_ptr, column=2, value=val)
        c1.font = body_font
        c2.font = bold_font
        c1.border = cell_border
        c2.border = cell_border
        c2.number_format = "#,##0"
        c2.alignment = Alignment(horizontal="right")
        r_ptr += 1

    # Table: Breakdown per Alasan Paket Bermasalah
    r_ptr += 1
    ws_sum.cell(row=r_ptr, column=1, value="Alasan Paket Bermasalah")
    ws_sum.cell(row=r_ptr, column=2, value="Jumlah Resi")
    ws_sum.cell(row=r_ptr, column=3, value="Persentase")
    ws_sum.cell(row=r_ptr, column=4, value="Total COD (Rp)")
    _style_header_row(ws_sum, r_ptr, 4, fill_hex="1E3A5F")
    r_ptr += 1
    for item in result.reason_stats:
        ws_sum.cell(row=r_ptr, column=1, value=item["alasan"]).font = body_font
        c_cnt = ws_sum.cell(row=r_ptr, column=2, value=item["jumlah"])
        c_pct = ws_sum.cell(row=r_ptr, column=3, value=item["persen"] / 100.0)
        c_cod = ws_sum.cell(row=r_ptr, column=4, value=item["cod"])
        c_cnt.number_format = "#,##0"
        c_pct.number_format = "0.0%"
        c_cod.number_format = "#,##0"
        for col_i in range(1, 5):
            cell = ws_sum.cell(row=r_ptr, column=col_i)
            cell.border = cell_border
            if col_i > 1:
                cell.font = body_font
                cell.alignment = Alignment(horizontal="right")
        r_ptr += 1

    # Table: Breakdown per Sprinter Delivery
    r_ptr += 1
    ws_sum.cell(row=r_ptr, column=1, value="Sprinter Delivery")
    ws_sum.cell(row=r_ptr, column=2, value="Total Paket Bermasalah")
    ws_sum.cell(row=r_ptr, column=3, value="Jumlah STUCK")
    ws_sum.cell(row=r_ptr, column=4, value="Total COD (Rp)")
    _style_header_row(ws_sum, r_ptr, 4, fill_hex="1E3A5F")
    r_ptr += 1
    for item in result.sprinter_stats:
        ws_sum.cell(row=r_ptr, column=1, value=item["sprinter"]).font = body_font
        c_cnt = ws_sum.cell(row=r_ptr, column=2, value=item["jumlah"])
        c_stk = ws_sum.cell(row=r_ptr, column=3, value=item["stuck"])
        c_cod = ws_sum.cell(row=r_ptr, column=4, value=item["cod"])
        c_cnt.number_format = "#,##0"
        c_stk.number_format = "#,##0"
        c_cod.number_format = "#,##0"
        for col_i in range(1, 5):
            cell = ws_sum.cell(row=r_ptr, column=col_i)
            cell.border = cell_border
            if col_i > 1:
                cell.font = body_font
                cell.alignment = Alignment(horizontal="right")
        r_ptr += 1

    ws_sum.column_dimensions["A"].width = 42
    ws_sum.column_dimensions["B"].width = 20
    ws_sum.column_dimensions["C"].width = 16
    ws_sum.column_dimensions["D"].width = 22
    ws_sum.column_dimensions["E"].width = 16

    # ================= SHEET 4: LOG ANOMALI =================
    ws_log = wb.create_sheet("LOG ANOMALI")
    log_headers = ["No", "Kategori Anomali", "No. Waybill / Nilai", "Sumber", "Detail Keterangan"]
    ws_log.append(log_headers)
    _style_header_row(ws_log, 1, len(log_headers), fill_hex="991B1B")

    for i, anom in enumerate(result.anomalies, start=1):
        row_idx = i + 1
        ws_log.append([i, anom.category, anom.value, anom.source, anom.detail])
        is_zebra = (row_idx % 2 == 1)
        for c in range(1, len(log_headers) + 1):
            cell = ws_log.cell(row=row_idx, column=c)
            cell.font = body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill
        ws_log.cell(row=row_idx, column=1).alignment = Alignment(horizontal="center")
        ws_log.cell(row=row_idx, column=3).number_format = "@"

    last_log_row = max(2, len(result.anomalies) + 1)
    ws_log.freeze_panes = "A2"
    ws_log.auto_filter.ref = f"A1:E{last_log_row}"
    ws_log.column_dimensions["A"].width = 7
    ws_log.column_dimensions["B"].width = 28
    ws_log.column_dimensions["C"].width = 26
    ws_log.column_dimensions["D"].width = 36
    ws_log.column_dimensions["E"].width = 58

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path


def export_stage1_batches_excel(res: Stage1Result, output_path: str) -> str:
    """Export cleaned Stage 1 waybills and ready-to-use batches (per 1000, 500 & 200) to Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BATCH SIAP CEK"

    thin = Side(style="thin", color="E5E7EB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="Calibri", size=10, color="111827")

    # Build headers: Col A = Semua Resi Valid, then Status Ter-update (1000), Scan Sampai (500), Delivery (200)
    headers = ["Resi Valid Unik"]
    for i in range(len(res.batches_status_terupdate)):
        headers.append(f"Status Ter-update Batch {i+1}")
    for i in range(len(res.batches_sampai)):
        headers.append(f"Scan Sampai Batch {i+1}")
    for i in range(len(res.batches_delivery)):
        headers.append(f"Delivery Batch {i+1}")

    ws.append(headers)
    _style_header_row(ws, 1, len(headers), fill_hex="0F172A")

    max_len = len(res.valid_waybills)
    for r_i in range(max_len):
        row = [res.valid_waybills[r_i]]
        for b in res.batches_status_terupdate:
            row.append(b[r_i] if r_i < len(b) else None)
        for b in res.batches_sampai:
            row.append(b[r_i] if r_i < len(b) else None)
        for b in res.batches_delivery:
            row.append(b[r_i] if r_i < len(b) else None)
        ws.append(row)
        excel_r = r_i + 2
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(row=excel_r, column=c_i)
            cell.font = body_font
            cell.border = border
            cell.number_format = "@"

    ws.freeze_panes = "A2"
    _autofit_columns(ws, min_width=18, max_width=24)

    # Sheet 2: Log Anomali Tahap 1
    ws_log = wb.create_sheet("LOG ANOMALI TAHAP 1")
    ws_log.append(["No", "Kategori", "Nilai", "Sumber", "Keterangan"])
    _style_header_row(ws_log, 1, 5, fill_hex="991B1B")
    for i, a in enumerate(res.anomalies, start=1):
        ws_log.append([i, a.category, a.value, a.source, a.detail])
        ws_log.cell(row=i + 1, column=3).number_format = "@"
    ws_log.freeze_panes = "A2"
    _autofit_columns(ws_log, min_width=14, max_width=50)

    wb.save(output_path)
    return output_path


# =============================================================================
# STAGE 3: PEMILAHAN STATUS TER-UPDATE (DP SCAN / STATION SCAN + FIX DATA)
# =============================================================================
STATUS_SORT_COLS = [
    "No. Waybill",
    "Station Scan",
    "Jenis Scan",
    "Waktu Scan",
    "Alasan Paket Bermasalah",
    "Sprinter Delivery",
    "STUCK",
    "Keterangan FIX DATA",
    "Status Cocok",
]


@dataclass
class StatusSortResult:
    status_files: List[Tuple[str, int]] = field(default_factory=list)
    fix_source_label: str = ""
    rows: List[Dict[str, Any]] = field(default_factory=list)
    matched_count: int = 0
    unmatched_count: int = 0
    station_counts: Dict[str, int] = field(default_factory=dict)
    jenis_scan_counts: Dict[str, int] = field(default_factory=dict)
    alasan_counts: Dict[str, int] = field(default_factory=dict)
    keterangan_counts: Dict[str, int] = field(default_factory=dict)
    crosstab: Dict[Tuple[str, str], int] = field(default_factory=dict)
    processed_at: datetime.datetime = field(default_factory=datetime.datetime.now)


def find_status_header_row(rows: List[Tuple[Any, ...]]) -> Optional[int]:
    """
    Locate the real header row index (0-based) in 'Pencarian Status Ter-update' exports.
    Those files often have Row 1 as a merged group header ('-', 'Scan Ter-update')
    and Row 2 (index 1) as the real column headers ('No. Waybill', ..., 'Station Scan', 'Jenis Scan').
    """
    for idx, row in enumerate(rows[:6]):
        norm = {_normalize_header(c) for c in row if c is not None and str(c).strip()}
        has_wb = ("no. waybill" in norm) or ("no waybill" in norm)
        has_station = ("station scan" in norm) or ("dp scan" in norm)
        has_jenis = ("jenis scan" in norm) or ("waktu scan" in norm)
        if has_wb and (has_station or has_jenis) and ("waktu sampai" not in norm):
            return idx
    return None


def detect_status_update_file(path: str) -> bool:
    """Return True if path is a 'Pencarian Status Ter-update' Excel/CSV file."""
    try:
        if path.lower().endswith(".csv"):
            rows = read_csv_rows(path)[:8]
        else:
            _, rows = read_excel_sheet_rows(path)
            rows = rows[:8]
        return find_status_header_row(rows) is not None
    except Exception:
        return False


def load_status_update_files(
    file_paths: List[str],
    config: dict,
) -> Tuple[List[Tuple[str, int]], Dict[str, Dict[str, Any]]]:
    """
    Load 1 or more 'Pencarian Status Ter-update' files and deduplicate by normalized
    No. Waybill keeping the latest Waktu Scan.
    """
    paths = expand_input_paths(file_paths)
    loaded_files: List[Tuple[str, int]] = []
    best: Dict[str, Tuple[Dict[str, Any], Tuple]] = {}

    for f_idx, fp in enumerate(paths):
        fname = os.path.basename(fp)
        if fp.lower().endswith(".csv"):
            rows = read_csv_rows(fp)
        else:
            _, rows = read_excel_sheet_rows(fp)

        hdr_idx = find_status_header_row(rows)
        if hdr_idx is None:
            continue

        headers = list(rows[hdr_idx])
        hmap = {_normalize_header(h): i for i, h in enumerate(headers) if h is not None and str(h).strip()}
        data_rows = rows[hdr_idx + 1:]
        cnt_in_file = 0

        for r_idx, row in enumerate(data_rows, start=hdr_idx + 2):
            if not any(c is not None and str(c).strip() != "" for c in row):
                continue
            wb_str = normalize_waybill(_get_col_value(row, hmap, "no. waybill", "no waybill"))
            if not wb_str:
                continue
            cnt_in_file += 1
            dt_scan = _parse_datetime(_get_col_value(row, hmap, "waktu scan"))
            rec = {
                "No. Waybill": wb_str,
                "Station Scan": str(
                    _get_col_value(row, hmap, "station scan", "dp scan") or ""
                ).strip() or "(Kosong)",
                "Jenis Scan": str(
                    _get_col_value(row, hmap, "jenis scan") or ""
                ).strip() or "(Kosong)",
                "Waktu Scan": dt_scan,
                "Discan Oleh": str(_get_col_value(row, hmap, "discan oleh") or "").strip(),
                "Alasan Status File": str(
                    _get_col_value(row, hmap, "alasan masalah/tinggal gudang", "alasan paket bermasalah") or ""
                ).strip(),
                "__source__": fname,
            }
            sort_key = (dt_scan or datetime.datetime.min, f_idx, r_idx)
            if wb_str not in best or sort_key >= best[wb_str][1]:
                best[wb_str] = (rec, sort_key)

        loaded_files.append((fname, cnt_in_file))

    records = {wb: pair[0] for wb, pair in best.items()}
    return loaded_files, records


def process_status_sorting(
    status_files: List[Tuple[str, int]],
    status_records: Dict[str, Dict[str, Any]],
    fix_records_map: Dict[str, Dict[str, Any]],
    fix_source_label: str,
    config: dict,
) -> StatusSortResult:
    """
    Join Pencarian Status Ter-update records (No. Waybill, Station Scan, Jenis Scan, Waktu Scan)
    with FIX DATA (Alasan Paket Bermasalah, Sprinter Delivery, STUCK, Keterangan).
    """
    res = StatusSortResult(
        status_files=list(status_files),
        fix_source_label=fix_source_label or "(Belum ada FIX DATA)",
    )
    today = datetime.date.today()
    safe_max = int(config.get("stuck_safe_max", 2))
    warn_max = int(config.get("stuck_warn_max", 4))

    st_cnt = Counter()
    js_cnt = Counter()
    al_cnt = Counter()
    kt_cnt = Counter()
    xtab = Counter()

    for wb_str in sorted(status_records.keys()):
        srec = status_records[wb_str]
        frec = fix_records_map.get(wb_str)

        if frec is not None:
            res.matched_count += 1
            alasan = str(frec.get("Alasan Paket Bermasalah") or srec.get("Alasan Status File") or "(Kosong)").strip()
            sprinter = str(frec.get("Sprinter Delivery") or "").strip()
            stuck_val = frec.get("STUCK")
            if stuck_val is None and frec.get("SCAN SAMPAI") is not None:
                dt_sc = frec["SCAN SAMPAI"]
                if hasattr(dt_sc, "date"):
                    stuck_val = (today - dt_sc.date()).days + 1
            ket = str(frec.get("KETERANGAN") or frec.get("KETERANGAN_MANUAL") or "").strip()
            if not ket:
                if stuck_val is None:
                    ket = "Belum Scan Sampai"
                elif stuck_val <= safe_max:
                    ket = "Aman"
                elif stuck_val <= warn_max:
                    ket = "Perhatian"
                else:
                    ket = "STUCK"
            match_status = "Cocok FIX DATA"
        else:
            res.unmatched_count += 1
            alasan = str(srec.get("Alasan Status File") or "(Tidak di FIX DATA)").strip()
            sprinter = ""
            stuck_val = None
            ket = "(Tidak di FIX DATA)"
            match_status = "Tidak Ada di FIX DATA"

        station = srec["Station Scan"]
        jenis = srec["Jenis Scan"]

        row_out = {
            "No. Waybill": wb_str,
            "Station Scan": station,
            "Jenis Scan": jenis,
            "Waktu Scan": srec["Waktu Scan"],
            "Alasan Paket Bermasalah": alasan,
            "Sprinter Delivery": sprinter,
            "STUCK": stuck_val,
            "Keterangan FIX DATA": ket,
            "Status Cocok": match_status,
        }
        res.rows.append(row_out)

        st_cnt[station] += 1
        js_cnt[jenis] += 1
        al_cnt[alasan] += 1
        kt_cnt[ket] += 1
        xtab[(station, ket)] += 1

    res.station_counts = dict(st_cnt.most_common())
    res.jenis_scan_counts = dict(js_cnt.most_common())
    res.alasan_counts = dict(al_cnt.most_common())
    res.keterangan_counts = dict(kt_cnt.most_common())
    res.crosstab = dict(xtab)
    return res


def _safe_excel_sheet_name(name: str, used_names: set) -> str:
    """Sanitize a string into a valid unique Excel sheet name (<= 31 chars, no invalid chars)."""
    cleaned = re.sub(r'[:\\/?*\[\]]+', "_", str(name or "KOSONG").strip())
    cleaned = cleaned.strip("'") or "KOSONG"
    base = cleaned[:31]
    candidate = base
    n = 2
    while candidate.lower() in used_names:
        suffix = f"_{n}"
        candidate = base[: 31 - len(suffix)] + suffix
        n += 1
    used_names.add(candidate.lower())
    return candidate


def _write_status_table_sheet(ws, rows: List[Dict[str, Any]], fill_hex: str = "0F172A"):
    thin = Side(style="thin", color="E5E7EB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="Calibri", size=10, color="111827")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")

    ws.append(STATUS_SORT_COLS)
    _style_header_row(ws, 1, len(STATUS_SORT_COLS), fill_hex=fill_hex)

    for idx, rec in enumerate(rows, start=2):
        ws.append([rec.get(c, "") for c in STATUS_SORT_COLS])
        is_zebra = (idx % 2 == 1)
        for c_i in range(1, len(STATUS_SORT_COLS) + 1):
            cell = ws.cell(row=idx, column=c_i)
            cell.font = body_font
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill
        ws.cell(row=idx, column=1).number_format = "@"
        ws.cell(row=idx, column=4).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(row=idx, column=7).number_format = "0"
        ws.cell(row=idx, column=7).alignment = Alignment(horizontal="center")
        ws.cell(row=idx, column=9).alignment = Alignment(horizontal="center")

    last_r = max(2, len(rows) + 1)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(STATUS_SORT_COLS))}{last_r}"
    widths = {1: 18, 2: 20, 3: 24, 4: 21, 5: 36, 6: 24, 7: 10, 8: 30, 9: 22}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def export_status_sort_excel(
    filtered_rows: List[Dict[str, Any]],
    output_path: str,
    split_mode: str = "filtered_single",
    source_info: str = "",
) -> str:
    """
    Export sorted/filtered Status Ter-update + FIX DATA results to Excel.
    split_mode:
      - 'filtered_single': Sheet 'HASIL PEMILAHAN' + Sheet 'RINGKASAN' (cross-tab)
      - 'split_station':   Sheet 'RINGKASAN' + 1 sheet per Station Scan (e.g. PATIH_RUMBIH, SMQ_GATEWAY)
      - 'split_keterangan':Sheet 'RINGKASAN' + 1 sheet per Keterangan FIX DATA
    """
    wb = openpyxl.Workbook()
    used_names = set()

    # Always create RINGKASAN cross-tab sheet
    thin = Side(style="thin", color="E5E7EB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="Calibri", size=10, color="111827")
    bold_font = Font(name="Calibri", size=10, bold=True, color="111827")

    if split_mode == "filtered_single":
        ws_data = wb.active
        ws_data.title = _safe_excel_sheet_name("HASIL PEMILAHAN", used_names)
        _write_status_table_sheet(ws_data, filtered_rows, fill_hex="0F172A")
        ws_sum = wb.create_sheet(_safe_excel_sheet_name("RINGKASAN", used_names))
    else:
        ws_sum = wb.active
        ws_sum.title = _safe_excel_sheet_name("RINGKASAN", used_names)

    # Populate RINGKASAN cross-tab (Station Scan x Keterangan FIX DATA)
    ws_sum.merge_cells("A1:E1")
    ws_sum["A1"] = "RINGKASAN PEMILAHAN STATUS TER-UPDATE & FIX DATA"
    ws_sum["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = PatternFill("solid", fgColor="0F172A")
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    ws_sum["A2"] = f"Total Data Hasil Filter: {len(filtered_rows):,} resi  |  {source_info}"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")

    # Cross-tab matrix: rows = Station Scan, cols = Keterangan FIX DATA
    stations = sorted({r["Station Scan"] for r in filtered_rows})
    kets = sorted({r["Keterangan FIX DATA"] for r in filtered_rows})
    xtab = Counter((r["Station Scan"], r["Keterangan FIX DATA"]) for r in filtered_rows)

    r_ptr = 4
    hdr_matrix = ["Station Scan (DP Scan)"] + kets + ["TOTAL"]
    for c_i, h in enumerate(hdr_matrix, start=1):
        ws_sum.cell(row=r_ptr, column=c_i, value=h)
    _style_header_row(ws_sum, r_ptr, len(hdr_matrix), fill_hex="1E3A5F")
    r_ptr += 1

    col_totals = Counter()
    for st in stations:
        ws_sum.cell(row=r_ptr, column=1, value=st).font = bold_font
        ws_sum.cell(row=r_ptr, column=1).border = border
        row_tot = 0
        for k_i, k in enumerate(kets, start=2):
            v = xtab[(st, k)]
            row_tot += v
            col_totals[k] += v
            c = ws_sum.cell(row=r_ptr, column=k_i, value=v)
            c.font = body_font
            c.border = border
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="right")
        ct = ws_sum.cell(row=r_ptr, column=len(hdr_matrix), value=row_tot)
        ct.font = bold_font
        ct.border = border
        ct.number_format = "#,##0"
        ct.alignment = Alignment(horizontal="right")
        r_ptr += 1

    # Grand total row
    ws_sum.cell(row=r_ptr, column=1, value="GRAND TOTAL").font = bold_font
    ws_sum.cell(row=r_ptr, column=1).border = border
    ws_sum.cell(row=r_ptr, column=1).fill = PatternFill("solid", fgColor="E2E8F0")
    for k_i, k in enumerate(kets, start=2):
        c = ws_sum.cell(row=r_ptr, column=k_i, value=col_totals[k])
        c.font = bold_font
        c.border = border
        c.fill = PatternFill("solid", fgColor="E2E8F0")
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="right")
    cg = ws_sum.cell(row=r_ptr, column=len(hdr_matrix), value=len(filtered_rows))
    cg.font = bold_font
    cg.border = border
    cg.fill = PatternFill("solid", fgColor="E2E8F0")
    cg.number_format = "#,##0"
    cg.alignment = Alignment(horizontal="right")

    # Table 2: Breakdown per Jenis Scan
    r_ptr += 2
    ws_sum.cell(row=r_ptr, column=1, value="Station Scan")
    ws_sum.cell(row=r_ptr, column=2, value="Jenis Scan")
    ws_sum.cell(row=r_ptr, column=3, value="Jumlah Resi")
    _style_header_row(ws_sum, r_ptr, 3, fill_hex="0F766E")
    r_ptr += 1
    st_js = Counter((r["Station Scan"], r["Jenis Scan"]) for r in filtered_rows)
    for (st, js), cnt in st_js.most_common():
        ws_sum.cell(row=r_ptr, column=1, value=st).font = body_font
        ws_sum.cell(row=r_ptr, column=2, value=js).font = body_font
        c3 = ws_sum.cell(row=r_ptr, column=3, value=cnt)
        c3.font = bold_font
        c3.number_format = "#,##0"
        c3.alignment = Alignment(horizontal="right")
        for ci in range(1, 4):
            ws_sum.cell(row=r_ptr, column=ci).border = border
        r_ptr += 1

    _autofit_columns(ws_sum, min_width=16, max_width=36)

    # Split sheets if requested
    if split_mode == "split_station":
        grouped = defaultdict(list)
        for r in filtered_rows:
            grouped[r["Station Scan"]].append(r)
        for st_name, grp_rows in sorted(grouped.items(), key=lambda kv: (-len(kv[1]), kv[0])):
            ws_s = wb.create_sheet(_safe_excel_sheet_name(st_name, used_names))
            _write_status_table_sheet(ws_s, grp_rows, fill_hex="1E3A5F")
    elif split_mode == "split_keterangan":
        grouped = defaultdict(list)
        for r in filtered_rows:
            grouped[r["Keterangan FIX DATA"]].append(r)
        for k_name, grp_rows in sorted(grouped.items(), key=lambda kv: (-len(kv[1]), kv[0])):
            ws_k = wb.create_sheet(_safe_excel_sheet_name(k_name, used_names))
            _write_status_table_sheet(ws_k, grp_rows, fill_hex="0F766E")

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path


def create_temp_preview_path(prefix: str = "PREVIEW") -> str:
    """
    Create a timestamped temporary .xlsx path inside %TEMP%\\JnTAutoData_preview
    for 1-click direct Excel preview (auto-cleans preview files older than 24h).
    """
    preview_dir = os.path.join(tempfile.gettempdir(), "JnTAutoData_preview")
    os.makedirs(preview_dir, exist_ok=True)
    now = time.time()
    try:
        for fn in os.listdir(preview_dir):
            fp = os.path.join(preview_dir, fn)
            if os.path.isfile(fp) and (now - os.path.getmtime(fp)) > 86400:
                try:
                    os.remove(fp)
                except Exception:
                    pass
    except Exception:
        pass
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(preview_dir, f"{prefix}_{stamp}.xlsx")
