# ============================================================
# Glass PI Verification System - Exact Formatted Excel Reader
# ============================================================

from __future__ import annotations

import io
import re
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd

HEADER_SCAN_LIMIT = 200
HEADER_REMOVE_PATTERN = r"[^A-Z0-9]"

KEYWORDS = {
    "CODE": ["CODE"],
    "WIDTH": [
        ["GL", "W"], ["GLS", "W"], ["GLASS", "W"],
        ["GL", "WIDTH"], ["GLS", "WIDTH"], ["GLASS", "WIDTH"],
        ["S", "GLS", "W"], ["SGLS", "W"], ["S", "GL", "W"],
    ],
    "HEIGHT": [
        ["GL", "H"], ["GLS", "H"], ["GLASS", "H"],
        ["GL", "HEIGHT"], ["GLS", "HEIGHT"], ["GLASS", "HEIGHT"],
        ["S", "GLS", "H"], ["SGLS", "H"], ["S", "GL", "H"],
    ],
    "QTY": ["QTY"],
    "GLASS": [["GLASS"], ["DESP"]],
}


@dataclass(slots=True)
class HeaderInfo:
    row_index: int
    code_col: Optional[int] = None
    width_col: Optional[int] = None
    height_col: Optional[int] = None
    qty_col: Optional[int] = None
    glass_col: Optional[int] = None
    columns: Dict[str, Optional[int]] = field(default_factory=dict)


@dataclass(slots=True)
class HeaderBlock:
    header: HeaderInfo
    start_row: int
    end_row: int


@dataclass(slots=True)
class GlassRecord:
    WindowCode: str
    Width: int
    Height: int
    Qty: int
    GlassType: str
    SourceFile: str
    SheetName: str


def normalize_header(text: Any) -> str:
    if pd.isna(text):
        return ""
    text = str(text).upper().strip()
    return re.sub(HEADER_REMOVE_PATTERN, "", text)


def normalize_header_row(row: pd.Series) -> List[str]:
    return [normalize_header(val) for val in row.tolist()]


def contains_keywords(text: str, keyword_groups: List[Any]) -> bool:
    if not text:
        return False
    text = normalize_header(text)
    text = re.sub(r"[^A-Z0-9]", "", text)

    for group in keyword_groups:
        if isinstance(group, str):
            group = [group]
        matched = True
        for keyword in group:
            key = re.sub(r"[^A-Z0-9]", "", normalize_header(keyword))
            if key not in text:
                matched = False
                break
        if matched:
            return True
    return False


def detect_column(header_row: List[str], keyword_groups: List[Any]) -> Optional[int]:
    for index, value in enumerate(header_row):
        text = normalize_header(value)
        text = re.sub(r"[^A-Z0-9]", "", text)
        text = (
            text.replace("GLASS", "GL")
            .replace("GLAZING", "GL")
            .replace("SGLS", "GLS")
            .replace("SGL", "GL")
            .replace("GLS.", "GLS")
        )
        for group in keyword_groups:
            if isinstance(group, str):
                group = [group]
            matched = True
            for keyword in group:
                key = re.sub(r"[^A-Z0-9]", "", normalize_header(keyword))
                if key not in text:
                    matched = False
                    break
            if matched:
                return index
    return None


def detect_header_columns(header_row: pd.Series) -> Dict[str, Optional[int]]:
    normalized = normalize_header_row(header_row)
    columns = {
        "code": detect_column(normalized, KEYWORDS["CODE"]),
        "width": detect_column(normalized, KEYWORDS["WIDTH"]),
        "height": detect_column(normalized, KEYWORDS["HEIGHT"]),
        "qty": detect_column(normalized, KEYWORDS["QTY"]),
        "glass": detect_column(normalized, KEYWORDS["GLASS"]),
    }

    if columns["width"] is None:
        for kw in [["S", "GLS", "W"], ["S", "GL", "W"], ["GLS", "W"], ["GL", "W"], ["FWIDTH"], ["SWIDTH"]]:
            col = detect_column(normalized, kw)
            if col is not None:
                columns["width"] = col
                break

    if columns["height"] is None:
        for kw in [["S", "GLS", "H"], ["S", "GL", "H"], ["GLS", "H"], ["GL", "H"], ["FHEIGHT"], ["SHEIGHT"]]:
            col = detect_column(normalized, kw)
            if col is not None:
                columns["height"] = col
                break

    return columns


def is_business_header(row: pd.Series) -> bool:
    normalized = normalize_header_row(row)
    has_code, has_dim, has_qty = False, False, False

    for value in normalized:
        if contains_keywords(value, KEYWORDS["CODE"]):
            has_code = True
        if contains_keywords(value, KEYWORDS["WIDTH"]) or contains_keywords(value, KEYWORDS["HEIGHT"]):
            has_dim = True
        if contains_keywords(value, KEYWORDS["QTY"]):
            has_qty = True

    return has_code and has_dim and has_qty


def find_header_blocks(dataframe: pd.DataFrame) -> List[HeaderInfo]:
    headers: List[HeaderInfo] = []
    rows = min(len(dataframe), HEADER_SCAN_LIMIT)

    for row_number in range(rows):
        row = dataframe.iloc[row_number]
        if not is_business_header(row):
            continue

        columns = detect_header_columns(row)
        header = HeaderInfo(
            row_index=row_number,
            code_col=columns["code"],
            width_col=columns["width"],
            height_col=columns["height"],
            qty_col=columns["qty"],
            glass_col=columns["glass"],
            columns=columns,
        )
        headers.append(header)

    return headers


def build_header_blocks(dataframe: pd.DataFrame, headers: List[HeaderInfo]) -> List[HeaderBlock]:
    blocks: List[HeaderBlock] = []
    if not headers:
        return blocks

    headers = sorted(headers, key=lambda h: h.row_index)
    for i, header in enumerate(headers):
        start = header.row_index + 1
        end = len(dataframe) - 1 if i == len(headers) - 1 else headers[i + 1].row_index - 1
        blocks.append(HeaderBlock(header=header, start_row=start, end_row=end))

    return blocks


def score_business_sheet(df: pd.DataFrame) -> int:
    score = 0
    scan_rows = min(len(df), HEADER_SCAN_LIMIT)

    for r in range(scan_rows):
        row = normalize_header_row(df.iloc[r])
        text = " ".join(row)
        if "CODE" in text:
            score += 5
        if "QTY" in text:
            score += 8
        if "GLASS" in text:
            score += 8
        if re.search(r"\bGL.*W\b", text):
            score += 10
        if re.search(r"\bGL.*H\b", text):
            score += 10

    return score


def find_business_sheets(workbook: Dict[str, pd.DataFrame]) -> List[Tuple[str, pd.DataFrame]]:
    business_sheets = []
    threshold = 20

    for sheet_name, df in workbook.items():
        score = score_business_sheet(df)
        if score >= threshold or find_header_blocks(df):
            business_sheets.append((sheet_name, df))

    return business_sheets


def safe_exact_integer(value: Any) -> Optional[int]:
    if pd.isna(value) or value is None:
        return None

    val_str = str(value).strip()
    clean_num = re.sub(r"[^\d.]", "", val_str)
    if not clean_num:
        return None

    try:
        val_float = float(clean_num)
        if val_float <= 0:
            return None
        return int(val_float + 0.5)
    except Exception:
        return None


def build_window_code(row: pd.Series, header: HeaderInfo) -> Optional[str]:
    if header.code_col is None or header.code_col >= len(row):
        return None

    val = row.iloc[header.code_col]
    if pd.isna(val) or str(val).strip() == "" or str(val).lower() == "nan":
        return None

    code = re.sub(r"\.0$", "", str(val).strip())
    code = re.sub(r"\s+", " ", code).strip()

    next_col = header.code_col + 1
    other_cols = {header.width_col, header.height_col, header.qty_col, header.glass_col}

    if next_col < len(row) and next_col not in other_cols:
        next_val = row.iloc[next_col]
        if not pd.isna(next_val):
            next_str = str(next_val).strip()
            next_str = re.sub(r"\.0$", "", next_str)
            if next_str and next_str.lower() != "nan" and not next_str.replace(".", "", 1).isdigit():
                code = f"{code} {next_str}"

    return re.sub(r"\s+", " ", code).strip()


def is_valid_glass_text(cell_str: str) -> bool:
    text_upper = cell_str.upper().strip()
    if "FROSTED" in text_upper:
        return "TOUGHENED" in text_upper or "TGH" in text_upper
    return True


def extract_smart_glass_from_row(row: pd.Series, skip_cols: List[int]) -> Optional[str]:
    glass_keywords = ["LAMINATED", "TOUGHENED", "DGU", "SGU", "CLEAR", "TGH", "LAM", "PVB", "GLASS", "MM"]

    for idx in reversed(range(len(row))):
        if idx in skip_cols:
            continue
        cell = row.iloc[idx]
        if pd.isna(cell):
            continue

        cell_str = str(cell).strip()
        cell_upper = cell_str.upper()

        if cell_str.replace(".", "", 1).isdigit():
            continue
        if any(h in cell_upper for h in ["HANDLE", "LOCK", "COLOR", "FRAME", "CODE", "QTY", "WIDTH", "HEIGHT"]):
            continue
        if not is_valid_glass_text(cell_str):
            continue
        if any(kw in cell_upper for kw in glass_keywords) or "FROSTED TOUGHENED" in cell_upper:
            return re.sub(r"\s+", " ", cell_str).strip()

    return None


def is_invalid_frosted_row(row: pd.Series) -> bool:
    row_str = " ".join([str(val).upper() for val in row.values if not pd.isna(val)])
    if "FROSTED" in row_str:
        if "TOUGHENED" not in row_str and "TGH" not in row_str:
            return True
    return False


def parse_header_block(dataframe: pd.DataFrame, block: HeaderBlock, source_file: str, sheet_name: str) -> List[GlassRecord]:
    records: List[GlassRecord] = []
    last_seen_window: Optional[str] = None
    last_seen_glass: Optional[str] = None
    skip_cols = [c for c in [block.header.width_col, block.header.height_col, block.header.qty_col, block.header.code_col] if c is not None]

    for row_no in range(block.start_row, block.end_row + 1):
        row = dataframe.iloc[row_no]
        if is_invalid_frosted_row(row):
            continue

        window_code = build_window_code(row, block.header)
        if window_code:
            last_seen_window = window_code

        g_str = None
        if block.header.glass_col is not None and block.header.glass_col < len(row):
            g_val = row.iloc[block.header.glass_col]
            if not pd.isna(g_val) and str(g_val).strip():
                temp_str = str(g_val).strip()
                if not temp_str.replace(".", "", 1).isdigit() and temp_str.upper() not in ["GLASS", "DESCRIPTION", "DESP", "SPECIFICATION", "REMARKS", "NAN"]:
                    g_str = temp_str

        if not g_str:
            g_str = extract_smart_glass_from_row(row, skip_cols)
        if g_str:
            last_seen_glass = g_str

        width = safe_exact_integer(row.iloc[block.header.width_col]) if block.header.width_col is not None and block.header.width_col < len(row) else None
        height = safe_exact_integer(row.iloc[block.header.height_col]) if block.header.height_col is not None and block.header.height_col < len(row) else None
        qty = safe_exact_integer(row.iloc[block.header.qty_col]) if block.header.qty_col is not None and block.header.qty_col < len(row) else None

        if width is None or height is None or qty is None or not last_seen_window:
            continue

        records.append(
            GlassRecord(
                WindowCode=str(last_seen_window),
                Width=int(width),
                Height=int(height),
                Qty=int(qty),
                GlassType=str(last_seen_glass or "NOT SPECIFIED").strip(),
                SourceFile=str(source_file),
                SheetName=str(sheet_name),
            )
        )

    return records


def parse_business_sheet(dataframe: pd.DataFrame, source_file: str, sheet_name: str) -> List[GlassRecord]:
    headers = find_header_blocks(dataframe)
    blocks = build_header_blocks(dataframe, headers)
    all_records: List[GlassRecord] = []
    for block in blocks:
        all_records.extend(parse_header_block(dataframe, block, source_file, sheet_name))
    return all_records


def load_excel_with_calculated_values(file_obj) -> Dict[str, pd.DataFrame]:
    if hasattr(file_obj, "read"):
        if hasattr(file_obj, "seek"):
            try:
                file_obj.seek(0)
            except Exception:
                pass
        raw = file_obj.read()
        file_bytes = io.BytesIO(raw)
        if hasattr(file_obj, "seek"):
            try:
                file_obj.seek(0)
            except Exception:
                pass
    else:
        file_bytes = file_obj

    wb = openpyxl.load_workbook(file_bytes, data_only=True)
    workbook_dict = {}

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        data_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        if not data_rows:
            continue
        workbook_dict[sheet_name] = pd.DataFrame(data_rows)

    return workbook_dict


def _extract_client_initials(source_file: str) -> str:
    base = re.sub(r"\.(xlsx|xls)$", "", str(source_file or ""), flags=re.IGNORECASE)
    client_part = base.split("--", 1)[0].strip()

    # Comma nantar cha bhag ignore kara (e.g. "Mr. RAM KAPOOR, pune" -> "Mr. RAM KAPOOR")
    client_part = client_part.split(",", 1)[0].strip()

    # Titles (MR., MRS., MS., DR., SHRI, SMT) space aso kiwa naso kadha
    title_pattern = re.compile(
        r"^(?:MR|MRS|MS|MISS|DR|PROF|SHRI|SMT)\.?\s*(?:&\s*)?",
        flags=re.IGNORECASE,
    )
    while True:
        updated = title_pattern.sub("", client_part).strip()
        if updated == client_part:
            break
        client_part = updated

    # Fakt pahila word (initial word) ghyaycha ani tyache first letter
    match = re.search(r"[A-Za-z]+", client_part)
    if not match:
        return ""
    return match.group(0)[0].upper()


def _format_boq_window_code(raw_ref: str, source_file: str) -> str:
    cleaned = re.sub(r"\s+", " ", str(raw_ref or "")).strip()
    match = re.match(r"^SO[-–—]?\d+[#/_-]\d+\s+([A-Za-z0-9-]+)$", cleaned, flags=re.IGNORECASE)
    if match:
        code_part = match.group(1).upper()
    elif " " in cleaned:
        code_part = cleaned.split(" ", 1)[1].strip().upper()
    else:
        code_part = cleaned.upper()

    initials = _extract_client_initials(source_file)
    return f"{initials} {code_part}".strip() if initials else code_part


def _is_boq_glazings_sheet(df: pd.DataFrame, sheet_name: str) -> bool:
    if sheet_name.strip().lower() == "rpt_gl_cs":
        return True
    scan_rows = min(len(df), 25)
    for r in range(scan_rows):
        row_text = " ".join(str(v).upper() for v in df.iloc[r].tolist() if not pd.isna(v))
        if "GLAZINGS BOQ" in row_text or ("GLAZINGS TYPE" in row_text and "DESIGN REF" in row_text):
            return True
    return False


def _parse_boq_glazings_sheet(df: pd.DataFrame, source_file: str, sheet_name: str) -> List[GlassRecord]:
    records: List[GlassRecord] = []
    header_row_idx: Optional[int] = None
    col_map: Dict[str, Optional[int]] = {"glazing": None, "ref": None, "width": None, "height": None, "qty": None}

    for r in range(min(len(df), 40)):
        row_norm = [re.sub(r"[^A-Z0-9]", "", str(v).upper()) if not pd.isna(v) else "" for v in df.iloc[r].tolist()]
        joined_norm = " ".join(row_norm)
        if "DESIGNREF" in joined_norm and ("GLAZINGSTYPE" in joined_norm or "GLAZINGTYPE" in joined_norm or "WIDTH" in joined_norm):
            header_row_idx = r
            for idx, text in enumerate(row_norm):
                if "GLAZING" in text and "TYPE" in text:
                    col_map["glazing"] = idx
                elif text == "DESIGNREF":
                    col_map["ref"] = idx
                elif "WIDTH" in text:
                    col_map["width"] = idx
                elif "HEIGHT" in text:
                    col_map["height"] = idx
                elif text == "QTY":
                    col_map["qty"] = idx
            break

    if header_row_idx is None:
        return records

    current_glazing_type = ""
    for r in range(header_row_idx + 1, len(df)):
        row = df.iloc[r]
        row_joined = " ".join(str(v).upper() for v in row.tolist() if not pd.isna(v))
        if any(k in row_joined for k in ("SUB-TOTAL", "SUBTOTAL", "TOTAL AREA", "GRAND TOTAL")):
            continue

        if col_map["glazing"] is not None and col_map["glazing"] < len(row):
            g_val = row.iloc[col_map["glazing"]]
            if not pd.isna(g_val) and str(g_val).strip():
                current_glazing_type = re.sub(r"\s+", " ", str(g_val)).strip()

        if col_map["ref"] is None or col_map["ref"] >= len(row):
            continue
        ref_val = row.iloc[col_map["ref"]]
        if pd.isna(ref_val) or not str(ref_val).strip():
            continue

        raw_ref = re.sub(r"\s+", " ", str(ref_val)).strip()
        if raw_ref.upper() in ("DESIGN REF", "RECTANGULAR GLASS DETAILS"):
            continue
        if current_glazing_type and not is_valid_glass_text(current_glazing_type):
            continue

        width = safe_exact_integer(row.iloc[col_map["width"]]) if col_map["width"] is not None and col_map["width"] < len(row) else None
        height = safe_exact_integer(row.iloc[col_map["height"]]) if col_map["height"] is not None and col_map["height"] < len(row) else None
        qty = safe_exact_integer(row.iloc[col_map["qty"]]) if col_map["qty"] is not None and col_map["qty"] < len(row) else None
        if width is None or height is None:
            continue
        if qty is None:
            qty = 1

        formatted_code = _format_boq_window_code(raw_ref, source_file)

        records.append(
            GlassRecord(
                WindowCode=formatted_code,
                Width=int(width),
                Height=int(height),
                Qty=int(qty),
                GlassType=re.sub(r"\s+", " ", current_glazing_type).strip() or "NOT SPECIFIED",
                SourceFile=str(source_file),
                SheetName=str(sheet_name),
            )
        )

    return records


def process_uploaded_files(uploaded_files: list, errors: Optional[List[str]] = None) -> pd.DataFrame:
    all_records: List[GlassRecord] = []

    for file in uploaded_files:
        file_name = getattr(file, "name", "uploaded_file.xlsx")
        try:
            workbook_dict = load_excel_with_calculated_values(file)
            if not workbook_dict:
                if errors is not None:
                    errors.append(f"{file_name}: No non-empty sheets found.")
                continue

            boq_sheets = {name for name, df in workbook_dict.items() if _is_boq_glazings_sheet(df, name)}
            file_rows = 0

            for sheet_name, df in workbook_dict.items():
                if sheet_name in boq_sheets:
                    parsed = _parse_boq_glazings_sheet(df, file_name, sheet_name)
                else:
                    business_sheets = find_business_sheets({sheet_name: df})
                    parsed = []
                    for b_sheet, b_df in business_sheets:
                        parsed.extend(parse_business_sheet(b_df, file_name, b_sheet))
                all_records.extend(parsed)
                file_rows += len(parsed)

            if file_rows == 0 and errors is not None:
                errors.append(f"{file_name}: 0 rows extracted (sheets={list(workbook_dict.keys())}).")
        except Exception as e:
            msg = f"{file_name}: {type(e).__name__}: {e}"
            print(f"Error processing {msg}")
            if errors is not None:
                errors.append(msg)

    if not all_records:
        return pd.DataFrame(columns=["WindowCode", "Width", "Height", "Qty", "GlassType", "SourceFile", "SheetName"])

    return pd.DataFrame([asdict(r) for r in all_records])
