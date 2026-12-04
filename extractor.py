import io
import json
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import column_index_from_string
from PIL import Image as PILImage
 
DEFAULT_MAPPINGS: Dict[str, Any] = {
    "shape": {},
    "stone": {},
    "category": {},
    "metal": [],
}
 
SIMPLE_SECTIONS = ("shape", "stone", "category")
ALL_SECTIONS = ("shape", "stone", "category", "metal")
 
# Update if File A's Column O maps to a specific column letter in File B, or File B uses a named sheet
TARGET_SHEET_NAME: Optional[str] = "COST SHEET"
COL_O_TARGET_LETTER: Optional[str] = None
 
CENTRE_START_ROW = 34
SIDE_START_ROW = 40
METAL_START_ROW = 18
FINDING_START_ROW = 26
 
 
@dataclass
class ExtractedImage:
    image_bytes: bytes
    filename: str
    source_type: str
    row: int
    col: int
 
 
@dataclass
class StyleRecord:
    header_row: int
    style_row: int
    style_no: str
    col_d: Any
    col_e: Any
    col_f: Any
    category_raw: Any
    diamond_row_count: int
    metal_finding_row_count: int
    end_row: int
    centre_stones: List[Dict[str, Any]] = field(default_factory=list)
    side_stones: List[Dict[str, Any]] = field(default_factory=list)
    metal_rows: List[Dict[str, Any]] = field(default_factory=list)
    finding_rows: List[Dict[str, Any]] = field(default_factory=list)
    images: List[ExtractedImage] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
 
 
def _clean_metal_entries(raw_metal: Any) -> List[Dict[str, str]]:
    cleaned: List[Dict[str, str]] = []
    if isinstance(raw_metal, list):
        for item in raw_metal:
            if not isinstance(item, dict):
                continue
            h_val = str(item.get("Column H") or "").strip()
            i_val = str(item.get("Column I") or "").strip()
            t_val = str(item.get("Target Option") or "").strip()
            if h_val or i_val:
                cleaned.append({
                    "Column H": h_val,
                    "Column I": i_val,
                    "Target Option": t_val,
                })
    elif isinstance(raw_metal, dict):
        # Backwards compatibility if old dict format exists in mappings.json
        for k, v in raw_metal.items():
            key_str = str(k).strip()
            val_str = str(v).strip()
            if key_str:
                parts = key_str.split(maxsplit=1)
                h_part = parts[0]
                i_part = parts[1] if len(parts) > 1 else ""
                cleaned.append({
                    "Column H": h_part,
                    "Column I": i_part,
                    "Target Option": val_str,
                })
    return cleaned
 
 
def load_mappings(path: Path) -> Dict[str, Any]:
    path = Path(path)
    if not path.exists():
        save_mappings(path, DEFAULT_MAPPINGS)
        return {
            "shape": {},
            "stone": {},
            "category": {},
            "metal": [],
        }
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        data = {}
 
    result: Dict[str, Any] = {}
    for section in SIMPLE_SECTIONS:
        raw = data.get(section, {})
        result[section] = (
            {str(k).strip(): str(v).strip() for k, v in raw.items() if str(k).strip()}
            if isinstance(raw, dict)
            else {}
        )
    result["metal"] = _clean_metal_entries(data.get("metal", []))
    return result
 
 
def save_mappings(path: Path, mappings: Dict[str, Any]) -> None:
    path = Path(path)
    cleaned: Dict[str, Any] = {}
    for section in SIMPLE_SECTIONS:
        raw = mappings.get(section, {})
        cleaned[section] = (
            {str(k).strip(): str(v).strip() for k, v in raw.items() if str(k).strip()}
            if isinstance(raw, dict)
            else {}
        )
    cleaned["metal"] = _clean_metal_entries(mappings.get("metal", []))
    path.write_text(json.dumps(cleaned, indent=2, ensure_ascii=False), encoding="utf-8")
 
 
def rows_to_section(rows: List[Dict[str, str]]) -> Dict[str, str]:
    result: Dict[str, str] = {}
    for r in rows or []:
        src = str(r.get("Source Value") or "").strip()
        tgt = str(r.get("Target Option") or "").strip()
        if src:
            result[src] = tgt
    return result
 
 
def section_to_rows(mappings: Dict[str, Any], section: str) -> List[Dict[str, str]]:
    sec = mappings.get(section, {})
    if not isinstance(sec, dict):
        return []
    return [{"Source Value": k, "Target Option": v} for k, v in sec.items()]
 
 
def lookup_mapped_value(mapping_dict: Dict[str, str], raw_value: Any) -> str:
    if raw_value is None:
        return ""
    s = str(raw_value).strip()
    if not s:
        return ""
    if s in mapping_dict:
        return mapping_dict[s]
    lower_map = {k.lower(): v for k, v in mapping_dict.items()}
    return lower_map.get(s.lower(), "")
 
 
def lookup_metal_by_pair(metal_map: Any, col_h_val: Any, col_i_val: Any) -> str:
    h_str = "" if col_h_val is None else str(col_h_val).strip()
    i_str = "" if col_i_val is None else str(col_i_val).strip()
    if not h_str and not i_str:
        return ""
 
    entries = metal_map if isinstance(metal_map, list) else []
 
    # Exact match on both Column H and Column I
    for entry in entries:
        eh = str(entry.get("Column H") or "").strip()
        ei = str(entry.get("Column I") or "").strip()
        et = str(entry.get("Target Option") or "").strip()
        if eh.lower() == h_str.lower() and ei.lower() == i_str.lower():
            return et
 
    # Fallback match on Column H when Column I is left blank in the mapping table
    for entry in entries:
        eh = str(entry.get("Column H") or "").strip()
        ei = str(entry.get("Column I") or "").strip()
        et = str(entry.get("Target Option") or "").strip()
        if eh.lower() == h_str.lower() and ei == "":
            return et
 
    return ""
 
 
def _normalize_header(val: Any) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().lower().split())
 
 
def _is_new_style_header(val: Any) -> bool:
    norm = _normalize_header(val).replace(" #", "#")
    return norm == "new style#"
 
 
def _to_float_or_none(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None
 
 
def _extract_floating_images_col_g(ws, block_start_row: int, block_end_row: int) -> List[ExtractedImage]:
    # openpyxl anchor._from.col is 0-based; Column G is index 6 (1-based col 7)
    col_g_0based = column_index_from_string("G") - 1
    found: List[ExtractedImage] = []
 
    for idx, img in enumerate(getattr(ws, "_images", [])):
        anchor = getattr(img, "anchor", None)
        img_row_1based: Optional[int] = None
        img_col_0based: Optional[int] = None
 
        from_marker = getattr(anchor, "_from", None)
        if from_marker is not None:
            img_col_0based = int(getattr(from_marker, "col", -1))
            img_row_1based = int(getattr(from_marker, "row", -1)) + 1
        elif isinstance(anchor, str):
            try:
                from openpyxl.utils.cell import coordinate_to_tuple
                r, c = coordinate_to_tuple(anchor)
                img_row_1based = r
                img_col_0based = c - 1
            except Exception:
                pass
 
        if img_row_1based is not None and img_col_0based is not None:
            if img_col_0based == col_g_0based and block_start_row <= img_row_1based <= block_end_row:
                try:
                    found.append(
                        ExtractedImage(
                            image_bytes=img._data(),
                            filename=f"floating_r{img_row_1based}_cG_{idx}.png",
                            source_type="floating",
                            row=img_row_1based,
                            col=7,
                        )
                    )
                except Exception:
                    pass
    return found
 
 
def _extract_incell_media_single(xlsx_path: Path, style_no: str, style_idx: int, start_row: int) -> List[ExtractedImage]:
    """Fallback when no floating image anchor matched in Column G for the style block."""
    found: List[ExtractedImage] = []
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            media_files = sorted(
                name for name in zf.namelist()
                if name.startswith("xl/media/") and not name.endswith("/")
            )
            if not media_files:
                return []
            sheet_xmls = [
                n for n in zf.namelist()
                if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            ]
            has_incell_ref = any(
                ("richData" in zf.read(sxml).decode("utf-8", errors="ignore"))
                or ("cellimages" in zf.read(sxml).decode("utf-8", errors="ignore"))
                or ("vm=" in zf.read(sxml).decode("utf-8", errors="ignore"))
                for sxml in sheet_xmls
            )
            if has_incell_ref:
                chosen = media_files[style_idx % len(media_files)]
                ext = Path(chosen).suffix or ".png"
                found.append(
                    ExtractedImage(
                        image_bytes=zf.read(chosen),
                        filename=f"incell_{style_no}_{style_idx}{ext}",
                        source_type="in_cell",
                        row=start_row,
                        col=7,
                    )
                )
    except Exception:
        pass
    return found
 
 
def extract_styles_from_file_a(xlsx_path: Path, sheet_name: Optional[str] = None) -> List[StyleRecord]:
    xlsx_path = Path(xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False)
 
    if sheet_name and sheet_name in wb.sheetnames:
        chosen_sheet = sheet_name
    elif "DCB" in wb.sheetnames:
        chosen_sheet = "DCB"
    else:
        chosen_sheet = wb.active.title
 
    ws = wb[chosen_sheet]
    ws_f = wb_formulas[chosen_sheet]
 
    def cell_val(row: int, col: int) -> Any:
        v = ws.cell(row, col).value
        if v is None:
            v = ws_f.cell(row, col).value
        return v
 
    cols = {
        col: column_index_from_string(col)
        for col in ["C", "D", "E", "F", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "U", "Y", "AA"]
    }
 
    header_positions: List[Tuple[int, int]] = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            if _is_new_style_header(cell_val(r, c)):
                header_positions.append((r, c))
 
    records: List[StyleRecord] = []
 
    for h_idx, (r, _c) in enumerate(header_positions):
        style_row = r + 1
        if style_row > ws.max_row:
            continue
 
        style_no_val = cell_val(style_row, cols["C"])
        style_no = str(style_no_val).strip() if style_no_val is not None else ""
        if not style_no:
            continue
 
        val_d = cell_val(style_row, cols["D"])
        val_e = cell_val(style_row, cols["E"])
        val_f = cell_val(style_row, cols["F"])
 
        # 1. Diamond rows: consecutive non-empty values in Column M starting from style_row
        diamond_count = 0
        curr_r = style_row
        while curr_r <= ws.max_row:
            m_val = cell_val(curr_r, cols["M"])
            if m_val is None or str(m_val).strip() == "":
                break
            diamond_count += 1
            curr_r += 1
 
        centre_stones: List[Dict[str, Any]] = []
        side_stones: List[Dict[str, Any]] = []
        warnings: List[str] = []
 
        for offset in range(diamond_count):
            dr = style_row + offset
            row_data = {
                "source_row": dr,
                "M": cell_val(dr, cols["M"]),
                "O": cell_val(dr, cols["O"]),
                "P": cell_val(dr, cols["P"]),
                "Q": cell_val(dr, cols["Q"]),
                "R": cell_val(dr, cols["R"]),
                "U": cell_val(dr, cols["U"]),
                "Y": cell_val(dr, cols["Y"]),
                "AA": cell_val(dr, cols["AA"]),
            }
            r_num = _to_float_or_none(row_data["R"])
            if r_num is None:
                warnings.append(f"Row {dr}: Column R '{row_data['R']}' is non-numeric; routed to side stone.")
                side_stones.append(row_data)
            elif r_num >= 0.18:
                centre_stones.append(row_data)
            else:
                side_stones.append(row_data)
 
        # 2. Metal & finding rows: consecutive non-empty values in Column H starting from style_row
        metal_finding_count = 0
        curr_r = style_row
        while curr_r <= ws.max_row:
            h_val = cell_val(curr_r, cols["H"])
            if h_val is None or str(h_val).strip() == "":
                break
            metal_finding_count += 1
            curr_r += 1
 
        metal_rows: List[Dict[str, Any]] = []
        finding_rows: List[Dict[str, Any]] = []
 
        for offset in range(metal_finding_count):
            mr = style_row + offset
            mf_data = {
                "source_row": mr,
                "H": cell_val(mr, cols["H"]),
                "I": cell_val(mr, cols["I"]),
                "J": cell_val(mr, cols["J"]),
                "K": cell_val(mr, cols["K"]),
                "L": cell_val(mr, cols["L"]),
            }
            j_norm = "" if mf_data["J"] is None else str(mf_data["J"]).strip().upper()
            if j_norm == "COMP":
                metal_rows.append(mf_data)
            else:
                finding_rows.append(mf_data)
 
        max_data_row = max(
            style_row,
            style_row + max(diamond_count - 1, 0),
            style_row + max(metal_finding_count - 1, 0),
        )
        next_header_row = header_positions[h_idx + 1][0] - 1 if h_idx + 1 < len(header_positions) else ws.max_row
        block_start = r
        block_end = max(max_data_row, min(next_header_row, max_data_row + 2))
 
        imgs = _extract_floating_images_col_g(ws, block_start, block_end)
        if not imgs:
            imgs = _extract_incell_media_single(xlsx_path, style_no, len(records), style_row)
 
        records.append(
            StyleRecord(
                header_row=r,
                style_row=style_row,
                style_no=style_no,
                col_d=val_d,
                col_e=val_e,
                col_f=val_f,
                category_raw=val_f,
                diamond_row_count=diamond_count,
                metal_finding_row_count=metal_finding_count,
                end_row=max_data_row,
                centre_stones=centre_stones,
                side_stones=side_stones,
                metal_rows=metal_rows,
                finding_rows=finding_rows,
                images=imgs,
                warnings=warnings,
            )
        )
 
    wb.close()
    wb_formulas.close()
    return records
 
 
def _set_cell_value(ws, row: int, col: int, value: Any) -> None:
    """Write to (row, col), or to the top-left cell if (row, col) is inside a merged range."""
    for m_range in ws.merged_cells.ranges:
        if m_range.min_row <= row <= m_range.max_row and m_range.min_col <= col <= m_range.max_col:
            ws.cell(m_range.min_row, m_range.min_col).value = value
            return
    ws.cell(row, col).value = value
 
 
def _write_stone_rows(
    ws,
    stones: List[Dict[str, Any]],
    start_row: int,
    is_side_stone: bool,
    style_no: str,
    shape_map: Dict[str, str],
    stone_map: Dict[str, str],
    audit_log: List[str],
) -> None:
    col_b = column_index_from_string("B")
    col_c = column_index_from_string("C")
    col_f = column_index_from_string("F")
    col_g = column_index_from_string("G")
    col_i = column_index_from_string("I")
    col_k = column_index_from_string("K")
    col_v = column_index_from_string("V")
    col_aa = column_index_from_string("AA")
    col_o_target = column_index_from_string(COL_O_TARGET_LETTER) if COL_O_TARGET_LETTER else None
 
    for idx, stone in enumerate(stones):
        r = start_row + idx
 
        _set_cell_value(ws, r, col_f, stone.get("U"))
        _set_cell_value(ws, r, col_i, stone.get("P"))
        _set_cell_value(ws, r, col_k, stone.get("Q"))
        _set_cell_value(ws, r, col_v, stone.get("Y"))
        _set_cell_value(ws, r, col_aa, stone.get("AA"))
        _set_cell_value(ws, r, col_g, "UNTREATED")
 
        if col_o_target is not None:
            _set_cell_value(ws, r, col_o_target, stone.get("O"))
 
        raw_shape = stone.get("M")
        mapped_shape = lookup_mapped_value(shape_map, raw_shape)
        if mapped_shape:
            _set_cell_value(ws, r, col_c, mapped_shape)
        elif raw_shape is not None and str(raw_shape).strip():
            audit_log.append(f"[{style_no}] Row {r}: Unmapped shape '{raw_shape}'.")
 
        if is_side_stone:
            side_stone_val = (
                "DIAMOND (LAB)" if style_no.strip().upper().startswith("L") else "DIAMOND (NAT)"
            )
            _set_cell_value(ws, r, col_b, side_stone_val)
        else:
            raw_stone = stone.get("P")
            mapped_stone = lookup_mapped_value(stone_map, raw_stone)
            if mapped_stone:
                _set_cell_value(ws, r, col_b, mapped_stone)
 
 
def _write_metal_and_finding_rows(
    ws,
    record: StyleRecord,
    metal_map: Any,
    audit_log: List[str],
) -> None:
    col_c = column_index_from_string("C")
    col_e = column_index_from_string("E")
    col_g = column_index_from_string("G")
    col_i = column_index_from_string("I")
    col_k = column_index_from_string("K")
 
    # Metal rows -> starting at row 18
    for idx, m_row in enumerate(record.metal_rows):
        r = METAL_START_ROW + idx
        h_val = m_row.get("H")
        i_val = m_row.get("I")
 
        selected_metal = lookup_metal_by_pair(metal_map, h_val, i_val)
        if selected_metal:
            _set_cell_value(ws, r, col_c, selected_metal)
        elif (h_val is not None and str(h_val).strip()) or (i_val is not None and str(i_val).strip()):
            audit_log.append(f"[{record.style_no}] Metal Row {r} (C): Unmapped H='{h_val}', I='{i_val}'.")
 
        _set_cell_value(ws, r, col_e, record.category_raw)
        _set_cell_value(ws, r, col_g, m_row.get("K"))
 
        combined_metal_text = f"{selected_metal} {h_val or ''} {i_val or ''}".lower()
        loss_pct = 0.12 if "silver" in combined_metal_text else 0.10
        _set_cell_value(ws, r, col_i, loss_pct)
 
    # Finding rows -> starting at row 26
    for idx, f_row in enumerate(record.finding_rows):
        r = FINDING_START_ROW + idx
        h_val = f_row.get("H")
        i_val = f_row.get("I")
 
        selected_metal = lookup_metal_by_pair(metal_map, h_val, i_val)
        if selected_metal:
            _set_cell_value(ws, r, col_c, selected_metal)
        elif (h_val is not None and str(h_val).strip()) or (i_val is not None and str(i_val).strip()):
            audit_log.append(f"[{record.style_no}] Finding Row {r} (C): Unmapped H='{h_val}', I='{i_val}'.")
 
        _set_cell_value(ws, r, col_e, f_row.get("J"))
        _set_cell_value(ws, r, col_g, 1)
        _set_cell_value(ws, r, col_i, f_row.get("K"))
        _set_cell_value(ws, r, col_k, f_row.get("L"))
 
 
def generate_file_b_bytes(
    template_path: Path,
    record: StyleRecord,
    mappings: Dict[str, Any],
    date_str: Optional[str] = None,
) -> Tuple[bytes, List[str]]:
    wb = openpyxl.load_workbook(template_path)
    if TARGET_SHEET_NAME and TARGET_SHEET_NAME in wb.sheetnames:
        ws = wb[TARGET_SHEET_NAME]
    else:
        ws = wb.active
    audit_log: List[str] = list(record.warnings)
 
    today_formatted = date_str or datetime.now().strftime("%d-%m-%Y")
 
    _set_cell_value(ws, 9, column_index_from_string("D"), record.style_no)
    _set_cell_value(ws, 10, column_index_from_string("D"), record.col_d)
    _set_cell_value(ws, 11, column_index_from_string("D"), record.col_e)
    _set_cell_value(ws, 18, column_index_from_string("E"), record.col_f)
    _set_cell_value(ws, 10, column_index_from_string("M"), today_formatted)
 
    mapped_cat = lookup_mapped_value(mappings.get("category", {}), record.category_raw)
    if mapped_cat:
        _set_cell_value(ws, 58, column_index_from_string("C"), mapped_cat)
    elif record.category_raw is not None and str(record.category_raw).strip():
        audit_log.append(f"[{record.style_no}] C58: Unmapped category '{record.category_raw}'.")
 
    _write_metal_and_finding_rows(
        ws=ws,
        record=record,
        metal_map=mappings.get("metal", []),
        audit_log=audit_log,
    )
 
    _write_stone_rows(
        ws=ws,
        stones=record.centre_stones,
        start_row=CENTRE_START_ROW,
        is_side_stone=False,
        style_no=record.style_no,
        shape_map=mappings.get("shape", {}),
        stone_map=mappings.get("stone", {}),
        audit_log=audit_log,
    )
    _write_stone_rows(
        ws=ws,
        stones=record.side_stones,
        start_row=SIDE_START_ROW,
        is_side_stone=True,
        style_no=record.style_no,
        shape_map=mappings.get("shape", {}),
        stone_map=mappings.get("stone", {}),
        audit_log=audit_log,
    )
 
    if record.images:
        img_obj = record.images[0]
        try:
            pil_img = PILImage.open(io.BytesIO(img_obj.image_bytes))
            img_buf = io.BytesIO()
            pil_img.save(img_buf, format="PNG")
            img_buf.seek(0)
            ws.add_image(XLImage(img_buf), "T7")
            if len(record.images) > 1:
                audit_log.append(f"[{record.style_no}] Found {len(record.images)} images; placed first at T7.")
        except Exception as exc:
            audit_log.append(f"[{record.style_no}] Could not place image at T7: {exc}")
 
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)
    return buf.getvalue(), audit_log
 
 
def process_all_styles_to_zip(
    file_a_path: Path,
    template_path: Path,
    mappings: Dict[str, Any],
    progress_callback: Optional[Callable[[float, str], None]] = None,
) -> Tuple[bytes, List[Dict[str, Any]], List[str]]:
    records = extract_styles_from_file_a(file_a_path)
    if not records:
        return b"", [], []
 
    today_str = datetime.now().strftime("%d-%m-%Y")
    zip_buf = io.BytesIO()
    summary: List[Dict[str, Any]] = []
    notes: List[str] = []
    total = len(records)
 
    with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, rec in enumerate(records, start=1):
            if progress_callback:
                progress_callback((idx - 1) / total, f"Processing {idx}/{total}: {rec.style_no}")
 
            out_bytes, rec_notes = generate_file_b_bytes(
                template_path=template_path,
                record=rec,
                mappings=mappings,
                date_str=today_str,
            )
            safe_style = "".join(ch if ch not in '\\/*?:"<>|' else "_" for ch in rec.style_no).strip() or "style"
            fname = f"{safe_style}.xlsx"
            zf.writestr(fname, out_bytes)
            notes.extend(rec_notes)
            summary.append(
                {
                    "Style No": rec.style_no,
                    "Diamond Rows": rec.diamond_row_count,
                    "Centre": len(rec.centre_stones),
                    "Side": len(rec.side_stones),
                    "Metal Rows": len(rec.metal_rows),
                    "Finding Rows": len(rec.finding_rows),
                    "Images": len(rec.images),
                    "Date (M10)": today_str,
                    "File": fname,
                }
            )
 
            if progress_callback:
                progress_callback(idx / total, f"Completed {idx}/{total}: {rec.style_no}")
 
    zip_buf.seek(0)
    return zip_buf.getvalue(), summary, notes