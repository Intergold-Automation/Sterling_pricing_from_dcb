import io
import re
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.utils import get_column_letter

DEFAULT_TEMPLATE_B = "Est. Pricing for samples - 21.10.26.xlsx"
DEFAULT_RM_MASTER = "RM_MST_CODE_SHORTLISTED.xlsx"


def load_metal_codes(rm_master_path: str | Path) -> set[str]:
    """Read metal RM codes from Column C (row 2 onward) of the active sheet."""
    wb = openpyxl.load_workbook(rm_master_path, data_only=True)
    ws = wb.active
    codes = set()
    for r in range(2, ws.max_row + 1):
        val = ws.cell(r, 3).value  # Column C
        if val is not None and str(val).strip() != "":
            codes.add(str(val).strip().upper())
    return codes


def parse_shipment_file(file_a_source, metal_codes: set[str], progress_callback=None) -> list[dict]:
    """Extract all style blocks, images, diamond rows, metals, findings, and remarks from File A."""
    wb = openpyxl.load_workbook(file_a_source, data_only=True)
    ws = wb.active

    header_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(5, c).value
        if v is not None:
            header_map[str(v).strip().lower()] = c

    col_style = header_map.get("style no", 1)  # Col A
    col_cust = header_map.get("cust", 3)       # Col C
    col_f, col_g, col_k, col_m = 6, 7, 11, 13  # Cols F, G, K, M

    style_starts = [
        r for r in range(7, ws.max_row + 1)
        if ws.cell(r, col_cust).value is not None and str(ws.cell(r, col_cust).value).strip() != ""
    ]

    images_info = []
    for img in ws._images:
        anc = img.anchor
        if hasattr(anc, "_from"):
            r0 = anc._from.row + 1
            c0 = anc._from.col + 1
            if c0 == 2:
                images_info.append((r0, img._data()))

    total_styles = len(style_starts)
    styles_data = []

    for idx, start_row in enumerate(style_starts):
        end_row = style_starts[idx + 1] - 1 if idx + 1 < len(style_starts) else ws.max_row

        raw_style = ws.cell(start_row, col_style).value
        style_no = str(raw_style).strip() if raw_style is not None else ""

        if progress_callback and total_styles > 0:
            pct = 0.05 + (0.30 * (idx + 1) / total_styles)  # Progress: 5% -> 35%
            progress_callback(pct, f"Extracting Style {idx + 1}/{total_styles}: {style_no}...")

        remark = ws.cell(start_row, col_m).value
        if remark is None:
            for r in range(start_row, end_row + 1):
                if ws.cell(r, col_m).value is not None:
                    remark = ws.cell(r, col_m).value
                    break

        img_bytes = None
        for r0, data in images_info:
            if (start_row - 1) <= r0 <= end_row:
                img_bytes = data
                break

        dia_rows = []
        curr = start_row
        while curr <= end_row:
            f_val = ws.cell(curr, col_f).value
            if f_val is not None and str(f_val).strip() != "":
                dia_rows.append([ws.cell(curr, c).value for c in range(6, 12)])  # Cols F..K
                curr += 1
            else:
                break

        metals = []
        findings = []
        for r in range(curr, end_row + 1):
            g_val = ws.cell(r, col_g).value
            k_val = ws.cell(r, col_k).value
            if g_val is not None and str(g_val).strip() != "":
                code_str = str(g_val).strip()
                if code_str.upper() in metal_codes:
                    metals.append((code_str, k_val))
                else:
                    findings.append((code_str, k_val))

        block_height = max(10, len(dia_rows), len(metals) + len(findings), len(findings))

        styles_data.append({
            "style_no": style_no,
            "img_bytes": img_bytes,
            "dia_rows": dia_rows,
            "metals": metals,
            "findings": findings,
            "remark": remark,
            "block_height": block_height,
        })

    return styles_data


def _shift_formula_rows(formula: str, row_offset: int) -> str:
    """Shift relative row indices in an Excel formula by row_offset while keeping $ row locks and Dia Grid refs intact."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    token_pattern = re.compile(r"('[^']*'!)?(\$?[A-Z]{1,3})(\$?)(\d+)")

    def repl(match):
        sheet_prefix = match.group(1) or ""
        col_part = match.group(2)
        abs_row = match.group(3)
        row_num = int(match.group(4))
        if abs_row == "$" or "Dia Grid" in sheet_prefix:
            return match.group(0)
        return f"{sheet_prefix}{col_part}{abs_row}{row_num + row_offset}"

    return token_pattern.sub(repl, formula)


def _capture_template_block(ws, start_row: int = 7, end_row: int = 16, max_col: int = 36) -> list[dict]:
    """Snapshot cell values, formulas, styles, and row heights for template rows 7..16."""
    block = []
    for r in range(start_row, end_row + 1):
        row_dict = {"height": ws.row_dimensions[r].height, "cells": {}}
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            row_dict["cells"][c] = {
                "value": cell.value,
                "font": copy(cell.font) if cell.has_style else None,
                "fill": copy(cell.fill) if cell.has_style else None,
                "border": copy(cell.border) if cell.has_style else None,
                "alignment": copy(cell.alignment) if cell.has_style else None,
                "number_format": cell.number_format,
                "protection": copy(cell.protection) if cell.has_style else None,
            }
        block.append(row_dict)
    return block


def _apply_cell_template(dst_cell, tpl_cell: dict, value=None, override_value: bool = True):
    if tpl_cell["font"]:
        dst_cell.font = copy(tpl_cell["font"])
    if tpl_cell["fill"]:
        dst_cell.fill = copy(tpl_cell["fill"])
    if tpl_cell["border"]:
        dst_cell.border = copy(tpl_cell["border"])
    if tpl_cell["alignment"]:
        dst_cell.alignment = copy(tpl_cell["alignment"])
    if tpl_cell["number_format"]:
        dst_cell.number_format = tpl_cell["number_format"]
    if tpl_cell["protection"]:
        dst_cell.protection = copy(tpl_cell["protection"])
    if override_value:
        dst_cell.value = value


def _anchor_image_in_col_a(ws, img_bytes: bytes | None, start_row: int, span_rows: int = 7):
    """Anchor image in Column A immediately below Style No (start_row + 1) spanning 7 rows."""
    if not img_bytes:
        return
    xl_img = XLImage(io.BytesIO(img_bytes))
    from_marker = AnchorMarker(col=0, colOff=5080, row=start_row, rowOff=55880)
    to_marker = AnchorMarker(col=0, colOff=894080, row=start_row + span_rows - 1, rowOff=38100)
    xl_img.anchor = TwoCellAnchor(_from=from_marker, to=to_marker)
    ws.add_image(xl_img)


def _populate_pricing_tab(ws, styles_data: list[dict], sheet_type: str = "SSP") -> int:
    """Populate SSP or MSP tab using rows 7..16 as item rows, row 17 as subtotal row (with borders), and row 18 as spacer."""
    max_col = 36  # Cols A..AJ
    tpl_block = _capture_template_block(ws, start_row=7, end_row=16, max_col=max_col)
    total_row_tpl = _capture_template_block(ws, start_row=17, end_row=17, max_col=max_col)[0]
    spacer_row_tpl = _capture_template_block(ws, start_row=18, end_row=18, max_col=max_col)[0]

    ws._images = []
    if ws.max_row >= 7:
        ws.delete_rows(7, ws.max_row - 6)

    curr_row = 7
    last_populated_row = 7

    for style in styles_data:
        dia_rows = style["dia_rows"]
        metals = style["metals"]
        findings = style["findings"]
        mf_combined = metals + findings  # Metal rows first, then Findings rows

        num_dia = len(dia_rows)
        num_mf = len(mf_combined)
        num_find = len(findings)

        block_height = max(10, num_dia, num_mf, num_find)
        last_item_row = curr_row + block_height - 1
        dia_end_row = curr_row + max(num_dia, 1) - 1
        row_offset_from_7 = curr_row - 7

        # 1. Apply template styling to all item rows in the block
        for offset in range(block_height):
            r = curr_row + offset
            tpl_row = tpl_block[offset] if offset < len(tpl_block) else tpl_block[3]
            if tpl_row["height"]:
                ws.row_dimensions[r].height = tpl_row["height"]
            for c in range(1, max_col + 1):
                _apply_cell_template(ws.cell(r, c), tpl_row["cells"][c], value=None, override_value=True)

        # 2. Populate Row 0 static defaults & block-level formulas (Col B, Col E, Col G, Cols N..AJ)
        row0_tpl = tpl_block[0]["cells"]
        ws.cell(curr_row, 2).value = row0_tpl[2]["value"]  # Design ('Mined/I I2')
        ws.cell(curr_row, 5).value = row0_tpl[5]["value"]  # TM/CRD WT
        ws.cell(curr_row, 7).value = f"=SUM(M{curr_row}:M{dia_end_row})"  # Dia Wt

        for c in range(14, max_col + 1):
            # Skip Findings column (Col V=22 in SSP, Col W=23 in MSP) & SSP Remark (Col AJ=36)
            if sheet_type == "SSP" and c in (22, 36):
                continue
            if sheet_type == "MSP" and c == 23:
                continue

            raw_val = row0_tpl[c]["value"]
            if raw_val is None:
                continue

            if isinstance(raw_val, str) and raw_val.startswith("="):
                if c == 16:  # Col P: Dia Value
                    ws.cell(curr_row, c).value = f"=SUM(O{curr_row}:O{dia_end_row})"
                elif c == 19:  # Col S: SET Value
                    ws.cell(curr_row, c).value = f"=SUM(R{curr_row}:R{dia_end_row})"
                elif (sheet_type == "SSP" and c == 26) or (sheet_type == "MSP" and c == 28):
                    shifted = _shift_formula_rows(raw_val, row_offset_from_7)
                    f_span_end = curr_row + max(3, num_mf) - 1
                    f_terms = "+".join(f"F{rr}" for rr in range(curr_row, f_span_end + 1))
                    ws.cell(curr_row, c).value = re.sub(r"\(F\d+\+F\d+\+F\d+\)", f"({f_terms})", shifted)
                else:
                    ws.cell(curr_row, c).value = _shift_formula_rows(raw_val, row_offset_from_7)
            else:
                ws.cell(curr_row, c).value = raw_val

        # 3. Col A: Style No on first row + Image anchored below spanning 7 rows
        ws.cell(curr_row, 1).value = style["style_no"]
        _anchor_image_in_col_a(ws, style["img_bytes"], curr_row, span_rows=7)

        # 4. Cols H..M: Diamond rows + per-row formulas/VLOOKUPs (N, O, Q, R, AH)
        dia_row_tpl = tpl_block[1]["cells"]
        for i, d_vals in enumerate(dia_rows):
            r = curr_row + i
            for j, val in enumerate(d_vals):
                _apply_cell_template(ws.cell(r, 8 + j), dia_row_tpl[8 + j], value=val, override_value=True)

            for c in (14, 15, 17, 18, 34):
                raw_v = dia_row_tpl[c]["value"]
                val_to_set = (
                    _shift_formula_rows(raw_v, r - 8)
                    if isinstance(raw_v, str) and raw_v.startswith("=")
                    else raw_v
                )
                _apply_cell_template(ws.cell(r, c), dia_row_tpl[c], value=val_to_set, override_value=True)

        # 5. Cols C & D: Metal rows first, then Findings rows + Col F Metal Value formula
        metal_row_tpl = tpl_block[1]["cells"]
        for i, (code_str, wt_val) in enumerate(mf_combined):
            r = curr_row + i
            c_tpl = tpl_block[0]["cells"][3] if i == 0 else metal_row_tpl[3]
            d_tpl = tpl_block[0]["cells"][4] if i == 0 else metal_row_tpl[4]
            f_tpl = tpl_block[0]["cells"][6] if i == 0 else metal_row_tpl[6]

            _apply_cell_template(ws.cell(r, 3), c_tpl, value=code_str, override_value=True)
            _apply_cell_template(ws.cell(r, 4), d_tpl, value=wt_val, override_value=True)

            f_formula = _shift_formula_rows(f_tpl["value"], r - (7 if i == 0 else 8))
            _apply_cell_template(ws.cell(r, 6), f_tpl, value=f_formula, override_value=True)

        if num_mf == 0:
            ws.cell(curr_row, 6).value = _shift_formula_rows(tpl_block[0]["cells"][6]["value"], row_offset_from_7)

        # 6. Findings codes -> Col V (22) in SSP, Col W (23) in MSP starting from first row
        fnd_col = 22 if sheet_type == "SSP" else 23
        for i, (f_code, _) in enumerate(findings):
            r = curr_row + i
            fnd_tpl = tpl_block[0]["cells"][fnd_col] if i == 0 else tpl_block[1]["cells"][fnd_col]
            _apply_cell_template(ws.cell(r, fnd_col), fnd_tpl, value=f_code, override_value=True)

        # 7. Remarks -> Col AJ (36) in SSP tab only
        if sheet_type == "SSP" and style["remark"] is not None:
            ws.cell(curr_row, 36).value = style["remark"]

        # 8. Populate Row 17 subtotal row (full borders, bold fonts, and dynamic SUM formulas)
        total_row = last_item_row + 1
        if total_row_tpl["height"]:
            ws.row_dimensions[total_row].height = total_row_tpl["height"]

        for c in range(1, max_col + 1):
            t_cell = total_row_tpl["cells"][c]
            raw_v = t_cell["value"]
            col_let = get_column_letter(c)

            if isinstance(raw_v, str) and raw_v.startswith("="):
                # Dynamically update any SUM(X7:X16) or relative references in Row 17
                val_to_set = re.sub(
                    r"SUM\(([A-Z]+)\d+:([A-Z]+)\d+\)",
                    rf"SUM(\g<1>{curr_row}:\g<2>{last_item_row})",
                    raw_v,
                )
                if val_to_set == raw_v:
                    val_to_set = _shift_formula_rows(raw_v, total_row - 17)
            elif c in (12, 13):  # Col L (RM Qty) & Col M (RM Wt) block totals
                val_to_set = f"=SUM({col_let}{curr_row}:{col_let}{last_item_row})"
            else:
                val_to_set = raw_v

            _apply_cell_template(ws.cell(total_row, c), t_cell, value=val_to_set, override_value=True)

        # 9. Add 1 blank spacer row (matching Row 18 in template) before next style block
        spacer_row = total_row + 1
        if spacer_row_tpl["height"]:
            ws.row_dimensions[spacer_row].height = spacer_row_tpl["height"]
        for c in range(1, max_col + 1):
            _apply_cell_template(ws.cell(spacer_row, c), spacer_row_tpl["cells"][c], value=None, override_value=True)

        last_populated_row = total_row
        curr_row = spacer_row + 1

    # Update Row 4 grand-total SUM formulas to span all generated rows
    for c in range(1, max_col + 1):
        val = ws.cell(4, c).value
        if isinstance(val, str) and val.startswith("=SUM("):
            col_let = get_column_letter(c)
            ws.cell(4, c).value = f"=SUM({col_let}7:{col_let}{last_populated_row})"

    return last_populated_row


def _update_summary_tab(ws_sum, styles_data: list[dict], last_ssp_row: int, last_msp_row: int):
    """Sync Summary tab rows & VLOOKUP table bounds to cover all generated styles."""
    ws_sum._images = []
    tpl_cells = {}
    for c in range(1, 25):
        cell = ws_sum.cell(5, c)
        tpl_cells[c] = {
            "value": cell.value,
            "font": copy(cell.font) if cell.has_style else None,
            "fill": copy(cell.fill) if cell.has_style else None,
            "border": copy(cell.border) if cell.has_style else None,
            "alignment": copy(cell.alignment) if cell.has_style else None,
            "number_format": cell.number_format,
            "protection": copy(cell.protection) if cell.has_style else None,
        }
    row5_ht = ws_sum.row_dimensions[5].height

    if ws_sum.max_row >= 5:
        ws_sum.delete_rows(5, ws_sum.max_row - 4)

    for idx, style in enumerate(styles_data):
        r = 5 + idx
        if row5_ht:
            ws_sum.row_dimensions[r].height = row5_ht
        for c in range(1, 25):
            raw_v = tpl_cells[c]["value"]
            if c == 1:
                val = style["style_no"]
            elif isinstance(raw_v, str) and raw_v.startswith("="):
                val = _shift_formula_rows(raw_v, idx)
                val = re.sub(r"(SSP!\$A\$7:\$[A-Z]+\$)\d+", rf"\g<1>{last_ssp_row}", val)
                val = re.sub(r"(MSP!\$A\$7:\$[A-Z]+\$)\d+", rf"\g<1>{last_msp_row}", val)
            else:
                val = raw_v
            _apply_cell_template(ws_sum.cell(r, c), tpl_cells[c], value=val, override_value=True)

        if style["img_bytes"]:
            xl_img = XLImage(io.BytesIO(style["img_bytes"]))
            from_m = AnchorMarker(col=1, colOff=5080, row=r - 1, rowOff=5080)
            to_m = AnchorMarker(col=1, colOff=600000, row=r - 1, rowOff=300000)
            xl_img.anchor = TwoCellAnchor(_from=from_m, to=to_m)
            ws_sum.add_image(xl_img)


def generate_est_pricing_workbook(
    file_a_source,
    template_b_path: str | Path = DEFAULT_TEMPLATE_B,
    rm_master_path: str | Path = DEFAULT_RM_MASTER,
    progress_callback=None,
) -> tuple[bytes, list[dict]]:
    """Generate File B bytes from File A with live progress reporting."""
    if progress_callback:
        progress_callback(0.02, "Loading RM Master metal codes...")
    metal_codes = load_metal_codes(rm_master_path)

    styles_data = parse_shipment_file(file_a_source, metal_codes, progress_callback=progress_callback)
    if not styles_data:
        raise ValueError("No valid style blocks found in File A (checked non-empty 'Cust' rows).")

    if progress_callback:
        progress_callback(0.38, "Loading File B template...")
    wb_out = openpyxl.load_workbook(template_b_path)

    if progress_callback:
        progress_callback(0.45, f"Populating SSP tab for {len(styles_data)} styles...")
    last_ssp = _populate_pricing_tab(wb_out["SSP"], styles_data, sheet_type="SSP")

    if progress_callback:
        progress_callback(0.70, f"Populating MSP tab for {len(styles_data)} styles...")
    last_msp = _populate_pricing_tab(wb_out["MSP"], styles_data, sheet_type="MSP")

    if "Summary" in wb_out.sheetnames:
        if progress_callback:
            progress_callback(0.90, "Updating Summary tab VLOOKUP ranges...")
        _update_summary_tab(wb_out["Summary"], styles_data, last_ssp, last_msp)

    if progress_callback:
        progress_callback(0.96, "Saving final Excel workbook...")
    output_buffer = io.BytesIO()
    wb_out.save(output_buffer)
    output_buffer.seek(0)

    if progress_callback:
        progress_callback(1.0, "Completed!")

    return output_buffer.getvalue(), styles_data