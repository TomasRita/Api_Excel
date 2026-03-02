import io
from typing import Optional
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def _clean_color(hex_color: str) -> str:
    return hex_color.lstrip("#") if hex_color else "000000"

def _border():
    return Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

def build_excel(
    title: str,
    columns: list,
    rows: list,
    error_field: Optional[str] = None,
    palette: Optional[dict] = None,
):
    p = palette or {}

    YELLOW_FILL = PatternFill("solid", fgColor="EEB912")
    DARK_FILL   = PatternFill("solid", fgColor="404040")   # dark gray, not pure black
    ODD_FILL    = PatternFill("solid", fgColor="F9FAFB")
    EVEN_FILL   = PatternFill("solid", fgColor="FFFFFF")
    ERROR_FILL  = PatternFill("solid", fgColor="FEE2E2")
    ERROR_FONT  = Font(color="B91C1C", bold=True, size=10)
    OK_FILL     = PatternFill("solid", fgColor="DCFCE7")
    OK_FONT     = Font(color="15803D", bold=True, size=10)

    def g(col, attr, default=None):
        if isinstance(col, dict):
            return col.get(attr, default)
        return getattr(col, attr, default)

    orig_cols = [c for c in columns if g(c, "group") == "original"]
    corr_cols = [c for c in columns if g(c, "group") == "correction"]
    all_cols  = orig_cols + corr_cols

    # Col A = margem vazia, dados começam em B (=2)
    MARGIN     = 2
    orig_start = MARGIN
    orig_end   = MARGIN + len(orig_cols) - 1
    corr_start = orig_end + 1
    corr_end   = corr_start + len(corr_cols) - 1
    total_end  = corr_end

    ROW_HEADER     = 5
    ROW_DATA_START = 6

    wb = Workbook()
    ws = wb.active
    ws.title = title[:31]
    ws.sheet_view.showGridLines = False

    # LINHA 1 — "Registo original" (spans full width, same as row 2)
    if orig_cols:
        ws.merge_cells(start_row=1, start_column=orig_start, end_row=1, end_column=total_end)
        c = ws.cell(1, orig_start, "Registo original")
        c.fill      = YELLOW_FILL
        c.font      = Font(bold=True, color="000000", size=10)
        c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 18

    # LINHA 2 — "Correções propostas"
    if total_end >= orig_start:
        ws.merge_cells(start_row=2, start_column=orig_start, end_row=2, end_column=total_end)
        c = ws.cell(2, orig_start, "Correções propostas")
        c.fill      = DARK_FILL
        c.font      = Font(bold=True, color="FFFFFF", size=10)
        c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 18

    ws.row_dimensions[3].height = 6
    ws.row_dimensions[4].height = 6

    # HEADERS
    for idx, col in enumerate(all_cols):
        col_index = MARGIN + idx
        cell = ws.cell(ROW_HEADER, col_index, g(col, "label"))
        cell.fill      = YELLOW_FILL
        cell.font      = Font(bold=True, color="000000", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border    = _border()
        ws.column_dimensions[get_column_letter(col_index)].width = g(col, "width") or 18

    ws.row_dimensions[ROW_HEADER].height = 22

    first_col = get_column_letter(MARGIN)
    last_col  = get_column_letter(total_end if total_end >= MARGIN else MARGIN)
    ws.auto_filter.ref = f"{first_col}{ROW_HEADER}:{last_col}{ROW_HEADER}"
    ws.freeze_panes   = f"{first_col}{ROW_DATA_START}"

    # DADOS
    for r_idx, row in enumerate(rows):
        row_index = ROW_DATA_START + r_idx
        fill = ODD_FILL if r_idx % 2 == 0 else EVEN_FILL

        for idx, col in enumerate(all_cols):
            col_index = MARGIN + idx
            value = row.get(g(col, "field")) if isinstance(row, dict) else getattr(row, g(col, "field"), None)

            cell = ws.cell(row_index, col_index, value)
            cell.fill      = fill
            cell.border    = _border()
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            cell.font      = Font(size=10)

            if g(col, "is_id") and value is not None:
                try:
                    cell.value = int(float(value))
                except (ValueError, TypeError):
                    pass
                cell.number_format = "0"

            elif g(col, "is_amount") and isinstance(value, (int, float)):
                cell.number_format = "#,##0.00"

            if error_field and g(col, "field") == error_field:
                val_str = str(value or "").strip().lower()
                if val_str == "alocações corretas":
                    cell.fill = OK_FILL
                    cell.font = OK_FONT
                else:
                    cell.fill = ERROR_FILL
                    cell.font = ERROR_FONT

    ws.column_dimensions["A"].width = 2

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer