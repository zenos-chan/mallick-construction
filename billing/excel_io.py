import datetime
import re
from decimal import Decimal

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import (
    DEFAULT_RATE_LIST_2026,
    STEEL_DIAMETERS,
    STEEL_UNIT_WEIGHTS,
    AbstractItem,
    Bill,
    MeasurementRow,
    MeasurementSection,
    QuotationItem,
    RateListItem,
    SiteQuotation,
    SteelRow,
    SteelSection,
    SupplyBill,
    SupplyBillItem,
    WorkSite,
    parse_calc_nos,
)

THIN_SIDE = Side(style='thin', color='000000')
MEDIUM_SIDE = Side(style='medium', color='000000')
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_FILL = PatternFill(start_color='EEF2F7', end_color='EEF2F7', fill_type='solid')
SUBHEAD_FILL = PatternFill(start_color='EFF6FF', end_color='EFF6FF', fill_type='solid')
TOTAL_FILL = PatternFill(start_color='F8FAFC', end_color='F8FAFC', fill_type='solid')
GRAND_FILL = PatternFill(start_color='E2E8F0', end_color='E2E8F0', fill_type='solid')

FMT_INR = '"₹" #,##,##0.00'
FMT_QTY = '#,##,##0.00'
FMT_MEAS_QTY = '#,##,##0.00;[Red]-#,##,##0.00'
FMT_DIM = '#,##0.00#'
FMT_NOS = '#,##0.##'
FMT_WEIGHT = '#,##,##0.00;-#,##,##0.00;"-"'
FMT_WEIGHT_TOTAL = '#,##,##0.00'


def _font(size=10, bold=False):
    return Font(name='Arial', size=size, bold=bold)


def _apply_border_range(ws, min_col, min_row, max_col, max_row, border=CELL_BORDER):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(r, c).border = border


def _to_float(val):
    if val is None or val == '':
        return None
    return float(val)


def export_bill_to_workbook(bill: Bill, paper_size: str = 'a4') -> openpyxl.Workbook:
    """Export a Bill into an openpyxl Workbook matching AQ_RA_2.xlsx."""
    wb = openpyxl.Workbook()

    ws_abs = wb.active
    ws_abs.title = 'ABSTRACT'
    ws_meas = wb.create_sheet(title='MEASUREMENT')
    ws_sariya = wb.create_sheet(title='SARIYA')

    # Build MEASUREMENT and SARIYA first so ABSTRACT can reference their total rows via formulas.
    measurement_total_rows = _populate_measurement_sheet(ws_meas, bill, paper_size=paper_size)
    steel_section_total_cells, steel_grand_total_cell = _populate_sariya_sheet(ws_sariya, bill, paper_size=paper_size)
    _populate_abstract_sheet(
        ws_abs, bill, measurement_total_rows, steel_section_total_cells, steel_grand_total_cell, paper_size=paper_size
    )

    return wb


def _configure_page_setup(ws, orientation: str, paper_size: str = 'a4'):
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER if paper_size == 'letter' else ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _populate_measurement_sheet(ws, bill: Bill, paper_size: str = 'a4') -> dict[int, int]:
    """Populate MEASUREMENT sheet and return {section_id: total_row_idx}."""
    _configure_page_setup(ws, ws.ORIENTATION_PORTRAIT, paper_size=paper_size)

    col_widths = {'A': 6, 'B': 24, 'C': 7, 'D': 7, 'E': 11, 'F': 11, 'G': 11, 'H': 14, 'I': 14}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells('A2:I2')
    ws['A2'] = bill.contractor_name.upper()
    ws['A2'].font = _font(13, bold=True)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 20

    ws.merge_cells('A3:I3')
    ws['A3'] = bill.contractor_tagline
    ws['A3'].font = _font(10)
    ws['A3'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A4:E4')
    ws['A4'] = f'Mob:- +91 {bill.contractor_phone}'
    ws['A4'].font = _font(10, bold=True)
    ws['A4'].alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells('F4:I4')
    ws['F4'] = f'E Mail :- {bill.contractor_email}'
    ws['F4'].font = _font(10, bold=True)
    ws['F4'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A5:I5')
    ws['A5'] = bill.contractor_address
    ws['A5'].font = _font(10)
    ws['A5'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A6:G7')
    ws['A6'] = f'Name of the Company :- {bill.client_name}'
    ws['A6'].font = _font(11, bold=True)
    ws['A6'].alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells('H6:I7')
    ws['H6'] = f'Date:- {bill.bill_date.strftime("%d/%m/%Y")}'
    ws['H6'].font = _font(11, bold=True)
    ws['H6'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A8:I8')
    ws['A8'] = f'MEASUREMENT OF {bill.building_name.upper()}'
    ws['A8'].font = _font(12, bold=True)
    ws['A8'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('D9:E9')
    ws['D9'] = bill.bill_number
    ws['D9'].font = _font(11, bold=True)
    ws['D9'].alignment = Alignment(horizontal='center', vertical='center')

    headers = [
        ('A10', 'S.No.'),
        ('B10', 'Particulars'),
        ('C10', 'Nos 1 , 2'),
        ('E10', 'Length'),
        ('F10', 'Breadth'),
        ('G10', 'Height'),
        ('H10', 'Quantity'),
        ('I10', 'Remark'),
    ]
    ws.merge_cells('C10:D10')
    for ref, label in headers:
        cell = ws[ref]
        cell.value = label
        cell.font = _font(11, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for c in range(1, 10):
        ws.cell(10, c).fill = HEADER_FILL
    ws.row_dimensions[10].height = 20

    _apply_border_range(ws, 1, 2, 9, 10)

    section_total_rows: dict[int, int] = {}
    r = 11

    sections = list(bill.measurement_sections.prefetch_related('rows').all())
    for sec in sections:
        # Section heading row (always shown with section serial_no and title)
        ws.cell(r, 1, sec.serial_no).alignment = Alignment(horizontal='center')
        ws.cell(r, 2, sec.title)
        for c in range(1, 10):
            ws.cell(r, c).font = _font(11, bold=True)
            ws.cell(r, c).fill = TOTAL_FILL
            ws.cell(r, c).border = CELL_BORDER
        r += 1

        rows = list(sec.rows.all())
        if not rows:
            for c in range(1, 10):
                ws.cell(r, c).border = CELL_BORDER
            start_r = end_r = r
            r += 1
        else:
            start_r = r
            for mrow in rows:
                if mrow.is_header:
                    ws.cell(r, 1, mrow.serial_no).alignment = Alignment(horizontal='center')
                    ws.cell(r, 2, mrow.particulars)
                    ws.cell(r, 9, mrow.remark)
                    for c in range(1, 10):
                        ws.cell(r, c).font = _font(10, bold=True)
                        ws.cell(r, c).fill = SUBHEAD_FILL
                        ws.cell(r, c).border = CELL_BORDER
                    r += 1
                    continue

                ws.cell(r, 1, mrow.serial_no).alignment = Alignment(horizontal='center')
                ws.cell(r, 2, mrow.particulars)
                if mrow.nos_1 is not None:
                    c3 = ws.cell(r, 3, float(mrow.nos_1))
                    c3.alignment = Alignment(horizontal='center')
                    c3.number_format = FMT_NOS
                if mrow.nos_2 is not None:
                    c4 = ws.cell(r, 4, float(mrow.nos_2))
                    c4.alignment = Alignment(horizontal='center')
                    c4.number_format = FMT_NOS
                if mrow.length is not None:
                    c5 = ws.cell(r, 5, float(mrow.length))
                    c5.number_format = FMT_DIM
                    c5.alignment = Alignment(horizontal='right')
                if mrow.breadth is not None:
                    c6 = ws.cell(r, 6, float(mrow.breadth))
                    c6.number_format = FMT_DIM
                    c6.alignment = Alignment(horizontal='right')
                if mrow.height is not None:
                    c7 = ws.cell(r, 7, float(mrow.height))
                    c7.number_format = FMT_DIM
                    c7.alignment = Alignment(horizontal='right')
                has_values = any(
                    x is not None for x in (mrow.nos_1, mrow.nos_2, mrow.length, mrow.breadth, mrow.height)
                )
                qcell = ws.cell(r, 8, f'=PRODUCT(C{r}:G{r})' if has_values else 0)
                qcell.number_format = FMT_MEAS_QTY
                qcell.alignment = Alignment(horizontal='right')
                ws.cell(r, 9, mrow.remark)
                for c in range(1, 10):
                    ws.cell(r, c).font = _font(10)
                    ws.cell(r, c).border = CELL_BORDER
                r += 1
            end_r = r - 1

        # Section total row
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        ws.cell(r, 6, 'Total').font = _font(10, bold=True)
        ws.cell(r, 6).alignment = Alignment(horizontal='center')
        tcell = ws.cell(r, 8, f'=SUM(H{start_r}:H{end_r})')
        tcell.font = _font(10, bold=True)
        tcell.number_format = FMT_MEAS_QTY
        tcell.alignment = Alignment(horizontal='right')
        for c in range(1, 10):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = TOTAL_FILL
        section_total_rows[sec.id] = r
        r += 1

    return section_total_rows


def _populate_sariya_sheet(ws, bill: Bill, paper_size: str = 'a4') -> tuple[dict[int, str], str | None]:
    """Populate SARIYA sheet and return ({section_id: cell_ref}, grand_total_cell_ref)."""
    _configure_page_setup(ws, ws.ORIENTATION_LANDSCAPE, paper_size=paper_size)

    col_widths = {
        'A': 5, 'B': 20, 'C': 9, 'D': 12, 'E': 7, 'F': 9, 'G': 9, 'H': 11,
        'I': 10, 'J': 10, 'K': 10, 'L': 11, 'M': 10, 'N': 10, 'O': 10, 'P': 10,
    }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells('F2:I2')
    ws['F2'] = 'MEASUREMENT OF STEEL WORK'
    ws['F2'].font = _font(13, bold=True)
    ws['F2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 20

    ws.merge_cells('A3:H3')
    ws['A3'] = f'{bill.contractor_name} | {bill.client_name} — {bill.building_name} ({bill.bill_number})'
    ws['A3'].font = _font(10, bold=True)

    headers = [
        'S. No', 'Description', 'Dia /MM', 'Calculation \nOf Nos', 'Shape', 'No. Bar',
        'Cutting \nLength', 'Total cut.\n Length', '8 mm', '10 mm', '12 mm',
        '16 mm', '20 mm', '25 mm', '28 mm', '32 mm',
    ]
    ws.row_dimensions[4].height = 36
    for idx, label in enumerate(headers, start=1):
        cell = ws.cell(4, idx, label)
        cell.font = _font(10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = CELL_BORDER
        cell.fill = HEADER_FILL

    r = 6
    section_total_cells: dict[int, str] = {}
    section_total_rows: list[int] = []

    sections = list(bill.steel_sections.prefetch_related('rows').all())
    for sec in sections:
        # Section heading row
        ws.cell(r, 1, sec.serial_no).font = _font(11, bold=True)
        ws.cell(r, 1).alignment = Alignment(horizontal='center')
        ws.cell(r, 2, sec.title).font = _font(11, bold=True)
        for c in range(1, 17):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = TOTAL_FILL
        r += 1

        rows = list(sec.rows.all())
        start_r = r
        if rows:
            for srow in rows:
                if srow.is_header:
                    ws.cell(r, 1, srow.serial_no).alignment = Alignment(horizontal='center')
                    ws.cell(r, 2, srow.description)
                    for c in range(1, 17):
                        ws.cell(r, c).font = _font(10, bold=True)
                        ws.cell(r, c).fill = SUBHEAD_FILL
                        ws.cell(r, c).border = CELL_BORDER
                    r += 1
                    continue

                ws.cell(r, 1, srow.serial_no).alignment = Alignment(horizontal='center')
                ws.cell(r, 2, srow.description)
                dcell = ws.cell(r, 3, srow.diameter)
                dcell.alignment = Alignment(horizontal='center')
                dcell.number_format = '0" mm"'
                ws.cell(r, 4, srow.calc_nos).alignment = Alignment(horizontal='center')
                ws.cell(r, 5, srow.shape).alignment = Alignment(horizontal='center')
                bcell = ws.cell(r, 6, float(srow.no_of_bars))
                bcell.number_format = FMT_NOS
                bcell.alignment = Alignment(horizontal='right')
                clcell = ws.cell(r, 7, float(srow.cutting_length))
                clcell.number_format = '0.00'
                clcell.alignment = Alignment(horizontal='right')
                tclcell = ws.cell(r, 8, f'=F{r}*G{r}')
                tclcell.number_format = FMT_QTY
                tclcell.alignment = Alignment(horizontal='right')
                for col_offset, dia in enumerate(STEEL_DIAMETERS):
                    col_idx = 9 + col_offset
                    uw = float(STEEL_UNIT_WEIGHTS[dia])
                    cell = ws.cell(r, col_idx, f'=IF(C{r}={dia},H{r},0)*{uw}')
                    cell.number_format = FMT_WEIGHT
                    cell.alignment = Alignment(horizontal='right')
                for c in range(1, 17):
                    ws.cell(r, c).font = _font(10)
                    ws.cell(r, c).border = CELL_BORDER
                r += 1
            end_r = r - 1
        else:
            for c in range(1, 17):
                ws.cell(r, c).border = CELL_BORDER
            end_r = r
            r += 1

        # Blank spacer row before Total
        r += 1

        # Section dia totals row
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.cell(r, 7, 'Total').font = _font(10, bold=True)
        ws.cell(r, 7).alignment = Alignment(horizontal='center')
        for col_offset in range(len(STEEL_DIAMETERS)):
            col_idx = 9 + col_offset
            col_let = get_column_letter(col_idx)
            cell = ws.cell(r, col_idx, f'=SUM({col_let}{start_r}:{col_let}{end_r})')
            cell.font = _font(10, bold=True)
            cell.number_format = FMT_WEIGHT_TOTAL
            cell.alignment = Alignment(horizontal='right')
        for c in range(1, 17):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = TOTAL_FILL
        total_row_idx = r
        section_total_rows.append(total_row_idx)
        r += 2

        # Total Weight row
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.cell(r, 9, 'Total Weight').font = _font(10, bold=True)
        ws.cell(r, 9).alignment = Alignment(horizontal='center')
        wcell = ws.cell(r, 12, f'=SUM(I{total_row_idx}:P{total_row_idx})')
        wcell.font = _font(10, bold=True)
        wcell.number_format = FMT_WEIGHT_TOTAL
        wcell.alignment = Alignment(horizontal='right')
        for c in range(9, 13):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL
        section_total_cells[sec.id] = f'L{r}'
        r += 2

    grand_total_cell = None
    if section_total_rows:
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        ws.cell(r, 7, 'Grand Total (Kg)').font = _font(10, bold=True)
        ws.cell(r, 7).alignment = Alignment(horizontal='center')
        for col_offset in range(len(STEEL_DIAMETERS)):
            col_idx = 9 + col_offset
            col_let = get_column_letter(col_idx)
            terms = '+'.join(f'{col_let}{tr}' for tr in section_total_rows)
            cell = ws.cell(r, col_idx, f'={terms}')
            cell.font = _font(10, bold=True)
            cell.number_format = FMT_WEIGHT_TOTAL
            cell.alignment = Alignment(horizontal='right')
        for c in range(1, 17):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL
        gt_row = r
        r += 1
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.cell(r, 9, 'Grand Total Weight (Kg)').font = _font(10, bold=True)
        ws.cell(r, 9).alignment = Alignment(horizontal='center')
        gcell = ws.cell(r, 12, f'=SUM(I{gt_row}:P{gt_row})')
        gcell.font = _font(10, bold=True)
        gcell.number_format = FMT_WEIGHT_TOTAL
        gcell.alignment = Alignment(horizontal='right')
        for c in range(9, 13):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL
        grand_total_cell = f'L{r}'

    return section_total_cells, grand_total_cell


def _populate_abstract_sheet(
    ws,
    bill: Bill,
    measurement_total_rows: dict[int, int],
    steel_section_total_cells: dict[int, str],
    steel_grand_total_cell: str | None,
    paper_size: str = 'a4',
):
    _configure_page_setup(ws, ws.ORIENTATION_PORTRAIT, paper_size=paper_size)

    col_widths = {'A': 3, 'B': 8, 'C': 28, 'D': 9, 'E': 15, 'F': 15, 'G': 20, 'H': 15}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells('B2:H2')
    ws['B2'] = bill.contractor_name.upper()
    ws['B2'].font = _font(16, bold=True)
    ws['B2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 24

    ws.merge_cells('B3:H3')
    ws['B3'] = bill.contractor_address
    ws['B3'].font = _font(10)
    ws['B3'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('B4:D4')
    ws['B4'] = f'Mob.no.- {bill.contractor_phone}'
    ws['B4'].font = _font(9, bold=True)
    ws['B4'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[4].height = 18

    ws.merge_cells('E4:H4')
    ws['E4'] = f'E Mail :- {bill.contractor_email}'
    ws['E4'].font = _font(10, bold=True)
    ws['E4'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('B5:H5')
    ws['B5'] = 'ABSTRACT SHEET'
    ws['B5'].font = _font(12, bold=True)
    ws['B5'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[5].height = 18

    ws.merge_cells('B6:E6')
    ws['B6'] = f'Name of the Company:- {bill.client_name}'
    ws['B6'].font = _font(10, bold=True)
    ws['B6'].alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells('G6:H6')
    ws['G6'] = f'Date- {bill.bill_date.strftime("%d-%m-%Y")}'
    ws['G6'].font = _font(10, bold=True)
    ws['G6'].alignment = Alignment(horizontal='center', vertical='center')

    ws['B7'] = bill.building_name
    ws['B7'].font = _font(11, bold=True)
    ws.merge_cells('E7:F7')
    ws['E7'] = bill.bill_number
    ws['E7'].font = _font(11, bold=True)
    ws['E7'].alignment = Alignment(horizontal='center', vertical='center')

    headers = [
        ('B8', 'S. No.'),
        ('C8', 'Description'),
        ('D8', 'UNIT'),
        ('E8', 'QUANTITY'),
        ('F8', 'RATE'),
        ('G8', 'AMOUNT'),
        ('H8', 'REMARK'),
    ]
    for ref, label in headers:
        cell = ws[ref]
        cell.value = label
        cell.font = _font(11, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = HEADER_FILL

    _apply_border_range(ws, 2, 2, 8, 8)

    items = list(bill.abstract_items.all())
    start_r = 10
    r = start_r
    for item in items:
        ws.cell(r, 2, item.serial_no).alignment = Alignment(horizontal='center')
        ws.cell(r, 3, item.description).alignment = Alignment(horizontal='left')
        ws.cell(r, 4, item.unit).alignment = Alignment(horizontal='center')

        qty_formula_or_val = float(item.quantity)
        if item.source_type == AbstractItem.SOURCE_MEASUREMENT and item.measurement_section_id in measurement_total_rows:
            m_row = measurement_total_rows[item.measurement_section_id]
            qty_formula_or_val = f'=ROUND(MEASUREMENT!H{m_row}, 2)' if item.round_quantity else f'=MEASUREMENT!H{m_row}'
        elif item.source_type == AbstractItem.SOURCE_SARIYA_KG:
            ref_cell = (
                steel_section_total_cells.get(item.steel_section_id)
                if item.steel_section_id
                else steel_grand_total_cell
            )
            if ref_cell:
                qty_formula_or_val = f'=ROUND(SARIYA!{ref_cell}, 2)' if item.round_quantity else f'=SARIYA!{ref_cell}'
        elif item.source_type == AbstractItem.SOURCE_SARIYA_MT:
            ref_cell = (
                steel_section_total_cells.get(item.steel_section_id)
                if item.steel_section_id
                else steel_grand_total_cell
            )
            if ref_cell:
                qty_formula_or_val = (
                    f'=ROUND(SARIYA!{ref_cell}/1000, 2)' if item.round_quantity else f'=SARIYA!{ref_cell}/1000'
                )

        qcell = ws.cell(r, 5, qty_formula_or_val)
        qcell.number_format = FMT_QTY
        qcell.alignment = Alignment(horizontal='right')
        rcell = ws.cell(r, 6, float(item.rate))
        rcell.number_format = FMT_INR
        rcell.alignment = Alignment(horizontal='right')
        acell = ws.cell(r, 7, f'=E{r}*F{r}')
        acell.number_format = FMT_INR
        acell.alignment = Alignment(horizontal='right')
        ws.cell(r, 8, item.remark)

        for c in range(2, 9):
            ws.cell(r, c).font = _font(10)
            ws.cell(r, c).border = CELL_BORDER
        r += 1

    if not items:
        for c in range(2, 9):
            ws.cell(r, c).border = CELL_BORDER
        end_r = r
        r += 1
    else:
        end_r = r - 1

    # Blank row before Total
    _apply_border_range(ws, 2, r, 8, r)
    r += 1

    # Total
    total_row = r
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, 'Total').font = _font(10, bold=True)
    ws.cell(r, 5).alignment = Alignment(horizontal='center')
    tcell = ws.cell(r, 7, f'=SUM(G{start_r}:G{end_r})')
    tcell.font = _font(10, bold=True)
    tcell.number_format = FMT_INR
    tcell.alignment = Alignment(horizontal='right')
    for c in range(2, 9):
        ws.cell(r, c).border = CELL_BORDER
        ws.cell(r, c).fill = TOTAL_FILL
    r += 1

    # SGST
    sgst_row = r
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, f'S GST  {bill.sgst_rate:g}%').font = _font(10)
    ws.cell(r, 5).alignment = Alignment(horizontal='center')
    scell = ws.cell(r, 7, f'=G{total_row}*{float(bill.sgst_rate)}%')
    scell.font = _font(10)
    scell.number_format = FMT_INR
    scell.alignment = Alignment(horizontal='right')
    for c in range(2, 9):
        ws.cell(r, c).border = CELL_BORDER
    r += 1

    # CGST
    cgst_row = r
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, f'C GST  {bill.cgst_rate:g}%').font = _font(10)
    ws.cell(r, 5).alignment = Alignment(horizontal='center')
    ccell = ws.cell(r, 7, f'=G{total_row}*{float(bill.cgst_rate)}%')
    ccell.font = _font(10)
    ccell.number_format = FMT_INR
    ccell.alignment = Alignment(horizontal='right')
    for c in range(2, 9):
        ws.cell(r, c).border = CELL_BORDER
    r += 1

    # Grand Total
    grand_total_row = r
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, 'Grand Total').font = _font(10, bold=True)
    ws.cell(r, 5).alignment = Alignment(horizontal='center')
    gcell = ws.cell(r, 7, f'=SUM(G{total_row}:G{cgst_row})')
    gcell.font = _font(10, bold=True)
    gcell.number_format = FMT_INR
    gcell.alignment = Alignment(horizontal='right')
    for c in range(2, 9):
        ws.cell(r, c).border = CELL_BORDER
        ws.cell(r, c).fill = GRAND_FILL

    if bill.apply_tds:
        r += 1
        tds_row = r
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, 'Less: TDS 1%').font = _font(10)
        ws.cell(r, 5).alignment = Alignment(horizontal='center')
        tdscell = ws.cell(r, 7, f'=G{total_row}*1%')
        tdscell.font = _font(10)
        tdscell.number_format = FMT_INR
        tdscell.alignment = Alignment(horizontal='right')
        for c in range(2, 9):
            ws.cell(r, c).border = CELL_BORDER

        r += 1
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, 'Net Payable').font = _font(10, bold=True)
        ws.cell(r, 5).alignment = Alignment(horizontal='center')
        ncell = ws.cell(r, 7, f'=G{grand_total_row}-G{tds_row}')
        ncell.font = _font(10, bold=True)
        ncell.number_format = FMT_INR
        ncell.alignment = Alignment(horizontal='right')
        for c in range(2, 9):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL


def _parse_date_from_text(text: str) -> datetime.date:
    if not text:
        return datetime.date.today()
    match = re.search(r'(\d{1,2})[-/](\d{1,2})[-/](\d{4})', str(text))
    if match:
        d, m, y = map(int, match.groups())
        try:
            return datetime.date(y, m, d)
        except ValueError:
            pass
    return datetime.date.today()


def _clean_label_value(text: str) -> str:
    if not text:
        return ''
    s = str(text).strip()
    for sep in (':-', ':', '-'):
        if sep in s:
            return s.split(sep, 1)[1].strip()
    return s


def _to_decimal(val, default=None):
    if val is None or str(val).strip() == '':
        return default
    try:
        return Decimal(str(val).strip())
    except Exception:
        return default


def import_bill_from_workbook(file_obj, work_site: WorkSite | None = None) -> Bill:
    """Import an Excel file formatted like AQ_RA_2.xlsx into a new Bill under a WorkSite."""
    wb_val = openpyxl.load_workbook(file_obj, data_only=True)
    if hasattr(file_obj, 'seek'):
        file_obj.seek(0)

    contractor_name = 'MALLICK CONSTRUCTION'
    contractor_tagline = 'Contractor'
    contractor_address = 'Mana, word no. 15 Block -18, H No. 152, Mana Camp, Raipur Chhattisgarh 492005'
    contractor_phone = '8085407804, 7797775199'
    contractor_email = 'Parikshitmallicxxx@gamil.com'
    client_name = 'Client'
    building_name = 'Building'
    bill_number = 'R.A Bill No.1'
    bill_date = datetime.date.today()
    sgst_rate = Decimal('9.00')
    cgst_rate = Decimal('9.00')
    apply_tds = False

    abstract_rows_data = []
    if 'ABSTRACT' in wb_val.sheetnames:
        ws = wb_val['ABSTRACT']
        if ws['B2'].value:
            contractor_name = str(ws['B2'].value).strip()
        if ws['B3'].value:
            contractor_address = str(ws['B3'].value).strip()
        if ws['B4'].value:
            contractor_phone = _clean_label_value(str(ws['B4'].value))
        if ws['E4'].value:
            contractor_email = _clean_label_value(str(ws['E4'].value))
        if ws['B6'].value:
            client_name = _clean_label_value(str(ws['B6'].value))
        if ws['G6'].value:
            bill_date = _parse_date_from_text(str(ws['G6'].value))
        if ws['B7'].value:
            building_name = str(ws['B7'].value).strip()
        if ws['E7'].value:
            bill_number = str(ws['E7'].value).strip()

        # Find header row with 'Description'
        header_row = 8
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 3).value or '').strip().lower() == 'description':
                header_row = r
                break

        for r in range(header_row + 1, ws.max_row + 1):
            label_e = str(ws.cell(r, 5).value or '').strip()
            low_e = label_e.lower()
            if low_e == 'total':
                continue
            if 'gst' in low_e:
                pct_match = re.search(r'(\d+(?:\.\d+)?)\s*%', label_e)
                if pct_match:
                    if low_e.startswith('s'):
                        sgst_rate = Decimal(pct_match.group(1))
                    elif low_e.startswith('c'):
                        cgst_rate = Decimal(pct_match.group(1))
                continue
            if 'grand total' in low_e:
                continue
            if 'tds' in low_e:
                apply_tds = True
                continue
            if 'net payable' in low_e:
                continue

            desc = ws.cell(r, 3).value
            qty = _to_decimal(ws.cell(r, 5).value)
            rate = _to_decimal(ws.cell(r, 6).value)
            if desc and (qty is not None or rate is not None):
                abstract_rows_data.append({
                    'serial_no': str(ws.cell(r, 2).value or '').strip(),
                    'description': str(desc).strip(),
                    'unit': str(ws.cell(r, 4).value or '').strip(),
                    'manual_quantity': qty if qty is not None else Decimal('0'),
                    'rate': rate if rate is not None else Decimal('0'),
                    'remark': str(ws.cell(r, 8).value or '').strip(),
                })

    if work_site is None:
        work_site = WorkSite.get_or_create_for_names(client_name, building_name)

    bill = Bill.objects.create(
        work_site=work_site,
        contractor_name=contractor_name,
        contractor_tagline=contractor_tagline,
        contractor_address=contractor_address,
        contractor_phone=contractor_phone,
        contractor_email=contractor_email,
        client_name=client_name,
        building_name=building_name,
        bill_number=bill_number,
        bill_date=bill_date,
        sgst_rate=sgst_rate,
        cgst_rate=cgst_rate,
        apply_tds=apply_tds,
    )

    for idx, item in enumerate(abstract_rows_data, start=1):
        AbstractItem.objects.create(
            bill=bill,
            serial_no=item['serial_no'],
            description=item['description'],
            unit=item['unit'],
            source_type=AbstractItem.SOURCE_MANUAL,
            round_quantity=False,
            manual_quantity=item['manual_quantity'],
            rate=item['rate'],
            remark=item['remark'],
            order=idx,
        )

    # Parse MEASUREMENT
    if 'MEASUREMENT' in wb_val.sheetnames:
        ws = wb_val['MEASUREMENT']
        if ws['A3'].value:
            tag = str(ws['A3'].value).strip()
            if tag:
                bill.contractor_tagline = 'Contractor' if 'constractor' in tag.lower() else tag
                bill.save(update_fields=['contractor_tagline'])

        header_row = 10
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 2).value or '').strip().lower() == 'particulars':
                header_row = r
                break

        current_rows = []
        current_sec_title = None
        current_sec_serial = None
        sec_idx = 1
        for r in range(header_row + 1, ws.max_row + 1):
            col_f_text = str(ws.cell(r, 6).value or '').strip().lower()
            if col_f_text == 'total':
                if current_rows or current_sec_title:
                    title = current_sec_title or next(
                        (x['particulars'] for x in current_rows if x['particulars']),
                        f'Section {sec_idx}',
                    )
                    sec = MeasurementSection.objects.create(
                        bill=bill,
                        serial_no=current_sec_serial or sec_idx,
                        title=title,
                        order=sec_idx,
                    )
                    for row_idx, rdata in enumerate(current_rows, start=1):
                        MeasurementRow.objects.create(section=sec, order=row_idx, **rdata)
                    sec_idx += 1
                    current_rows = []
                    current_sec_title = None
                    current_sec_serial = None
                continue

            col_a_val = ws.cell(r, 1).value
            part = str(ws.cell(r, 2).value or '').strip()
            nos_1 = _to_decimal(ws.cell(r, 3).value)
            nos_2 = _to_decimal(ws.cell(r, 4).value)
            length = _to_decimal(ws.cell(r, 5).value)
            breadth = _to_decimal(ws.cell(r, 6).value)
            height = _to_decimal(ws.cell(r, 7).value)
            qty_val = ws.cell(r, 8).value
            remark = str(ws.cell(r, 9).value or '').strip()
            has_dims_or_qty = any(x is not None for x in (nos_1, nos_2, length, breadth, height, qty_val))

            if not has_dims_or_qty and part:
                if current_sec_title is None and not current_rows and col_a_val is not None:
                    try:
                        current_sec_serial = int(float(str(col_a_val).strip()))
                    except ValueError:
                        current_sec_serial = sec_idx
                    current_sec_title = part
                    continue
                current_rows.append({
                    'serial_no': str(col_a_val or '').strip(),
                    'particulars': part,
                    'nos_1': None,
                    'nos_2': None,
                    'length': None,
                    'breadth': None,
                    'height': None,
                    'is_header': True,
                    'remark': remark,
                })
                continue

            if any(x is not None for x in (nos_1, nos_2, length, breadth, height)) or part:
                current_rows.append({
                    'serial_no': str(col_a_val or '').strip(),
                    'particulars': part,
                    'nos_1': nos_1 if nos_1 is not None else Decimal('1'),
                    'nos_2': nos_2,
                    'length': length,
                    'breadth': breadth,
                    'height': height,
                    'remark': remark,
                })

        if current_rows or current_sec_title:
            title = current_sec_title or next(
                (x['particulars'] for x in current_rows if x['particulars']),
                f'Section {sec_idx}',
            )
            sec = MeasurementSection.objects.create(
                bill=bill,
                serial_no=current_sec_serial or sec_idx,
                title=title,
                order=sec_idx,
            )
            for row_idx, rdata in enumerate(current_rows, start=1):
                MeasurementRow.objects.create(section=sec, order=row_idx, **rdata)

    # Parse SARIYA
    if 'SARIYA' in wb_val.sheetnames:
        ws = wb_val['SARIYA']
        header_row = 4
        for r in range(1, min(ws.max_row + 1, 15)):
            if 'dia' in str(ws.cell(r, 3).value or '').strip().lower():
                header_row = r
                break

        current_sec = None
        sec_order = 1
        row_order = 1
        for r in range(header_row + 1, ws.max_row + 1):
            col_a = ws.cell(r, 1).value
            col_b = str(ws.cell(r, 2).value or '').strip()
            col_c = ws.cell(r, 3).value
            col_g_text = str(ws.cell(r, 7).value or '').strip().lower()
            col_i_text = str(ws.cell(r, 9).value or '').strip().lower()

            if col_g_text == 'total' or 'total' in col_i_text:
                continue

            dia_val = _to_decimal(col_c)
            if col_a is not None and col_b and dia_val is None:
                try:
                    s_no = int(float(str(col_a).strip()))
                except ValueError:
                    s_no = sec_order
                current_sec = SteelSection.objects.create(
                    bill=bill,
                    serial_no=s_no,
                    title=col_b,
                    order=sec_order,
                )
                sec_order += 1
                row_order = 1
                continue

            if dia_val is not None and int(dia_val) in STEEL_DIAMETERS:
                no_bars = _to_decimal(ws.cell(r, 6).value)
                cutting_len = _to_decimal(ws.cell(r, 7).value)
                calc_nos = str(ws.cell(r, 4).value or '').strip()
                if no_bars is None and calc_nos:
                    no_bars = parse_calc_nos(calc_nos) or Decimal('0')
                if no_bars is None:
                    no_bars = Decimal('0')
                if cutting_len is None:
                    cutting_len = Decimal('0')

                if no_bars == 0 and cutting_len == 0 and not col_b:
                    continue

                if current_sec is None:
                    current_sec = SteelSection.objects.create(
                        bill=bill, serial_no=1, title='Steel Work', order=1
                    )
                    sec_order = 2

                SteelRow.objects.create(
                    section=current_sec,
                    serial_no=str(col_a or '').strip(),
                    description=col_b,
                    diameter=int(dia_val),
                    calc_nos=calc_nos,
                    shape=str(ws.cell(r, 5).value or '').strip(),
                    no_of_bars=no_bars,
                    cutting_length=cutting_len,
                    order=row_order,
                )
                row_order += 1

    return bill


def parse_rate_list_workbook(file_obj) -> list[dict]:
    """Parse standard rate rows from RATE_LIST_2026.xlsm or compatible Excel rate sheet."""
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    ws = wb['RATE LIST'] if 'RATE LIST' in wb.sheetnames else wb.active

    header_row = 7
    desc_col, unit_col, rate_col, sno_col = 2, 3, 4, 1
    for r in range(1, min(ws.max_row + 1, 20)):
        row_texts = {c: str(ws.cell(r, c).value or '').strip().lower() for c in range(1, min(ws.max_column + 1, 10))}
        if any('description' in v for v in row_texts.values()) and any('rate' in v for v in row_texts.values()):
            header_row = r
            for c, txt in row_texts.items():
                if 's.no' in txt or 'sno' in txt or 'sl' in txt:
                    sno_col = c
                elif 'description' in txt:
                    desc_col = c
                elif 'unit' in txt:
                    unit_col = c
                elif 'rate' in txt:
                    rate_col = c
            break

    parsed = []
    seq = 1
    for r in range(header_row + 1, ws.max_row + 1):
        desc = str(ws.cell(r, desc_col).value or '').strip()
        if not desc:
            continue
        lower_desc = desc.lower()
        if lower_desc.startswith('note:') or lower_desc.startswith('note-') or 'authorized signatory' in lower_desc:
            break
        rate_val = _to_decimal(ws.cell(r, rate_col).value)
        if rate_val is None:
            continue
        sno_raw = str(ws.cell(r, sno_col).value or '').strip() or str(seq)
        unit = str(ws.cell(r, unit_col).value or '').strip()
        supports_height = 'labour' not in lower_desc
        parsed.append({
            'serial_no': sno_raw,
            'description': desc,
            'unit': unit,
            'rate': rate_val.quantize(Decimal('0.01')),
            'supports_height_escalation': supports_height,
        })
        seq += 1

    return parsed


def sync_rate_list_from_reference(ref_path) -> int:
    """Sync RateListItem master table from RATE_LIST_2026.xlsm (or fallback defaults)."""
    rows = []
    if ref_path and ref_path.exists():
        with ref_path.open('rb') as f:
            rows = parse_rate_list_workbook(f)

    if not rows:
        rows = [
            {
                'serial_no': sno,
                'description': desc,
                'unit': unit,
                'rate': rate,
                'supports_height_escalation': supports_height,
            }
            for sno, desc, unit, rate, supports_height in DEFAULT_RATE_LIST_2026
        ]

    count = 0
    for idx, item_data in enumerate(rows, start=1):
        obj, _created = RateListItem.objects.update_or_create(
            description=item_data['description'],
            defaults={
                'serial_no': item_data['serial_no'],
                'unit': item_data['unit'],
                'rate': item_data['rate'],
                'supports_height_escalation': item_data['supports_height_escalation'],
                'is_active': True,
                'order': idx,
            },
        )
        if obj:
            count += 1
    return count


def export_quotation_to_workbook(quotation: SiteQuotation, paper_size: str = 'a4') -> openpyxl.Workbook:
    """Export a SiteQuotation into a formatted per-unit rate workbook modeled on RATE_LIST_2026.xlsm."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'QUOTATION'
    _configure_page_setup(ws, ws.ORIENTATION_PORTRAIT, paper_size=paper_size)

    col_widths = {'A': 8, 'B': 42, 'C': 12, 'D': 18, 'E': 18, 'F': 20}
    max_col = 6
    last_let = 'F'

    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells(f'A1:{last_let}1')
    ws['A1'] = quotation.contractor_name.upper()
    ws['A1'].font = _font(18, bold=True)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 26

    ws.merge_cells(f'A2:{last_let}2')
    ws['A2'] = quotation.contractor_address
    ws['A2'].font = _font(10, bold=True)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A3:C3')
    ws['A3'] = f'MOB:- {quotation.contractor_phone}'
    ws['A3'].font = _font(10, bold=True)
    ws['A3'].alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells(f'D3:{last_let}3')
    gst_part = f' | GST NO:- {quotation.contractor_gstin}' if quotation.contractor_gstin else ''
    ws['D3'] = f'EMAIL:- {quotation.contractor_email}{gst_part}'
    ws['D3'].font = _font(10, bold=True)
    ws['D3'].alignment = Alignment(horizontal='right', vertical='center')

    ws.merge_cells(f'A4:{last_let}4')
    ws['A4'] = 'SITE RATE QUOTATION'
    ws['A4'].font = _font(13, bold=True)
    ws['A4'].alignment = Alignment(horizontal='center', vertical='center')
    ws['A4'].fill = HEADER_FILL
    ws.row_dimensions[4].height = 22

    ws.merge_cells('A5:C5')
    ws['A5'] = f'Quotation No.: {quotation.quotation_number}'
    ws['A5'].font = _font(10, bold=True)
    ws.merge_cells(f'D5:{last_let}5')
    ws['D5'] = f'Date: {quotation.quotation_date.strftime("%d-%m-%Y")}'
    ws['D5'].font = _font(10, bold=True)
    ws['D5'].alignment = Alignment(horizontal='right', vertical='center')

    ws.merge_cells(f'A6:{last_let}6')
    ws['A6'] = f'Subject: {quotation.subject}'
    ws['A6'].font = _font(10, bold=True)

    _apply_border_range(ws, 1, 1, max_col, 6)

    header_row = 8
    headers = ['S.No.', 'Work Description', 'Unit', 'Height Level', 'Rate / Unit (₹)', 'Remark']

    ws.row_dimensions[header_row].height = 22
    for idx, label in enumerate(headers, start=1):
        cell = ws.cell(header_row, idx, label)
        cell.font = _font(10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = HEADER_FILL
        cell.border = CELL_BORDER

    items = list(quotation.items.all())
    r = header_row + 1
    for idx, item in enumerate(items, start=1):
        ws.cell(r, 1, item.serial_no or str(idx)).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 2, item.description).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.cell(r, 3, item.unit).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 4, item.height_label).alignment = Alignment(horizontal='center', vertical='center')

        rcell = ws.cell(r, 5, float(item.rate))
        rcell.number_format = FMT_INR
        rcell.alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(r, 6, item.remark).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        for c in range(1, max_col + 1):
            ws.cell(r, c).font = _font(10)
            ws.cell(r, c).border = CELL_BORDER
        r += 1

    # Terms & Conditions
    if quotation.terms_and_conditions:
        r += 1
        ws.merge_cells(f'A{r}:{last_let}{r + 2}')
        tcell = ws[f'A{r}']
        tcell.value = quotation.terms_and_conditions
        tcell.font = _font(10, bold=True)
        tcell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        r += 4

    # Signatory
    r += 1
    ws.merge_cells(f'D{r}:{last_let}{r}')
    ws[f'D{r}'] = 'AUTHORIZED SIGNATORY'
    ws[f'D{r}'].font = _font(10, bold=True)
    ws[f'D{r}'].alignment = Alignment(horizontal='center', vertical='center')
    r += 1
    ws.merge_cells(f'D{r}:{last_let}{r}')
    ws[f'D{r}'] = quotation.contractor_name.upper()
    ws[f'D{r}'].font = _font(11, bold=True)
    ws[f'D{r}'].alignment = Alignment(horizontal='center', vertical='center')

    return wb


def export_payments_to_workbook(payments, company, filter_summary: str = '') -> openpyxl.Workbook:
    """Export filtered IndividualPayment records to a styled Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'INDIVIDUAL PAYMENTS'
    ws.views.sheetView[0].showGridLines = True

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    widths = {1: 8, 2: 14, 3: 24, 4: 16, 5: 16, 6: 24, 7: 18, 8: 44}
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.merge_cells('A1:H1')
    ws['A1'] = f'{company.name} — Individual Payments Register'
    ws['A1'].font = _font(14, bold=True)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 24

    ws.merge_cells('A2:H2')
    ws['A2'] = filter_summary or 'All Recorded Payments'
    ws['A2'].font = _font(10)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 18

    header_row = 4
    headers = ['S.No.', 'Date', 'Person Name', 'Amount (₹)', 'Mode', 'Work Site', 'Ref / UTR No.', 'Reason Given']
    ws.row_dimensions[header_row].height = 22
    for idx, label in enumerate(headers, start=1):
        cell = ws.cell(header_row, idx, label)
        cell.font = _font(10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = HEADER_FILL
        cell.border = CELL_BORDER

    r = header_row + 1
    start_r = r
    for idx, p in enumerate(payments, start=1):
        ws.cell(r, 1, idx).alignment = Alignment(horizontal='center', vertical='center')
        dcell = ws.cell(r, 2, p.payment_date)
        dcell.number_format = 'DD-MM-YYYY'
        dcell.alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 3, p.person_name).alignment = Alignment(horizontal='left', vertical='center')
        acell = ws.cell(r, 4, float(p.amount))
        acell.number_format = FMT_INR
        acell.alignment = Alignment(horizontal='right', vertical='center')
        ws.cell(r, 5, p.get_payment_mode_display()).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 6, p.work_site.name if p.work_site else 'General').alignment = Alignment(
            horizontal='left', vertical='center'
        )
        ws.cell(r, 7, p.reference_no or '—').alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(r, 8, p.reason).alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        for c in range(1, 9):
            ws.cell(r, c).font = _font(10)
            ws.cell(r, c).border = CELL_BORDER
        r += 1

    if not payments:
        ws.merge_cells(f'A{r}:H{r}')
        ws.cell(r, 1, 'No payment records match the selected filters.').alignment = Alignment(
            horizontal='center', vertical='center'
        )
        for c in range(1, 9):
            ws.cell(r, c).border = CELL_BORDER
        r += 1
    else:
        end_r = r - 1
        ws.merge_cells(f'A{r}:C{r}')
        ws.cell(r, 1, f'TOTAL ({len(payments)} entries)').font = _font(10, bold=True)
        ws.cell(r, 1).alignment = Alignment(horizontal='center', vertical='center')
        tcell = ws.cell(r, 4, f'=SUM(D{start_r}:D{end_r})')
        tcell.font = _font(10, bold=True)
        tcell.number_format = FMT_INR
        tcell.alignment = Alignment(horizontal='right', vertical='center')
        for c in range(1, 9):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL

    return wb


def _parse_supply_date(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%m-%d-%y', '%m/%d/%y', '%m-%d-%Y', '%m/%d/%Y'):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _parse_supply_time(val):
    if isinstance(val, datetime.time):
        return val.replace(microsecond=0)
    if isinstance(val, datetime.datetime):
        return val.time().replace(microsecond=0)
    if isinstance(val, (int, float)) and 0 <= float(val) < 1:
        total_secs = int(round(float(val) * 86400))
        hrs, rem = divmod(total_secs, 3600)
        mins = rem // 60
        return datetime.time(hrs % 24, mins)
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ('%H:%M:%S', '%H:%M', '%I:%M %p', '%I:%M%p'):
        try:
            return datetime.datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


def export_supply_bill_to_workbook(supply_bill: SupplyBill, paper_size: str = 'a4') -> openpyxl.Workbook:
    """Build an Excel workbook for a SupplyBill matching supply_ref.xlsx columns + totals."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'SUPPLY BILL'
    ws.views.sheetView[0].showGridLines = True
    _configure_page_setup(ws, ws.ORIENTATION_LANDSCAPE, paper_size=paper_size)

    selected_cats = supply_bill.selected_categories
    cat_widths = {'carpenter': 10, 'mistri': 9, 'labour': 9, 'supervisor': 11}
    base_left_cols = [('S.No', 6), ('Description', 24), ('Date', 12)]
    cat_cols_meta = []
    for idx, cat in enumerate(selected_cats, start=4):
        cat_cols_meta.append({
            **cat,
            'col_idx': idx,
            'col_let': get_column_letter(idx),
            'width': cat_widths.get(cat['key'], 10),
        })
    right_cols = [
        ('Work Details', 22),
        ('Machines Used', 22),
        ('Time in', 10),
        ('Time out', 10),
        ('Amount (₹)', 14),
    ]
    all_cols = base_left_cols + [(c['label'], c['width']) for c in cat_cols_meta] + right_cols
    total_cols = len(all_cols)
    last_let = get_column_letter(total_cols)
    work_col = 4 + len(cat_cols_meta)
    mach_col = work_col + 1
    tin_col = work_col + 2
    tout_col = work_col + 3
    amt_col = work_col + 4
    amt_let = get_column_letter(amt_col)
    tin_let = get_column_letter(tin_col)
    tout_let = get_column_letter(tout_col)
    left_meta_end_let = get_column_letter(max(4, amt_col - 3))
    right_meta_start_let = get_column_letter(min(total_cols, amt_col - 2))

    for idx, (_, w) in enumerate(all_cols, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.merge_cells(f'A2:{last_let}2')
    ws['A2'] = supply_bill.contractor_name.upper()
    ws['A2'].font = _font(14, bold=True)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 22

    ws.merge_cells(f'A3:{last_let}3')
    ws['A3'] = f'{supply_bill.contractor_address} | Mob: {supply_bill.contractor_phone}'
    ws['A3'].font = _font(9)
    ws['A3'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(f'A4:{last_let}4')
    ws['A4'] = f'LABOUR & MACHINE SUPPLY BILL — {supply_bill.bill_number}'
    ws['A4'].font = _font(11, bold=True)
    ws['A4'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(f'A5:{left_meta_end_let}5')
    ws['A5'] = f'Company: {supply_bill.client_name} | Site: {supply_bill.building_name}'
    ws['A5'].font = _font(10, bold=True)
    ws.merge_cells(f'{right_meta_start_let}5:{last_let}5')
    period_str = ''
    if supply_bill.period_from or supply_bill.period_to:
        p_from = supply_bill.period_from.strftime('%d-%m-%Y') if supply_bill.period_from else '-'
        p_to = supply_bill.period_to.strftime('%d-%m-%Y') if supply_bill.period_to else '-'
        period_str = f' | Period: {p_from} to {p_to}'
    ws[f'{right_meta_start_let}5'] = f'Bill Date: {supply_bill.bill_date.strftime("%d-%m-%Y")}{period_str}'
    ws[f'{right_meta_start_let}5'].font = _font(10, bold=True)
    ws[f'{right_meta_start_let}5'].alignment = Alignment(horizontal='right', vertical='center')

    header_row = 7
    ws.row_dimensions[header_row].height = 24
    for idx, (label, _) in enumerate(all_cols, start=1):
        cell = ws.cell(header_row, idx, label)
        cell.font = _font(10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.fill = HEADER_FILL
        cell.border = CELL_BORDER

    items = list(supply_bill.items.all())
    r = header_row + 1
    start_r = r

    for idx, item in enumerate(items, start=1):
        ws.cell(r, 1, idx).alignment = Alignment(horizontal='center')
        ws.cell(r, 2, item.description)
        dcell = ws.cell(r, 3, item.work_date)
        if item.work_date:
            dcell.number_format = 'DD-MM-YYYY'
        dcell.alignment = Alignment(horizontal='center')

        item_vals = item.category_values
        for cm in cat_cols_meta:
            val = item_vals.get(cm['key'])
            ncell = ws.cell(r, cm['col_idx'], float(val or 0) if val else None)
            ncell.number_format = FMT_NOS
            ncell.alignment = Alignment(horizontal='center')

        ws.cell(r, work_col, item.work_details)
        ws.cell(r, mach_col, item.machines_used)

        tin = ws.cell(r, tin_col, item.time_in)
        if item.time_in:
            tin.number_format = 'h:mm'
        tin.alignment = Alignment(horizontal='center')

        tout = ws.cell(r, tout_col, item.time_out)
        if item.time_out:
            tout.number_format = 'h:mm'
        tout.alignment = Alignment(horizontal='center')

        if cat_cols_meta:
            amt_formula = '=' + '+'.join(f"{cm['col_let']}{r}*{float(cm['rate'])}" for cm in cat_cols_meta)
        else:
            amt_formula = 0
        acell = ws.cell(r, amt_col, amt_formula)
        acell.number_format = FMT_INR
        acell.alignment = Alignment(horizontal='right')

        for c in range(1, total_cols + 1):
            ws.cell(r, c).font = _font(10)
            ws.cell(r, c).border = CELL_BORDER
        r += 1

    if not items:
        for c in range(1, total_cols + 1):
            ws.cell(r, c).border = CELL_BORDER
        end_r = r
        r += 1
    else:
        end_r = r - 1

    # Totals row
    ws.merge_cells(f'A{r}:C{r}')
    ws.cell(r, 1, 'Total Shifts / Amount').font = _font(10, bold=True)
    ws.cell(r, 1).alignment = Alignment(horizontal='center')
    for cm in cat_cols_meta:
        col_let = cm['col_let']
        cell = ws.cell(r, cm['col_idx'], f'=SUM({col_let}{start_r}:{col_let}{end_r})')
        cell.font = _font(10, bold=True)
        cell.number_format = FMT_NOS
        cell.alignment = Alignment(horizontal='center')

    sub_row = r
    sub_cell = ws.cell(r, amt_col, f'=SUM({amt_let}{start_r}:{amt_let}{end_r})')
    sub_cell.font = _font(10, bold=True)
    sub_cell.number_format = FMT_INR
    sub_cell.alignment = Alignment(horizontal='right')
    for c in range(1, total_cols + 1):
        ws.cell(r, c).border = CELL_BORDER
        ws.cell(r, c).fill = TOTAL_FILL

    # Rate summary row
    r += 1
    ws.merge_cells(f'A{r}:C{r}')
    ws.cell(r, 1, 'Shift Rate (₹)').font = _font(9, bold=True)
    ws.cell(r, 1).alignment = Alignment(horizontal='center')
    for cm in cat_cols_meta:
        rcell = ws.cell(r, cm['col_idx'], float(cm['rate']))
        rcell.font = _font(9, bold=True)
        rcell.number_format = FMT_INR
        rcell.alignment = Alignment(horizontal='center')
    for c in range(1, total_cols + 1):
        ws.cell(r, c).border = CELL_BORDER

    if supply_bill.include_gst:
        r += 1
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, f'S GST {supply_bill.sgst_rate:g}%').font = _font(10)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        scell = ws.cell(r, amt_col, f'={amt_let}{sub_row}*{float(supply_bill.sgst_rate)}%')
        scell.number_format = FMT_INR
        scell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER

        r += 1
        cgst_row = r
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, f'C GST {supply_bill.cgst_rate:g}%').font = _font(10)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        ccell = ws.cell(r, amt_col, f'={amt_let}{sub_row}*{float(supply_bill.cgst_rate)}%')
        ccell.number_format = FMT_INR
        ccell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER

        r += 1
        grand_row = r
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, 'Grand Total').font = _font(10, bold=True)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        gcell = ws.cell(r, amt_col, f'=SUM({amt_let}{sub_row}:{amt_let}{cgst_row})')
        gcell.font = _font(10, bold=True)
        gcell.number_format = FMT_INR
        gcell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL
    else:
        r += 1
        grand_row = r
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, 'Grand Total').font = _font(10, bold=True)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        gcell = ws.cell(r, amt_col, f'={amt_let}{sub_row}')
        gcell.font = _font(10, bold=True)
        gcell.number_format = FMT_INR
        gcell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL

    if supply_bill.apply_tds:
        r += 1
        tds_row = r
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, 'Less: TDS 1%').font = _font(10)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        tcell = ws.cell(r, amt_col, f'={amt_let}{sub_row}*1%')
        tcell.number_format = FMT_INR
        tcell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER

        r += 1
        ws.merge_cells(f'{tin_let}{r}:{tout_let}{r}')
        ws.cell(r, tin_col, 'Net Payable').font = _font(10, bold=True)
        ws.cell(r, tin_col).alignment = Alignment(horizontal='right')
        ncell = ws.cell(r, amt_col, f'={amt_let}{grand_row}-{amt_let}{tds_row}')
        ncell.font = _font(10, bold=True)
        ncell.number_format = FMT_INR
        ncell.alignment = Alignment(horizontal='right')
        for c in range(tin_col, amt_col + 1):
            ws.cell(r, c).border = CELL_BORDER
            ws.cell(r, c).fill = GRAND_FILL

    # Build ABSTRACT sheet referencing SUPPLY BILL category totals
    ws_abs = wb.create_sheet('ABSTRACT', 0)
    ws_abs.views.sheetView[0].showGridLines = True
    _configure_page_setup(ws_abs, ws_abs.ORIENTATION_PORTRAIT, paper_size=paper_size)
    for col, w in {'A': 8, 'B': 30, 'C': 10, 'D': 16, 'E': 16, 'F': 20}.items():
        ws_abs.column_dimensions[col].width = w

    ws_abs.merge_cells('A2:F2')
    ws_abs['A2'] = supply_bill.contractor_name.upper()
    ws_abs['A2'].font = _font(15, bold=True)
    ws_abs['A2'].alignment = Alignment(horizontal='center', vertical='center')

    ws_abs.merge_cells('A3:F3')
    ws_abs['A3'] = supply_bill.contractor_address
    ws_abs['A3'].font = _font(10)
    ws_abs['A3'].alignment = Alignment(horizontal='center', vertical='center')

    ws_abs.merge_cells('A4:F4')
    ws_abs['A4'] = f'SUPPLY BILL ABSTRACT — {supply_bill.bill_number}'
    ws_abs['A4'].font = _font(12, bold=True)
    ws_abs['A4'].alignment = Alignment(horizontal='center', vertical='center')

    ws_abs.merge_cells('A5:D5')
    ws_abs['A5'] = f'Company: {supply_bill.client_name} | Site: {supply_bill.building_name}'
    ws_abs['A5'].font = _font(10, bold=True)
    ws_abs.merge_cells('E5:F5')
    ws_abs['E5'] = f'Date: {supply_bill.bill_date.strftime("%d-%m-%Y")}'
    ws_abs['E5'].font = _font(10, bold=True)
    ws_abs['E5'].alignment = Alignment(horizontal='right', vertical='center')

    abs_headers = ['S. No.', 'Section / Category', 'Unit', 'Total Qty / Shifts', 'Rate (₹)', 'Amount (₹)']
    for idx, label in enumerate(abs_headers, start=1):
        c = ws_abs.cell(7, idx, label)
        c.font = _font(10, bold=True)
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.fill = HEADER_FILL
        c.border = CELL_BORDER

    ar = 8
    abs_start = ar
    for s_no, cm in enumerate(cat_cols_meta, start=1):
        ws_abs.cell(ar, 1, s_no).alignment = Alignment(horizontal='center')
        ws_abs.cell(ar, 2, cm['label'])
        ws_abs.cell(ar, 3, 'Shift').alignment = Alignment(horizontal='center')
        qcell = ws_abs.cell(ar, 4, f"='SUPPLY BILL'!{cm['col_let']}{sub_row}")
        qcell.number_format = FMT_NOS
        qcell.alignment = Alignment(horizontal='right')
        rcell = ws_abs.cell(ar, 5, float(cm['rate']))
        rcell.number_format = FMT_INR
        rcell.alignment = Alignment(horizontal='right')
        acell = ws_abs.cell(ar, 6, f'=D{ar}*E{ar}')
        acell.number_format = FMT_INR
        acell.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).font = _font(10)
            ws_abs.cell(ar, c).border = CELL_BORDER
        ar += 1

    if cat_cols_meta:
        abs_end = ar - 1
        abs_sub_formula = f'=SUM(F{abs_start}:F{abs_end})'
    else:
        for c in range(1, 7):
            ws_abs.cell(ar, c).border = CELL_BORDER
        ar += 1
        abs_sub_formula = 0
    ws_abs.merge_cells(f'A{ar}:E{ar}')
    ws_abs.cell(ar, 1, 'Subtotal').font = _font(10, bold=True)
    ws_abs.cell(ar, 1).alignment = Alignment(horizontal='right')
    asub_cell = ws_abs.cell(ar, 6, abs_sub_formula)
    asub_cell.font = _font(10, bold=True)
    asub_cell.number_format = FMT_INR
    asub_cell.alignment = Alignment(horizontal='right')
    for c in range(1, 7):
        ws_abs.cell(ar, c).border = CELL_BORDER
        ws_abs.cell(ar, c).fill = TOTAL_FILL
    abs_sub_row = ar

    if supply_bill.include_gst:
        ar += 1
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, f'S GST {supply_bill.sgst_rate:g}%').alignment = Alignment(horizontal='right')
        sc = ws_abs.cell(ar, 6, f'=F{abs_sub_row}*{float(supply_bill.sgst_rate)}%')
        sc.number_format = FMT_INR
        sc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).font = _font(10)
            ws_abs.cell(ar, c).border = CELL_BORDER

        ar += 1
        abs_cgst_row = ar
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, f'C GST {supply_bill.cgst_rate:g}%').alignment = Alignment(horizontal='right')
        cc = ws_abs.cell(ar, 6, f'=F{abs_sub_row}*{float(supply_bill.cgst_rate)}%')
        cc.number_format = FMT_INR
        cc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).font = _font(10)
            ws_abs.cell(ar, c).border = CELL_BORDER

        ar += 1
        abs_grand_row = ar
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, 'Grand Total').font = _font(10, bold=True)
        ws_abs.cell(ar, 1).alignment = Alignment(horizontal='right')
        gc = ws_abs.cell(ar, 6, f'=SUM(F{abs_sub_row}:F{abs_cgst_row})')
        gc.font = _font(10, bold=True)
        gc.number_format = FMT_INR
        gc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).border = CELL_BORDER
            ws_abs.cell(ar, c).fill = GRAND_FILL
    else:
        ar += 1
        abs_grand_row = ar
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, 'Grand Total').font = _font(10, bold=True)
        ws_abs.cell(ar, 1).alignment = Alignment(horizontal='right')
        gc = ws_abs.cell(ar, 6, f'=F{abs_sub_row}')
        gc.font = _font(10, bold=True)
        gc.number_format = FMT_INR
        gc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).border = CELL_BORDER
            ws_abs.cell(ar, c).fill = GRAND_FILL

    if supply_bill.apply_tds:
        ar += 1
        abs_tds_row = ar
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, 'Less: TDS 1%').alignment = Alignment(horizontal='right')
        tc = ws_abs.cell(ar, 6, f'=F{abs_sub_row}*1%')
        tc.number_format = FMT_INR
        tc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).font = _font(10)
            ws_abs.cell(ar, c).border = CELL_BORDER

        ar += 1
        ws_abs.merge_cells(f'A{ar}:E{ar}')
        ws_abs.cell(ar, 1, 'Net Payable').font = _font(10, bold=True)
        ws_abs.cell(ar, 1).alignment = Alignment(horizontal='right')
        nc = ws_abs.cell(ar, 6, f'=F{abs_grand_row}-F{abs_tds_row}')
        nc.font = _font(10, bold=True)
        nc.number_format = FMT_INR
        nc.alignment = Alignment(horizontal='right')
        for c in range(1, 7):
            ws_abs.cell(ar, c).border = CELL_BORDER
            ws_abs.cell(ar, c).fill = GRAND_FILL

    return wb


def import_supply_bill_from_workbook(
    file_obj,
    work_site: WorkSite | None = None,
    client_name: str = '',
    building_name: str = '',
) -> SupplyBill:
    """Import an Excel file formatted like supply_ref.xlsx into a SupplyBill + SupplyBillItems."""
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    ws = wb['SUPPLY BILL'] if 'SUPPLY BILL' in wb.sheetnames else wb.active

    # Locate the header row containing Description & Date
    header_row = None
    col_map: dict[str, int] = {}
    for r in range(1, min(ws.max_row + 1, 25)):
        row_labels = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or '').strip().lower()
            if val:
                row_labels[val] = c
        if 'description' in row_labels and ('date' in row_labels or 'work details' in row_labels):
            header_row = r
            col_map = row_labels
            break

    if header_row is None:
        header_row = 2
        col_map = {
            'description': 1, 'date': 2, 'carpenter': 3, 'mistri': 4, 'labour': 5,
            'supervisor': 6, 'work details': 7, 'machines used': 8, 'time in': 9, 'time out': 10,
        }

    def _col(names):
        for n in names:
            if n in col_map:
                return col_map[n]
        return None

    c_desc = _col(('description',))
    c_date = _col(('date',))
    c_carp = _col(('carpenter',))
    c_mist = _col(('mistri',))
    c_lab = _col(('labour',))
    c_sup = _col(('supervisor',))
    c_work = _col(('work details', 'work detail'))
    c_mach = _col(('machines used', 'machine used', 'machines'))
    c_tin = _col(('time in',))
    c_tout = _col(('time out',))

    rows_data = []
    for r in range(header_row + 1, ws.max_row + 1):
        desc_val = str(ws.cell(r, c_desc).value or '').strip() if c_desc else ''
        if desc_val.lower().startswith('total') or desc_val.lower().startswith('shift rate'):
            break
        date_val = _parse_supply_date(ws.cell(r, c_date).value) if c_date else None
        carp = _to_decimal(ws.cell(r, c_carp).value, Decimal('0')) if c_carp else Decimal('0')
        mist = _to_decimal(ws.cell(r, c_mist).value, Decimal('0')) if c_mist else Decimal('0')
        lab = _to_decimal(ws.cell(r, c_lab).value, Decimal('0')) if c_lab else Decimal('0')
        sup = _to_decimal(ws.cell(r, c_sup).value, Decimal('0')) if c_sup else Decimal('0')
        wdet = str(ws.cell(r, c_work).value or '').strip() if c_work else ''
        mused = str(ws.cell(r, c_mach).value or '').strip() if c_mach else ''
        tin = _parse_supply_time(ws.cell(r, c_tin).value) if c_tin else None
        tout = _parse_supply_time(ws.cell(r, c_tout).value) if c_tout else None

        if any([desc_val, date_val, carp, mist, lab, sup, wdet, mused, tin, tout]):
            rows_data.append({
                'description': desc_val,
                'work_date': date_val,
                'carpenter': carp or Decimal('0'),
                'mistri': mist or Decimal('0'),
                'labour': lab or Decimal('0'),
                'supervisor': sup or Decimal('0'),
                'work_details': wdet,
                'machines_used': mused,
                'time_in': tin,
                'time_out': tout,
            })

    if work_site is None:
        c_name = (client_name or 'Client').strip()
        b_name = (building_name or (rows_data[0]['description'] if rows_data and rows_data[0]['description'] else 'Supply Work Site')).strip()
        work_site = WorkSite.get_or_create_for_names(c_name, b_name)

    from .models import CompanyProfile
    profile = CompanyProfile.get_default()
    dates = [rd['work_date'] for rd in rows_data if rd['work_date']]
    supply_bill = SupplyBill.objects.create(
        work_site=work_site,
        contractor_name=profile.name,
        contractor_tagline=profile.tagline,
        contractor_address=profile.address,
        contractor_phone=profile.phone,
        contractor_email=profile.email,
        contractor_gstin=profile.gstin,
        client_name=work_site.client_name,
        building_name=work_site.name,
        bill_date=max(dates) if dates else datetime.date.today(),
        period_from=min(dates) if dates else None,
        period_to=max(dates) if dates else None,
        sgst_rate=work_site.default_sgst_rate,
        cgst_rate=work_site.default_cgst_rate,
    )
    for idx, rd in enumerate(rows_data, start=1):
        SupplyBillItem.objects.create(supply_bill=supply_bill, order=idx, **rd)

    return supply_bill

