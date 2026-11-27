import json
from collections import defaultdict
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from report import append_row

VIM_FIELDS = {
    'invoiceVendorName': 'INV_VNDR_NME', 'invoiceNo': 'INV_NO',
    'invoiceDate': 'INV_DATE', 'invoiceDueDate': 'INV_DUE_DATE',
    'invoiceTotalNet': 'INV_TOTAL_NET', 'intTotalTax': 'INT_TOTAL_TAX',
    'invoiceTotalAmount': 'INV_TOTAL_AMT', 'invoiceCurrencyCode': 'INV_CCY_CDE',
    'invoiceType': 'INV_TYPE', 'tax_code': 'OCR_MARK_COL_4',
    'invoiceLocalTotalAmount': 'INV_LOC_TOTAL_AMT',
    'invoiceLocalTotalNet': 'INV_LOC_TOTAL_NET', 'invoiceLocalTotalTax': 'INV_LOC_TOTAL_TAX',
}
VIM_ALIASES = {
    'invoicenumber': 'INV_NO', 'invoiceissuedate': 'INV_DATE',
    'invoicetotaltax': 'INT_TOTAL_TAX', 'invoicecurrency': 'INV_CCY_CDE',
}
VIM_COLUMNS = {key.casefold(): value for key, value in VIM_FIELDS.items()} | VIM_ALIASES


def excel_value(value):
    return json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else value


def export_vim_comparison(run, marks, vim_rows, filename_key):
    book = Workbook()
    sheet = book.active
    code = run['scope']['code']
    sheet.title = ''.join('_' if c in '[]:*?/\\' else c for c in code)[:31].strip("'") or '对照明细'
    mappings = {column: rule['field'] for column, rule in run.get('mappings', {}).items()}
    cells = {}
    for cell in run['cells']:
        mappings.setdefault(cell['column'], cell['field'])
        cells[cell['document'], cell['column']] = cell
    order = {field: index for index, field in enumerate(VIM_FIELDS)}
    groups = sorted(mappings.items(), key=lambda pair: order.get(pair[1], len(order)))

    by_task = {row['TASK_ID']: row for row in vim_rows if row.get('TASK_ID')}
    by_file = defaultdict(list)
    for row in vim_rows:
        if row.get('FILE_NAME'):
            by_file[filename_key(row['FILE_NAME'])].append(row)
    document_keys = defaultdict(int)
    for doc in run['documents']:
        model = doc['model'] or {}
        document_keys[filename_key(model.get('filename') or doc['label'])] += 1

    append_row(sheet, ['任务ID', '文件名', *(value for label, field in groups for value in
                 (field if label == field else f'{label} → {field}', None, None))])
    append_row(sheet, [None, None, *(['FDDP', 'VIM', '参考'] * len(groups))])
    sheet.merge_cells('A1:A2')
    sheet.merge_cells('B1:B2')
    for column in range(3, sheet.max_column + 1, 3):
        sheet.merge_cells(start_row=1, end_row=1, start_column=column, end_column=column + 2)

    red = PatternFill('solid', fgColor='FFF54B45')
    blue = PatternFill('solid', fgColor='FF16C0FF')
    for doc in run['documents']:
        model = doc['model'] or {}
        name = model.get('filename') or doc['label']
        task = str(model.get('task') or '').strip()
        vim = by_task.get(task)
        file_key = filename_key(name)
        candidates = by_file[file_key]
        if vim is None and len(candidates) == 1 and document_keys[file_key] == 1:
            vim = candidates[0]
        vim = vim or {}
        values = [task or vim.get('TASK_ID'), name]
        fills = {}
        for label, field in groups:
            cell = cells.get((doc['id'], label))
            mark = marks.get(cell['id'], {}) if cell else {}
            verdict = mark.get('verdict', 'auto')
            if cell and (verdict == 'incorrect' or not cell['correct'] and verdict != 'correct'):
                fills[len(values) + 1] = blue if verdict == 'pending_business' else red
            vim_column = VIM_COLUMNS.get(field.casefold())
            if vim_column is None and label.upper() in vim and label.upper().startswith(('INV_', 'INT_', 'OCR_MARK_')):
                vim_column = label.upper()
            values.extend(excel_value(value) for value in (
                model.get('values', {}).get(field), vim.get(vim_column), doc['labelValues'].get(label)))
        append_row(sheet, values)
        for column, fill in fills.items():
            sheet.cell(sheet.max_row, column).fill = fill

    line = Side(style='thin', color='FFCFD5DF')
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical='center', horizontal='center' if cell.row <= 2 else 'left')
            cell.border = Border(bottom=line, right=line)
            if cell.row <= 2:
                cell.font = Font(bold=True)
                if cell.row == 1 or cell.column <= 2:
                    cell.fill = PatternFill('solid', fgColor='FFFFFF58')
    sheet.freeze_panes = 'C3'
    for i, column in enumerate(sheet.iter_cols(), 1):
        width = max((len(str(cell.value)) for cell in column if cell.value is not None), default=0)
        sheet.column_dimensions[get_column_letter(i)].width = min(46, max(13, width + 3))
    output = BytesIO()
    book.save(output)
    return output.getvalue()
