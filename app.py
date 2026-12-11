import json
import os
import sqlite3
import shutil
from collections import Counter, defaultdict
from contextlib import closing, contextmanager
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Literal
from uuid import uuid4
from urllib.parse import quote
from zipfile import BadZipFile, ZipFile

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from openpyxl import load_workbook
from pydantic import BaseModel, Field, field_validator

from pdf_preview import pages_directory, render_pdf, render_pdf_page
from pypdfium2 import PdfiumError

from report import export_report, export_special_tickets, export_issues
from vim_report import export_vim_comparison
from scoring import amount_field, compare, nonempty, parse_json_response, unpack_extraction

ROOT = Path(__file__).parent
DATA = Path(os.environ.get('FDDP_DATA_DIR', ROOT / 'data'))
DATA.mkdir(parents=True, exist_ok=True)
app = FastAPI()
app.mount('/static', StaticFiles(directory=ROOT / 'static'), name='static')
MEDIA = {'.pdf': 'application/pdf', '.png': 'image/png', '.jpg': 'image/jpeg',
         '.jpeg': 'image/jpeg', '.webp': 'image/webp'}


@contextmanager
def db():
    with closing(sqlite3.connect(DATA / 'review.sqlite3')) as connection, connection:
        yield connection


with db() as connection:
    connection.executescript("""
        CREATE TABLE IF NOT EXISTS runs (id TEXT PRIMARY KEY, payload TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS vim_results (
            company TEXT NOT NULL, task TEXT NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(company, task));
        CREATE TABLE IF NOT EXISTS round_vim_results (
            round INTEGER NOT NULL, company TEXT NOT NULL, task TEXT NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(round, company, task));
        INSERT OR IGNORE INTO round_vim_results SELECT 1, company, task, payload FROM vim_results;
        CREATE TABLE IF NOT EXISTS marks (
            run TEXT, cell INTEGER, payload TEXT NOT NULL, PRIMARY KEY(run, cell));
        CREATE TABLE IF NOT EXISTS special_tickets (
            run TEXT, document INTEGER, kind TEXT NOT NULL, note TEXT NOT NULL,
            PRIMARY KEY(run, document));
        CREATE TABLE IF NOT EXISTS review_issues (
            run TEXT NOT NULL, id TEXT NOT NULL, payload TEXT NOT NULL,
            PRIMARY KEY(run, id));
        CREATE TABLE IF NOT EXISTS originals (
            run TEXT, document INTEGER, name TEXT, token TEXT, PRIMARY KEY(run, document));
    """)


def update_amount_rules(connection):
    connection.execute('BEGIN IMMEDIATE')
    for run_id, payload in connection.execute('SELECT id, payload FROM runs').fetchall():
        run = json.loads(payload)
        changed = False
        for column, rule in run.get('mappings', {}).items():
            if rule['type'] != 'amount' and (amount_field(column) or amount_field(rule['field'])):
                rule['type'] = 'amount'
                changed = True
        for cell in run['cells']:
            if cell['type'] == 'amount' or not (amount_field(cell['column']) or amount_field(cell['field'])):
                continue
            cell['type'] = 'amount'
            if not cell.get('error'):
                cell['correct'], cell['reason'] = compare(cell['expected'], cell['actual'], 'amount')
            changed = True
        if changed:
            connection.execute('UPDATE runs SET payload=? WHERE id=?',
                               (json.dumps(run, ensure_ascii=False), run_id))


with db() as connection:
    update_amount_rules(connection)


def invalid(message):
    raise HTTPException(400, message)


def workbook(file):
    try:
        raw = file.file.read(25 * 1024 * 1024 + 1)
        if len(raw) > 25 * 1024 * 1024:
            invalid('Excel 文件超过 25 MB')
        with ZipFile(BytesIO(raw)) as archive:
            if sum(item.file_size for item in archive.infolist()) > 150 * 1024 * 1024:
                invalid('Excel 解压后超过 150 MB')
        return load_workbook(BytesIO(raw), read_only=True, data_only=True)
    except HTTPException:
        raise
    except (BadZipFile, ValueError, OSError, KeyError, SyntaxError) as error:
        raise HTTPException(400, '无法读取 Excel，请使用有效的 .xlsx 文件') from error


def headers(sheet):
    names = [str(value).strip() if value is not None else ''
             for value in next(sheet.values, ())]
    used = [name for name in names if name]
    if len(set(used)) != len(used):
        invalid(f'工作表「{sheet.title}」存在重复表头')
    return names


def rows(book, sheet_name):
    if sheet_name not in book.sheetnames:
        invalid('所选工作表不存在')
    sheet = book[sheet_name]
    names = headers(sheet)
    for number, cells in enumerate(sheet.iter_rows(min_row=2), 2):
        record = {}
        for name, cell in zip(names, cells):
            value = cell.value
            if not name or value is None:
                continue
            if isinstance(value, date):
                value = value.isoformat()
            if isinstance(value, int) and not isinstance(value, bool):
                fmt = getattr(cell, 'number_format', '')
                if fmt and set(fmt) == {'0'} and len(fmt) > 1:
                    value = str(value).zfill(len(fmt))
            record[name] = value
        if any(nonempty(value) for value in record.values()):
            yield number, record


def file_name(value):
    return str(value).strip().replace(chr(92), '/').rsplit('/', 1)[-1]


def stem(value):
    name = file_name(value)
    path = Path(name)
    return (path.stem if path.suffix.lower() in MEDIA else name).casefold()


def identity(value, mode):
    return stem(value) if mode == 'stem' else str(value).strip()


@app.get('/')
def index():
    return FileResponse(ROOT / 'static/index.html')


JSON_SHEET = 'JSON 生产任务'
JSON_COLUMNS = {'文件名': 'file_name', '任务 ID': 'task_id', '文件 UUID': 'file_uuid',
                'OCR 文件 UUID': 'file_ocr_uuid'}


def is_json(file):
    return Path(file.filename or '').suffix.lower() == '.json'


def reject_json_constant(_):
    raise ValueError('JSON 包含非有限数值')


def json_tasks(file):
    raw = file.file.read(25 * 1024 * 1024 + 1)
    if len(raw) > 25 * 1024 * 1024:
        invalid('JSON 文件超过 25 MB')
    try:
        tasks = json.loads(raw.decode('utf-8-sig'), parse_constant=reject_json_constant)
    except (ValueError, RecursionError) as exc:
        raise HTTPException(400, '无法读取 JSON，请上传 UTF-8 编码的 FDDP 生产任务导出文件') from exc
    if not isinstance(tasks, list) or not tasks:
        invalid('生产任务 JSON 应为非空任务数组')
    if any(not isinstance(task, dict) or 'fields' not in task for task in tasks):
        invalid('生产任务 JSON 的每条记录须为包含 fields 的任务对象')
    return tasks


def json_task_rows(tasks):
    for number, task in enumerate(tasks, 1):
        row = {column: task.get(key) for column, key in JSON_COLUMNS.items()}
        row.update({'创建时间': task.get('created_at') or '', '任务状态': task.get('status'),
                    '错误信息': task.get('error'),
                    '识别结果': json.dumps(task['fields'], ensure_ascii=False)})
        yield number, row


EXPANDED_RESULT_KEYS = {'SRC', 'FILE_NAME', 'TASK_ID', 'INV_COMPANY_CDE'}
EXPANDED_RESULT_METADATA = EXPANDED_RESULT_KEYS | {
    'INV_BELONG_TO', 'VNDR_SAP_ID', 'FORMAT_ID', 'INV_UUID', 'FILE_UUID',
}


def production_sheet(columns):
    names = set(columns)
    return '识别结果' in names or EXPANDED_RESULT_KEYS <= names and bool(names - EXPANDED_RESULT_METADATA - {''})


def production_rows(book, sheet, link_column=None):
    if sheet not in book.sheetnames:
        invalid('所选生产任务工作表不存在')
    columns = headers(book[sheet])
    if not production_sheet(columns):
        invalid('生产任务工作表需要「识别结果」列，或使用带 SRC、FILE_NAME、TASK_ID、INV_COMPANY_CDE 的展开格式')
    if link_column is not None and link_column not in columns:
        invalid('生产任务工作表缺少所选关联列')
    if '识别结果' in columns:
        yield from rows(book, sheet)
        return
    for number, row in rows(book, sheet):
        if str(row.get('SRC', '')).strip().upper() != 'FDDP':
            invalid(f'展开格式第 {number} 行的 SRC 不是 FDDP')
        values = {name: value for name, value in row.items()
                  if name not in EXPANDED_RESULT_METADATA and nonempty(value)}
        yield number, {**row, '文件名': row.get('FILE_NAME'), '任务 ID': row.get('TASK_ID'),
                       '识别结果': json.dumps(values, ensure_ascii=False, default=str) if values else ''}


@app.post('/api/inspect')
def inspect(file: UploadFile = File()):
    if is_json(file):
        tasks = json_tasks(file)
        columns = [column for column, key in JSON_COLUMNS.items()
                   if any(task.get(key) is not None for task in tasks)]
        return [{'name': JSON_SHEET, 'columns': [*columns, '识别结果'], 'production': True}]
    book = workbook(file)
    try:
        sheets = []
        for sheet in book:
            try:
                columns = headers(sheet)
                sheets.append({'name': sheet.title, 'columns': columns, 'production': production_sheet(columns)})
            except HTTPException as error:
                sheets.append({'name': sheet.title, 'columns': [], 'error': error.detail})
        return sheets
    finally:
        book.close()


def read_model_upload(file, config):
    if is_json(file):
        if config['modelSheet'] != JSON_SHEET or config['modelKey'] not in JSON_COLUMNS:
            invalid('请选择 JSON 生产任务的关联列')
        return read_models(json_task_rows(json_tasks(file)), config)
    book = workbook(file)
    try:
        return read_models(production_rows(book, config['modelSheet'], config['modelKey']), config)
    finally:
        book.close()


def parse_model_row(number, row, key, created):
    raw = str(row.get('识别结果', ''))
    error = None
    values, confidence = {}, {}
    try:
        if not raw.strip():
            raise ValueError('识别结果为空')
        result = parse_json_response(raw, fddp=True)
        values, confidence = unpack_extraction(result)
    except (ValueError, TypeError) as exc:
        error = str(row.get('错误信息') or exc)
    if str(row.get('任务状态')).upper() in {'失败', 'FAILED', 'FAILURE'}:
        error = str(row.get('错误信息') or error or '生产任务失败')
    return {'row': number, 'filename': str(row.get('文件名') or ''), 'key': key,
                       'task': row.get('任务 ID'), 'status': row.get('任务状态'),
                       'created': created, 'raw': raw, 'error': error, 'values': values, 'confidence': confidence}


def read_models(records, config):
    models, fields, duplicates = {}, set(), 0
    for number, row in records:
        link = row.get(config['modelKey'])
        key = identity(link, config['mode']) if isinstance(link, (str, int, float)) else ''
        if not key:
            invalid(f'生产任务第 {number} 行缺少关联值')
        created = str(row.get('创建时间', ''))
        if key in models:
            duplicates += 1
            if config['duplicates'] != 'latest':
                invalid(f'生产任务第 {number} 行的关联值重复：{key}。请选择保留最新任务或使用唯一关联列。')
            if created <= models[key]['created']:
                continue
        models[key] = parse_model_row(number, row, key, created)
    for model in models.values():
        fields.update(model['values'])
    return models, sorted(fields), duplicates


def read_labels(book, config):
    sheet = config['labelSheet']
    if sheet not in book.sheetnames or config['labelKey'] not in headers(book[sheet]):
        invalid('标注工作表缺少所选关联列')
    labels = {}
    for number, row in rows(book, sheet):
        key = identity(row.get(config['labelKey'], ''), config['mode'])
        if not key or key in labels:
            invalid(f'标注表第 {number} 行关联值为空或重复：{key}')
        labels[key] = row
    return labels


class Scope(BaseModel):
    kind: Literal['overseas', 'domestic']
    code: str

    @field_validator('code')
    @classmethod
    def clean_code(cls, value):
        value = value.strip()
        if not value or len(value) > 100:
            raise ValueError('公司编号或业务类型须为 1–100 个字符')
        return value


class Config(BaseModel):
    round: int = Field(1, ge=1, le=999)
    scope: Scope | None = None
    modelSheet: str
    labelSheet: str
    modelKey: str
    labelKey: str
    mode: str = 'stem'
    duplicates: str = 'latest'
    mappings: dict[str, dict[str, str]] = {}


@app.post('/api/evaluate')
def evaluate(model: UploadFile = File(), label: UploadFile = File(),
             settings: str = Form(), preview: bool = Form(False)):
    try:
        config = Config.model_validate_json(settings).model_dump()
    except ValueError:
        invalid('导入配置无效')
    models, fields, duplicates = read_model_upload(model, config)
    if is_json(label):
        invalid('测试数据标注请上传 .xlsx 文件')
    label_book = workbook(label)
    try:
        labels = read_labels(label_book, config)
        source_columns = [name for name in headers(label_book[config['labelSheet']]) if name]
        label_columns = [name for name in source_columns if name != config['labelKey']]
    finally:
        label_book.close()
    if preview:
        return {'fields': fields, 'columns': label_columns, 'matched': len(models.keys() & labels.keys()),
                'amountFields': sorted({name.casefold() for name in [*fields, *label_columns] if amount_field(name)}),
                'models': len(models), 'labels': len(labels), 'duplicates': duplicates,
                'errors': sum(bool(row['error']) for row in models.values())}
    mappings = config['mappings']
    if not mappings or not set(mappings) <= set(label_columns):
        invalid('请配置至少一个有效的标注字段')
    if any(not item.get('field') or item.get('type') not in
           {'text', 'strict', 'amount', 'date', 'currency', 'boolean', 'list'}
           for item in mappings.values()):
        invalid('字段映射或比对规则无效')
    for column, rule in mappings.items():
        if amount_field(column) or amount_field(rule['field']):
            rule['type'] = 'amount'
    documents, cells = [], []
    for key, label_row in labels.items():
        model_row = models.get(key)
        name = str(label_row.get(config['labelKey'], ''))
        doc = {'id': len(documents), 'label': name, 'labelValues': label_row,
               'model': model_row}
        documents.append(doc)
        for column, rule in mappings.items():
            expected = label_row.get(column)
            if not nonempty(expected):
                continue
            field = rule['field']
            actual = model_row['values'].get(field) if model_row else None
            error = model_row['error'] if model_row else '未匹配到生产任务'
            correct, reason = (False, error) if error else compare(expected, actual, rule['type'])
            cells.append({'id': len(cells), 'document': doc['id'], 'field': field,
                          'column': column, 'expected': expected, 'actual': actual,
                          'confidence': model_row['confidence'].get(field) if model_row else None,
                          'correct': correct, 'reason': reason, 'error': bool(error),
                          'type': rule['type']})
    run_id = uuid4().hex
    payload = {'id': run_id, 'name': f'{model.filename} / {label.filename}',
               'round': config['round'], 'scope': config['scope'], 'mappings': mappings, 'labelColumns': source_columns, 'documents': documents, 'cells': cells, 'duplicates': duplicates,
               'modelOnly': [{'key': key, 'filename': row['filename'], 'row': row['row']}
                             for key, row in models.items() if key not in labels]}
    with db() as connection:
        connection.execute('INSERT INTO runs VALUES (?, ?)', (run_id, json.dumps(payload, ensure_ascii=False)))
    return {'id': run_id}


def get_run(connection, run_id):
    row = connection.execute('SELECT payload FROM runs WHERE id=?', (run_id,)).fetchone()
    if not row:
        raise HTTPException(404, '评测不存在')
    return json.loads(row[0])


@app.get('/api/runs')
def runs():
    with db() as connection:
        return [{'id': run_id, 'name': name, 'scope': json.loads(scope) if scope else None, 'round': round_number}
                for run_id, name, scope, round_number in connection.execute("""
                    SELECT id, json_extract(payload, '$.name'), json_extract(payload, '$.scope'),
                           COALESCE(json_extract(payload, '$.round'), 1)
                    FROM runs ORDER BY rowid DESC
                """)]


@app.put('/api/runs/{run_id}/scope')
def update_scope(run_id: str, scope: Scope):
    with db() as connection:
        result = connection.execute(
            "UPDATE runs SET payload=json_set(payload, '$.scope', json(?)) WHERE id=?",
            (scope.model_dump_json(), run_id))
        if not result.rowcount:
            raise HTTPException(404, '评测不存在')
    return scope


def special_tickets_for(connection, run):
    tickets = {document: (kind, note) for document, kind, note in connection.execute(
        'SELECT document, kind, note FROM special_tickets WHERE run=?', (run['id'],))}
    for doc in run['documents']:
        if doc['model'] is None:
            _, note = tickets.get(doc['id'], (None, ''))
            tickets[doc['id']] = ('missing_production', note)
    return tickets


@app.get('/api/runs/{run_id}')
def run(run_id: str):
    with db() as connection:
        result = get_run(connection, run_id)
        result['marks'] = {key: json.loads(value) for key, value in connection.execute(
            'SELECT cell, payload FROM marks WHERE run=?', (run_id,))}
        result['specialTickets'] = {document: {'kind': kind, 'note': note}
                                    for document, (kind, note) in special_tickets_for(connection, result).items()}
        result['originals'] = dict(connection.execute(
            'SELECT document, name FROM originals WHERE run=?', (run_id,)))
    return result


@app.post('/api/runs/{run_id}/retry-results')
def retry_results(run_id: str, file: UploadFile = File(), sheet: str = Form('')):
    if is_json(file):
        records = list(json_task_rows(json_tasks(file)))
    else:
        book = workbook(file)
        try:
            records = list(production_rows(book, sheet))
        finally:
            book.close()

    by_task, by_name = defaultdict(list), defaultdict(list)
    for number, row in records:
        result = parse_model_row(number, row, '', str(row.get('创建时间', '')))
        if result['task']:
            by_task[str(result['task']).strip()].append(result)
        if result['filename']:
            by_name[stem(result['filename'])].append(result)

    with db() as connection:
        connection.execute('BEGIN IMMEDIATE')
        run = get_run(connection, run_id)
        models = [doc['model'] for doc in run['documents'] if doc.get('model')]
        name_counts = Counter(stem(model['filename']) for model in models if model['filename'])
        task_counts = Counter(str(model['task']).strip() for model in models if model.get('task'))
        cells = defaultdict(list)
        for cell in run['cells']:
            cells[cell['document']].append(cell)

        summary = dict(updated=0, unmatched=0, ambiguous=0, stillFailed=0, kept=len(models))
        for doc in run['documents']:
            old = doc.get('model')
            if not old or not (old.get('error') or not any(nonempty(value) for value in old['values'].values())):
                continue
            summary['kept'] -= 1
            task = str(old.get('task') or '').strip()
            name = stem(old['filename'])
            candidates = by_task.get(task, [])
            if candidates:
                unique = task_counts[task] == 1
            else:
                candidates = by_name.get(name, [])
                unique = name_counts[name] == 1
                if len(candidates) == 1:
                    new_task = str(candidates[0].get('task') or '').strip()
                    unique = unique and not task_counts[new_task]
            if not candidates:
                summary['unmatched'] += 1
                continue
            if len(candidates) != 1 or not unique:
                summary['ambiguous'] += 1
                continue
            update = candidates[0]
            if update['error'] or not any(nonempty(value) for value in update['values'].values()):
                summary['stillFailed'] += 1
                continue
            doc['model'] = {**update, 'key': old['key'],
                            'filename': update['filename'] or old['filename'],
                            'task': update['task'] or old.get('task')}
            for cell in cells[doc['id']]:
                field = cell['field']
                actual = update['values'].get(field)
                correct, reason = compare(cell['expected'], actual, cell['type'])
                cell.update(actual=actual, confidence=update['confidence'].get(field),
                            correct=correct, reason=reason, error=False)
            summary['updated'] += 1
        if summary['updated']:
            connection.execute('UPDATE runs SET payload=? WHERE id=?',
                               (json.dumps(run, ensure_ascii=False), run_id))
    return summary


@app.post('/api/vim-results')
def upload_vim_results(file: UploadFile = File(), round: int = Form(1, ge=1, le=999)):
    book = workbook(file)
    records = {}
    required = {'TASK_ID', 'FILE_NAME', 'INV_COMPANY_CDE'}
    try:
        for sheet in book:
            if not required.issubset(headers(sheet)):
                continue
            for number, record in rows(book, sheet.title):
                company = str(record.get('INV_COMPANY_CDE') or '').strip().upper()
                task = str(record.get('TASK_ID') or '').strip()
                if not company or not task or not nonempty(record.get('FILE_NAME')):
                    invalid(f'「{sheet.title}」第 {number} 行缺少公司编号、任务 ID 或文件名')
                record['TASK_ID'] = task
                key = company, task
                if key in records and records[key] != record:
                    invalid(f'「{sheet.title}」第 {number} 行的公司与任务 ID 重复且内容不同')
                records[key] = record
    finally:
        book.close()
    if not records:
        invalid('没有可导入的 VIM 记录，工作表需包含 TASK_ID、FILE_NAME、INV_COMPANY_CDE')
    with db() as connection:
        connection.executemany("""
            INSERT INTO round_vim_results VALUES (?, ?, ?, ?)
            ON CONFLICT(round, company, task) DO UPDATE SET payload=excluded.payload
        """, [(round, company, task, json.dumps(row, ensure_ascii=False, default=str))
              for (company, task), row in records.items()])
    return {'count': len(records), 'companies': sorted({company for company, _ in records})}


@app.get('/api/runs/{run_id}/vim-comparison')
def download_vim_comparison(run_id: str):
    with db() as connection:
        connection.execute('BEGIN')
        run = get_run(connection, run_id)
        scope = run.get('scope')
        if not scope or scope['kind'] != 'overseas':
            invalid('请选择已归属海外公司的评测批次')
        vim_rows = [json.loads(payload) for (payload,) in connection.execute(
            'SELECT payload FROM round_vim_results WHERE company=? AND round=?',
            (scope['code'].strip().upper(), run.get('round', 1)))]
        marks = {cell: json.loads(payload) for cell, payload in connection.execute(
            'SELECT cell, payload FROM marks WHERE run=?', (run_id,))}
    if not vim_rows:
        invalid(f"请先导入 {scope['code']} 第 {run.get('round', 1)} 轮的 VIM 测试结果")
    return workbook_download(export_vim_comparison(run, marks, vim_rows, stem),
                             scope['code'], f'{run_id[:8]}_FDDP-VIM对照')


def workbook_download(content, code, suffix):
    safe_code = ''.join(character if character.isalnum() or character in '-_' else '_'
                        for character in code)[:50]
    filename = f'{safe_code}_{suffix}.xlsx'
    return Response(content,
                    media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    headers={'Content-Disposition': "attachment; filename*=UTF-8''" + quote(filename),
                             'Cache-Control': 'no-store'})


def list_issues(connection, run_id):
    return [json.loads(payload) for (payload,) in connection.execute(
        'SELECT payload FROM review_issues WHERE run=? ORDER BY rowid', (run_id,))]


@app.get('/api/runs/{run_id}/issues')
def get_issues(run_id: str):
    with db() as connection:
        get_run(connection, run_id)
        return list_issues(connection, run_id)


class IssueInput(BaseModel):
    id: str | None = None
    column: str
    description: str = Field(min_length=1, max_length=4000)
    cells: list[int]


class IssueChange(BaseModel):
    description: str | None = Field(default=None, max_length=4000)
    add: list[int] = Field(default_factory=list)
    remove: int | None = None


@app.post('/api/runs/{run_id}/issues')
def save_issue(run_id: str, request: IssueInput):
    return write_issue(run_id, request)


@app.patch('/api/runs/{run_id}/issues/{issue_id}')
def change_issue(run_id: str, issue_id: str, change: IssueChange):
    return write_issue(run_id, change, issue_id)


def write_issue(run_id, request, issue_id=None):
    with db() as connection:
        connection.execute('BEGIN IMMEDIATE')
        run = get_run(connection, run_id)
        if isinstance(request, IssueInput):
            issue_id = request.id
        previous = next((issue for issue in list_issues(connection, run_id)
                         if issue['id'] == issue_id), None)
        if issue_id and not previous:
            raise HTTPException(404, '问题记录不存在')
        if isinstance(request, IssueChange):
            ids = [row['id'] for row in previous['rows'] if row['id'] != request.remove]
            request = IssueInput(id=issue_id, column=previous['column'],
                                 description=request.description if request.description is not None else previous['description'],
                                 cells=[*ids, *request.add])
        description = request.description.strip()
        if not description:
            invalid('请输入问题描述')
        if previous and previous['column'] != request.column:
            invalid('问题所属字段不能更改')
        old_rows = {row['id']: row for row in previous['rows']} if previous else {}
        marks = {key: json.loads(value) for key, value in connection.execute(
            'SELECT cell, payload FROM marks WHERE run=?', (run_id,))}
        originals = dict(connection.execute('SELECT document, name FROM originals WHERE run=?', (run_id,)))
        cells = {cell['id']: cell for cell in run['cells']}
        documents = {doc['id']: doc for doc in run['documents']}
        rows = []
        for key in dict.fromkeys(request.cells):
            if key in old_rows:
                rows.append(old_rows[key])
                continue
            cell = cells.get(key)
            if not cell or cell['column'] != request.column:
                invalid('请选择同一字段的有效票据')
            doc = documents[cell['document']]
            model = doc.get('model')
            mark = marks.get(key)
            verdict = (mark or {}).get('verdict', 'auto')
            if not model or cell['correct'] and verdict not in {'pending_business', 'incorrect'}:
                invalid('所选票据当前不符合问题记录条件，请刷新后重选')
            judgment = {'pending_business': '待业务确认', 'correct': '人工正确',
                        'incorrect': '人工错误'}.get(verdict)
            rows.append(dict(id=key, document=doc['id'], field=cell['field'],
                             filename=originals.get(doc['id']) or model.get('filename') or doc['label'],
                             expected=cell['expected'], actual=cell['actual'], correct=cell['correct'],
                             judgment=judgment or ('沿用自动判定' if mark else '未复核')))
        issue = dict(id=request.id or uuid4().hex, column=request.column, description=description, rows=rows)
        connection.execute("""
            INSERT INTO review_issues VALUES (?, ?, ?)
            ON CONFLICT(run, id) DO UPDATE SET payload=excluded.payload
        """, (run_id, issue['id'], json.dumps(issue, ensure_ascii=False)))
    return issue


@app.delete('/api/runs/{run_id}/issues/{issue_id}')
def delete_issue(run_id: str, issue_id: str):
    with db() as connection:
        result = connection.execute('DELETE FROM review_issues WHERE run=? AND id=?',
                                    (run_id, issue_id))
        if not result.rowcount:
            raise HTTPException(404, '问题记录不存在')
    return {'deleted': issue_id}


@app.get('/api/runs/{run_id}/issues-report')
def issues_report(run_id: str):
    with db() as connection:
        run = get_run(connection, run_id)
        scope = run.get('scope')
        round_number = run.get('round', 1)
        batches = [run]
        if scope:
            batches = [json.loads(payload) for (payload,) in connection.execute("""
                SELECT payload FROM runs WHERE json_extract(payload, '$.scope.kind')=?
                AND json_extract(payload, '$.scope.code')=?
                AND COALESCE(json_extract(payload, '$.round'), 1)=?
                ORDER BY rowid
            """, (scope['kind'], scope['code'], round_number))]
        records = [(batch, list_issues(connection, batch['id'])) for batch in batches]
    return workbook_download(export_issues(records), scope['code'] if scope else '待归类',
                             f'第{round_number}轮_问题清单')


@app.get('/api/runs/{run_id}/company-details', include_in_schema=False)
@app.get('/api/runs/{run_id}/report')
def download_report(run_id: str, special: bool = False):
    with db() as connection:
        connection.execute('BEGIN')
        selected = get_run(connection, run_id)
        scope = selected.get('scope')
        runs = [selected]
        if scope and not special:
            runs = [json.loads(payload) for (payload,) in connection.execute("""
                SELECT payload FROM runs
                WHERE json_extract(payload, '$.scope.kind') = ?
                  AND json_extract(payload, '$.scope.code') = ?
                  AND COALESCE(json_extract(payload, '$.round'), 1) = ?
                ORDER BY rowid DESC
            """, (scope['kind'], scope['code'], selected.get('round', 1)))]
        batches = [(run, {cell: json.loads(mark) for cell, mark in connection.execute(
            'SELECT cell, payload FROM marks WHERE run=?', (run['id'],))}) for run in runs]
        selected_marks = next(marks for run, marks in batches if run['id'] == run_id)
        if special:
            tickets = special_tickets_for(connection, selected)
    code = scope['code'] if scope else '待归类'
    if special:
        return workbook_download(export_special_tickets(selected, selected_marks, tickets),
                                 code, f'{run_id[:8]}_特殊票据')
    return workbook_download(export_report(selected, selected_marks, batches), code, f'第{selected.get("round", 1)}轮_测试结果')


class SpecialTicket(BaseModel):
    kind: Literal['business_rule', 'minority_language', 'handwritten', 'other'] | None = None
    note: str = ''


@app.put('/api/runs/{run_id}/special-tickets/{document}')
def save_special_ticket(run_id: str, document: int, ticket: SpecialTicket):
    note = ticket.note.strip() if ticket.kind == 'other' else ''
    if ticket.kind == 'other' and not 1 <= len(note) <= 500:
        invalid('选择「其他」后，请填写 1–500 个字符的说明')
    with db() as connection:
        documents = get_run(connection, run_id)['documents']
        if not 0 <= document < len(documents):
            raise HTTPException(404, '样本不存在')
        if ticket.kind is None:
            connection.execute('DELETE FROM special_tickets WHERE run=? AND document=?',
                               (run_id, document))
            return None
        connection.execute("""
            INSERT INTO special_tickets (run, document, kind, note) VALUES (?, ?, ?, ?)
            ON CONFLICT(run, document) DO UPDATE SET kind=excluded.kind, note=excluded.note
        """, (run_id, document, ticket.kind, note))
    return {'kind': ticket.kind, 'note': note}


class Mark(BaseModel):
    verdict: str = 'auto'
    verdictConfirmed: bool = False
    handwritten: bool = False
    corrected: str | None = None
    note: str = ''


class BatchPending(BaseModel):
    ids: list[int]
    verdict: str = 'pending_business'
    note: str = ''


@app.post('/api/runs/{run_id}/marks/batch-pending')
def batch_pending(run_id: str, request: BatchPending):
    if request.verdict not in {'pending_business', 'correct', 'incorrect'}:
        invalid('批量复核判定无效')
    with db() as connection:
        connection.execute('BEGIN IMMEDIATE')
        cells = get_run(connection, run_id)['cells']
        ids = list(dict.fromkeys(request.ids))
        if not ids or any(not 0 <= key < len(cells) for key in ids):
            invalid('请选择有效的字段记录')
        if len({cells[key]['column'] for key in ids}) != 1:
            invalid('只能批量标记同一个字段')
        existing = dict(connection.execute('SELECT cell, payload FROM marks WHERE run=?', (run_id,)))
        updates = {}
        for key in ids:
            payload = json.loads(existing[key]) if key in existing else Mark().model_dump()
            verdict = payload.get('verdict', 'auto')
            if verdict == request.verdict and payload.get('verdictConfirmed'):
                updates[key] = payload
                continue
            if verdict in {'correct', 'pending_business'} or verdict == 'auto' and cells[key]['correct']:
                invalid('所选记录包含已判定正确或待业务确认的字段，请刷新后重新选择')
            payload.update(verdict=request.verdict, verdictConfirmed=True)
            if request.note.strip():
                payload['note'] = '\n'.join(filter(None, [payload.get('note'), request.note.strip()]))
            updates[key] = payload
        connection.executemany('INSERT OR REPLACE INTO marks VALUES (?, ?, ?)',
                               ((run_id, key, json.dumps(payload, ensure_ascii=False))
                                for key, payload in updates.items()))
    return updates


@app.put('/api/runs/{run_id}/marks/{cell_id}')
def mark(run_id: str, cell_id: int, mark: Mark):
    if mark.verdict not in {'auto', 'correct', 'incorrect', 'pending_business'}:
        invalid('人工判定无效')
    with db() as connection:
        cells = get_run(connection, run_id)['cells']
        if not 0 <= cell_id < len(cells):
            raise HTTPException(404, '字段不存在')
        payload = mark.model_dump()
        if mark.corrected is not None:
            cell = cells[cell_id]
            payload['correctedMatch'] = compare(cell['expected'], mark.corrected, cell['type'])[0]
        connection.execute('INSERT OR REPLACE INTO marks VALUES (?, ?, ?)',
                           (run_id, cell_id, json.dumps(payload, ensure_ascii=False)))
    return payload


def matches_document(doc, filename):
    names = [doc['label']]
    if doc['model']:
        names.append(doc['model']['filename'])
    return any(name and stem(name) == stem(filename) for name in names)


def valid_media(suffix, data):
    if suffix == '.pdf':
        return data.startswith(b'%PDF-')
    if suffix == '.png':
        return data.startswith(b'\x89PNG\r\n\x1a\n')
    if suffix == '.webp':
        return data.startswith(b'RIFF') and data[8:12] == b'WEBP'
    return data.startswith(b'\xff\xd8\xff')


@app.post('/api/runs/{run_id}/originals')
def originals(run_id: str, files: list[UploadFile] = File(), document: int = Form(-1)):
    with db() as connection:
        documents = get_run(connection, run_id)['documents']
    if document != -1 and (not 0 <= document < len(documents) or len(files) != 1):
        invalid('请为当前样本选择一个原件')
    saved, issues = [], []
    for file in files:
        filename = file_name(file.filename or '')
        suffix = Path(filename).suffix.lower()
        options = [document] if document >= 0 else [
            doc['id'] for doc in documents if matches_document(doc, filename)]
        if suffix not in MEDIA or len(options) != 1:
            issues.append(f'{filename}：' + ('格式不支持' if suffix not in MEDIA else
                          '匹配到多个样本' if options else '未匹配到样本'))
            continue
        data = file.file.read(50 * 1024 * 1024 + 1)
        if len(data) > 50 * 1024 * 1024 or not valid_media(suffix, data):
            issues.append(f'{filename}：格式无效或超过 50 MB')
            continue
        token = uuid4().hex + suffix
        path = DATA / token
        path.write_bytes(data)
        try:
            if suffix == '.pdf':
                try:
                    render_pdf(path)
                except (ValueError, PdfiumError) as exc:
                    issues.append(f'{filename}：PDF 转换失败（{exc}）')
                    path.unlink(missing_ok=True)
                    continue
            with db() as connection:
                connection.execute('BEGIN IMMEDIATE')
                previous = connection.execute(
                    'SELECT token FROM originals WHERE run=? AND document=?',
                    (run_id, options[0])).fetchone()
                if document == -1 and previous:
                    issues.append(f'{filename}：样本已有原件，请在样本详情中更换')
                    remove_original(path)
                    continue
                connection.execute('INSERT OR REPLACE INTO originals VALUES (?, ?, ?, ?)',
                                   (run_id, options[0], filename, token))
        except Exception:
            remove_original(path)
            raise
        if previous:
            remove_original(DATA / previous[0])
        saved.append(filename)
    return {'saved': saved, 'issues': issues}


def remove_original(path):
    path.unlink(missing_ok=True)
    shutil.rmtree(pages_directory(path), ignore_errors=True)


def get_original(run_id, document):
    with db() as connection:
        row = connection.execute('SELECT name, token FROM originals WHERE run=? AND document=?',
                                 (run_id, document)).fetchone()
    if not row:
        raise HTTPException(404, '尚未上传原件')
    return row


@app.get('/api/runs/{run_id}/originals/{document}')
def original(run_id: str, document: int):
    name, token = get_original(run_id, document)
    return FileResponse(DATA / token, media_type=MEDIA[Path(token).suffix], filename=name,
                        content_disposition_type='inline', headers={'X-Content-Type-Options': 'nosniff'})


@app.get('/api/runs/{run_id}/originals/{document}/pages')
def original_pages(run_id: str, document: int):
    _, token = get_original(run_id, document)
    if Path(token).suffix != '.pdf':
        return {'total': 1, 'pages': []}
    try:
        return render_pdf(DATA / token)
    except (ValueError, OSError, PdfiumError) as exc:
        raise HTTPException(422, f'PDF 转换失败：{exc}') from exc


@app.get('/api/runs/{run_id}/originals/{document}/pages/{number}')
def original_page(run_id: str, document: int, number: int):
    _, token = get_original(run_id, document)
    if Path(token).suffix != '.pdf':
        raise HTTPException(404, '预览页不存在')
    try:
        path = render_pdf_page(DATA / token, number)
    except IndexError as exc:
        raise HTTPException(404, '预览页不存在') from exc
    except (ValueError, OSError, PdfiumError) as exc:
        raise HTTPException(422, f'PDF 转换失败：{exc}') from exc
    return FileResponse(path, media_type='image/png')
