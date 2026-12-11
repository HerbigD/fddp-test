import json
from collections import defaultdict
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def append_row(sheet, values):
    # Imported and manually entered strings are spreadsheet data, including leading "=".
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = 's'


def format_table(sheet, rate_columns=()):
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = PatternFill('solid', fgColor='273A68')
        cell.font = Font(color='FFFFFF', bold=True)
    for column in sheet.iter_cols():
        first = column[0]
        max_length = max((len(str(cell.value)) for cell in column if cell.value is not None), default=0)
        sheet.column_dimensions[get_column_letter(first.column)].width = min(48, max(16, max_length + 3))
        if first.column in rate_columns:
            for cell in column[1:]:
                cell.number_format = '0.0%'


TICKET_TYPES = {
    'missing_production': '生产数据缺失',
                'business_rule': '特殊业务规则', 'minority_language': '小语种',
                'handwritten': '手写', 'other': '其他'}


def corrected_labels(run, marks):
    corrections = defaultdict(dict)
    for cell in run['cells']:
        corrected = marks.get(cell['id'], {}).get('corrected')
        if corrected is not None:
            corrections[cell['document']][cell['column']] = corrected
    columns = run.get('labelColumns') or list(dict.fromkeys(
        column for doc in run['documents'] for column in doc['labelValues']))
    return columns, corrections


def export_special_tickets(run, marks, tickets):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = '特殊票据'
    columns, corrections = corrected_labels(run, marks)
    metadata = []
    for name in ['特殊票据类型', '特殊票据说明']:
        while name in columns:
            name = '复核·' + name
        metadata.append(name)
    append_row(sheet, [*columns, *metadata])
    for doc in run['documents']:
        ticket = tickets.get(doc['id'])
        if ticket:
            kind, note = ticket
            values = doc['labelValues'] | corrections[doc['id']]
            append_row(sheet, [*(values.get(column) for column in columns), TICKET_TYPES[kind], note])
    format_table(sheet)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def export_report(run, marks, company_batches):
    documents = run['documents']
    matched = {doc['id'] for doc in documents if doc['model']}
    cells = [cell for cell in run['cells'] if cell['document'] in matched]
    by_field = defaultdict(list)
    automatic_failures, reviewed_failures = set(), set()
    pending, eligible_files = [], set()
    columns, corrections = corrected_labels(run, marks)

    for cell in cells:
        mark = marks.get(cell['id'], {})
        verdict = mark.get('verdict', 'auto')
        automatic = cell['correct']
        reviewed = None if verdict == 'pending_business' else (automatic if verdict == 'auto' else verdict == 'correct')
        if reviewed is None:
            pending.append(cell)
        else:
            eligible_files.add(cell['document'])
        by_field[(cell['column'], cell['field'])].append((automatic, reviewed))
        if not automatic:
            automatic_failures.add(cell['document'])
        if reviewed is False:
            reviewed_failures.add(cell['document'])

    scored_files = {doc['id'] for doc in documents if doc['model'] and not doc['model'].get('error')}
    excluded_files = {cell['document'] for cell in pending} - eligible_files
    field_totals = [scores for group in by_field.values() for scores in group]

    def counts(scores):
        return (len(scores), sum(pair[0] for pair in scores),
                sum(pair[1] is True for pair in scores), sum(pair[1] is None for pair in scores))

    def metrics(total, automatic, reviewed, excluded):
        eligible = total - excluded
        return [total, automatic, automatic / total if total else None, excluded,
                eligible, reviewed, reviewed / eligible if eligible else None]

    workbook = Workbook()
    summary = workbook.active
    summary.title = '评测汇总'
    append_row(summary, ['项目', '值'])
    scope = run.get('scope')
    append_row(summary, ['评测类别', {'domestic': '国内业务', 'overseas': '海外公司'}[scope['kind']] if scope else '待归类'])
    append_row(summary, ['公司编号或业务类型', scope['code'] if scope else None])
    append_row(summary, ['评测批次', run['name']])
    append_row(summary, ['批次 ID', run['id']])
    format_table(summary)
    summary.auto_filter.ref = 'A1:B5'

    metric_headers = ['总数', '自动正确数', '自动正确率', '待业务确认排除数', '排除后参评数', '排除后正确数', '排除后正确率']
    append_row(summary, ['统计指标', *metric_headers])
    append_row(summary, ['字段正确率', *metrics(*counts(field_totals))])
    append_row(summary, ['文件全对率', *metrics(len(matched), len(scored_files - automatic_failures),
                                                len(scored_files - reviewed_failures - excluded_files),
                                                len(excluded_files))])
    for cell in summary[6]:
        cell.fill = PatternFill('solid', fgColor='273A68')
        cell.font = Font(color='FFFFFF', bold=True)
        letter = cell.column_letter
        summary.column_dimensions[letter].width = max(summary.column_dimensions[letter].width, 18)
    for row in (7, 8):
        for column in ('D', 'H'):
            summary[f'{column}{row}'].number_format = '0.0%'

    fields = workbook.create_sheet('字段正确率')
    append_row(fields, ['标注列', '模型字段', *metric_headers])
    for (column, field), scores in by_field.items():
        append_row(fields, [column, field, *metrics(*counts(scores))])
    format_table(fields, rate_columns=(5, 9))

    pending_sheet = workbook.create_sheet('待业务确认')
    append_row(pending_sheet, ['样本关联值', '文件名', '任务 ID', '标注列', '模型字段',
                               '标注值', '模型提取值', '复核判定', '备注'])
    for cell in pending:
        doc = documents[cell['document']]
        model = doc['model'] or {}
        values = [cell['expected'], cell['actual']]
        values = [str(value) if isinstance(value, (list, dict)) else value for value in values]
        append_row(pending_sheet, [doc['label'], model.get('filename'), model.get('task'),
                                   cell['column'], cell['field'], *values, '待业务确认',
                                   marks[cell['id']].get('note')])
    format_table(pending_sheet)

    labels = workbook.create_sheet('修正后标注')
    if columns:
        append_row(labels, columns)
        for doc in documents:
            values = doc['labelValues'] | corrections[doc['id']]
            append_row(labels, [values.get(column) for column in columns])
        format_table(labels)
        # The labels import expects the original header and a data-only worksheet.
        workbook.active = labels
    add_company_details(workbook, company_batches)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def add_company_details(workbook, runs):
    sheet = workbook.create_sheet('字段明细')
    append_row(sheet, ['归属类型', '公司编号或业务类型', '评测批次', '批次 ID', '样本关联值',
                       '文件名', '任务 ID', '标注列', '模型字段', '原始标注值', '模型提取值',
                       '自动判定', '复核结果', '是否待业务确认', '备注'])
    verdicts = {'correct': '人工正确', 'incorrect': '错误'}
    for run, marks in runs:
        scope = run.get('scope') or {}
        category = {'overseas': '海外公司', 'domestic': '国内业务'}.get(scope.get('kind'), '待归类')
        for cell in run['cells']:
            doc = run['documents'][cell['document']]
            model = doc['model'] or {}
            review = marks.get(cell['id'], {})
            verdict = review.get('verdict', 'auto')
            automatic = '正确' if cell['correct'] else '错误'
            outcome = verdicts.get(verdict, automatic)
            values = [cell['expected'], cell['actual']]
            values = [json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else value
                      for value in values]
            append_row(sheet, [category, scope.get('code'), run['name'], run['id'], doc['label'],
                               model.get('filename'), model.get('task'), cell['column'], cell['field'],
                               *values, automatic, outcome, '是' if verdict == 'pending_business' else None,
                               review.get('note')])
    format_table(sheet)


def export_issues(records):
    workbook = Workbook()
    detail = workbook.active
    detail.title = '问题明细'
    append_row(detail, ['测试轮次', '公司编码', '评测批次', '原始文件名称', '字段',
                        '标注值', '提取值', '自动判定', '人工判定结果', '问题'])
    groups = defaultdict(set)
    for batch, issues in records:
        for issue in issues:
            if not issue['rows']:
                groups[issue['column'], issue['description']].update(())
            for row in issue['rows']:
                values = [row['expected'], row['actual']]
                values = [json.dumps(value, ensure_ascii=False) if isinstance(value, (list, dict))
                          else value for value in values]
                append_row(detail, [batch.get('round', 1), (batch.get('scope') or {}).get('code'),
                                    batch['name'], row['filename'], row['field'], *values,
                                    '正确' if row['correct'] else '错误', row['judgment'], issue['description']])
                groups[row['field'], issue['description']].add((batch['id'], row['document']))
    summary = workbook.create_sheet('问题汇总')
    append_row(summary, ['字段', '问题', '涉及票数'])
    for (field, description), documents in sorted(groups.items(), key=lambda item: -len(item[1])):
        append_row(summary, [field, description, len(documents)])
    format_table(detail)
    format_table(summary)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
