import json
import math
import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation


def amount_field(name):
    normalized = re.sub(r'[_\s-]+', '', name).casefold()
    return (normalized.endswith(('amount', 'amt', '金额', '税额'))
            or normalized in {'invoicetotalnet', 'inttotaltax', 'invoicetotaltax',
                              'localnetvalue', 'localtaxvalue', 'localtotalvalue',
                              'invtotalnet', 'invtotalamt', 'invloctotalnet', 'invloctotaltax',
                              'roundingoff'})


def nonempty(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def compare(expected, actual, value_type='text', options=None):
    options = options or {}
    if actual is None:
        return False, '缺少字段或值为 null'
    if isinstance(actual, (dict, list, bool)) and value_type not in {'boolean', 'list'}:
        return False, '字段值必须为文本或数字'
    left, right = str(expected).strip(), str(actual).strip()
    if value_type == 'strict':
        return str(expected) == str(actual), '严格文本比较'
    if value_type == 'amount':
        try:
            def amount(value):
                text = str(value).strip()
                group = options.get('group_separator', ',')
                decimal = options.get('decimal_separator', '.')
                if group:
                    text = text.replace(group, '')
                if decimal != '.':
                    text = text.replace(decimal, '.')
                number = Decimal(text)
                if not number.is_finite():
                    raise InvalidOperation
                return number
            tolerance = Decimal(str(options.get('tolerance', '0')))
            if tolerance < 0 or not tolerance.is_finite():
                raise InvalidOperation
            return abs(amount(expected) - amount(actual)) <= tolerance, '金额数值比较'
        except (InvalidOperation, ValueError):
            return False, '金额格式无法解析'
    if value_type == 'date':
        def as_date(text):
            try:
                return datetime.fromisoformat(text.replace('Z', '+00:00')).date()
            except ValueError:
                for fmt in options.get('input_formats', ['%Y-%m-%d', '%Y/%m/%d']):
                    try:
                        return datetime.strptime(text, fmt).date()
                    except ValueError:
                        pass
                raise ValueError
        try:
            return as_date(left) == as_date(right), '日期比较'
        except (ValueError, TypeError):
            return False, '日期格式无法解析，请配置明确的输入格式'
    if value_type in {'boolean', 'list'}:
        def structured(value):
            return json.loads(value) if isinstance(value, str) else value
        try:
            return structured(expected) == structured(actual), '结构化值比较'
        except (ValueError, TypeError):
            return False, '结构化值格式无法解析'
    if value_type == 'currency':
        return left.upper() == right.upper(), '币种大写比较'
    if options.get('ignore_case'):
        left, right = left.casefold(), right.casefold()
    return left == right, '去首尾空白后比较'


def parse_json_response(raw, *, fddp=False):
    text = raw.strip()
    fenced = re.fullmatch(r'```(?:json)?\s*([\s\S]*?)\s*```', text, re.IGNORECASE)
    if fenced:
        text = fenced.group(1)

    def unique(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f'JSON 包含重复字段：{key}')
            result[key] = value
        return result

    def invalid_constant(_):
        raise ValueError('JSON 包含非有限数值')

    result = json.loads(text, object_pairs_hook=unique, parse_constant=invalid_constant)
    if isinstance(result, list):
        if fddp:
            for item in result:
                if isinstance(item, dict) and 'data_type' not in item:
                    value = item.get('value')
                    item['data_type'] = ('list' if isinstance(value, list) else
                                         'boolean' if isinstance(value, bool) else 'string')
        unpack_extraction(result)
    elif not isinstance(result, dict):
        raise ValueError('返回 JSON 必须为字段数组或兼容的旧版对象')
    return result


def unpack_extraction(parsed):
    """Read the new field array while retaining legacy response support."""
    if isinstance(parsed, dict):
        return dict(parsed), {}
    if not isinstance(parsed, list):
        raise ValueError('返回 JSON 必须为字段数组或兼容的旧版对象')
    if not parsed:
        raise ValueError('字段数组不能为空')
    values, confidences = {}, {}
    for item in parsed:
        if not isinstance(item, dict):
            raise ValueError('字段数组的每项必须为对象')
        key = item.get('field_key')
        if not isinstance(key, str) or not key.strip():
            raise ValueError('field_key 必须为非空字段名')
        if key in values:
            raise ValueError(f'JSON 包含重复字段：{key}')
        if not isinstance(item.get('data_type'), str) or item['data_type'] not in {'string', 'date', 'number', 'boolean', 'list'}:
            raise ValueError(f'{key} 的 data_type 仅允许 string、date、number')
        value = item.get('value')
        valid_complex = (item['data_type'] == 'boolean' and isinstance(value, bool)
                         or item['data_type'] == 'list' and isinstance(value, list))
        if (isinstance(value, (dict, list, bool)) and not valid_complex) or isinstance(value, float) and not math.isfinite(value):
            raise ValueError(f'{key} 的 value 必须为文本、有限数值或 null')
        confidence = item.get('confidence')
        if confidence is None:
            confidence = 0
        if (isinstance(confidence, bool) or not isinstance(confidence, (int, float))
                or not 0 <= confidence <= 1 or not math.isfinite(confidence)):
            raise ValueError(f'{key} 的 confidence 必须为 0–1 的数值')
        values[key] = value
        confidences[key] = confidence if nonempty(value) else 0
    return values, confidences
