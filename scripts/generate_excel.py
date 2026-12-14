#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试用例 Excel 生成器（支持按项目切换模板）

模板目录：templates/excel/<template_id>.json
通过 --template-id 或 .memory/project-context.json 的 excel_template 选择。

依赖：pip install openpyxl
"""

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    print("错误：请先安装 openpyxl: pip install openpyxl", file=sys.stderr)
    sys.exit(1)

SKILL_ROOT = Path(__file__).resolve().parent.parent
TEMPLATES_DIR = SKILL_ROOT / 'templates' / 'excel'
DEFAULT_TEMPLATE_ID = '_default'

DEFAULT_COLUMNS = [
    '编号', '名称', '项目', '测试集', '优先级',
    '步骤', '预期结果', '是否通过', '标签', '注释',
]
DEFAULT_WIDTHS = [10, 36, 16, 36, 10, 8, 45, 28, 45, 14, 12, 12, 16, 10, 12]

PRIORITY_COLORS = {
    'P0': 'FF0000',
    'P1': 'FF6600',
    'P2': 'FFCC00',
    'P3': '99CC00',
}

FIELD_MAP = {
    'id': '编号', '用例编号': '编号', 'case id': '编号', 'tc_id': '编号', '测试编号': '编号', '序号': '编号',
    '用例标题': '名称', '标题': '名称', 'title': '名称', '用例名称': '名称', '测试点': '名称',
    'project': '项目',
    '模块': '测试集', '模块名称': '测试集', 'module': '测试集', '功能模块': '测试集', 'suite': '测试集',
    'author': '作者',
    'priority': '优先级', '级别': '优先级', '用例级别': '优先级',
    'identifier': '标识符',
    'steps': '步骤', '操作步骤': '步骤', '执行步骤': '步骤', '测试步骤': '步骤',
    '备注': '注释', '说明': '注释', 'remark': '注释', 'notes': '注释', '其他': '注释', 'comment': '注释',
    'created_at': '创建时间', 'create_time': '创建时间',
    'automation': '自动化类型', 'automation_type': '自动化类型',
    'tags': '标签', 'tag': '标签',
    'updated_by': '更新人', 'updater': '更新人',
    'updated_at': '更新时间', 'update_time': '更新时间',
    '期望结果': '预期结果', 'expected': '预期结果', 'expected result': '预期结果',
}


# ── 模板加载 ─────────────────────────────────────────────────────────────────

def list_excel_templates(templates_dir: Path = None) -> list:
    root = templates_dir or TEMPLATES_DIR
    if not root.exists():
        return []
    items = []
    for path in sorted(root.glob('*.json')):
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            items.append({
                'id': data.get('id') or path.stem,
                'display_name': data.get('display_name') or path.stem,
                'description': data.get('description') or '',
                'path': str(path),
            })
        except Exception:
            items.append({'id': path.stem, 'display_name': path.stem, 'description': '', 'path': str(path)})
    return items


def resolve_template_id(template_id: str = '', project_path: str = '') -> str:
    """优先级：显式 template_id > project-context.excel_template > _default"""
    if template_id:
        return template_id.strip()
    if project_path:
        ctx_file = Path(project_path) / '.memory' / 'project-context.json'
        if ctx_file.exists():
            try:
                ctx = json.loads(ctx_file.read_text(encoding='utf-8'))
                tid = str(ctx.get('excel_template') or '').strip()
                if tid:
                    return tid
            except Exception:
                pass
    return DEFAULT_TEMPLATE_ID


def load_excel_template(template_id: str = '', project_path: str = '',
                        templates_dir: Path = None) -> dict:
    """加载项目 Excel 模板配置。"""
    root = templates_dir or TEMPLATES_DIR
    tid = resolve_template_id(template_id, project_path)
    path = root / f'{tid}.json'
    if not path.exists():
        # 兼容传了显示名
        for item in list_excel_templates(root):
            if item['display_name'] == tid or item['id'] == tid:
                path = Path(item['path'])
                tid = item['id']
                break
    if not path.exists():
        fallback = root / f'{DEFAULT_TEMPLATE_ID}.json'
        if fallback.exists():
            print(f'警告：未找到模板 {tid}，回退到 {DEFAULT_TEMPLATE_ID}', file=sys.stderr)
            path = fallback
            tid = DEFAULT_TEMPLATE_ID
        else:
            return {
                'id': '_builtin',
                'display_name': '内置默认',
                'columns': DEFAULT_COLUMNS,
                'widths': DEFAULT_WIDTHS,
                'field_rules': {},
            }
    data = json.loads(path.read_text(encoding='utf-8'))
    data.setdefault('id', tid)
    data.setdefault('columns', DEFAULT_COLUMNS)
    data.setdefault('widths', DEFAULT_WIDTHS)
    data.setdefault('field_rules', {})
    data['_path'] = str(path)
    return data


# ── 日期 / 需求名清洗 ─────────────────────────────────────────────────────────

def _now_date(fmt: str = 'YYYYMMDD') -> str:
    if fmt == 'YYYY-MM-DD':
        return datetime.now().strftime('%Y-%m-%d')
    return datetime.now().strftime('%Y%m%d')


def _normalize_date(value: str, fmt: str = 'YYYYMMDD') -> str:
    text = str(value or '').strip()
    if not text:
        return _now_date(fmt)
    digits = ''.join(ch for ch in text if ch.isdigit())
    if len(digits) >= 8:
        ymd = digits[:8]
        if fmt == 'YYYY-MM-DD':
            return f'{ymd[:4]}-{ymd[4:6]}-{ymd[6:8]}'
        return ymd
    return text


def strip_req_name(req_name: str, strip_timestamp: bool = True, strip_version: bool = True) -> str:
    """去掉需求名中的时间戳、版本号后缀。

    例：One CRC-客服辅助专题-20260702-V0.1 → One CRC-客服辅助专题
    """
    name = str(req_name or '').strip()
    if not name:
        return ''

    changed = True
    while changed:
        changed = False
        if strip_version:
            new_name = re.sub(
                r'[\s_\-]*(?:[Vv](?:er(?:sion)?)?\.?\s*)?\d+(?:\.\d+)+(?:\.\d+)*$',
                '',
                name,
            ).rstrip(' -_')
            if new_name != name:
                name = new_name
                changed = True
                continue
        if strip_timestamp:
            new_name = re.sub(r'[\s_\-]*\d{8}$', '', name).rstrip(' -_')
            if new_name != name:
                name = new_name
                changed = True
                continue
            new_name = re.sub(r'[\s_\-]*\d{4}[-_/]?\d{2}[-_/]?\d{2}$', '', name).rstrip(' -_')
            if new_name != name:
                name = new_name
                changed = True
    return name


def _join_modules(module) -> str:
    if module is None:
        return ''
    if isinstance(module, list):
        return '/'.join(str(m).strip() for m in module if str(m).strip())
    return str(module).strip()


def _design_method_text(methods) -> str:
    if methods is None:
        return ''
    if isinstance(methods, list):
        return ','.join(str(m).strip() for m in methods if str(m).strip())
    return str(methods).strip()


def _format_step_action(step: dict, include_input_data: bool = True) -> str:
    action = str(step.get('操作') or step.get('步骤') or '').strip()
    input_data = str(step.get('输入数据') or step.get('输入') or '').strip()
    if not action:
        return ''
    if include_input_data and input_data and input_data not in action:
        return f'{action}，输入数据：{input_data}'
    return action


def _flatten_steps(steps, include_input_data: bool = True):
    if steps is None:
        return '', ''
    if isinstance(steps, str):
        return steps.strip(), ''
    if not isinstance(steps, list):
        return str(steps), ''

    actions = []
    expects = []
    for idx, step in enumerate(steps, 1):
        if isinstance(step, str):
            text = step.strip()
            if text and not text[0].isdigit():
                text = f'{idx}. {text}'
            actions.append(text)
            continue
        if not isinstance(step, dict):
            continue
        action = _format_step_action(step, include_input_data=include_input_data)
        expected = str(step.get('预期') or step.get('预期结果') or '').strip()
        if action:
            if not (action[0].isdigit() and ('.' in action[:4] or '、' in action[:4])):
                action = f'{idx}. {action}'
            actions.append(action)
        if expected:
            if not (expected[0].isdigit() and ('.' in expected[:4] or '、' in expected[:4])):
                expected = f'{idx}. {expected}'
            expects.append(expected)
    return '\n'.join(actions), '\n'.join(expects)


def _build_suite(case: dict, req_name: str, rule: dict) -> str:
    explicit = str(case.get('测试集') or '').strip()
    if explicit:
        return explicit

    module_path = _join_modules(case.get('模块') or case.get('模块名称'))
    raw_req = str(case.get('需求名称') or req_name or '').strip()
    clean_req = strip_req_name(
        raw_req,
        strip_timestamp=bool(rule.get('strip_req_timestamp', True)),
        strip_version=bool(rule.get('strip_req_version', True)),
    )
    pattern = rule.get('pattern') or '{req_name}/{module}'
    suite = pattern.replace('{req_name}', clean_req).replace('{module}', module_path)
    suite = re.sub(r'/+', '/', suite).strip('/')
    return suite


def _first_key(case: dict, keys: list) -> str:
    for key in keys or []:
        if key in case and case.get(key) is not None:
            val = case.get(key)
            if isinstance(val, list):
                return _design_method_text(val)
            text = str(val).strip()
            if text:
                return text
    return ''


def apply_field_rule(col: str, rule: dict, case: dict, index: int, ctx: dict) -> str:
    """按模板 field_rules 计算单个字段值。"""
    mode = (rule or {}).get('mode') or 'from'

    if mode == 'empty':
        return ''
    if mode == 'const':
        return str(rule.get('value') or '')
    if mode == 'seq':
        explicit = _first_key(case, rule.get('keys') or ['编号', '用例编号', '序号'])
        if explicit:
            return explicit
        digits = int(rule.get('digits') or 0)
        number = str(index).zfill(digits) if digits > 0 else str(index)
        prefix = str(rule.get('prefix') or '')
        if not prefix:
            return number
        return f"{prefix}{rule.get('separator', '')}{number}"
    if mode == 'suite':
        return _build_suite(case, ctx.get('req_name', ''), rule)
    if mode == 'module':
        explicit = _first_key(case, rule.get('keys') or [])
        if explicit:
            return explicit
        modules = case.get('模块') or case.get('模块名称') or []
        if isinstance(modules, str):
            modules = [modules]
        modules = [str(m).strip() for m in modules if str(m).strip()]
        if not modules:
            return ''
        level = rule.get('level', 'all')
        if level in ('first', 0, '0'):
            return modules[0]
        if level in ('last', -1, '-1'):
            return modules[-1]
        if isinstance(level, int) and -len(modules) <= level < len(modules):
            return modules[level]
        return str(rule.get('join') or '/').join(modules)
    if mode == 'steps':
        include_input = bool(rule.get('include_input_data', True))
        if isinstance(case.get('步骤'), list):
            steps_text, _ = _flatten_steps(case.get('步骤'), include_input_data=include_input)
            return steps_text
        return str(case.get('步骤') or '').strip()
    if mode == 'expected':
        raw_expected = case.get('预期结果')
        if isinstance(raw_expected, list):
            parts = []
            for idx, item in enumerate(raw_expected, 1):
                text = str(item or '').strip()
                if not text:
                    continue
                if not (text[0].isdigit() and ('.' in text[:4] or '、' in text[:4])):
                    text = f'{idx}. {text}'
                parts.append(text)
            if parts:
                return '\n'.join(parts)
        expected = str(raw_expected or '').strip()
        if expected and not expected.startswith('['):
            return expected
        if isinstance(case.get('步骤'), list):
            _, expected_text = _flatten_steps(case.get('步骤'), include_input_data=True)
            return expected_text
        return ''
    if mode == 'date':
        fmt = rule.get('format') or 'YYYYMMDD'
        key_candidates = ['创建时间'] if '创建' in col else ['更新时间']
        if '创建' in col:
            key_candidates = ['创建时间']
        elif '更新' in col:
            key_candidates = ['更新时间']
        raw = _first_key(case, key_candidates)
        if not raw and rule.get('default') == 'today':
            return _now_date(fmt)
        return _normalize_date(raw, fmt)
    if mode == 'explicit_only':
        return _first_key(case, rule.get('keys') or [col])
    if mode == 'comment_auto':
        text = _first_key(case, rule.get('keys') or ['注释', '备注'])
        if text:
            return text
        parts = []
        if rule.get('include_precondition'):
            pre = str(case.get('前置条件') or '').strip()
            if pre:
                parts.append(f'前置条件: {pre}')
        if rule.get('include_design_method'):
            method = _design_method_text(case.get('设计方法'))
            if method:
                parts.append(f'设计方法: {method}')
        return '；'.join(parts)
    if mode == 'from':
        text = _first_key(case, rule.get('keys') or [col])
        if not text:
            fb = rule.get('fallback')
            if fb == 'project_arg':
                text = ctx.get('project', '')
            elif fb == 'author_arg':
                text = ctx.get('author', '')
            elif fb == 'design_method':
                text = _design_method_text(case.get('设计方法'))
            elif rule.get('fallback_const') is not None:
                text = str(rule.get('fallback_const'))
        transform = rule.get('transform')
        if transform == 'upper':
            text = text.upper()
        return text

    # 未知 mode：尝试直接取同名列
    return _first_key(case, [col])


def normalize_case(case: dict, index: int, template_cfg: dict,
                   project: str = '', author: str = '', req_name: str = '') -> dict:
    """按项目模板将 Skill JSON 展平为一行。"""
    columns = template_cfg.get('columns') or DEFAULT_COLUMNS
    rules = template_cfg.get('field_rules') or {}
    ctx = {
        'project': project,
        'author': author,
        'req_name': req_name,
    }
    row = {}
    for col in columns:
        rule = rules.get(col) or {'mode': 'from', 'keys': [col]}
        row[col] = apply_field_rule(col, rule, case, index, ctx)
    return row


# ── Excel 写出 ───────────────────────────────────────────────────────────────

def _resolve_xlsx_base(template_cfg: dict):
    """模板配置的 xlsx 样式基底（保留原表标题行/配色/列宽等格式）。"""
    name = str((template_cfg or {}).get('xlsx_template') or '').strip()
    if not name:
        return None
    path = Path(name)
    if not path.is_absolute():
        path = TEMPLATES_DIR / name
    return path if path.exists() else None


def learn_template(template_path: str) -> dict:
    """学习用户 xlsx 表头结构，返回 schema（兼容旧能力）。"""
    wb = load_workbook(template_path)
    ws = wb.active
    columns = []
    column_widths = []
    for col_idx, cell in enumerate(ws[1], 1):
        if cell.value:
            col_name = str(cell.value).strip()
            columns.append(col_name)
            width = ws.column_dimensions[get_column_letter(col_idx)].width or 12
            column_widths.append(width)
    schema = {
        'source': template_path,
        'columns': columns,
        'widths': column_widths,
        'learned_at': str(Path(template_path).stat().st_mtime),
    }
    wb.close()
    return schema


def _apply_widths(ws, columns, widths):
    for i, width in enumerate(widths or []):
        if i < len(columns) and width:
            ws.column_dimensions[get_column_letter(i + 1)].width = width


def _clear_cells_beyond_columns(ws, row: int, n_columns: int, max_scan: int = 30):
    """清除列数之外的残留表头/标题单元格（旧模板多出的底色空列）。"""
    blank_font = Font()
    blank_fill = PatternFill(fill_type=None)
    blank_border = Border()
    for col in range(n_columns + 1, n_columns + max_scan + 1):
        cell = ws.cell(row=row, column=col)
        cell.value = None
        cell.font = blank_font
        cell.fill = blank_fill
        cell.border = blank_border
        cell.alignment = Alignment()


def _write_header(ws, columns, widths, style: dict = None, header_row: int = 1):
    style = style or {}
    header_font = Font(
        bold=bool(style.get('bold', True)),
        color=str(style.get('font_color') or 'FFFFFF'),
        size=style.get('font_size') or 11,
    )
    fill_color = str(style.get('fill') or '4472C4')
    header_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    for col, name in enumerate(columns, 1):
        cell = ws.cell(row=header_row, column=col, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal='center', vertical='center',
            wrap_text=bool(style.get('wrap_text', False)),
        )
        cell.border = border
    _clear_cells_beyond_columns(ws, header_row, len(columns))
    if style.get('height'):
        ws.row_dimensions[header_row].height = style['height']
    _apply_widths(ws, columns, widths)


def _write_title_row(ws, columns, cfg: dict, req_name: str):
    """写合并的报表大标题行（如「XXX — 场景用例测试汇总表」）。"""
    row = int(cfg.get('row') or 1)
    clean_req = strip_req_name(
        req_name,
        strip_timestamp=bool(cfg.get('strip_req_timestamp', True)),
        strip_version=bool(cfg.get('strip_req_version', True)),
    )
    text = str(cfg.get('pattern') or '{req_name}').replace('{req_name}', clean_req).strip(' —-')
    target = f'A{row}:{get_column_letter(max(1, len(columns)))}{row}'
    existing = [str(r) for r in ws.merged_cells.ranges]
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == row and rng.max_row == row and str(rng) != target:
            ws.unmerge_cells(str(rng))
            existing.remove(str(rng))
    if len(columns) > 1 and target not in existing:
        ws.merge_cells(target)

    cell = ws.cell(row=row, column=1, value=text)
    fill_color = str(cfg.get('fill') or '1C3A5E')
    cell.font = Font(
        bold=bool(cfg.get('bold', True)),
        color=str(cfg.get('font_color') or 'FFFFFF'),
        size=cfg.get('font_size') or 14,
    )
    cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    cell.alignment = Alignment(horizontal='center', vertical='center')
    if cfg.get('height'):
        ws.row_dimensions[row].height = cfg['height']


def _build_col_index(columns):
    col_index = {}
    for i, col_name in enumerate(columns):
        normalized = col_name.lower().strip()
        standard_name = FIELD_MAP.get(normalized, col_name)
        col_index[standard_name] = i + 1
        col_index[col_name] = i + 1
    return col_index


DEFAULT_DATA_VALIDATION = {
    '优先级': ['P0', 'P1', 'P2', 'P3'],
    '自动化类型': ['手工', '半自动', '自动'],
}


def add_data_validation(ws, start_row: int, end_row: int, col_index: dict, spec: dict = None):
    spec = spec if spec is not None else DEFAULT_DATA_VALIDATION
    for col_name, options in spec.items():
        if col_name not in col_index or not options:
            continue
        formula = '"{}"'.format(','.join(str(o) for o in options))
        if len(formula) > 255:
            continue
        dv = DataValidation(type='list', formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        target_col = col_index[col_name]
        for row in range(start_row, end_row + 1):
            dv.add(ws.cell(row=row, column=target_col))


def apply_priority_colors(ws, start_row: int, end_row: int, col_index: dict):
    if '优先级' not in col_index:
        return
    priority_col = col_index['优先级']
    for row in range(start_row, end_row + 1):
        cell = ws.cell(row=row, column=priority_col)
        priority = str(cell.value).upper() if cell.value else ''
        if priority in PRIORITY_COLORS:
            cell.fill = PatternFill(
                start_color=PRIORITY_COLORS[priority],
                end_color=PRIORITY_COLORS[priority],
                fill_type='solid',
            )
            if priority in ['P0', 'P1']:
                cell.font = Font(bold=True, color='FFFFFF')


def create_traceability_sheet(wb, data: list, requirements: list = None):
    ws = wb.create_sheet(title='需求追溯矩阵')
    req_case_map = {}
    for case in data:
        req_id = case.get('标识符') or case.get('需求ID') or case.get('关联需求ID') or ''
        if req_id:
            for rid in [r.strip() for r in str(req_id).split(',') if r.strip()]:
                req_case_map.setdefault(rid, [])
                case_id = case.get('编号') or case.get('用例编号') or case.get('名称') or case.get('用例标题') or ''
                if case_id:
                    req_case_map[rid].append(case_id)
    if requirements:
        for req in requirements:
            req_id = req.get('id') or req.get('需求ID') or ''
            if req_id and req_id not in req_case_map:
                req_case_map[req_id] = []

    headers = ['需求ID', '需求名称', '所属模块', '关联用例', '用例数量', '覆盖状态']
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='2E7D32', end_color='2E7D32', fill_type='solid')
    border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    for col, name in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border

    row_idx = 2
    covered_count = 0
    for req_id, case_ids in sorted(req_case_map.items()):
        case_count = len(case_ids)
        covered = case_count > 0
        if covered:
            covered_count += 1
        ws.cell(row=row_idx, column=1, value=req_id).border = border
        ws.cell(row=row_idx, column=2, value='').border = border
        ws.cell(row=row_idx, column=3, value='').border = border
        ws.cell(row=row_idx, column=4, value=', '.join(case_ids)).border = border
        ws.cell(row=row_idx, column=5, value=case_count).border = border
        status_cell = ws.cell(row=row_idx, column=6)
        status_cell.value = '已覆盖' if covered else '未覆盖'
        status_cell.border = border
        if not covered:
            status_cell.fill = PatternFill(start_color='FFCDD2', end_color='FFCDD2', fill_type='solid')
        row_idx += 1

    for i, width in enumerate([14, 25, 15, 40, 10, 12]):
        ws.column_dimensions[get_column_letter(i + 1)].width = width
    ws.freeze_panes = 'A2'
    return covered_count, len(req_case_map)


def create_coverage_stats_sheet(wb, data: list, covered_count: int, total_req_count: int):
    ws = wb.create_sheet(title='覆盖率统计')
    total_cases = len(data)
    priority_counts = {'P0': 0, 'P1': 0, 'P2': 0, 'P3': 0}
    orphan_count = 0
    for case in data:
        priority = str(case.get('优先级') or case.get('priority') or '').upper()
        if priority in priority_counts:
            priority_counts[priority] += 1
        req_id = case.get('标识符') or case.get('需求ID') or case.get('关联需求ID') or ''
        if not req_id:
            orphan_count += 1
    coverage_rate = (covered_count / total_req_count * 100) if total_req_count > 0 else 0
    coverage_depth = (total_cases / total_req_count) if total_req_count > 0 else 0
    stats = [
        ('统计项', '数值'),
        ('总需求数', total_req_count),
        ('已覆盖需求数', covered_count),
        ('未覆盖需求数', total_req_count - covered_count),
        ('需求覆盖率', f'{coverage_rate:.1f}%'),
        ('', ''),
        ('总用例数', total_cases),
        ('覆盖深度', f'{coverage_depth:.2f} 用例/需求'),
        ('孤儿用例数', orphan_count),
        ('', ''),
        ('P0 用例数', priority_counts['P0']),
        ('P1 用例数', priority_counts['P1']),
        ('P2 用例数', priority_counts['P2']),
        ('P3 用例数', priority_counts['P3']),
    ]
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='1565C0', end_color='1565C0', fill_type='solid')
    border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    for row_idx, (label, value) in enumerate(stats, 1):
        label_cell = ws.cell(row=row_idx, column=1, value=label)
        value_cell = ws.cell(row=row_idx, column=2, value=value)
        if row_idx == 1:
            label_cell.font = header_font
            label_cell.fill = header_fill
            value_cell.font = header_font
            value_cell.fill = header_fill
        label_cell.border = border
        value_cell.border = border
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 20


def generate_excel(cases: list, output_path: str, project: str = '', author: str = '',
                   template: str = None, schema: dict = None, traceability: bool = False,
                   requirements: list = None, req_name: str = '',
                   template_id: str = '', project_path: str = ''):
    """生成测试用例 Excel（按项目模板填充）。"""
    template_cfg = load_excel_template(template_id=template_id, project_path=project_path)
    # 项目列常量优先取模板，其次命令行
    project_rule = (template_cfg.get('field_rules') or {}).get('项目') or {}
    if project_rule.get('mode') == 'const' and project_rule.get('value'):
        project = str(project_rule.get('value'))
    elif not project:
        project = template_cfg.get('display_name') or ''

    rows = [
        normalize_case(
            case, idx, template_cfg,
            project=project, author=author, req_name=req_name,
        )
        for idx, case in enumerate(cases, 1)
    ]

    header_row = int(template_cfg.get('header_row') or 1)
    title_cfg = template_cfg.get('title_row') or {}
    base_xlsx = Path(template) if (template and Path(template).exists()) else _resolve_xlsx_base(template_cfg)

    if schema:
        columns = list(schema.get('columns') or template_cfg.get('columns') or DEFAULT_COLUMNS)
        widths = schema.get('widths') or template_cfg.get('widths') or DEFAULT_WIDTHS
    else:
        columns = list(template_cfg.get('columns') or DEFAULT_COLUMNS)
        widths = template_cfg.get('widths') or DEFAULT_WIDTHS
    if not columns:
        columns = list(DEFAULT_COLUMNS)
    if len(widths) < len(columns):
        widths = list(widths) + [12] * (len(columns) - len(widths))

    if base_xlsx:
        wb = load_workbook(base_xlsx)
        ws = wb.active
        # JSON 列定义为准；重写表头并清掉旧模板多出的空表头底色
        start_row = header_row + 1
        if ws.max_row >= start_row:
            for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row):
                for cell in row:
                    cell.value = None
        _write_header(ws, columns, widths,
                      style=template_cfg.get('header_style'), header_row=header_row)
        if title_cfg.get('enabled'):
            _clear_cells_beyond_columns(ws, int(title_cfg.get('row') or 1), len(columns))
    else:
        start_row = header_row + 1
        wb = Workbook()
        ws = wb.active
        ws.title = template_cfg.get('sheet_title') or '测试用例'
        _write_header(ws, columns, widths,
                      style=template_cfg.get('header_style'), header_row=header_row)

    if title_cfg.get('enabled'):
        _write_title_row(ws, columns, title_cfg, req_name)
        _clear_cells_beyond_columns(ws, int(title_cfg.get('row') or 1), len(columns))

    col_index = _build_col_index(columns)
    border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    for row_idx, case in enumerate(rows, start_row):
        for key, value in case.items():
            col_num = col_index.get(key)
            if col_num:
                cell = ws.cell(row=row_idx, column=col_num, value=value)
                cell.alignment = Alignment(vertical='top', wrap_text=True)
                cell.border = border

    end_row = start_row + len(rows) - 1 if rows else start_row
    add_data_validation(ws, start_row, end_row, col_index, template_cfg.get('data_validation'))
    if template_cfg.get('priority_colors', True):
        apply_priority_colors(ws, start_row, end_row, col_index)
    ws.freeze_panes = template_cfg.get('freeze_panes') or f'A{start_row}'

    if traceability:
        covered_count, total_req_count = create_traceability_sheet(wb, cases, requirements)
        create_coverage_stats_sheet(wb, cases, covered_count, total_req_count)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"已生成: {output_path}")
    print(f"使用模板: {template_cfg.get('id')} ({template_cfg.get('display_name')})")


def main():
    parser = argparse.ArgumentParser(description='生成测试用例 Excel（支持按项目切换模板）')
    parser.add_argument('-o', '--output', help='输出文件路径')
    parser.add_argument('-d', '--data', help='JSON 格式测试用例数据（字符串）')
    parser.add_argument('-f', '--file', help='JSON 文件路径')
    parser.add_argument('-t', '--template', help='xlsx 表头模板文件路径（可选）')
    parser.add_argument('-s', '--schema', help='schema JSON')
    parser.add_argument('--template-id', default='',
                        help='项目模板 ID（如 one-crc / _default）；默认读 project-context')
    parser.add_argument('--project-path', default=str(SKILL_ROOT),
                        help='项目根目录（用于读取 .memory/project-context.json）')
    parser.add_argument('--list-templates', action='store_true', help='列出可用 Excel 项目模板')
    parser.add_argument('--title', '--project', dest='project', default='',
                        help='项目名称（部分模板的项目列会忽略此值而用常量）')
    parser.add_argument('--req-name', default='', help='需求文档名称（不含扩展名）')
    parser.add_argument('--author', default='', help='作者')
    parser.add_argument('--learn', help='学习 xlsx 表头并输出 schema')
    parser.add_argument('--traceability', action='store_true', help='生成追溯矩阵 Sheet')
    parser.add_argument('-r', '--requirements', help='需求列表 JSON')
    args = parser.parse_args()

    try:
        if args.list_templates:
            items = list_excel_templates()
            print(json.dumps(items, ensure_ascii=False, indent=2))
            return

        if args.learn:
            print(json.dumps(learn_template(args.learn), ensure_ascii=False, indent=2))
            return

        if not args.output:
            print('错误：请通过 -o/--output 指定输出路径', file=sys.stderr)
            sys.exit(1)

        if args.file:
            cases = json.loads(Path(args.file).read_text(encoding='utf-8'))
        elif args.data:
            cases = json.loads(args.data)
        else:
            cases = json.loads(sys.stdin.read())

        if not isinstance(cases, list):
            raise ValueError('输入数据必须是 JSON 数组')

        schema = json.loads(args.schema) if args.schema else None
        requirements = json.loads(args.requirements) if args.requirements else None

        generate_excel(
            cases=cases,
            output_path=args.output,
            project=args.project,
            author=args.author,
            template=args.template,
            schema=schema,
            traceability=args.traceability,
            requirements=requirements,
            req_name=args.req_name,
            template_id=args.template_id,
            project_path=args.project_path,
        )

    except json.JSONDecodeError as e:
        print(f'JSON 解析错误: {e}', file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f'数据错误: {e}', file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f'生成失败: {e}', file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
