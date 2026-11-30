#!/usr/bin/env python3
"""Save numbered weekly plans, prepare status questions, and check PPT safeguards.

Only ``save`` writes its explicitly supplied JSON state file. No command edits a
PPT, changes a business document, contacts a service, or infers task completion.
"""

from __future__ import annotations

import argparse
import copy
from datetime import date, datetime, timezone, timedelta
import hashlib
import json
import os
from pathlib import Path
import posixpath
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile


NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
}
FIELDS = ('number', 'project', 'work', 'owner', 'due')
HEADERS = ('序号', '项目', '工作安排', '执行人', '预计时间')
STATUSES = ('已完成', '正在推进', '受阻')
FOOTER = re.compile(r'^\d{4}/\d{1,2}/\d{1,2}[—–-](?:\d{4}/)?\d{1,2}/\d{1,2}周报$')


def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def sha(data):
    return hashlib.sha256(data).hexdigest()


def compact(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def no_key(value):
    text = str(value).strip()
    return str(int(text)) if re.fullmatch(r'[0-9]+', text) else text


def cell_text(cell):
    paragraphs = []
    for paragraph in cell.findall('a:txBody/a:p', NS):
        text = []
        for child in paragraph.iter():
            if child.tag == f'{{{NS["a"]}}}t':
                text.append(child.text or '')
            elif child.tag == f'{{{NS["a"]}}}br':
                text.append('\n')
            elif child.tag == f'{{{NS["a"]}}}tab':
                text.append('\t')
        paragraphs.append(''.join(text))
    return '\n'.join(paragraphs).strip()


def slide_part(package, number):
    presentation = ET.fromstring(package.read('ppt/presentation.xml'))
    slides = presentation.findall('p:sldIdLst/p:sldId', NS)
    if not 1 <= number <= len(slides):
        raise ValueError(f'Slide {number} does not exist')
    rels = ET.fromstring(package.read('ppt/_rels/presentation.xml.rels'))
    targets = {r.get('Id'): r.get('Target') for r in rels}
    target = targets[slides[number - 1].get(f'{{{NS["r"]}}}id')]
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath('ppt/' + target)


def numbered_table(package, slide):
    part = slide_part(package, slide)
    root = ET.fromstring(package.read(part))
    matches = []
    for table in root.findall('.//a:tbl', NS):
        rows = table.findall('a:tr', NS)
        if not rows:
            continue
        headers = [re.sub(r'\s+', '', cell_text(c)) for c in rows[0].findall('a:tc', NS)]
        if all(h in headers for h in HEADERS):
            matches.append((part, table, headers))
    if len(matches) != 1:
        raise ValueError(f'Slide {slide} needs exactly one numbered work-arrangement table')
    return matches[0]


def validate_tasks(value):
    tasks = value.get('tasks') if isinstance(value, dict) else value
    if not isinstance(tasks, list) or not tasks:
        raise ValueError('A nonempty tasks array is required')
    result, seen = [], set()
    for item in tasks:
        if not isinstance(item, dict) or any(not isinstance(item.get(k), str) for k in FIELDS):
            raise ValueError(f'Each task needs original string fields: {FIELDS}')
        task = {k: item[k] for k in FIELDS}
        key = no_key(task['number'])
        if not key or key in seen or not task['work'].strip():
            raise ValueError('Task numbers must be nonempty and unique; work must be nonempty')
        seen.add(key)
        result.append(task)
    return result


def extract_plan(pptx, slide=4):
    path = Path(pptx)
    with zipfile.ZipFile(path) as package:
        part, table, headers = numbered_table(package, slide)
        tasks = []
        for row in table.findall('a:tr', NS)[1:]:
            cells = [cell_text(c) for c in row.findall('a:tc', NS)]
            if not any(cells):
                continue
            if len(cells) != len(headers):
                raise ValueError('Merged or incomplete task row needs manual inspection')
            task = {key: cells[headers.index(label)] for key, label in zip(FIELDS, HEADERS)}
            if '完成情况' in headers:
                task['status'] = cells[headers.index('完成情况')]
            tasks.append(task)
        validate_tasks(tasks)
        return {'tasks': tasks, 'table_xml': ET.tostring(table, encoding='unicode'),
                'source': {'path': str(path.resolve()), 'sha256': sha(path.read_bytes()),
                           'slide': slide, 'part': part}}


def read_state(path):
    if not Path(path).exists():
        return {'schema_version': 1, 'plans': {}}
    state = read_json(path)
    if state.get('schema_version') != 1 or not isinstance(state.get('plans'), dict):
        raise ValueError('Unknown plan state format; existing file was not overwritten')
    return state


def write_state(path, state):
    path = Path(path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix='.' + path.name + '.', suffix='.tmp', dir=path.parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8', newline='\n') as stream:
            json.dump(state, stream, ensure_ascii=False, indent=2)
            stream.write('\n')
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def save_plan(path, meeting, stage, plan):
    state = read_state(path)
    tasks = validate_tasks(plan)
    digest = sha(compact(tasks).encode('utf-8'))
    table_xml = plan.get('table_xml')
    fingerprint = sha(compact([tasks, table_xml]).encode('utf-8'))
    key = meeting.isoformat()
    bucket = state['plans'].setdefault(key, {'revisions': []})
    previous = bucket.get('latest')
    revision = 1 if not previous else previous['revision'] + (previous['fingerprint'] != fingerprint)
    snapshot = {'meeting_date': key, 'stage': stage, 'revision': revision,
                'plan_digest': digest, 'fingerprint': fingerprint, 'tasks': tasks,
                'table_xml': table_xml, 'source': plan.get('source', {})}
    same = previous and all(previous.get(k) == v for k, v in snapshot.items())
    if same:
        return {'ok': True, 'changed': False, 'meeting_date': key, 'revision': revision}
    snapshot['saved_at'] = datetime.now(timezone(timedelta(hours=8))).isoformat(timespec='seconds')
    if previous and previous['fingerprint'] != fingerprint:
        bucket['revisions'].append(copy.deepcopy(previous))
    bucket['latest'] = snapshot
    if stage == 'confirmed':
        bucket['confirmed'] = copy.deepcopy(snapshot)
    write_state(path, state)
    return {'ok': True, 'changed': True, 'meeting_date': key, 'revision': revision,
            'stage': stage, 'task_count': len(tasks)}


def prior_plan(path, meeting, use_latest=False):
    state = read_state(path)
    keys = [key for key in state['plans'] if date.fromisoformat(key) < meeting]
    if not keys:
        raise ValueError('No earlier meeting plan; specify the real previous report before asking statuses')
    confirmed_keys = [key for key in keys if state['plans'][key].get('confirmed')]
    key = max(keys) if use_latest or not confirmed_keys else max(confirmed_keys)
    bucket = state['plans'][key]
    confirmed, latest = bucket.get('confirmed'), bucket.get('latest')
    if not latest:
        raise ValueError('Previous meeting plan is incomplete')
    selected = latest if use_latest or not confirmed else confirmed
    newer_meetings = sorted(k for k in keys if k > key)
    source_path = selected.get('source', {}).get('path')
    source_changed = False
    source_available = False
    if source_path:
        try:
            source_available = True
            source_changed = sha(Path(source_path).read_bytes()) != selected['source'].get('sha256')
        except OSError:
            source_available = False
    return {'source_meeting_date': key, 'selected_stage': selected['stage'],
            'revision': selected['revision'], 'tasks': selected['tasks'],
            'plan_digest': selected['plan_digest'], 'source': selected['source'],
            'requires_plan_confirmation': selected['stage'] != 'confirmed' or bool(newer_meetings) or source_changed,
            'newer_unconfirmed_meeting_dates': newer_meetings,
            'source_file_available': source_available, 'source_changed_on_disk': source_changed,
            'newer_unconfirmed_plan': bool(confirmed and latest['fingerprint'] != confirmed['fingerprint']),
            'allowed_statuses': list(STATUSES),
            'question': '请按序号确认上周哪些工作已完成、哪些正在推进、哪些受阻；受阻原因可补充。'}


def check_statuses(plan, answers):
    tasks = validate_tasks(plan)
    if not isinstance(answers, dict):
        raise ValueError('Status answers must be an object keyed by the original task numbers')
    keyed = {}
    for key, value in answers.items():
        number = no_key(key)
        if number in keyed:
            raise ValueError('Duplicate status answer number')
        keyed[number] = value.get('status') if isinstance(value, dict) else value
    expected = {no_key(task['number']) for task in tasks}
    extra = sorted(set(keyed) - expected)
    missing = [task['number'] for task in tasks if no_key(task['number']) not in keyed]
    invalid = [task['number'] for task in tasks if no_key(task['number']) in keyed
               and keyed[no_key(task['number'])] not in STATUSES]
    return {'ok': not (extra or missing or invalid), 'missing_numbers': missing,
            'unknown_numbers': extra, 'invalid_status_numbers': invalid,
            'tasks': [dict(task, status=keyed.get(no_key(task['number']))) for task in tasks]}


def audit_carryover(previous, candidate, answers):
    plan = previous if isinstance(previous, dict) else extract_plan(previous, 4)
    review = extract_plan(candidate, 1)
    checked = check_statuses(plan, answers)
    errors = []
    if not checked['ok']:
        errors.append({'kind': 'unconfirmed_or_invalid_statuses', 'details': checked})
    if validate_tasks(plan) != validate_tasks(review):
        errors.append({'kind': 'previous_plan_not_copied_exactly',
                       'expected': validate_tasks(plan), 'actual': validate_tasks(review)})
    if checked['ok']:
        actual = {task['number']: task.get('status') for task in review['tasks']}
        for task in checked['tasks']:
            if actual.get(task['number']) != task['status']:
                errors.append({'kind': 'status_not_user_confirmed', 'number': task['number']})
    return {'ok': not errors, 'errors': errors, 'task_count': len(plan['tasks'])}


def signature(element):
    text = element.text or ''
    if element.tag != f'{{{NS["a"]}}}t' and not text.strip():
        text = ''
    return (element.tag, tuple(sorted(element.attrib.items())), text,
            tuple(signature(child) for child in element))


def footer_shapes(root):
    result = []
    for shape in root.findall('.//p:sp', NS):
        props = shape.find('p:nvSpPr/p:cNvPr', NS)
        placeholder = shape.find('p:nvSpPr/p:nvPr/p:ph', NS)
        name = (props.get('name', '') if props is not None else '').lower()
        is_footer = placeholder is not None and placeholder.get('type') in {'ftr', 'footer'}
        text = ''.join(t.text or '' for t in shape.findall('.//a:t', NS))
        if (is_footer or '页脚' in name or 'footer' in name) and FOOTER.fullmatch(re.sub(r'\s+', '', text)):
            result.append(shape)
    return result


def dependency_parts(package, start):
    names, seen, pending = set(package.namelist()), set(), [start]
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        if part not in names:
            raise ValueError('Missing protected slide dependency: ' + part)
        seen.add(part)
        relname = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
        if relname not in names:
            continue
        seen.add(relname)
        for relationship in ET.fromstring(package.read(relname)):
            if relationship.get('TargetMode') == 'External':
                continue
            target = relationship.get('Target', '')
            target = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
            pending.append(target)
    return seen


def audit_overview(template, candidate, report_start, report_end, allowed_ids=()):
    end = report_end.strftime('%m/%d') if report_start.year == report_end.year else report_end.strftime('%Y/%m/%d')
    expected = report_start.strftime('%Y/%m/%d') + '—' + end + '周报'
    errors = []
    with zipfile.ZipFile(template) as source, zipfile.ZipFile(candidate) as output:
        src_part, out_part = slide_part(source, 3), slide_part(output, 3)
        src, out = ET.fromstring(source.read(src_part)), ET.fromstring(output.read(out_part))
        present_ids = {p.get('id') for p in src.findall('.//p:cNvPr', NS)}
        if any(shape_id not in present_ids for shape_id in allowed_ids):
            errors.append({'kind': 'unknown_user_requested_shape_id'})
        original_footers, final_footers = footer_shapes(src), footer_shapes(out)
        if not original_footers or len(original_footers) != len(final_footers):
            errors.append({'kind': 'weekly_footer_missing_or_restructured'})
        for footer in final_footers:
            text = ''.join(t.text or '' for t in footer.findall('.//a:t', NS))
            if re.sub(r'\s+', '', text) != expected:
                errors.append({'kind': 'incorrect_weekly_footer', 'expected': expected, 'actual': text})
        for footer in original_footers + final_footers:
            for leaf in footer.findall('.//a:t', NS):
                leaf.text = '<allowed-footer-text>'
        for root in (src, out):
            for shape in root.findall('.//p:sp', NS):
                props = shape.find('p:nvSpPr/p:cNvPr', NS)
                if props is not None and props.get('id') in allowed_ids:
                    for leaf in shape.findall('.//a:t', NS):
                        leaf.text = '<user-requested-text-micro-edit>'
        if signature(src) != signature(out):
            errors.append({'kind': 'third_slide_body_framework_or_format_changed'})
        for part in sorted(dependency_parts(source, src_part) - {src_part}):
            try:
                a, b = source.read(part), output.read(part)
            except KeyError:
                errors.append({'kind': 'protected_dependency_missing', 'part': part})
                continue
            same = a == b
            if not same and (part.endswith('.xml') or part.endswith('.rels')):
                same = signature(ET.fromstring(a)) == signature(ET.fromstring(b))
            if not same:
                errors.append({'kind': 'protected_dependency_changed', 'part': part})
    return {'ok': not errors, 'errors': errors, 'allowed_text_shape_ids': list(allowed_ids)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    extract = commands.add_parser('extract')
    extract.add_argument('--pptx', required=True, type=Path)
    extract.add_argument('--slide', type=int, default=4)
    save = commands.add_parser('save')
    inputs = save.add_mutually_exclusive_group(required=True)
    inputs.add_argument('--pptx', type=Path)
    inputs.add_argument('--plan-json', type=Path)
    save.add_argument('--source-note')
    save.add_argument('--meeting-date', type=date.fromisoformat, required=True)
    save.add_argument('--stage', choices=['draft', 'confirmed'], required=True)
    save.add_argument('--state-file', type=Path, required=True)
    questions = commands.add_parser('questions')
    questions.add_argument('--meeting-date', type=date.fromisoformat, required=True)
    questions.add_argument('--state-file', type=Path, required=True)
    questions.add_argument('--use-latest', action='store_true')
    statuses = commands.add_parser('check-statuses')
    statuses.add_argument('--plan-json', type=Path, required=True)
    statuses.add_argument('--statuses', type=Path, required=True)
    carry = commands.add_parser('audit-carryover')
    carry_source = carry.add_mutually_exclusive_group(required=True)
    carry_source.add_argument('--previous', type=Path)
    carry_source.add_argument('--plan-json', type=Path)
    carry.add_argument('--candidate', type=Path, required=True)
    carry.add_argument('--statuses', type=Path, required=True)
    overview = commands.add_parser('audit-overview')
    overview.add_argument('--template', type=Path, required=True)
    overview.add_argument('--candidate', type=Path, required=True)
    overview.add_argument('--report-start', type=date.fromisoformat, required=True)
    overview.add_argument('--report-end', type=date.fromisoformat, required=True)
    overview.add_argument('--allow-text-shape-id', action='append', default=[])
    args = parser.parse_args()
    try:
        if args.command == 'extract':
            result = extract_plan(args.pptx, args.slide)
        elif args.command == 'save':
            if args.pptx:
                plan = extract_plan(args.pptx)
            else:
                if args.stage != 'draft' or not args.source_note:
                    raise ValueError('User plan JSON needs stage=draft and a brief --source-note; confirm from the archived PPT')
                plan = {'tasks': validate_tasks(read_json(args.plan_json)),
                        'source': {'kind': 'user_update', 'note': args.source_note}}
            result = save_plan(args.state_file, args.meeting_date, args.stage, plan)
        elif args.command == 'questions':
            result = prior_plan(args.state_file, args.meeting_date, args.use_latest)
        elif args.command == 'check-statuses':
            result = check_statuses(read_json(args.plan_json), read_json(args.statuses))
        elif args.command == 'audit-carryover':
            source_plan = read_json(args.plan_json) if args.plan_json else args.previous
            result = audit_carryover(source_plan, args.candidate, read_json(args.statuses))
        else:
            if args.report_end < args.report_start:
                raise ValueError('Report end is before report start')
            result = audit_overview(args.template, args.candidate, args.report_start, args.report_end, args.allow_text_shape_id)
    except (OSError, ValueError, KeyError, ET.ParseError, zipfile.BadZipFile) as error:
        print(json.dumps({'ok': False, 'error': str(error)}, ensure_ascii=False, indent=2))
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get('ok', True) else 1


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    raise SystemExit(main())
