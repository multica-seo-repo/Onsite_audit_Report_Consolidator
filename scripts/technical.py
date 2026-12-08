"""Read the registered technical producer, including v1 workbooks."""
from collections import defaultdict
from pathlib import Path
import hashlib
import json
import openpyxl

ROOT = Path(__file__).resolve().parent
RULES = json.loads((ROOT / 'technical-checks.json').read_text())
STATUS = {'Issue':'✖', 'Human Check':'Human check', 'Observation':'-', 'Pass':'✔', 'N/A':'NA'}


def rows(sheet, fields):
    headers = [cell.value for cell in sheet[1]]
    if headers not in [fields, fields + ['check_key']] or sheet.merged_cells.ranges:
        raise ValueError(f'Unknown technical headers: {sheet.title}')
    for number, cells in enumerate(sheet.iter_rows(min_row=2), 2):
        if all(cell.value is None for cell in cells):
            continue
        if any(cell.data_type == 'f' for cell in cells):
            raise ValueError(f'Unexpected source formula: {sheet.title}!{number}')
        row = dict(zip(headers, (cell.value for cell in cells)))
        matches = [k for k, (item, label, dest) in RULES.items()
                   if str(row['Item No.']) == item and row['Item Name'] == label]
        if len(matches) != 1 or row.get('check_key', matches[0]) != matches[0]:
            raise ValueError(f'Invalid technical identity: {sheet.title}!{number}')
        yield matches[0], number, row


def read_technical(path, src, manifest, checks, sources, warnings):
    from inputs import iso, url_entries
    iso(src['date'])
    if path.name != f"26-28 {manifest['company']}_technical_audit_{src['date']}.xlsx":
        raise ValueError(f'Technical filename company, topic or date mismatch: {path.name}')
    keys = src.get('checks', list(RULES))
    if not isinstance(keys,list) or not keys or len(set(keys)) != len(keys) or set(keys)-RULES.keys():
        raise ValueError('Invalid technical check keys')
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    book = openpyxl.load_workbook(path)
    parts = {}
    details = defaultdict(list)
    try:
        for key, number, row in rows(book['Checklist'], ['Item No.', 'Item Name', 'Check Result', 'Findings', 'Instruction']):
            if key in parts or row['Check Result'] not in STATUS or not row['Findings'] or not row['Instruction']:
                raise ValueError(f'Invalid technical Checklist row {number}')
            parts[key] = dict(row, source_row=number)
        if set(parts) != set(keys):
            raise ValueError('Technical source coverage differs from manifest')
        seen_url = False
        for sheet in book:
            if sheet.title == 'Checklist':
                continue
            groups = {'URL details':'26', 'HTTP details':'27', 'Speed details':'28'}
            if sheet.title not in groups:
                raise ValueError(f'Unknown technical detail sheet {sheet.title}')
            for key, number, row in rows(sheet, ['Item No.', 'Item Name', 'Address', 'Source', 'Evidence']):
                if key not in parts or RULES[key][2][:2] != groups[sheet.title]:
                    raise ValueError(f'Unexpected technical detail {sheet.title}!{number}')
                address = row['Address']
                if not address or not row['Evidence']:
                    raise ValueError(f'Missing technical evidence: {sheet.title}!{number}')
                urls = url_entries('Address', address, {'field_aliases':{'address':['Address']}}, {}, key, set(manifest['site_hosts']), set())
                seen_url = True
                details[key].append(dict(source_row=number,source_sheet=sheet.title,values=row,
                                         validated_urls={'Address':urls},identity_fields=[key]))
        if not seen_url:
            warnings.append(f'{path.name}: no structured URLs; identity relies on declared company/run scope.')
    finally:
        book.close()
    by_target = defaultdict(list)
    for key in RULES:
        if key in parts:
            by_target[RULES[key][2]].append(key)
    for ident, members in by_target.items():
        if ident in checks:
            raise ValueError(f'Overlapping technical destination: {ident}')
        records = [parts[k] for k in members]
        statuses = [r['Check Result'] for r in records]
        if any(parts[k]['Check Result']=='Issue' and not details[k] for k in members):
            raise ValueError(f'Missing technical issue evidence: {ident}')
        rows_out = [d for k in members for d in details[k]]
        status = next(s for s in STATUS if s in statuses)
        partial = ident=='27.1' and len(members)==1
        if partial and status=='Pass':
            status='Observation'
        findings = '\n'.join(f"{r['Item Name']} [{r['Check Result']}]: {r['Findings']}" for r in records)
        if partial:
            findings += '\nPartial 27.1 coverage; companion check not supplied.'
        checks[ident] = dict(id=ident,topic='technical_audit',source_file=src['file'],source_sheet='Checklist',
            source_row=records[0]['source_row'],source_date=src['date'],source_check_name=' / '.join(members),
            source_schema='technical-v1-v2',detail_table_state='observed' if rows_out else 'no detail rows',
            detail_count=len(rows_out),details=rows_out,extra_checklist=dict(zip(members,records)),status=STATUS[status],
            raw_status=' / '.join(statuses),findings=findings,instruction='\n'.join(r['Instruction'] for r in records))
    sources.append(dict(file=src['file'],path=str(path),sha256=digest,date=src['date'],topic='technical_audit',checks=keys))
