"""Контекст запуска Food: дата папки Sources, справочники и проверенные исходники."""

import copy
import json
import re
import sys
from difflib import SequenceMatcher
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'Tasks/02.Movement/Tools'))
from extract_order import load_shpo

TASK = ROOT / 'Tasks/01.Food'


def run_paths(folder):
    if not re.fullmatch(r'\d{4}\.\d{2}\.\d{2}', folder):
        raise ValueError('Дата должна соответствовать имени папки Sources: YYYY.MM.DD')
    day = datetime.strptime(folder, '%Y.%m.%d').date()
    source = TASK / 'Sources' / folder
    if not source.is_dir():
        raise FileNotFoundError(f'Пользовательская папка исходников отсутствует: {source}')
    return day, source, TASK / 'Results' / folder, TASK / 'Work' / folder


def order_for_date(day, number=None):
    book = load_workbook(Path('C:/WORK/Windows/Projects/ExcelPrototype/PROJECTS_EXCEL/workbook/Dependencies/Накази.xlsx'), data_only=True)
    try:
        found = [(sheet, table) for sheet in book for table in sheet.tables.values() if table.name == 'tbOrders']
        if len(found) != 1:
            raise ValueError('Справочник должен содержать единственную таблицу tbOrders')
        sheet, table = found[0]
        left, top, right, bottom = range_boundaries(table.ref)
        rows = list(sheet.iter_rows(min_row=top + 1, max_row=bottom, min_col=left, max_col=right, values_only=True))
        matches = [row for row in rows if isinstance(row[0], datetime) and row[0].date() == day]
        if number is not None:
            matches = [row for row in matches if row[1] == number]
        if len(matches) != 1 or any(value is None for value in matches[0][:5]):
            raise ValueError(f'Нет однозначных полных реквизитов приказа на {day}')
        row = matches[0]
        return dict(date=day.isoformat(), number=int(row[1]), signatory=str(row[2]), name=str(row[3]), rank=str(row[4]))
    finally:
        book.close()


def normalized(name):
    return ' '.join(name.upper().replace('’', "'").replace('`', "'").split())


def load_run(folder):
    day, source, results, work = run_paths(folder)
    manifest = json.loads((work / 'reports.json').read_text(encoding='utf-8'))
    if manifest['source_folder'] != folder:
        raise ValueError('Рабочие данные относятся к другой папке Sources')
    order = order_for_date(day, manifest.get('order_number'))
    alf, ranks, _ = load_shpo()
    index = {}
    for ipn, name in alf.items():
        index.setdefault(normalized(name), []).append(ipn)
    groups = copy.deepcopy(manifest['groups'])
    for group in groups:
        if group['kind'] not in ('dry', 'removal', 'enrollment') or len(group['people']) != group['expected_count']:
            raise ValueError(f'Неверный тип или число людей: {group["reporter"]}')
        if group['kind'] == 'dry' and (not isinstance(group['duration'], int) or group['duration'] <= 0):
            raise ValueError('Продолжительность сухпайка должна быть положительным целым числом')
        datetime.strptime(group['start'], '%Y-%m-%d')
        group['source_pages'] = [str(source / name) for name in group['source_pages']]
        if any(not Path(path).is_file() or Path(path).parent != source for path in group['source_pages']):
            raise ValueError('Каждая фотография должна существовать в выбранной папке Sources')
        registration = datetime.strptime(group['incoming_date'], '%Y-%m-%d').strftime('%d.%m.%Y')
        group['raport'] = group['raport'].translate(str.maketrans('«»“”„', '"""""'))
        group['basis'] = f'{group["raport"]} (вх. № {group["incoming_number"]} від {registration})'
        if group.get('reporter_name'):
            author = index.get(normalized(group['reporter_name']), [])
            if len(author) != 1 or ranks.get(author[0], '').lower() != group['reporter_rank']:
                raise ValueError(f'Автор рапорта не подтверждён полным ПІБ и званием: {group["reporter_name"]}')
            initials = ''.join(word[0] + '.' for word in alf[author[0]].split()[1:])
            if '\u00a0' + initials not in group['raport']:
                raise ValueError('Инициалы автора не совпадают с ШПО')
        seen = set()
        for person in group['people']:
            key = normalized(person['name'])
            if key in seen or len(person['name'].split()) != 3:
                raise ValueError(f'Повторное или неполное ПІБ в рапорте: {person["name"]}')
            seen.add(key)
            person['source_name'], person['source_rank'] = person['name'], person['rank']
            if group['military'] != 'А7383':
                person['match'] = f'Зовнішня частина {group["military"]}'
                continue
            # Близкое совпадение выбирается после проверки полного ПІБ и фиксируется явно.
            reviewed_name = person.get('shpo_name')
            matches = index.get(normalized(reviewed_name) if reviewed_name else key, [])
            if not matches and not reviewed_name:
                from food_history import similar
                candidates = []
                for candidate, candidate_ipns in index.items():
                    if len(candidate_ipns) == 1 and similar(candidate, {key}):
                        candidates.append((SequenceMatcher(None, key, candidate).ratio(), candidate_ipns[0]))
                candidates.sort(reverse=True)
                person['shpo_candidates'] = [dict(name=alf[ipn], ipn=ipn, score=round(score, 3)) for score, ipn in candidates[:3]]
                if candidates and candidates[0][0] >= .92 and (len(candidates) == 1 or candidates[0][0] - candidates[1][0] >= .04):
                    reviewed_name = alf[candidates[0][1]]
                    matches = [candidates[0][1]]
                    person['match_reason'] = 'єдиний істотно ближчий кандидат за кількома частинами ПІБ; автоматичне зіставлення позначено для перевірки'
            if reviewed_name and len(matches) != 1:
                raise ValueError(f'Проверенное близкое ПІБ не найдено однозначно: {reviewed_name}')
            if len(matches) == 1:
                ipn = matches[0]
                person['ipn'], person['name'] = ipn, alf[ipn]
                person['rank'] = ranks.get(ipn, person['rank']).lower()
                person['match'] = 'Повний ПІБ звірено з ШПО'
                if reviewed_name:
                    person['match'] = f'Близьке ПІБ зіставлено з ШПО; у рапорті: {person["source_name"]}; {person["match_reason"]}'
                if person['rank'] != person['source_rank']:
                    person['match'] += f'; звання в рапорті: {person["source_rank"]}'
            else:
                person['match'] = 'Не знайдено однозначного повного ПІБ у ШПО; дані з фото'
    if any(group.get('shpo_subdivision') for group in groups):
        book = load_workbook(ROOT / 'Tools/ШПО.xlsx', read_only=True, data_only=True)
        try:
            rows = book['ОС'].iter_rows(values_only=True)
            headers = next(rows)
            columns = {name: headers.index(name) for name in ('ІПН', 'Прізвище, ім’я, по батькові', 'Підрозділ')}
            subdivisions = {}
            for row in rows:
                key = (str(row[columns['ІПН']] or '').split('.')[0], normalized(str(row[columns['Прізвище, ім’я, по батькові']] or '')))
                subdivisions.setdefault(key, set()).add(normalized(str(row[columns['Підрозділ']] or '')))
            for group in groups:
                expected = normalized(group.get('shpo_subdivision', ''))
                for person in group['people']:
                    key = (person.get('ipn', ''), normalized(person['name']))
                    if expected and normalized(person['source_name']) == key[1] and subdivisions.get(key) == {expected}:
                        person['verified_subdivision'] = group['shpo_subdivision']
        finally:
            book.close()
    references = sorted((TASK / 'Work').glob('*/РУХ_last_format_reference.xlsx'))
    if not references:
        raise FileNotFoundError('Отсутствует сохранённый образец оформления РУХ_last')
    reference = references[-1]
    run = dict(source_folder=folder, order=order, groups=groups, reference=str(reference), results=str(results), work=str(work))
    if manifest.get('history_snapshot'):
        history = work / manifest['history_snapshot']
    else:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders') as key:
            history = Path(winreg.QueryValueEx(key, 'Desktop')[0]) / 'РУХ_last.xlsx'
    from food_history import audit_run, read_absences, absence_problems
    run = audit_run(run, history)
    absences = read_absences(history) if any(group['kind'] == 'dry' and group['military'] == 'А7383' for group in groups) else []
    run['history_audit']['absence_records'] = len(absences)
    run['problems'] = []
    for group in run['groups']:
        if group['kind'] != 'dry':
            continue
        accepted = []
        for person in group['people']:
            absence = absence_problems(group, person, absences)
            if group['military'] == 'А7383' and not absence:
                person['audit']['notes'] += ' Таблиця ТВ (Відсутні) перевірена: запитаний період вільний від відсутностей.'
            overlap = [message for message in person['audit']['conflicts'] if 'Перетин сухпайка' in message]
            if absence or overlap:
                reason = 'ПРОТИРІЧЧЯ. ' + ' '.join(absence + overlap)
                run['problems'].append(dict(group={key: value for key, value in group.items() if key != 'people'},
                                            person=person, reason=reason))
            elif group['military'] != 'А7383' and (not person['audit']['history_rows'] or any('не покритий відкритим продовольчим зарахуванням' in message for message in person['audit']['conflicts'])):
                reason = 'Не підтверджено продовольче забезпечення за історією РУХ. Сухпай не оформлено; потрібна перевірка зарахування. '
                run['problems'].append(dict(group={key: value for key, value in group.items() if key != 'people'},
                                            person=person, reason=reason + person['audit']['notes']))
            else:
                accepted.append(person)
        group['source_count'] = group['expected_count']
        group['people'] = accepted
        group['expected_count'] = len(accepted)
    return run


def next_workbook_path(folder):
    _, _, results, _ = run_paths(folder)
    pattern = re.compile(rf'v(\d+) Рапорти_продовольче_сухпрод_{re.escape(folder)}\.xlsx')
    versions = [int(match[1]) for file in results.glob('*.xlsx') if (match := pattern.fullmatch(file.name))]
    return results / f'v{max(versions, default=0) + 1} Рапорти_продовольче_сухпрод_{folder}.xlsx'