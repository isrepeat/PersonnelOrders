"""Сверяет таблицу и выписки Food с выбранной папкой Sources и шаблонами."""

import argparse
import re
import sys
import zipfile
from datetime import date, timedelta
from pathlib import Path

from docx import Document
from lxml import etree as ET
from openpyxl import load_workbook
from pypdf import PdfReader

from food_person_genitive import person_accusative
from food_docx_language import ukrainian_part, ukrainian_tree
from food_run import ROOT, load_run
from food_versions import apply_versions
from food_audit_format import COLORS, note_level

NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


def verify(folder, workbook):
    run = apply_versions(load_run(folder), workbook)
    book = load_workbook(workbook)
    cached = load_workbook(workbook, data_only=True)
    reference = load_workbook(run['reference'])
    assert book.sheetnames == ['Продовольче', 'Сухпрод'] + (['Проблеми'] if run['problems'] else [])
    if run['problems']:
        sheet = book['Проблеми']
        assert sheet.tables['FoodProblems'].ref == f"B2:J{len(run['problems']) + 2}"
        for row, item in enumerate(run['problems'], 3):
            assert sheet.cell(row, 3).value == item['person']['name']
            assert sheet.cell(row, 10).value == item['reason']
            assert sheet.cell(row, 7).value == item['person']['added_version']
            assert sheet.cell(row, 5).value.date().isoformat() == item['group']['start']
            assert sheet.cell(row, 6).value == item['group']['duration']
    for name, kind, table_name, last_col in [('Продовольче', 'removal', 'FoodReports', 'Q'), ('Сухпрод', 'dry', 'DryRations', 'Q')]:
        sheet = book[name]
        expected = [(group, person) for group in run['groups'] if (group['kind'] == 'dry' if kind == 'dry' else group['kind'] != 'dry') for person in group['people']]
        first_col = 'A' if sheet.cell(2, 1).value == 'Підрозділ' else 'B'
        assert sheet.tables[table_name].ref == f'{first_col}2:{last_col}{max(3, len(expected) + 2)}'
        assert sheet.freeze_panes is None and sheet.sheet_view.showGridLines is False
        assert sheet.column_dimensions['A'].style
        for row, (group, person) in enumerate(expected, 3):
            assert [sheet.cell(row, c).value for c in (2, 3, 4)] == [person['rank'], person['name'], group['military']]
            if kind == 'dry':
                assert sheet.cell(2, 5).value == 'Група' and sheet.cell(row, 5).value is None
                assert sheet.cell(row, 6).value.date().isoformat() == group['start']
                assert sheet.cell(row, 7).value == group['duration']
                assert 'Початок' in sheet.cell(row, 8).value and 'Тривалість' in sheet.cell(row, 8).value
                assert cached[name].cell(row, 8).value.date() == date.fromisoformat(group['start']) + timedelta(days=group['duration'])
                basis_col, order_col, info_col, source_col, ipn_col = 9, 10, 11, 13, 16
            else:
                if group['kind'] == 'enrollment':
                    assert sheet.cell(row, 5).value is None and all(sheet.cell(row, c).value is None for c in (8, 9))
                    assert sheet.cell(row, 6).value.date().isoformat() == group['start']
                    order_col = 7
                else:
                    assert all(sheet.cell(row, c).value is None for c in (5, 6, 7))
                    assert sheet.cell(row, 8).value.date().isoformat() == group['start']
                    order_col = 9
                basis_col, info_col, source_col, ipn_col = 10, 11, 13, 16
                assert sheet.cell(2, 5).value == 'Група' and sheet.cell(row, 5).value is None
            assert sheet.cell(row, basis_col).value == group['basis']
            assert sheet.cell(row, order_col).value == run['order']['number']
            assert sheet.cell(row, info_col).value is None
            assert sheet.cell(row, source_col).value == '; '.join(group['source_pages'])
            assert sheet.cell(row, source_col - 1).value == person['added_version']
            assert sheet.cell(row, ipn_col).value in (person.get('ipn'), '')
            note_col = ipn_col + 1
            assert sheet.cell(2, note_col).value == 'Зауваження'
            expected_notes = ('ПРОТИРІЧЧЯ. ' if person['audit']['conflicts'] else '') + person['audit']['notes']
            assert sheet.cell(row, note_col).value == expected_notes
            level = note_level(expected_notes)
            color = COLORS.get(level, '262626' if row % 2 else '383838')
            assert sheet.cell(row, 3).fill.fgColor.rgb[-6:] == color
            assert sheet.cell(row, note_col).alignment.wrap_text
        for row in sheet:
            assert all(not (isinstance(cell.value, str) and cell.value.startswith(('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!'))) for cell in row)
    for col, original in zip('ABCDFGHIJK', 'ABCDEFGHIJ'):
        if col == 'A' and book['Сухпрод'].cell(2, 1).value == 'Підрозділ':
            continue
        assert book['Сухпрод'].column_dimensions[col].width == reference['Сухпрод'].column_dimensions[original].width
    rules = [rule for group in book['Сухпрод'].conditional_formatting._cf_rules.values() for rule in group]
    if any(group['kind'] == 'dry' for group in run['groups']):
        assert any(rule.type == 'duplicateValues' for rule in rules)
    assert next(column for column in book['Сухпрод'].tables['DryRations'].tableColumns if column.name == 'Припинення').calculatedColumnFormula is not None
    for group in run['groups']:
        if not group['people']:
            continue
        operation = {'dry': 'сухпай', 'removal': 'снять с продовольствия', 'enrollment': 'зачислить на продовольствие'}[group['kind']]
        belonging = '[НАШИ]' if group['military'] == 'А7383' else '[ЧУЖИЕ]'
        template = next(path for path in (ROOT / 'Documents/Templates/Extracts [food]').glob('*.docx') if operation in path.name and belonging in path.name)
        outputs = [path for path in (Path(run['results']) / 'Extracts').glob('*.docx') if f'- {group["reporter"]})' in path.name and operation in path.name]
        corrected = [path for path in (Path(run['results']) / 'Extracts/Исправленные основания').glob('*.docx') if f'- {group["reporter"]})' in path.name and operation in path.name]
        if corrected:
            outputs = corrected
        if len(outputs) > 1:
            outputs = [path for path in outputs if f'(вх. {group["incoming_number"].replace("/", "-")})' in path.stem]
        assert len(outputs) == 1
        output = outputs[0]
        assert output.name.startswith(f'{run["order"]["date"]} {run["order"]["number"]} ')
        with zipfile.ZipFile(template) as original, zipfile.ZipFile(output) as final:
            assert original.namelist() == final.namelist()
            for part in original.namelist():
                if part != 'word/document.xml':
                    assert ukrainian_part(part, original.read(part)) == final.read(part), f'Изменена часть шаблона: {part}'
            source_tree, tree = ET.fromstring(original.read('word/document.xml')), ET.fromstring(final.read('word/document.xml'))
            assert ET.tostring(source_tree.find('.//w:sectPr', NS)) == ET.tostring(tree.find('.//w:sectPr', NS))
            text = '\n'.join(''.join(p.xpath('.//w:t/text()', namespaces=NS)) for p in tree.findall('.//w:p', NS))
            assert not re.search(r'\{[^{}]+\}', text)
            assert text.count('Видати продовольчий атестат.') == int(bool(group.get('food_card')))
            assert not tree.findall('.//w:noProof', NS)
            for word_run in tree.findall('.//w:r', NS):
                assert word_run.find('w:rPr/w:lang', NS).get('{'+NS['w']+'}val') == 'uk-UA'
            if group['kind'] == 'enrollment':
                assert 'зарахувати на продовольче забезпечення' in text
                assert 'зняти з продовольчого забезпечення' not in text
            list_lines = set()
            for number, person in enumerate(group['people'], 1):
                rank, name = person_accusative(person)
                punctuation = '.' if number == len(group['people']) else ';'
                line = f'{rank} {name}{punctuation}'
                list_lines.add(line)
                assert line in text
                assert f'{number}. {line}' not in text
                paragraph = next(p for p in tree.findall('.//w:p', NS) if ''.join(p.xpath('.//w:t/text()', namespaces=NS)) == line)
                assert paragraph.find('w:pPr/w:numPr', NS) is None
            for person in group.get('excluded_people', []):
                # Однофамилец из действующего списка не является исключённым человеком.
                _, excluded_name = person_accusative(person)
                assert excluded_name not in text
            assert re.sub(r'^лист\b', 'рапорт', group['raport']) in text and group['incoming_number'] in text
            assert run['order']['name'] in text and run['order']['rank'] in text
            if group.get('meal'):
                assert group['meal'] not in text
            # Исходные свойства абзацев и фрагментов остаются на месте; добавлен только список.
            source_doc, doc = Document(template), Document(output)
            if not group.get('food_card'):
                for paragraph in list(source_doc.paragraphs):
                    if '{FoodCard}' in paragraph.text:
                        paragraph._p.getparent().remove(paragraph._p)
            ukrainian_tree(source_doc._element)
            source_props = [ET.tostring(p._p.pPr) if p._p.pPr is not None else b'' for p in source_doc.paragraphs]
            final_paragraphs = [p for p in doc.paragraphs if p.text not in list_lines]
            basis_index = next(i for i, p in enumerate(final_paragraphs) if p.text.startswith('Підстава:'))
            del final_paragraphs[basis_index - 1]
            assert len(final_paragraphs) == len(source_props)
            assert [ET.tostring(p._p.pPr) if p._p.pPr is not None else b'' for p in final_paragraphs] == source_props
        print(f'Выписка проверена: {output.name}')
    dry = [(group, person) for group in run['groups'] if group['kind'] == 'dry' for person in group['people']]
    missing = [person['name'] for _, person in dry if 'Не знайдено' in person['match']]
    changed_ranks = [person['name'] for _, person in dry if person['rank'] != person['source_rank']]
    print(f'{folder}: приказ №{run["order"]["number"]}; сухпай {len(dry)}; снятие {sum(len(g["people"]) for g in run["groups"] if g["kind"] == "removal")}; комплектов {sum(g["duration"] for g, _ in dry)}')
    print(f'Без совпадения ШПО: {len(missing)}; расхождения званий: {len(changed_ranks)}')
    print(f'Зачисление на продовольствие: {sum(len(g["people"]) for g in run["groups"] if g["kind"] == "enrollment")}')
    for pdf in Path(run['work']).glob('final-*.pdf'):
        print(f'Word-рендер: {pdf.name}, страниц {len(PdfReader(pdf).pages)}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--date', required=True)
    parser.add_argument('--workbook', required=True)
    args = parser.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    verify(args.date, args.workbook)