"""Добавляет первую колонку подразделения ШПО без сдвига существующих полей."""

import copy
import zipfile
from pathlib import Path

from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
TAG = '{' + NS['s'] + '}'


def normal(value):
    return ' '.join(str(value or '').upper().replace('’', "'").split())


def add_subdivision_column(path, shpo_path):
    # Подразделения принадлежат кадровому справочнику, сопоставление требует полного ПІБ.
    shpo = load_workbook(shpo_path, read_only=True, data_only=True)
    by_identity, by_name = {}, {}
    try:
        rows = shpo['ОС'].iter_rows(values_only=True)
        headers = next(rows)
        ipn_col, name_col, unit_col = [headers.index(name) for name in ('ІПН', 'Прізвище, ім’я, по батькові', 'Підрозділ')]
        for row in rows:
            name, unit = normal(row[name_col]), str(row[unit_col] or '').strip()
            if name and unit:
                ipn = str(row[ipn_col] or '').split('.')[0]
                by_identity.setdefault((ipn, name), set()).add(unit)
                by_name.setdefault(name, set()).add(unit)
    finally:
        shpo.close()

    book = load_workbook(path, read_only=False, data_only=False)
    try:
        with zipfile.ZipFile(path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        styles = ET.fromstring(parts['xl/styles.xml'])
        cell_styles = styles.find('s:cellXfs', NS)
        subdivision_styles = {}
        for index, sheet in enumerate(book, 1):
            if sheet.title not in ('Продовольче', 'Сухпрод'):
                continue
            headers = {cell.value: cell.column for cell in sheet[2] if cell.value}
            values = {}
            for row in range(3, sheet.max_row + 1):
                name = normal(sheet.cell(row, headers['ПІБ']).value)
                military = normal(sheet.cell(row, headers['Установа']).value).replace('A', 'А')
                if not name:
                    continue
                unit = ''
                if military == 'А7383':
                    ipn = str(sheet.cell(row, headers['ІПН']).value or '').split('.')[0]
                    candidates = by_identity.get((ipn, name), set()) if ipn else by_name.get(name, set())
                    if len(candidates) == 1:
                        unit = next(iter(candidates))
                values[row] = unit

            # Используется свободная колонка A, существующие формулы и адреса сохраняются.
            name = f'xl/worksheets/sheet{index}.xml'
            tree = ET.fromstring(parts[name])
            for row in tree.find('s:sheetData', NS):
                number = int(row.get('r'))
                if number != 2 and number not in values:
                    continue
                for old in list(row):
                    if old.get('r') == f'A{number}':
                        row.remove(old)
                prototype = next(cell for cell in row if cell.get('r') == f'B{number}')
                style_key = (prototype.get('s', '0'), number == 2)
                if style_key not in subdivision_styles:
                    style = copy.deepcopy(cell_styles[int(style_key[0])])
                    alignment = style.find('s:alignment', NS)
                    if alignment is None:
                        alignment = ET.SubElement(style, TAG + 'alignment')
                    alignment.set('wrapText', '1')
                    if number != 2:
                        alignment.set('horizontal', 'left')
                    style.set('applyAlignment', '1')
                    subdivision_styles[style_key] = str(len(cell_styles))
                    cell_styles.append(style)
                cell = ET.Element(TAG + 'c', r=f'A{number}', s=subdivision_styles[style_key])
                value = 'Підрозділ' if number == 2 else values[number]
                if value:
                    cell.set('t', 'inlineStr')
                    ET.SubElement(ET.SubElement(cell, TAG + 'is'), TAG + 't').text = value
                row.insert(0, cell)
            cols = tree.find('s:cols', NS)
            for col in cols:
                if col.get('min') == '1':
                    if int(col.get('max')) > 1:
                        remaining = copy.deepcopy(col)
                        remaining.set('min', '2')
                        cols.insert(list(cols).index(col) + 1, remaining)
                    col.set('max', '1')
                    col.set('width', '43')
                    col.set('customWidth', '1')
                    break
            parts[name] = ET.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)
            table = next(iter(sheet.tables.values()))
            left, top, _, _ = range_boundaries(table.ref)
            assert left in (1, 2) and top == 2
            for table_path in list(parts):
                if not table_path.startswith('xl/tables/') or not table_path.endswith('.xml'):
                    continue
                node = ET.fromstring(parts[table_path])
                if node.get('name') != table.name:
                    continue
                table_range = 'A2:' + table.ref.split(':')[1]
                node.set('ref', table_range)
                node.find('s:autoFilter', NS).set('ref', table_range)
                columns = node.find('s:tableColumns', NS)
                if left == 2:
                    columns.insert(0, ET.Element(TAG + 'tableColumn', id='1', name='Підрозділ'))
                for number, column in enumerate(columns, 1):
                    column.set('id', str(number))
                columns.set('count', str(len(columns)))
                parts[table_path] = ET.tostring(node, xml_declaration=True, encoding='UTF-8', standalone=True)
        cell_styles.set('count', str(len(cell_styles)))
        parts['xl/styles.xml'] = ET.tostring(styles, xml_declaration=True, encoding='UTF-8', standalone=True)
    finally:
        book.close()
    temporary = Path(path).with_suffix('.subdivision.tmp')
    with zipfile.ZipFile(temporary, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    temporary.replace(path)


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook')
    parser.add_argument('--shpo', default=str(Path(__file__).resolve().parent / 'ШПО.xlsx'))
    args = parser.parse_args()
    add_subdivision_column(args.workbook, args.shpo)