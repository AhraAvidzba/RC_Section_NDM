"""ДЛЯ ТЕСТОВ: проверяет переименование типа, справку, рисунок и сохранность остальных данных книги."""
from __future__ import annotations
import argparse
import hashlib
import json
import posixpath
import re
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
ROOT = Path(__file__).resolve().parents[2]


def test_read_package(path):
    """ДЛЯ ТЕСТОВ: раскрывает текстовые значения, сохраняя исходные формулы и стили каждой ячейки."""
    with ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = E.fromstring(parts['xl/workbook.xml'])
    relations = E.fromstring(parts['xl/_rels/workbook.xml.rels'])
    targets = {x.get('Id'): posixpath.normpath(posixpath.join('xl', x.get('Target'))).lstrip('/') for x in relations}
    strings = [''.join(x.itertext()) for x in E.fromstring(parts['xl/sharedStrings.xml'])]
    sheets, cells = {}, {}
    for sheet in book.find('s:sheets', NS):
        name = sheet.get('name')
        tree = E.fromstring(parts[targets[sheet.get('{'+NS['r']+'}id')]])
        sheets[name] = tree
        values = {}
        for cell in tree.findall('.//s:sheetData/s:row/s:c', NS):
            value = cell.find('s:v', NS)
            text = value.text if value is not None else ''
            if cell.get('t') == 's':
                text = strings[int(text)]
            elif cell.get('t') == 'inlineStr':
                text = ''.join(cell.find('s:is', NS).itertext())
            formula = cell.find('s:f', NS)
            values[cell.get('r')] = {'Type': cell.get('t'), 'Value': text,
                                    'Formula': None if formula is None else formula.text,
                                    'Style': cell.get('s')}
        cells[name] = values
    return parts, book, sheets, cells


def test_main():
    """ДЛЯ ТЕСТОВ: сверяет актуальный контракт и при наличии baseline ограничивает область изменений."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('report', type=Path)
    parser.add_argument('--baseline', type=Path)
    args = parser.parse_args()
    parts, book, sheets, cells = test_read_package(args.workbook)
    checks = {}
    names = {x.get('name'): x.text for x in book.find('s:definedNames', NS)}
    checks['CanonicalRange'] = names.get('rngHollowCircleGeometry') == 'Сечения!$A$3:$K$23'
    checks['NoCircleRangeAlias'] = 'rngCircleGeometry' not in names
    checks['SectionCaption'] = cells['Сечения']['A2']['Value'] == 'Пустотелое круглое сечение HollowCircle (Подробнее)'
    checks['RoutingType'] = cells['Расчет']['BS7']['Value'] == 'HollowCircle'
    checks['RoutingRange'] = cells['Расчет']['BT7']['Value'] == 'rngHollowCircleGeometry'
    lists = [f.text for tree in sheets.values() for f in tree.findall('.//s:dataValidation/s:formula1', NS)
             if f.text and 'PointedSection' in f.text and 'Rectangles' in f.text]
    checks['TypeLists'] = len(lists) >= 2 and all('HollowCircle' in x and not re.search(r'\bCircle\b', x) for x in lists)
    help_values = [x['Value'] for x in cells['Справка'].values()]
    checks['HelpCaption'] = 'Пустотелое круглое сечение' in help_values
    checks['HelpType'] = any('Geometry.Type = HollowCircle.' in x for x in help_values)
    checks['GuideClass'] = any('CSectionRecipeHollowCircle' in x for x in help_values)
    checks['NoOldHelpType'] = not any('Geometry.Type = Circle' in x or 'CSectionRecipeCircle' in x for x in help_values)
    checks['NoOldRangeReferences'] = not any(b'rngCircleGeometry' in raw for name, raw in parts.items() if name.endswith(('.xml', '.rels', '.vml')))
    checks['ShortDashes'] = all(cells['Сечения'][x]['Value'] == '-' for x in ['E16', 'F16', 'G16', 'H16'])
    expected_png = (ROOT/'tools/build_workbook/SectionIllustrations/HollowCircle.png').read_bytes()
    image_matches = []
    for name, raw in parts.items():
        if not re.fullmatch(r'xl/drawings/drawing\d+\.xml', name):
            continue
        tree = E.fromstring(raw)
        checks['NoOldPictureName.'+name] = not tree.xpath('//*[local-name()="cNvPr" and @name="Circle"]')
        for pic in tree.findall('.//xdr:pic', NS):
            if pic.find('xdr:nvPicPr/xdr:cNvPr', NS).get('name') != 'HollowCircle':
                continue
            relation = pic.find('xdr:blipFill/a:blip', NS).get('{'+NS['r']+'}embed')
            rels = E.fromstring(parts[posixpath.dirname(name)+'/_rels/'+posixpath.basename(name)+'.rels'])
            target = next(x.get('Target') for x in rels if x.get('Id') == relation)
            media = posixpath.normpath(posixpath.join(posixpath.dirname(name), target))
            image_matches.append(parts[media] == expected_png)
    checks['ExactNewImage'] = image_matches == [True]
    differences = []
    if args.baseline:
        old_parts, old_book, old_sheets, old_cells = test_read_package(args.baseline)
        checks['SamePackageMembers'] = set(old_parts) == set(parts)
        checks['StylesUnchanged'] = old_parts['xl/styles.xml'] == parts['xl/styles.xml']
        checks['SameCellAddresses'] = all(set(old_cells[name]) == set(values) for name, values in cells.items())
        for name, values in cells.items():
            for address, actual in values.items():
                before = old_cells[name].get(address)
                if before != actual:
                    differences.append({'Sheet': name, 'Cell': address, 'Before': before, 'After': actual})
        checks['OnlyNamingTextOrFormulaChanges'] = all(
            d['Before']['Style'] == d['After']['Style'] and
            any(x in (d['Before']['Value'] or '') + (d['Before']['Formula'] or '')
                for x in ['Circle', 'Круглое сечение']) for d in differences)
        checks['LoadsAndResultsPreserved'] = not any(d['Sheet'] == 'Results' for d in differences)
        checks['SameSheetGeometry'] = all(
            [dict(x.attrib) for x in old_sheets[name].findall('s:cols/s:col', NS)] ==
            [dict(x.attrib) for x in tree.findall('s:cols/s:col', NS)] and
            [dict(x.attrib) for x in old_sheets[name].findall('s:sheetData/s:row', NS)] ==
            [dict(x.attrib) for x in tree.findall('s:sheetData/s:row', NS)] for name, tree in sheets.items())
    result = {'Status': 'PASS' if all(checks.values()) else 'FAIL',
              'WorkbookSHA256': hashlib.sha256(args.workbook.read_bytes()).hexdigest().upper(),
              'Checks': checks, 'CellChanges': differences}
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({'Status': result['Status'], 'Checks': len(checks), 'Failed': [k for k, v in checks.items() if not v],
                      'ChangedCells': len(differences)}, ensure_ascii=False))
    if result['Status'] != 'PASS':
        raise SystemExit(1)


if __name__ == '__main__':
    test_main()
