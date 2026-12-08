import collections
import json
import pathlib
import re
import openpyxl

root = pathlib.Path(__file__).resolve().parents[2]
inventory = []
for path in sorted((root / '问题需求及实例').glob('*.xlsx')):
    if path.name == '项目进度梳理.xlsx':
        continue
    book = openpyxl.load_workbook(path, data_only=False)
    info = {'file': path.name, 'sheets': []}
    for sheet in book:
        formulas = [(c.coordinate, c.value) for row in sheet for c in row if c.data_type == 'f']
        functions = collections.Counter(f.upper() for _, text in formulas for f in re.findall(r'([A-Za-z_][A-Za-z_0-9.]*)\s*\(', text))
        titles = [(c.coordinate, c.value) for row in sheet for c in row if isinstance(c.value, str) and c.data_type != 'f' and re.match(r'^\s*[一二三四五六七八九十0-9]+[、.．]', c.value)]
        elements = [(c.coordinate, c.value) for row in sheet for c in row if isinstance(c.value, str) and c.data_type != 'f' and any(k in c.value for k in ['元素', '相关系数', '截距', '校准曲线'])]
        item = {'sheet': sheet.title, 'size': [sheet.max_row, sheet.max_column], 'print_area': str(sheet.print_area), 'formula_count': len(formulas), 'functions': dict(functions), 'title_candidates': titles, 'element_curve_labels': elements}
        info['sheets'].append(item)
    inventory.append(info)
(pathlib.Path(__file__).parent / 'template_inventory.json').write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding='utf-8')
for item in inventory:
    print(json.dumps(item, ensure_ascii=False))

for filename, rows in [('傅立叶模板.xlsx', (3, 21)), ('紫外模板.xlsx', (40, 62))]:
    book = openpyxl.load_workbook(root / '问题需求及实例' / filename, data_only=False)
    sheet = book['原始记录']
    print('\nDETAIL', filename, sheet.title)
    for row in sheet.iter_rows(min_row=rows[0], max_row=rows[1]):
        values = [f'{c.coordinate}={c.value!s} [fmt:{c.number_format}]' for c in row if c.value is not None]
        if values:
            print(' | '.join(values))
