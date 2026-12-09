#!/usr/bin/env python3
"""Small OOXML edits: office_edit.py INPUT OUTPUT PLAN.json. Always saves a new file."""
import argparse
from copy import deepcopy
import json
import math
import posixpath
import re
import sys
import time
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E

NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def q(prefix, name):
    return '{' + NS[prefix] + '}' + name


class Package:
    def __init__(self, source):
        with ZipFile(source) as archive:
            self.info = archive.infolist()
            self.data = {i.filename: archive.read(i) for i in self.info}
        self.roots = {}
        self.removed = set()
        self.added = {}

    def xml(self, name):
        if name not in self.roots:
            self.roots[name] = E.fromstring(self.data[name])
        return self.roots[name]

    def targets(self, part):
        rels = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
        return {r.get('Id'): posixpath.normpath(posixpath.join(posixpath.dirname(part), r.get('Target'))).lstrip('/')
                for r in self.xml(rels) if r.get('TargetMode') != 'External'}

    def save(self, target):
        changes = {}
        for name, root in self.roots.items():
            # Loaded XML is not rewritten unless its tree actually changed.
            before = E.fromstring(self.data[name])
            if E.tostring(root) != E.tostring(before):
                changes[name] = E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
        Path(target).parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(target, 'x') as archive:
            for info in self.info:
                if info.filename not in self.removed:
                    archive.writestr(info, changes.get(info.filename, self.data[info.filename]))
            for name, data in self.added.items(): archive.writestr(name, data)
        return sorted(set(changes) | self.removed | set(self.added))


def text_segments(paragraph, prefix):
    """Don't join across tabs, line breaks, fields, or nested text-box paragraphs."""
    segment = []
    for node in paragraph.iter():
        parent_p = next((a for a in node.iterancestors() if a.tag == q(prefix, 'p')), None)
        if parent_p is not paragraph:
            continue
        if node.tag == q(prefix, 't'):
            if prefix == 'a' and any(a.tag == q('a', 'fld') for a in node.iterancestors()):
                if segment: yield segment; segment = []
            else:
                segment.append(node)
        elif E.QName(node).localname in ('tab', 'br', 'cr', 'fldChar', 'instrText'):
            if segment: yield segment; segment = []
    if segment:
        yield segment


def replace_in_nodes(nodes, find, replacement):
    offsets, full = [], ''
    for node in nodes:
        start = len(full); full += node.text or ''; offsets.append((node, start, len(full)))
    matches = list(re.finditer(re.escape(find), full))
    for match in reversed(matches):
        selected = [(node, start, end) for node, start, end in offsets if end > match.start() and start < match.end()]
        for index, (node, start, end) in enumerate(selected):
            text = node.text or ''
            left = max(0, match.start() - start); right = min(end - start, match.end() - start)
            node.text = text[:left] + (replacement if index == 0 else '') + text[right:]
            if node.text[:1].isspace() or node.text[-1:].isspace(): node.set(XML_SPACE, 'preserve')
    return len(matches)


def replace_text(package, extension, operation):
    find, replacement = operation['find'], operation['replace']
    if not isinstance(find, str) or not find or not isinstance(replacement, str):
        raise ValueError('find 必须是非空文字，replace 必须是文字。')
    if any(c in find + replacement for c in '\n\r\t'):
        raise ValueError('此操作替换单段普通文字；新增段落、换行或制表符请用对应文档编辑工具。')
    if extension == '.docx':
        part, prefix = operation.get('part', 'word/document.xml'), 'w'
        root = package.xml(part)
    elif extension == '.pptx':
        part = slide_part(package, operation['slide'])
        root, prefix = package.xml(part), 'a'
        if 'shape_id' in operation:
            matches = root.xpath('.//p:cNvPr[@id=$id]', namespaces=NS, id=str(operation['shape_id']))
            if not matches: raise ValueError('指定页面没有这个 shape_id。')
            root = matches[0].getparent().getparent()
    else:
        raise ValueError('replace_text 只接受 DOCX／PPTX。')
    count = sum(replace_in_nodes(nodes, find, replacement)
                for p in root.iter(q(prefix, 'p')) for nodes in text_segments(p, prefix))
    if not count: raise ValueError('指定范围没有找到待替换文字：' + find)
    return {'op': 'replace_text', 'part': part, 'replacements': count}


def slide_part(package, number):
    slides = package.xml('ppt/presentation.xml').findall('p:sldIdLst/p:sldId', NS)
    if not isinstance(number, int) or not 1 <= number <= len(slides): raise ValueError('slide 超出实际页数。')
    return package.targets('ppt/presentation.xml')[slides[number - 1].get(q('r', 'id'))]


def write_table_cells(package, operation):
    part = operation.get('part', 'word/document.xml')
    tables = package.xml(part).findall('.//w:tbl', NS)
    number = operation['table']
    if not isinstance(number, int) or not 1 <= number <= len(tables): raise ValueError('table 超出实际表格数。')
    rows = tables[number - 1].findall('w:tr', NS)
    for item in operation['cells']:
        row, col, text = item['row'], item['col'], item['text']
        if not isinstance(row, int) or not 1 <= row <= len(rows) or not isinstance(col, int) or col < 1:
            raise ValueError('row／col 使用从 1 开始的表格网格坐标。')
        if not isinstance(text, str): raise ValueError('text 必须是文字，可用换行分段。')
        before = rows[row - 1].find('w:trPr/w:gridBefore', NS)
        start, cell = 1 + (int(before.get(q('w', 'val'))) if before is not None else 0), None
        for candidate in rows[row - 1].findall('w:tc', NS):
            span = candidate.find('w:tcPr/w:gridSpan', NS)
            width = int(span.get(q('w', 'val'))) if span is not None else 1
            if start <= col < start + width:
                merge = candidate.find('w:tcPr/w:vMerge', NS)
                if col != start or (merge is not None and merge.get(q('w', 'val')) != 'restart'):
                    raise ValueError('合并单元格请写左上角网格坐标。')
                cell = candidate; break
            start += width
        if cell is None: raise ValueError('col 超出此行单元格范围。')
        if cell.xpath('.//w:tbl | .//w:drawing | .//w:pict | .//w:fldChar | .//w:fldSimple | .//w:sdt', namespaces=NS):
            raise ValueError('此单元格含图文、域、内容控件或嵌套表格，请用文档编辑工具。')
        # Keep cell geometry/borders and the initial paragraph/run formatting.
        paragraph = cell.find('w:p', NS)
        ppr = paragraph.find('w:pPr', NS) if paragraph is not None else None
        rpr = cell.find('.//w:rPr', NS)
        for child in list(cell):
            if child.tag != q('w', 'tcPr'): cell.remove(child)
        for line in text.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
            new_p = E.SubElement(cell, q('w', 'p'))
            if ppr is not None: new_p.append(deepcopy(ppr))
            run = E.SubElement(new_p, q('w', 'r'))
            if rpr is not None: run.append(deepcopy(rpr))
            for i, chunk in enumerate(line.split('\t')):
                if i: E.SubElement(run, q('w', 'tab'))
                node = E.SubElement(run, q('w', 't')); node.text = chunk; node.set(XML_SPACE, 'preserve')
    return {'op': 'write_table_cells', 'part': part, 'table': number, 'cells': len(operation['cells'])}


def replace_image(package, operation):
    from PIL import Image
    image_path = Path(operation['image_path'])
    with Image.open(image_path) as image:
        formats = {'PNG': ('png', 'image/png'), 'JPEG': ('jpg', 'image/jpeg')}
        if image.format not in formats: raise ValueError('替换图片使用 PNG 或 JPEG。')
        extension, mime = formats[image.format]
    part = slide_part(package, operation['slide'])
    pictures = package.xml(part).xpath('.//p:pic[p:nvPicPr/p:cNvPr[@id=$id]]', namespaces=NS, id=str(operation['shape_id']))
    if not pictures: raise ValueError('指定 shape_id 不是此页的图片形状。')
    blip = pictures[0].find('p:blipFill/a:blip', NS)
    rels_part = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    rels = package.xml(rels_part)
    # A new relationship/media part isolates this picture from other shared uses.
    index = 1
    while f'ppt/media/office-edit-{index}.{extension}' in package.data or f'ppt/media/office-edit-{index}.{extension}' in package.added: index += 1
    media = f'ppt/media/office-edit-{index}.{extension}'
    ids = {r.get('Id') for r in rels}
    index = 1
    while f'rIdOfficeEdit{index}' in ids: index += 1
    rid = f'rIdOfficeEdit{index}'
    E.SubElement(rels, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',
                 Id=rid, Type=NS['r'] + '/image', Target=posixpath.relpath(media, posixpath.dirname(part)))
    blip.set(q('r', 'embed'), rid); blip.attrib.pop(q('r', 'link'), None)
    for ext in blip.findall('a:extLst/a:ext', NS):
        if any(E.QName(child).localname == 'svgBlip' for child in ext): ext.getparent().remove(ext)
    E.SubElement(package.xml('[Content_Types].xml'), '{http://schemas.openxmlformats.org/package/2006/content-types}Override',
                 PartName='/' + media, ContentType=mime)
    package.added[media] = image_path.read_bytes()
    return {'op': 'replace_image', 'part': part, 'shape_id': operation['shape_id'], 'media': media}


def insert_paragraph(package, operation):
    part = operation.get('part', 'word/document.xml')
    paragraphs = package.xml(part).findall('.//w:p', NS)
    matches = [
        p for p in paragraphs if ''.join(t.text or '' for t in p.iter(q('w', 't'))) == operation['after']]
    if len(matches) != 1: raise ValueError('after 必须精确匹配唯一段落。')
    text = operation['text']
    if not isinstance(text, str) or any(c in text for c in '\n\r\t'):
        raise ValueError('text 使用单段文字；多段内容使用多条插入操作。')
    anchor = matches[0]
    paragraph = E.Element(q('w', 'p'))
    ppr = anchor.find('w:pPr', NS)
    if ppr is not None:
        paragraph.append(deepcopy(ppr))
        section = paragraph.find('w:pPr/w:sectPr', NS)
        if section is not None: section.getparent().remove(section)
    run = E.SubElement(paragraph, q('w', 'r'))
    rpr = anchor.find('.//w:rPr', NS)
    if rpr is not None: run.append(deepcopy(rpr))
    node = E.SubElement(run, q('w', 't')); node.text = text; node.set(XML_SPACE, 'preserve')
    anchor.addnext(paragraph)
    return {'op': 'insert_paragraph', 'part': part, 'paragraphs': 1}


def cell_position(reference):
    match = re.fullmatch(r'([A-Z]{1,3})([1-9][0-9]*)', reference.upper())
    if not match: raise ValueError('需要 A1 格式单元格坐标：' + reference)
    col = 0
    for char in match[1]: col = col * 26 + ord(char) - 64
    row = int(match[2])
    if col > 16384 or row > 1048576: raise ValueError('超出 XLSX 工作表范围。')
    return row, col


def in_range(cell, reference):
    ends = reference.replace('$', '').split(':')
    lo, hi, point = cell_position(ends[0]), cell_position(ends[-1]), cell_position(cell)
    return lo[0] <= point[0] <= hi[0] and lo[1] <= point[1] <= hi[1]


def write_cells(package, operation):
    book = package.xml('xl/workbook.xml')
    sheets = book.findall('s:sheets/s:sheet', NS)
    sheet = next((s for s in sheets if s.get('name') == operation['sheet']), None)
    if sheet is None: raise ValueError('没有此工作表：' + operation['sheet'])
    part = package.targets('xl/workbook.xml')[sheet.get(q('r', 'id'))]
    root = package.xml(part)
    values = {key.upper(): value for key, value in operation['cells'].items()}
    for key in values: cell_position(key)
    cells = {c.get('r'): c for c in root.findall('s:sheetData/s:row/s:c', NS)}
    for merge in root.findall('s:mergeCells/s:mergeCell', NS):
        for key in values:
            if in_range(key, merge.get('ref')) and key != merge.get('ref').split(':')[0]:
                raise ValueError('合并区域只能写左上角单元格：' + merge.get('ref'))
    for formula in root.findall('.//s:f', NS):
        if formula.get('t') in ('array', 'dataTable') and any(in_range(key, formula.get('ref', formula.getparent().get('r'))) for key in values):
            raise ValueError('目标属于数组公式／数据表，请通过 WPS 编辑完整区域。')
    # Changing an anchor of a shared formula must not break its other cells.
    shared = {c.find('s:f', NS).get('si') for key, c in cells.items()
              if key in values and c.find('s:f', NS) is not None and c.find('s:f', NS).get('t') == 'shared'}
    if shared:
        from openpyxl.formula.translate import Translator
        bases = {f.get('si'): (f.getparent().get('r'), f.text) for f in root.findall('.//s:f', NS) if f.get('t') == 'shared' and f.text}
        for formula in root.findall('.//s:f', NS):
            if formula.get('t') == 'shared' and formula.get('si') in shared:
                anchor, text = bases[formula.get('si')]
                formula.text = Translator('=' + text, origin=anchor).translate_formula(formula.getparent().get('r'))[1:]
                formula.attrib.clear()
    sheet_data = root.find('s:sheetData', NS)
    rows = {int(row.get('r')): row for row in sheet_data}
    for key, value in values.items():
        row_num, col_num = cell_position(key)
        if row_num not in rows:
            row = E.Element(q('s', 'row'), r=str(row_num))
            index = next((i for i, x in enumerate(sheet_data) if int(x.get('r')) > row_num), len(sheet_data))
            sheet_data.insert(index, row); rows[row_num] = row
        row = rows[row_num]
        if key not in cells:
            cell = E.Element(q('s', 'c'), r=key)
            index = next((i for i, x in enumerate(row) if cell_position(x.get('r'))[1] > col_num), len(row))
            row.insert(index, cell); cells[key] = cell
        cell = cells[key]
        for child in list(cell):
            if child.tag in (q('s', 'f'), q('s', 'v'), q('s', 'is')): cell.remove(child)
        cell.attrib.pop('t', None)
        if value is None: continue
        if isinstance(value, dict):
            formula = value['formula']
            if not isinstance(formula, str) or not formula.lstrip('='): raise ValueError('formula 不能为空。')
            E.SubElement(cell, q('s', 'f')).text = formula[1:] if formula.startswith('=') else formula
        elif isinstance(value, bool):
            cell.set('t', 'b'); E.SubElement(cell, q('s', 'v')).text = '1' if value else '0'
        elif isinstance(value, (int, float)):
            if not math.isfinite(value): raise ValueError('数值必须有限。')
            E.SubElement(cell, q('s', 'v')).text = str(value)
        elif isinstance(value, str):
            cell.set('t', 'inlineStr'); text = E.SubElement(E.SubElement(cell, q('s', 'is')), q('s', 't'))
            text.text = value; text.set(XML_SPACE, 'preserve')
        else: raise ValueError('单元格仅接受文字、数字、布尔、null 或 formula。')
    dimension = root.find('s:dimension', NS)
    if dimension is not None and values:
        points = [cell_position(c) for c in cells]
        def letters(number):
            result = ''
            while number: number, rem = divmod(number - 1, 26); result = chr(65 + rem) + result
            return result
        dimension.set('ref', f'{letters(min(c for r,c in points))}{min(r for r,c in points)}:{letters(max(c for r,c in points))}{max(r for r,c in points)}')
    return {'op': 'write_cells', 'part': part, 'cells': len(values)}


def invalidate_calculation(package):
    book = package.xml('xl/workbook.xml')
    calc = book.find('s:calcPr', NS)
    if calc is None:
        calc = E.Element(q('s', 'calcPr'))
        before = {'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'}
        index = next((i for i, x in enumerate(book) if E.QName(x).localname in before), len(book))
        book.insert(index, calc)
    calc.set('calcMode', 'auto'); calc.set('fullCalcOnLoad', '1'); calc.set('forceFullCalc', '1')
    for name in package.data:
        if re.fullmatch(r'xl/worksheets/[^/]+\.xml', name):
            for cell in package.xml(name).findall('.//s:c[s:f]', NS):
                for cache in cell.findall('s:v', NS): cell.remove(cache)
    rels = package.xml('xl/_rels/workbook.xml.rels')
    for rel in list(rels):
        if rel.get('Type', '').endswith('/calcChain'):
            target = posixpath.normpath(posixpath.join('xl', rel.get('Target'))).lstrip('/')
            package.removed.add(target); rels.remove(rel)
            types = package.xml('[Content_Types].xml')
            for entry in list(types):
                if entry.get('PartName', '').lstrip('/') == target: types.remove(entry)


def edit(source, target, operations):
    started = time.perf_counter()
    if Path(target).exists(): raise ValueError('输出文件已存在，请使用新的文件名。')
    extension = Path(source).suffix.lower()
    if extension not in ('.docx', '.xlsx', '.pptx') or Path(target).suffix.lower() != extension:
        raise ValueError('输入输出必须是同格式 DOCX／XLSX／PPTX。')
    if not operations: raise ValueError('operations 不能为空。')
    package, results = Package(source), []
    for operation in operations:
        if operation['op'] == 'replace_text': results.append(replace_text(package, extension, operation))
        elif operation['op'] == 'insert_paragraph' and extension == '.docx': results.append(insert_paragraph(package, operation))
        elif operation['op'] == 'write_table_cells' and extension == '.docx': results.append(write_table_cells(package, operation))
        elif operation['op'] == 'replace_image' and extension == '.pptx': results.append(replace_image(package, operation))
        elif operation['op'] == 'write_cells' and extension == '.xlsx': results.append(write_cells(package, operation))
        else: raise ValueError('此格式不支持这个操作。')
    if extension == '.xlsx': invalidate_calculation(package)
    changed = package.save(target)
    return {'output': str(Path(target).resolve()), 'operations': results, 'changedParts': changed,
            'needsNativeCalculation': extension == '.xlsx',
            'needsNativeFields': extension == '.docx' and any(op['op'] == 'insert_paragraph' for op in operations), 'elapsedMs': round((time.perf_counter() - started) * 1000)}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input'); parser.add_argument('output'); parser.add_argument('plan')
    args = parser.parse_args()
    try:
        plan = json.loads(Path(args.plan).read_text())
        print(json.dumps(edit(args.input, args.output, plan['operations']), ensure_ascii=False))
    except Exception as error:
        print(json.dumps({'error': str(error)}, ensure_ascii=False), file=sys.stderr); sys.exit(1)
