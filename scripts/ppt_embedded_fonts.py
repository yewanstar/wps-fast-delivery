#!/usr/bin/env python3
"""Inspect the known PingFang embedding issue; repair only into a new PPTX."""
import argparse
import json
import posixpath
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
KNOWN_BLOCKED_FONTS = {'PingFang SC', 'PingFang SC Regular'}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('source', type=Path)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    if args.source.suffix.lower() != '.pptx':
        print(json.dumps({'blockedFonts': [], 'inspected': False}))
        return
    with zipfile.ZipFile(args.source) as z:
        presentation = z.read('ppt/presentation.xml')
        root = ET.fromstring(presentation)
        font_list = root.find(f'{{{P}}}embeddedFontLst')
        bad = [] if font_list is None else [
            f for f in font_list
            if f.find(f'{{{P}}}font') is not None
            and f.find(f'{{{P}}}font').get('typeface') in KNOWN_BLOCKED_FONTS
        ]
        names = sorted({f.find(f'{{{P}}}font').get('typeface') for f in bad})
        result = {'blockedFonts': names, 'inspected': True}
        if args.output:
            if args.output.exists() or args.output.resolve() == args.source.resolve():
                raise SystemExit('只允许写入不存在的新文件，禁止覆盖源文件')
            if not bad:
                raise SystemExit('没有匹配的已知苹方嵌入字体，不生成修复文件')
            ids = {e.get(f'{{{R}}}id') for f in bad for e in f if e.get(f'{{{R}}}id')}
            rel_path = 'ppt/_rels/presentation.xml.rels'
            rels = ET.fromstring(z.read(rel_path))
            targets = {
                posixpath.normpath(posixpath.join('ppt', r.get('Target')))
                for r in rels if r.get('Id') in ids
            }
            # Remove only diagnosed entries; preserve other embedded fonts byte-for-byte.
            removed_count = 0

            def remove_known_font(match):
                nonlocal removed_count
                face = re.search(rb'<(?:\w+:)?font\b[^>]*\btypeface=([\"\'])(.*?)\1', match.group(0))
                if face and face.group(2).decode('utf-8') in KNOWN_BLOCKED_FONTS:
                    removed_count += 1
                    return b''
                return match.group(0)

            cleaned = re.sub(
                rb'<(?:\w+:)?embeddedFont\b[^>]*>.*?</(?:\w+:)?embeddedFont>',
                remove_known_font, presentation, flags=re.S)
            if removed_count != len(bad):
                raise SystemExit('未能精确定位已知字体条目，未修改文件')
            if len(bad) == len(font_list):
                cleaned = re.sub(
                    rb'<(?:\w+:)?embeddedFontLst\b[^>]*>.*?</(?:\w+:)?embeddedFontLst>',
                    b'', cleaned, flags=re.S)
            for r in list(rels):
                if r.get('Id') in ids:
                    rels.remove(r)
            ct = ET.fromstring(z.read('[Content_Types].xml'))
            for e in list(ct):
                if e.get('PartName', '').lstrip('/') in targets:
                    ct.remove(e)
            replacements = {
                'ppt/presentation.xml': cleaned,
                rel_path: ET.tostring(rels, encoding='utf-8', xml_declaration=True),
                '[Content_Types].xml': ET.tostring(ct, encoding='utf-8', xml_declaration=True),
            }
            with zipfile.ZipFile(args.output, 'x', compression=zipfile.ZIP_DEFLATED) as out:
                for item in z.infolist():
                    if item.filename not in targets:
                        out.writestr(item, replacements.get(item.filename, z.read(item.filename)))
            result.update(output=str(args.output), removedParts=sorted(targets))
        print(json.dumps(result, ensure_ascii=False))


if __name__ == '__main__':
    main()
