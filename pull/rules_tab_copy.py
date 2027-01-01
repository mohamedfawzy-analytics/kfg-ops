"""A copy of a workbook that carries a Rules tab, made without rewriting it.

Why a byte-level copy: his Raw Data workbook is thirty megabytes of his own
sheets, and openpyxl would have to read and re-save every one of them to add a
tab - slow, and it silently drops what it does not model (pivots, charts, the
parts Excel keeps). So every part of his file is copied exactly as it is, and one
worksheet part is added beside them: the workbook index gains one sheet, the
relationship file one entry, the content types one override, and the new part
holds the rules as inline strings.

This is only ever used on a copy that a proof throws away with its runner. His
workbook is never written to, never re-saved and never uploaded.

Run:  python pull/rules_tab_copy.py <workbook> <rules-xlsx> <out.xlsx> [--set RULE ITEM VALUE]
"""
import os
import re
import sys
import zipfile

import openpyxl

SHEET = 'Rules'
ALIASES = ('rules', 'kfg rules')
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'


def rules_rows(path):
    """The rule rows as his rules workbook carries them, header included."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    for sheet in wb.worksheets:
        if str(sheet.title).strip().lower() in ALIASES:
            ws = sheet
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(min_row=1, max_col=5, values_only=True)]
    return [r for r in rows if any(v not in (None, '') for v in r)]


def apply_set(rows, rule, item, value):
    """Change one row of the copy, or add it when the copy does not carry it."""
    head = [str(c or '').strip().lower() for c in rows[0]]
    i_rule, i_item, i_val = head.index('rule'), head.index('item'), head.index('value')
    for r in rows[1:]:
        if (str(r[i_rule] or '').strip().lower() == rule.strip().lower()
                and str(r[i_item] or '').strip().upper() == item.strip().upper()):
            r[i_val] = value
            return rows, 'changed'
    row = [None] * 5
    row[i_rule] = rule
    row[i_item] = item
    row[i_val] = value
    rows.append(row)
    return rows, 'added'


def _col(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _esc(v):
    return str(v).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def sheet_xml(rows):
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="%s"><sheetData>' % MAIN]
    for ri, row in enumerate(rows, 1):
        cells = []
        for ci, val in enumerate(row):
            if val is None or str(val).strip() == '':
                continue
            ref = '%s%d' % (_col(ci), ri)
            if isinstance(val, bool):
                continue
            if isinstance(val, (int, float)):
                cells.append('<c r="%s"><v>%s</v></c>' % (ref, repr(float(val)) if isinstance(val, float) else val))
            else:
                cells.append('<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                             % (ref, _esc(val)))
        out.append('<row r="%d">%s</row>' % (ri, ''.join(cells)))
    out.append('</sheetData></worksheet>')
    return ''.join(out)


def build(src, rules_xlsx, dst, change=None):
    rows = rules_rows(rules_xlsx)
    how = 'unchanged'
    if change:
        rows, how = apply_set(rows, *change)
    zin = zipfile.ZipFile(src)
    names = zin.namelist()
    wbxml = zin.read('xl/workbook.xml').decode('utf-8')
    rels = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    ct = zin.read('[Content_Types].xml').decode('utf-8')
    if re.search(r'<sheet [^>]*name="%s"' % SHEET, wbxml):
        sys.exit('this workbook already carries a tab named %s; nothing was built' % SHEET)
    nums = [int(m) for m in re.findall(r'xl/worksheets/sheet(\d+)\.xml', ' '.join(names))]
    part = 'xl/worksheets/sheet%d.xml' % ((max(nums) + 1) if nums else 1)
    rids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels)]
    rid = 'rId%d' % ((max(rids) + 1) if rids else 1)
    sids = [int(m) for m in re.findall(r'sheetId="(\d+)"', wbxml)]
    sid = (max(sids) + 1) if sids else 1
    wbxml = wbxml.replace(
        '</sheets>',
        '<sheet xmlns:r="%s" name="%s" sheetId="%d" state="visible" r:id="%s"/></sheets>'
        % (REL, SHEET, sid, rid))
    rels = rels.replace(
        '</Relationships>',
        '<Relationship Type="%s/worksheet" Target="/%s" Id="%s"/></Relationships>' % (REL, part, rid))
    ct = ct.replace('</Types>', '<Override PartName="/%s" ContentType="%s"/></Types>' % (part, CT))
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name in names:
            data = zin.read(name)
            if name == 'xl/workbook.xml':
                data = wbxml.encode('utf-8')
            elif name == 'xl/_rels/workbook.xml.rels':
                data = rels.encode('utf-8')
            elif name == '[Content_Types].xml':
                data = ct.encode('utf-8')
            zout.writestr(name, data)
        zout.writestr(part, sheet_xml(rows).encode('utf-8'))
    zin.close()
    print('copy: %s | %d bytes | a %s tab of %d rule rows, %s, from %s'
          % (os.path.basename(dst), os.path.getsize(dst), SHEET, len(rows) - 1, how,
             os.path.basename(rules_xlsx)))
    return dst


def main():
    args = [a for a in sys.argv[1:]]
    change = None
    if '--set' in args:
        i = args.index('--set')
        change = (args[i + 1], args[i + 2], args[i + 3])
        del args[i:i + 4]
    if len(args) != 3:
        sys.exit('Use: rules_tab_copy.py <workbook> <rules-xlsx> <out.xlsx> [--set RULE ITEM VALUE]')
    build(args[0], args[1], args[2], change)


if __name__ == '__main__':
    main()
