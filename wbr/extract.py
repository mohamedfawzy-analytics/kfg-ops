"""Extract the WBR slide blocks from the workbook into wbr_slides.json.

Reads the workbook path from argv[1] or $WBR_PATH (default wbr/latest.xlsx).
Every block starts at a row whose first cell reads "SLIDE <n>[a-z] | <title>"
and runs to the row before the next such header, with trailing blank rows cut.
"""
import json, os, re, sys
import openpyxl

HDR = re.compile(r'^\s*SLIDES?\s+(\d+)\s*([a-zA-Z]?)\b[^|]*\|', re.I)

def cell(v):
    if v is None:
        return ''
    if isinstance(v, (int, float)):
        return v
    return str(v)

def extract(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        rows = []
        for r in ws.iter_rows(values_only=True):
            r = [cell(c) for c in r]
            while r and not str(r[-1]).strip():
                r.pop()
            rows.append(r)
        blocks = []
        for i, r in enumerate(rows):
            m = HDR.match(str(r[0]) if r else '')
            if not m:
                continue
            j = i + 1
            body = []
            while j < len(rows):
                r2 = rows[j]
                if HDR.match(str(r2[0]) if r2 else ''):
                    break
                body.append(r2)
                j += 1
            while body and not any(str(c).strip() for c in body[-1]):
                body.pop()
            head = str(r[0])
            suffix = (m.group(2) or '').lower()
            plural = re.match(r'^\s*SLIDES\s', head, re.I) is not None
            ranged = re.search(r'\bto\b', head.split('|')[0], re.I) is not None
            if not suffix and (plural or ranged):
                # a header covering several slides gets a suffix of its own
                suffix = 'range'
            blocks.append({
                'slide': int(m.group(1)),
                'suffix': suffix,
                'title': head.strip(),
                'rows': body,
            })
        out[ws.title] = blocks
    return out

def sheet_metrics(path, sheet='Overview'):
    """The metric rows the sheet itself carries: every non-empty first cell under the
    row that reads "Metric", to the end of that block. Read here, not from the deck,
    so the deck can be held against the sheet rather than against itself."""
    wb = openpyxl.load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        return []
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    start = None
    for i, r in enumerate(rows):
        if r and str(r[0] or '').strip().lower() == 'metric':
            start = i + 1
            break
    if start is None:
        return []
    out = []
    for r in rows[start:]:
        first = str((r[0] if r else '') or '').strip()
        if first.upper().startswith('SLIDE'):
            break
        if first:
            out.append(first)
    return out


if __name__ == '__main__':
    src = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('WBR_PATH', 'wbr/latest.xlsx')
    dst = sys.argv[2] if len(sys.argv) > 2 else os.environ.get('WBR_JSON', '/downloads/wbr_slides.json')
    data = extract(src)
    with open(dst, 'w', encoding='utf-8', newline='') as f:
        json.dump(data, f, indent=1, ensure_ascii=False)
        f.write('\n')
    metrics = sheet_metrics(src)
    with open(dst + '.metrics.json', 'w', encoding='utf-8', newline='') as f:
        json.dump({'sheet': 'Overview', 'metrics': metrics}, f, indent=1, ensure_ascii=False)
        f.write('\n')
    n = sum(len(v) for v in data.values())
    print(f'extracted {n} blocks from {src} -> {dst} ({len(metrics)} metric rows in the sheet)')
