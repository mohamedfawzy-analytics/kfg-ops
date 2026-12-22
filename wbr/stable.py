"""Make the built deck byte-identical between two builds of the same workbook.

python-pptx stamps the file with the moment it was saved (docProps/core.xml), the
zip records the moment each part was written, and every chart carries an embedded
Excel workbook with its own timestamps inside it. The same deck saved twice
therefore gets two md5s, and because the publish step compares md5s to decide
whether to write, every run republished an identical deck.

This pins those timestamps and writes the parts in a fixed order - the deck and
the embedded workbooks inside it. Nothing a reader can see changes: no number, no
shape, no chart.

Usage: python3 stable.py /tmp/KFG_WBR.pptx
"""
import io
import os
import re
import shutil
import sys
import zipfile

STAMP = b'2026-01-01T00:00:00Z'
DATE = (2026, 1, 1, 0, 0, 0)


def pin(data):
    data = re.sub(rb'(<dcterms:created[^>]*>)[^<]*(</dcterms:created>)',
                  lambda m: m.group(1) + STAMP + m.group(2), data)
    data = re.sub(rb'(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)',
                  lambda m: m.group(1) + STAMP + m.group(2), data)
    return data


def rewrite(raw):
    """Return the same package with every timestamp pinned, at any depth."""
    src = io.BytesIO(raw)
    out = io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in sorted(zin.infolist(), key=lambda i: i.filename):
            data = zin.read(item.filename)
            if item.filename == 'docProps/core.xml':
                data = pin(data)
            elif item.filename.endswith(('.xlsx', '.docx', '.pptx')):
                try:
                    data = rewrite(data)
                except zipfile.BadZipFile:
                    pass
            info = zipfile.ZipInfo(item.filename, date_time=DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = item.external_attr
            info.create_system = item.create_system
            zout.writestr(info, data)
    return out.getvalue()


def stabilise(path):
    with open(path, 'rb') as fh:
        raw = fh.read()
    data = rewrite(raw)
    tmp = path + '.stable'
    with open(tmp, 'wb') as fh:
        fh.write(data)
    shutil.move(tmp, path)
    return len(raw), len(data)


def main():
    path = sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG_WBR.pptx'
    before, after = stabilise(path)
    print('stabilised %s: %d -> %d bytes' % (path, before, after))


if __name__ == '__main__':
    main()
