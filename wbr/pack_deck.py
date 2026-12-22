"""Pack the filled deck into the one HTML page the Weekly Presentation tab shows.

The tab shows the same 25 slides the Export hands back, so they are rendered
from the deck file itself: PowerPoint -> PDF -> one JPEG per slide -> one
self-contained page with a .slide div per slide. Nothing is drawn here and no
number is typed here; the page cannot disagree with the file.

Usage: python3 pack_deck.py /tmp/KFG_WBR.pptx /tmp/deck.html
"""
import base64
import glob
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

WIDTH_PX = 1600          # the page's own slide width; the app zooms to fit
DPI = 120                # 13.333 in * 120 = 1600 px
QUALITY = 85


def soffice():
    for name in ('soffice', 'libreoffice'):
        path = shutil.which(name)
        if path:
            return path
    raise SystemExit('RENDER REFUSED: no LibreOffice on this machine, so the deck tab cannot be built')


def render(pptx, outdir):
    subprocess.run([soffice(), '--headless', '--norestore', '--convert-to', 'pdf',
                    '--outdir', outdir, pptx], check=True, stdout=subprocess.DEVNULL)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + '.pdf')
    if not os.path.exists(pdf):
        raise SystemExit('RENDER REFUSED: LibreOffice produced no PDF for %s' % pptx)
    subprocess.run(['pdftoppm', '-jpeg', '-r', str(DPI), '-jpegopt', 'quality=%d' % QUALITY,
                    pdf, os.path.join(outdir, 's')], check=True, stdout=subprocess.DEVNULL)
    pages = sorted(glob.glob(os.path.join(outdir, 's-*.jpg')))
    if not pages:
        raise SystemExit('RENDER REFUSED: no slide images came out of %s' % pdf)
    return pages


HEAD = ('<!doctype html><html><head><meta charset="utf-8"><title>KFG WBR</title><style>'
        'html,body{margin:0;padding:0;background:#F2F4F8}'
        '.slide{width:%dpx;height:900px;position:relative;overflow:hidden;margin:0 auto}'
        '.slide img{width:%dpx;height:900px;display:block}'
        '</style></head><body>' % (WIDTH_PX, WIDTH_PX))


def build(pptx, out_html):
    tmp = tempfile.mkdtemp(prefix='deck-')
    try:
        pages = render(pptx, tmp)
        parts = [HEAD]
        for page in pages:
            with open(page, 'rb') as fh:
                b64 = base64.b64encode(fh.read()).decode('ascii')
            parts.append('<div class="slide"><img alt="" src="data:image/jpeg;base64,%s"></div>' % b64)
        parts.append('</body></html>')
        doc = ''.join(parts)
        with open(out_html, 'w', encoding='utf-8', newline='') as fh:
            fh.write(doc)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    raw = open(out_html, 'rb').read()
    print('deck page: %d slides, %d bytes, md5 %s -> %s'
          % (len(pages), len(raw), hashlib.md5(raw).hexdigest(), out_html))
    return len(pages)


def main():
    pptx = sys.argv[1] if len(sys.argv) > 1 else '/tmp/KFG_WBR.pptx'
    out = sys.argv[2] if len(sys.argv) > 2 else '/tmp/deck.html'
    build(pptx, out)


if __name__ == '__main__':
    main()
