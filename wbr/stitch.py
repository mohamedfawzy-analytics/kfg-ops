"""Assemble the 27 rendered slides into one self-contained HTML file.

The slide bodies come from build.py, the same functions that write out/sNN.html.
Every image the slides reference is inlined as a base64 data URI, so the result
carries no external image, font or CSS reference.

Usage:
    python3 stitch.py [output.html]

Default output: /downloads/KFG_WBR_Deck_Dec2026.html
"""
import base64
import hashlib
import os
import re
import sys

import build as B


def jobs():
    """The deck in page order: (file stem, callable returning the slide HTML)."""
    return [
        ('s01', B.slide_cover),
        ('s02', B.slide_agenda),
        ('s03', B.slide_summary),
        ('s04', B.slide_scorecard),
        ('s05', lambda: B.slide_divider(0)),
        ('s06', B.slide_calls),
        ('s07', B.slide_sales),
        ('s08', B.slide_ops),
        ('s09', B.slide_fte_week),
        ('s10', B.slide_fte_month),
        ('s11', B.slide_whatsapp),
        ('s12', lambda: B.slide_divider(1)),
        ('s13', B.slide_aht_month),
        ('s14', B.slide_aht_brand),
        ('s15', B.slide_aht_brand_month),
        ('s16', B.slide_aht_hour),
        ('s17', lambda: B.slide_aht_interval(
            ['12/1', '12/2', '12/3', '12/4', '12/5', '12/6', '12/7'],
            'AHT | PER INTERVAL | 1-7 DEC', '17')),
        ('s18', lambda: B.slide_aht_interval(
            ['12/8', '12/9', '12/10', '12/11', '12/12', '12/13', '12/14'],
            'AHT | PER INTERVAL | 8-14 DEC', '18')),
        ('s19', lambda: B.slide_divider(2)),
        ('s20', B.slide_gca_month),
        ('s21', lambda: B.slide_divider(3)),
        ('s22', B.slide_conversion),
        ('s23', lambda: B.slide_divider(4)),
        ('s24', B.slide_quality_nov),
        ('s25', B.slide_error_brand),
        ('s26', B.slide_errors),
        ('s27', B.slide_thanks),
    ]


def build_file(out_path):
    head = B.HEAD
    doc_head = head[:re.search(r'</head>\s*<body[^>]*>', head, re.S).end()]
    inline_cache = {}
    slides = []

    for stem, fn in jobs():
        html = fn()
        if not html.endswith('</body></html>'):
            raise ValueError('%s did not return a full page' % stem)
        frag = html[len(head):-len('</body></html>')]

        def inline(match):
            path = match.group(1)
            if path not in inline_cache:
                with open(path, 'rb') as fh:
                    raw = fh.read()
                ext = os.path.splitext(path)[1].lower()
                mime = 'image/png' if ext == '.png' else (
                    'image/jpeg' if ext in ('.jpg', '.jpeg') else 'application/octet-stream')
                inline_cache[path] = 'data:%s;base64,%s' % (mime, base64.b64encode(raw).decode())
            return inline_cache[path]

        slides.append(re.sub(r'file://([^"\'\s>]+)', inline, frag))

    page_css = ('<style>html,body{margin:0;padding:0;background:#F2F4F8}'
                '@media print{.slide{page-break-after:always}}</style>')
    doc = doc_head + page_css + ''.join(slides) + '</body></html>'
    with open(out_path, 'w', encoding='utf-8', newline='') as fh:
        fh.write(doc)
    return doc


def main():
    out_path = sys.argv[1] if len(sys.argv) > 1 else '/downloads/KFG_WBR_Deck_Dec2026.html'
    doc = build_file(out_path)
    raw = open(out_path, 'rb').read()
    external = len(re.findall(r'file://|https?://|<link|@import', doc))
    print('slides:', doc.count('<div class="slide">'))
    print('external refs:', external)
    print('bytes:', len(raw))
    print('md5:', hashlib.md5(raw).hexdigest())
    print('written:', out_path)


if __name__ == '__main__':
    main()
