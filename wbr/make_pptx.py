"""The deck as a PowerPoint file: the same 27 slides, one per page.

The deck itself is HTML rendered at 1600x900 by build.py. This script takes
those rendered slides - the exact images the published deck is made of - and
puts each one on a 16:9 page, so the file a person downloads looks like the
deck they just looked at, down to the pixel, and can never carry a number the
deck does not have.

Usage:
    python3 make_pptx.py [output.pptx] [--png-dir DIR]

Slides are read in the order stitch.jobs() lays them out, so the deck and this
file can never disagree about what slide 14 is.
"""
import hashlib
import os
import sys

from pptx import Presentation
from pptx.util import Inches

import build as B
import stitch

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'out')

W_IN = 13.333          # 16:9 at 1600x900: 1600 px / 120 dpi
H_IN = 7.5


def png_for(stem, png_dir):
    """The rendered slide, rendered now if it is not on disk yet."""
    p = os.path.join(png_dir, stem + '.png')
    if not os.path.exists(p):
        B.write(stem, dict(stitch.jobs())[stem]())
        p = B.shot(stem)
    return p


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    png_dir = OUT
    for a in sys.argv[1:]:
        if a.startswith('--png-dir='):
            png_dir = a.split('=', 1)[1]
    out_path = args[0] if args else '/tmp/KFG_WBR.pptx'

    prs = Presentation()
    prs.slide_width = Inches(W_IN)
    prs.slide_height = Inches(H_IN)
    blank = prs.slide_layouts[6]

    jobs = stitch.jobs()
    for stem, _fn in jobs:
        png = png_for(stem, png_dir)
        slide = prs.slides.add_slide(blank)
        slide.shapes.add_picture(png, 0, 0, width=Inches(W_IN), height=Inches(H_IN))

    cp = prs.core_properties
    cp.title = 'KFG WBR'
    cp.subject = 'Weekly Business Review'
    cp.author = 'Fawzy Workspace'
    cp.comments = 'Built from the same workbook as the dashboard deck.'

    prs.save(out_path)
    raw = open(out_path, 'rb').read()
    print('slides:', len(prs.slides.__iter__.__self__._sldIdLst))
    print('bytes:', len(raw))
    print('md5:', hashlib.md5(raw).hexdigest())
    print('written:', out_path)


if __name__ == '__main__':
    main()
