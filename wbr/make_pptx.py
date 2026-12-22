"""The deck as a native, editable PowerPoint file.

Every object on every slide is a real PowerPoint object: text boxes with the
deck's own font sizes, weights, colours, tracking and line spacing; rectangles,
rounded cards, ovals, ring segments and freeform trapezoids for the boxes; a
picture for each image; connectors and freeform paths for chart grid lines,
series and dashed target lines; and a text box for every label.

Nothing is flattened to an image and nothing is typed in here. The deck's own
HTML is measured in the same headless Chrome that screenshots it, and each
measured box, picture and run is rebuilt at its measured position, so the file
can never disagree with the deck it was built from.

Usage:
    python3 make_pptx.py [output.pptx] [--png-dir DIR]
"""
import json
import os
import re
import subprocess
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import build as B
import stitch

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'out')

W_PX, H_PX = 1600.0, 900.0
PX_EMU = 7620                 # 13.333in / 1600px
PT_PER_PX = 0.6               # 960pt / 1600px
ASC, DESC = 0.9053, 0.2119    # Liberation Sans / Arial vertical metrics

# Chrome puts the first baseline at (line-height - (asc+desc))/2 + asc from the
# top of the line box; PowerPoint's exact line spacing hangs the line from the
# top of the text box. This is the shift that makes the two agree.
TEXT_SHIFT = -1.0

LAYOUT_JS = r"""
(function(){
  var slide = document.querySelector('.slide') || document.body;
  var nodes = [];
  function f(v){ var n = parseFloat(v); return isNaN(n) ? 0 : n; }
  function tr(c){ return !c || c === 'transparent' || c === 'rgba(0, 0, 0, 0)'; }
  function rect(el){ var r = el.getBoundingClientRect(); return [r.left, r.top, r.width, r.height]; }
  function norm(t){ return t.replace(/\s+/g, ' '); }
  function runsOf(el, out){
    for (var i = 0; i < el.childNodes.length; i++){
      var n = el.childNodes[i];
      if (n.nodeType === 3){
        if (!n.textContent.trim()) continue;
        var s = getComputedStyle(el);
        out.push({t: norm(n.textContent), fs: f(s.fontSize), fw: s.fontWeight,
                  c: s.color, ls: s.letterSpacing === 'normal' ? 0 : f(s.letterSpacing)});
      } else if (n.nodeType === 1){
        if (n.tagName === 'BR'){ out.push({br: true}); continue; }
        var st = getComputedStyle(n);
        if (st.display === 'none') continue;
        runsOf(n, out);
      }
    }
    return out;
  }
  function textRect(el, st){
    if (st.display === 'flex' || st.display === 'inline-flex'){
      try {
        var r = document.createRange(); r.selectNodeContents(el);
        var b = r.getBoundingClientRect();
        if (b.width > 0.5 && b.height > 0.5) return [b.left, b.top, b.width, b.height];
      } catch (e) {}
    }
    return rect(el);
  }
  function lineCount(el){
    try {
      var r = document.createRange(); r.selectNodeContents(el);
      var rects = r.getClientRects(), tops = {};
      for (var i = 0; i < rects.length; i++){
        if (rects[i].height > 0) tops[Math.round(rects[i].top)] = 1;
      }
      return Object.keys(tops).length || 1;
    } catch (e) { return 1; }
  }
  function hasDirectText(el){
    for (var i = 0; i < el.childNodes.length; i++){
      var n = el.childNodes[i];
      if (n.nodeType === 3 && n.textContent.trim()) return true;
    }
    return false;
  }
  function walkSvg(svgEl){
    var sr = svgEl.getBoundingClientRect();
    var kids = svgEl.querySelectorAll('line,polyline,circle,text');
    for (var i = 0; i < kids.length; i++){
      var e = kids[i], t = e.tagName.toLowerCase(), st = getComputedStyle(e);
      if (t === 'line'){
        nodes.push({k: 'seg',
          x1: sr.left + f(e.getAttribute('x1')), y1: sr.top + f(e.getAttribute('y1')),
          x2: sr.left + f(e.getAttribute('x2')), y2: sr.top + f(e.getAttribute('y2')),
          w: f(st.strokeWidth), c: st.stroke, dash: st.strokeDasharray});
      } else if (t === 'polyline'){
        var pts = (e.getAttribute('points') || '').trim().split(/\s+/).map(function(pair){
          var xy = pair.split(',');
          return [sr.left + f(xy[0]), sr.top + f(xy[1])];
        }).filter(function(p){ return p.length === 2 && !isNaN(p[0]) && !isNaN(p[1]); });
        nodes.push({k: 'poly', pts: pts, w: f(st.strokeWidth), c: st.stroke, dash: st.strokeDasharray});
      } else if (t === 'circle'){
        var r = f(e.getAttribute('r'));
        nodes.push({k: 'dot',
          cx: sr.left + f(e.getAttribute('cx')), cy: sr.top + f(e.getAttribute('cy')), r: r,
          c: st.fill || e.getAttribute('fill')});
      } else if (t === 'text'){
        var br = e.getBoundingClientRect();
        nodes.push({k: 'text', r: [br.left, br.top, br.width, br.height],
          runs: [{t: norm(e.textContent), fs: f(st.fontSize), fw: st.fontWeight,
                  c: st.fill || e.getAttribute('fill'), ls: 0}],
          lines: 1, bl: sr.top + f(e.getAttribute('y')), lh: f(st.fontSize) * 1.15,
          ta: 'center', ws: 'nowrap', pt: 0, pl: 0, pr: 0, pb: 0, svg: true});
      }
    }
  }

  function walk(el){
    var s = getComputedStyle(el);
    if (s.display === 'none' || s.visibility === 'hidden') return;
    var tag = el.tagName.toLowerCase();
    if (tag === 'svg'){ walkSvg(el); return; }
    if (tag === 'img'){
      nodes.push({k: 'img', src: el.getAttribute('src'), r: rect(el), op: f(s.opacity)});
      return;
    }
    var bw = {t: f(s.borderTopWidth), l: f(s.borderLeftWidth),
              r: f(s.borderRightWidth), b: f(s.borderBottomWidth)};
    var bc = {t: s.borderTopColor, l: s.borderLeftColor,
              r: s.borderRightColor, b: s.borderBottomColor};
    var bs = {t: s.borderTopStyle, l: s.borderLeftStyle,
              r: s.borderRightStyle, b: s.borderBottomStyle};
    var hasBorder = (bw.t || bw.l || bw.r || bw.b) &&
                    (!tr(bc.t) || !tr(bc.l) || !tr(bc.r) || !tr(bc.b));
    var shadow = (s.boxShadow && s.boxShadow !== 'none') ? s.boxShadow : null;
    var clip = (s.clipPath && s.clipPath !== 'none') ? s.clipPath : null;
    if (!tr(s.backgroundColor) || hasBorder || shadow || clip){
      nodes.push({k: 'box', r: rect(el), bg: s.backgroundColor, bw: bw, bc: bc, bst: bs,
                  rad: s.borderRadius, clip: clip, sh: shadow, op: f(s.opacity)});
    }
    if (hasDirectText(el)){
      var runs = runsOf(el, []);
      if (runs.length){
        var flexed = (s.display === 'flex' || s.display === 'inline-flex');
        nodes.push({k: 'text', r: textRect(el, s), runs: runs, lines: lineCount(el),
                    lh: (s.lineHeight === 'normal' ? f(s.fontSize) * 1.15 : f(s.lineHeight)),
                    ta: flexed ? 'left' : s.textAlign, ws: s.whiteSpace,
                    pt: f(s.paddingTop), pl: f(s.paddingLeft),
                    pr: f(s.paddingRight), pb: f(s.paddingBottom)});
      }
    }
    for (var i = 0; i < el.children.length; i++) walk(el.children[i]);
  }
  walk(slide);
  document.body.textContent = JSON.stringify(nodes);
  document.body.id = '__layout';
})();
"""


# ---------------------------------------------------------------- measurement
def dump_layout(html_path):
    """Measure the rendered slide: every box, image and text run, in DOM order."""
    src = open(html_path, encoding='utf-8').read()
    tmp = html_path[:-5] + '.dump.html'
    with open(tmp, 'w', encoding='utf-8', newline='') as fh:
        fh.write(src.replace('</body>', '<script>%s</script></body>' % LAYOUT_JS))
    dom = subprocess.run(
        [os.environ.get('CHROME_BIN', 'google-chrome'), '--headless=new', '--disable-gpu',
         '--no-sandbox', '--hide-scrollbars', '--force-device-scale-factor=1',
         '--window-size=1600,900', '--virtual-time-budget=3000', '--dump-dom', tmp],
        check=True, capture_output=True, text=True).stdout
    m = re.search(r'<body[^>]*id="__layout"[^>]*>(.*)</body>', dom, re.S)
    if not m:
        raise SystemExit('layout dump missing for %s' % html_path)
    import html as _html
    return json.loads(_html.unescape(m.group(1)))


# ---------------------------------------------------------------------- colour
def rgb(css, default=None):
    if not css:
        return default
    m = re.match(r'rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?\)', css.strip())
    if not m:
        if css.startswith('#'):
            h = css[1:]
            return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
        return default
    return RGBColor(int(float(m.group(1))), int(float(m.group(2))), int(float(m.group(3))))


def alpha(css):
    m = re.match(r'rgba?\([\d.]+,\s*[\d.]+,\s*[\d.]+,\s*([\d.]+)\)', (css or '').strip())
    return float(m.group(1)) if m else 1.0


def emu(px):
    return Emu(int(round(px * PX_EMU)))


def parse_shadow(css):
    if not css:
        return None
    col = re.search(r'rgba?\([^)]*\)', css)
    nums = [float(x) for x in re.findall(r'(-?[\d.]+)px', css)]
    if len(nums) < 3:
        return None
    dx, dy, blur = nums[0], nums[1], nums[2]
    return dict(dx=dx, dy=dy, blur=blur, color=rgb(col.group(0)) if col else RGBColor(16, 24, 40),
                a=alpha(col.group(0)) if col else 0.08)


def strip_style(shape):
    """Drop the theme style reference: it re-adds the theme's outline and shadow
    on top of the explicit fill and line this shape already carries."""
    el = shape._element
    for st in el.findall(qn('p:style')):
        el.remove(st)


def set_shadow(shape, sh):
    sp = shape._element.spPr
    for old in sp.findall(qn('a:effectLst')):
        sp.remove(old)
    import math
    dist = math.hypot(sh['dx'], sh['dy']) * PX_EMU
    ang = math.degrees(math.atan2(sh['dy'], sh['dx'])) % 360 if (sh['dx'] or sh['dy']) else 0
    xml = (
        '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:outerShdw blurRad="%d" dist="%d" dir="%d" rotWithShape="0">'
        '<a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr></a:outerShdw></a:effectLst>'
        % (int(sh['blur'] * PX_EMU), int(dist), int(ang * 60000),
           str(sh['color']), int(sh['a'] * 100000)))
    from lxml import etree
    sp.append(etree.fromstring(xml))


def set_fill_alpha(shape, a):
    if a >= 0.999:
        return
    from lxml import etree
    sp = shape._element.spPr
    fill = sp.find(qn('a:solidFill'))
    if fill is None:
        return
    clr = fill[0]
    etree.SubElement(clr, qn('a:alpha')).set('val', str(int(a * 100000)))


# ---------------------------------------------------------------------- shapes
def polygon_points(clip, x, y, w, h):
    """clip-path: polygon(..%) -> absolute px points."""
    body = clip[clip.index('(') + 1: clip.rindex(')')]
    pts = []
    for part in body.split(','):
        part = part.strip()
        if not part:
            continue
        bits = [b.strip() for b in part.split()]
        px = bits[0]
        py = bits[1] if len(bits) > 1 else '0'
        def val(t, span, base):
            if t.endswith('%'):
                return base + float(t[:-1]) / 100.0 * span
            if t.endswith('px'):
                return base + float(t[:-2])
            return base + float(t)
        pts.append((val(px, w, x), val(py, h, y)))
    return pts


def ring_runs(x, y, w, h, clip, border):
    """Angular runs (degrees) where the circle's stroke survives the clip."""
    cx, cy, r = x + w / 2.0, y + h / 2.0, min(w, h) / 2.0
    if not clip or 'polygon' not in clip:
        return [(0.0, 360.0)]
    pts = polygon_points(clip, x, y, w, h)
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    inside = []
    steps = 1440
    for i in range(steps):
        ang = i * 360.0 / steps
        import math
        a = math.radians(ang)
        px = cx + (r - border / 2.0) * math.cos(a)
        py = cy + (r - border / 2.0) * math.sin(a)
        inside.append(x0 <= px <= x1 and y0 <= py <= y1)
    if all(inside):
        return [(0.0, 360.0)]
    runs, start = [], None
    for i, v in enumerate(inside):
        if v and start is None:
            start = i
        elif not v and start is not None:
            runs.append((start * 360.0 / steps, i * 360.0 / steps))
            start = None
    if start is not None:
        runs.append((start * 360.0 / steps, 360.0))
    # merge a run that wraps the 0/360 seam
    if len(runs) > 1 and runs[0][0] == 0.0 and runs[-1][1] == 360.0:
        a0, _ = runs.pop()
        _, b1 = runs.pop(0)
        runs.insert(0, (a0 - 360.0, b1))
    return runs


DASH = {'dashed': 'dash', 'dotted': 'sysDot', 'dash': 'dash', 'dot': 'sysDot'}


def set_dash(shape, style):
    if style not in DASH:
        return
    from lxml import etree
    lnPr = shape.line._get_or_add_ln()
    for old in lnPr.findall(qn('a:prstDash')):
        lnPr.remove(old)
    el = etree.SubElement(lnPr, qn('a:prstDash'))
    el.set('val', DASH[style])


def add_seg(slide, x1, y1, x2, y2, wpx, color, dash=None):
    from pptx.enum.shapes import MSO_CONNECTOR
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, emu(x1), emu(y1), emu(x2), emu(y2))
    ln.line.color.rgb = color
    ln.line.width = Pt(max(0.25, wpx * PT_PER_PX))
    # an SVG stroke-dasharray arrives as e.g. "7px, 6px"; any dash array is a dash
    set_dash(ln, 'dashed' if (dash and dash not in ('none', '', '0px')) else None)
    ln.shadow.inherit = False
    strip_style(ln)
    return ln


def add_polyline(slide, pts, wpx, color):
    if len(pts) < 2:
        return None
    fb = slide.shapes.build_freeform(pts[0][0], pts[0][1], scale=PX_EMU)
    fb.add_line_segments(pts[1:], close=False)
    shp = fb.convert_to_shape()
    shp.fill.background()
    shp.line.color.rgb = color
    shp.line.width = Pt(wpx * PT_PER_PX)
    shp.shadow.inherit = False
    strip_style(shp)
    return shp


def add_freeform(slide, pts, fill=None, alpha_=1.0):
    fb = slide.shapes.build_freeform(pts[0][0], pts[0][1], scale=PX_EMU)
    fb.add_line_segments(pts[1:], close=True)
    shp = fb.convert_to_shape()
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
        set_fill_alpha(shp, alpha_)
    else:
        shp.fill.background()
    shp.line.fill.background()
    shp.shadow.inherit = False
    strip_style(shp)
    return shp


def add_ring(slide, x, y, w, h, border, color, clip):
    import math
    cx, cy, r = x + w / 2.0, y + h / 2.0, min(w, h) / 2.0
    inner = r - border
    for a0, a1 in ring_runs(x, y, w, h, clip, border):
        if a1 - a0 < 0.05:
            continue
        n = max(8, int(abs(a1 - a0) / 2))
        outer, innerp = [], []
        for i in range(n + 1):
            a = math.radians(a0 + (a1 - a0) * i / n)
            outer.append((cx + r * math.cos(a), cy + r * math.sin(a)))
            innerp.append((cx + inner * math.cos(a), cy + inner * math.sin(a)))
        add_freeform(slide, outer + innerp[::-1], fill=color)


def add_box(slide, n):
    x, y, w, h = n['r']
    if h < 1.0 and n['bw']['t'] > 0 and rgb(n['bc']['t']) is not None:
        dash = (n.get('bst') or {}).get('t')
        add_seg(slide, x, y + n['bw']['t'] / 2.0, x + w, y + n['bw']['t'] / 2.0,
                n['bw']['t'], rgb(n['bc']['t']), dash)
        return
    if w <= 0.5 or h <= 0.5:
        return
    bg = None if alpha(n['bg']) < 0.01 else rgb(n['bg'])
    op = n.get('op', 1.0)
    bw = n['bw']
    bcol = {k: (None if alpha(v) < 0.01 else rgb(v)) for k, v in n['bc'].items()}
    has_border = any(bw[k] > 0 and bcol[k] is not None for k in bw)
    clip = n.get('clip')
    rad = (n.get('rad') or '').strip()

    if clip and 'polygon' in clip:
        if rad.startswith('50%') and has_border and bg is None:
            add_ring(slide, x, y, w, h, bw['t'], bcol['t'], clip)
            return
        if bg is not None:
            add_freeform(slide, polygon_points(clip, x, y, w, h), fill=bg, alpha_=op)
            return
        return

    if rad.startswith('50%') and bg is not None:
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, emu(x), emu(y), emu(w), emu(h))
    elif rad.startswith('50%') and has_border:
        shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, emu(x), emu(y), emu(w), emu(h))
    elif rad and rad.endswith('px') and float(rad[:-2]) > 0.5:
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, emu(x), emu(y), emu(w), emu(h))
        adj = min(0.5, float(rad[:-2]) / min(w, h))
        shp.adjustments[0] = adj
    else:
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(x), emu(y), emu(w), emu(h))

    if bg is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = bg
        set_fill_alpha(shp, op)
    else:
        shp.fill.background()

    if has_border and all(abs(bw[k] - bw['t']) < 0.01 for k in bw) and all(
            bcol[k] == bcol['t'] for k in bcol):
        shp.line.color.rgb = bcol['t']
        shp.line.width = Pt(bw['t'] * PT_PER_PX)
        set_dash(shp, (n.get('bst') or {}).get('t'))
    else:
        shp.line.fill.background()
        for side, (sx, sy, sw, sh) in {
            't': (x, y, w, bw['t']),
            'b': (x, y + h - bw['b'], w, bw['b']),
            'l': (x, y, bw['l'], h),
            'r': (x + w - bw['r'], y, bw['r'], h),
        }.items():
            if bw[side] > 0 and bcol[side] is not None:
                style = (n.get('bst') or {}).get(side)
                if style in DASH:
                    if side in ('t', 'b'):
                        add_seg(slide, x, sy + sh / 2.0, x + w, sy + sh / 2.0, bw[side], bcol[side], style)
                    else:
                        add_seg(slide, sx + sw / 2.0, y, sx + sw / 2.0, y + h, bw[side], bcol[side], style)
                    continue
                ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(sx), emu(sy), emu(sw), emu(sh))
                ln.fill.solid()
                ln.fill.fore_color.rgb = bcol[side]
                ln.line.fill.background()
                ln.shadow.inherit = False
                strip_style(ln)

    shp.shadow.inherit = False
    strip_style(shp)
    sh = parse_shadow(n.get('sh'))
    if sh:
        set_shadow(shp, sh)


# ------------------------------------------------------------------------ text
def add_text(slide, n):
    x, y, w, h = n['r']
    if w <= 1 or h <= 0:
        return
    lh = n['lh']
    fs0 = n['runs'][0].get('fs', 16)
    shift = (lh - (ASC + DESC) * fs0) / 2.0 * TEXT_SHIFT
    nlines = max(1, int(n.get('lines') or 1))
    if n.get('svg') and n.get('bl') is not None:
        top = n['bl'] - lh + DESC * fs0
    else:
        top = y + shift
    box = slide.shapes.add_textbox(emu(x), emu(top), emu(w), emu(max(h, nlines * lh)))
    tf = box.text_frame
    # A block that did not wrap in Chrome must not be allowed to wrap here: its
    # measured width is the text's own width, and a hair of metric difference
    # would break the line. Blocks that did wrap keep wrapping.
    nparas = 1 + sum(1 for r in n['runs'] if r.get('br'))
    tf.word_wrap = (n.get('lines') or 1) > nparas
    tf.margin_left = emu(n['pl'])
    tf.margin_right = emu(n['pr'])
    tf.margin_top = emu(n['pt'])
    tf.margin_bottom = emu(n['pb'])
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.auto_size = None
    align = {'left': PP_ALIGN.LEFT, 'center': PP_ALIGN.CENTER,
             'right': PP_ALIGN.RIGHT, 'justify': PP_ALIGN.JUSTIFY,
             'start': PP_ALIGN.LEFT, 'end': PP_ALIGN.RIGHT}.get(n['ta'], PP_ALIGN.LEFT)

    paras = [[]]
    for r in n['runs']:
        if r.get('br'):
            paras.append([])
        else:
            paras[-1].append(r)

    first = True
    for pruns in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.line_spacing = Pt(lh * PT_PER_PX)
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        if not pruns:
            continue
        for r in pruns:
            run = p.add_run()
            run.text = r['t']
            f = run.font
            f.name = 'Arial'
            f.size = Pt(r['fs'] * PT_PER_PX)
            f.bold = int(r['fw']) >= 600
            f.color.rgb = rgb(r['c'], RGBColor(0, 0, 0))
            if r['ls']:
                run.font._rPr.set('spc', str(int(round(r['ls'] * PT_PER_PX * 100))))
        p.font.name = 'Arial'
    box.shadow.inherit = False
    return box


# ----------------------------------------------------------------------- build
def png_for(stem, png_dir):
    p = os.path.join(png_dir, stem + '.png')
    if not os.path.exists(p):
        B.write(stem, dict(stitch.jobs())[stem]())
        p = B.shot(stem)
    return p


def build(stems=None, out_path='/tmp/KFG_WBR_native.pptx', png_dir=OUT):
    prs = Presentation()
    prs.slide_width = Emu(int(W_PX * PX_EMU))
    prs.slide_height = Emu(int(H_PX * PX_EMU))
    blank = prs.slide_layouts[6]

    jobs = stitch.jobs()
    order = [s for s, _ in jobs]
    want = stems or order
    for stem in want:
        html = os.path.join(OUT, stem + '.html')
        if not os.path.exists(html):
            B.write(stem, dict(jobs)[stem]())
        nodes = dump_layout(html)
        slide = prs.slides.add_slide(blank)
        for n in nodes:
            if n['k'] == 'seg':
                add_seg(slide, n['x1'], n['y1'], n['x2'], n['y2'], n['w'], rgb(n['c'], RGBColor(0, 0, 0)), n.get('dash'))
            elif n['k'] == 'poly':
                add_polyline(slide, n['pts'], n['w'], rgb(n['c'], RGBColor(0, 0, 0)))
            elif n['k'] == 'dot':
                r = n['r']
                shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, emu(n['cx'] - r), emu(n['cy'] - r), emu(2 * r), emu(2 * r))
                shp.fill.solid()
                shp.fill.fore_color.rgb = rgb(n['c'], RGBColor(0, 0, 0))
                shp.line.fill.background()
                shp.shadow.inherit = False
                strip_style(shp)
            elif n['k'] == 'img':
                x, y, w, h = n['r']
                src = n['src'][7:] if n['src'].startswith('file://') else n['src']
                if os.path.exists(src) and w > 0.5 and h > 0.5:
                    pic = slide.shapes.add_picture(src, emu(x), emu(y), emu(w), emu(h))
                    pic.shadow.inherit = False
            elif n['k'] == 'box':
                add_box(slide, n)
            else:
                add_text(slide, n)

    cp = prs.core_properties
    cp.title = 'KFG WBR'
    cp.subject = 'Weekly Business Review'
    cp.author = 'Fawzy Workspace'
    cp.comments = 'Editable deck: native text, shapes and tables.'
    # The same direction check the HTML deck runs: every colour is re-derived
    # from the number and its target, and a PowerPoint that disagrees with the
    # workbook is not written at all. The slide functions are called here even
    # when their HTML already exists, because that is where the colours are
    # decided and the check needs every one of them.
    for stem2, fn2 in jobs:
        fn2()
    if not (B.verify_metric_rows() and B.verify_colours()):
        sys.exit(2)
    prs.save(out_path)
    return out_path, len(prs.slides._sldIdLst)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    png_dir = OUT
    for a in sys.argv[1:]:
        if a.startswith('--png-dir='):
            png_dir = a.split('=', 1)[1]
    out_path = args[0] if args else '/tmp/KFG_WBR_native.pptx'
    stems = args[1:] or None
    path, n = build(stems, out_path, png_dir)
    print('slides:', n)
    print('bytes:', os.path.getsize(path))
    print('written:', path)


if __name__ == '__main__':
    main()
