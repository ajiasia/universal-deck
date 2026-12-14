#!/usr/bin/env python3
"""universal-deck engine: render deck.json + styles/<name>/style.json into a
native, fully editable .pptx (real text boxes, real tables, native charts).

Usage:
    python3 engine/build_pptx.py <project_dir> --style <style_name> [--out <file.pptx>]
    python3 engine/build_pptx.py <project_dir> --gallery   # one pptx per style
    python3 engine/build_pptx.py <project_dir> --style <name> --motion on
    python3 engine/build_pptx.py <project_dir> --style <name> --lang en
        # bilingual deck ("languages": ["zh", "en"], text slotted as
        # {"zh": …, "en": …} — engine/i18n.py): default builds BOTH
        # editions (<style>.zh.pptx + <style>.en.pptx) in one run;
        # --lang zh|en builds one, --lang all is the explicit default
        # animated: slide transitions + MG-choreographed entrance animations
        # (engine/motion.py); default is static, or deck.json "motion" decides

deck.json schema: see SKILL.md / examples/business/deck.json
"""
import argparse, json, sys
from datetime import date, timedelta
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn, nsdecls
from pptx.oxml import parse_xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from motion import resolve_config, transition_xml, timing_xml
from lint import lum as _lum, mix as _mix, contrast as _contrast, \
    heat_num as _heat_num, heat_cap as _heat_cap, \
    nav_targets as _nav_targets  # single source for color math + nav links
from pptx.opc.constants import RELATIONSHIP_TYPE as _RT
from palette import (SEMANTIC_TYPES, categorical_palette,  # noqa: E402
                     resolve_semantic, semantic_colors)  # v1.28.0 / v1.50.0
from data_pipeline import resolve_deck  # workbook bindings (v1.30.0)
from brand import (LOGO_MAX_WIDTH_IN, apply_brand, load_brand,  # noqa: E402
                   logo_on_page, validate_brand)  # client VI (v1.31.0)
from i18n import RISK_LEVELS, chrome, deck_languages, resolve_lang, validate_slots  # noqa: E402  (bilingual, v1.49.0)

ROOT = Path(__file__).resolve().parent.parent
EMU_W, EMU_H = Inches(13.333), Inches(7.5)
MARGIN = Inches(0.92)


def C(hexstr):
    return RGBColor.from_string(hexstr.replace('#', '').upper())


def load_json(p):
    return json.loads(Path(p).read_text(encoding='utf-8'))


def num(v):
    """Chart number as the reader sees it: :g compactness, but the minus
    is the full-width − — the deck-wide canonical form (METHOD「数字格式」,
    lint check_number_format). Bare :g emits an ASCII hyphen, which used
    to mix with the dumbbell/waterfall delta labels' − on one page."""
    return f"{v:g}".replace('-', '−')


def _next_month(d):
    """First day of the month after d (month-aligned gantt scale)."""
    return date(d.year + (d.month == 12), d.month % 12 + 1, 1)


def _month_end(d):
    return _next_month(d) - timedelta(days=1)


def set_run(run, text, size, bold, color, font, ea_font=None, spc=None):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = font
    f.color.rgb = C(color)
    if spc:  # letter spacing, in points (rPr spc is 1/100 pt)
        run._r.get_or_add_rPr().set('spc', str(int(spc * 100)))
    if ea_font:
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn('a:ea'))
        if ea is None:
            ea = rPr.makeelement(qn('a:ea'), {})
            rPr.append(ea)
        ea.set('typeface', ea_font)


def add_text(slide, x, y, w, h, lines, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             space_after=6, line_spacing=1.0):
    """lines: list of dicts {text,size,bold,color,font,ea,space_before}"""
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ln.get('align', align)
        p.space_after = Pt(ln.get('space_after', space_after))
        if ln.get('space_before'):
            p.space_before = Pt(ln['space_before'])
        p.line_spacing = ln.get('line_spacing', line_spacing)
        if ln.get('runs'):
            for rn in ln['runs']:
                set_run(p.add_run(), rn['text'], rn.get('size', ln['size']),
                        rn.get('bold', ln.get('bold', False)),
                        rn.get('color', ln['color']), rn.get('font', ln['font']),
                        rn.get('ea', ln.get('ea')), rn.get('spc', ln.get('spc')))
        else:
            set_run(p.add_run(), ln['text'], ln['size'], ln.get('bold', False),
                    ln['color'], ln['font'], ln.get('ea'), ln.get('spc'))
    return box


def add_rect(slide, x, y, w, h, fill, line=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = C(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = C(line)
        sp.line.width = Pt(0.75)
    sp.shadow.inherit = False
    return sp


def _no_shadow(shape):
    """Kill the theme drop shadow LibreOffice puts on plain rectangles
    (shadow.inherit=False is not enough there) — annotation knockout
    chips must read as flat page-bg, never as floating cards."""
    spPr = shape._element.spPr
    for el in spPr.findall(qn('a:effectLst')):
        spPr.remove(el)
    spPr.append(parse_xml(f'<a:effectLst {nsdecls("a")}/>'))
    style = shape._element.find(qn('p:style'))
    if style is not None:
        ref = style.find(qn('a:effectRef'))
        if ref is not None:
            ref.set('idx', '0')
    return shape


def set_fill_alpha(shape, opacity_pct):
    """Set a solid fill's opacity (0-100) via a:alpha — python-pptx has no API
    for fill transparency; used for image overlays / blended backgrounds."""
    solidFill = shape._element.spPr.find(qn('a:solidFill'))
    if solidFill is None:
        return
    clr = solidFill.find(qn('a:srgbClr'))
    if clr is None:
        return
    clr.append(clr.makeelement(qn('a:alpha'),
                               {'val': str(int(opacity_pct * 1000))}))


def set_gradient_overlay(shape, top_opacity, bottom_opacity, color='000000'):
    """Vertical black gradient (light at top, dark at bottom) — the cinematic
    scrim behind bottom-anchored titles; replaces the shape's flat fill."""
    spPr = shape._element.spPr
    for tag in ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill',
                'a:pattFill', 'a:grpFill'):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    grad = parse_xml(
        f'<a:gradFill {nsdecls("a")} rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{color}">'
        f'<a:alpha val="{int(top_opacity * 1000)}"/></a:srgbClr></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{color}">'
        f'<a:alpha val="{int(bottom_opacity * 1000)}"/></a:srgbClr></a:gs>'
        f'</a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>')
    ln = spPr.find(qn('a:ln'))
    if ln is not None:
        ln.addprevious(grad)
    else:
        spPr.append(grad)


ICON_DIR = Path(__file__).resolve().parent.parent / 'icons'


def icon_png(name, hex_color):
    """Render a bundled stroke icon (MIT-licensed) in one flat style color.
    Icons are pictograms, not text: they ship as high-res PNGs tinted in a
    single token color — never multicolor, never emoji-style fills."""
    import hashlib, tempfile
    src = ICON_DIR / f'{name}.svg'
    if not src.exists():
        return None
    text = src.read_text(encoding='utf-8').replace('currentColor', f'#{hex_color}')
    key = hashlib.md5((name + hex_color).encode()).hexdigest()[:12]
    png = Path(tempfile.gettempdir()) / f'ud-icon-{key}.png'
    if not png.exists():
        try:
            import cairosvg
            cairosvg.svg2png(bytestring=text.encode('utf-8'), write_to=str(png),
                             output_width=480)
        except Exception:
            return None
    return png


def load_chart_csv(path):
    """A chart's data may live in a CSV instead of inline JSON:
    header row = [category column, series names...], one row per
    category. Returns (categories, series) in deck.json chart shape."""
    import csv
    rows = [r for r in csv.reader(open(path, encoding='utf-8-sig')) if any(c.strip() for c in r)]
    header, body = rows[0], rows[1:]
    cats = [r[0] for r in body]
    series = [{'name': header[i],
               'values': [float(r[i].replace(',', '').replace('%', '')) for r in body]}
              for i in range(1, len(header))]
    return cats, series


def render_svg_figure(svg_path, style):
    """Substitute style tokens ({{ACCENT}} etc.) into an SVG, render a PNG
    fallback via cairosvg, and return (png_path, substituted_svg_bytes).
    Returns (None, None) when rendering is unavailable."""
    import hashlib, tempfile
    src = Path(svg_path)
    text = src.read_text(encoding='utf-8')
    tokens = {'BG': style['bg'], 'INK': style['ink'], 'MUTED': style['muted'],
              'ACCENT': style['accent'], 'ACCENT2': style.get('accent2', style['accent']),
              'SURFACE': style['surface'],
              'SURFACE2': style.get('surface2', style['surface']),
              'LINE': style['line'],
              'FONT': style['body_font'], 'TITLE_FONT': style['title_font']}
    for k, v in tokens.items():
        text = text.replace('{{' + k + '}}', v)
    blob = text.encode('utf-8')
    key = hashlib.md5(blob).hexdigest()[:12]
    png = Path(tempfile.gettempdir()) / f'ud-figure-{key}.png'
    if not png.exists():
        try:
            import cairosvg
            cairosvg.svg2png(bytestring=blob, write_to=str(png), output_width=2200)
        except Exception:
            return None, None
    return png, blob


def embed_svg(pic, slide, svg_blob):
    """Attach the SVG as the picture's vector source (a:extLst/asvg:svgBlip,
    the way PowerPoint itself stores SVG pictures). Renderers that ignore
    the extension show the PNG fallback; PowerPoint shows the vector and
    can convert it to editable shapes."""
    from lxml import etree
    from pptx.parts.image import ImagePart
    from pptx.opc.packuri import PackURI
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    pkg = slide.part.package
    existing = {str(p.partname) for p in pkg.iter_parts()}
    i = 1
    while f'/ppt/media/image{i}.svg' in existing:
        i += 1
    part = ImagePart(PackURI(f'/ppt/media/image{i}.svg'),
                     'image/svg+xml', pkg, svg_blob)
    rId = slide.part.relate_to(part, RT.IMAGE)
    blip = pic._element.find('.//' + qn('a:blip'))
    extLst = etree.SubElement(blip, qn('a:extLst'))
    ext = etree.SubElement(extLst, qn('a:ext'))
    ext.set('uri', '{96DAC541-7B7A-43D3-8B79-37D537BDFACC}')
    svgBlip = etree.SubElement(
        ext, '{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
    svgBlip.set(qn('r:embed'), rId)


def set_alt(pic, text):
    """Alt text on pictures — accessibility baseline (screen readers, EAA era)."""
    if pic is not None and text:
        pic._element.nvPicPr.cNvPr.set('descr', text)


_PIC_MASKS = {'circle': MSO_SHAPE.OVAL, 'teardrop': MSO_SHAPE.TEAR,
              'wedge': MSO_SHAPE.ISOSCELES_TRIANGLE, 'arc': MSO_SHAPE.BLOCK_ARC,
              'wave': MSO_SHAPE.WAVE, 'moon': MSO_SHAPE.MOON}


def pic_fill_shape(slide, img_path, mask, x, y, w, h, rot=0, alt=''):
    """A photo living inside a free shape instead of a rectangle — the
    constructivist hard-cut collage move. The image becomes the shape's
    blipFill (cover-cropped via srcRect), so in PowerPoint it stays a
    native shape whose picture fill the user can swap. No blending, no
    shadow: a hard edge, on purpose."""
    from PIL import Image as _Im
    shp = slide.shapes.add_shape(_PIC_MASKS.get(mask, MSO_SHAPE.OVAL), x, y, w, h)
    shp.shadow.inherit = False
    shp.line.fill.background()
    iw, ih = _Im.open(img_path).size
    sa, ia = (w / h), (iw / ih)
    l = r = t = b = 0
    if ia > sa:
        c = int((1 - sa / ia) / 2 * 100000)
        l = r = c
    elif ia < sa:
        c = int((1 - ia / sa) / 2 * 100000)
        t = b = c
    src = f'<a:srcRect l="{l}" t="{t}" r="{r}" b="{b}"/>' if (l or t) else ''
    _part, rId = slide.part.get_or_add_image_part(str(img_path))
    blip = parse_xml(
        f'<a:blipFill {nsdecls("a", "r")}><a:blip r:embed="{rId}"/>{src}'
        f'<a:stretch><a:fillRect/></a:stretch></a:blipFill>')
    spPr = shp._element.spPr
    ln = spPr.find(qn('a:ln'))
    if ln is not None:
        ln.addprevious(blip)
    else:
        spPr.append(blip)
    if rot:
        shp.rotation = rot
    if alt:
        shp._element.nvSpPr.cNvPr.set('descr', alt)
    return shp


def cover_crop(pic, iw, ih, slot_w, slot_h):
    """Cover-fit a placed picture into its slot by cropping, never by
    stretching: the overflow axis is trimmed evenly from both sides, so
    the subject must live near the center (METHOD「配图方向」safe zone).
    slot_w/slot_h in inches (any common unit works — only the aspect
    is read)."""
    target, r = slot_w / slot_h, iw / ih
    if r > target:  # too wide: crop left/right
        crop = (1 - target / r) / 2
        pic.crop_left = crop
        pic.crop_right = crop
    elif r < target:  # too tall: crop top/bottom
        crop = (1 - r / target) / 2
        pic.crop_top = crop
        pic.crop_bottom = crop


def duotone_path(src, ink_hex, bg_hex):
    """Map a photo's luminance onto the style's ink->bg ramp (Sander's
    recolor-to-palette trick), cached in /tmp by content key. The map
    runs on luminance, not per channel: per-channel point() on a
    neutral ramp (ink 111111 -> bg FFFFFF) is near-identity and the
    "duotone" kept the photo's colors (v1.38.0 fix). On a dark-ground
    style ink is the light token, so the ramp inverts the photo —
    lint warns; see METHOD「配图方向」."""
    import hashlib, tempfile
    from PIL import Image as PILImage
    src = Path(src)
    key = hashlib.md5(f'{src}|{ink_hex}|{bg_hex}|{src.stat().st_mtime}|lum'
                      .encode()).hexdigest()[:12]
    out = Path(tempfile.gettempdir()) / f'ud-duotone-{key}.jpg'
    if out.exists():
        return out
    ik = [int(ink_hex[i:i + 2], 16) for i in (0, 2, 4)]
    bgc = [int(bg_hex[i:i + 2], 16) for i in (0, 2, 4)]
    gray = PILImage.open(src).convert('L')
    chans = [gray.point([round(ik[c] + (bgc[c] - ik[c]) * v / 255)
                         for v in range(256)]) for c in range(3)]
    PILImage.merge('RGB', chans).save(out, quality=88)
    return out


def mono_logo_path(src, hex_color):
    """One logo, one flat token color — the logo-wall treatment. A wall
    of client logos in their brand colors is a color riot that fights
    the style; every serious deck grays them to one weight. The mask is
    the logo's own darkness: transparent files keep their alpha shape
    (white details inside a mark knock out to the page), opaque files
    have their ground read from the corners and dropped (white-ground
    and reversed dark-ground files both work), then the mask is
    normalized so a pale brand color and a black one land at the same
    visual weight, trimmed of file padding, and tinted. SVG logos
    rasterize first — the vector original would reintroduce its
    colors, so only the mono PNG embeds. Returns (path, aspect) or
    (None, None) when the file cannot be read (caller falls back to
    the wordmark)."""
    import hashlib, io, tempfile
    from PIL import Image as PILImage, ImageChops, ImageStat
    src = Path(src)
    try:
        blob = src.read_bytes()
    except OSError:
        return None, None
    key = hashlib.md5(blob + hex_color.encode()).hexdigest()[:12]
    out = Path(tempfile.gettempdir()) / f'ud-logo-mono-{key}.png'
    if out.exists():
        with PILImage.open(out) as im:
            return out, im.width / im.height
    try:
        if src.suffix.lower() == '.svg':
            import cairosvg
            blob = cairosvg.svg2png(bytestring=blob, output_width=1200)
        im = PILImage.open(io.BytesIO(blob)).convert('RGBA')
    except Exception:
        return None, None
    alpha = im.getchannel('A')
    lum = im.convert('RGB').convert('L')
    if alpha.getextrema()[0] < 250:  # transparent ground: alpha is shape
        solid = alpha.point(lambda v: 255 if v > 128 else 0)
        mean_lum = (ImageStat.Stat(lum, mask=solid).mean[0]
                    if solid.getbbox() else 0)
        # a white-on-transparent (reversed) mark reads by its lightness,
        # everything else by its darkness — white details knock out
        base = lum if mean_lum > 200 else lum.point(lambda v: 255 - v)
        mask = ImageChops.multiply(alpha, base)
        floor = 0
    else:  # opaque: the corners are the ground, drop it
        w, h = lum.size
        corners = [lum.getpixel(p) for p in
                   ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))]
        light_ground = sum(corners) / 4 > 128
        mask = lum.point(lambda v: 255 - v) if light_ground else lum
        hist = mask.histogram()
        half, seen, floor = w * h / 2, 0, 0
        for v, n in enumerate(hist):  # median = the ground's own level
            seen += n
            if seen >= half:
                floor = v
                break
    hist = mask.histogram()
    total = sum(hist)
    seen, peak = 0, 255
    for v in range(255, -1, -1):  # robust peak, JPEG noise stays under it
        seen += hist[v]
        if seen >= total * 0.001:
            peak = v
            break
    if peak <= floor + 16:  # no readable mark (blank / flat file)
        return None, None
    span = peak - floor
    mask = mask.point(lambda v: 0 if v <= floor else
                      min(255, round((v - floor) * 255 / span)))
    bbox = mask.getbbox()
    if not bbox:
        return None, None
    mask = mask.crop(bbox)
    rgb = tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    tinted = PILImage.new('RGBA', mask.size, rgb + (0,))
    tinted.putalpha(mask)
    tinted.save(out)
    return out, mask.width / mask.height


class Deck:
    def __init__(self, deck, style, motion_cfg=None, brand=None, proj=None):
        self.d = deck
        self.s = style
        self.brand = brand or {}
        self.proj = Path(proj) if proj else Path(deck.get('_base', '.'))
        self._logo_cache = {}
        self.meta = deck.get('meta', {})
        self.lang = deck.get('_lang', 'zh')  # engine chrome language
        self.prs = Presentation()
        self.prs.slide_width = EMU_W
        self.prs.slide_height = EMU_H
        self.blank = self.prs.slide_layouts[6]
        self.page = 0
        self.motion_cfg = motion_cfg or {'enabled': False}
        self.motion_on = bool(self.motion_cfg.get('enabled'))
        self.all_steps = []      # per-slide animation steps, aligned with slides
        self.cur_steps = None
        # internal navigation (v1.47.0): resolved up front through the
        # same function lint gates with; link runs are collected while
        # pages render and wired after the last slide exists (a target
        # slide may not be built yet when its link is drawn)
        self._nav = _nav_targets(deck)[0]
        self._pending_links = []  # (source slide, run element, target idx)
        self._cur_idx = 0
        self._theme_link_colors()

    def _theme_link_colors(self):
        """Point the theme's hyperlink colors at style tokens (hlink =
        ink, followed = muted). Runs carry explicit token colors, but
        some renderers (LibreOffice) paint links with the theme hlink
        color anyway — the default template's blue would break the
        palette on every linked agenda row."""
        from lxml import etree
        master = self.prs.slide_masters[0]
        theme = master.part.rels.part_with_reltype(_RT.THEME)
        root = etree.fromstring(theme.blob)
        scheme = root.find(
            f"{qn('a:themeElements')}/{qn('a:clrScheme')}")
        for tag, token in (('a:hlink', 'ink'), ('a:folHlink', 'muted')):
            el = scheme.find(qn(tag))
            if el is None:
                continue
            for child in list(el):
                el.remove(child)
            clr = parse_xml(
                f'<a:srgbClr {nsdecls("a")} val="{self.s[token]}"/>')
            el.append(clr)
        theme._blob = etree.tostring(root, xml_declaration=True,
                                     encoding='UTF-8', standalone=True)

    # ---------- motion ----------
    def anim_step(self, *targets, effect=None, dur=None, delay=None):
        """Register one entrance-animation step for the current slide.
        targets: shapes, or (shape, (para_start, para_end)) for text ranges."""
        if not self.motion_on or self.cur_steps is None:
            return
        tlist = []
        for t in targets:
            if isinstance(t, tuple):
                shape, rng = t
                tlist.append((shape.shape_id, rng))
            else:
                tlist.append((t.shape_id, None))
        if tlist:
            self.cur_steps.append({'targets': tlist, 'effect': effect,
                                   'dur': dur, 'delay': delay})

    @staticmethod
    def _para_groups(bullets, has_heading=False):
        """Paragraph (start, end) group per bullet (bullet + its detail line)."""
        groups = []
        idx = 1 if has_heading else 0
        pending_head = 0 if has_heading else None
        for b in bullets:
            if isinstance(b, str):
                b = {'text': b}
            st = idx
            en = idx + (1 if b.get('detail') else 0)
            idx = en + 1
            if pending_head is not None:
                st = pending_head
                pending_head = None
            groups.append((st, en))
        if pending_head is not None:
            groups.append((0, 0))
        return groups

    def _inject_motion(self):
        trans = transition_xml(self.motion_cfg)
        for slide, steps in zip(self.prs.slides, self.all_steps):
            timing = timing_xml(steps, self.motion_cfg)
            if not trans and not timing:
                continue
            sld = slide._element
            idx = 0
            for i, child in enumerate(sld):
                if child.tag in (qn('p:cSld'), qn('p:clrMapOvr')):
                    idx = i + 1
            if trans:
                sld.insert(idx, parse_xml(trans))
                idx += 1
            if timing:
                sld.insert(idx, parse_xml(timing))

    # ---------- shared chrome ----------
    def new_slide(self, bg=None):
        slide = self.prs.slides.add_slide(self.blank)
        add_rect(slide, 0, 0, EMU_W, EMU_H, bg or self.s['bg'])
        self.page += 1
        self.cur_slide = slide
        self.cur_steps = []
        self.all_steps.append(self.cur_steps)
        return slide

    def page_bg(self, item):
        """Per-page tone within one palette: default the style bg;
        "tone": "surface" rests the page on the style's own surface tint —
        a quieter page without leaving the deck's color system. Dark
        styles carry an elevation ladder (bg < surface < surface2,
        v1.36.0): their appendix pages (divider + backup) rest on
        surface by default, so the back matter reads one step raised
        from the talk without leaving the palette; light styles have
        no surface2 and their appendix stays on bg. The tone is
        recorded so panels can step one rung up from the page."""
        raised = bool(self.s.get('surface2')) and (
            item.get('layout') == 'appendix' or bool(item.get('appendix')))
        self._tone = 'surface' if (item.get('tone') == 'surface'
                                   or raised) else None
        return self.s.get('surface', self.s['bg']) if self._tone else self.s['bg']

    def panel_fill(self):
        """Fill for a panel resting on the current page: one elevation
        rung up from the ground (bg page -> surface, surface page ->
        surface2). Light styles have no surface2, so a panel on a
        surface page falls back down to bg — the pre-v1.36.0 inversion,
        unchanged. surface2 hosts ink/accent text only; muted small
        text stays on bg/surface (lint gates ink/accent on surface2)."""
        if getattr(self, '_tone', None):
            return self.s.get('surface2', self.s['bg'])
        return self.s.get('surface', 'F2F2F2')

    def _panel_text(self):
        """Small text on a panel_fill() panel: muted, except on
        surface2 where muted can dip under 4.5 (stage-black 3.85,
        violet-night 4.25) — there the label takes ink."""
        if getattr(self, '_tone', None) and self.s.get('surface2'):
            return self.s['ink']
        return self.s['muted']

    def _link_box(self, box, target_idx, para=None):
        """Queue every run of a text box (or one paragraph of it) as an
        internal hyperlink to slide target_idx. The runs keep their
        token colors and no underline — navigation chrome must not
        import the theme's hyperlink blue into the palette."""
        if target_idx is None:
            return
        paras = box.text_frame.paragraphs
        if para is not None:
            paras = [paras[para]]
        for p in paras:
            for run in p.runs:
                self._pending_links.append(
                    (self.cur_slide, run._r, target_idx))

    def _apply_links(self):
        """Wire queued runs to their target slides: a slide relationship
        plus <a:hlinkClick action="ppaction://hlinksldjump"> — the
        native PowerPoint jump, editable like everything else here."""
        for src, r_el, target_idx in self._pending_links:
            target = self.prs.slides[target_idx]
            r_id = src.part.relate_to(target.part, _RT.SLIDE)
            r_pr = r_el.get_or_add_rPr()
            r_pr.set('u', 'none')
            old = r_pr.find(qn('a:hlinkClick'))
            if old is not None:
                r_pr.remove(old)
            r_pr.append(parse_xml(
                f'<a:hlinkClick {nsdecls("a", "r")} r:id="{r_id}" '
                f'action="ppaction://hlinksldjump"/>'))

    def footer(self, slide, dark_bg=False):
        ink = self.s['bg'] if dark_bg else self.s['muted']
        left = self.meta.get('short_title') or self.meta.get('title', '')
        # appendix content pages are numbered A-1, A-2… (not arabic) —
        # the appendix is a separate sequence, like a book's back matter
        right = getattr(self, '_cur_appendix', None) or f"{self.page}"
        add_text(slide, MARGIN, Inches(7.08), Inches(8.5), Inches(0.3),
                 [{'text': left, 'size': 9, 'color': ink, 'font': self.s['body_font'],
                   'ea': self.s.get('ea_font')}])
        ref = getattr(self, '_cur_see_ref', None)
        nav_text = nav_target = None
        if ref:
            # body → appendix pointer, small muted text in the footer row:
            # "详见附录 A-2" — a real hyperlink (v1.47.0), the reader
            # clicks straight to the backup instead of flipping
            nav_text = chrome(self.lang, 'see_appendix', ref=ref)
            nav_target = self._nav['appendix'].get(ref)
        elif getattr(self, '_cur_appendix', None):
            # appendix page: the way back sits in the same footer slot —
            # to the first body page that referred here, else to the
            # appendix divider's directory
            back = self._nav['referrer'].get(self._cur_appendix)
            if back is not None:
                nav_text = chrome(self.lang, 'back_to_page', n=back + 1)
                nav_target = back
            elif self._nav['divider'] is not None:
                nav_text = chrome(self.lang, 'back_to_index')
                nav_target = self._nav['divider']
        if nav_text:
            box = add_text(slide, Inches(9.55), Inches(7.08), Inches(2.2),
                           Inches(0.3),
                           [{'text': nav_text, 'size': 9, 'color': ink,
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font'),
                             'align': PP_ALIGN.RIGHT}],
                           align=PP_ALIGN.RIGHT)
            self._link_box(box, nav_target)
        add_text(slide, Inches(11.9), Inches(7.08), Inches(0.5), Inches(0.3),
                 [{'text': right, 'size': 9, 'color': ink, 'font': self.s['body_font'],
                   'ea': self.s.get('ea_font'), 'align': PP_ALIGN.RIGHT}],
                 align=PP_ALIGN.RIGHT)

    def header(self, slide, title, kicker=None):
        y = Inches(0.62)
        if self.s.get('header_rule', True):
            add_rect(slide, MARGIN, y + Inches(0.06), Inches(0.5), Inches(0.055), self.s['accent'])
        lines = []
        if kicker:
            lines.append({'text': kicker, 'size': 11, 'bold': True, 'color': self.s['accent'],
                          'font': self.s['body_font'], 'ea': self.s.get('ea_font'), 'space_after': 4})
        lines.append({'text': title, 'size': self.s.get('title_size', 27),
                      'bold': self.s.get('title_bold', True),
                      'color': self.s['ink'], 'font': self.s['title_font'],
                      'ea': self.s.get('ea_font'), 'line_spacing': 1.04})
        box = add_text(slide, MARGIN, y + Inches(0.18), Inches(11.5), Inches(1.15), lines)
        self.anim_step(box, dur=0.5, delay=0.1)
        return Inches(2.0)

    def notes(self, slide, item):
        note = item.get('note')
        if isinstance(note, dict):
            # Structured speaker contract (the presenter-mode contract):
            # purpose / points / transition / planned seconds. The
            # duration budget feeds back into page count and density.
            parts = []
            if note.get('purpose'):
                parts.append(chrome(self.lang, 'note_purpose')
                             + note['purpose'])
            parts += [f"· {p}" for p in note.get('points', [])]
            if note.get('transition'):
                parts.append(chrome(self.lang, 'note_transition')
                             + note['transition'])
            if note.get('seconds'):
                parts.append(chrome(self.lang, 'note_seconds',
                                    n=note['seconds']))
            note = '\n'.join(parts)
        if note:
            slide.notes_slide.notes_text_frame.text = note

    # ---------- layouts ----------
    def dfont(self):
        """The display face: an optional third family (style token
        display_font) reserved for cover titles, statement giants and KPI
        numerals. Falls back to the title font — most styles stay at two
        families; the ≤3 gate only bites when a style actually declares
        a third."""
        return self.s.get('display_font') or self.s['title_font']

    def lay_cover(self, item):
        """Cover. The style token `cover` picks the ground (full color
        field / band / plain / split accent panel); the slide's optional
        `variant` picks the composition on that ground (v1.43.0):
        default (title block mid-page), `giant` (oversized title anchored
        low, kicker alone at the top — short titles only), `quiet`
        (small title, most of the page left empty), `image` (photo panel
        down the right edge, title on the style ground at left; the
        photo replaces the split accent panel and the band). Variants
        never change the ground, so a style's break conditions (no light
        page, no gradient…) hold under every variant."""
        st = self.s
        mode = st.get('cover', 'band')
        variant = item.get('variant')
        slide = self.new_slide(st.get('cover_bg', st['accent']) if mode == 'full' else st['bg'])
        ink = st.get('cover_ink', st['bg']) if mode == 'full' else st['ink']
        sub = st.get('cover_ink', st['bg']) if mode == 'full' else st['muted']
        if variant == 'image':
            # photo panel, full height at the right edge (5.33" wide);
            # cover-crop, never stretch; duotone maps onto ink->bg like
            # image-full. Missing file = panel placeholder (lint P0s it).
            img_path = Path(item.get('image', ''))
            if not img_path.is_absolute():
                img_path = Path(self.d.get('_base', '.')) / img_path
            if item.get('image') and img_path.exists():
                if item.get('duotone'):
                    img_path = duotone_path(img_path, st['ink'], st['bg'])
                from PIL import Image as _PILImage
                iw, ih = _PILImage.open(img_path).size
                pic = slide.shapes.add_picture(str(img_path), Inches(8.0), 0,
                                               Inches(5.333), EMU_H)
                cover_crop(pic, iw, ih, 5.333, 7.5)
                set_alt(pic, item.get('caption') or item.get('title', ''))
                self.anim_step(pic, effect='fade', dur=0.7, delay=0.1)
            else:
                add_rect(slide, Inches(8.0), 0, Inches(5.333), EMU_H,
                         self.panel_fill())
        elif mode == 'band':
            add_rect(slide, 0, Inches(5.9), EMU_W, Inches(0.09), st['accent'])
        elif mode == 'split':
            add_rect(slide, Inches(8.4), 0, Inches(4.933), EMU_H, st['accent'])
        meta = ' · '.join(x for x in [item.get('speaker') or self.meta.get('speaker'),
                                      item.get('org') or self.meta.get('org'),
                                      item.get('date') or self.meta.get('date')] if x)
        # full ground: kicker takes the cover ink (bg is the page
        # ground, which on dark-ground styles is near-black on the
        # cover field — invisible)
        kicker_color = st['accent'] if mode != 'full' else ink
        title_font = st.get('display_font') or st['title_font']
        if variant == 'giant':
            if item.get('kicker'):
                add_text(slide, MARGIN, Inches(0.72), Inches(10), Inches(0.4),
                         [{'text': item['kicker'], 'size': 13, 'bold': True,
                           'color': kicker_color, 'font': st['body_font'],
                           'ea': st.get('ea_font'), 'spc': 2.5}])
            size = min(round(st.get('cover_size', 44) * 1.45), 68)
            lines = [{'text': item['title'], 'size': size, 'bold': True,
                      'color': ink, 'font': title_font, 'ea': st.get('ea_font'),
                      'line_spacing': 1.04, 'space_after': 14}]
            if item.get('subtitle'):
                lines.append({'text': item['subtitle'], 'size': 16, 'color': sub,
                              'font': st['body_font'], 'ea': st.get('ea_font'),
                              'line_spacing': 1.25})
            box = add_text(slide, MARGIN, Inches(3.05),
                           Inches(7.2 if mode == 'split' else 11.49),
                           Inches(3.1), lines)
            self.anim_step(box, effect='rise', dur=0.65, delay=0.15)
            meta_y = 6.55
        elif variant == 'quiet':
            add_rect(slide, MARGIN, Inches(2.42), Inches(0.5), Inches(0.055),
                     ink if mode == 'full' else st['accent'])
            lines = []
            if item.get('kicker'):
                lines.append({'text': item['kicker'], 'size': 12, 'bold': True,
                              'color': kicker_color, 'font': st['body_font'],
                              'ea': st.get('ea_font'), 'spc': 2.5,
                              'space_after': 12})
            lines.append({'text': item['title'], 'size': 27, 'bold': True,
                          'color': ink, 'font': title_font,
                          'ea': st.get('ea_font'), 'line_spacing': 1.15,
                          'space_after': 12})
            if item.get('subtitle'):
                lines.append({'text': item['subtitle'], 'size': 14.5,
                              'color': sub, 'font': st['body_font'],
                              'ea': st.get('ea_font'), 'line_spacing': 1.3})
            box = add_text(slide, MARGIN, Inches(2.62),
                           Inches(7.2 if mode == 'split' else 8.6),
                           Inches(2.2), lines)
            self.anim_step(box, effect='fade', dur=0.6, delay=0.15)
            meta_y = 6.55
        else:
            lines = []
            if item.get('kicker'):
                lines.append({'text': item['kicker'], 'size': 13, 'bold': True,
                              'color': kicker_color,
                              'font': st['body_font'], 'ea': st.get('ea_font'),
                              'spc': 2.5, 'space_after': 14})
            lines.append({'text': item['title'], 'size': st.get('cover_size', 44), 'bold': True,
                          'color': ink, 'font': title_font, 'ea': st.get('ea_font'),
                          'line_spacing': 1.05, 'space_after': 16})
            if item.get('subtitle'):
                lines.append({'text': item['subtitle'], 'size': 17, 'color': sub,
                              'font': st['body_font'], 'ea': st.get('ea_font'), 'line_spacing': 1.25})
            width = 6.9 if variant == 'image' else (7.2 if mode == 'split' else 10.6)
            box = add_text(slide, MARGIN, Inches(2.15), Inches(width),
                           Inches(2.9), lines)
            self.anim_step(box, effect='rise', dur=0.65, delay=0.15)
            meta_y = 6.35
        if meta:
            mbox = add_text(slide, MARGIN, Inches(meta_y),
                            Inches(6.9 if variant == 'image' else 9), Inches(0.4),
                            [{'text': meta, 'size': 12, 'color': sub, 'font': st['body_font'],
                              'ea': st.get('ea_font')}])
            self.anim_step(mbox, effect='fade', dur=0.5, delay=0.3)
        self.notes(slide, item)

    def lay_section(self, item):
        """Section divider on the style's section ground. Variants
        (v1.43.0): default (kicker + 40pt title mid-page), `giant`
        (54pt title anchored low, kicker alone at the top — mirrors the
        giant cover so a deck can rhyme its dividers), `quiet` (24pt
        title under a short rule, the rest of the field empty). The
        ground never changes with the variant."""
        st = self.s
        variant = item.get('variant')
        slide = self.new_slide(st.get('section_bg', st['ink']))
        ink = st.get('section_ink', st['bg'])
        # accent kicker/rule on the section ground: some styles pair an
        # accent that cannot read on their section_bg (fuchsia-olive
        # A4133C on olive 5F6B2F is 1.33:1, deep-teal accent == section
        # ground) — fall back to the section ink, mirroring the cover's
        # full-ground kicker rule.
        accent_on = (st['accent']
                     if _contrast(st['accent'],
                                  st.get('section_bg', st['ink'])) >= 3.0
                     else ink)
        if variant == 'giant':
            if item.get('kicker'):
                add_text(slide, MARGIN, Inches(0.72), Inches(10), Inches(0.4),
                         [{'text': item['kicker'], 'size': 15, 'bold': True,
                           'color': accent_on, 'font': st['body_font'],
                           'ea': st.get('ea_font'), 'spc': 2.5}])
            lines = [{'text': item['title'], 'size': 54, 'bold': True,
                      'color': ink, 'font': st['title_font'],
                      'ea': st.get('ea_font'), 'line_spacing': 1.06}]
            if item.get('subtitle'):
                lines.append({'text': item['subtitle'], 'size': 15,
                              'color': ink, 'font': st['body_font'],
                              'ea': st.get('ea_font'), 'space_before': 14})
            box = add_text(slide, MARGIN, Inches(4.35), Inches(11.49),
                           Inches(2.4), lines)
            self.anim_step(box, effect='rise', dur=0.6, delay=0.1)
            self.notes(slide, item)
            return
        if variant == 'quiet':
            add_rect(slide, MARGIN, Inches(3.02), Inches(0.5), Inches(0.055),
                     accent_on)
            lines = []
            if item.get('kicker'):
                lines.append({'text': item['kicker'], 'size': 13, 'bold': True,
                              'color': accent_on, 'font': st['body_font'],
                              'ea': st.get('ea_font'), 'spc': 2.5,
                              'space_after': 10})
            lines.append({'text': item['title'], 'size': 24, 'bold': True,
                          'color': ink, 'font': st['title_font'],
                          'ea': st.get('ea_font'), 'line_spacing': 1.15})
            if item.get('subtitle'):
                lines.append({'text': item['subtitle'], 'size': 14,
                              'color': ink, 'font': st['body_font'],
                              'ea': st.get('ea_font'), 'space_before': 10})
            box = add_text(slide, MARGIN, Inches(3.22), Inches(8.6),
                           Inches(1.8), lines)
            self.anim_step(box, effect='fade', dur=0.6, delay=0.1)
            self.notes(slide, item)
            return
        lines = []
        if item.get('kicker'):
            lines.append({'text': item['kicker'], 'size': 15, 'bold': True, 'color': accent_on,
                          'font': st['body_font'], 'ea': st.get('ea_font'), 'space_after': 12})
        lines.append({'text': item['title'], 'size': 40, 'bold': True, 'color': ink,
                      'font': st['title_font'], 'ea': st.get('ea_font'), 'line_spacing': 1.1})
        if item.get('subtitle'):
            lines.append({'text': item['subtitle'], 'size': 15, 'color': ink,
                          'font': st['body_font'], 'ea': st.get('ea_font'), 'space_before': 10})
        box = add_text(slide, MARGIN, Inches(2.9), Inches(11.5), Inches(1.8), lines)
        self.anim_step(box, effect='rise', dur=0.6, delay=0.1)
        self.notes(slide, item)

    def lay_agenda(self, item):
        """Agenda. Variants (v1.43.0): default single numbered column
        (icon rows when items carry icons), `columns` (two numbered
        columns split by a hairline — 5-7 items stop reading as a tall
        thin list), `giant` (oversized rows with hairlines between,
        at most 4 items — a short agenda that carries the page).
        Numbering is continuous across columns; icons stay a default-
        variant feature (two systems would fight at giant size too).
        Items link to their chapter when they carry a "target" (target
        slide title or page number) or match a section title exactly —
        resolved by lint.nav_targets, gated there (v1.47.0)."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'])
        items = item.get('items', [])
        variant = item.get('variant')
        if variant in ('columns', 'giant'):
            texts = [t['text'] if isinstance(t, dict) else t for t in items]
            if variant == 'giant':
                for i, t in enumerate(texts):
                    ry = y + Inches(0.35) + Inches(1.02 * i)
                    if i:
                        add_rect(slide, MARGIN, ry - Inches(0.22),
                                 Inches(11.49), Pt(0.9),
                                 self.s.get('line', 'D9D9D9'))
                    box = add_text(slide, MARGIN, ry, Inches(11.49),
                                   Inches(0.62),
                                   [{'runs': [
                                       {'text': f"{i + 1:02d}   ",
                                        'color': self.s['accent'],
                                        'bold': True},
                                       {'text': t, 'color': self.s['ink']}],
                                     'size': 25, 'color': self.s['ink'],
                                     'font': self.s['body_font'],
                                     'ea': self.s.get('ea_font')}])
                    self._link_box(
                        box, self._nav['agenda'].get((self._cur_idx, i)))
                    self.anim_step(box, dur=0.4)
            else:
                half = (len(texts) + 1) // 2
                for col, chunk in enumerate((texts[:half], texts[half:])):
                    x = MARGIN + col * Inches(6.05)
                    lines = [{'runs': [
                        {'text': f"{col * half + i + 1:02d}   ",
                         'color': self.s['accent'], 'bold': True},
                        {'text': t, 'color': self.s['ink']}],
                        'size': 17, 'color': self.s['ink'],
                        'font': self.s['body_font'],
                        'ea': self.s.get('ea_font'), 'space_after': 17}
                        for i, t in enumerate(chunk)]
                    box = add_text(slide, x, y + Inches(0.35), Inches(5.45),
                                   Inches(3.6), lines)
                    for i in range(len(chunk)):
                        self._link_box(box, self._nav['agenda'].get(
                            (self._cur_idx, col * half + i)), para=i)
                        self.anim_step((box, (i, i)))
                div = add_rect(slide, Inches(6.66), y + Inches(0.42), Pt(0.9),
                               Inches(0.42 + 0.47 * (half - 1)),
                               self.s.get('line', 'D9D9D9'))
                self.anim_step(div, effect='fade', dur=0.4, delay=0.1)
            self.footer(slide)
            self.notes(slide, item)
            return
        if any(isinstance(t, dict) and t.get('icon') for t in items):
            # Icon rows: the icon replaces the row number (one pictogram
            # per row, ink-colored; numbers AND icons would be two systems
            # fighting). Rows are positioned, not flowed, so icons align.
            for i, t in enumerate(items):
                if isinstance(t, str):
                    t = {'text': t}
                ry = y + Inches(0.25) + Inches(0.58 * i)
                if t.get('icon'):
                    p = icon_png(t['icon'], self.s['ink'])
                    if p:
                        pic = slide.shapes.add_picture(str(p), MARGIN, ry + Inches(0.01),
                                                       Inches(0.30), Inches(0.30))
                        self.anim_step(pic, effect='fade', dur=0.4, delay=0.1)
                    label = t['text']
                else:
                    label = f"{i + 1:02d}   {t['text']}"
                box = add_text(slide, MARGIN + Inches(0.5), ry, Inches(11.0), Inches(0.42),
                               [{'text': label, 'size': 17, 'color': self.s['ink'],
                                 'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
                self._link_box(
                    box, self._nav['agenda'].get((self._cur_idx, i)))
                self.anim_step(box, dur=0.4)
            self.footer(slide)
            self.notes(slide, item)
            return
        lines = []
        for i, t in enumerate(item.get('items', []), 1):
            text = t.get('text', '') if isinstance(t, dict) else t
            lines.append({'text': f"{i:02d}   {text}", 'size': 17,
                          'color': self.s['ink'], 'font': self.s['body_font'],
                          'ea': self.s.get('ea_font'), 'space_after': 13})
        box = add_text(slide, MARGIN, y + Inches(0.25), Inches(11.5), Inches(4.4), lines)
        for i in range(len(item.get('items', []))):
            self._link_box(box, self._nav['agenda'].get(
                (self._cur_idx, i)), para=i)
            self.anim_step((box, (i, i)))
        self.footer(slide)
        self.notes(slide, item)

    @staticmethod
    def _split_bold(text):
        """'a **key** b' -> [(text, is_bold), ...] — consulting-style keyword
        bolding inside a bullet (second hierarchy layer)."""
        return [(p, i % 2 == 1) for i, p in enumerate(text.split('**')) if p]

    def _bullet_lines(self, bullets, size=15.5, detail_size=12.5):
        lines = []
        for b in bullets:
            if isinstance(b, str):
                b = {'text': b}
            runs = [{'text': '▪  ', 'bold': False}]
            runs += [{'text': t, 'bold': bold}
                     for t, bold in self._split_bold(b['text'])]
            lines.append({'runs': runs, 'size': size, 'color': self.s['ink'],
                          'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                          'space_after': 5, 'line_spacing': 1.12})
            if b.get('detail'):
                lines.append({'text': f"      {b['detail']}", 'size': detail_size,
                              'color': self.s['muted'], 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'space_after': 11, 'line_spacing': 1.12})
        return lines

    def lay_bullets(self, item):
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        bullets = item.get('bullets', [])
        box = add_text(slide, MARGIN, y + Inches(0.2), Inches(11.5), Inches(4.5),
                       self._bullet_lines(bullets))
        for g in self._para_groups(bullets):
            self.anim_step((box, g))
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def _takeaway(self, slide, text):
        fill = self.panel_fill()
        bg = add_rect(slide, MARGIN, Inches(6.28), Inches(11.49), Inches(0.52), fill)
        bar = add_rect(slide, MARGIN, Inches(6.28), Inches(0.06), Inches(0.52), self.s['accent'])
        box = add_text(slide, MARGIN + Inches(0.22), Inches(6.39), Inches(11.1), Inches(0.34),
                       [{'text': text, 'size': 13.5, 'bold': True, 'color': self.s['ink'],
                         'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.anim_step(bg, bar, box, effect='fade', dur=0.5, delay=0.2)

    def lay_two_col(self, item):
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        cols = item.get('columns', [])
        w = Inches(5.55)
        for i, col in enumerate(cols[:2]):
            x = MARGIN + i * Inches(5.95)
            lines = []
            if col.get('heading'):
                lines.append({'text': col['heading'], 'size': 16, 'bold': True,
                              'color': self.s['accent'] if i == 1 and len(cols) > 1 else self.s['ink'],
                              'font': self.s['title_font'], 'ea': self.s.get('ea_font'),
                              'space_after': 9})
            lines += self._bullet_lines(col.get('bullets', []), size=14.5, detail_size=12)
            box = add_text(slide, x, y + Inches(0.2), w, Inches(4.3), lines)
            for g in self._para_groups(col.get('bullets', []),
                                       has_heading=bool(col.get('heading'))):
                self.anim_step((box, g))
        div = add_rect(slide, Inches(6.6), y + Inches(0.25), Pt(0.9), Inches(4.1), self.s.get('line', 'D9D9D9'))
        self.anim_step(div, effect='fade', dur=0.4, delay=0.1)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def lay_matrix(self, item):
        """2x2 matrix (SWOT / impact x effort): four quadrants split by
        hairline cross dividers — open composition, never a card array
        (no quadrant fill, no rounded boxes; the quadrant is a position
        in the grid, not a container). Quadrants are TL/TR/BL/BR in
        deck order; x_axis {left, right} labels the columns under the
        grid, y_axis {top, bottom} labels the rows on the left edge
        (rotated, one per row). With "highlight": i the story quadrant
        keeps the accent header + accent rule and the rest stay ink —
        the chart-highlight rule, applied to a layout page."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        quads = item.get('quadrants', [])[:4]
        hl = item.get('highlight')
        line_col = self.s.get('line', 'D9D9D9')
        y0, y1 = y + Inches(0.10), Inches(5.94)
        mid = (y0 + y1) / 2
        # hairline cross: the grid itself is the composition
        add_rect(slide, Inches(6.667), y0, Pt(0.9), y1 - y0, line_col)
        add_rect(slide, MARGIN, mid, Inches(11.49), Pt(0.9), line_col)
        col_x = [MARGIN, Inches(6.82)]
        col_w = Inches(5.59)
        row_y = [y0, mid + Inches(0.08)]
        row_cy = [y0 + (mid - y0) / 2, mid + Inches(0.08) + (y1 - mid - Inches(0.08)) / 2]
        xax = item.get('x_axis') or {}
        yax = item.get('y_axis') or {}
        # y-axis poles, rotated on the left edge (one per row)
        for r, key in enumerate(('top', 'bottom')):
            lab = yax.get(key)
            if not lab:
                continue
            box = add_text(slide, Inches(0.02), row_cy[r] - Inches(0.65),
                           Inches(1.30), Inches(0.26),
                           [{'text': lab, 'size': 11, 'color': self.s['muted'],
                             'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                             'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
            box.rotation = 270
            self.anim_step(box, effect='fade', dur=0.4, delay=0.1)
        for i, q in enumerate(quads):
            r, c = divmod(i, 2)
            qx, qy = col_x[c], row_y[r]
            story = hl is not None and i == hl
            hcol = self.s['accent'] if story else self.s['ink']
            tx = qx
            if q.get('icon'):
                p = icon_png(q['icon'], hcol)
                if p:
                    pic = slide.shapes.add_picture(str(p), qx, qy + Inches(0.03),
                                                   Inches(0.32), Inches(0.32))
                    self.anim_step(pic, effect='fade', dur=0.4, delay=0.1)
                    tx = qx + Inches(0.46)
            hbox = add_text(slide, tx, qy, col_w - (tx - qx), Inches(0.4),
                            [{'text': q.get('label', ''), 'size': 16, 'bold': True,
                              'color': hcol, 'font': self.s['title_font'],
                              'ea': self.s.get('ea_font')}])
            rule = add_rect(slide, qx, qy + Inches(0.44), Inches(0.5), Inches(0.05),
                            self.s['accent'] if story else line_col)
            lines = []
            for b in q.get('items', [])[:5]:
                t = b['text'] if isinstance(b, dict) else b
                runs = [{'text': '▪  ', 'bold': False}]
                runs += [{'text': tt, 'bold': bb}
                         for tt, bb in self._split_bold(t)]
                lines.append({'runs': runs, 'size': 12.5, 'color': self.s['ink'],
                              'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                              'space_after': 2, 'line_spacing': 1.05})
            ibox = add_text(slide, qx, qy + Inches(0.56), col_w, Inches(1.3), lines,
                            space_after=2, line_spacing=1.05)
            self.anim_step(hbox, rule, ibox, dur=0.5, delay=0.1)
        # x-axis poles, centered under each column
        for c, key in enumerate(('left', 'right')):
            lab = xax.get(key)
            if not lab:
                continue
            add_text(slide, col_x[c], y1 + Inches(0.06), col_w, Inches(0.26),
                     [{'text': lab, 'size': 11, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def lay_timeline(self, item):
        """Milestone timeline: events positioned in time on a single
        horizontal rail — the structured alternative to a figure SVG
        timeline (figure stays for multi-lane / period-span timelines).
        One hairline rail spans the content width; each milestone is a
        dot on the rail with a short tick to its label block. Labels
        alternate above / below the rail (first above) so neighbours
        never collide, and every milestone carries the same three lines
        in the same order: date, title, one line of detail. Dots are
        evenly spaced — the dates carry the real intervals, not the
        spacing. With "highlight": i the story milestone keeps the
        accent dot (larger) + accent date/title, the rest stay ink —
        the chart-highlight rule, applied to a layout page. No cards,
        no fills, no arrowheads: the rail + dots + whitespace is the
        whole composition."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        ms = item.get('milestones', [])[:6]
        hl = item.get('highlight')
        line_col = self.s.get('line', 'D9D9D9')
        y0, y1 = y + Inches(0.10), Inches(5.94)
        y_ax = (y0 + y1) / 2
        n = max(len(ms), 1)
        col_w = Inches(11.49) / n
        # the rail itself: one hairline across the content width
        rail = add_rect(slide, MARGIN, y_ax, Inches(11.49), Pt(0.9), line_col)
        self.anim_step(rail, effect='wipe', dur=0.5, delay=0.1)
        for i, m in enumerate(ms):
            cx = MARGIN + col_w * (i + 0.5)
            above = (i % 2 == 0)
            story = hl is not None and i == hl
            dcol = self.s['accent'] if story else self.s['ink']
            dot_d = Inches(0.20) if story else Inches(0.13)
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                                         cx - dot_d / 2, y_ax - dot_d / 2,
                                         dot_d, dot_d)
            dot.fill.solid()
            dot.fill.fore_color.rgb = C(self.s['accent'] if story else self.s['ink'])
            dot.line.fill.background()
            dot.shadow.inherit = False
            self.anim_step(dot, effect='fade', dur=0.4, delay=0.1)
            # short tick from the dot to the label block
            tick_len = Inches(0.14)
            if above:
                add_rect(slide, cx - Pt(0.45), y_ax - dot_d / 2 - tick_len,
                         Pt(0.9), tick_len, line_col)
            else:
                add_rect(slide, cx - Pt(0.45), y_ax + dot_d / 2,
                         Pt(0.9), tick_len, line_col)
            lines = [
                {'text': m.get('date', ''), 'size': 11, 'bold': True,
                 'color': self.s['accent'] if story else self.s['muted'],
                 'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                 'align': PP_ALIGN.CENTER, 'space_after': 2},
                {'text': m.get('title', ''), 'size': 14.5, 'bold': True,
                 'color': dcol, 'font': self.s['title_font'],
                 'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER,
                 'space_after': 2, 'line_spacing': 1.05},
            ]
            if m.get('desc'):
                lines.append({'text': m['desc'], 'size': 12,
                              'color': self.s['muted'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'),
                              'align': PP_ALIGN.CENTER, 'line_spacing': 1.12})
            lab_w = col_w - Inches(0.12)
            if above:
                # bottom-anchored in the whole above zone: the block's
                # last line always lands just above the tick, however
                # many lines the title/desc wrap to (LibreOffice line
                # heights run larger than nominal — a fixed top anchor
                # would let a 6-line block grow into the dot)
                ly = y0 + Inches(0.02)
                lab_h = (y_ax - dot_d / 2 - tick_len) - ly
                box = add_text(slide, cx - lab_w / 2, ly, lab_w, lab_h, lines,
                               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM,
                               space_after=2, line_spacing=1.05)
            else:
                ly = y_ax + dot_d / 2 + tick_len
                lab_h = y1 - ly
                box = add_text(slide, cx - lab_w / 2, ly, lab_w, lab_h, lines,
                               align=PP_ALIGN.CENTER, space_after=2,
                               line_spacing=1.05)
            self.anim_step(box, dur=0.5, delay=0.1)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def lay_gantt(self, item):
        """Gantt plan: tasks as bars on a true time scale — the structured
        upgrade of timeline (timeline says WHEN things happen; gantt says
        how long each takes, what overlaps, and what depends on what).
        The left column carries the task names; the timeline area runs on
        a linear day scale from the first day of the earliest start month
        to the last day of the latest end month (or the explicit "range").
        Month labels sit above the rows with a hairline separator and
        short ticks at month starts — no full-height gridlines, the bar
        edges read against the month labels. Bars are native rectangles,
        length ∝ duration; a task whose start == end is a milestone
        diamond, not a zero-width bar. Optional "dependencies" are
        orthogonal elbow connectors in the line color with an arrowhead
        into the successor's bar start; optional "today" is a dashed
        muted vertical line with a small 今日 label under the rows. With
        "highlight": i the story task keeps the accent bar + bold accent
        name and the rest go context gray — the chart-highlight rule,
        applied to a plan page; without a highlight every bar is ink
        (the plan itself is the content). Rows stay in deck order — the
        author orders them (usually chronological). No phase zones, no
        fills, no card rows: the bars + whitespace are the composition."""
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        tasks = item.get('tasks', [])[:8]
        hl = item.get('highlight')
        line_col = self.s.get('line', 'D9D9D9')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        y0, y1 = y + Inches(0.10), Inches(5.94)
        label_w = Inches(2.45)
        tx0, tx1 = MARGIN + Inches(2.65), Inches(12.41)
        # --- time scale: month-aligned range, linear in days
        starts = [date.fromisoformat(t['start']) for t in tasks]
        ends = [date.fromisoformat(t['end']) for t in tasks]
        rng = item.get('range') or {}
        r0 = (date.fromisoformat(rng['start']) if rng.get('start')
              else date(min(starts).year, min(starts).month, 1))
        r1 = (date.fromisoformat(rng['end']) if rng.get('end')
              else _month_end(max(ends)))
        total = (r1 - r0).days + 1  # scale runs to the day after r1

        def X(d):
            return tx0 + (d - r0).days / total * (tx1 - tx0)

        # --- month labels, one per month segment, hairline under them
        months = []
        m = date(r0.year, r0.month, 1)
        while m <= r1:
            months.append(m)
            m = _next_month(m)
        for m in months:
            seg_end = min(_next_month(m), r1 + timedelta(days=1))
            cx = (X(m) + X(seg_end)) / 2
            add_text(slide, cx - Inches(0.55), y0, Inches(1.10), Inches(0.24),
                     [{'text': m.strftime('%Y-%m'), 'size': 9.5,
                       'color': self.s['muted'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                     align=PP_ALIGN.CENTER)
            if m != months[0]:
                add_rect(slide, X(m) - Pt(0.45), y0 + Inches(0.30),
                         Pt(0.9), Inches(0.06), line_col)
        ax_y = y0 + Inches(0.30)
        add_rect(slide, MARGIN, ax_y, tx1 - MARGIN, Pt(0.9), line_col)
        # --- rows: task name left, bar on the time scale
        rows_y0 = y0 + Inches(0.42)
        row_h = min(Inches(0.62), (y1 - rows_y0) / max(len(tasks), 1))
        bar_h = Inches(0.20)

        def row_cy(i):
            return rows_y0 + row_h * i + row_h / 2

        # dependencies first (under the bars): orthogonal elbows from
        # the predecessor's bar end to the successor's bar start
        for dep in item.get('dependencies', []) or []:
            fi, ti = dep.get('from'), dep.get('to')
            if (not isinstance(fi, int) or isinstance(fi, bool)
                    or not isinstance(ti, int) or isinstance(ti, bool)
                    or not (0 <= fi < len(tasks) and 0 <= ti < len(tasks))):
                continue
            fx = X(ends[fi] + timedelta(days=1))
            tx = X(starts[ti])
            conn = slide.shapes.add_connector(MSO_CONNECTOR.ELBOW,
                                              fx, row_cy(fi), tx, row_cy(ti))
            conn.line.color.rgb = C(line_col)
            conn.line.width = Pt(1)
            conn.shadow.inherit = False
            ln = conn.line._get_or_add_ln()
            ln.append(ln.makeelement(qn('a:tailEnd'),
                                     {'type': 'triangle', 'w': 'med',
                                      'len': 'med'}))
            self.anim_step(conn, effect='fade', dur=0.4, delay=0.1)
        for i, t in enumerate(tasks):
            story = hl is not None and i == hl
            ncol = self.s['accent'] if story else self.s['ink']
            nbox = add_text(slide, MARGIN, row_cy(i) - Inches(0.14),
                            label_w, Inches(0.28),
                            [{'text': t.get('name', ''), 'size': 12.5,
                              'bold': story, 'color': ncol,
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font')}],
                            anchor=MSO_ANCHOR.MIDDLE)
            self.anim_step(nbox, effect='fade', dur=0.4, delay=0.1)
            bx0 = X(starts[i])
            bx1 = X(ends[i] + timedelta(days=1))
            if starts[i] == ends[i]:
                # milestone: a diamond on the date, not a zero-width bar
                dd = Inches(0.18)
                dia = slide.shapes.add_shape(MSO_SHAPE.DIAMOND,
                                             bx0 - dd / 2, row_cy(i) - dd / 2,
                                             dd, dd)
                dia.fill.solid()
                dia.fill.fore_color.rgb = C(self.s['accent'] if story
                                            else self.s['ink'])
                dia.line.fill.background()
                dia.shadow.inherit = False
                self.anim_step(dia, effect='fade', dur=0.4, delay=0.1)
                continue
            bcol = (self.s['accent'] if story
                    else gray_ctx if hl is not None else self.s['ink'])
            bar = add_rect(slide, bx0, row_cy(i) - bar_h / 2,
                           max(bx1 - bx0, bar_h), bar_h, bcol)
            self.anim_step(bar, effect='wipe', dur=0.5, delay=0.1)
        # today line: dashed muted vertical, drawn over the bars — it is
        # the "where we are" cut, not another bar; label sits under the
        # rows so it never collides with the month labels
        today = item.get('today')
        if today:
            try:
                td = date.fromisoformat(today)
            except ValueError:
                td = None
            if td is not None and r0 <= td <= r1:
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, X(td), rows_y0, X(td), y1)
                conn.line.color.rgb = C(self.s['muted'])
                conn.line.width = Pt(0.75)
                conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                conn.shadow.inherit = False
                self.anim_step(conn, effect='fade', dur=0.4, delay=0.1)
                add_text(slide, X(td) - Inches(0.3), y1 + Inches(0.02),
                         Inches(0.6), Inches(0.2),
                         [{'text': chrome(self.lang, 'today'), 'size': 9, 'bold': True,
                           'color': self.s['muted'],
                           'font': self.s['body_font'],
                           'ea': self.s.get('ea_font'),
                           'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def lay_before_after(self, item):
        """Before/after comparison: one thing, before and after in time —
        the open-composition alternative to two-col for a transformation
        (two-col compares two different things; this page compares the
        same thing at two moments). The two halves are split by a single
        vertical hairline — no fills, no borders, no rounded containers;
        the comparison itself is the composition. The before side retreats
        (muted label + muted items, line-color rule); the after side is
        the story by default (highlight 1: accent label + accent rule,
        ink items). With "highlight": 0 the before side takes the accent
        instead — highlight marks the conclusion's landing point, not
        "the good side". An optional "delta" (a short change marker such
        as "26 → 17 个月" or "↑38%") sits as small text on the middle of
        the divider — a point of emphasis on the line, not a third column,
        so keep it short (≤6 chars stays on one line). Numbers are the
        same discipline as dumbbell/slope: a numeric displacement belongs
        in a dumbbell or slope chart, not here — this page compares states
        in words, with at most one change marker."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        line_col = self.s.get('line', 'D9D9D9')
        y0, y1 = y + Inches(0.10), Inches(5.94)
        hl = item.get('highlight')
        story = 1 if hl is None else hl
        # the divider itself: one hairline down the middle
        div = add_rect(slide, Inches(6.667), y0, Pt(0.9), y1 - y0, line_col)
        self.anim_step(div, effect='fade', dur=0.4, delay=0.1)
        sides = [item.get('before') or {}, item.get('after') or {}]
        col_x = [MARGIN, Inches(7.27)]
        col_w = Inches(5.15)
        for i, side in enumerate(sides):
            x = col_x[i]
            is_story = (i == story)
            hcol = self.s['accent'] if is_story else self.s['muted']
            icol = self.s['ink'] if is_story else self.s['muted']
            hbox = add_text(slide, x, y0, col_w, Inches(0.4),
                            [{'text': side.get('label', ''), 'size': 16, 'bold': True,
                              'color': hcol, 'font': self.s['title_font'],
                              'ea': self.s.get('ea_font')}])
            rule = add_rect(slide, x, y0 + Inches(0.44), Inches(0.5), Inches(0.05),
                            self.s['accent'] if is_story else line_col)
            lines = []
            for b in side.get('items', [])[:5]:
                t = b['text'] if isinstance(b, dict) else b
                runs = [{'text': '▪  ', 'bold': False}]
                runs += [{'text': tt, 'bold': bb}
                         for tt, bb in self._split_bold(t)]
                lines.append({'runs': runs, 'size': 12.5, 'color': icol,
                              'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                              'space_after': 2, 'line_spacing': 1.05})
            ibox = add_text(slide, x, y0 + Inches(0.56), col_w, Inches(1.3), lines,
                            space_after=2, line_spacing=1.05)
            self.anim_step(hbox, rule, ibox, dur=0.5, delay=0.1)
        # delta: small change marker on the middle of the divider — text,
        # not a decorative shape; the box spans exactly the 1.2" gap
        # between the two columns (6.07–7.27), so its glyphs never touch
        # the side items — a short marker stays on one line, a longer one
        # wraps centered (keep it ≤6 chars for one line)
        delta = item.get('delta')
        if delta:
            mid = (y0 + y1) / 2
            dbox = add_text(slide, Inches(6.067), mid - Inches(0.25),
                            Inches(1.2), Inches(0.5),
                            [{'text': str(delta), 'size': 12.5, 'bold': True,
                              'color': self.s['accent'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'),
                              'align': PP_ALIGN.CENTER, 'line_spacing': 1.05}],
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            self.anim_step(dbox, effect='fade', dur=0.4, delay=0.2)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def _funnel(self, slide, item, y):
        """Conversion funnel drawn from native rectangles (still fully
        editable objects): stage widths scale with value, the story stage
        (highlight, default the first) takes the accent and every other
        stage goes context gray — the chart-highlight rule, applied to a
        shape chart. Stage labels sit left, step conversions right."""
        ch = item['chart']
        cats = ch['categories'][:5]
        vals = ch['series'][0]['values'][:len(cats)]
        vmax = max(vals) if vals else 1
        hl = ch.get('highlight', 0)
        unit = ch.get('unit', '')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        zone_x, zone_w = 3.35, 5.3
        rh = min(0.80, 4.0 / max(len(vals), 1))
        for i, (c, v) in enumerate(zip(cats, vals)):
            w = zone_w * (0.45 + 0.55 * (v / vmax if vmax else 0))
            x = zone_x + (zone_w - w) / 2
            sy = y + Inches(0.25) + Inches((rh + 0.07) * i)
            col = self.s['accent'] if i == hl else gray_ctx
            rect = add_rect(slide, Inches(x), sy, Inches(w), Inches(rh), col)
            self.anim_step(rect, effect='wipe', dur=0.5, delay=0.1)
            add_text(slide, Inches(0.92), sy + Inches(rh / 2 - 0.17), Inches(2.25),
                     Inches(0.34),
                     [{'text': f"{c}  {num(v)}{unit}", 'size': 12.5, 'bold': True,
                       'color': self.s['ink'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'align': PP_ALIGN.RIGHT}],
                     align=PP_ALIGN.RIGHT)
            if i < len(vals) - 1 and vals[i]:
                pct = round(vals[i + 1] / vals[i] * 100)
                add_text(slide, Inches(zone_x + zone_w + 0.18),
                         sy + Inches(rh - 0.02), Inches(1.1), Inches(0.3),
                         [{'text': f"↓ {pct}%", 'size': 11, 'color': self.s['muted'],
                           'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])

    def _annotations(self, slide, item, centers, slot, top, bottom,
                     anchors, bracket_y, phase='front', alpha=False, min_y=None):
        """Chart annotation layer (v1.40.0): the pointing layer a
        commercial chart uses to say *why* — beyond direct value labels.
        chart["annotations"] is a list of at most 3 (lint gates):
          {"kind": "band",    "from": i, "to": j, "text": "暑期旺季"}
          {"kind": "bracket", "from": i, "to": j, "text": "上半年"}
          {"kind": "callout", "at": i, "text": "新店开业拉动"}
        Indices are category indices in deck order. Supported on the
        categorical-x charts whose geometry the engine owns — bar /
        line (native chart, plot area pinned by manualLayout when
        annotations are present), combo, waterfall. Discipline: open
        composition (a band is a faint tint + side hairlines, never a
        card; bracket and leader are hairlines), muted by default and
        accent only on the one annotation marked "story": true — the
        highlight rule applied to commentary. Bands draw in the 'band'
        phase (behind shape-drawn bars; over a native chart they are
        alpha tints so the bars read through), labels / brackets /
        callouts in the 'front' phase. All geometry is float inches:
        centers = category centers, slot = category pitch,
        top/bottom = plot span, anchors = per-category callout target
        points, bracket_y = the bracket line's y (text sits above it).
        """
        anns = item['chart'].get('annotations') or []
        if not anns:
            return
        page_bg = self.page_bg(item)
        drawn = []

        def story_col(a):
            return self.s['accent'] if a.get('story') else self.s['muted']

        if phase == 'band':
            for a in anns:
                if a.get('kind') != 'band':
                    continue
                i, j = a['from'], a['to']
                x1, x2 = centers[i] - slot / 2, centers[j] + slot / 2
                if alpha:  # over a native chart: tint, bars read through
                    rect = add_rect(slide, Inches(x1), Inches(top),
                                    Inches(x2 - x1), Inches(bottom - top),
                                    story_col(a))
                    set_fill_alpha(rect, 13 if a.get('story') else 8)
                else:  # behind shape-drawn bars: opaque faint tint
                    rect = add_rect(
                        slide, Inches(x1), Inches(top), Inches(x2 - x1),
                        Inches(bottom - top),
                        _mix(page_bg, story_col(a),
                             0.12 if a.get('story') else 0.08))
                drawn.append(rect)
                edge = _mix(page_bg, story_col(a), 0.55)
                for ex in (x1, x2):
                    drawn.append(add_rect(slide, Inches(ex), Inches(top),
                                          Pt(0.75), Inches(bottom - top),
                                          edge))
            self.anim_step(*drawn, effect='fade', dur=0.5, delay=0.15)
            return
        # front phase: band labels, brackets, callouts
        placed = []  # callout text boxes, for overlap staggering
        for a in anns:
            kind = a.get('kind')
            text = str(a.get('text', ''))
            col = story_col(a)
            if kind == 'band':
                i, j = a['from'], a['to']
                cx = (centers[i] + centers[j]) / 2
                tw = min(2.6, max(1.1, 0.20 * len(text) + 0.24))
                tx = min(max(cx - tw / 2, 0.92), 9.02 - tw)
                knock = _no_shadow(add_rect(
                    slide, Inches(tx), Inches(top + 0.06),
                    Inches(tw), Inches(0.28), page_bg))
                placed.append((tx, top + 0.06, tw, 0.28))
                drawn.append(knock)
                drawn.append(add_text(
                    slide, Inches(tx), Inches(top + 0.06), Inches(tw),
                    Inches(0.28),
                    [{'text': text, 'size': 11, 'bold': True, 'color': col,
                      'font': self.s['body_font'],
                      'ea': self.s.get('ea_font'),
                      'align': PP_ALIGN.CENTER}],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
            elif kind == 'bracket':
                i, j = a['from'], a['to']
                x1 = centers[i] - slot / 2 + 0.06
                x2 = centers[j] + slot / 2 - 0.06
                drawn.append(add_rect(slide, Inches(x1), Inches(bracket_y),
                                      Inches(x2 - x1), Pt(0.75), col))
                for ex in (x1, x2):  # end ticks drop toward the plot
                    drawn.append(add_rect(slide, Inches(ex),
                                          Inches(bracket_y), Pt(0.75),
                                          Inches(0.09), col))
                tw = max(1.7, x2 - x1)
                tx = min(max((x1 + x2) / 2 - tw / 2, 0.92), 9.02 - tw)
                drawn.append(add_text(
                    slide, Inches(tx), Inches(bracket_y - 0.31), Inches(tw),
                    Inches(0.28),
                    [{'text': text, 'size': 11.5, 'bold': bool(a.get('story')),
                      'color': self.s['accent'] if a.get('story')
                      else self.s['ink'],
                      'font': self.s['body_font'],
                      'ea': self.s.get('ea_font'),
                      'align': PP_ALIGN.CENTER}],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
            elif kind == 'callout':
                ax, ay = anchors[a['at']]
                tw = 2.35 if len(text) > 11 else 1.85
                th = 0.54 if len(text) > 11 else 0.30
                tx = min(max(ax - tw / 2, 0.92), 9.02 - tw)
                # prefer above the anchor; drop below when the anchor
                # already sits near the plot top (a peak callout would
                # otherwise climb into the title / bracket row)
                above = ay - 0.42 - th >= (top - 0.42 if min_y is None
                                           else min_y)
                ty = ay - 0.42 - th if above else ay + 0.46
                if not above and ty + th > bottom + 0.30:
                    ty = max(top - 0.42, bottom + 0.30 - th)
                for (px, py, pw, ph) in placed:  # stagger off a sibling
                    if tx < px + pw and px < tx + tw and \
                            ty < py + ph + 0.06 and py < ty + th + 0.06:
                        ty = py + ph + 0.14 if py + ph + 0.14 + th <= \
                            bottom + 0.30 else py - th - 0.14
                placed.append((tx, ty, tw, th))
                lx = min(max(ax, tx + 0.18), tx + tw - 0.18)
                ly = ty + th if ty + th <= ay else ty
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, Inches(ax), Inches(ay),
                    Inches(lx), Inches(ly))
                conn.line.color.rgb = C(col)
                conn.line.width = Pt(1.25 if a.get('story') else 1)
                conn.shadow.inherit = False
                drawn.append(conn)
                dot = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL, Inches(ax - 0.045), Inches(ay - 0.045),
                    Inches(0.09), Inches(0.09))
                dot.fill.solid()
                dot.fill.fore_color.rgb = C(col)
                dot.line.fill.background()
                dot.shadow.inherit = False
                drawn.append(dot)
                drawn.append(_no_shadow(add_rect(
                    slide, Inches(tx - 0.05), Inches(ty - 0.03),
                    Inches(tw + 0.10), Inches(th + 0.06), page_bg)))
                drawn.append(add_text(
                    slide, Inches(tx), Inches(ty), Inches(tw), Inches(th),
                    [{'text': text, 'size': 11.5,
                      'bold': bool(a.get('story')),
                      'color': self.s['accent'] if a.get('story')
                      else self.s['ink'],
                      'font': self.s['body_font'],
                      'ea': self.s.get('ea_font'),
                      'align': PP_ALIGN.CENTER, 'line_spacing': 1.12}],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        self.anim_step(*drawn, effect='fade', dur=0.5, delay=0.25)

    def _data_tail(self, slide, item):
        """Shared tail for shape-drawn data pages (funnel, waffle, slope, dumbbell,
        waterfall, composition, donut, lollipop, small-multiples, sankey, scatter, combo): side reading, source line, footer, notes."""
        side = item.get('side') or item.get('takeaway')
        if side:
            sbox = add_text(slide, Inches(9.35), self._data_y + Inches(0.3),
                            Inches(3.05), Inches(3.6),
                            [{'text': side, 'size': 14.5, 'color': self.s['ink'],
                              'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                              'line_spacing': 1.25}])
            self.anim_step(sbox, effect='fade', dur=0.5, delay=0.2)
        if item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def _waffle(self, slide, item, y):
        """Waffle / icon-array chart: a 10x10 grid of native shapes, one cell
        = 1% of the whole — the square alternative to a pie chart (counting
        squares beats judging angles). Categories fill top-left row by row in
        deck order; non-integer shares are apportioned by largest remainder
        so the cells always sum to exactly 100. Colors reuse the chart
        palette (the style's categorical sequence — five colors on the
        accent hue, see engine/palette.py); with "highlight": i the story
        category keeps the accent and the rest go context gray — the same
        highlight rule as bar/funnel. One category = a single rate against
        the whole, the remainder stays gray. Optional "icon": name renders
        each cell as that Tabler pictogram instead of a square (the
        icon-array form)."""
        ch = item['chart']
        cats = ch['categories']
        vals = [float(v) for v in ch['series'][0]['values']]
        n = len(cats)
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        palette = categorical_palette(self.s)
        hl = ch.get('highlight')
        if hl is not None and 0 <= hl < n:
            colors = [gray_ctx] * n
            colors[hl] = self.s['accent']
        else:
            colors = [palette[i % len(palette)] for i in range(n)]
        if n == 1:  # a single rate: filled cells vs. gray remainder
            filled = max(0, min(100, int(round(vals[0]))))
            counts = [filled, 100 - filled]
            colors = [colors[0], gray_ctx]
            legend = [(cats[0], vals[0], colors[0]),
                      (chrome(self.lang, 'remainder'), 100 - vals[0], gray_ctx)]
        else:  # shares of one whole: largest remainder, cells sum to 100
            base = [int(v) for v in vals]
            leftover = 100 - sum(base)
            order = sorted(range(n), key=lambda i: vals[i] - base[i], reverse=True)
            for i in order[:max(0, leftover)]:
                base[i] += 1
            counts = base
            legend = [(c, v, colors[i]) for i, (c, v) in enumerate(zip(cats, vals))]
        cell, gap = Inches(0.34), Inches(0.07)
        x0, y0 = MARGIN, y + Inches(0.22)
        icon = ch.get('icon')
        cells = []
        k = 0
        for ci, cnt in enumerate(counts):
            for _ in range(cnt):
                if k >= 100:
                    break
                r, c = divmod(k, 10)
                k += 1
                cx = x0 + c * (cell + gap)
                cy = y0 + r * (cell + gap)
                if icon:
                    p = icon_png(icon, colors[ci])
                    shp = (slide.shapes.add_picture(str(p), cx, cy, cell, cell)
                           if p else add_rect(slide, cx, cy, cell, cell, colors[ci]))
                else:
                    shp = add_rect(slide, cx, cy, cell, cell, colors[ci])
                cells.append(shp)
        self.anim_step(*cells, effect='fade', dur=0.6, delay=0.1)
        # legend: swatch + "name value%" per category, in fill order
        for i, (name, v, col) in enumerate(legend):
            ly = y + Inches(0.32) + Inches(0.44 * i)
            add_rect(slide, Inches(5.35), ly + Inches(0.03),
                     Inches(0.24), Inches(0.24), col)
            lbox = add_text(slide, Inches(5.75), ly, Inches(3.4), Inches(0.34),
                            [{'text': f"{name}  {num(v)}%", 'size': 13.5,
                              'color': self.s['ink'], 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font')}])
            self.anim_step(lbox, effect='fade', dur=0.4, delay=0.15)
        add_text(slide, MARGIN, y0 + Inches(4.10), Inches(4.1), Inches(0.3),
                 [{'text': chrome(self.lang, 'waffle_cell'), 'size': 9.5,
                   'color': self.s['muted'],
                   'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])

    def _semantic(self, ch):
        """(up, down) hexes when this chart opted into semantic colors
        (v1.50.0: chart "semantic": true|{"convention": "cn"|"intl"},
        or the deck-level default; chart false opts out), else None.
        Only signed-change chart types qualify — deck-level defaults
        skip other types silently, chart-level misuse is lint's P0.
        In semantic mode sign colors are never grayed out by highlight
        (that would erase the meaning the author opted into); the story
        mark is weight / outline / bold instead. Totals stay ink;
        zero / unchanged / before marks take the context gray (muted
        sits at the semantic pair's lightness and collides with one
        direction under CVD/grayscale — gray_ctx separates by L*)."""
        conv = resolve_semantic(ch, self.d)
        if conv is None or ch.get('type', 'bar') not in SEMANTIC_TYPES:
            return None
        return semantic_colors(self.s, conv)

    def _slope(self, slide, item, y):
        """Slope chart: entities drawn as native straight connectors between
        2-4 time-point columns — the before/after chart: change and rank
        swaps read straight off the line angles, no axis to decode.
        Categories are the time points, series are the entities (values
        aligned to categories). Both end columns carry direct
        "name  value" labels and middle columns value-only labels, so no
        legend is needed; labels are stacked in value order with a minimum
        gap so close finishers never collide (the line still lands on the
        true point — only the label floats). With "highlight": i the story
        entity keeps the accent at full width and every other line goes
        context gray — the chart-highlight rule, same as bar/funnel."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        ncols = len(cats)
        unit = ch.get('unit', '')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        palette = categorical_palette(self.s)
        sem = self._semantic(ch)
        sem_col = {}
        if sem is not None:
            for i, s_ in enumerate(sers):
                v = [float(x) for x in s_['values'][:ncols]]
                d = v[-1] - v[0] if len(v) == ncols else 0
                sem_col[i] = (sem[0] if d > 0 else
                              sem[1] if d < 0 else gray_ctx)

        def scol(i):
            if sem is not None:
                return sem_col[i]
            if hl is not None:
                return self.s['accent'] if i == hl else gray_ctx
            return palette[i % len(palette)]

        rows = []
        for i, s in enumerate(sers):
            vals = [float(v) for v in s['values'][:ncols]]
            if len(vals) == ncols:
                rows.append((i, s['name'], vals))
        flat = [v for _, _, vals in rows for v in vals]
        vmin, vmax = min(flat), max(flat)
        pad = (vmax - vmin) * 0.10 or max(abs(vmax) * 0.1, 1.0)
        lo, hi = vmin - pad, vmax + pad
        x_first, x_last = 3.42, 7.18
        xs = [x_first + (x_last - x_first) * j / (ncols - 1)
              for j in range(ncols)]
        top, bot = y + Inches(0.68), y + Inches(4.42)

        def Y(v):
            return bot - (v - lo) / (hi - lo) * (bot - top)

        def stack(ideal, gap):
            """Label centers in value order, pushed apart to >= gap and
            kept inside the plot span: one pass down anchored at the top,
            one pass up anchored at the bottom (the stack always fits —
            at most 8 labels x gap < plot height)."""
            order = sorted(range(len(ideal)), key=lambda i: ideal[i])
            pos = list(ideal)
            prev = top - gap
            for i in order:
                pos[i] = max(pos[i], prev + gap)
                prev = pos[i]
            prev = bot + gap
            for i in reversed(order):
                pos[i] = min(pos[i], prev - gap)
                prev = pos[i]
            return pos

        # column headers + hairline guides
        for j, c in enumerate(cats):
            add_text(slide, Inches(xs[j] - 0.6), y + Inches(0.26),
                     Inches(1.2), Inches(0.3),
                     [{'text': c, 'size': 12.5, 'bold': True,
                       'color': self.s['ink'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                     align=PP_ALIGN.CENTER)
            add_rect(slide, Inches(xs[j]), top, Pt(0.75), bot - top,
                     self.s.get('line', 'D9D9D9'))
        # lines + endpoint dots (native connectors and ovals: fully editable)
        drawn = []
        for i, name, vals in rows:
            col = scol(i)
            story = hl is not None and i == hl
            for j in range(ncols - 1):
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, Inches(xs[j]), Y(vals[j]),
                    Inches(xs[j + 1]), Y(vals[j + 1]))
                conn.line.color.rgb = C(col)
                conn.line.width = Pt(2.75 if story else 1.5)
                conn.shadow.inherit = False
                drawn.append(conn)
            for j, v in enumerate(vals):
                dot = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL, Inches(xs[j]) - Inches(0.05),
                    Y(v) - Inches(0.05), Inches(0.10), Inches(0.10))
                dot.fill.solid()
                dot.fill.fore_color.rgb = C(col)
                dot.line.fill.background()
                dot.shadow.inherit = False
                drawn.append(dot)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        # direct labels: ends carry name + value, middle columns value only
        labels = []
        for j in range(ncols):
            ideal = [Y(vals[j]) for _, _, vals in rows]
            pos = stack(ideal, Inches(0.34 if j in (0, ncols - 1) else 0.27))
            for k, (i, name, vals) in enumerate(rows):
                story = hl is not None and i == hl
                vtxt = f"{num(vals[j])}{unit}"
                if j == 0:
                    bx, bw, al = MARGIN, Inches(x_first - 0.22) - MARGIN, PP_ALIGN.RIGHT
                    txt, bold = f"{name}  {vtxt}", story
                elif j == ncols - 1:
                    bx, bw, al = Inches(x_last + 0.22), Inches(1.76), PP_ALIGN.LEFT
                    txt, bold = f"{name}  {vtxt}", story
                else:
                    bx, bw, al = Inches(xs[j] - 0.5), Inches(1.0), PP_ALIGN.CENTER
                    txt, bold = vtxt, story
                color = (self.s['ink'] if story or hl is None
                         else self.s['muted'])
                box = add_text(slide, bx, pos[k] - Inches(0.15), bw,
                               Inches(0.3),
                               [{'text': txt, 'size': 12.5 if j in (0, ncols - 1)
                                 else 11, 'bold': bold, 'color': color,
                                 'font': self.s['body_font'],
                                 'ea': self.s.get('ea_font'), 'align': al}],
                               align=al, anchor=MSO_ANCHOR.MIDDLE)
                labels.append(box)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)

    @staticmethod
    def _nice_ceil(v):
        """Smallest 1/2/5/10 x power-of-ten >= v — axis ends land on round
        numbers instead of padded data maxima."""
        import math
        if v <= 0:
            return 1.0
        step = 10 ** math.floor(math.log10(v))
        for m in (1, 2, 5, 10):
            if m * step >= v:
                return float(m * step)
        return float(10 * step)

    @staticmethod
    def _nice_floor(v):
        """Largest 1/2/5/10 x power-of-ten <= v (v negative) — the mirror
        of _nice_ceil for the low end of a negative domain."""
        import math
        if v >= 0:
            return 0.0
        step = 10 ** math.floor(math.log10(-v))
        for m in (1, 2, 5, 10):
            if -m * step <= v:
                return float(-m * step)
        return float(-10 * step)

    @staticmethod
    def _nice_floor_pos(v):
        """Largest 1/2/5/10 x power-of-ten <= v (v positive) — the low
        end of a scatter domain, where the axis must NOT be forced to 0
        (a 17-41 range plotted from 0 wastes two thirds of the plot and
        hides the spread; diagram-design: don't include zero when the
        range is tiny and far from zero)."""
        import math
        if v <= 0:
            return 0.0
        step = 10 ** math.floor(math.log10(v))
        for m in (10, 5, 2, 1):
            if m * step <= v:
                return float(m * step)
        return float(step)

    def _dumbbell(self, slide, item, y):
        """Dumbbell chart: one before/after pair per entity, both dots
        placed on a shared value scale so the line length IS the change —
        the displacement chart (METHOD's slope-vs-dumbbell split: slope
        reads trajectories and rank swaps across 2-4 time points; dumbbell
        reads how far each entity moved between exactly two). The scale
        starts at 0 for all-positive data (a truncated axis would lie
        about the line lengths) and rounds to nice ends; negative data
        gets a padded nice domain instead. Rows are lanes sorted by
        change, biggest mover first; the before dot is muted, the after
        dot accent; values sit outside the pair (left value left of its
        dot, right value + delta right of its dot — position-based, so
        close pairs never collide), with a two-dot key at the top and a
        min/mid/max axis line at the bottom, so no legend is needed.
        With "highlight": i the story entity keeps the accent at full
        width and every other row goes context gray — the chart-highlight
        rule, same as bar/funnel/slope."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        unit = ch.get('unit', '')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        rows = []
        for i, s in enumerate(sers):
            vals = [float(v) for v in s['values'][:2]]
            if len(vals) == 2:
                rows.append((i, s['name'], vals[0], vals[1]))
        flat = [v for _, _, a, b in rows for v in (a, b)]
        vmax, vmin = max(flat), min(flat)
        if vmin >= 0:
            lo, hi = 0.0, self._nice_ceil(vmax)
        else:
            pad = (vmax - vmin) * 0.10 or 1.0
            lo, hi = self._nice_floor(vmin - pad), self._nice_ceil(vmax + pad)
        if hi <= lo:
            hi = lo + 1.0
        # lanes sorted by change (after - before), biggest mover first;
        # ties break on the after value so the order is deterministic
        rows.sort(key=lambda r: (r[3] - r[2], r[3]), reverse=True)
        x0, x1 = 3.55, 8.15
        top, bot = y + Inches(0.82), y + Inches(4.10)

        def X(v):
            return Inches(x0 + (v - lo) / (hi - lo) * (x1 - x0))

        # two-dot key: muted dot = before, accent dot = after. Semantic
        # mode: the after dot's color varies by row direction, so the key
        # names the directions instead (before / up / down); the after
        # value + signed delta label carries which point is which.
        sem = self._semantic(ch)
        key = ((cats[0], gray_ctx),
               (chrome(self.lang, 'up'), sem[0]),
               (chrome(self.lang, 'down'), sem[1])) if sem else \
            ((cats[0], self.s['muted']), (cats[1], self.s['accent']))
        for k, (c, col) in enumerate(key):
            kx = 3.55 + 1.85 * k
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(kx),
                                         y + Inches(0.30), Inches(0.13), Inches(0.13))
            dot.fill.solid()
            dot.fill.fore_color.rgb = C(col)
            dot.line.fill.background()
            dot.shadow.inherit = False
            add_text(slide, Inches(kx + 0.20), y + Inches(0.26), Inches(1.5), Inches(0.3),
                     [{'text': c, 'size': 11.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        n = len(rows)
        span = bot - top
        pitch = min(Inches(0.62), span / max(n - 1, 1)) if n > 1 else span
        y_first = top + (span - pitch * (n - 1)) / 2 if n > 1 else top + span / 2
        drawn, labels = [], []
        for r, (i, name, a, b) in enumerate(rows):
            cy = y_first + pitch * r
            story = hl is not None and i == hl
            if sem is not None:
                d0 = b - a
                dir_col = (sem[0] if d0 > 0 else
                           sem[1] if d0 < 0 else gray_ctx)
                conn_col, dot_b_col, dot_a_col = (dir_col, gray_ctx,
                                                  dir_col)
                lab_col = (self.s['ink'] if story or hl is None
                           else self.s['muted'])
            elif hl is not None and not story:
                conn_col, dot_b_col, dot_a_col = gray_ctx, gray_ctx, gray_ctx
                lab_col = self.s['muted']
            elif story:
                conn_col, dot_b_col, dot_a_col = (self.s['accent'], self.s['ink'],
                                                  self.s['accent'])
                lab_col = self.s['ink']
            else:
                conn_col, dot_b_col, dot_a_col = (self.s['muted'], self.s['muted'],
                                                  self.s['accent'])
                lab_col = self.s['ink']
            if abs(X(a) - X(b)) > Pt(1):
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, X(a), cy, X(b), cy)
                conn.line.color.rgb = C(conn_col)
                conn.line.width = Pt(2.75 if story else 1.75)
                conn.shadow.inherit = False
                drawn.append(conn)
            for v, col in ((a, dot_b_col), (b, dot_a_col)):
                dot = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL, X(v) - Inches(0.065), cy - Inches(0.065),
                    Inches(0.13), Inches(0.13))
                dot.fill.solid()
                dot.fill.fore_color.rgb = C(col)
                dot.line.fill.background()
                dot.shadow.inherit = False
                drawn.append(dot)
            # entity name, left of the plot, right-aligned on its lane
            nbox = add_text(slide, MARGIN, cy - Inches(0.15), Inches(1.78),
                            Inches(0.3),
                            [{'text': name, 'size': 12.5, 'bold': story,
                              'color': lab_col, 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.RIGHT}],
                            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(nbox)
            # values outside the pair, position-based: left value left of
            # the left dot, right value + delta right of the right dot
            lv, rv = min(a, b), max(a, b)
            d = b - a
            dstr = f"+{num(d)}" if d > 0 else (f"−{num(abs(d))}" if d < 0 else "0")
            if a != b:  # flat row: the right label already says value (0)
                lbox = add_text(slide, X(lv) - Inches(0.69), cy - Inches(0.15),
                                Inches(0.62), Inches(0.3),
                                [{'text': f"{num(lv)}{unit}", 'size': 11.5,
                                  'bold': story, 'color': lab_col,
                                  'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font'),
                                  'align': PP_ALIGN.RIGHT}],
                                align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
                labels.append(lbox)
            rbox = add_text(slide, X(rv) + Inches(0.07), cy - Inches(0.15),
                            Inches(1.05), Inches(0.3),
                            [{'text': f"{num(rv)}{unit} ({dstr})", 'size': 11.5,
                              'bold': story, 'color': lab_col,
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.LEFT}],
                            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(rbox)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # axis: hairline + min / mid / max labels (the unit lives here)
        add_rect(slide, Inches(x0), bot + Inches(0.14), Inches(x1 - x0),
                 Pt(0.75), self.s.get('line', 'D9D9D9'))
        for v, al in ((lo, PP_ALIGN.LEFT), ((lo + hi) / 2, PP_ALIGN.CENTER),
                      (hi, PP_ALIGN.RIGHT)):
            ax = x0 if al == PP_ALIGN.LEFT else (x1 - 1.0 if al == PP_ALIGN.RIGHT
                                                 else (x0 + x1) / 2 - 0.5)
            add_text(slide, Inches(ax), bot + Inches(0.20), Inches(1.0), Inches(0.3),
                     [{'text': f"{num(v)}{unit}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': al}], align=al)

    def _lollipop(self, slide, item, y):
        """Lollipop chart: the lightweight bar chart — one thin stem + one
        dot per category, for a single-series ranking where the bars
        themselves would be visual dead weight (the bar chart's job is
        comparing magnitudes; the lollipop's job is the order). Rows are
        lanes sorted by value, biggest first, so the ranking reads top to
        bottom; each lane is a hairline stem from the zero line to the
        value with a dot at the end and the value labelled directly beside
        the dot, no legend, no gridlines. The scale starts at 0 for
        all-positive data (a truncated axis would lie about the stem
        lengths) and rounds to nice ends; negative data gets a padded nice
        domain with the zero line inside the plot, and a negative lane's
        value label sits outside its dot away from zero when it fits, else
        just right of the dot. With "highlight": i the story category
        keeps the accent stem + dot at full width and every other lane
        goes context gray — the chart-highlight rule, same as
        bar/funnel/slope/dumbbell; without a highlight every stem is
        muted and every dot is accent (dots alone stay well inside the
        60-30-10 accent budget)."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        vals = [float(v) for v in ch['series'][0]['values']]
        unit = ch.get('unit', '')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        vmax, vmin = max(vals), min(vals)
        if vmin >= 0:
            lo, hi = 0.0, self._nice_ceil(vmax)
        else:
            pad = (vmax - vmin) * 0.10 or 1.0
            lo, hi = self._nice_floor(vmin - pad), self._nice_ceil(vmax + pad)
        if hi <= lo:
            hi = lo + 1.0
        # lanes sorted by value, biggest first; ties keep deck order so
        # the order is deterministic
        sem = self._semantic(ch)
        rows = sorted(enumerate(zip(cats, vals)), key=lambda r: (-r[1][1], r[0]))
        x0, x1 = 2.85, 8.15
        top, bot = y + Inches(0.55), y + Inches(4.10)

        def X(v):
            return Inches(x0 + (v - lo) / (hi - lo) * (x1 - x0))

        # zero line: a vertical hairline the stems grow out of
        add_rect(slide, X(lo), top, Pt(0.75), bot - top,
                 self.s.get('line', 'D9D9D9'))
        n = len(rows)
        span = bot - top
        pitch = min(Inches(0.62), span / max(n - 1, 1)) if n > 1 else span
        y_first = top + (span - pitch * (n - 1)) / 2 if n > 1 else top + span / 2
        drawn, labels = [], []
        for r, (i, (name, v)) in enumerate(rows):
            cy = y_first + pitch * r
            story = hl is not None and i == hl
            if sem is not None:
                stem_col = dot_col = (sem[0] if v > 0 else
                                      sem[1] if v < 0 else gray_ctx)
                lab_col = (self.s['ink'] if story or hl is None
                           else self.s['muted'])
            elif hl is not None and not story:
                stem_col, dot_col = gray_ctx, gray_ctx
                lab_col = self.s['muted']
            elif story:
                stem_col, dot_col = self.s['accent'], self.s['accent']
                lab_col = self.s['ink']
            else:
                stem_col, dot_col = self.s['muted'], self.s['accent']
                lab_col = self.s['ink']
            if abs(X(v) - X(lo)) > Pt(1):
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    X(min(lo, v)), cy, X(max(lo, v)), cy)
                conn.line.color.rgb = C(stem_col)
                conn.line.width = Pt(2.75 if story else 1.5)
                conn.shadow.inherit = False
                drawn.append(conn)
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, X(v) - Inches(0.065), cy - Inches(0.065),
                Inches(0.13), Inches(0.13))
            dot.fill.solid()
            dot.fill.fore_color.rgb = C(dot_col)
            dot.line.fill.background()
            dot.shadow.inherit = False
            drawn.append(dot)
            # category name, left of the plot, right-aligned on its lane
            nbox = add_text(slide, MARGIN, cy - Inches(0.15), Inches(1.78),
                            Inches(0.3),
                            [{'text': name, 'size': 12.5, 'bold': story,
                              'color': lab_col, 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.RIGHT}],
                            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(nbox)
            # value beside the dot, outside the stem: right of the dot for
            # non-negative values, left of it for negatives when it fits
            # (a very negative dot sits too close to the name column, so
            # its label falls just right of the dot instead). A negative
            # label always sits on its own stem, so it gets a page-bg
            # knockout behind the text — otherwise the stem shows through
            # the glyphs
            vtxt = f"{num(v)}{unit}"
            if v >= 0:
                lx, al = X(v) + Inches(0.07), PP_ALIGN.LEFT
            elif X(v) - Inches(1.02) < Inches(2.78):
                lx, al = X(v) + Inches(0.12), PP_ALIGN.LEFT
            else:
                lx, al = X(v) - Inches(1.02), PP_ALIGN.RIGHT
            if v < 0:
                knock = add_rect(slide, lx, cy - Inches(0.15), Inches(0.95),
                                 Inches(0.3), self.page_bg(item))
                drawn.append(knock)
            lbox = add_text(slide, lx, cy - Inches(0.15),
                            Inches(0.95), Inches(0.3),
                            [{'text': vtxt, 'size': 11.5, 'bold': story,
                              'color': lab_col, 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': al}],
                            align=al, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(lbox)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # axis: hairline + min / mid / max labels (the unit lives here)
        add_rect(slide, Inches(x0), bot + Inches(0.14), Inches(x1 - x0),
                 Pt(0.75), self.s.get('line', 'D9D9D9'))
        for v, al in ((lo, PP_ALIGN.LEFT), ((lo + hi) / 2, PP_ALIGN.CENTER),
                      (hi, PP_ALIGN.RIGHT)):
            ax = x0 if al == PP_ALIGN.LEFT else (x1 - 1.0 if al == PP_ALIGN.RIGHT
                                                 else (x0 + x1) / 2 - 0.5)
            add_text(slide, Inches(ax), bot + Inches(0.20), Inches(1.0), Inches(0.3),
                     [{'text': f"{num(v)}{unit}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': al}], align=al)

    def _small_multiples(self, slide, item, y):
        """Small multiples: one mini panel per entity on ONE shared
        scale — the compare-trajectories chart (several subjects each
        running the same categories, read side by side: who climbs,
        who is flat, who ends where). Categories are the shared x
        axis, series are the panels (name = panel name, values aligned
        to categories), so the data pipeline's data_ref binding and
        the facts probe apply unchanged. "kind": "bar" (default, a
        small column set per panel) or "line" (one polyline + dots).
        The shared scale is the whole point and is stated once, top
        left ("共同尺度 0–50 万元"); panels never rescale to their
        own range — a panel that looks flat IS flat. Category labels
        print once, under the last row. Panels are separated by
        whitespace only: no card boxes, no panel fills (open
        composition). Each panel carries its name and its END value
        (the landing point is what trajectories are compared by;
        per-bar labels would be noise at this size). With
        "highlight": i the story panel keeps the accent (marks +
        name + end value) and every other panel goes context gray —
        the chart-highlight rule, same as bar/funnel/slope; without a
        highlight every panel is ink (identity lives in position +
        panel name, never in a categorical color per panel)."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        unit = ch.get('unit', '')
        kind = ch.get('kind', 'bar')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        line_col = self.s.get('line', 'D9D9D9')
        all_vals = [float(v) for ser in sers for v in ser['values']]
        vmax, vmin = max(all_vals), min(all_vals)
        if vmin >= 0:
            lo, hi = 0.0, self._nice_ceil(vmax)
        else:
            pad = (vmax - vmin) * 0.10 or 1.0
            lo = self._nice_floor(vmin - pad)
            hi = 0.0 if vmax <= 0 else self._nice_ceil(vmax + pad)
        if hi <= lo:
            hi = lo + 1.0
        # geometry in plain float inches (y arrives as EMU)
        y0 = y / 914400.0
        x0, x1 = 0.92, 9.00  # side reading starts at 9.35 — never overlap
        n = len(sers)
        cols = 2 if n in (2, 4) else 3
        rows = (n + cols - 1) // cols
        gap_x, gap_y = 0.55, 0.45
        panel_w = (x1 - x0 - gap_x * (cols - 1)) / cols
        grid_top = y0 + 0.42
        grid_bot = y0 + 3.95  # category labels sit below, source at 6.62
        panel_h = (grid_bot - grid_top - gap_y * (rows - 1)) / rows
        # the shared scale, stated once
        add_text(slide, Inches(x0), Inches(y0 + 0.04), Inches(4.0),
                 Inches(0.3),
                 [{'text': chrome(self.lang, 'shared_scale',
                                   lo=num(lo), hi=num(hi), unit=unit),
                   'size': 10.5, 'color': self.s['muted'],
                   'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        drawn, labels = [], []
        for i, ser in enumerate(sers):
            r, c = divmod(i, cols)
            in_row = min(cols, n - r * cols)
            # short last row centers (the logo-wall rule)
            row_x0 = x0 + (cols - in_row) * (panel_w + gap_x) / 2
            px = row_x0 + c * (panel_w + gap_x)
            py = grid_top + r * (panel_h + gap_y)
            vals = [float(v) for v in ser['values']]
            story = hl is not None and i == hl
            if hl is not None and not story:
                mark_col, name_col = gray_ctx, self.s['muted']
            elif story:
                mark_col, name_col = self.s['accent'], self.s['accent']
            else:
                mark_col, name_col = self.s['ink'], self.s['ink']
            # panel name (left) + end value (right) on one row
            labels.append(add_text(
                slide, Inches(px), Inches(py), Inches(panel_w * 0.62),
                Inches(0.3),
                [{'text': str(ser.get('name', '')), 'size': 13,
                  'bold': True, 'color': name_col,
                  'font': self.s['title_font'],
                  'ea': self.s.get('ea_font')}]))
            labels.append(add_text(
                slide, Inches(px + panel_w * 0.38), Inches(py),
                Inches(panel_w * 0.62), Inches(0.3),
                [{'text': f"{num(vals[-1])}{unit}", 'size': 12,
                  'bold': story, 'color': name_col,
                  'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                  'align': PP_ALIGN.RIGHT}], align=PP_ALIGN.RIGHT))
            ptop, pbot = py + 0.40, py + panel_h - 0.04

            def Y(v, ptop=ptop, pbot=pbot):
                return pbot - (v - lo) / (hi - lo) * (pbot - ptop)

            slot = panel_w / len(cats)
            centers = [px + slot * (j + 0.5) for j in range(len(cats))]
            # zero line: the hairline every panel shares
            drawn.append(add_rect(slide, Inches(px), Inches(Y(0.0)),
                                  Inches(panel_w), Pt(0.75), line_col))
            if kind == 'line':
                pts = [(centers[j], Y(vals[j])) for j in range(len(vals))]
                for (ax, ay), (bx, by) in zip(pts, pts[1:]):
                    conn = slide.shapes.add_connector(
                        MSO_CONNECTOR.STRAIGHT, Inches(ax), Inches(ay),
                        Inches(bx), Inches(by))
                    conn.line.color.rgb = C(mark_col)
                    conn.line.width = Pt(2.5 if story else 1.75)
                    conn.shadow.inherit = False
                    drawn.append(conn)
                for cx, cy in pts:
                    d = 0.11 if story else 0.09
                    dot = slide.shapes.add_shape(
                        MSO_SHAPE.OVAL, Inches(cx - d / 2),
                        Inches(cy - d / 2), Inches(d), Inches(d))
                    dot.fill.solid()
                    dot.fill.fore_color.rgb = C(mark_col)
                    dot.line.fill.background()
                    dot.shadow.inherit = False
                    drawn.append(dot)
            else:
                bar_w = min(0.42, slot * 0.58)
                for j, v in enumerate(vals):
                    top_v, bot_v = Y(max(v, 0.0)), Y(min(v, 0.0))
                    if bot_v - top_v < 0.012:  # a zero still shows a tick
                        top_v = bot_v - 0.012
                    drawn.append(add_rect(
                        slide, Inches(centers[j] - bar_w / 2),
                        Inches(top_v), Inches(bar_w),
                        Inches(bot_v - top_v), mark_col))
            if r == rows - 1:
                # shared category labels, once, under the last row
                for j, cat in enumerate(cats):
                    labels.append(add_text(
                        slide, Inches(centers[j] - slot / 2 - 0.1),
                        Inches(pbot + 0.07), Inches(slot + 0.2),
                        Inches(0.28),
                        [{'text': cat, 'size': 10,
                          'color': self.s['muted'],
                          'font': self.s['body_font'],
                          'ea': self.s.get('ea_font'),
                          'align': PP_ALIGN.CENTER}],
                        align=PP_ALIGN.CENTER))
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)

    def _sankey(self, slide, item, y):
        """Sankey chart: the flow-allocation chart — where a conserved
        total comes from and where it goes (revenue by channel into
        uses, budget into programs, users through stages). Nodes are
        vertical bars in 2 or 3 columns ("column": 0/1/2 on each
        node), flows are native freeform bands whose thickness is
        proportional to value, stacked along each node bar in the
        order of the other endpoint's height so bands cross as
        little as the deck order allows. Conservation is the
        contract and lint enforces it: every middle node passes on
        exactly what it receives and the source column totals the
        sink column — a sankey that does not balance is two bar
        charts pretending to be a flow. Node height is proportional
        to the flow through it on ONE scale for all columns (the
        columns share the same total, so the scale is set by the
        column with the most node gaps). Every node is directly
        labelled "name value+unit" beside its bar (left column
        labels left, right column right, a middle column's label
        sits on its node over a page-bg knockout); a flow thick
        enough carries its value at the band midpoint, thin flows
        stay unlabelled (the node totals still read). Without a
        highlight each flow is tinted by its source node's
        categorical slot (mix toward the page bg — bands are large
        areas, full palette would blow the 60-30-10 accent budget);
        with "highlight": i the story flow keeps the full accent
        and its two endpoint bars, every other band goes context
        gray — the chart-highlight rule, same as bar/funnel. Bands
        are cubic-bezier edges sampled into line segments (python-
        pptx freeform has no curve API): still one native, editable
        freeform shape per flow."""
        ch = item['chart']
        nodes = ch['nodes']
        flows = ch['flows']
        unit = ch.get('unit', '')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        palette = categorical_palette(self.s)
        page_bg = self.page_bg(item)
        ncols = max(int(n['column']) for n in nodes) + 1
        # node totals: flow through the node (in == out in the middle
        # column by the conservation gate; ends take their one side)
        inflow = [0.0] * len(nodes)
        outflow = [0.0] * len(nodes)
        for f in flows:
            outflow[f['from']] += float(f['value'])
            inflow[f['to']] += float(f['value'])
        totals = [max(inflow[i], outflow[i]) for i in range(len(nodes))]
        total = sum(totals[i] for i, n in enumerate(nodes)
                    if int(n['column']) == 0)
        # geometry in plain float inches (y arrives as EMU)
        y0 = y / 914400.0
        top, bot = y0 + 0.28, y0 + 4.18
        bar_w, gap = 0.16, 0.22
        col_x = [2.60, 7.30] if ncols == 2 else [2.45, 4.95, 7.30]
        cols = [[i for i, n in enumerate(nodes) if int(n['column']) == c]
                for c in range(ncols)]
        scale = min((bot - top - gap * (len(col) - 1)) / total
                    for col in cols)
        # node bars: deck order within the column, column centered
        pos = {}  # node index -> (x, y_top, height)
        for c, col in enumerate(cols):
            col_h = total * scale + gap * (len(col) - 1)
            cy = top + (bot - top - col_h) / 2
            for i in col:
                h = totals[i] * scale
                pos[i] = (col_x[c], cy, h)
                cy += h + gap
        center = {i: pos[i][1] + pos[i][2] / 2 for i in pos}
        # stack each flow along its two node bars, ordered by the
        # other endpoint's center (crossing-minimal for this layout)
        src_off, dst_off = {}, {}
        for i in range(len(nodes)):
            out_f = sorted((fi for fi, f in enumerate(flows)
                            if f['from'] == i),
                           key=lambda fi: center[flows[fi]['to']])
            acc = pos[i][1]
            for fi in out_f:
                src_off[fi] = acc
                acc += float(flows[fi]['value']) * scale
            in_f = sorted((fi for fi, f in enumerate(flows)
                           if f['to'] == i),
                          key=lambda fi: center[flows[fi]['from']])
            acc = pos[i][1]
            for fi in in_f:
                dst_off[fi] = acc
                acc += float(flows[fi]['value']) * scale
        slot = {}  # palette slot: the node's order within its column
        for col in cols:
            for k, i in enumerate(col):
                slot[i] = k

        def flow_color(fi):
            if hl is not None:
                return self.s['accent'] if fi == hl else gray_ctx
            src = flows[fi]['from']
            return _mix(page_bg, palette[slot[src] % len(palette)], 0.55)

        def bez(p0, p1, p2, p3, t):
            u = 1 - t
            return (u ** 3 * p0[0] + 3 * u * u * t * p1[0]
                    + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
                    u ** 3 * p0[1] + 3 * u * u * t * p1[1]
                    + 3 * u * t * t * p2[1] + t ** 3 * p3[1])

        drawn, labels, pending = [], [], []
        for fi, f in enumerate(flows):
            xa = pos[f['from']][0] + bar_w
            xb = pos[f['to']][0]
            thick = float(f['value']) * scale
            ya, yb = src_off[fi], dst_off[fi]
            xm = (xa + xb) / 2
            pts = [bez((xa, ya), (xm, ya), (xm, yb), (xb, yb), t / 24)
                   for t in range(25)]
            pts += [bez((xb, yb + thick), (xm, yb + thick),
                        (xm, ya + thick), (xa, ya + thick), t / 24)
                    for t in range(25)]
            fb = slide.shapes.build_freeform(
                round(pts[0][0] * 1000), round(pts[0][1] * 1000),
                scale=Inches(1) / 1000)
            fb.add_line_segments([(round(px * 1000), round(py * 1000))
                                  for px, py in pts[1:]], close=True)
            band = fb.convert_to_shape()
            band.fill.solid()
            band.fill.fore_color.rgb = C(flow_color(fi))
            band.line.fill.background()
            band.shadow.inherit = False
            drawn.append(_no_shadow(band))
            if thick >= 0.20:
                pending.append((fi, xa, xb, ya, yb, thick))
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        # flow values on the band centerline, drawn after every band
        # so a crossing band never covers a number; a label that
        # would collide with an already-placed one slides along its
        # own band (t = 0.5 -> 0.32 / 0.68) instead of stacking
        placed = []
        for fi, xa, xb, ya, yb, thick in pending:
            xm = (xa + xb) / 2
            for t in (0.5, 0.32, 0.68, 0.2, 0.8):
                lx, ly = bez((xa, ya), (xm, ya), (xm, yb), (xb, yb), t)
                ly += thick / 2
                if all(abs(lx - px) > 0.55 or abs(ly - py) > 0.30
                       for px, py in placed):
                    break
            placed.append((lx, ly))
            story = hl is not None and fi == hl
            col = flow_color(fi)
            tcol = (page_bg if story
                    and _contrast(col, page_bg) >= 3.0
                    else self.s['ink'])
            labels.append(add_text(
                slide, Inches(lx - 0.6), Inches(ly - 0.14),
                Inches(1.2), Inches(0.28),
                [{'text': num(float(flows[fi]['value'])), 'size': 10.5,
                  'bold': story, 'color': tcol,
                  'font': self.s['body_font'],
                  'ea': self.s.get('ea_font'),
                  'align': PP_ALIGN.CENTER}],
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        # node bars over the band ends; story endpoints take accent
        story_nodes = ({flows[hl]['from'], flows[hl]['to']}
                       if hl is not None and 0 <= hl < len(flows)
                       else set())
        bars = []
        for i, n in enumerate(nodes):
            x, ny, h = pos[i]
            bars.append(add_rect(
                slide, Inches(x), Inches(ny), Inches(bar_w),
                Inches(max(h, 0.02)),
                self.s['accent'] if i in story_nodes else self.s['ink']))
        self.anim_step(*bars, effect='fade', dur=0.5, delay=0.15)
        # node labels: name bold + total with unit, beside the bar
        for i, n in enumerate(nodes):
            x, ny, h = pos[i]
            c = int(n['column'])
            txt = f"{n['name']}  {num(totals[i])}{unit}"
            story = i in story_nodes
            line = {'text': txt, 'size': 12.5, 'bold': story,
                    'color': (self.s['accent'] if story
                              else self.s['ink']),
                    'font': self.s['body_font'],
                    'ea': self.s.get('ea_font')}
            if c == 0:
                bx, bw, al = 0.92, x - 0.14 - 0.92, PP_ALIGN.RIGHT
            elif c == ncols - 1:
                bx, bw, al = x + bar_w + 0.14, 9.20 - x - bar_w - 0.14, \
                    PP_ALIGN.LEFT
            else:  # middle column: centered on the node, knocked out
                bw = min(1.9, 0.30 + len(txt) * 0.115)
                bx, al = x + bar_w / 2 - bw / 2, PP_ALIGN.CENTER
                chip = add_rect(slide, Inches(bx), Inches(center[i] - 0.16),
                                Inches(bw), Inches(0.32), page_bg)
                labels.append(_no_shadow(chip))
            line['align'] = al
            labels.append(add_text(
                slide, Inches(bx), Inches(center[i] - 0.15),
                Inches(bw), Inches(0.3), [line], align=al,
                anchor=MSO_ANCHOR.MIDDLE))
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)

    def _scatter(self, slide, item, y):
        """Scatter / bubble chart: the positioning chart — each category
        is one point placed by two numbers (x, y), so the cloud itself
        is the argument (clusters, outliers, who sits in the attractive
        quadrant). Series are the axes, not the entities: series[0] is
        the x values (its name is the x-axis title, unit included),
        series[1] the y values, and an optional series[2] turns it into
        a bubble chart — the third value sizes the bubble by AREA
        (diameter ∝ sqrt(value), diagram-design's bubble contract; a
        value twice as large gets twice the area, not twice the
        diameter). No gridlines, no legend: both axes carry three ticks
        (lo / mid / hi) with the unit in the axis title, every point is
        directly labelled by name (labels spread vertically so close
        neighbours never stack, with a hairline leader when a label
        drifts off its point's row). Optional "quadrants": true draws
        dashed hairline reference lines at the axis midpoints, or
        {"x": v, "y": v} at meaningful thresholds (a target, a
        benchmark — never an arbitrary midpoint); the lines divide the
        plot, they never fill it (open composition: no quadrant fills,
        no card array). With "highlight": i the story point keeps the
        accent and every other point goes context gray — the
        chart-highlight rule, same as bar/funnel/slope/dumbbell; without
        a highlight every point is accent (points are small, the accent
        stays inside the 60-30-10 budget)."""
        import math
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        xs = [float(v) for v in sers[0]['values']]
        ys = [float(v) for v in sers[1]['values']]
        sizes = ([float(v) for v in sers[2]['values']]
                 if len(sers) == 3 else None)
        xlab = str(sers[0].get('name', ''))
        ylab = str(sers[1].get('name', ''))
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        line_col = self.s.get('line', 'D9D9D9')
        n = len(cats)

        def domain(vals):
            lo_v, hi_v = min(vals), max(vals)
            pad = (hi_v - lo_v) * 0.10 or 1.0
            if lo_v >= 0:
                # positive data: 0 when the data hugs it, else a nice
                # floor below the data (never force 0 on a 17-41 range)
                lo = 0.0 if lo_v - pad <= 0 else self._nice_floor_pos(lo_v - pad)
            else:
                # negative data: a nice floor below the data — 0 is
                # inside the plot here, never the low end
                lo = self._nice_floor(lo_v - pad)
            hi = self._nice_ceil(hi_v + pad)
            if hi <= lo:
                hi = lo + 1.0
            return lo, hi

        xlo, xhi = domain(xs)
        ylo, yhi = domain(ys)
        # all geometry below is plain float inches (y arrives as EMU —
        # never re-wrap an EMU Length in Inches(), it multiplies twice)
        y0 = y / 914400.0
        px0, px1 = 1.30, 9.00
        ptop, pbot = y0 + 0.40, y0 + 3.85

        def X(v):
            return px0 + (v - xlo) / (xhi - xlo) * (px1 - px0)

        def Y(v):
            return pbot - (v - ylo) / (yhi - ylo) * (pbot - ptop)

        drawn, labels = [], []
        # quadrant reference lines first (under the points): dashed
        # hairlines at the axis midpoints, or at the given thresholds
        q = ch.get('quadrants')
        if q is not None:
            if q is True:
                qx, qy = (xlo + xhi) / 2, (ylo + yhi) / 2
            else:
                qx, qy = float(q.get('x')), float(q.get('y'))
            for (ax, ay, bx, by) in ((X(qx), ptop, X(qx), pbot),
                                     (px0, Y(qy), px1, Y(qy))):
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    Inches(ax), Inches(ay), Inches(bx), Inches(by))
                conn.line.color.rgb = C(line_col)
                conn.line.width = Pt(0.75)
                conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                conn.shadow.inherit = False
                drawn.append(conn)
        # axes: hairlines on the plot's left and bottom edges (no grid)
        add_rect(slide, Inches(px0), Inches(ptop), Pt(0.75),
                 Inches(pbot - ptop), line_col)
        add_rect(slide, Inches(px0), Inches(pbot), Inches(px1 - px0),
                 Pt(0.75), line_col)
        # ticks: lo / mid / hi per axis (the unit lives in the axis title);
        # the mid tick is rounded to a whole number when both ends are
        # whole (a "100.5" mid tick is exact but reads as noise) — the
        # label sits at the rounded value's true position
        def mid_tick(lo, hi):
            m = (lo + hi) / 2
            if lo == int(lo) and hi == int(hi) and m != int(m):
                r = math.floor(m + 0.5)
                if lo < r < hi:
                    return float(r)
            return m

        xmid, ymid = mid_tick(xlo, xhi), mid_tick(ylo, yhi)
        for v, al in ((xlo, PP_ALIGN.LEFT), (xmid, PP_ALIGN.CENTER),
                      (xhi, PP_ALIGN.RIGHT)):
            ax = px0 if al == PP_ALIGN.LEFT else (
                px1 - 1.0 if al == PP_ALIGN.RIGHT else (px0 + px1) / 2 - 0.5)
            add_text(slide, Inches(ax), Inches(pbot + 0.06), Inches(1.0),
                     Inches(0.26),
                     [{'text': f"{num(v)}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': al}], align=al)
        for v in (ylo, ymid, yhi):
            add_text(slide, Inches(px0 - 0.68), Inches(Y(v) - 0.13),
                     Inches(0.6), Inches(0.26),
                     [{'text': f"{num(v)}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': PP_ALIGN.RIGHT}], align=PP_ALIGN.RIGHT,
                     anchor=MSO_ANCHOR.MIDDLE)
        # bubble diameters: area ∝ value, clamped to a readable band;
        # a plain scatter is one fixed dot size
        if sizes is not None:
            smin, smax = min(sizes), max(sizes)

            def diam(s):
                if smax <= smin:
                    return 0.30
                return 0.16 + 0.46 * math.sqrt((s - smin) / (smax - smin))
        else:
            def diam(s):
                return 0.16

        pts = []
        for i, (name, xv, yv) in enumerate(zip(cats, xs, ys)):
            story = hl is not None and i == hl
            if hl is not None and not story:
                col, lab_col = gray_ctx, self.s['muted']
            elif story:
                col, lab_col = self.s['accent'], self.s['ink']
            else:
                col, lab_col = self.s['accent'], self.s['ink']
            d = diam(sizes[i]) if sizes is not None else 0.16
            cx, cy = X(xv), Y(yv)
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                Inches(d), Inches(d))
            dot.fill.solid()
            dot.fill.fore_color.rgb = C(col)
            dot.line.fill.background()
            dot.shadow.inherit = False
            drawn.append(dot)
            pts.append({'i': i, 'name': name, 'cx': cx, 'cy': cy, 'd': d,
                        'story': story, 'col': lab_col})
        # labels: right of the dot, left when the dot hugs the right
        # edge; then a vertical de-collision pass (labels only float —
        # the dots stay on their true coordinates)
        LW, LH, GAP = 1.70, 0.26, 0.28
        items = []
        for p in pts:
            if p['cx'] + p['d'] / 2 + 0.06 + LW > px1 + 0.10:
                lx, al = p['cx'] - p['d'] / 2 - 0.06 - LW, PP_ALIGN.RIGHT
            else:
                lx, al = p['cx'] + p['d'] / 2 + 0.06, PP_ALIGN.LEFT
            items.append(dict(p, lx=lx, al=al, ly=p['cy']))
        items.sort(key=lambda t: t['ly'])
        for k in range(1, len(items)):
            if items[k]['ly'] < items[k - 1]['ly'] + GAP:
                items[k]['ly'] = items[k - 1]['ly'] + GAP
        # if the chain ran past the bottom, shift the whole chain up
        # (labels spread across the full band, leaders carry the rest);
        # if that pushes the first label above the top, shift back down
        # and re-enforce the gap — with <=12 labels the band always fits
        if items and items[-1]['ly'] > pbot - LH / 2:
            sh = items[-1]['ly'] - (pbot - LH / 2)
            for t in items:
                t['ly'] -= sh
        if items and items[0]['ly'] < ptop + LH / 2:
            sh = (ptop + LH / 2) - items[0]['ly']
            for t in items:
                t['ly'] += sh
            for k in range(1, len(items)):
                if items[k]['ly'] < items[k - 1]['ly'] + GAP:
                    items[k]['ly'] = items[k - 1]['ly'] + GAP
        for t in items:
            t['ly'] = max(ptop + LH / 2, min(pbot - LH / 2, t['ly']))
        for t in items:
            lbox = add_text(
                slide, Inches(t['lx']), Inches(t['ly'] - LH / 2),
                Inches(LW), Inches(LH),
                [{'text': t['name'], 'size': 11.5, 'bold': t['story'],
                  'color': t['col'], 'font': self.s['body_font'],
                  'ea': self.s.get('ea_font'), 'align': t['al']}],
                align=t['al'], anchor=MSO_ANCHOR.MIDDLE)
            labels.append(lbox)
            # leader: only when the label drifted off its dot's row, so
            # the reader never has to guess which dot a name belongs to;
            # it runs from the dot's near edge to the label's near edge
            if abs(t['ly'] - t['cy']) > 0.08:
                if t['al'] == PP_ALIGN.LEFT:  # label right of the dot
                    near_x, far_x = t['lx'], t['cx'] + t['d'] / 2
                else:  # label left of the dot
                    near_x, far_x = t['lx'] + LW, t['cx'] - t['d'] / 2
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    Inches(far_x), Inches(t['cy']),
                    Inches(near_x), Inches(t['ly']))
                conn.line.color.rgb = C(self.s['muted'])
                conn.line.width = Pt(0.75)
                conn.shadow.inherit = False
                drawn.append(conn)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # axis titles: x title centred under the ticks (with the bubble
        # size key appended when there is one); y title rotated on the
        # left edge, like matrix's y-axis poles
        caption = xlab
        if sizes is not None:
            caption += ' · ' + chrome(self.lang, 'bubble_size',
                                      name=sers[2].get('name', ''))
        add_text(slide, Inches(px0), Inches(pbot + 0.34), Inches(px1 - px0),
                 Inches(0.26),
                 [{'text': caption, 'size': 11, 'color': self.s['muted'],
                   'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                   'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
        if ylab:
            box = add_text(slide, Inches(-0.35),
                           Inches((ptop + pbot) / 2 - 0.65),
                           Inches(2.2), Inches(0.26),
                           [{'text': ylab, 'size': 11, 'color': self.s['muted'],
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font'),
                             'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
            box.text_frame.word_wrap = False
            box.rotation = 270
            self.anim_step(box, effect='fade', dur=0.4, delay=0.2)

    def _combo(self, slide, item, y):
        """Combo / dual-axis chart: one volume measure as bars on the
        left axis, one rate measure as a line on the right axis, sharing
        the time categories — the two-measures-one-page chart (volume
        and rate move together but live on different scales, so one axis
        would squash the other). Bars are native rectangles from the
        zero line, the line is native connectors + dots; both axes carry
        lo/mid/hi ticks and a title naming the measure WITH its unit,
        and every line point is directly labelled — the two scales are
        independent, so a crossing means nothing and no value is ever
        read off an axis by eye. The left (bar) axis always starts at 0
        (a truncated bar lies about the volumes); the right (line) axis
        takes a nice floor like a line chart (a 33-45% rate plotted
        from 0 wastes two thirds of the plot and hides the movement).
        With "highlight": i the story period keeps the accent bar and
        an enlarged dot, every other bar goes context gray — the
        chart-highlight rule, same as bar/funnel/slope/dumbbell; the
        line itself stays accent throughout (it is one thread, not a
        set of bars). Without a highlight every bar is ink and the line
        is accent. Labels: line values are always labelled above their
        points (the rate axis is the second read path, not the first);
        bar values are labelled when "labels" is set or a highlight is
        set. A line label that would hit the title row or a bar's value
        label drops below its point, and any label landing on a bar
        body gets a page-bg knockout behind it (the lollipop
        precedent) — text never sits on a fill unprotected. A bar at
        the axis max has its label moved inside the bar top, on a chip,
        rather than into the title row."""
        import math
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        bars = [float(v) for v in sers[0]['values']]
        line = [float(v) for v in sers[1]['values']]
        bar_lab = str(sers[0].get('name', ''))
        line_lab = str(sers[1].get('name', ''))
        hl = ch.get('highlight')
        show_bar_labels = bool(ch.get('labels', hl is not None))
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        line_col = self.s.get('line', 'D9D9D9')
        n = len(cats)
        # left scale: bars from 0, nice ceiling
        hi_b = self._nice_ceil(max(bars))
        # right scale: scatter's domain rule — a padded nice floor/ceil,
        # 0 only when the data hugs it (never force 0 on a 33-45% rate);
        # the pad is 5%, not scatter's 10%: the coarse 1/2/5/10 steps
        # already round the ends, and a 10% pad pushes a max of 49 over
        # the 50 line, after which the ceiling jumps to 100 and the line
        # is squashed into the bottom third of the plot
        def domain(vals):
            lo_v, hi_v = min(vals), max(vals)
            pad = (hi_v - lo_v) * 0.05 or 1.0
            if lo_v >= 0:
                lo = 0.0 if lo_v - pad <= 0 else self._nice_floor_pos(lo_v - pad)
            else:
                lo = self._nice_floor(lo_v - pad)
            hi = self._nice_ceil(hi_v + pad)
            if hi <= lo:
                hi = lo + 1.0
            return lo, hi
        lo_l, hi_l = domain(line)
        # all geometry below is plain float inches (y arrives as EMU —
        # never re-wrap an EMU Length in Inches(), it multiplies twice)
        y0 = y / 914400.0
        px0, px1 = 1.30, 8.55
        # a bracket annotation reserves its own row above the axis
        # titles; the plot gives up the height, nothing overlaps
        has_bracket = any(a.get('kind') == 'bracket'
                          for a in ch.get('annotations') or [])
        shift = 0.42 if has_bracket else 0.0
        ptop, pbot = y0 + 0.55 + shift, y0 + 3.85
        slot = (px1 - px0) / n
        bar_w = slot * 0.55

        def YB(v):
            return pbot - v / hi_b * (pbot - ptop)

        def YL(v):
            return pbot - (v - lo_l) / (hi_l - lo_l) * (pbot - ptop)

        def mid_tick(lo, hi):
            m = (lo + hi) / 2
            if lo == int(lo) and hi == int(hi) and m != int(m):
                r = math.floor(m + 0.5)
                if lo < r < hi:
                    return float(r)
            return m

        drawn, labels = [], []
        centers = [px0 + slot * (i + 0.5) for i in range(n)]
        self._annotations(slide, item, centers, slot, ptop, pbot, [],
                          y0 + 0.36, phase='band')
        # axes: hairlines on the plot's left, right and bottom edges (no grid)
        add_rect(slide, Inches(px0), Inches(ptop), Pt(0.75),
                 Inches(pbot - ptop), line_col)
        add_rect(slide, Inches(px1), Inches(ptop), Pt(0.75),
                 Inches(pbot - ptop), line_col)
        add_rect(slide, Inches(px0), Inches(pbot), Inches(px1 - px0),
                 Pt(0.75), line_col)
        # ticks: lo / mid / hi per axis (the unit lives in the axis title)
        for v in (0.0, mid_tick(0.0, hi_b), hi_b):
            add_text(slide, Inches(px0 - 0.68), Inches(YB(v) - 0.13),
                     Inches(0.6), Inches(0.26),
                     [{'text': f"{num(v)}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': PP_ALIGN.RIGHT}], align=PP_ALIGN.RIGHT,
                     anchor=MSO_ANCHOR.MIDDLE)
        for v in (lo_l, mid_tick(lo_l, hi_l), hi_l):
            add_text(slide, Inches(px1 + 0.08), Inches(YL(v) - 0.13),
                     Inches(0.6), Inches(0.26),
                     [{'text': f"{num(v)}", 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': PP_ALIGN.LEFT}], align=PP_ALIGN.LEFT,
                     anchor=MSO_ANCHOR.MIDDLE)
        # axis titles: left title over the left axis, right title over
        # the right axis — placement alone says which axis is which
        add_text(slide, Inches(px0 - 0.68), Inches(y0 + 0.08 + shift), Inches(3.5),
                 Inches(0.26),
                 [{'text': bar_lab, 'size': 11, 'color': self.s['muted'],
                   'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                   'align': PP_ALIGN.LEFT}], align=PP_ALIGN.LEFT)
        add_text(slide, Inches(px1 + 0.68 - 3.5), Inches(y0 + 0.08 + shift), Inches(3.5),
                 Inches(0.26),
                 [{'text': line_lab, 'size': 11, 'color': self.s['muted'],
                   'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                   'align': PP_ALIGN.RIGHT}], align=PP_ALIGN.RIGHT)
        # category labels under the axis
        for i, c in enumerate(cats):
            cx = px0 + slot * (i + 0.5)
            story = hl is not None and i == hl
            add_text(slide, Inches(cx - slot / 2), Inches(pbot + 0.06),
                     Inches(slot), Inches(0.26),
                     [{'text': c, 'size': 11, 'bold': story,
                       'color': self.s['ink'] if story else self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': PP_ALIGN.CENTER}], align=PP_ALIGN.CENTER)
        # bars
        bar_tops = []
        for i, v in enumerate(bars):
            cx = px0 + slot * (i + 0.5)
            story = hl is not None and i == hl
            if hl is not None and not story:
                col = gray_ctx
            elif story:
                col = self.s['accent']
            else:
                col = self.s['ink']
            top = YB(v)
            bar_tops.append(top)
            if pbot - top > 0.01:  # float inches here — not Pt(1) (EMU)
                bar = add_rect(slide, Inches(cx - bar_w / 2), Inches(top),
                               Inches(bar_w), Inches(pbot - top), col)
                drawn.append(bar)
        # line: connectors first (under the dots), then dots
        pts = [(px0 + slot * (i + 0.5), YL(v)) for i, v in enumerate(line)]
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            conn = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT,
                Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            conn.line.color.rgb = C(self.s['accent'])
            conn.line.width = Pt(2.75)
            conn.shadow.inherit = False
            drawn.append(conn)
        for i, (cx, cy) in enumerate(pts):
            story = hl is not None and i == hl
            d = 0.18 if story else 0.13
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                Inches(d), Inches(d))
            dot.fill.solid()
            dot.fill.fore_color.rgb = C(self.s['accent'])
            dot.line.fill.background()
            dot.shadow.inherit = False
            drawn.append(dot)
        # label positions first, then draw: a bar at the axis max pushes
        # its label inside the bar top, and a line label sharing that
        # slot drops below the inside label rather than over it
        LW, LH = 0.95, 0.26
        line_ly = []
        for i, v in enumerate(line):
            cx, cy = pts[i]
            above = True
            if cy - 0.30 < ptop + 0.02:
                above = False
            elif show_bar_labels and bar_tops[i] - 0.24 < cy < bar_tops[i] + 0.28:
                above = False
            line_ly.append(cy - 0.30 if above else cy + 0.04)
        bar_ly, bar_inside = [], []
        for i, v in enumerate(bars):
            top = bar_tops[i]
            inside = show_bar_labels and top - 0.28 < ptop + 0.02
            bar_inside.append(inside)
            bar_ly.append(top + 0.04 if inside else top - 0.28)
            if inside and abs(line_ly[i] - (top + 0.04)) < LH:
                line_ly[i] = top + 0.34
        for i, v in enumerate(line):
            cx, cy = pts[i]
            story = hl is not None and i == hl
            vtxt = f"{num(v)}"
            ly = line_ly[i]
            # knockout: the label sits on a bar body whenever its box
            # dips below the bar top — a chip of page bg behind the text
            if ly < pbot and ly + LH > bar_tops[i]:
                kw = min(0.95, 0.16 + 0.11 * len(vtxt))
                knock = add_rect(slide, Inches(cx - kw / 2), Inches(ly),
                                 Inches(kw), Inches(LH), self.page_bg(item))
                drawn.append(knock)
            lbox = add_text(slide, Inches(cx - LW / 2), Inches(ly),
                            Inches(LW), Inches(LH),
                            [{'text': vtxt, 'size': 11.5, 'bold': story,
                              'color': self.s['ink'], 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(lbox)
        if show_bar_labels:
            for i, v in enumerate(bars):
                cx = px0 + slot * (i + 0.5)
                story = hl is not None and i == hl
                vtxt = f"{num(v)}"
                ly = bar_ly[i]
                if bar_inside[i]:
                    kw = min(0.95, 0.16 + 0.11 * len(vtxt))
                    knock = add_rect(slide, Inches(cx - kw / 2), Inches(ly),
                                     Inches(kw), Inches(LH), self.page_bg(item))
                    drawn.append(knock)
                lbox = add_text(slide, Inches(cx - LW / 2), Inches(ly),
                                Inches(LW), Inches(LH),
                                [{'text': vtxt, 'size': 11, 'bold': story,
                                  'color': self.s['ink'], 'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
                labels.append(lbox)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # callouts anchor on the line points (the rate thread)
        self._annotations(slide, item, centers, slot, ptop, pbot, pts,
                          y0 + 0.36, phase='front', min_y=y0 + 0.48)

    def _waterfall(self, slide, item, y):
        """Waterfall / bridge chart: a start total bridged to an end total
        by signed steps — the bridge chart (diagram-design's waterfall:
        "a start total bridged to an end total by signed contributions").
        Categories are the steps in order: first = start total, last =
        end total, middle = signed changes; values[0] and values[-1] are
        absolute levels, the rest are deltas, and the books must balance
        (lint enforces end == start + sum(changes)). Totals stand on the
        zero baseline in ink, increases float up in accent, decreases hang
        down in muted, hairline connectors carry the running
        total from bar to bar, and every bar is directly labelled (signed
        delta on a step, absolute value on a total) so no axis numbers are
        needed beyond the zero baseline. With "highlight": i the story
        step keeps its own color and every other bar goes context gray —
        the chart-highlight rule, same as bar/funnel/slope/dumbbell."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        vals = [float(v) for v in ch['series'][0]['values']]
        unit = ch.get('unit', '')
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        sem = self._semantic(ch)
        n = len(cats)
        # running totals: R[0] is the start level, each step lands on the
        # next level, R[-1] is the end level (== values[-1] by the lint)
        run = [vals[0]]
        for v in vals[1:-1]:
            run.append(run[-1] + v)
        run.append(vals[-1])
        lo = min(0.0, min(run))
        hi = max(run)
        if lo >= 0:
            lo, hi = 0.0, self._nice_ceil(hi)
        else:
            pad = (hi - lo) * 0.10 or 1.0
            lo, hi = self._nice_floor(lo - pad), self._nice_ceil(hi + pad)
        if hi <= lo:
            hi = lo + 1.0
        x0, x1 = 0.75, 9.05
        top, bot = y + Inches(0.80), y + Inches(4.10)

        def Y(v):
            return bot - (v - lo) / (hi - lo) * (bot - top)

        pitch = (x1 - x0) / n
        bar_w = pitch * 0.62
        drawn, labels = [], []
        y0 = y / 914400.0
        centers = [x0 + pitch * (i + 0.5) for i in range(n)]
        anchors = []
        self._annotations(slide, item, centers, pitch, y0 + 0.80,
                          y0 + 4.10, [], y0 + 0.34, phase='band')
        for i, (c, v) in enumerate(zip(cats, vals)):
            cx = x0 + pitch * (i + 0.5)
            left = cx - bar_w / 2
            total = i in (0, n - 1)
            if total:
                y_top, y_bot = Y(v), Y(0.0)
                col = self.s['ink']
                vtxt = f"{num(v)}{unit}"
            elif v > 0:
                y_top, y_bot = Y(run[i]), Y(run[i - 1])
                col = sem[0] if sem else self.s['accent']
                vtxt = f"+{num(v)}{unit}"
            else:
                y_top, y_bot = Y(run[i - 1]), Y(run[i])
                col = sem[1] if sem else self.s['muted']
                vtxt = f"−{num(abs(v))}{unit}"
            if y_bot < y_top:
                y_top, y_bot = y_bot, y_top
            anchors.append((cx, y_top / 914400.0))
            story = hl is not None and i == hl
            # semantic mode never grays a step (sign is the meaning);
            # the story bar takes an ink outline instead
            fill = col if hl is None or story or sem else gray_ctx
            rect = add_rect(slide, Inches(left), y_top, Inches(bar_w),
                            max(y_bot - y_top, Pt(1)), fill,
                            line=self.s['ink'] if sem and story else None)
            if sem and story:
                rect.line.width = Pt(1.5)
            drawn.append(rect)
            # connector: the running total carried to the next bar, at the
            # level the next bar starts from
            if i < n - 1:
                conn = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    Inches(left + bar_w), Y(run[i]),
                    Inches(left + pitch), Y(run[i]))
                conn.line.color.rgb = C(self.s.get('line', 'D9D9D9'))
                conn.line.width = Pt(1)
                conn.shadow.inherit = False
                drawn.append(conn)
            # value label above the bar's top edge (position-based, so a
            # hanging decrease never collides with the category labels)
            lbox = add_text(slide, Inches(cx - pitch / 2), y_top - Inches(0.30),
                            Inches(pitch), Inches(0.3),
                            [{'text': vtxt, 'size': 12, 'bold': story,
                              'color': self.s['ink'] if story or hl is None
                              else self.s['muted'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                            align=PP_ALIGN.CENTER)
            labels.append(lbox)
            # step name under the bar, on the baseline
            cbox = add_text(slide, Inches(cx - pitch / 2), bot + Inches(0.08),
                            Inches(pitch), Inches(0.3),
                            [{'text': c, 'size': 11.5, 'bold': bool(sem and story),
                              'color': self.s['ink'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                            align=PP_ALIGN.CENTER)
            labels.append(cbox)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # zero baseline: the level every total stands on and every step
        # leaves from / returns to
        add_rect(slide, Inches(x0), Y(0.0), Inches(x1 - x0), Pt(0.75),
                 self.s.get('line', 'D9D9D9'))
        # callouts anchor on the bar tops
        self._annotations(slide, item, centers, pitch, y0 + 0.80,
                          y0 + 4.10, anchors, y0 + 0.34, phase='front',
                          min_y=y0 + 0.42)

    def _composition(self, slide, item, y):
        """100% composition bar: one bar per group, each bar one whole —
        the compare-compositions chart (the segmented/100%-stacked bar:
        every bar is the same length, so only the mix differs). Categories
        are the parts (2-5, deck order — keep the story part at an end:
        only the first and last segments share a baseline across rows,
        so middle segments are hard to compare precisely), series are the
        groups (1-3 rows, e.g. this year vs next year). Values are
        percents and every row sums to exactly 100 (lint enforces it).
        Segments are native rectangles with a hairline bg gap between
        them; a segment wide enough carries its own "name  %" label
        inside (narrow ones carry just the %, slivers carry nothing —
        the legend below names every part); a 0/50/100 scale sits under
        the last row so the eye has a reference without an axis. With
        "highlight": i the story part keeps the accent and every other
        segment goes context gray — the chart-highlight rule, same as
        bar/funnel/slope/dumbbell."""
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        sers = ch['series']
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        palette = categorical_palette(self.s)

        def scol(i):
            if hl is not None:
                return self.s['accent'] if i == hl else gray_ctx
            return palette[i % len(palette)]

        x0, x1 = 2.20, 9.05
        bar_w = x1 - x0
        bar_h, pitch = 0.52, 1.02
        n = len(sers)
        # the legend may need two rows when five long names do not fit
        # one — reserve the space up front so the block stays centered
        leg_w = sum(0.30 + len(c) * 0.165 + 0.35 for c in cats)
        leg_rows = 1 if leg_w <= bar_w else 2
        block_h = n * pitch + 0.30 + 0.42 + (0.34 if leg_rows == 2 else 0)
        top = y + Inches(0.35) + (Inches(4.10) - Inches(block_h)) / 2
        drawn, labels = [], []
        for r, ser in enumerate(sers):
            vals = [float(v) for v in ser['values'][:len(cats)]]
            cy = top + Inches(pitch * r) + Inches(bar_h / 2)
            # group name, right-aligned in the left column
            nbox = add_text(slide, MARGIN, cy - Inches(0.15), Inches(1.10),
                            Inches(0.3),
                            [{'text': str(ser.get('name', '')), 'size': 12.5,
                              'bold': True, 'color': self.s['ink'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': PP_ALIGN.RIGHT}],
                            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(nbox)
            x = x0
            for i, (c, v) in enumerate(zip(cats, vals)):
                w = bar_w * v / 100.0
                col = scol(i)
                story = hl is not None and i == hl
                gap = 0.02 if i < len(cats) - 1 else 0.0
                rect = add_rect(slide, Inches(x), cy - Inches(bar_h / 2),
                                Inches(max(w - gap, 0.01)), Inches(bar_h), col)
                drawn.append(rect)
                # direct label inside the segment when it fits: wide
                # segments carry "name  %", medium ones just the %
                tcol = (self.s['bg'] if _contrast(col, self.s['bg']) >= 3.0
                        else self.s['ink'])
                if w >= 1.00:
                    txt = f"{c}  {num(v)}%"
                elif w >= 0.40:
                    txt = f"{num(v)}%"
                else:
                    txt = ''
                if txt:
                    lbox = add_text(slide, Inches(x), cy - Inches(0.15),
                                    Inches(w - gap), Inches(0.3),
                                    [{'text': txt, 'size': 11, 'bold': story,
                                      'color': tcol, 'font': self.s['body_font'],
                                      'ea': self.s.get('ea_font'),
                                      'align': PP_ALIGN.CENTER}],
                                    align=PP_ALIGN.CENTER,
                                    anchor=MSO_ANCHOR.MIDDLE)
                    labels.append(lbox)
                x += w
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        # 0/50/100 scale under the last bar: the only axis this chart
        # needs (the bars are already normalized to one whole)
        sy = top + Inches(pitch * (n - 1)) + Inches(bar_h) + Inches(0.26)
        add_rect(slide, Inches(x0), sy, Inches(bar_w), Pt(0.75),
                 self.s.get('line', 'D9D9D9'))
        for frac, txt, al in ((0.0, '0%', PP_ALIGN.LEFT),
                              (0.5, '50%', PP_ALIGN.CENTER),
                              (1.0, '100%', PP_ALIGN.RIGHT)):
            tx = x0 + bar_w * frac
            add_rect(slide, Inches(tx), sy - Inches(0.04), Pt(0.75),
                     Inches(0.10), self.s.get('line', 'D9D9D9'))
            bx = tx - 0.5 if al == PP_ALIGN.CENTER else (tx - 1.0 if al == PP_ALIGN.RIGHT else tx)
            add_text(slide, Inches(bx), sy + Inches(0.08), Inches(1.0), Inches(0.3),
                     [{'text': txt, 'size': 10, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'align': al}], align=al)
        # legend: swatch + part name, flowed across the bar width
        # (wraps to a second line when five long names do not fit one)
        ly = sy + Inches(0.42)
        lx = x0
        for i, c in enumerate(cats):
            ew = 0.30 + len(c) * 0.165 + 0.35
            if lx + ew > x1 + 0.01 and lx > x0:
                lx = x0
                ly += Inches(0.34)
            add_rect(slide, Inches(lx), ly + Inches(0.03),
                     Inches(0.22), Inches(0.22), scol(i))
            add_text(slide, Inches(lx + 0.30), ly, Inches(len(c) * 0.165 + 0.2),
                     Inches(0.3),
                     [{'text': c, 'size': 11.5, 'color': self.s['ink'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
            lx += ew

    def _donut(self, slide, item, y, bg):
        """Donut chart: the only circular composition form — a single
        whole drawn as a ring (native PIE slices + a bg-colored disc
        punching the hole, so the center stays open for the story
        number). Categories are the parts (2-5, deck order — largest
        first, starting at 12 o'clock, clockwise), values are percents
        summing to exactly 100, one series only. With "highlight": i
        (REQUIRED — a donut without a story part is a pie chart, and
        pie charts are banned) the story part keeps the accent and
        every other segment goes context gray; a 2-degree hairline gap
        between segments keeps adjacent gray segments readable (the
        same bg-seam trick as composition). Each part is directly
        labelled outside the ring ("name  %", leader tick pointing at
        the segment middle, labels spread apart like slope's so close
        neighbours never collide); the center carries the story part's
        share as a big number + its name — the center number is the
        reason to pick a donut over a waffle."""
        import math
        ch = item['chart']
        cats = [str(c) for c in ch['categories']]
        vals = [float(v) for v in ch['series'][0]['values']]
        n = len(cats)
        hl = ch.get('highlight')
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        # all geometry below is plain float inches (y arrives as EMU —
        # never re-wrap an EMU Length in Inches(), it multiplies twice)
        y0 = y / 914400.0
        d = 3.30
        cx, cy = 5.00, y0 + 2.35
        gap = 1.0  # degrees shaved off each side of every segment

        def arc_pieces(a0, span):
            """(start, end) pairs in [0, 360) for one segment, gap-shrunk
            at its true ends only — a segment crossing 12 o'clock splits
            into two PIE shapes (LibreOffice renders angles past 360 as
            a full disc, so no end angle may exceed 360)."""
            s, e = a0 + gap, a0 + span - gap
            if e - s <= 0.5:
                s, e = a0, a0 + span
            if e < 360:
                return [(s % 360, e % 360)]
            if s < 360:
                out = [(s, 360.0)]
                if e - 360 > 0.5:
                    out.append((0.0, e - 360))
                return out
            return [(s % 360, e % 360)]

        drawn = []
        a = 270.0  # 12 o'clock, clockwise
        mids = []
        for i, v in enumerate(vals):
            span = 3.6 * v
            mids.append(a + span / 2.0)
            col = self.s['accent'] if i == hl else gray_ctx
            for s_deg, e_deg in arc_pieces(a, span):
                shp = slide.shapes.add_shape(
                    MSO_SHAPE.PIE, Inches(cx - d / 2), Inches(cy - d / 2),
                    Inches(d), Inches(d))
                shp.adjustments[0] = s_deg * 0.6
                shp.adjustments[1] = e_deg * 0.6
                shp.fill.solid()
                shp.fill.fore_color.rgb = C(col)
                shp.line.fill.background()
                shp.shadow.inherit = False
                drawn.append(shp)
            a += span
        # the hole: a disc in the page ground color — the ring is a ring
        # because the middle is ground, not because the shape is hollow
        hole_d = d * 0.55
        hole = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - hole_d / 2), Inches(cy - hole_d / 2),
            Inches(hole_d), Inches(hole_d))
        hole.fill.solid()
        hole.fill.fore_color.rgb = C(bg)
        hole.line.fill.background()
        hole.shadow.inherit = False
        drawn.append(hole)
        self.anim_step(*drawn, effect='fade', dur=0.6, delay=0.1)
        # center callout: the story part's share, big — the reason this
        # chart is a donut and not a waffle
        cbox = add_text(slide, Inches(cx - 0.95), Inches(cy - 0.55),
                        Inches(1.9), Inches(1.1),
                        [{'text': f"{num(vals[hl])}%", 'size': 30, 'bold': True,
                          'color': self.s['accent'], 'font': self.s['title_font'],
                          'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER,
                          'space_after': 2},
                         {'text': cats[hl], 'size': 12,
                          'color': self.s['ink'], 'font': self.s['body_font'],
                          'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # direct labels outside the ring, spread apart like slope's
        top, bot = y0 + 0.35, y0 + 4.30
        r_lab = d / 2 + 0.37
        ideal = []
        for m in mids:
            rad = math.radians(m % 360)
            ideal.append(cy + r_lab * math.sin(rad))
        order = sorted(range(n), key=lambda i: ideal[i])
        pos = list(ideal)
        prev = top - 0.34
        for i in order:
            pos[i] = max(pos[i], prev + 0.34)
            prev = pos[i]
        prev = bot + 0.34
        for i in reversed(order):
            pos[i] = min(pos[i], prev - 0.34)
            prev = pos[i]
        labels, ticks = [], []
        for i, m in enumerate(mids):
            rad = math.radians(m % 360)
            cos, sin = math.cos(rad), math.sin(rad)
            story = hl is not None and i == hl
            txt = f"{cats[i]}  {num(vals[i])}%"
            # ring-edge point the leader starts from
            ax = cx + (d / 2 + 0.03) * cos
            ay = cy + (d / 2 + 0.03) * sin
            px = cx + r_lab * cos
            if cos > 0.25:  # right side: label starts past the anchor
                bx, bw, al = Inches(px + 0.06), Inches(2.0), PP_ALIGN.LEFT
                ex = px + 0.06
            elif cos < -0.25:  # left side: label ends before the anchor
                bx, bw, al = Inches(px - 2.06), Inches(2.0), PP_ALIGN.RIGHT
                ex = px - 0.06
            else:  # top / bottom: label centered on the anchor
                bx, bw, al = Inches(px - 1.0), Inches(2.0), PP_ALIGN.CENTER
                ex = px
            py = pos[i]
            if abs(cos) <= 0.25:  # leader meets the label's near edge
                ey = py + 0.15 if sin < 0 else py - 0.15
            else:
                ey = py
            tick = slide.shapes.add_connector(
                MSO_CONNECTOR.STRAIGHT, Inches(ax), Inches(ay),
                Inches(ex), Inches(ey))
            tick.line.color.rgb = C(self.s.get('line', 'D9D9D9'))
            tick.line.width = Pt(0.75)
            tick.shadow.inherit = False
            ticks.append(tick)
            lbox = add_text(slide, bx, Inches(py - 0.15), bw, Inches(0.3),
                            [{'text': txt, 'size': 12, 'bold': story,
                              'color': (self.s['accent'] if story
                                        else self.s['ink']),
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'align': al}],
                            align=al, anchor=MSO_ANCHOR.MIDDLE)
            labels.append(lbox)
        self.anim_step(*ticks, effect='fade', dur=0.4, delay=0.15)
        self.anim_step(*labels, effect='fade', dur=0.4, delay=0.2)
        self.anim_step(cbox, effect='fade', dur=0.4, delay=0.2)

    def lay_data(self, item):
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        self._data_y = y
        ch = item['chart']
        if ch.get('data_file'):
            cats, sers = load_chart_csv(Path(self.d.get('_base', '.')) / ch['data_file'])
            ch['categories'], ch['series'] = cats, sers
        if ch.get('type') == 'funnel':
            self._funnel(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'waffle':
            self._waffle(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'slope':
            self._slope(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'dumbbell':
            self._dumbbell(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'waterfall':
            self._waterfall(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'composition':
            self._composition(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'donut':
            self._donut(slide, item, y, self.page_bg(item))
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'lollipop':
            self._lollipop(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'small-multiples':
            self._small_multiples(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'sankey':
            self._sankey(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'scatter':
            self._scatter(slide, item, y)
            self._data_tail(slide, item)
            return
        if ch.get('type') == 'combo':
            self._combo(slide, item, y)
            self._data_tail(slide, item)
            return
        cd = CategoryChartData()
        cd.categories = ch['categories']
        for ser in ch['series']:
            cd.add_series(ser['name'], ser['values'])
        types = {'bar': XL_CHART_TYPE.COLUMN_CLUSTERED, 'column': XL_CHART_TYPE.COLUMN_CLUSTERED,
                 'hbar': XL_CHART_TYPE.BAR_CLUSTERED, 'line': XL_CHART_TYPE.LINE_MARKERS}
        gf = slide.shapes.add_chart(types.get(ch.get('type', 'bar'), XL_CHART_TYPE.COLUMN_CLUSTERED),
                                    MARGIN, y + Inches(0.15), Inches(8.1), Inches(4.35), cd)
        self.anim_step(gf, effect='wipe', dur=0.9, delay=0.15)
        chart = gf.chart
        chart.font.size = Pt(11)
        chart.font.name = self.s['body_font']
        chart.font.color.rgb = C(self.s['ink'])
        chart.has_legend = len(ch['series']) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.font.size = Pt(11)
        palette = categorical_palette(self.s)
        # Data storytelling (Knaflic): with "highlight": i set, every other
        # series goes neutral gray and only the story series keeps the accent.
        hl = ch.get('highlight')
        is_line = ch.get('type') == 'line'
        # The context gray adapts to the page: D9D9D9 is quiet on light pages
        # but glares on dark ones, so dark styles mix bg toward ink instead.
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        for i, ser in enumerate(chart.series):
            grayed = hl is not None and i != hl
            col = (gray_ctx if grayed else
                   self.s['accent'] if hl is not None else palette[i % len(palette)])
            if is_line:
                ser.format.line.color.rgb = C(col)
                ser.format.line.width = Pt(1.75 if grayed else 2.75)
                ser.smooth = False
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = C(col)
        # semantic bar/hbar (v1.50.0): single series only (lint P0
        # otherwise — sign color would erase series identity), each
        # point painted by its sign, zero muted. highlight is
        # series-level on native charts, so semantic + highlight is
        # lint P0 too; story marking lives on the shape-drawn types.
        sem = self._semantic(ch) if not is_line else None
        if sem is not None and len(ch['series']) == 1:
            for pt, v in zip(chart.series[0].points,
                             ch['series'][0]['values']):
                v = float(v)
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = C(
                    sem[0] if v > 0 else sem[1] if v < 0 else gray_ctx)
        try:
            plot = chart.plots[0]
            if not is_line:
                plot.gap_width = 70
            if ch.get('labels', hl is not None or sem is not None):  # direct labels beat axis-reading;
                    # default ON when a highlight story is set (2026 data-viz norm)
                plot.has_data_labels = True
                dl = plot.data_labels
                dl.font.size = Pt(10.5)
                dl.font.name = self.s['body_font']
                dl.font.color.rgb = C(self.s['ink'])
                dl.number_format = '0;"−"0'
                dl.number_format_is_linked = False
        except Exception:
            pass
        try:
            chart.value_axis.tick_labels.number_format = 'General;"−"General'
            chart.value_axis.tick_labels.number_format_is_linked = False
            chart.value_axis.tick_labels.font.size = Pt(11)
            chart.category_axis.tick_labels.font.size = Pt(11)
            chart.value_axis.has_major_gridlines = False  # Tufte: kill chartjunk
        except Exception:
            pass
        if ch.get('annotations'):
            # Annotation layer on a native chart: pin the plot area
            # (manualLayout, inner target) and the value scale so the
            # overlay geometry — category centers, anchor heights — is
            # known exactly instead of guessed from the renderer's
            # auto-layout. Only annotated charts pay this; unannotated
            # bar/line pages keep the renderer's own layout.
            vals_all = [float(v) for ser in ch['series']
                        for v in ser['values']]
            if is_line:
                pad = (max(vals_all) - min(vals_all)) * 0.05 or 1.0
                if min(vals_all) >= 0:
                    lo = 0.0 if min(vals_all) - pad <= 0 else \
                        self._nice_floor_pos(min(vals_all) - pad)
                else:
                    lo = self._nice_floor(min(vals_all) - pad)
                hi = self._nice_ceil(max(vals_all) + pad)
            else:
                lo = 0.0 if min(vals_all) >= 0 else \
                    self._nice_floor(min(vals_all) * 1.05)
                hi = self._nice_ceil(max(vals_all)) if max(vals_all) > 0 \
                    else 1.0
            if hi <= lo:
                hi = lo + 1.0
            # a 1/2/2.5/5/10 major unit, hi rounded up to a whole
            # number of units — ticks land on round numbers, never
            # 77.5-style fractions of the range
            import math
            raw = (hi - lo) / 4
            step = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1.0
            unit = next(m * step for m in (1, 2, 2.5, 5, 10)
                        if m * step >= raw)
            hi = lo + math.ceil((hi - lo) / unit - 1e-9) * unit
            try:
                chart.has_title = False
                chart.value_axis.minimum_scale = lo
                chart.value_axis.maximum_scale = hi
                chart.value_axis.major_unit = unit
            except Exception:
                pass
            fx, fy, fw, fh = 0.92, y / 914400.0 + 0.15, 8.1, 4.35
            has_bracket = any(a.get('kind') == 'bracket'
                              for a in ch['annotations'])
            px, pw = fx + 0.62, fw - 0.85
            ptop = fy + (0.62 if has_bracket else 0.28)
            pbot = fy + 3.78
            pa = chart._chartSpace.find(
                './/{http://schemas.openxmlformats.org/drawingml/'
                '2006/chart}plotArea')
            if pa is not None:
                layout = pa.find(qn('c:layout'))
                if layout is None:
                    layout = parse_xml(f'<c:layout {nsdecls("c")}/>')
                    pa.insert(0, layout)
                for child in list(layout):
                    layout.remove(child)
                ml = parse_xml(
                    f'<c:manualLayout {nsdecls("c")}>'
                    '<c:layoutTarget val="inner"/>'
                    '<c:xMode val="edge"/><c:yMode val="edge"/>'
                    f'<c:x val="{(px - fx) / fw:.4f}"/>'
                    f'<c:y val="{(ptop - fy) / fh:.4f}"/>'
                    f'<c:w val="{pw / fw:.4f}"/>'
                    f'<c:h val="{(pbot - ptop) / fh:.4f}"/>'
                    '</c:manualLayout>')
                layout.append(ml)
            n = len(ch['categories'])
            slot = pw / n
            centers = [px + slot * (i + 0.5) for i in range(n)]

            def anchor_y(v):
                return pbot - (v - lo) / (hi - lo) * (pbot - ptop)

            anchors = []
            for i in range(n):
                if is_line:
                    si = hl if hl is not None and hl < len(ch['series']) \
                        else 0
                    v = float(ch['series'][si]['values'][i])
                elif hl is not None and hl < len(ch['series']):
                    v = float(ch['series'][hl]['values'][i])
                else:
                    v = max(float(ser['values'][i]) for ser in ch['series'])
                ax = centers[i]
                if not is_line and len(ch['series']) > 1 and \
                        hl is not None and hl < len(ch['series']):
                    # grouped bars: offset to the story series' bar
                    # (gap_width 70 -> group width ~ slot * n/(n+0.7))
                    bw = slot / (len(ch['series']) + 0.7)
                    ax += (hl - (len(ch['series']) - 1) / 2) * bw
                anchors.append((ax, anchor_y(v)))
            self._annotations(slide, item, centers, slot, ptop, pbot,
                              anchors, fy + 0.34, phase='band', alpha=True)
            self._annotations(slide, item, centers, slot, ptop, pbot,
                              anchors, fy + 0.34, phase='front',
                              min_y=ptop + 0.02 if has_bracket else fy + 0.02)
        side = item.get('side') or item.get('takeaway')
        if side:
            sbox = add_text(slide, Inches(9.35), y + Inches(0.3), Inches(3.05), Inches(3.6),
                            [{'text': side, 'size': 14.5, 'color': self.s['ink'],
                              'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                              'line_spacing': 1.25}])
            self.anim_step(sbox, effect='fade', dur=0.5, delay=0.2)
        if item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_table(self, item):
        """Plain table, or a heat table when table['heat'] is set: dense
        numbers get a same-hue depth scale — fill = mix(page_bg, accent,
        t * heat_cap), t = (value - lo) / (hi - lo) per column ('column'
        scale, the default, for columns in different units) or across all
        heat cells ('table' scale, only when they share a unit). The scale
        top is the deepest tint whose number stays readable in ink (see
        lint.heat_cap); the number is always ink, never reversed out, and
        the minimum cell is exactly the page ground. slide-level
        'highlight' is a row index: the story row's label goes accent."""
        pbg = self.page_bg(item)
        slide = self.new_slide(pbg)
        y = self.header(slide, item['title'], item.get('kicker'))
        t = item['table']
        rows, cols = len(t['rows']) + 1, len(t['headers'])
        # appendix backup tables may run dense (up to 12 rows): the row
        # height shrinks to keep the whole table above the source line —
        # the 0.5" standard row is a minimum for reading, the dense row
        # (0.33") still clears 12pt text + cell padding
        dense = bool(item.get('appendix')) and rows > 8
        row_h = 0.5 if not dense else min(0.5, 4.35 / rows)
        gf = slide.shapes.add_table(rows, cols, MARGIN, y + Inches(0.2),
                                    Inches(11.49), Inches(row_h * rows))
        self.anim_step(gf, effect='fade', dur=0.55, delay=0.15)
        table = gf.table
        fills = self._heat_fills(pbg, t)
        hl = item.get('highlight')
        for j, htxt in enumerate(t['headers']):
            cell = table.cell(0, j)
            cell.text = ''
            p = cell.text_frame.paragraphs[0]
            set_run(p.add_run(), htxt, 12.5 if dense else 13.5, True, self.s['bg'], self.s['title_font'],
                    self.s.get('ea_font'))
            cell.fill.solid()
            cell.fill.fore_color.rgb = C(self.s['ink'])
        for i, row in enumerate(t['rows'], 1):
            for j, val in enumerate(row):
                cell = table.cell(i, j)
                cell.text = ''
                p = cell.text_frame.paragraphs[0]
                color = self.s['accent'] if (j == 0 and isinstance(hl, int)
                                             and not isinstance(hl, bool)
                                             and i - 1 == hl) else self.s['ink']
                set_run(p.add_run(), str(val), 12 if dense else 13, j == 0, color,
                        self.s['body_font'], self.s.get('ea_font'))
                cell.fill.solid()
                fill = fills.get((i, j))
                if fill:
                    cell.fill.fore_color.rgb = C(fill)
                elif self.s.get('surface2'):
                    # elevation ladder: rows alternate page ground and
                    # one rung up (bg/surface, or surface/surface2 on
                    # a tone/appendix page) — never back down to bg
                    band = self.panel_fill()
                    cell.fill.fore_color.rgb = C(band if i % 2 == 0 else pbg)
                else:
                    cell.fill.fore_color.rgb = C(
                        self.s.get('surface', 'F2F2F2') if i % 2 == 0
                        else self.s['bg'])
        if item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def _heat_fills(self, pbg, t):
        """Heat fills for a table: {(data_row, col): hex fill}. Invalid spec
        (bad index, non-numeric cell) leaves the cell unpainted — lint is
        the gate that reports it, the builder never crashes a deck."""
        heat = t.get('heat')
        if heat is None:
            return {}
        if heat is True:
            cols, scale = list(range(1, len(t.get('headers', [])))), 'column'
        elif isinstance(heat, dict):
            cols, scale = heat.get('columns', []), heat.get('scale', 'column')
        else:
            return {}
        if not isinstance(cols, list) or scale not in ('column', 'table'):
            return {}
        headers, rows = t.get('headers', []), t.get('rows', [])
        vals = {}
        for cj in cols:
            if not isinstance(cj, int) or isinstance(cj, bool) \
                    or not 0 <= cj < len(headers):
                continue
            for i, row in enumerate(rows, 1):
                if cj >= len(row):
                    continue
                v = _heat_num(row[cj])
                if v is not None:
                    vals[(i, cj)] = v
        if not vals:
            return {}
        cap = _heat_cap(self.s, pbg)
        fills = {}
        for (i, cj), v in vals.items():
            if scale == 'table':
                lo, hi = min(vals.values()), max(vals.values())
            else:
                cvs = [vv for (rr, cc), vv in vals.items() if cc == cj]
                lo, hi = min(cvs), max(cvs)
            tt = 0.5 if hi == lo else (v - lo) / (hi - lo)
            fills[(i, cj)] = _mix(pbg, self.s['accent'], tt * cap)
        return fills

    def _progress_ring(self, slide, cx, cy, d, pct, track, bg):
        """A progress ring at KPI scale: one accent arc on a muted track
        ring, punched open with a bg disc — the donut's PIE technique,
        shrunk to a KPI cell. Starts at 12 o'clock, clockwise; 0% is
        track only, 100% is a full accent disc (a PIE past 360 renders
        as a full disc in LibreOffice, so the full case is a plain
        OVAL). Not a gauge: no ticks, no needle, no scale — the ring
        only says how far a number has travelled toward its target."""
        shapes = []
        tr = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
            Inches(d), Inches(d))
        tr.fill.solid()
        tr.fill.fore_color.rgb = C(track)
        tr.line.fill.background()
        tr.shadow.inherit = False
        shapes.append(tr)
        if pct >= 100:
            full = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                Inches(d), Inches(d))
            full.fill.solid()
            full.fill.fore_color.rgb = C(self.s['accent'])
            full.line.fill.background()
            full.shadow.inherit = False
            shapes.append(full)
        elif pct > 0:
            a0, span = 270.0, 3.6 * pct
            s, e = a0, a0 + span
            pieces = [(s % 360, e % 360)] if e < 360 else (
                [(s, 360.0), (0.0, e - 360)] if s < 360 and e - 360 > 0.5
                else [(s, 360.0)])
            for s_deg, e_deg in pieces:
                shp = slide.shapes.add_shape(
                    MSO_SHAPE.PIE, Inches(cx - d / 2), Inches(cy - d / 2),
                    Inches(d), Inches(d))
                shp.adjustments[0] = s_deg * 0.6
                shp.adjustments[1] = e_deg * 0.6
                shp.fill.solid()
                shp.fill.fore_color.rgb = C(self.s['accent'])
                shp.line.fill.background()
                shp.shadow.inherit = False
                shapes.append(shp)
        hole_d = d * 0.62
        hole = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(cx - hole_d / 2), Inches(cy - hole_d / 2),
            Inches(hole_d), Inches(hole_d))
        hole.fill.solid()
        hole.fill.fore_color.rgb = C(bg)
        hole.line.fill.background()
        hole.shadow.inherit = False
        shapes.append(hole)
        return shapes

    def lay_kpi(self, item):
        """KPI page: big numerals are the protagonists. A kpi item may
        carry "progress": {"pct": 0-100, "kind": "bar"|"ring",
        "target": "目标 158 家"} — the number's journey toward its
        target. bar (default): a thin track under the numeral, accent
        fill proportional to pct, target left / pct right underneath;
        use it when several progresses are compared side by side. ring:
        the ring sits on top of the cell (replacing the accent tick),
        pct in its center, numeral below; use it for a single emphasized
        progress, never as a dashboard gauge (no ticks, no needle)."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        kpis = item.get('kpis', [])[:4]
        w = 11.49 / max(len(kpis), 1)
        gray_ctx = ('D9D9D9' if _lum(self.s['bg']) >= 0.25
                    else _mix(self.s['bg'], self.s['ink'], 0.38))
        for i, k in enumerate(kpis):
            x = MARGIN + Inches(w * i)
            top = y + Inches(0.45)
            if k.get('icon'):
                p = icon_png(k['icon'], self.s['accent'])
                if p:
                    pic = slide.shapes.add_picture(str(p), x, y + Inches(0.30),
                                                   Inches(0.36), Inches(0.36))
                    self.anim_step(pic, effect='fade', dur=0.4, delay=0.1)
                top = y + Inches(0.84)
            pg = k.get('progress') or {}
            pct = pg.get('pct') if isinstance(pg, dict) else None
            kind = pg.get('kind', 'bar') if isinstance(pg, dict) else 'bar'
            cell_w = Inches(w - 0.35)
            drawn = []
            if pct is not None and kind == 'ring':
                # ring on top of the cell, pct in its center; the value
                # numeral drops below it, label + source below that
                d = 0.95
                cx, cy = x + Inches(d / 2), top + Inches(0.10 + d / 2)
                drawn += self._progress_ring(slide, cx / 914400.0,
                                             cy / 914400.0, d, pct, gray_ctx,
                                             self.page_bg(item))
                ptxt = add_text(slide, Inches(cx / 914400.0 - 0.31),
                                Inches(cy / 914400.0 - 0.14), Inches(0.62),
                                Inches(0.28),
                                [{'text': f"{pct}%", 'size': 12, 'bold': True,
                                  'color': self.s['ink'],
                                  'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font'),
                                  'align': PP_ALIGN.CENTER}],
                                align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE)
                drawn.append(ptxt)
                vlines = [{'text': k['value'], 'size': 40, 'bold': True,
                           'color': self.s['ink'], 'font': self.dfont(),
                           'ea': self.s.get('ea_font'), 'space_after': 2,
                           'space_before': 8}]
                if pg.get('target'):
                    vlines.append({'text': pg['target'], 'size': 10.5,
                                   'color': self.s['muted'],
                                   'font': self.s['body_font'],
                                   'ea': self.s.get('ea_font')})
                vbox = add_text(slide, x, top + Inches(1.15), cell_w,
                                Inches(0.95), vlines)
                drawn.append(vbox)
                llines = [{'text': k['label'], 'size': 13.5,
                           'color': self.s['muted'],
                           'font': self.s['body_font'],
                           'ea': self.s.get('ea_font'), 'line_spacing': 1.15}]
                if k.get('source'):
                    llines.append({'text': k['source'], 'size': 9.5,
                                   'color': self.s['muted'],
                                   'font': self.s['body_font'],
                                   'ea': self.s.get('ea_font'),
                                   'space_before': 6})
                lbox = add_text(slide, x, top + Inches(2.15), cell_w,
                                Inches(1.1), llines)
                drawn.append(lbox)
            else:
                bar = add_rect(slide, x, top, Inches(0.5), Inches(0.05),
                               self.s['accent'])
                drawn.append(bar)
                if pct is not None:
                    # value, then the bar, then label + source: the bar
                    # reads as the numeral's journey, not decoration
                    vbox = add_text(slide, x, top + Inches(0.10), cell_w,
                                    Inches(0.72),
                                    [{'text': k['value'], 'size': 40,
                                      'bold': True, 'color': self.s['ink'],
                                      'font': self.dfont(),
                                      'ea': self.s.get('ea_font'),
                                      'space_before': 8}])
                    drawn.append(vbox)
                    bar_y = top + Inches(0.95)
                    track = add_rect(slide, x, bar_y, cell_w, Inches(0.09),
                                     gray_ctx)
                    drawn.append(track)
                    fill_w = max((w - 0.35) * pct / 100.0, 0.06) \
                        if pct > 0 else 0.0
                    if fill_w:
                        fill = add_rect(slide, x, bar_y, Inches(fill_w),
                                        Inches(0.09), self.s['accent'])
                        drawn.append(fill)
                    if pg.get('target'):
                        tbox = add_text(slide, x, bar_y + Inches(0.13),
                                        Inches(w - 1.35), Inches(0.28),
                                        [{'text': pg['target'], 'size': 10.5,
                                          'color': self.s['muted'],
                                          'font': self.s['body_font'],
                                          'ea': self.s.get('ea_font')}])
                        drawn.append(tbox)
                    pbox = add_text(slide, x + Inches(w - 1.35),
                                    bar_y + Inches(0.13), Inches(1.0),
                                    Inches(0.28),
                                    [{'text': f"{pct}%", 'size': 12,
                                      'bold': True, 'color': self.s['ink'],
                                      'font': self.s['body_font'],
                                      'ea': self.s.get('ea_font'),
                                      'align': PP_ALIGN.RIGHT}],
                                    align=PP_ALIGN.RIGHT)
                    drawn.append(pbox)
                    llines = [{'text': k['label'], 'size': 13.5,
                               'color': self.s['muted'],
                               'font': self.s['body_font'],
                               'ea': self.s.get('ea_font'),
                               'line_spacing': 1.15}]
                    if k.get('source'):
                        llines.append({'text': k['source'], 'size': 9.5,
                                       'color': self.s['muted'],
                                       'font': self.s['body_font'],
                                       'ea': self.s.get('ea_font'),
                                       'space_before': 6})
                    lbox = add_text(slide, x, top + Inches(1.42), cell_w,
                                    Inches(1.1), llines)
                    drawn.append(lbox)
                else:
                    lines = [
                        {'text': k['value'], 'size': 40, 'bold': True,
                         'color': self.s['ink'], 'font': self.dfont(),
                         'ea': self.s.get('ea_font'), 'space_after': 4,
                         'space_before': 8},
                        {'text': k['label'], 'size': 13.5,
                         'color': self.s['muted'],
                         'font': self.s['body_font'],
                         'ea': self.s.get('ea_font'), 'line_spacing': 1.15},
                    ]
                    if k.get('source'):
                        lines.append({'text': k['source'], 'size': 9.5,
                                      'color': self.s['muted'],
                                      'font': self.s['body_font'],
                                      'ea': self.s.get('ea_font'),
                                      'space_before': 6})
                    box = add_text(slide, x, top + Inches(0.10), cell_w,
                                   Inches(2.2), lines)
                    drawn.append(box)
            self.anim_step(*drawn, dur=0.55)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def _person_circle(self, slide, person, cx, top, d, story=False,
                       root=False):
        """The person node of an org page: a circular photo when the
        person carries one (center-cropped blipFill, alt = name + role),
        otherwise a monogram disc — surface fill, hairline rim, the
        name's first character in ink (accent for the story group, a
        reversed ink disc for the root). One node shape for everyone:
        a page where only some people have photos still aligns, because
        the disc is the slot and the photo just fills it."""
        photo = person.get('photo')
        if photo:
            p = Path(photo)
            if not p.is_absolute():
                p = Path(self.d.get('_base', '.')) / p
            if p.exists():
                alt = ' '.join(x for x in (person.get('name', ''),
                                           person.get('role', '')) if x)
                return [pic_fill_shape(slide, p, 'circle', cx - d / 2, top,
                                       d, d, alt=alt)]
        disc = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx - d / 2, top, d, d)
        disc.fill.solid()
        disc.fill.fore_color.rgb = C(self.s['ink'] if root
                                     else self.panel_fill())
        disc.line.color.rgb = C(self.s.get('line', 'D9D9D9'))
        disc.line.width = Pt(0.9)
        disc.shadow.inherit = False
        initial = (person.get('name') or '?').strip()[:1].upper()
        icol = self.s['bg'] if root else (
            self.s['accent'] if story else self.s['ink'])
        lab = add_text(slide, cx - d / 2, top, d, d,
                       [{'text': initial,
                         'size': round(d / Inches(1) * 34),
                         'bold': True, 'color': icol,
                         'font': self.s['title_font'],
                         'ea': self.s.get('ea_font'),
                         'align': PP_ALIGN.CENTER}],
                       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return [disc, lab]

    def lay_org(self, item):
        """Org / team page: who reports to whom, as a roster — the
        structured alternative to a figure hierarchy tree (figure stays
        for structure diagrams: systems, taxonomies, anything whose
        nodes are not people with names and roles). An optional root
        (the person everyone reports to) sits centered at the top as a
        photo/monogram + name + role lockup; below, 2-5 groups stand in
        columns joined to the root by orthogonal hairlines (one vertical
        drop, one horizontal bus, one drop per column — the diagram
        connector rule, no arrowheads: reporting reads top-down). Each
        group is a label, a short rule, the leader's disc + name + role,
        a hairline, then the members as one-line roster entries
        (name · role). No boxes around people — a column is a position
        in the grid, not a card. Without a root the same columns are a
        team page (each group a direction, the leader its face).
        "highlight": i keeps the story group's label, rule, leader name
        and connector drop in accent; everyone else stays ink — the
        chart-highlight rule, applied to people."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        groups = item.get('groups', [])[:5]
        hl = item.get('highlight')
        line_col = self.s.get('line', 'D9D9D9')
        center = EMU_W / 2
        n = max(len(groups), 1)
        gutter = Inches(0.24)
        total_w = min(Inches(11.49), Inches(3.55) * n)
        col_w = (total_w - gutter * (n - 1)) / n
        x0 = center - total_w / 2
        col_cx = [x0 + col_w * i + gutter * i + col_w / 2
                  for i in range(len(groups))]
        root = item.get('root')
        if root:
            top = y + Inches(0.06)
            d = Inches(0.56)
            name_w = min(Inches(3.4), Inches(max(
                len(root.get('name', '')) * 0.25,
                len(root.get('role', '')) * 0.16, 1.2)))
            lock_x = center - (d + Inches(0.18) + name_w) / 2
            shapes = self._person_circle(slide, root, lock_x + d / 2, top,
                                         d, root=True)
            rbox = add_text(
                slide, lock_x + d + Inches(0.18), top - Inches(0.02),
                name_w + Inches(0.3), Inches(0.66),
                [{'text': root.get('name', ''), 'size': 18, 'bold': True,
                  'color': self.s['ink'], 'font': self.s['title_font'],
                  'ea': self.s.get('ea_font'), 'space_after': 1},
                 {'text': root.get('role', ''), 'size': 11.5,
                  'color': self.s['muted'], 'font': self.s['body_font'],
                  'ea': self.s.get('ea_font')}],
                space_after=1, line_spacing=1.05)
            self.anim_step(*(shapes + [rbox]), dur=0.5, delay=0.1)
            bus_y = top + d + Inches(0.16)
            drop = add_rect(slide, center - Pt(0.45), top + d, Pt(0.9),
                            bus_y - (top + d), line_col)
            bus = add_rect(slide, col_cx[0], bus_y,
                           col_cx[-1] - col_cx[0], Pt(0.9), line_col)
            self.anim_step(drop, bus, effect='fade', dur=0.4, delay=0.1)
            gy = bus_y + Inches(0.14)
        else:
            gy = y + Inches(0.24)
        max_members = max((len(g.get('members', [])) for g in groups),
                          default=0)
        # leader-only columns (the team page) carry no roster, so the
        # disc and name grow and the block centers in the content area
        # instead of huddling under the title with an empty lower half
        sparse = max_members == 0
        d_lead = Inches(0.88) if sparse else Inches(0.54)
        bottom = Inches(6.10) if item.get('takeaway') else (
            Inches(6.50) if item.get('source') else Inches(6.85))
        row_h = (min(Inches(0.48),
                     (bottom - gy - Inches(1.74)) / max_members)
                 if max_members else Inches(0.48))
        if not root:
            # no root anchoring the top: a short roster centers in the
            # content area instead of huddling under the title
            content_h = (Inches(2.12) if sparse
                         else Inches(1.74) + row_h * max_members)
            slack = (bottom - gy) - content_h
            if slack > Inches(0.6):
                gy += min(slack / 2, Inches(0.95))
        members_top = gy + Inches(1.74)
        for i, g in enumerate(groups):
            cx = col_cx[i]
            gx = cx - col_w / 2
            story = hl is not None and i == hl
            shapes = []
            if root:
                shapes.append(add_rect(
                    slide, cx - Pt(0.45), bus_y, Pt(0.9), gy - bus_y,
                    self.s['accent'] if story else line_col))
            lab = add_text(slide, gx, gy, col_w, Inches(0.26),
                           [{'text': g.get('label', ''), 'size': 11,
                             'bold': True,
                             'color': self.s['accent'] if story
                             else self.s['muted'],
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font'), 'spc': 2,
                             'align': PP_ALIGN.CENTER}],
                           align=PP_ALIGN.CENTER)
            rule = add_rect(slide, cx - Inches(0.25), gy + Inches(0.30),
                            Inches(0.5), Inches(0.05),
                            self.s['accent'] if story else line_col)
            leader = g.get('leader') or {}
            shapes += self._person_circle(slide, leader, cx,
                                          gy + Inches(0.44), d_lead,
                                          story=story)
            nbox = add_text(
                slide, gx, gy + Inches(0.52) + d_lead, col_w, Inches(0.72),
                [{'text': leader.get('name', ''),
                  'size': 17 if sparse else 15.5, 'bold': True,
                  'color': self.s['accent'] if story else self.s['ink'],
                  'font': self.s['title_font'], 'ea': self.s.get('ea_font'),
                  'align': PP_ALIGN.CENTER, 'space_after': 1},
                 {'text': leader.get('role', ''),
                  'size': 12 if sparse else 11,
                  'color': self.s['muted'], 'font': self.s['body_font'],
                  'ea': self.s.get('ea_font'), 'align': PP_ALIGN.CENTER}],
                align=PP_ALIGN.CENTER, space_after=1, line_spacing=1.05)
            shapes += [lab, rule, nbox]
            members = g.get('members', [])[:5]
            if members:
                hair_w = min(col_w * 0.72, Inches(2.2))
                shapes.append(add_rect(slide, cx - hair_w / 2,
                                       gy + Inches(1.62), hair_w, Pt(0.9),
                                       line_col))
                for j, m in enumerate(members):
                    m = {'name': m} if isinstance(m, str) else m
                    runs = [{'text': m.get('name', ''), 'bold': True,
                             'size': 12.5, 'color': self.s['ink']}]
                    if m.get('role'):
                        runs.append({'text': '  ·  ', 'size': 11,
                                     'color': self.s['muted']})
                        runs.append({'text': m['role'], 'size': 11,
                                     'color': self.s['muted']})
                    # roster rows left-align inside a centered block:
                    # the names form a straight column to scan, the
                    # block itself stays centered under the leader
                    block_w = min(col_w, Inches(1.95))
                    shapes.append(add_text(
                        slide, cx - block_w / 2, members_top + row_h * j,
                        block_w, row_h,
                        [{'runs': runs, 'size': 12.5,
                          'color': self.s['ink'],
                          'font': self.s['body_font'],
                          'ea': self.s.get('ea_font')}],
                        anchor=MSO_ANCHOR.MIDDLE))
            self.anim_step(*shapes, dur=0.5, delay=0.1)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        elif item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5,
                       'color': self.s['muted'],
                       'font': self.s['body_font'],
                       'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_logo_wall(self, item):
        """Client / partner logo wall: whose logos stand behind the
        claim, in one flat weight. Every logo is recolored to a single
        token (muted; accent for the story logo) by mono_logo_path —
        brand colors never enter the page, so the wall cannot fight
        the style or break 60-30-10. Order comes from hairlines
        between rows and a shared optical size (each logo fitted into
        the same box, file padding trimmed), never from card boxes
        around logos: a logo is a position in the grid, not a tile.
        An entry without an image renders as a wordmark in the title
        face at the same weight — a wall of names is the honest form
        when no logo files exist; mixing files and wordmarks is a
        lint P1 (it reads unfinished). "note" is one short line under
        the logo (industry / since when), reserved on every cell when
        any entry carries one so baselines stay aligned.
        "highlight": i keeps the story logo in accent, the rest stay
        muted — the chart-highlight rule, applied to clients."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        logos = [({'name': e} if isinstance(e, str) else e)
                 for e in item.get('logos', [])][:12]
        hl = item.get('highlight')
        n = max(len(logos), 1)
        cols = 2 if n <= 4 else 3 if n <= 6 else 4
        rows = (n + cols - 1) // cols
        bottom = Inches(6.10) if item.get('takeaway') else (
            Inches(6.50) if item.get('source') else Inches(6.85))
        top = y + Inches(0.22)
        row_h = (bottom - top) / rows
        col_w = Inches(11.49) / cols
        line_col = self.s.get('line', 'D9D9D9')
        has_note = any(e.get('note') for e in logos)
        note_h = Inches(0.34) if has_note else Inches(0)
        mark_h = min(Inches(0.80), row_h - note_h - Inches(0.55))
        for r in range(rows + 1):  # ledger rules: above, between, below
            rule = add_rect(slide, MARGIN, top + row_h * r,
                            Inches(11.49), Pt(0.9), line_col)
            self.anim_step(rule, effect='fade', dur=0.4, delay=0.1)
        for i, e in enumerate(logos):
            r, c = divmod(i, cols)
            in_row = min(cols, n - r * cols)
            x0 = MARGIN + (cols - in_row) * col_w / 2  # short row centers
            cx = x0 + col_w * c + col_w / 2
            cell_top = top + row_h * r
            block_top = cell_top + (row_h - mark_h - note_h) / 2
            story = hl is not None and i == hl
            color = self.s['accent'] if story else self.s['muted']
            shapes = []
            placed = False
            if e.get('image'):
                p = Path(e['image'])
                if not p.is_absolute():
                    p = Path(self.d.get('_base', '.')) / p
                path, aspect = mono_logo_path(p, color)
                if path is not None:
                    w = min(col_w * 0.74, mark_h * aspect)
                    h = w / aspect
                    if h > mark_h:
                        h, w = mark_h, mark_h * aspect
                    pic = slide.shapes.add_picture(
                        str(path), cx - w / 2,
                        block_top + (mark_h - h) / 2, w, h)
                    set_alt(pic, e.get('name', ''))
                    shapes.append(pic)
                    placed = True
            if not placed:  # wordmark: name in the title face, same weight
                name = e.get('name', '')
                size = {2: 30, 3: 26, 4: 22}[cols]
                est = sum(1.0 if ord(ch) > 0x2E7F else 0.55
                          for ch in name) * size / 72
                if est > col_w / Inches(1) * 0.88:
                    size = max(13, size * col_w / Inches(1) * 0.88 / est)
                shapes.append(add_text(
                    slide, cx - col_w / 2, block_top, col_w, mark_h,
                    [{'text': name, 'size': round(size, 1), 'bold': True,
                      'color': color, 'font': self.s['title_font'],
                      'ea': self.s.get('ea_font'),
                      'align': PP_ALIGN.CENTER}],
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
            if e.get('note'):
                shapes.append(add_text(
                    slide, cx - col_w / 2, block_top + mark_h + Inches(0.06),
                    col_w, Inches(0.3),
                    [{'text': e['note'], 'size': 11.5, 'bold': story,
                      'color': color if story else self.s['muted'],
                      'font': self.s['body_font'],
                      'ea': self.s.get('ea_font'),
                      'align': PP_ALIGN.CENTER}],
                    align=PP_ALIGN.CENTER))
            self.anim_step(*shapes, dur=0.5, delay=0.1)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        elif item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5,
                       'color': self.s['muted'],
                       'font': self.s['body_font'],
                       'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_quote(self, item):
        slide = self.new_slide(self.page_bg(item))
        bar = add_rect(slide, MARGIN, Inches(2.2), Inches(0.07), Inches(1.9), self.s['accent'])
        lines = [{'text': item['quote'], 'size': 30, 'bold': True, 'color': self.s['ink'],
                  'font': self.s['title_font'], 'ea': self.s.get('ea_font'), 'line_spacing': 1.2}]
        if item.get('attribution'):
            lines.append({'text': item['attribution'], 'size': 14, 'color': self.s['muted'],
                          'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                          'space_before': 16})
        box = add_text(slide, MARGIN + Inches(0.4), Inches(2.2), Inches(10.8), Inches(2.6), lines)
        self.anim_step(bar, box, effect='rise', dur=0.6, delay=0.15)
        self.footer(slide)
        self.notes(slide, item)

    def lay_image(self, item):
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        img_path = Path(item['image'])
        if not img_path.is_absolute():
            img_path = Path(self.d.get('_base', '.')) / img_path
        if img_path.exists():
            tilt = item.get('tilt', 0)
            if item.get('mask'):
                pic = pic_fill_shape(slide, img_path, item['mask'],
                                     Inches(6.1), y + Inches(0.15),
                                     Inches(6.3), Inches(4.3), rot=tilt,
                                     alt=item.get('caption') or item.get('title', ''))
            else:
                pic = slide.shapes.add_picture(str(img_path), Inches(6.1), y + Inches(0.15),
                                               width=Inches(6.3), height=Inches(4.3))
                try:  # cover-crop like image-full; never stretch a photo
                    from PIL import Image as _PILImage
                    cover_crop(pic, *_PILImage.open(img_path).size, 6.3, 4.3)
                except Exception:
                    pass
                if tilt:
                    pic.rotation = tilt
                set_alt(pic, item.get('caption') or item.get('title', ''))
            self.anim_step(pic, effect='wipe', dur=0.7, delay=0.15)
        else:
            ph = add_rect(slide, Inches(6.1), y + Inches(0.15), Inches(6.3), Inches(4.3),
                          self.panel_fill(), self.s.get('line', 'D9D9D9'))
            add_text(slide, Inches(6.35), y + Inches(2.1), Inches(5.8), Inches(0.4),
                     [{'text': chrome(self.lang, 'image_missing',
                                 path=item['image']), 'size': 12,
                       'color': self._panel_text(), 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font')}])
            self.anim_step(ph, effect='fade', dur=0.5, delay=0.15)
        bullets = item.get('bullets', [])
        bbox = add_text(slide, MARGIN, y + Inches(0.2), Inches(4.9), Inches(4.2),
                        self._bullet_lines(bullets, size=14.5, detail_size=12))
        for g in self._para_groups(bullets):
            self.anim_step((bbox, g))
        if item.get('caption'):
            add_text(slide, Inches(6.1), Inches(6.5), Inches(6.3), Inches(0.3),
                     [{'text': item['caption'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_image_full(self, item):
        """Full-bleed photo + dark overlay + big type — the 'cinematic' slide
        from the most-liked YouTube presentation tutorials (Luis Urrutia).
        item: {image, kicker, title, subtitle, overlay (bottom darkness 0-90,
        default 55; gradient scrim unless "gradient": false), duotone: true
        recolors the photo onto the style's ink->bg ramp}"""
        from PIL import Image as PILImage
        slide = self.new_slide(self.s['ink'])
        img_path = Path(item['image'])
        if not img_path.is_absolute():
            img_path = Path(self.d.get('_base', '.')) / img_path
        pic = None
        if img_path.exists():
            if item.get('duotone'):
                img_path = duotone_path(img_path, self.s['ink'], self.s['bg'])
            iw, ih = PILImage.open(img_path).size
            pic = slide.shapes.add_picture(str(img_path), 0, 0, EMU_W, EMU_H)
            cover_crop(pic, iw, ih, EMU_W, EMU_H)
            set_alt(pic, item.get('title', ''))
        ov = add_rect(slide, 0, 0, EMU_W, EMU_H, '000000')
        darkness = max(0, min(90, int(item.get('overlay', 55))))
        if item.get('gradient', True) and pic is not None:
            set_gradient_overlay(ov, max(0, darkness - 45), darkness)
        else:
            set_fill_alpha(ov, darkness)
        lines = []
        if item.get('kicker'):
            lines.append({'text': item['kicker'], 'size': 13, 'bold': True,
                          'color': 'FFFFFF', 'font': self.s['body_font'],
                          'ea': self.s.get('ea_font'), 'spc': 2.5, 'space_after': 12})
        lines.append({'text': item['title'], 'size': self.s.get('cover_size', 44),
                      'bold': True, 'color': 'FFFFFF', 'font': self.s['title_font'],
                      'ea': self.s.get('ea_font'), 'line_spacing': 1.08,
                      'space_after': 12})
        if item.get('subtitle'):
            lines.append({'text': item['subtitle'], 'size': 15.5, 'color': 'EDEDED',
                          'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                          'line_spacing': 1.3})
        box = add_text(slide, MARGIN, Inches(4.15), Inches(11.49), Inches(2.9), lines)
        if pic is not None:
            self.anim_step(pic, effect='fade', dur=0.9, delay=0.1)
        self.anim_step(box, effect='rise', dur=0.65, delay=0.35)
        self.notes(slide, item)

    def lay_figure(self, item):
        """SVG figure page — the HTML/SVG fusion path: complex diagrams
        (flows, timelines, architecture) authored as SVG with style tokens,
        embedded natively (vector in PowerPoint, PNG fallback elsewhere).
        item: {svg, title, kicker, caption, source}"""
        from PIL import Image as PILImage
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        svg_path = Path(item['svg'])
        if not svg_path.is_absolute():
            svg_path = Path(self.d.get('_base', '.')) / svg_path
        box_y, box_h = y + Inches(0.2), Inches(4.35)
        pic = None
        if svg_path.exists():
            png, blob = render_svg_figure(svg_path, self.s)
            if png is not None:
                iw, ih = PILImage.open(png).size
                bw, bh = Inches(11.49), box_h
                scale = min(bw / iw, bh / ih)
                w, h = int(iw * scale), int(ih * scale)
                pic = slide.shapes.add_picture(
                    str(png), MARGIN + (bw - w) // 2, box_y + (bh - h) // 2, w, h)
                try:
                    embed_svg(pic, slide, blob)
                except Exception:
                    pic = pic  # PNG fallback alone is still a valid figure
                set_alt(pic, item.get('caption') or item.get('title', ''))
                self.anim_step(pic, effect='fade', dur=0.7, delay=0.15)
        if pic is None:
            ph = add_rect(slide, MARGIN, box_y, Inches(11.49), box_h,
                          self.panel_fill())
            add_text(slide, MARGIN + Inches(0.4), box_y + Inches(1.9),
                     Inches(10.7), Inches(0.5),
                     [{'text': f"[ figure: {item['svg']} ]", 'size': 13,
                       'color': self._panel_text(), 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font')}])
        if item.get('caption'):
            add_text(slide, MARGIN, Inches(6.18), Inches(11.49), Inches(0.35),
                     [{'text': item['caption'], 'size': 11.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        if item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_closing(self, item):
        slide = self.new_slide(self.s.get('section_bg', self.s['ink']))
        ink = self.s.get('section_ink', self.s['bg'])
        lines = [{'text': item['title'], 'size': 34, 'bold': True, 'color': ink,
                  'font': self.s['title_font'], 'ea': self.s.get('ea_font'),
                  'line_spacing': 1.1, 'space_after': 18}]
        for p in item.get('points', []):
            lines.append({'text': f"▪  {p}", 'size': 16, 'color': ink,
                          'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                          'space_after': 10})
        box = add_text(slide, MARGIN, Inches(2.3), Inches(11.5), Inches(3.4), lines)
        self.anim_step((box, (0, 0)), effect='rise', dur=0.6, delay=0.1)
        for i in range(len(item.get('points', []))):
            self.anim_step((box, (i + 1, i + 1)))
        self.notes(slide, item)

    def _edge_label(self, text):
        """A letterspaced label running vertically down the left edge —
        the magazine furniture move (The Face / Japanese editorial): the
        margin stops being blank and becomes a compositional part. Uses
        true vertical text (bodyPr vert=eaVert), not a rotated box:
        rotation renders inconsistently across renderers, vertical flow
        does not. Display-level only; body text never turns."""
        box = add_text(self.cur_slide, Inches(0.16), Inches(1.0), Inches(0.44),
                       Inches(5.5),
                       [{'text': text, 'size': 10, 'color': self.s['muted'],
                         'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                         'align': PP_ALIGN.CENTER, 'spc': 3.5}],
                       align=PP_ALIGN.CENTER)
        box.text_frame._txBody.bodyPr.set('vert', 'eaVert')

    def lay_statement(self, item):
        """One giant structural word/number/symbol carries the page
        (Brody's load-bearing type); the assertion and a short body sit
        under it, and an optional shape-masked photo interlocks with the
        giant's right edge. The page's one sanctioned break may tilt the
        giant — nothing else on the page moves."""
        slide = self.new_slide(self.page_bg(item))
        if item.get('kicker'):
            add_text(slide, MARGIN, Inches(0.72), Inches(10), Inches(0.35),
                     [{'text': item['kicker'], 'size': 11.5, 'bold': True,
                       'color': self.s['accent'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'spc': 3}])
        big = item.get('big', '')
        n = len(big)
        size = 190 if n <= 2 else 150 if n <= 4 else 118 if n <= 6 else 92
        gbox = add_text(slide, MARGIN - Inches(0.05), Inches(1.12), Inches(9.8),
                        Inches(2.95),
                        [{'text': big, 'size': size, 'bold': True,
                          'color': self.s['accent'] if item.get('big_color') == 'accent'
                          else self.s['ink'],
                          'font': self.dfont(), 'ea': self.s.get('ea_font')}])
        if item.get('tilt'):
            gbox.rotation = item['tilt']
        self.anim_step(gbox, effect='rise', dur=0.6, delay=0.1)
        if item.get('image'):
            img_path = Path(item['image'])
            if not img_path.is_absolute():
                img_path = Path(self.d.get('_base', '.')) / img_path
            if img_path.exists():
                shp = pic_fill_shape(slide, img_path, item.get('mask', 'circle'),
                                     Inches(8.55), Inches(1.02), Inches(4.35),
                                     Inches(4.35),
                                     alt=item.get('caption') or item.get('title', ''))
                self.anim_step(shp, effect='fade', dur=0.6, delay=0.25)
        add_text(slide, MARGIN, Inches(4.48), Inches(11.5), Inches(0.8),
                 [{'text': item['title'], 'size': 24, 'bold': True,
                   'color': self.s['ink'], 'font': self.s['title_font'],
                   'ea': self.s.get('ea_font'), 'line_spacing': 1.1}])
        if item.get('body'):
            add_text(slide, MARGIN, Inches(5.34), Inches(10.6), Inches(0.95),
                     [{'text': item['body'], 'size': 13.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font'),
                       'line_spacing': 1.35}])
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        elif item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_exec_summary(self, item):
        """Executive summary (McKinsey synthesis page): the whole argument
        in miniature, up front — one governing thought at the top, three
        grouped supporting points beneath it, the ask at the bottom. The
        reader who stops after this page still knows what you think, why
        it matters, and what you want them to do (Pyramid Principle:
        answer first, support beneath). Open composition throughout:
        no fills, no boxes, no card array — the conclusion is carried by
        a 30pt assertion, the supports by numbered rules, the actions by
        accent dashes. item: {title (the conclusion, ≤28 chars),
        kicker, supports: [{heading ≤12, evidence ≤28}] (2-4, 3 is
        standard), actions: [1-2 lines ≤28 chars], source?}. One per
        deck, at the front (lint P1s a second one)."""
        slide = self.new_slide(self.page_bg(item))
        if self.s.get('header_rule', True):
            add_rect(slide, MARGIN, Inches(0.68), Inches(0.5), Inches(0.055),
                     self.s['accent'])
        if item.get('kicker'):
            add_text(slide, MARGIN, Inches(0.80), Inches(10), Inches(0.3),
                     [{'text': item['kicker'], 'size': 11, 'bold': True,
                       'color': self.s['accent'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'spc': 3}])
        cbox = add_text(slide, MARGIN, Inches(1.18), Inches(11.5), Inches(0.95),
                        [{'text': item['title'], 'size': 30, 'bold': True,
                          'color': self.s['ink'], 'font': self.s['title_font'],
                          'ea': self.s.get('ea_font'), 'line_spacing': 1.08}])
        self.anim_step(cbox, dur=0.5, delay=0.1)
        add_rect(slide, MARGIN, Inches(2.32), Inches(11.49), Pt(0.9),
                 self.s.get('line', 'D9D9D9'))
        supports = item.get('supports', [])[:4]
        n = len(supports)
        row_h = Inches(0.78) if n <= 3 else Inches(0.62)
        ev_dy = Inches(0.36) if n <= 3 else Inches(0.31)
        y = Inches(2.52)
        for i, sup in enumerate(supports):
            ry = y + row_h * i
            num = add_text(slide, MARGIN, ry, Inches(0.55), Inches(0.35),
                           [{'text': f"{i + 1:02d}", 'size': 15, 'bold': True,
                             'color': self.s['accent'],
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font')}])
            hbox = add_text(slide, MARGIN + Inches(0.62), ry - Inches(0.02),
                            Inches(10.9), Inches(0.35),
                            [{'text': sup.get('heading', ''), 'size': 16,
                              'bold': True, 'color': self.s['ink'],
                              'font': self.s['title_font'],
                              'ea': self.s.get('ea_font')}])
            ebox = add_text(slide, MARGIN + Inches(0.62), ry + ev_dy,
                            Inches(10.9), Inches(0.3),
                            [{'text': sup.get('evidence', ''), 'size': 13.5,
                              'color': self.s['muted'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font')}])
            self.anim_step(num, hbox, ebox, dur=0.5, delay=0.1)
        ay = y + row_h * n + Inches(0.28)
        add_rect(slide, MARGIN, ay, Inches(0.5), Inches(0.055), self.s['accent'])
        add_text(slide, MARGIN, ay + Inches(0.14), Inches(3), Inches(0.3),
                 [{'text': chrome(self.lang, 'actions'), 'size': 11, 'bold': True,
                   'color': self.s['accent'], 'font': self.s['body_font'],
                   'ea': self.s.get('ea_font'), 'spc': 3}])
        for j, act in enumerate(item.get('actions', [])[:2]):
            ayy = ay + Inches(0.48) + Inches(0.45) * j
            add_rect(slide, MARGIN, ayy + Inches(0.13), Inches(0.28),
                     Inches(0.05), self.s['accent'])
            abox = add_text(slide, MARGIN + Inches(0.45), ayy, Inches(11.0),
                            Inches(0.35),
                            [{'text': act, 'size': 15, 'color': self.s['ink'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font')}])
            self.anim_step(abox, dur=0.5, delay=0.1)
        if item.get('source'):
            add_text(slide, MARGIN, Inches(6.62), Inches(11.5), Inches(0.3),
                     [{'text': item['source'], 'size': 9.5, 'color': self.s['muted'],
                       'font': self.s['body_font'], 'ea': self.s.get('ea_font')}])
        self.footer(slide)
        self.notes(slide, item)

    def lay_decision(self, item):
        """Decision page: the page that asks for a ruling — what is to
        be decided, the options side by side (each with its gain AND
        its cost; an option without a cost is a sales pitch), and the
        recommendation with the price it accepts. Open composition:
        option columns split by vertical hairlines, no cards, no
        fills; the recommended option (highlight, required — a
        decision page without a recommendation is a menu) keeps the
        accent and ink text, the others retreat to muted. The verdict
        line at the bottom states the recommendation and the cost
        being accepted, answering the exec-summary's ask.
        item: {title (conclusion), kicker, question ≤32,
        options: [{name ≤10, gain ≤28, cost ≤28}] (2-3),
        highlight: recommended index, verdict ≤44}."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        line_col = self.s.get('line', 'D9D9D9')
        qy = y + Inches(0.08)
        add_text(slide, MARGIN, qy + Inches(0.03), Inches(0.95), Inches(0.3),
                 [{'text': chrome(self.lang, 'decision_question'), 'size': 11,
                   'bold': True,
                   'color': self.s['accent'], 'font': self.s['body_font'],
                   'ea': self.s.get('ea_font'), 'spc': 3}])
        qbox = add_text(slide, MARGIN + Inches(1.05), qy, Inches(10.4),
                        Inches(0.4),
                        [{'text': item.get('question', ''), 'size': 15.5,
                          'bold': True, 'color': self.s['ink'],
                          'font': self.s['title_font'],
                          'ea': self.s.get('ea_font')}])
        self.anim_step(qbox, dur=0.5, delay=0.1)
        add_rect(slide, MARGIN, Inches(2.58), Inches(11.49), Pt(0.9),
                 line_col)
        opts = item.get('options', [])[:3]
        n = max(len(opts), 1)
        hl = item.get('highlight')
        gap = Inches(0.55)
        col_w = (Inches(11.49) - gap * (n - 1)) / n
        oy = Inches(2.82)
        for i, opt in enumerate(opts):
            x = MARGIN + (col_w + gap) * i
            if i:
                div = add_rect(slide, x - gap / 2, oy, Pt(0.9),
                               Inches(2.55), line_col)
                self.anim_step(div, effect='fade', dur=0.4, delay=0.1)
            rec = (i == hl)
            runs = [{'text': opt.get('name', ''), 'size': 17, 'bold': True,
                     'color': self.s['accent'] if rec else self.s['ink'],
                     'font': self.s['title_font'],
                     'ea': self.s.get('ea_font')}]
            if rec:
                runs.append({'text': chrome(self.lang, 'recommended'),
                             'size': 11, 'bold': True,
                             'color': self.s['accent'],
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font'), 'spc': 3})
            nbox = add_text(slide, x, oy, col_w, Inches(0.4),
                            [{'runs': runs, 'size': 17,
                              'color': self.s['ink'],
                              'font': self.s['title_font'],
                              'ea': self.s.get('ea_font')}])
            rule = add_rect(slide, x, oy + Inches(0.46), Inches(0.5),
                            Inches(0.05),
                            self.s['accent'] if rec else line_col)
            tcol = self.s['ink'] if rec else self.s['muted']
            lines = []
            for lab, key in ((chrome(self.lang, 'gain'), 'gain'),
                             (chrome(self.lang, 'cost'), 'cost')):
                lines.append({'text': lab, 'size': 11, 'bold': True,
                              'color': self.s['muted'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'), 'spc': 3,
                              'space_before': 10 if key == 'cost' else 0,
                              'space_after': 3})
                lines.append({'text': opt.get(key, ''), 'size': 13.5,
                              'color': tcol, 'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'),
                              'line_spacing': 1.25, 'space_after': 0})
            obox = add_text(slide, x, oy + Inches(0.66), col_w,
                            Inches(1.95), lines)
            self.anim_step(nbox, rule, obox, dur=0.5, delay=0.1)
        vy = Inches(5.62)
        add_rect(slide, MARGIN, vy, Inches(11.49), Pt(0.9), line_col)
        add_rect(slide, MARGIN, vy + Inches(0.22), Inches(0.5),
                 Inches(0.055), self.s['accent'])
        add_text(slide, MARGIN, vy + Inches(0.36), Inches(3), Inches(0.3),
                 [{'text': chrome(self.lang, 'verdict'), 'size': 11, 'bold': True,
                   'color': self.s['accent'], 'font': self.s['body_font'],
                   'ea': self.s.get('ea_font'), 'spc': 3}])
        vbox = add_text(slide, MARGIN, vy + Inches(0.68), Inches(11.49),
                        Inches(0.4),
                        [{'text': item.get('verdict', ''), 'size': 15.5,
                          'bold': True, 'color': self.s['ink'],
                          'font': self.s['body_font'],
                          'ea': self.s.get('ea_font'),
                          'line_spacing': 1.15}])
        self.anim_step(vbox, dur=0.5, delay=0.15)
        self.footer(slide)
        self.notes(slide, item)

    def lay_risk(self, item):
        """Risk / mitigation page: each risk on one row — name,
        probability, impact, mitigation, owner — split by hairlines,
        no fills, no traffic-light colors (red/amber/green would be
        three new hues and a colorblind trap; level is carried by a
        dot scale and the word itself). Probability/impact are
        高/中/低, drawn as ●●●/●●○/●○○ in ink over line color with
        the word beneath. highlight marks the story risk (name in
        accent); every risk needs a mitigation (lint P0 without one)
        and should name an owner (P1 without — an unowned risk is a
        worry, not a plan).
        item: {title, kicker, risks: [{name ≤16,
        probability: 高|中|低, impact: 高|中|低,
        mitigation ≤40, owner ≤8}] (3-5), highlight?, takeaway?}."""
        slide = self.new_slide(self.page_bg(item))
        y = self.header(slide, item['title'], item.get('kicker'))
        line_col = self.s.get('line', 'D9D9D9')
        _rc = chrome(self.lang, 'risk_cols')
        cols = [(_rc[0], MARGIN, Inches(3.05), PP_ALIGN.LEFT),
                (_rc[1], Inches(4.22), Inches(0.9), PP_ALIGN.CENTER),
                (_rc[2], Inches(5.32), Inches(0.9), PP_ALIGN.CENTER),
                (_rc[3], Inches(6.52), Inches(4.15), PP_ALIGN.LEFT),
                (_rc[4], Inches(10.97), Inches(1.44), PP_ALIGN.LEFT)]
        hy = y + Inches(0.12)
        for lab, x, w, al in cols:
            add_text(slide, x, hy, w, Inches(0.3),
                     [{'text': lab, 'size': 11, 'bold': True,
                       'color': self.s['muted'],
                       'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'spc': 3,
                       'align': al}], align=al)
        add_rect(slide, MARGIN, hy + Inches(0.38), Inches(11.49),
                 Pt(0.9), line_col)
        risks = item.get('risks', [])[:5]
        n = max(len(risks), 1)
        top = hy + Inches(0.52)
        bottom = Inches(6.08) if item.get('takeaway') else Inches(6.75)
        row_h = min(Inches(0.98), (bottom - top) / n)
        ry0 = top + ((bottom - top) - row_h * n) / 2
        hl = item.get('highlight')
        dots = RISK_LEVELS  # 高/中/低 or High/Medium/Low
        for i, r in enumerate(risks):
            ry = ry0 + row_h * i
            if i:
                add_rect(slide, MARGIN, ry, Inches(11.49), Pt(0.9),
                         line_col)
            story = (i == hl)
            nbox = add_text(slide, MARGIN, ry + Inches(0.14),
                            Inches(3.05), row_h - Inches(0.2),
                            [{'text': r.get('name', ''), 'size': 14.5,
                              'bold': True,
                              'color': (self.s['accent'] if story
                                        else self.s['ink']),
                              'font': self.s['title_font'],
                              'ea': self.s.get('ea_font'),
                              'line_spacing': 1.15}])
            targets = [nbox]
            for key, x in (('probability', Inches(4.22)),
                           ('impact', Inches(5.32))):
                lv = r.get(key, '')
                filled = dots.get(lv, 0)
                runs = []
                if filled:
                    runs.append({'text': '●' * filled, 'size': 10,
                                 'color': self.s['ink'],
                                 'font': self.s['body_font'],
                                 'ea': self.s.get('ea_font')})
                if filled < 3:
                    runs.append({'text': '○' * (3 - filled), 'size': 10,
                                 'color': line_col,
                                 'font': self.s['body_font'],
                                 'ea': self.s.get('ea_font')})
                dbox = add_text(slide, x, ry + Inches(0.12), Inches(0.9),
                                Inches(0.55),
                                [{'runs': runs, 'size': 10,
                                  'color': self.s['ink'],
                                  'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font'),
                                  'align': PP_ALIGN.CENTER,
                                  'space_after': 1},
                                 {'text': lv, 'size': 11,
                                  'bold': dots.get(lv) == 3,
                                  'color': (self.s['ink'] if dots.get(lv) != 1
                                            else self.s['muted']),
                                  'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font'),
                                  'align': PP_ALIGN.CENTER}],
                                align=PP_ALIGN.CENTER)
                targets.append(dbox)
            mbox = add_text(slide, Inches(6.52), ry + Inches(0.14),
                            Inches(4.15), row_h - Inches(0.2),
                            [{'text': r.get('mitigation', ''),
                              'size': 13, 'color': self.s['ink'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font'),
                              'line_spacing': 1.2}])
            obox = add_text(slide, Inches(10.97), ry + Inches(0.14),
                            Inches(1.44), Inches(0.35),
                            [{'text': r.get('owner', ''), 'size': 13,
                              'color': self.s['muted'],
                              'font': self.s['body_font'],
                              'ea': self.s.get('ea_font')}])
            targets += [mbox, obox]
            self.anim_step(*targets, dur=0.5, delay=0.1)
        if item.get('takeaway'):
            self._takeaway(slide, item['takeaway'])
        self.footer(slide)
        self.notes(slide, item)

    def lay_appendix(self, item):
        """Appendix divider: the door into the back matter. Same open
        composition as a section page but on the page ground (the appendix
        is reference, not a new chapter — no dark field), with the
        appendix contents listed beneath the title so the reader can see
        what backup exists before flipping. The builder numbers the
        entries A-1, A-2… in listed order, matching the appendix pages'
        own numbering (deck order). item: {title, kicker, subtitle?,
        items: [{title ≤28, desc? ≤40}]} (1-8 items). The divider itself
        carries no A-N label and is not counted as an appendix page."""
        slide = self.new_slide(self.page_bg(item))
        if self.s.get('header_rule', True):
            add_rect(slide, MARGIN, Inches(0.68), Inches(0.5), Inches(0.055),
                     self.s['accent'])
        if item.get('kicker'):
            add_text(slide, MARGIN, Inches(0.80), Inches(10), Inches(0.3),
                     [{'text': item['kicker'], 'size': 11, 'bold': True,
                       'color': self.s['accent'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font'), 'spc': 3}])
        tbox = add_text(slide, MARGIN, Inches(1.18), Inches(11.5), Inches(0.8),
                        [{'text': item['title'], 'size': 34, 'bold': True,
                          'color': self.s['ink'], 'font': self.s['title_font'],
                          'ea': self.s.get('ea_font'), 'line_spacing': 1.05}])
        self.anim_step(tbox, dur=0.5, delay=0.1)
        y = Inches(2.10)
        if item.get('subtitle'):
            add_text(slide, MARGIN, y, Inches(11.5), Inches(0.35),
                     [{'text': item['subtitle'], 'size': 15,
                       'color': self.s['muted'], 'font': self.s['body_font'],
                       'ea': self.s.get('ea_font')}])
            y = Inches(2.62)
        else:
            y = Inches(2.45)
        add_rect(slide, MARGIN, y, Inches(11.49), Pt(0.9),
                 self.s.get('line', 'D9D9D9'))
        items = item.get('items', [])[:8]
        n = max(len(items), 1)
        row_h = min(Inches(0.72), (Inches(6.85) - y - Inches(0.2)) / n)
        for i, it in enumerate(items):
            ry = y + Inches(0.2) + row_h * i
            lab = add_text(slide, MARGIN, ry, Inches(0.7), Inches(0.35),
                           [{'text': f"A-{i + 1}", 'size': 15, 'bold': True,
                             'color': self.s['accent'],
                             'font': self.s['body_font'],
                             'ea': self.s.get('ea_font')}])
            hbox = add_text(slide, MARGIN + Inches(0.85), ry - Inches(0.02),
                            Inches(10.65), Inches(0.35),
                            [{'text': it.get('title', ''), 'size': 15,
                              'bold': True, 'color': self.s['ink'],
                              'font': self.s['title_font'],
                              'ea': self.s.get('ea_font')}])
            # each directory entry jumps to its A-N page (v1.47.0)
            dest = self._nav['appendix'].get(f"A-{i + 1}")
            self._link_box(lab, dest)
            self._link_box(hbox, dest)
            targets = [lab, hbox]
            if it.get('desc'):
                dbox = add_text(slide, MARGIN + Inches(0.85),
                                ry + Inches(0.30), Inches(10.65), Inches(0.3),
                                [{'text': it['desc'], 'size': 12.5,
                                  'color': self.s['muted'],
                                  'font': self.s['body_font'],
                                  'ea': self.s.get('ea_font')}])
                targets.append(dbox)
            self.anim_step(*targets, dur=0.5, delay=0.1)
        self.footer(slide)
        self.notes(slide, item)

    # ---------- client VI logo (brand.json, v1.31.0) ----------
    def _logo_image(self, rel):
        """(path to embed, aspect, svg bytes or None), cached per file.
        SVG logos rasterize to a PNG fallback and embed the vector too,
        same as figure SVGs."""
        if rel in self._logo_cache:
            return self._logo_cache[rel]
        from PIL import Image as _Im
        src = self.proj / rel
        svg_blob = None
        path = src
        if src.suffix.lower() == '.svg':
            import hashlib, tempfile
            svg_blob = src.read_bytes()
            key = hashlib.md5(svg_blob).hexdigest()[:12]
            path = Path(tempfile.gettempdir()) / f'ud-logo-{key}.png'
            if not path.exists():
                import cairosvg
                cairosvg.svg2png(bytestring=svg_blob, write_to=str(path),
                                 output_width=1200)
        with _Im.open(path) as im:
            aspect = im.width / im.height
        out = (path, aspect, svg_blob)
        self._logo_cache[rel] = out
        return out

    def _brand_logo(self, item):
        """Place the brand logo per brand.json rules (engine/brand.py):
        one height everywhere, top corner on the content margin, clear
        space by construction — content pages hang it above the header
        rule row (bottom = 0.68" - clear space), cover/section/closing
        sit it at max(clear space, 0.40") from the top. Dark grounds
        take file_reversed when the VI provides one. Chrome, not
        content: no entrance animation, like the footer."""
        brand, logo = self.brand, (self.brand.get('logo') or {})
        lay = item.get('layout', 'bullets')
        if not logo_on_page(brand, lay):
            return
        st = self.s
        if lay == 'cover':
            mode = st.get('cover', 'band')
            if mode == 'full':
                ground = st.get('cover_bg', st['accent'])
            elif mode == 'split' and logo.get('placement', 'top-right') == 'top-right':
                ground = st['accent']  # logo sits on the accent panel
            else:
                ground = st['bg']
        elif lay in ('section', 'closing'):
            ground = st.get('section_bg', st['ink'])
        elif item.get('tone') == 'surface' or (
                st.get('surface2') and (lay == 'appendix'
                                        or item.get('appendix'))):
            ground = st.get('surface', st['bg'])  # dark appendix rests raised
        else:
            ground = st['bg']
        rel = logo['file']
        if _lum(ground) < 0.20 and logo.get('file_reversed'):
            rel = logo['file_reversed']
        path, aspect, svg_blob = self._logo_image(rel)
        h_in = float(logo.get('height_in', 0.30))
        cs_in = float(logo.get('clear_space_in', 0.20))
        w_in = min(aspect * h_in, LOGO_MAX_WIDTH_IN)
        h_in = w_in / aspect
        if logo.get('placement', 'top-right') == 'top-left':
            x = MARGIN
        else:
            x = EMU_W - MARGIN - Inches(w_in)
        if lay in ('cover', 'section', 'closing'):
            y = Inches(max(cs_in, 0.40))
        else:
            y = Inches(0.68 - cs_in - h_in)
        pic = self.cur_slide.shapes.add_picture(
            str(path), x, y, Inches(w_in), Inches(h_in))
        if svg_blob:
            embed_svg(pic, self.cur_slide, svg_blob)
        set_alt(pic, logo.get('alt')
                or (f"{brand['name']} logo" if brand.get('name') else 'logo'))

    def build(self, out):
        dispatch = {'cover': self.lay_cover, 'section': self.lay_section,
                    'agenda': self.lay_agenda, 'bullets': self.lay_bullets,
                    'two-col': self.lay_two_col, 'data': self.lay_data,
                    'matrix': self.lay_matrix, 'timeline': self.lay_timeline,
                    'gantt': self.lay_gantt,
                    'before-after': self.lay_before_after,
                    'funnel': self.lay_data,
                    'table': self.lay_table, 'kpi': self.lay_kpi,
                    'org': self.lay_org, 'logo-wall': self.lay_logo_wall,
                    'quote': self.lay_quote, 'image': self.lay_image,
                    'image-full': self.lay_image_full, 'figure': self.lay_figure,
                    'statement': self.lay_statement,
                    'exec-summary': self.lay_exec_summary,
                    'decision': self.lay_decision, 'risk': self.lay_risk,
                    'appendix': self.lay_appendix,
                    'closing': self.lay_closing}
        # appendix numbering (A-1, A-2… in deck order): assigned up front
        # so the footer and the divider can both use it. The divider
        # itself (layout 'appendix') carries no label and is not counted.
        self._appendix_map = {}
        _n = 0
        for _i, _s in enumerate(self.d['slides']):
            if _s.get('appendix') and _s.get('layout') != 'appendix':
                _n += 1
                self._appendix_map[_i] = f"A-{_n}"
        for idx, item in enumerate(self.d['slides']):
            self._cur_idx = idx
            self._cur_appendix = self._appendix_map.get(idx)
            self._cur_see_ref = item.get('see_appendix')
            fn = dispatch.get(item.get('layout', 'bullets'))
            if fn is None:
                raise SystemExit(f"unknown layout: {item.get('layout')}")
            fn(item)
            self._brand_logo(item)
            if item.get('edge'):
                self._edge_label(item['edge'])
        self._apply_links()
        if self.motion_on:
            self._inject_motion()
        self.prs.save(out)
        return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('project')
    ap.add_argument('--style', default='swiss-grid')
    ap.add_argument('--out', default=None)
    ap.add_argument('--gallery', action='store_true')
    ap.add_argument('--motion', choices=['on', 'off'], default=None,
                    help='on: transitions + entrance animations; off: static slides. '
                         'Default: deck.json "motion" decides, else static.')
    ap.add_argument('--lang', choices=['zh', 'en', 'all'], default=None,
                    help='bilingual deck edition(s) to build; default: '
                         'both editions of a bilingual deck, the single '
                         'deck otherwise')
    args = ap.parse_args()
    proj = Path(args.project)
    deck = load_json(proj / 'deck.json')
    deck['_base'] = str(proj)
    # bilingual sync (v1.49.0): resolve each edition's text slots
    # before anything reads the deck; a broken slot (missing/empty
    # translation) refuses the build, same rule as a broken data
    # binding -- a blank English page must not ship silently
    langs, lang_errs = deck_languages(deck)
    if lang_errs:
        raise SystemExit('bilingual:\n  ' + '\n  '.join(lang_errs))
    if langs:
        slot_p0, _slot_p1 = validate_slots(deck, langs)
        if slot_p0:
            raise SystemExit('bilingual:\n  ' + '\n  '.join(slot_p0))
        editions = langs if args.lang in (None, 'all') else [args.lang]
    elif args.lang in ('zh', 'en'):
        raise SystemExit(f'--lang {args.lang}: deck.json declares no '
                         f'"languages" — add "languages": ["zh", "en"] '
                         f'and slot the text, or build without --lang')
    else:
        editions = [None]
    outdir = proj / 'out'
    outdir.mkdir(exist_ok=True)
    styles = [args.style]
    if args.gallery:
        styles = sorted(p.name for p in (ROOT / 'styles').iterdir() if (p / 'style.json').exists())
    try:
        brand = load_brand(proj)
    except Exception as e:
        raise SystemExit(f'brand.json: unreadable ({e})')
    for name in styles:
        style = load_json(ROOT / 'styles' / name / 'style.json')
        if brand:
            # never build on a broken VI: a forbidden color or a missing
            # logo shipping silently is worse than not building (the
            # data-pipeline rule, applied to brand.json)
            bp0, _bp1 = validate_brand(brand, proj, style, deck)
            if bp0:
                raise SystemExit(f'brand.json ({name}):\n  '
                                 + '\n  '.join(bp0))
            style = apply_brand(style, brand)
        for lang in editions:
            edeck = resolve_lang(deck, lang) if lang else deck
            if lang:
                edeck['_base'] = str(proj)
            errs = resolve_deck(edeck, proj)
            if errs:  # never build on a broken binding: stale numbers ship
                raise SystemExit('data pipeline:\n  ' + '\n  '.join(errs))
            if args.out and len(styles) == 1 and len(editions) == 1:
                out = args.out
            elif args.out and len(styles) == 1:
                stem = args.out[:-5] if args.out.endswith('.pptx') \
                    else args.out
                out = f"{stem}.{lang}.pptx"
            else:
                suffix = f".{lang}" if lang else ''
                out = str(outdir / f"{name}{suffix}.pptx")
            motion_cfg = resolve_config(style.get('motion'),
                                        edeck.get('motion'), args.motion)
            Deck(edeck, style, motion_cfg, brand=brand,
                 proj=proj).build(out)
            print(f"built {out}"
                  + (' [motion]' if motion_cfg.get('enabled') else ''))


if __name__ == '__main__':
    main()
