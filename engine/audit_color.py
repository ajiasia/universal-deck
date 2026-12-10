#!/usr/bin/env python3
"""universal-deck color audit: measure a built deck's actual 60-30-10 split.

Renders nothing itself — feed it slide PNGs (e.g. from a LibreOffice PDF
export via pdftoppm). Each pixel is classified to the nearest style token;
photo pixels land in "image/other". The rule (METHOD 「统一与变化」):
~60% page ground (bg), ~30% structure & text mass (surface/ink/muted/line),
~10% accent. Accent creeping past ~15% of the non-image area, or the ground
falling under ~40%, means the palette discipline slipped.

Usage: python3 engine/audit_color.py <style_name> <png_dir_or_files...>
       [--deck <deck.json>]  # with deck.json, cover/section/closing/
                             # image-full pages are excluded — full-bleed
                             # color and photo pages are the declared
                             # exception to the ratio, as in METHOD.
       python3 engine/audit_color.py <style_name> --cvd --deck <deck.json>
           [--page N] [--deficiency protanopia|deuteranopia|tritanopia]
                             # colorblind audit: Machado simulation + CIEDE2000
                             # on the chart colors the builder actually paints
                             # (no pixels involved); default all data pages
                             # and all three deficiencies.
Exit code is always 0 — this is an audit report, not a gate.
"""
import json, sys
from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
GROUPS = [('bg', '60 ground'), ('surface', '30 structure'),
          ('ink', '30 structure'), ('muted', '30 structure'),
          ('line', '30 structure'), ('accent', '10 accent'),
          ('accent2', '10 accent')]


def hexrgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def audit(style_name, pngs, deck_path=None):
    style = json.loads((ROOT / 'styles' / style_name / 'style.json').read_text())
    tokens = [(g, hexrgb(style[k])) for k, g in GROUPS if k in style]
    if deck_path:
        layouts = [s.get('layout', 'bullets')
                   for s in json.loads(Path(deck_path).read_text(encoding='utf-8'))['slides']]
        skip = {'cover', 'section', 'closing', 'image-full'}
        kept = [p for p, lay in zip(pngs, layouts) if lay not in skip]
        print(f"(excluding {len(pngs) - len(kept)} full-bleed/photo pages: "
              f"cover/section/closing/image-full)")
        pngs = kept
    counts = {'60 ground': 0, '30 structure': 0, '10 accent': 0, 'image/other': 0}
    total = 0
    for p in pngs:
        im = Image.open(p).convert('RGB')
        im.thumbnail((320, 320))
        raw = im.tobytes()
        total += len(raw) // 3
        for i in range(0, len(raw), 3):
            r, g, b = raw[i], raw[i + 1], raw[i + 2]
            best, bd = None, 3 * 255 * 255
            for grp, (tr, tg, tb) in tokens:
                d = (r - tr) ** 2 + (g - tg) ** 2 + (b - tb) ** 2
                if d < bd:
                    best, bd = grp, d
            counts[best if bd < 3600 else 'image/other'] += 1  # ~60/255 per channel
    non_img = total - counts['image/other']
    print(f"color audit · {style_name} · {len(pngs)} slides")
    for k in ('60 ground', '30 structure', '10 accent', 'image/other'):
        share = counts[k] / total * 100
        base = counts[k] / non_img * 100 if non_img and k != 'image/other' else share
        print(f"  {k:12s} {share:5.1f}% of page" +
              (f"  ({base:.1f}% of non-image area)" if k != 'image/other' else ''))
    if non_img:
        acc = counts['10 accent'] / non_img * 100
        gnd = counts['60 ground'] / non_img * 100
        if acc > 15:
            print(f"  WARN accent at {acc:.1f}% of non-image area — past the 10% "
                  f"discipline, heading for noise")
        if gnd < 40:
            print(f"  WARN ground at {gnd:.1f}% — pages are losing their base color")
        if acc <= 15 and gnd >= 40:
            print("  OK within 60-30-10 discipline")


# --- colorblind simulation (Machado et al. 2009) ---------------------------
#
# A second audit on the same file, but it reads deck.json + style.json
# instead of rendered pixels: the colors a multi-category chart paints are
# fully determined by the builder's palette rule, so the check measures
# exactly what the deck will show. For every data page it reconstructs the
# (label, color) pairs the builder assigns, runs each color through the
# protanopia / deuteranopia / tritanopia simulation in linear sRGB, and
# scores every pair with CIEDE2000. A pair under the threshold is one the
# reader cannot tell apart — the report names the page, the chart type,
# the two categories/series, the deficiency and the simulated ΔE00, plus
# whether the chart's direct labels already carry the identity (then the
# collision is readable anyway) or the colors must change.
#
# Threshold: ΔE00 < 10 is a collision, 10–15 is marginal. The just-noticeable
# difference is ~2.3, but chart marks are small and read at a glance, so the
# bar sits well above JND; calibration on all 23 styles (see METHOD
# 「色盲检验」): highlight pairs (accent vs context gray) clear 19.6 in every
# deficiency, the ink/muted neutral pair bottoms out at 10.9, so 10 keeps the
# skill's working neutrals passing while catching real collisions. This is an
# audit report, not a gate — exit code is always 0, same as the pixel audit.

import math

CVD_THRESHOLD = 10.0   # ΔE00 below this: 撞色 (indistinguishable)
CVD_WARN = 15.0        # 10–15: 勉强 (tellable side by side, confusable at a glance)

# Machado et al. 2009, "A Physiologically-based Model for Simulation of
# Color Vision Deficiency", severity 1.0 (full dichromacy) matrices.
CVD_MATRICES = {
    'protanopia': [[0.567, 0.433, 0.0], [0.558, 0.442, 0.0], [0.0, 0.242, 0.758]],
    'deuteranopia': [[0.625, 0.375, 0.0], [0.700, 0.300, 0.0], [0.0, 0.300, 0.700]],
    'tritanopia': [[0.950, 0.050, 0.0], [0.0, 0.433, 0.567], [0.0, 0.475, 0.525]],
}
CVD_ALIASES = {'protan': 'protanopia', 'deutan': 'deuteranopia',
               'tritan': 'tritanopia'}
# How each chart type carries series/category identity when two colors
# collide: 'full' = every mark is directly labelled by name (collision is
# readable anyway), 'partial' = wide marks are labelled, thin ones fall back
# to the legend, 'none' = identity lives only in the legend swatch color.
CVD_LABEL_COVER = {
    'funnel': ('full', '每段左侧直标名+值，故事段另有宽度落差——直标兜底'),
    'waffle': ('none', '格子归属只认颜色，图例色块一撞就分不清——加 highlight 或换风格'),
    'slope': ('full', '两端直标名+值——直标兜底'),
    'dumbbell': ('full', '每点直标值与变化量，前后位置另有区分——直标兜底'),
    'waterfall': ('full', '每柱直标值，增减另有上下方向——直标兜底'),
    'composition': ('partial', '够宽的段内直标名+%，细段只靠图例——撞色的细段须改色或加 highlight'),
    'donut': ('full', '每段环外直标名+%，圆心故事数——直标兜底'),
    'lollipop': ('full', '每行直标值、行按值排，颜色不担身份——直标兜底'),
    'scatter': ('full', '每点直标名——直标兜底'),
    'combo': ('full', '柱线形态不同，线点逐点直标值——直标兜底'),
    'bar': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
    'hbar': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
    'line': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
}


def _srgb_to_lin(c):
    c = c / 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _lin_to_srgb(c):
    c = max(0.0, min(1.0, c))
    return 255 * (12.92 * c if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055)


def _simulate_cvd(rgb, matrix):
    lin = [_srgb_to_lin(c) for c in rgb]
    out = [sum(matrix[i][j] * lin[j] for j in range(3)) for i in range(3)]
    return tuple(_lin_to_srgb(c) for c in out)


def _rgb_to_lab(rgb):
    r, g, b = (_srgb_to_lin(c) for c in rgb)
    x = r * 0.4124 + g * 0.3576 + b * 0.1805
    y = r * 0.2126 + g * 0.7152 + b * 0.0722
    z = r * 0.0193 + g * 0.1192 + b * 0.9505
    x, y, z = x / 0.95047, y / 1.0, z / 1.08883
    f = lambda t: t ** (1 / 3) if t > 0.008856 else 7.787 * t + 16 / 116
    fx, fy, fz = f(x), f(y), f(z)
    return (116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz))


def ciede2000(lab1, lab2):
    """CIEDE2000 ΔE*00. Validated against Sharma's test data
    (Lab (50, 2.6772, -79.7751) vs (50, 0, -82.7485) -> 2.0425)."""
    L1, a1, b1 = lab1
    L2, a2, b2 = lab2
    C1, C2 = math.hypot(a1, b1), math.hypot(a2, b2)
    Cb = (C1 + C2) / 2
    G = 0.5 * (1 - math.sqrt(Cb ** 7 / (Cb ** 7 + 25 ** 7))) if Cb else 0.0
    ap1, ap2 = (1 + G) * a1, (1 + G) * a2
    Cp1, Cp2 = math.hypot(ap1, b1), math.hypot(ap2, b2)

    def hp(ap, b):
        if ap == 0 and b == 0:
            return 0.0
        h = math.degrees(math.atan2(b, ap))
        return h + 360 if h < 0 else h

    hp1, hp2 = hp(ap1, b1), hp(ap2, b2)
    dLp, dCp = L2 - L1, Cp2 - Cp1
    if Cp1 * Cp2 == 0:
        dhp = 0.0
    else:
        dhp = hp2 - hp1
        if dhp > 180:
            dhp -= 360
        elif dhp < -180:
            dhp += 360
    dHp = 2 * math.sqrt(Cp1 * Cp2) * math.sin(math.radians(dhp / 2))
    Lbp, Cbp = (L1 + L2) / 2, (Cp1 + Cp2) / 2
    if Cp1 * Cp2 == 0:
        hbp = hp1 + hp2
    else:
        d = abs(hp1 - hp2)
        if d <= 180:
            hbp = (hp1 + hp2) / 2
        elif hp1 + hp2 < 360:
            hbp = (hp1 + hp2 + 360) / 2
        else:
            hbp = (hp1 + hp2 - 360) / 2
    T = (1 - 0.17 * math.cos(math.radians(hbp - 30))
         + 0.24 * math.cos(math.radians(2 * hbp))
         + 0.32 * math.cos(math.radians(3 * hbp + 6))
         - 0.20 * math.cos(math.radians(4 * hbp - 63)))
    dtheta = 30 * math.exp(-((hbp - 275) / 25) ** 2)
    Rc = 2 * math.sqrt(Cbp ** 7 / (Cbp ** 7 + 25 ** 7)) if Cbp else 0.0
    Sl = 1 + 0.015 * (Lbp - 50) ** 2 / math.sqrt(20 + (Lbp - 50) ** 2)
    Sc = 1 + 0.045 * Cbp
    Sh = 1 + 0.015 * Cbp * T
    Rt = -math.sin(math.radians(2 * dtheta)) * Rc
    return math.sqrt((dLp / Sl) ** 2 + (dCp / Sc) ** 2 + (dHp / Sh) ** 2
                     + Rt * (dCp / Sc) * (dHp / Sh))


def _lum(hexstr):
    h = hexstr.replace('#', '')
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _mix(h1, h2, t):
    a, b = h1.replace('#', ''), h2.replace('#', '')
    return ''.join(f'{round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t):02X}'
                   for i in (0, 2, 4))


def _gray_ctx(style):
    # Same rule as engine/build_pptx.py: D9D9D9 is quiet on light pages but
    # glares on dark ones, so dark styles mix bg toward ink instead.
    return ('D9D9D9' if _lum(style['bg']) >= 0.25
            else _mix(style['bg'], style['ink'], 0.38))


def _palette(style):
    # The builder's multi-category palette, in deck order, cycling.
    return [style['accent'], style['ink'], style['muted'],
            style.get('accent2', style['accent'])]


def _load_chart_csv(path):
    """Same shape as engine/build_pptx.load_chart_csv: header row =
    [category column, series names...], one row per category."""
    import csv
    rows = [r for r in csv.reader(open(path, encoding='utf-8-sig'))
            if any(c.strip() for c in r)]
    header, body = rows[0], rows[1:]
    cats = [r[0] for r in body]
    series = [{'name': header[i],
               'values': [float(r[i].replace(',', '').replace('%', '')) for r in body]}
              for i in range(1, len(header))]
    return cats, series


def chart_colors(chart, style):
    """Reconstruct the (label, hex) pairs the builder actually paints to tell
    categories/series apart on this chart, mirroring build_pptx.py exactly.
    Returns (labels, colors) with one entry per color ROLE that must be told
    apart. With a highlight the non-story categories all share one context
    gray on purpose, so they collapse to a single '其他' role — comparing
    them against each other would be a false positive (they are not meant
    to be distinguished). Without a highlight every category/series keeps
    its own palette color and each one is a role.
    Charts whose marks all share one color return a single entry."""
    typ = chart.get('type', 'bar')
    cats = [str(c) for c in chart.get('categories', [])]
    sers = chart.get('series', [])
    hl = chart.get('highlight')
    gray = _gray_ctx(style)
    pal = _palette(style)
    accent = style['accent']

    def hl_roles(labels, h):
        # Story role keeps the accent, everything else is one gray role.
        story = labels[h] if 0 <= h < len(labels) else labels[0]
        return [f'{story}（故事）', '其他'], [accent, gray]

    if typ == 'funnel':
        h = chart.get('highlight', 0)  # builder defaults the story stage to first
        return hl_roles(cats, h)
    if typ == 'waffle':
        n = len(cats)
        if n == 1:
            return [cats[0], '其余'], [pal[0] if hl is None else accent, gray]
        if hl is not None and 0 <= hl < n:
            return hl_roles(cats, hl)
        return cats, [pal[i % len(pal)] for i in range(n)]
    if typ == 'slope':
        names = [str(s.get('name', '')) for s in sers]
        if hl is not None:
            return hl_roles(names, hl)
        return names, [pal[i % len(pal)] for i in range(len(names))]
    if typ == 'dumbbell':
        # Before = muted, after = accent; a highlight grays out the other rows.
        cols = [style['muted'], accent]
        if hl is not None:
            cols.append(gray)
        return ['前值', '后值'] + (['其他行'] if hl is not None else []), cols
    if typ == 'waterfall':
        vals = [float(v) for v in sers[0]['values']] if sers else []

        def base(i):
            # Totals stand on the zero baseline in ink; a middle step is an
            # increase in accent or a decrease in muted.
            if i in (0, len(vals) - 1):
                return ('期初/期末总量', style['ink'])
            return ('增加', accent) if vals[i] > 0 else ('减少', style['muted'])

        if hl is not None and 0 <= hl < len(vals):
            # Story step keeps its own color, every other bar goes gray.
            keep = base(hl)
            return [keep[0], '其他步'], [keep[1], gray]
        roles = {}
        for i in range(len(vals)):
            n, c = base(i)
            roles[n] = c
        return list(roles), list(roles.values())
    if typ == 'composition':
        if hl is not None and 0 <= hl < len(cats):
            return hl_roles(cats, hl)
        return cats, [pal[i % len(pal)] for i in range(len(cats))]
    if typ == 'donut':
        # highlight is REQUIRED (lint P0 without it); without one the builder
        # paints every segment context gray — a broken chart, not a palette.
        if hl is None:
            return ['全部段（highlight 缺失）'], [gray]
        return hl_roles(cats, hl)
    if typ == 'lollipop':
        cols = [accent] if hl is None else [accent, gray]
        return ['圆点'] if hl is None else ['故事行圆点', '其他行圆点'], cols
    if typ == 'scatter':
        cols = [accent] if hl is None else [accent, gray]
        return ['点'] if hl is None else ['故事点', '其他点'], cols
    if typ == 'combo':
        return ['故事柱/线', '其他柱'], [accent, gray]
    # native bar / hbar / line: one color per series from the palette.
    names = [str(s.get('name', '')) for s in sers]
    if hl is not None:
        return hl_roles(names, hl)
    return names, [pal[i % len(pal)] for i in range(len(names))]


def cvd_audit(style_name, deck_path, page=None, deficiency=None):
    """Simulate color-vision deficiency on every data page's real chart
    colors and report pairs too close to tell apart. page is 1-based; 
    deficiency is protanopia / deuteranopia / tritanopia (aliases protan /
    deutan / tritan), default all three. Exit code is always 0 — audit,
    not a gate."""
    if deck_path is None:
        print("colorblind audit needs --deck <deck.json> (no pixels involved)")
        return
    defs = list(CVD_MATRICES)
    if deficiency:
        defi = CVD_ALIASES.get(deficiency, deficiency)
        if defi not in CVD_MATRICES:
            print(f"unknown deficiency {deficiency!r} — "
                  f"pick protanopia / deuteranopia / tritanopia")
            return
        defs = [defi]
    style_path = ROOT / 'styles' / style_name / 'style.json'
    if not style_path.exists():
        print(f"unknown style {style_name!r} — see styles/ for the 23 names")
        return
    style = json.loads(style_path.read_text())
    deck = json.loads(Path(deck_path).read_text(encoding='utf-8'))
    slides = deck.get('slides', [])
    data_pages = []
    for i, s in enumerate(slides, 1):
        if page is not None and i != page:
            continue
        ch = s.get('chart') or (s.get('data') or {}).get('chart')
        if not ch:
            continue
        if ch.get('data_file'):
            base = Path(deck_path).parent
            cats, sers = _load_chart_csv(base / ch['data_file'])
            ch = dict(ch)
            ch['categories'], ch['series'] = cats, sers
        data_pages.append((i, s.get('title', ''), ch))
    print(f"colorblind audit · {style_name} · {len(data_pages)} data page"
          + ("s" if len(data_pages) != 1 else "")
          + (f" · p{page}" if page else "")
          + f" · ΔE00 < {CVD_THRESHOLD:g} 撞色，{CVD_THRESHOLD:g}–{CVD_WARN:g} 勉强")
    n_fail = n_warn = 0
    for i, title, ch in data_pages:
        typ = ch.get('type', 'bar')
        labels, colors = chart_colors(ch, style)
        cover, note = CVD_LABEL_COVER.get(typ, ('none', ''))
        pairs = []
        for a in range(len(colors)):
            for b in range(a + 1, len(colors)):
                if colors[a] == colors[b]:
                    pairs.append((labels[a], labels[b], colors[a], None, 0.0))
                    continue
                worst = None
                for defi in defs:
                    mat = CVD_MATRICES[defi]
                    d = ciede2000(_rgb_to_lab(_simulate_cvd(hexrgb(colors[a]), mat)),
                                  _rgb_to_lab(_simulate_cvd(hexrgb(colors[b]), mat)))
                    if worst is None or d < worst[1]:
                        worst = (defi, d)
                pairs.append((labels[a], labels[b], colors[a], worst[0], worst[1]))
        bad = [(la, lb, defi, d) for la, lb, _, defi, d in pairs
               if d < CVD_THRESHOLD]
        marg = [(la, lb, defi, d) for la, lb, _, defi, d in pairs
                if CVD_THRESHOLD <= d < CVD_WARN]
        n_fail += len(bad)
        n_warn += len(marg)
        distinct = sorted(set(colors))
        print(f"  p{i} {typ} · {len(distinct)} 色"
              + (f" · {title[:18]}" if title else ""))
        for la, lb, defi, d in bad:
            tag = '同色复用' if d == 0.0 else defi
            print(f"    撞色 {la} ~ {lb} · {tag} ΔE00={d:.1f} —— {note}")
        for la, lb, defi, d in marg:
            print(f"    勉强 {la} ~ {lb} · {defi} ΔE00={d:.1f}（并排可分，小字号/小色块易混）")
        if not bad and not marg:
            print(f"    OK（三档全过）")
    if n_fail or n_warn:
        print(f"  WARN 撞色 {n_fail} 对，勉强 {n_warn} 对——"
              f"直标兜底的页可读，标「须改色」的页加 highlight 或换风格")
    else:
        print("  OK — 多类别图型在三档色盲模拟下全过")


if __name__ == '__main__':
    args = sys.argv[1:]
    deck = None
    if '--deck' in args:
        i = args.index('--deck')
        deck = args[i + 1]
        del args[i:i + 2]
    if '--cvd' in args:
        args.remove('--cvd')
        page = None
        if '--page' in args:
            i = args.index('--page')
            page = int(args[i + 1])
            del args[i:i + 2]
        defi = None
        if '--deficiency' in args:
            i = args.index('--deficiency')
            defi = args[i + 1]
            del args[i:i + 2]
        cvd_audit(args[0], deck, page=page, deficiency=defi)
        sys.exit(0)
    style = args[0]
    paths = []
    for a in args[1:]:
        p = Path(a)
        paths += sorted(p.glob('*.png')) if p.is_dir() else [p]
    audit(style, paths, deck)
