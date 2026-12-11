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
       python3 engine/audit_color.py <style_name> --vision --deck <deck.json>
           [--page N]        # normal-vision audit: the same pairwise
                             # CIEDE2000 check without any simulation, for the
                             # categorical palette itself (v1.28.0).
       python3 engine/audit_color.py <style_name> --gray --deck <deck.json>
           [--page N]        # grayscale / print audit: chart colors must
                             # stay apart by lightness (ΔL*) alone when the
                             # deck is printed as a handout, plus dark-ground,
                             # hairline and speaker-notes coverage notes
                             # (v1.37.0, METHOD 「讲义/打印形态」).
       python3 engine/audit_color.py <style_name> --projection --deck <deck.json>
           [--page N] [--flare 0.10]
                             # projection audit: ambient veiling light lifts
                             # the black level and compresses contrast (bright
                             # meeting room washout) — names the weak text,
                             # hairlines and chart marks that die on screen
                             # (v1.52.0, METHOD 「投影安全」).
Exit code is always 0 — this is an audit report, not a gate.
"""
import json, sys
from pathlib import Path

from PIL import Image

from palette import (CVD_MATRICES, CVD_THRESHOLD, CVD_WARN,  # noqa: E402
                     SEMANTIC_TYPES, categorical_palette, ciede2000, hexrgb,
                     resolve_semantic, semantic_colors,
                     worst_pair_de, _rgb_to_lab, _simulate_cvd,
                     _srgb_to_lin)

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
from data_pipeline import resolve_deck  # noqa: E402  (workbook bindings, v1.30.0)
from brand import apply_brand, load_brand  # noqa: E402  (client VI, v1.31.0)
from i18n import deck_languages, resolve_lang  # noqa: E402  (bilingual, v1.49.0)
GROUPS = [('bg', '60 ground'), ('surface', '30 structure'),
          ('surface2', '30 structure'),
          ('ink', '30 structure'), ('muted', '30 structure'),
          ('line', '30 structure'), ('accent', '10 accent'),
          ('accent2', '10 accent')]


def _effective_style(style_name, deck_path=None):
    style = json.loads((ROOT / 'styles' / style_name / 'style.json').read_text())
    if deck_path:  # brand.json sits beside deck.json (v1.31.0)
        try:
            style = apply_brand(style, load_brand(Path(deck_path).parent))
        except Exception:
            pass  # lint is the gate for a malformed brand file
    return style


def audit(style_name, pngs, deck_path=None):
    style = _effective_style(style_name, deck_path)
    tokens = [(g, hexrgb(style[k])) for k, g in GROUPS if k in style]
    if deck_path:
        # semantic up/down marks (v1.50.0) spend the accent budget —
        # classify the pair as accent so a red/green page cannot hide
        # its color mass in image/other
        try:
            _deck = json.loads(Path(deck_path).read_text(encoding='utf-8'))
            _convs = {resolve_semantic(s_.get('chart') or {}, _deck)
                      for s_ in _deck.get('slides', [])}
            for _conv in _convs - {None}:
                for _hex in semantic_colors(style, _conv):
                    tokens.append(('10 accent', hexrgb(_hex)))
        except Exception:
            pass  # lint is the gate for a malformed deck
    if deck_path:
        layouts = [s.get('layout', 'bullets')
                   for s in json.loads(Path(deck_path).read_text(encoding='utf-8'))['slides']]
        skip = {'cover', 'section', 'closing', 'image-full'}
        kept = [p for p, lay in zip(pngs, layouts) if lay not in skip]
        print(f"(excluding {len(pngs) - len(kept)} full-bleed/photo pages: "
              f"cover/section/closing/image-full)")
        pngs = kept
    if not pngs:
        print(f"color audit · {style_name} · 0 slides")
        print("  no slide PNGs to audit — the input held no .png files"
              + (" left after excluding cover/section/closing/image-full"
                 if deck_path else "")
              + "; render the deck first (LibreOffice PDF + pdftoppm), "
                "then point this at the PNG directory")
        return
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
    if not total:
        print("  slide PNGs held no pixels — re-render them, then re-run")
        return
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
# The simulation math itself lives in engine/palette.py (shared with the
# builder); --vision runs the same pair scoring with no simulation.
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
    'small-multiples': ('full', '每面板直标名+末值，身份靠位置与面板名——直标兜底'),
    'sankey': ('full', '每节点直标名+总量、够厚的流直标值，流向靠带的位置——直标兜底'),
    'bar': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
    'hbar': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
    'line': ('none', '系列身份只靠图例色块——加 highlight 或减系列数'),
}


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
    # The builder's multi-category palette, in deck order, cycling —
    # the same list build_pptx.py paints with (engine/palette.py).
    return categorical_palette(style)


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


def chart_colors(chart, style, deck=None):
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
    conv = resolve_semantic(chart, deck)
    if conv and typ in SEMANTIC_TYPES:
        # semantic mode (v1.50.0): roles are directions, never grayed
        # by highlight; only directions actually present are roles.
        up, down = semantic_colors(style, conv)
        roles = {}

        def role(name, hexv):
            roles.setdefault(name, hexv)
        try:
            if typ == 'waterfall':
                vals = [float(v) for v in sers[0]['values']]
                role('期初/期末总量', style['ink'])
                for v in vals[1:-1]:
                    role('增加', up) if v > 0 else role('减少', down)
            elif typ == 'dumbbell':
                role('前值', gray)
                for s_ in sers:
                    a, b = (float(s_['values'][0]), float(s_['values'][1]))
                    if b > a:
                        role('涨', up)
                    elif b < a:
                        role('跌', down)
            elif typ == 'slope':
                for s_ in sers:
                    v = [float(x) for x in s_['values']]
                    if v[-1] > v[0]:
                        role('涨', up)
                    elif v[-1] < v[0]:
                        role('跌', down)
                    else:
                        role('持平', gray)
            else:  # lollipop / bar / hbar / column: sign of each value
                for v in sers[0]['values']:
                    v = float(v)
                    if v > 0:
                        role('正值', up)
                    elif v < 0:
                        role('负值', down)
                    else:
                        role('零', gray)
        except (IndexError, KeyError, TypeError, ValueError):
            pass  # malformed data is lint's P0; audit what resolved
        if roles:
            return list(roles), list(roles.values())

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
    if typ == 'sankey':
        # Bands are tinted by their SOURCE node's categorical slot
        # (mix toward the page bg — large areas, see build_pptx
        # _sankey); flows out of one node share a color on purpose,
        # so the roles are the source nodes, not the flows. With a
        # highlight the story flow is full accent, the rest gray.
        nodes = chart.get('nodes', [])
        flows = chart.get('flows', [])
        names = [str(n.get('name', '')) if isinstance(n, dict) else ''
                 for n in nodes]
        if hl is not None and 0 <= hl < len(flows):
            f = flows[hl]
            story = (f"{names[f['from']]}→{names[f['to']]}"
                     if 0 <= f.get('from', -1) < len(names)
                     and 0 <= f.get('to', -1) < len(names) else '故事流')
            return [f'{story}（故事）', '其他'], [accent, gray]
        cols = {}
        for i, n in enumerate(nodes):
            if isinstance(n, dict):
                cols.setdefault(n.get('column'), []).append(i)
        slot = {i: k for col in cols.values() for k, i in enumerate(col)}
        srcs = []
        for f in flows:
            if isinstance(f, dict) and f.get('from') in slot \
                    and f['from'] not in srcs:
                srcs.append(f['from'])
        return ([names[i] for i in srcs],
                [_mix(style['bg'], pal[slot[i] % len(pal)], 0.55)
                 for i in srcs])
    if typ == 'small-multiples':
        # Panels are ink without a highlight (identity is position +
        # panel name, never a categorical color); with one, the story
        # panel is accent against the grayed rest — one pair to check.
        if hl is not None and 0 <= hl < len(sers):
            return hl_roles([str(s.get('name', '')) for s in sers], hl)
        return ['面板'], [style['ink']]
    # native bar / hbar / line: one color per series from the palette.
    names = [str(s.get('name', '')) for s in sers]
    if hl is not None:
        return hl_roles(names, hl)
    return names, [pal[i % len(pal)] for i in range(len(names))]


def _data_pages(deck_path, page=None):
    """(slides, [(page_no, title, chart), ...]) with workbook bindings and
    data_file CSVs resolved — shared by the cvd/vision/gray audits."""
    deck = json.loads(Path(deck_path).read_text(encoding='utf-8'))
    _langs, _errs = deck_languages(deck)
    if _langs:  # bilingual: audit the default edition's labels
        deck = resolve_lang(deck, _langs[0])
    for e in resolve_deck(deck, Path(deck_path).parent):
        print(f'⚠ data pipeline: {e}')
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
    return slides, data_pages, deck


def cvd_audit(style_name, deck_path, page=None, deficiency=None, vision=False):
    """Simulate color-vision deficiency on every data page's real chart
    colors and report pairs too close to tell apart. page is 1-based;
    deficiency is protanopia / deuteranopia / tritanopia (aliases protan /
    deutan / tritan), default all three. With vision=True the same pairwise
    CIEDE2000 scoring runs with no simulation (normal vision — the
    categorical palette check, v1.28.0). Exit code is always 0 — audit,
    not a gate."""
    if deck_path is None:
        print("colorblind audit needs --deck <deck.json> (no pixels involved)")
        return {'error': 'needs --deck'}
    defs = ['normal'] if vision else list(CVD_MATRICES)
    if deficiency:
        defi = CVD_ALIASES.get(deficiency, deficiency)
        if defi not in CVD_MATRICES:
            print(f"unknown deficiency {deficiency!r} — "
                  f"pick protanopia / deuteranopia / tritanopia")
            return {'error': f'unknown deficiency {deficiency!r}'}
        defs = [defi]
    style_path = ROOT / 'styles' / style_name / 'style.json'
    if not style_path.exists():
        print(f"unknown style {style_name!r} — see styles/ for the 24 names")
        return {'error': f'unknown style {style_name!r}'}
    style = _effective_style(style_name, deck_path)
    slides, data_pages, deck = _data_pages(deck_path, page)
    print((f"normal-vision audit · {style_name}" if vision else
            f"colorblind audit · {style_name}")
          + f" · {len(data_pages)} data page"
          + ("s" if len(data_pages) != 1 else "")
          + (f" · p{page}" if page else "")
          + f" · ΔE00 < {CVD_THRESHOLD:g} 撞色，{CVD_THRESHOLD:g}–{CVD_WARN:g} 勉强")
    n_fail = n_warn = 0
    findings = []  # structured twin of the printed lines (scorecard, v1.48.0)
    for i, title, ch in data_pages:
        typ = ch.get('type', 'bar')
        labels, colors = chart_colors(ch, style, deck)
        cover, note = CVD_LABEL_COVER.get(typ, ('none', ''))
        if resolve_semantic(ch, deck) and typ in SEMANTIC_TYPES:
            cover, note = ('full', '语义色对靠明度差（ΔL*≈16）+ 带符号'
                           '直标兜底，红绿撞色也读得出方向')
        pairs = []
        for a in range(len(colors)):
            for b in range(a + 1, len(colors)):
                if colors[a] == colors[b]:
                    pairs.append((labels[a], labels[b], colors[a], None, 0.0))
                    continue
                worst = None
                for defi in defs:
                    if defi == 'normal':
                        d = ciede2000(_rgb_to_lab(hexrgb(colors[a])),
                                      _rgb_to_lab(hexrgb(colors[b])))
                    else:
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
        findings += [{'page': i, 'type': typ, 'cover': cover, 'kind': 'fail',
                      'a': la, 'b': lb, 'deficiency': defi, 'de': round(d, 1)}
                     for la, lb, defi, d in bad]
        findings += [{'page': i, 'type': typ, 'cover': cover, 'kind': 'warn',
                      'a': la, 'b': lb, 'deficiency': defi, 'de': round(d, 1)}
                     for la, lb, defi, d in marg]
        distinct = sorted(set(colors))
        print(f"  p{i} {typ} · {len(distinct)} 色"
              + (f" · {title[:18]}" if title else ""))
        for la, lb, defi, d in bad:
            tag = '同色复用' if d == 0.0 else defi
            print(f"    撞色 {la} ~ {lb} · {tag} ΔE00={d:.1f} —— {note}")
        for la, lb, defi, d in marg:
            print(f"    勉强 {la} ~ {lb} · {defi} ΔE00={d:.1f}（并排可分，小字号/小色块易混）")
        if not bad and not marg:
            print(f"    OK（{'普通视觉' if vision else '三档'}全过）")
    if n_fail or n_warn:
        print(f"  WARN 撞色 {n_fail} 对，勉强 {n_warn} 对——"
              f"直标兜底的页可读，标「须改色」的页加 highlight 或换风格")
    else:
        print("  OK — 多类别图型在"
              + ("普通视觉下全过" if vision else "三档色盲模拟下全过"))
    return {'pages': len(data_pages), 'fail': n_fail, 'warn': n_warn,
            'fail_hard': sum(1 for f in findings
                             if f['kind'] == 'fail' and f['cover'] != 'full'),
            'findings': findings}


# --- grayscale / print audit (v1.37.0) ------------------------------------
#
# A handout printed on an office laser printer keeps only lightness: hue
# identity is gone, so chart roles that differ in color but sit at the same
# L* print as the same gray. Same reconstruction as the cvd audit (the
# builder's real chart colors), scored by |ΔL*| instead of ΔE00.
# Thresholds: ΔL* < 6 撞值 (prints as one gray), 6–12 勉强 (separable side
# by side, dot gain on cheap paper eats the rest). Calibration on the
# example deck × all 24 styles: the highlight pair (accent vs context gray)
# bottoms out at ΔL* 16.5, so story-vs-rest survives grayscale everywhere;
# the categorical five-rung sequence was fitted for ΔE00, not L*, and some
# adjacent rungs land within ΔL* 0.1–6 of each other (grid-tech rungs 2/3
# differ by 0.1) — those are the real collisions this audit exists to name.
# Style-level print notes ride along: a dark ground prints as a near-solid
# page, hairlines within ΔL* 10 of the ground may drop out, surface panels
# within ΔL* 5 vanish as structure (content unaffected), heat tables keep
# their order by construction, and pages without speaker notes print as a
# bare slide in notes-page handouts. Audit, not a gate — exit code 0.
GRAY_THRESHOLD = 6
GRAY_WARN = 12


def _lightness(hexstr):
    return _rgb_to_lab(hexrgb(hexstr))[0]


def gray_audit(style_name, deck_path, page=None):
    """Grayscale/print audit: chart roles must stay apart by lightness
    alone, plus style-level print notes and speaker-notes coverage.
    page is 1-based. Exit code is always 0 — audit, not a gate."""
    if deck_path is None:
        print("grayscale audit needs --deck <deck.json> (no pixels involved)")
        return {'error': 'needs --deck'}
    style_path = ROOT / 'styles' / style_name / 'style.json'
    if not style_path.exists():
        print(f"unknown style {style_name!r} — see styles/ for the 24 names")
        return {'error': f'unknown style {style_name!r}'}
    style = _effective_style(style_name, deck_path)
    slides, data_pages, deck = _data_pages(deck_path, page)
    print(f"grayscale audit · {style_name} · {len(data_pages)} data page"
          + ("s" if len(data_pages) != 1 else "")
          + (f" · p{page}" if page else "")
          + f" · ΔL* < {GRAY_THRESHOLD:g} 撞值，"
            f"{GRAY_THRESHOLD:g}–{GRAY_WARN:g} 勉强")
    style_notes = []
    bg_l = _lightness(style['bg'])
    if bg_l < 35:
        style_notes.append(f"深底风格（bg L*={bg_l:.0f}）：整页打印近乎满版墨，"
                           f"讲义建议换浅色风格重建或只打备注页")
        print(f"  WARN 深底风格（bg L*={bg_l:.0f}）：整页打印近乎满版墨，"
              f"讲义建议换浅色风格重建（内容零改动）或只打备注页")
    if 'line' in style:
        d = abs(_lightness(style['line']) - bg_l)
        if d < 10:
            style_notes.append(f"发丝线与页底 ΔL*={d:.1f}：灰度打印可能断线")
            print(f"  提示 发丝线与页底 ΔL*={d:.1f}：灰度打印可能断线，"
                  f"靠线分隔的版式（matrix/before-after/logo-wall）先打一页样张")
    if 'surface' in style:
        d = abs(_lightness(style['surface']) - bg_l)
        if d < 5:
            style_notes.append(f"面板底与页底 ΔL*={d:.1f}：灰度下色块结构消失")
            print(f"  提示 面板底与页底 ΔL*={d:.1f}：灰度下色块结构消失，"
                  f"内容不受影响，靠色块分区的页打印前先看样张")
    n_fail = n_warn = 0
    findings = []  # structured twin of the printed lines (scorecard, v1.48.0)
    for i, title, ch in data_pages:
        typ = ch.get('type', 'bar')
        labels, colors = chart_colors(ch, style, deck)
        cover, note = CVD_LABEL_COVER.get(typ, ('none', ''))
        if resolve_semantic(ch, deck) and typ in SEMANTIC_TYPES:
            cover, note = ('full', '语义色对靠明度差（ΔL*≈16）+ 带符号'
                           '直标兜底，红绿撞色也读得出方向')
        pairs = []
        for a in range(len(colors)):
            for b in range(a + 1, len(colors)):
                pairs.append((labels[a], labels[b],
                              abs(_lightness(colors[a])
                                  - _lightness(colors[b]))))
        bad = [p for p in pairs if p[2] < GRAY_THRESHOLD]
        marg = [p for p in pairs if GRAY_THRESHOLD <= p[2] < GRAY_WARN]
        n_fail += len(bad)
        n_warn += len(marg)
        findings += [{'page': i, 'type': typ, 'cover': cover, 'kind': 'fail',
                      'a': a, 'b': b, 'dl': round(d, 1)} for a, b, d in bad]
        findings += [{'page': i, 'type': typ, 'cover': cover, 'kind': 'warn',
                      'a': a, 'b': b, 'dl': round(d, 1)} for a, b, d in marg]
        print(f"  p{i} {typ} · {len(sorted(set(colors)))} 色"
              + (f" · {title[:18]}" if title else ""))
        for la, lb, d in bad:
            print(f"    撞值 {la} ~ {lb} · ΔL*={d:.1f} —— {note}")
        for la, lb, d in marg:
            print(f"    勉强 {la} ~ {lb} · ΔL*={d:.1f}（并排可分，"
                  f"便宜纸网点扩张后易混）")
        if not bad and not marg:
            print("    OK（灰度下靠深浅可分）")
    heat_pages = [i for i, s in enumerate(slides, 1)
                  if (page is None or i == page)
                  and s.get('layout') == 'table'
                  and (s.get('heat') or (s.get('table') or {}).get('heat'))]
    for i in heat_pages:
        print(f"  p{i} heat 表 · 同色相单调刻度，灰度下深浅序不变，数字墨字——OK")
    missing = []
    if page is None and slides:
        missing = [i for i, s in enumerate(slides, 1) if not s.get('note')]
        print(f"  讲稿备注覆盖 {len(slides) - len(missing)}/{len(slides)} 页"
              + (f"，缺备注：{missing}（备注页讲义上是光秃秃一页）"
                 if missing else "，备注页讲义可直接打"))
    if n_fail or n_warn:
        print(f"  WARN 撞值 {n_fail} 对，勉强 {n_warn} 对——"
              f"直标兜底的页可读，标「须改色」的页加 highlight、减类别或换风格；"
              f"highlight 页的故事色与退灰 ΔL* 全风格 ≥16.5，灰度下天然可分")
    else:
        print("  OK — 图表色在灰度下靠深浅全过")
    return {'pages': len(data_pages), 'fail': n_fail, 'warn': n_warn,
            'fail_hard': sum(1 for f in findings
                             if f['kind'] == 'fail' and f['cover'] != 'full'),
            'findings': findings, 'style_notes': style_notes,
            'notes_missing': missing, 'notes_total': len(slides)}


# --- projection audit (v1.52.0) -------------------------------------------
#
# A bright meeting room does not dim the projector — ambient light adds a
# veiling luminance ("flare") on top of every pixel, lifting the black
# level and compressing every contrast ratio toward 1. Model: in linear
# RGB each channel gains `flare` (projector white = 1.0); the default
# flare=0.10 caps the best possible contrast at ~7.7:1, a typical bright
# room. --flare 0.03 ≈ dimmed room, 0.20 ≈ lights full on / sunlit wall.
# The audit scores, under that washout: (1) the style's text/hairline/
# panel token pairs (effective contrast, WCAG-shaped), (2) each data
# page's chart role colors against the page ground (marks that vanish
# into the ground), and (3) washed pairwise ΔE00 between chart roles
# (identity compression, same 10/15 lines as the cvd audit).
# Calibration (all 24 styles, flare 0.10): ink/bg stays 5.29–7.39 —
# body text survives everywhere; muted/bg falls to 2.60–5.17 (below the
# 3.0 death line in stage-black / violet-night / dev-dark, below 4.5 in
# 20 of 24) — small muted text is the first casualty; accent/bg 2.67–
# 5.15; hairline line/bg 1.12–1.54 (below 1.25 in 6 styles — separators
# break); context gray sits 1.16–1.36 over the ground, so on highlight
# pages the story mark survives and the context nearly vanishes (the
# ink direct labels carry the page — by design, but know it).
# Thresholds: text dies <3.0, strains <4.5; accent (large/bold labels)
# dies <2.5, strains <3.0; hairlines break <1.25, fade <1.50; panels
# only warn <1.10 (structure vanishes, content unaffected); chart marks
# vanish <1.30, fade <1.60. Audit, not a gate — exit code 0. The fix is
# usually the room (dim lights, close blinds), not the deck; the report
# says which pages/roles actually need the deck changed.
PROJ_FLARE = 0.10
PROJ_TEXT_FAIL, PROJ_TEXT_WARN = 3.0, 4.5
PROJ_ACCENT_FAIL, PROJ_ACCENT_WARN = 2.5, 3.0
PROJ_LINE_FAIL, PROJ_LINE_WARN = 1.25, 1.50
PROJ_PANEL_WARN = 1.10
PROJ_MARK_FAIL, PROJ_MARK_WARN = 1.30, 1.60


def _proj_contrast(hex_a, hex_b, flare=PROJ_FLARE):
    """WCAG-shaped contrast after ambient veiling light adds `flare`
    (relative luminance units, projector white = 1) to both colors."""
    ya, yb = _lum(hex_a) + flare, _lum(hex_b) + flare
    hi, lo = max(ya, yb), min(ya, yb)
    return (hi + 0.05) / (lo + 0.05)


def _washed_lab(hexstr, flare=PROJ_FLARE):
    """Lab of a color after veiling light: flare added per linear
    channel (desaturates toward ambient white, lifts blacks). No
    clamping — values past 1.0 are the washed-out white itself."""
    r, g, b = (_srgb_to_lin(c) + flare for c in hexrgb(hexstr))
    x = r * 0.4124 + g * 0.3576 + b * 0.1805
    y = r * 0.2126 + g * 0.7152 + b * 0.0722
    z = r * 0.0193 + g * 0.1192 + b * 0.9505
    x, y, z = x / 0.95047, y / 1.0, z / 1.08883
    f = lambda t: t ** (1 / 3) if t > 0.008856 else 7.787 * t + 16 / 116
    fx, fy, fz = f(x), f(y), f(z)
    return (116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz))


def projection_audit(style_name, deck_path, page=None, flare=PROJ_FLARE):
    """Bright-room projection audit: token text/hairline pairs, chart
    marks vs ground, and washed pairwise ΔE00 under ambient veiling
    light. page is 1-based. Exit code is always 0 — audit, not a gate."""
    if deck_path is None:
        print("projection audit needs --deck <deck.json> (no pixels involved)")
        return {'error': 'needs --deck'}
    if not (0 <= flare <= 0.5):
        print(f"flare {flare:g} out of range — 0 (dark room) to 0.5 "
              f"(sunlit wall); 0.10 is a bright meeting room")
        return {'error': f'flare {flare:g} out of range'}
    style_path = ROOT / 'styles' / style_name / 'style.json'
    if not style_path.exists():
        print(f"unknown style {style_name!r} — see styles/ for the 24 names")
        return {'error': f'unknown style {style_name!r}'}
    style = _effective_style(style_name, deck_path)
    slides, data_pages, deck = _data_pages(deck_path, page)
    cap = _proj_contrast('FFFFFF', '000000', flare)
    print(f"projection audit · {style_name} · flare {flare:g}"
          + (f" · p{page}" if page else "")
          + f" · 环境光把对比压到最高 {cap:.1f}:1"
          + f"（文字 <{PROJ_TEXT_FAIL:g} 会死、<{PROJ_TEXT_WARN:g} 吃力；"
            f"发丝线 <{PROJ_LINE_FAIL:g} 断线）")
    findings = []  # structured twin of the printed lines (scorecard)

    def judge(scope, label, cr, fail, warn, advice, page_no=None):
        if cr < fail:
            kind, word = 'fail', '会死'
        elif cr < warn:
            kind, word = 'warn', '吃力'
        else:
            return
        findings.append({'scope': scope, 'page': page_no, 'label': label,
                         'kind': kind, 'contrast': round(cr, 2)})
        where = f"p{page_no} " if page_no else ''
        print(f"    {word} {where}{label} · 投影对比 {cr:.2f}:1 —— {advice}")

    # (1) style token pairs — the text and lines every page relies on
    print("  风格 token（全册每页都吃这一档）")
    token_checks = [
        ('正文 ink/bg', 'ink', 'bg', PROJ_TEXT_FAIL, PROJ_TEXT_WARN,
         '正文在亮会议室读不出——先关灯拉窗帘，仍不行换风格'),
        ('小字 muted/bg', 'muted', 'bg', PROJ_TEXT_FAIL, PROJ_TEXT_WARN,
         'muted 小字（图注/轴签/页脚）先死——关键数字别只放在 muted 里'),
        ('强调 accent/bg', 'accent', 'bg', PROJ_ACCENT_FAIL, PROJ_ACCENT_WARN,
         'accent 大字/粗标签勉强，细线与小字别单独靠 accent 认'),
        ('发丝线 line/bg', 'line', 'bg', PROJ_LINE_FAIL, PROJ_LINE_WARN,
         '靠发丝线分隔的版式（matrix/before-after/logo-wall/gantt 轴）'
         '投影下分隔会断，内容靠留白与标题仍成立'),
    ]
    if 'surface' in style:
        token_checks += [
            ('面板正文 ink/surface', 'ink', 'surface',
             PROJ_TEXT_FAIL, PROJ_TEXT_WARN, '面板上的正文读不出'),
            ('面板小字 muted/surface', 'muted', 'surface',
             PROJ_TEXT_FAIL, PROJ_TEXT_WARN, '面板上的 muted 小字先死'),
            ('面板底 surface/bg', 'surface', 'bg', 0, PROJ_PANEL_WARN,
             '色块结构在投影下消失，内容不受影响，靠色块分区的页先有数'),
        ]
    if 'surface2' in style:
        token_checks.append(
            ('二档面板 ink/surface2', 'ink', 'surface2',
             PROJ_TEXT_FAIL, PROJ_TEXT_WARN, '附录/嵌套面板正文读不出'))
    before = len(findings)
    for label, fg, bg, fail, warn, advice in token_checks:
        if fg in style and bg in style:
            judge('token', label, _proj_contrast(style[fg], style[bg], flare),
                  fail, warn, advice)
    if len(findings) == before:
        print("    OK（文字与发丝线投影下全过）")

    # (2)+(3) data pages: marks vs ground, washed role separation
    for i, title, ch in data_pages:
        typ = ch.get('type', 'bar')
        labels, colors = chart_colors(ch, style, deck)
        cover, note = CVD_LABEL_COVER.get(typ, ('none', ''))
        if resolve_semantic(ch, deck) and typ in SEMANTIC_TYPES:
            cover, note = ('full', '语义色对靠明度差 + 带符号直标兜底')
        print(f"  p{i} {typ} · {len(sorted(set(colors)))} 色"
              + (f" · {title[:18]}" if title else ""))
        before = len(findings)
        for lab, col in zip(labels, colors):
            cr = _proj_contrast(col, style['bg'], flare)
            # context gray is MEANT to recede; under washout it sinks
            # into the ground while the story mark + ink direct labels
            # carry the page — report it, but cap at warn so eleven
            # highlight pages do not read as eleven failures.
            if cr < PROJ_MARK_FAIL and ('其他' in lab or lab == '其余'):
                findings.append({'scope': 'mark', 'page': i, 'type': typ,
                                 'label': lab, 'kind': 'warn',
                                 'contrast': round(cr, 2)})
                print(f"    退灰沉底 p{i} {lab} · 对页底 {cr:.2f}:1 —— "
                      f"上下文标记投影下沉进底色，故事标记与直标仍在")
            elif cr < PROJ_MARK_FAIL:
                findings.append({'scope': 'mark', 'page': i, 'type': typ,
                                 'label': lab, 'kind': 'fail',
                                 'contrast': round(cr, 2)})
                print(f"    会消失 p{i} {lab} · 对页底 {cr:.2f}:1 —— "
                      f"投影下沉进底色，直标文字仍在、色块认不出")
            elif cr < PROJ_MARK_WARN:
                findings.append({'scope': 'mark', 'page': i, 'type': typ,
                                 'label': lab, 'kind': 'warn',
                                 'contrast': round(cr, 2)})
                print(f"    发淡 p{i} {lab} · 对页底 {cr:.2f}:1")
        for a in range(len(colors)):
            for b in range(a + 1, len(colors)):
                if colors[a] == colors[b]:
                    continue  # same-color reuse is the vision audit's line
                d = ciede2000(_washed_lab(colors[a], flare),
                              _washed_lab(colors[b], flare))
                if d < CVD_THRESHOLD:
                    findings.append({'scope': 'pair', 'page': i, 'type': typ,
                                     'a': labels[a], 'b': labels[b],
                                     'kind': 'fail', 'de': round(d, 1),
                                     'cover': cover})
                    print(f"    洗成一色 {labels[a]} ~ {labels[b]} · "
                          f"洗后 ΔE00={d:.1f} —— {note}")
                elif d < CVD_WARN:
                    findings.append({'scope': 'pair', 'page': i, 'type': typ,
                                     'a': labels[a], 'b': labels[b],
                                     'kind': 'warn', 'de': round(d, 1),
                                     'cover': cover})
                    print(f"    洗后勉强 {labels[a]} ~ {labels[b]} · "
                          f"ΔE00={d:.1f}（并排可分，远看易混）")
        if len(findings) == before:
            print("    OK（标记与色距投影下全过）")
    n_fail = sum(1 for f in findings if f['kind'] == 'fail')
    n_warn = sum(1 for f in findings if f['kind'] == 'warn')
    if n_fail or n_warn:
        print(f"  WARN 会死/会消失 {n_fail} 项，吃力/发淡 {n_warn} 项——"
              f"先治房间（关灯、拉窗帘、投影亮度），再治 deck"
              f"（关键小字升 ink、图表加 highlight、换对比更硬的风格）；"
              f"审计非门禁，暗室放映可跳过")
    else:
        print("  OK — 亮会议室投影下文字、发丝线与图表标记全过")
    return {'pages': len(data_pages), 'flare': flare,
            'fail': n_fail, 'warn': n_warn, 'findings': findings}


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
    if '--vision' in args:
        args.remove('--vision')
        page = None
        if '--page' in args:
            i = args.index('--page')
            page = int(args[i + 1])
            del args[i:i + 2]
        cvd_audit(args[0], deck, page=page, vision=True)
        sys.exit(0)
    if '--gray' in args:
        args.remove('--gray')
        page = None
        if '--page' in args:
            i = args.index('--page')
            page = int(args[i + 1])
            del args[i:i + 2]
        gray_audit(args[0], deck, page=page)
        sys.exit(0)
    if '--projection' in args:
        args.remove('--projection')
        page = None
        if '--page' in args:
            i = args.index('--page')
            page = int(args[i + 1])
            del args[i:i + 2]
        flare = PROJ_FLARE
        if '--flare' in args:
            i = args.index('--flare')
            flare = float(args[i + 1])
            del args[i:i + 2]
        projection_audit(args[0], deck, page=page, flare=flare)
        sys.exit(0)
    style = args[0]
    paths = []
    for a in args[1:]:
        p = Path(a)
        paths += sorted(p.glob('*.png')) if p.is_dir() else [p]
    audit(style, paths, deck)
