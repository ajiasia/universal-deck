#!/usr/bin/env python3
"""Distill a new style draft from a reference: a .pptx the user likes,
or a reference image (poster / screenshot / photo).

Borrowed from ppt-master's Create Template route and slide-maker's
brand extraction — with our discipline bolted on: a distilled palette is
a DRAFT, never a style. It lands in distilled/<name>/ with an audit
report (contrast gates + role mapping); only a draft that passes the
same gates as the built-in styles may be promoted into styles/ with
--promote. Extraction is evidence-based: colors and fonts are counted
from the reference itself, and every proposed role says where it came
from.

Usage:
  python engine/distill.py ref.pptx  --name my-style
  python engine/distill.py poster.png --name poster-style
  python engine/distill.py --promote my-style
"""
import argparse, json, re, sys, zipfile
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}


def lum(hx):
    def f(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hx[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast(a, b):
    la, lb = lum(a), lum(b)
    lo, hi = min(la, lb), max(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def mix(a, b, t):
    return ''.join(f'{round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t):02X}'
                   for i in (0, 2, 4))


def saturation(hx):
    r, g, b = (int(hx[i:i + 2], 16) / 255 for i in (0, 2, 4))
    mx, mn = max(r, g, b), min(r, g, b)
    return 0 if mx == 0 else (mx - mn) / mx


# ---------------- extraction: pptx ----------------

def extract_pptx(path):
    import xml.etree.ElementTree as ET
    fills, runs, fonts, big_fonts, ea_fonts = Counter(), Counter(), Counter(), Counter(), Counter()
    grounds = Counter()
    bg = None
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        slide_names = sorted(n for n in names if re.match(r'ppt/slides/slide\d+\.xml$', n))
        theme_colors = {}
        for n in names:
            if re.match(r'ppt/theme/theme\d+\.xml$', n):
                root = ET.fromstring(z.read(n))
                for el in root.iter():
                    tag = el.tag.split('}')[-1]
                    clr = el.find('a:srgbClr', NS)
                    if clr is not None and tag in ('dk1', 'lt1', 'dk2', 'lt2', 'accent1',
                                                  'accent2', 'accent3', 'accent4',
                                                  'accent5', 'accent6'):
                        theme_colors[tag] = clr.get('val').upper()
        for n in slide_names + [x for x in names if 'slideMasters' in x or 'slideLayouts' in x]:
            root = ET.fromstring(z.read(n))
            if 'slides/slide' in n and bg is None:
                for el in root.iter():
                    if el.tag.endswith('}bg'):
                        clr = el.find('.//a:solidFill/a:srgbClr', NS)
                        if clr is not None:
                            bg = clr.get('val').upper()
            for sp in root.iter():
                if sp.tag.endswith('}sp'):
                    weight = 3
                    ext = sp.find('.//a:xfrm/a:ext', NS)
                    full = (ext is not None and int(ext.get('cx', '0')) >= 11500000
                            and int(ext.get('cy', '0')) >= 6400000)
                    if full:
                        weight = 12  # full-bleed shape = page ground, not decor
                    for clr in sp.findall('.//a:solidFill/a:srgbClr', NS):
                        fills[clr.get('val').upper()] += weight
                        if full and 'slides/slide' in n:
                            grounds[clr.get('val').upper()] += 1
            for r in root.findall('.//a:r', NS):
                rpr = r.find('a:rPr', NS)
                clr = r.find('.//a:solidFill/a:srgbClr', NS)
                t = r.find('a:t', NS)
                chars = len(t.text) if t is not None and t.text else 1
                if clr is not None:
                    # character-weighted: body copy (the real ink) outweighs
                    # the many short muted labels and footers
                    runs[clr.get('val').upper()] += chars
                if rpr is not None:
                    sz = int(rpr.get('sz', '0'))
                    latin = rpr.find('a:latin', NS)
                    ea = rpr.find('a:ea', NS)
                    if latin is not None:
                        fonts[latin.get('typeface')] += 1
                        if sz >= 2400:
                            big_fonts[latin.get('typeface')] += 1
                    if ea is not None:
                        ea_fonts[ea.get('typeface')] += 1
    return {'fills': fills, 'runs': runs, 'fonts': fonts, 'big_fonts': big_fonts,
            'ea_fonts': ea_fonts, 'bg': bg, 'theme': theme_colors, 'kind': 'pptx',
            'grounds': grounds}


# ---------------- extraction: image ----------------

def extract_image(path):
    from PIL import Image
    im = Image.open(path).convert('RGB')
    im.thumbnail((220, 220))
    q = im.quantize(colors=10, method=Image.MEDIANCUT)
    pal = q.getpalette()
    counts = sorted(q.getcolors(), reverse=True)
    fills = Counter()
    for cnt, idx in counts:
        hx = ''.join(f'{pal[idx * 3 + i]:02X}' for i in range(3))
        fills[hx] += cnt
    return {'fills': fills, 'runs': Counter(), 'fonts': Counter(),
            'big_fonts': Counter(), 'ea_fonts': Counter(), 'bg': None,
            'theme': {}, 'kind': 'image', 'grounds': Counter()}


# ---------------- role mapping + audit ----------------

def solve_muted(ink, bg):
    """The lightest ink→bg mix that still passes contrast 4.8 against bg:
    muted must stay readable small text, so it is solved, not guessed.
    When the ink itself is soft (contrast < ~9), scan downward instead —
    a smaller mix that at least clears the 4.5 gate."""
    best = mix(ink, bg, 0.25)
    if contrast(best, bg) < 4.8:
        for i in (20, 15, 10, 5):
            cand = mix(ink, bg, i / 100)
            if contrast(cand, bg) >= 4.5:
                return cand
        return mix(ink, bg, 0.05)
    for i in range(5, 16):
        cand = mix(ink, bg, i / 20)
        if contrast(cand, bg) >= 4.8:
            best = cand
        else:
            break
    return best


def propose(ex, name):
    pool = ex['fills'] + ex['runs']
    if not pool:
        raise SystemExit('no colors could be extracted from the reference')
    top = [c for c, _ in pool.most_common(8)]
    mean_lum = sum(lum(c) * pool[c] for c in top) / max(sum(pool[c] for c in top), 1)
    dark_ground = mean_lum < 0.22 and not ex['bg']
    bg = ex['bg']
    bg_why = 'reference slide background'
    if not bg and ex.get('grounds'):
        bg = ex['grounds'].most_common(1)[0][0]
        bg_why = 'most common full-bleed page ground in the reference'
    if not bg:
        bg = min(top, key=lum) if dark_ground else max(top, key=lum)
        bg_why = ('darkest dominant color (dark-ground reference)'
                  if dark_ground else 'lightest dominant color')
    # ink: the character-weighted body-text color at body-text strength.
    # Tiered thresholds: a deck's true ink passes AAA-ish contrast; its
    # muted (footers, labels — often MORE characters) only passes AA, so
    # try 7.0 before relaxing, or the muted gets elected ink.
    ink = None
    for tier in (7.0, 5.5, 4.5):
        cands = [c for c, _ in ex['runs'].most_common(10) if contrast(c, bg) >= tier]
        if not cands:
            cands = [c for c, _ in pool.most_common(10) if contrast(c, bg) >= tier]
        if cands:
            ink = cands[0]
            break
    if ink is None:
        ink = 'F5F5F5' if lum(bg) < 0.2 else '1A1A1A'
    # accent: a saturated FILL color (covers, bars, key shapes) — run colors
    # are mostly text and would elect the ink again
    accents = sorted((c for c in ex['fills'] if c not in (bg, ink)
                      and saturation(c) >= 0.25 and contrast(c, bg) >= 2.2),
                     key=lambda c: -ex['fills'][c])
    if not accents:
        accents = sorted((c for c in pool if c not in (bg, ink)
                          and saturation(c) >= 0.3 and contrast(c, bg) >= 2.2),
                         key=lambda c: -pool[c])
    accent = accents[0] if accents else ink
    accent2 = next((c for c in accents[1:] if c != accent), mix(accent, ink, 0.35))
    fonts = ex['fonts']
    title_font = (ex['big_fonts'].most_common(1)[0][0] if ex['big_fonts']
                  else fonts.most_common(1)[0][0] if fonts else 'Arial')
    rest = [f for f, _ in fonts.most_common() if f != title_font]
    body_font = rest[0] if rest else title_font
    display = None
    if ex['big_fonts']:
        big = ex['big_fonts'].most_common(1)[0][0]
        if big not in (title_font, body_font):
            display = big
    dark = lum(bg) < 0.18
    style = {
        'name': name, 'bg': bg, 'ink': ink,
        'muted': solve_muted(ink, bg), 'accent': accent, 'accent2': accent2,
        'surface': mix(bg, ink, 0.07), 'line': mix(bg, ink, 0.18),
        'title_font': title_font, 'body_font': body_font,
        'ea_font': ex['ea_fonts'].most_common(1)[0][0] if ex['ea_fonts'] else 'Microsoft YaHei',
        'cover': 'full', 'cover_bg': accent if not dark else ink,
        'cover_ink': bg, 'section_bg': accent if not dark else ink,
        'section_ink': bg,
    }
    if display:
        style['display_font'] = display
    gates = {
        'ink/bg ≥ 4.5': contrast(ink, bg),
        'muted/bg ≥ 4.5': contrast(style['muted'], bg),
        'accent/bg ≥ 3.0 (large elements)': contrast(accent, bg),
        'cover_ink/cover_bg ≥ 4.5': contrast(style['cover_ink'], style['cover_bg']),
    }
    return style, gates, bg_why


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('ref', nargs='?')
    ap.add_argument('--name')
    ap.add_argument('--promote')
    a = ap.parse_args()
    if a.promote:
        d = ROOT / 'distilled' / a.promote
        style = json.loads((d / 'style.json').read_text(encoding='utf-8'))
        gates = {
            'ink/bg ≥ 4.5': contrast(style['ink'], style['bg']),
            'muted/bg ≥ 4.5': contrast(style['muted'], style['bg']),
            'accent/bg ≥ 3.0 (large elements)': contrast(style['accent'], style['bg']),
        }
        bad = [k for k, v in gates.items() if v < float(k.split('≥ ')[1].split(' ')[0])]
        if bad:
            print(f'PROMOTE REFUSED — gates failing: {bad}. Fix the draft tokens first.')
            return 1
        target = ROOT / 'styles' / a.promote
        if target.exists():
            print(f'PROMOTE REFUSED — styles/{a.promote} already exists.')
            return 1
        target.mkdir(parents=True)
        for f in d.iterdir():
            (target / f.name).write_bytes(f.read_bytes())
        print(f'promoted: distilled/{a.promote} -> styles/{a.promote} '
              f'(now lint it across a real deck before shipping)')
        return 0
    if not a.ref or not a.name:
        ap.error('need a reference file and --name (or --promote <name>)')
    ref = Path(a.ref)
    ex = extract_pptx(ref) if ref.suffix.lower() == '.pptx' else extract_image(ref)
    style, gates, bg_why = propose(ex, a.name)
    d = ROOT / 'distilled' / a.name
    d.mkdir(parents=True, exist_ok=True)
    (d / 'style.json').write_text(json.dumps(style, ensure_ascii=False, indent=1,
                                             sort_keys=True), encoding='utf-8')
    top = (ex['fills'] + ex['runs']).most_common(6)
    lines = [f'# {a.name}（蒸馏草稿，未入库）', '',
             f'来源：{ref.name}（{ex["kind"]}），颜色与字体均按出现频次从参考本身统计。',
             f'底色取自：{bg_why}。',
             *(['字体无法从图片提取，title/body 暂用 Arial 占位，入库前请人工指定。']
               if ex['kind'] == 'image' else []), '',
             '## 提取到的主色（频次）',
             *[f'- #{c} ×{n}' for c, n in top], '',
             '## 门禁审计（草稿标准与内置风格相同）',
             *[f'- {k}: {v:.2f} {"PASS" if v >= float(k.split("≥ ")[1].split(" ")[0]) else "FAIL"}'
               for k, v in gates.items()], '',
             '审计全过后用 `engine/distill.py --promote ' + a.name + '` 入库；',
             '不过先在 style.json 里调 token（muted/surface/line 已按 ink↔bg '
             '混合生成，优先调 ink/accent 本身）。', '',
             '## 构图纪律（入库前人工补写）',
             '- 这个风格适合什么内容、不适合什么内容？',
             '- 封面构图与页面的招牌动作是什么？']
    (d / 'STYLE.md').write_text('\n'.join(lines), encoding='utf-8')
    print(f'draft: distilled/{a.name}/  bg=#{style["bg"]} ink=#{style["ink"]} '
          f'accent=#{style["accent"]} fonts={style["title_font"]}/{style["body_font"]}')
    for k, v in gates.items():
        print(f'  {k}: {v:.2f}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
