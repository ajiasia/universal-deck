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


if __name__ == '__main__':
    args = sys.argv[1:]
    deck = None
    if '--deck' in args:
        i = args.index('--deck')
        deck = args[i + 1]
        del args[i:i + 2]
    style = args[0]
    paths = []
    for a in args[1:]:
        p = Path(a)
        paths += sorted(p.glob('*.png')) if p.is_dir() else [p]
    audit(style, paths, deck)
