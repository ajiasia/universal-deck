#!/usr/bin/env python3
"""Fit the per-style categorical color sequence (v1.28.0, multi-category
palette collision fix) and write it into styles/*/style.json as
"categorical": [5 hex colors, index 0 = the style accent].

Method (documented in METHOD.md 「多类别配色」): the five colors all sit
on the accent's hue angle in CIELAB — no new hue is introduced — and
vary in lightness L and chroma C. A differential-evolution search
maximizes the worst pairwise CIEDE2000 distance across normal vision
plus the three Machado full-dichromacy simulations (protanopia /
deuteranopia / tritanopia), with the accent fixed as rung 0 and every
rung kept >= 12 Delta-E from the page ground so marks stay readable.
Fixed seed, so re-running reproduces the same sequences.

Why fitted per style instead of one closed-form rule: a single rule
(same-hue lightness ladder, even L spacing, alternating gray/chromatic)
was measured on all 23 styles and tops out at min Delta-E 7.6-12.2 with
a real collision on fintech-clean — the accent's lightness and chroma
differ too much between styles for one spacing to fit all. The fitted
sequences reach min Delta-E 13.1-24.9 (no pair under the 10 collision
threshold on any style); the three lowest (doc-clean 13.1, fintech-clean
13.3, emerald-velvet 14.5) are the structural ceiling for a same-hue
5-color set under full dichromacy — clearing 15 there would need a
second hue, which the no-new-hue rule forbids. Those three are
documented as known marginals in METHOD.md.

Usage: python3 engine/gen_categorical.py [--style NAME] [--dry-run]
Writes style.json in place (key order preserved). Dev-time tool only —
the builder never runs this; it reads the stored array.
"""
import json, math, sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / 'engine'))
from palette import (hexrgb, _rgb_to_lab, ciede2000, _simulate_cvd,
                     CVD_MATRICES, lab_to_rgb, hexstr, worst_pair_de)

MIN_BG = 12.0  # every rung must stay this far (Delta-E00) from the page ground

# Per-style seed overrides: the seed-3 / maxiter-60 baseline leaves three
# styles marginal, so those were re-fit with more seeds at maxiter 80 and
# the best sequence kept — deep-surf 19.3 (seed 7), emerald-velvet 15.2
# (seed 3), doc-clean 13.1 (seed 5, the softest of its near-tied optima:
# seed 4 scores 13.2 but leans on a vivid '34DE29' rung, seed 5 stays
# inside muted sages). doc-clean 13.1 is the structural ceiling for a
# same-hue 5-color set under full dichromacy — see METHOD.md.
# violet-night (added v1.35.0) takes seed 6: tied-best score of seeds
# 1-8 (18.6) and its second rung is a gray-violet, so the saturated deep
# violet lands third instead of shouting as category 2 on the dark ground.
# fuchsia-olive (added v1.53.0) takes seed 1: best score of seeds 1-8
# (22.7) on the cream ground.
OVERRIDES = {'deep-surf': (7, 80), 'emerald-velvet': (3, 80),
             'doc-clean': (5, 80), 'violet-night': (6, 60),
             'fuchsia-olive': (1, 60)}


def min_pair_de(pal):
    """Worst pairwise Delta-E00 across normal vision + 3 CVD sims."""
    return worst_pair_de(pal)[0]


def fit(style, seed=3, maxiter=60):
    """DE-fit the 4 free rungs (L, C at the accent hue). Returns the
    5-color sequence with the accent first and the rest ordered dark to
    light (the old palette's dark-second convention)."""
    from scipy.optimize import differential_evolution
    L0, a0, b0 = _rgb_to_lab(hexrgb(style['accent']))
    h = math.atan2(b0, a0)
    Lbg = _rgb_to_lab(hexrgb(style['bg']))[0]
    lo, hi = 10.0, 93.0
    if Lbg > 80:
        hi = Lbg - 15
    elif Lbg < 30:
        lo = Lbg + 15
    bg_lab = _rgb_to_lab(hexrgb(style['bg']))

    def build(x):
        cols = [style['accent']]
        for i in range(4):
            L, C = x[2 * i], x[2 * i + 1]
            cols.append(hexstr(lab_to_rgb(L, C * math.cos(h), C * math.sin(h))))
        return cols

    def neg(x):
        cols = build(x)
        d = min_pair_de(cols)
        min_bg = min(ciede2000(_rgb_to_lab(hexrgb(c)), bg_lab) for c in cols)
        if min_bg < MIN_BG:
            d -= (MIN_BG - min_bg)  # penalty: keep marks readable on the ground
        return -d

    bounds = [(lo, hi), (0, 110)] * 4
    r = differential_evolution(neg, bounds, seed=seed, maxiter=maxiter, popsize=12,
                               tol=1e-4, polish=True)
    cols = build(r.x)
    rest = sorted(cols[1:], key=lambda c: _rgb_to_lab(hexrgb(c))[0])
    return [cols[0]] + rest, -r.fun


def main():
    names = sys.argv[sys.argv.index('--style') + 1:] if '--style' in sys.argv else None
    dry = '--dry-run' in sys.argv
    styles = sorted(p.name for p in (ROOT / 'styles').iterdir() if p.is_dir())
    if names:
        styles = [n for n in styles if n in names]
    for name in styles:
        path = ROOT / 'styles' / name / 'style.json'
        style = json.loads(path.read_text())
        seed, maxiter = OVERRIDES.get(name, (3, 60))
        pal, score = fit(style, seed=seed, maxiter=maxiter)
        print(f'{name:16s} min-dE={score:5.1f} {pal}', flush=True)
        if not dry:
            style['categorical'] = pal
            path.write_text(json.dumps(style, indent=2) + '\n')


if __name__ == '__main__':
    main()
