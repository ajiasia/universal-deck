#!/usr/bin/env python3
"""universal-deck categorical palette: the five colors that tell chart
categories / series apart (waffle, composition, slope, native bar/hbar/
line). Single home for the palette rule — engine/build_pptx.py paints
with it and engine/audit_color.py verifies it, so the two can never
drift apart.

Rule (v1.28.0, multi-category collision fix): the sequence lives on the
style accent's hue angle in CIELAB — no new hue is introduced — and
varies in lightness and chroma. Each style carries its fitted sequence
in style.json as "categorical" (index 0 is the style accent, the rest
run dark to light); the sequences were fitted offline by
engine/gen_categorical.py (differential evolution maximizing the worst
pairwise CIEDE2000 distance across normal vision + the three Machado
full-dichromacy simulations). The old rule — [accent, ink, muted,
accent2] — is retired: 14 styles had accent2 == ink, so categories 2
and 4 painted the identical color (Delta-E00 = 0.0), and accent~ink /
accent~muted also collide under colorblind simulation on several
styles (deep-teal protanopia 8.8, doc-clean deuteranopia 4.7).

Without a stored sequence — a brand.json accent/bg override orphans
the style's fitted five (brand.py drops it), or a freshly distilled
style has not been fitted yet — the palette is refitted on the spot
(v1.51.0): the same differential-evolution objective gen_categorical.py
runs offline (accent hue fixed, 4 free rungs in L/C, worst pairwise
Delta-E00 across normal vision + the three CVD simulations, every rung
>= 12 Delta-E from the ground), as a small deterministic pure-Python DE
seeded with the old ladder derivation, so the result is never worse
than that derivation. Before v1.51.0 the ladder derivation WAS the
fallback and it could collide: a green brand accent on a light ground
measured worst pair 9.1 (under the 10 collision line); the runtime
refit measures 15.4 on the same input, in line with the stored
sequences. The fit runs once per (accent, bg) per process (~4 s) and
is cached; decks on a stored sequence never pay it. gen_categorical.py
remains the dev-time tool that writes a distilled style's sequence
into style.json.
"""
import itertools
import math
import random

# --- color math (Machado et al. 2009; CIEDE2000) ---------------------------
# Canonical copies: audit_color.py and gen_categorical.py import from here.

CVD_MATRICES = {
    'protanopia': [[0.567, 0.433, 0.0], [0.558, 0.442, 0.0], [0.0, 0.242, 0.758]],
    'deuteranopia': [[0.625, 0.375, 0.0], [0.700, 0.300, 0.0], [0.0, 0.300, 0.700]],
    'tritanopia': [[0.950, 0.050, 0.0], [0.0, 0.433, 0.567], [0.0, 0.475, 0.525]],
}
CVD_THRESHOLD = 10.0   # Delta-E00 below this: 撞色 (indistinguishable)
CVD_WARN = 15.0        # 10-15: 勉强 (tellable side by side, confusable at a glance)


def hexrgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def hexstr(rgb):
    return ''.join(f'{c:02X}' for c in rgb)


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


def lab_to_rgb(L, a, b):
    fy = (L + 16) / 116
    fx = fy + a / 500
    fz = fy - b / 200

    def inv(t):
        return t ** 3 if t ** 3 > 0.008856 else (t - 16 / 116) / 7.787
    x, y, z = inv(fx) * 0.95047, inv(fy) * 1.0, inv(fz) * 1.08883
    r = x * 3.2406 + y * -1.5372 + z * -0.4986
    g = x * -0.9689 + y * 1.8758 + z * 0.0415
    bl = x * 0.0557 + y * -0.2040 + z * 1.0570

    def enc(c):
        c = max(0.0, c)
        return 255 * (12.92 * c if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055)
    return tuple(max(0, min(255, round(enc(c)))) for c in (r, g, bl))


def ciede2000(lab1, lab2):
    """CIEDE2000 Delta-E*00. Validated against Sharma's test data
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


def worst_pair_de(pal):
    """Worst pairwise Delta-E00 across normal vision + the three CVD
    simulations. Returns (worst_all, worst_normal)."""
    labs = [_rgb_to_lab(hexrgb(c)) for c in pal]
    worst, worst_n = 99.9, 99.9
    for a in range(len(pal)):
        for b in range(a + 1, len(pal)):
            d = ciede2000(labs[a], labs[b])
            worst_n = min(worst_n, d)
            worst = min(worst, d)
            for mat in CVD_MATRICES.values():
                worst = min(worst, ciede2000(
                    _rgb_to_lab(_simulate_cvd(hexrgb(pal[a]), mat)),
                    _rgb_to_lab(_simulate_cvd(hexrgb(pal[b]), mat))))
    return worst, worst_n


# --- the categorical sequence ----------------------------------------------

def _ladder_bounds(style):
    Lbg = _rgb_to_lab(hexrgb(style['bg']))[0]
    lo, hi = 10.0, 93.0
    if Lbg > 80:
        hi = Lbg - 15
    elif Lbg < 30:
        lo = Lbg + 15
    return lo, hi


def _derive(style):
    """The pre-v1.51.0 fallback, now the runtime fit's seed individual:
    deterministic search over the same family (accent-anchored
    lightness ladder, rungs alternating near-gray / accent-chroma /
    vivid accent-chroma), scored by worst-pair Delta-E00."""
    L0, a0, b0 = _rgb_to_lab(hexrgb(style['accent']))
    h = math.atan2(b0, a0)
    C0 = math.hypot(a0, b0)
    lo, hi = _ladder_bounds(style)
    vivid = min(105.0, max(C0 * 1.6, C0 + 25))
    opts = {'g': 6.0, 'c': C0, 'v': vivid}
    bg_lab = _rgb_to_lab(hexrgb(style['bg']))
    best = None
    for kb in range(5):
        ka = 4 - kb
        gb = (L0 - lo) / kb if kb else 0
        ga = (hi - L0) / ka if ka else 0
        rungs = ([L0 - gb * i for i in range(kb, 0, -1)] + [L0]
                 + [L0 + ga * i for i in range(1, ka + 1)])
        for combo in itertools.product('gcv', repeat=4):
            pal, ci = [], 0
            for i, Lr in enumerate(rungs):
                if i == kb:
                    pal.append(style['accent'])
                else:
                    C = opts[combo[ci]]
                    ci += 1
                    pal.append(hexstr(lab_to_rgb(Lr, C * math.cos(h),
                                                 C * math.sin(h))))
            d, dn = worst_pair_de(pal)
            min_bg = min(ciede2000(_rgb_to_lab(hexrgb(c)), bg_lab) for c in pal)
            if min_bg < 12:
                continue
            key = (min(d, dn), d, dn, min_bg)
            if best is None or key > best[0]:
                best = (key, pal, kb)
    if best is None:  # every candidate too faint on the ground: relax the floor
        return _derive_relaxed(style)
    # The builder's contract is accent first (palette[0] is the default /
    # story color); the search only scores the SET, so re-order: accent
    # first, the rest dark to light. Re-ordering never changes a pairwise
    # distance, so the scored minimum still holds.
    _, pal, kb = best
    acc = pal[kb]
    rest = sorted((c for i, c in enumerate(pal) if i != kb),
                  key=lambda c: _rgb_to_lab(hexrgb(c))[0])
    return [acc] + rest


def _derive_relaxed(style):
    L0, a0, b0 = _rgb_to_lab(hexrgb(style['accent']))
    h = math.atan2(b0, a0)
    C0 = math.hypot(a0, b0)
    lo, hi = _ladder_bounds(style)
    rungs = [lo + (hi - lo) * i / 4 for i in range(5)]
    ai = min(range(5), key=lambda i: abs(rungs[i] - L0))
    out = []
    for i, Lr in enumerate(rungs):
        if i == ai:
            out.append(style['accent'])
        else:
            C = C0 if abs(i - ai) % 2 == 0 else 6.0
            out.append(hexstr(lab_to_rgb(Lr, C * math.cos(h), C * math.sin(h))))
    # accent first (builder contract), the rest dark to light
    acc = out[ai]
    rest = sorted((c for i, c in enumerate(out) if i != ai),
                  key=lambda c: _rgb_to_lab(hexrgb(c))[0])
    return [acc] + rest


_FIT_CACHE = {}


def fit_categorical(style, seed=3):
    """Refit the 5-color sequence for an effective style with no stored
    sequence (brand accent/bg override, undistilled style): the same
    objective as gen_categorical.py — accent fixed at its hue, 4 free
    rungs searched in (L, C), maximize the worst pairwise Delta-E00
    across normal vision + the three CVD simulations, penalize any
    rung closer than 12 Delta-E to the ground. Pure-Python DE
    (rand/1/bin, pop 40, 100 generations, F annealed 0.9 -> 0.5) with
    the ladder derivation as one seed individual, so the fit never
    scores below the old fallback. Fixed seed: same (accent, bg) in,
    same five colors out, every process. Returns accent first, the
    rest dark to light."""
    L0, a0, b0 = _rgb_to_lab(hexrgb(style['accent']))
    h = math.atan2(b0, a0)
    lo, hi = _ladder_bounds(style)
    bg_lab = _rgb_to_lab(hexrgb(style['bg']))

    def build(x):
        return [style['accent']] + [
            hexstr(lab_to_rgb(x[2 * i], x[2 * i + 1] * math.cos(h),
                              x[2 * i + 1] * math.sin(h)))
            for i in range(4)]

    def score(x):
        cols = build(x)
        d = worst_pair_de(cols)[0]
        min_bg = min(ciede2000(_rgb_to_lab(hexrgb(c)), bg_lab)
                     for c in cols)
        if min_bg < 12:
            d -= 12 - min_bg
        return d

    rng = random.Random(seed)
    bounds = [(lo, hi), (0.0, 110.0)] * 4
    pop = [[rng.uniform(a, b) for a, b in bounds] for _ in range(40)]
    seed_x = []
    for c in _derive(style)[1:]:
        L, a, b = _rgb_to_lab(hexrgb(c))
        seed_x += [min(max(L, lo), hi), min(math.hypot(a, b), 110.0)]
    pop[0] = seed_x
    fitv = [score(x) for x in pop]
    for gen in range(100):
        F = 0.9 - 0.4 * gen / 100
        for i in range(40):
            r1, r2, r3 = rng.sample([j for j in range(40) if j != i], 3)
            trial = list(pop[i])
            jrand = rng.randrange(8)
            for j in range(8):
                if rng.random() < 0.9 or j == jrand:
                    v = pop[r1][j] + F * (pop[r2][j] - pop[r3][j])
                    a, b = bounds[j]
                    trial[j] = min(max(v, a), b)
            s = score(trial)
            if s > fitv[i]:
                pop[i], fitv[i] = trial, s
    cols = build(pop[max(range(40), key=lambda i: fitv[i])])
    rest = sorted(cols[1:], key=lambda c: _rgb_to_lab(hexrgb(c))[0])
    return [cols[0].upper()] + rest


def categorical_palette(style):
    """The style's 5 categorical colors, index 0 = accent. Stored fitted
    sequence when present; otherwise the runtime refit, cached per
    (accent, bg) — the builder asks once per chart, the fit runs once."""
    seq = style.get('categorical')
    if (isinstance(seq, list) and len(seq) == 5
            and all(isinstance(c, str) and len(c) == 6
                    and all(ch in '0123456789ABCDEFabcdef' for ch in c)
                    for c in seq)):
        return [c.upper() for c in seq]
    key = (style['accent'].upper(), style['bg'].upper())
    if key not in _FIT_CACHE:
        _FIT_CACHE[key] = fit_categorical(style)
    return list(_FIT_CACHE[key])


# --- semantic up/down colors (v1.50.0) -------------------------------------
#
# Opt-in red/green for signed-change charts ("semantic": true on a chart,
# or deck-level as the default for every supported chart). The pair is
# DERIVED from the effective ground, never stored per style, so a brand
# bg override re-derives it and a brand accent override cannot break it:
# red always sits ~16 L* darker than green, on light and dark grounds
# alike. That deliberate lightness gap is the colorblind design — under
# protanopia/deuteranopia simulation the pair still measures ΔE00 >= 23
# on every style (the hue collapses, the lightness order does not), and
# in grayscale the two read as a dark mark vs a light mark; the signed
# direct labels every supported chart already carries are the final
# fallback. Convention only swaps which MEANING each color carries:
# cn = 红涨绿跌 (up red), intl = 绿涨红跌 (up green); the colors
# themselves never move, so "darker = red" holds deck-wide either way.
# Warning/amber is deliberately NOT defined here: risk pages grade by
# dot scale + word (v1.46.0, no 红黄绿 traffic light), and a third
# semantic hue would spend the accent budget on alarm the title should
# carry. See METHOD「语义色」.

SEMANTIC_TYPES = ('waterfall', 'dumbbell', 'slope', 'lollipop',
                  'bar', 'hbar', 'column')
SEMANTIC_CONVENTIONS = ('cn', 'intl')


def _semantic_lab(L, hue, chroma):
    """Lab (L, hue, chroma) as hex, chroma stepped down until the color
    is inside the sRGB gamut (channel clamping would shift L* and hue,
    breaking the lightness gap the pair is built on)."""
    while chroma > 5:
        a = chroma * math.cos(math.radians(hue))
        b = chroma * math.sin(math.radians(hue))
        rgb = lab_to_rgb(L, a, b)
        lab = _rgb_to_lab(rgb)
        if abs(lab[0] - L) < 1.2 and math.hypot(lab[1] - a, lab[2] - b) < 3:
            return hexstr(rgb)
        chroma -= 2
    a = chroma * math.cos(math.radians(hue))
    b = chroma * math.sin(math.radians(hue))
    return hexstr(lab_to_rgb(L, a, b))


def semantic_pair(style):
    """(red, green) for the style's ground. Light grounds (all 17 light
    styles, bg L* 93-100): red L*38 / green L*54 — both clear contrast
    3.0 against bg and surface (worst green 3.25 on riso-duotone bg).
    Dark grounds (7 styles, bg L* 0-22): red L*56 / green L*72 (worst
    red 3.40 on chalkboard). A mid-tone ground (no shipped style; only
    a brand bg override can land there) splits wider around the ground
    so both sides still clear 3.0 — lint reports the pair if it cannot."""
    Lbg = _rgb_to_lab(hexrgb(style['bg']))[0]
    # marks can also sit on surface / surface2 (tone pages, dark
    # appendix): derive against the most extreme ground the style
    # carries, shifting both rungs together so the 16 L* gap survives
    grounds = [Lbg] + [_rgb_to_lab(hexrgb(style[k]))[0]
                       for k in ('surface', 'surface2') if style.get(k)]
    if Lbg >= 65:
        shift = max(0.0, 93.0 - min(grounds))
        return (_semantic_lab(38 - shift, 35, 62),
                _semantic_lab(54 - shift, 150, 58))
    if Lbg <= 35:
        shift = max(0.0, max(grounds) - 22.0)
        return (_semantic_lab(56 + shift, 35, 58),
                _semantic_lab(72 + shift, 150, 50))
    return (_semantic_lab(max(12.0, Lbg - 32), 35, 55),
            _semantic_lab(min(88.0, Lbg + 34), 150, 45))


def semantic_colors(style, convention='cn'):
    """(up, down) hexes: cn 红涨绿跌, intl 绿涨红跌."""
    red, green = semantic_pair(style)
    return (red, green) if convention != 'intl' else (green, red)


def resolve_semantic(chart, deck=None):
    """The convention in force for a chart — 'cn' / 'intl' / None.
    Chart-level "semantic" wins over the deck-level default; true means
    cn, {"convention": "intl"} switches, false opts the chart out of a
    deck default. Tolerant of malformed values (returns None): lint is
    the gate that reports them, the builder must not crash on them."""
    for src in (chart, deck):
        if not isinstance(src, dict) or 'semantic' not in src:
            continue
        v = src['semantic']
        if v is True:
            return 'cn'
        if v is False:
            return None
        if isinstance(v, dict):
            c = v.get('convention', 'cn')
            return c if c in SEMANTIC_CONVENTIONS else None
        return None
    return None
