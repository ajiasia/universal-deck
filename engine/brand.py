#!/usr/bin/env python3
"""universal-deck client VI layer: brand.json (v1.31.0).

One project-level file carries the client's visual identity so a deck
can wear it without forking a style:

    {
      "name": "Acme",
      "source": "Acme VI manual v3, p.12 (checked 2026-12-10)",
      "tokens": {"accent": "0B5FFF", "ink": "101828"},
      "fonts": {"title": "Acme Sans", "body": "Acme Sans",
                "ea": "Source Han Sans SC"},
      "logo": {"file": "assets/logo.png",
               "file_reversed": "assets/logo-white.png",
               "placement": "top-right", "pages": "all",
               "height_in": 0.30, "clear_space_in": 0.20},
      "forbidden_colors": [{"hex": "7C3AED", "name": "competitor purple"}]
    }

Single home for the brand rule — engine/build_pptx.py paints with it,
engine/lint.py gates it, engine/audit_color.py measures with it, so
the three can never drift. Before v1.31.0 only the builder read
brand.json (tokens only), so a brand accent sailed past every lint
contrast/font gate; now the effective style (style + brand) is what
all three see.

Precedence: style.json < brand "tokens" < brand "fonts" (the fonts
section is the explicit brand-font statement; a tokens font key that
disagrees is a P1, fonts wins). Changing accent or bg invalidates the
style's fitted categorical sequence (it was fitted to the old accent
hue on the old ground), so it is dropped and palette.py refits one
from the brand accent at runtime (v1.51.0, same Delta-E00 objective
as the stored sequences) — unless brand tokens carry their own
"categorical" five.

Logo discipline: one height on every page it appears on (a logo that
changes size page to page is not a VI), top-left or top-right aligned
to the content margin, clear space honoured by construction — on
content pages the logo's bottom sits clear_space above the header
rule row, and a top-right logo reserves its width + clear space out
of the header title box. Pages: "cover", "cover-closing" (default),
"content", "all"; image-full pages never carry it (a logo stamped on
a full-bleed photo is a watermark, not a VI). Dark grounds (section /
closing / full cover / split-cover accent panel) take file_reversed
when provided.
"""
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from palette import (SEMANTIC_TYPES, categorical_palette, ciede2000,  # noqa: E402
                     hexrgb, resolve_semantic, semantic_pair, _rgb_to_lab)

COLOR_TOKENS = {'bg', 'ink', 'muted', 'accent', 'accent2', 'surface',
                'surface2',
                'line', 'cover_bg', 'cover_ink', 'section_bg', 'section_ink'}
FONT_TOKENS = {'title_font', 'body_font', 'display_font', 'ea_font'}
KNOWN_TOKENS = COLOR_TOKENS | FONT_TOKENS | {
    'cover', 'cover_size', 'title_size', 'title_bold', 'header_rule',
    'categorical'}
FONT_KEYS = {'title': 'title_font', 'body': 'body_font',
             'display': 'display_font', 'ea': 'ea_font'}
TOP_KEYS = {'name', 'source', 'tokens', 'fonts', 'logo', 'forbidden_colors'}
LOGO_KEYS = {'file', 'file_reversed', 'placement', 'pages',
             'height_in', 'clear_space_in', 'alt'}
LOGO_PLACEMENTS = {'top-left', 'top-right'}
LOGO_PAGES = {'cover', 'cover-closing', 'content', 'all'}
LOGO_EXTS = {'.png', '.jpg', '.jpeg', '.svg'}
# content pages: header rule row sits at y=0.68"; the logo lives above
# it, so height + clear space must fit in that band with room to spare
CONTENT_BAND_IN = 0.60
LOGO_MAX_WIDTH_IN = 2.2
NEAR_FORBIDDEN_DE = 6.0  # CIEDE2000: not the forbidden hex, but its twin

_HEX6 = re.compile(r'#?[0-9A-Fa-f]{6}')


def norm_hex(v):
    """' #0b5fff ' -> '0B5FFF'; anything else -> None."""
    if isinstance(v, str) and _HEX6.fullmatch(v.strip()):
        return v.strip().lstrip('#').upper()
    return None


def load_brand(proj):
    """brand.json dict, or {} when the project has none. A malformed
    file raises — a VI file that does not parse must not half-apply."""
    f = Path(proj) / 'brand.json'
    if not f.exists():
        return {}
    brand = json.loads(f.read_text(encoding='utf-8'))
    if not isinstance(brand, dict):
        raise ValueError('brand.json: top level must be an object')
    return brand


def apply_brand(style, brand):
    """Effective style: style < tokens < fonts. Returns a new dict.
    Invalid values are lint's job to report; here they are applied
    only when well-formed enough not to crash the builder."""
    eff = dict(style)
    if not brand:
        return eff
    tokens = brand.get('tokens') or {}
    if isinstance(tokens, dict):
        for k, v in tokens.items():
            if k in COLOR_TOKENS:
                h = norm_hex(v)
                if h:
                    eff[k] = h
            elif k == 'categorical':
                if (isinstance(v, list) and len(v) == 5
                        and all(norm_hex(c) for c in v)):
                    eff[k] = [norm_hex(c) for c in v]
            elif k in KNOWN_TOKENS:
                eff[k] = v
    fonts = brand.get('fonts') or {}
    if isinstance(fonts, dict):
        for k, v in fonts.items():
            if k in FONT_KEYS and isinstance(v, str) and v.strip():
                eff[FONT_KEYS[k]] = v.strip()
    # a brand accent/bg orphans the style's fitted categorical sequence
    if 'categorical' not in (tokens if isinstance(tokens, dict) else {}):
        if (eff.get('accent') != style.get('accent')
                or eff.get('bg') != style.get('bg')):
            eff.pop('categorical', None)
    return eff


def logo_pages(brand):
    logo = brand.get('logo') or {}
    return logo.get('pages', 'cover-closing') if isinstance(logo, dict) \
        else 'cover-closing'


def logo_on_page(brand, layout):
    """Does the logo appear on this layout? image-full never."""
    if not isinstance(brand.get('logo'), dict) or not brand['logo'].get('file'):
        return False
    if layout == 'image-full':
        return False
    pages = logo_pages(brand)
    if pages == 'cover':
        return layout == 'cover'
    if pages == 'cover-closing':
        return layout in ('cover', 'closing')
    if pages == 'content':
        return layout not in ('cover', 'section', 'closing')
    if pages == 'all':
        return True
    return False


def _forbidden_list(brand):
    """[(hex, label)] from forbidden_colors, skipping malformed entries
    (validate_brand reports those)."""
    out = []
    for e in brand.get('forbidden_colors') or []:
        if isinstance(e, str):
            h = norm_hex(e)
            if h:
                out.append((h, h))
        elif isinstance(e, dict):
            h = norm_hex(e.get('hex'))
            if h:
                out.append((h, e.get('name') or h))
    return out


def _deck_hexes(deck):
    """Explicit hex colors typed into deck.json: [(hex, where)]."""
    out = []

    def walk(o, where):
        if isinstance(o, str):
            h = norm_hex(o)
            if h and o.strip().startswith('#'):
                out.append((h, where))
        elif isinstance(o, dict):
            for k, v in o.items():
                walk(v, f'{where}.{k}' if where else k)
        elif isinstance(o, list):
            for i, v in enumerate(o):
                walk(v, f'{where}[{i}]')

    walk(deck, '')
    return out


def validate_brand(brand, proj, style, deck=None):
    """(p0, p1) for brand.json against the effective style and deck.
    `style` is the raw style.json dict; the effective style is derived
    here so lint and builder judge the same colors."""
    p0, p1 = [], []
    if not brand:
        return p0, p1
    proj = Path(proj)
    for k in brand:
        if k not in TOP_KEYS:
            p0.append(f"brand.json: unknown key '{k}' (allowed: "
                      f"{' / '.join(sorted(TOP_KEYS))}) — a typo here "
                      f"silently does nothing")
    if not brand.get('source'):
        p1.append("brand.json: no 'source' — record where the VI values "
                  "came from (manual + page, template file, official "
                  "site); brand colors from memory are how wrong hexes ship")
    tokens = brand.get('tokens') or {}
    if not isinstance(tokens, dict):
        p0.append("brand.json: 'tokens' must be an object")
        tokens = {}
    for k, v in tokens.items():
        if k not in KNOWN_TOKENS:
            p0.append(f"brand.json: unknown token '{k}' — it overrides "
                      f"nothing; check the spelling against style.json keys")
        elif k in COLOR_TOKENS and not norm_hex(v):
            p0.append(f"brand.json: token '{k}' value {v!r} is not a "
                      f"6-digit hex color")
        elif k in FONT_TOKENS and not (isinstance(v, str) and v.strip()):
            p0.append(f"brand.json: token '{k}' must be a font name")
        elif k == 'categorical' and not (
                isinstance(v, list) and len(v) == 5
                and all(norm_hex(c) for c in v)):
            p0.append("brand.json: token 'categorical' must be 5 hex colors")
        elif k == 'cover' and v not in ('plain', 'band', 'split', 'full'):
            p0.append(f"brand.json: token 'cover' {v!r} is not "
                      f"plain / band / split / full")
    fonts = brand.get('fonts') or {}
    if not isinstance(fonts, dict):
        p0.append("brand.json: 'fonts' must be an object")
        fonts = {}
    for k, v in fonts.items():
        if k not in FONT_KEYS:
            p0.append(f"brand.json: unknown fonts key '{k}' (allowed: "
                      f"title / body / display / ea)")
        elif not (isinstance(v, str) and v.strip()):
            p0.append(f"brand.json: fonts.{k} must be a font name")
        elif FONT_KEYS[k] in tokens and tokens[FONT_KEYS[k]] != v:
            p1.append(f"brand.json: fonts.{k} '{v}' and tokens."
                      f"{FONT_KEYS[k]} '{tokens[FONT_KEYS[k]]}' disagree — "
                      f"fonts wins; drop one so the file says one thing")
    # --- logo ---
    logo = brand.get('logo')
    if logo is not None:
        if not isinstance(logo, dict):
            p0.append("brand.json: 'logo' must be an object")
            logo = {}
        for k in logo:
            if k not in LOGO_KEYS:
                p0.append(f"brand.json: unknown logo key '{k}' (allowed: "
                          f"{' / '.join(sorted(LOGO_KEYS))})")
        for field in ('file', 'file_reversed'):
            f = logo.get(field)
            if field == 'file' and not f:
                p0.append("brand.json: logo.file is required when 'logo' "
                          "is present")
            elif f:
                if Path(str(f)).suffix.lower() not in LOGO_EXTS:
                    p0.append(f"brand.json: logo.{field} '{f}' — use PNG / "
                              f"JPG / SVG (transparent PNG or SVG for a "
                              f"logo that sits on the page ground)")
                elif not (proj / str(f)).exists():
                    p0.append(f"brand.json: logo.{field} file missing: {f}")
        if logo.get('placement', 'top-right') not in LOGO_PLACEMENTS:
            p0.append(f"brand.json: logo.placement "
                      f"{logo.get('placement')!r} is not top-left / "
                      f"top-right — the logo anchors to a top corner on "
                      f"the content margin, never floats")
        pages = logo.get('pages', 'cover-closing')
        if pages not in LOGO_PAGES:
            p0.append(f"brand.json: logo.pages {pages!r} is not cover / "
                      f"cover-closing / content / all")
        h = logo.get('height_in', 0.30)
        cs = logo.get('clear_space_in', 0.20)
        for name, val, lo, hi in (('height_in', h, 0.16, 0.60),
                                  ('clear_space_in', cs, 0.10, 0.45)):
            if isinstance(val, bool) or not isinstance(val, (int, float)) \
                    or not lo <= val <= hi:
                p0.append(f"brand.json: logo.{name} {val!r} outside "
                          f"{lo}–{hi} inches")
        if pages in ('content', 'all') and isinstance(h, (int, float)) \
                and isinstance(cs, (int, float)) \
                and h + cs > CONTENT_BAND_IN:
            p0.append(f"brand.json: logo height {h}\" + clear space "
                      f"{cs}\" does not fit the content-page band above "
                      f"the header rule ({CONTENT_BAND_IN}\") — shrink "
                      f"the logo or keep it to cover pages")
        # dark grounds need the reversed variant, or the primary logo
        # may vanish on section / closing / full-cover pages
        eff = apply_brand(style, brand)
        dark_pages = []
        if pages in ('all',) :
            dark_pages.append('section')
        if pages in ('cover-closing', 'all'):
            dark_pages.append('closing')
        if pages in ('cover', 'cover-closing', 'all') \
                and eff.get('cover') == 'full':
            dark_pages.append('cover')
        if dark_pages and logo.get('file') and not logo.get('file_reversed'):
            p1.append(f"brand.json: logo has no file_reversed but appears "
                      f"on dark-ground page(s) ({', '.join(dark_pages)}) — "
                      f"the primary logo may not read there; add the "
                      f"reversed (white) variant from the VI")
        # aspect: a very wide lockup gets width-capped by the builder,
        # which shrinks its height below the declared one — say so
        f = logo.get('file')
        if f and (proj / str(f)).exists() \
                and Path(str(f)).suffix.lower() in ('.png', '.jpg', '.jpeg') \
                and isinstance(h, (int, float)):
            try:
                from PIL import Image
                with Image.open(proj / str(f)) as im:
                    aspect = im.width / im.height
                if aspect * h > LOGO_MAX_WIDTH_IN:
                    p1.append(f"brand.json: logo lockup is {aspect:.1f}:1 — "
                              f"at {h}\" tall it would run "
                              f"{aspect * h:.1f}\" wide, past the "
                              f"{LOGO_MAX_WIDTH_IN}\" cap; the builder "
                              f"scales it down, so it will sit shorter "
                              f"than height_in")
            except Exception:
                p0.append(f"brand.json: logo.file '{f}' is not a readable "
                          f"image")
    # --- forbidden colors ---
    raw_forbidden = brand.get('forbidden_colors') or []
    if not isinstance(raw_forbidden, list):
        p0.append("brand.json: 'forbidden_colors' must be a list")
        raw_forbidden = []
    for e in raw_forbidden:
        hexv = e.get('hex') if isinstance(e, dict) else e
        if not norm_hex(hexv):
            p0.append(f"brand.json: forbidden color {e!r} is not a "
                      f"6-digit hex color")
    forbidden = _forbidden_list(brand)
    if forbidden:
        eff = apply_brand(style, brand)
        used = [(norm_hex(eff[k]), f'token {k}') for k in sorted(COLOR_TOKENS)
                if norm_hex(eff.get(k))]
        # the sequence the builder will actually paint — stored, brand-
        # supplied, or refitted from a brand accent (apply_brand drops
        # the style's fitted sequence then; the refitted one is checked
        # here too, it can land on a banned color by itself)
        used += [(c, f'categorical[{i}]')
                 for i, c in enumerate(categorical_palette(eff))]
        # semantic up/down pair (v1.50.0): derived from the effective
        # ground, painted only when a supported chart opts in — a VI
        # that bans that red/green must catch it here, exact and near
        if deck is not None and any(
                resolve_semantic(s_.get('chart') or {}, deck)
                and (s_.get('chart') or {}).get('type', 'bar')
                in SEMANTIC_TYPES
                for s_ in deck.get('slides', []) if isinstance(s_, dict)):
            used += [(c, f'semantic {nm}') for nm, c in
                     zip(('red', 'green'), semantic_pair(eff))]
        if deck is not None:
            used += [(h, f'deck.json {where}')
                     for h, where in _deck_hexes(deck)]
            # figure SVGs paint with literal hexes too
            for s in deck.get('slides', []):
                svg = s.get('svg') if isinstance(s, dict) else None
                if svg and (proj / svg).exists():
                    text = (proj / svg).read_text(encoding='utf-8',
                                                   errors='ignore')
                    for m in re.finditer(r'#([0-9A-Fa-f]{6})\b', text):
                        used.append((m.group(1).upper(), f'figure {svg}'))
        seen_exact, seen_near = set(), set()
        for hexv, where in used:
            for fhex, label in forbidden:
                if hexv == fhex:
                    if (where, fhex) not in seen_exact:
                        seen_exact.add((where, fhex))
                        p0.append(f"brand: forbidden color #{fhex} "
                                  f"({label}) used in {where} — the VI "
                                  f"bans it; pick another color")
                elif where.startswith(('token', 'categorical', 'semantic')):
                    de = ciede2000(_rgb_to_lab(hexrgb(hexv)),
                                   _rgb_to_lab(hexrgb(fhex)))
                    if de < NEAR_FORBIDDEN_DE \
                            and (where, fhex) not in seen_near:
                        seen_near.add((where, fhex))
                        p1.append(f"brand: {where} #{hexv} is ΔE00 "
                                  f"{de:.1f} from forbidden #{fhex} "
                                  f"({label}) — not the banned hex, but "
                                  f"indistinguishable from it at a glance")
    return p0, p1
