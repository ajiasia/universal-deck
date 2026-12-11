#!/usr/bin/env python3
"""universal-deck lint: hard gates (P0) + warnings (P1) for deck.json against a style.

P0 (fail): placeholder leak, contrast below WCAG floor, layout capacity overflow,
           unregistered numbers when facts.json is present, >3 font families in style,
           emoji in slide text (loudest AI tell), missing image file, image with an
           unusable license in assets.json, brand.json violations (forbidden color
           used, missing/invalid logo, unknown token/key typos). Style gates run on
           the effective style (style + brand.json) when a brand file is present.
P1 (warn): generic (non-assertion) titles, anti-slop phrases, missing speaker notes,
           missing source on data/table/kpi slides, near-identical bullet lengths,
           same layout on consecutive slides (AI-flavor monotony), image not
           registered in assets.json, CC image without attribution credit,
           mixed number formats across the deck (thousands separators, units,
           decimal places, minus signs, percent writing), mixed CJK/Latin
           typesetting (half-width punctuation against Chinese, missing
           CJK-Latin/number spacing, straight quotes, dash/ellipsis forms),
           photo direction
           (effective resolution under the floor, cover-crop discarding most
           of the frame, oversized embedded file, EXIF rotation not baked,
           duotone inverting on a dark-ground style, image page without a
           caption).

Bilingual decks ("languages": ["zh", "en"], text slotted as
{"zh": …, "en": …} — engine/i18n.py) are gated edition by edition:
both resolved decks run every gate below, messages prefixed [zh]/[en],
and capacity is measured in effective width (full-width glyph = 1,
Latin ≈ 0.52) against the same thresholds, so the longer English text
is checked for overflow without moving any cap.

Usage: python3 engine/lint.py <project_dir> [--style <name>]
Exit code 1 when any P0 fails.
"""
import argparse, json, re, sys
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
from data_pipeline import resolve_deck  # noqa: E402  (workbook bindings, v1.30.0)
from brand import apply_brand, load_brand, validate_brand  # noqa: E402  (client VI, v1.31.0)
from i18n import RISK_LEVELS, deck_languages, resolve_lang, text_width, validate_slots  # noqa: E402  (bilingual, v1.49.0)
from palette import (SEMANTIC_CONVENTIONS, SEMANTIC_TYPES,  # noqa: E402
                     resolve_semantic, semantic_pair)  # semantic colors (v1.50.0)

CAPACITY = {  # layout -> hard limits (borrowed mechanism: capacity declared per layout)
    'cover':   {'title': 60},
    'section': {'title': 40},
    'agenda':  {'items': 7, 'item': 30},
    'bullets': {'title': 56, 'bullets': 6, 'bullet': 68, 'detail': 90},
    'two-col': {'title': 56, 'bullets_per_col': 5, 'bullet': 60},
    'matrix':  {'title': 56, 'quadrants': 4, 'items': 5, 'item': 28,
               'label': 12, 'axis': 10},
    'timeline': {'title': 56, 'milestones': 6, 'date': 10, 'label': 14,
                 'desc': 28},
    'gantt':    {'title': 56, 'tasks': 8, 'name': 14},
    'before-after': {'title': 56, 'items': 5, 'item': 28, 'label': 10,
                     'delta': 12},
    'data':    {'title': 56, 'categories': 8, 'series': 3},
    'funnel':  {'title': 56, 'categories': 5, 'series': 1},
    'table':   {'title': 56, 'rows': 7, 'cols': 6, 'cell': 24},
    'kpi':     {'title': 56, 'kpis': 4, 'label': 30, 'target': 10},
    'org':     {'title': 56, 'groups': 5, 'members': 5, 'label': 8,
                'name': 8, 'role': 10, 'root_name': 10, 'root_role': 14,
                'member_name': 5, 'member_role': 7},
    'logo-wall': {'title': 56, 'logos': 12, 'name': 16, 'note': 14},
    'quote':   {'quote': 90},
    'image':   {'title': 56, 'bullets': 5, 'bullet': 60},
    'image-full': {'title': 44, 'subtitle': 90},
    'figure':  {'title': 56, 'caption': 90},
    'statement': {'title': 40, 'big': 8, 'body': 110},
    'exec-summary': {'title': 28, 'supports': 4, 'heading': 12,
                     'evidence': 28, 'actions': 2, 'action': 28},
    'decision': {'title': 56, 'question': 32, 'options': 3, 'name': 10,
                 'gain': 28, 'cost': 28, 'verdict': 44},
    'risk':     {'title': 56, 'risks': 5, 'name': 16, 'mitigation': 40,
                 'owner': 8},
    'appendix': {'title': 56, 'items': 8, 'item': 28, 'desc': 40},
    'closing': {'title': 50, 'points': 4, 'point': 50},
}
APPENDIX_CAPACITY = {  # backup pages only: the appendix is reference, not
    # the talk — a dense backup table / list may run past the body caps,
    # but it still has a cap (an appendix without one is a data dump).
    # This is a separate per-page rule, not a relaxation of the body
    # thresholds above: body pages keep their own numbers.
    'table': {'rows': 12},
    'bullets': {'bullets': 8},
    'two-col': {'bullets_per_col': 7},
}
_WIDTH_MODE = False  # bilingual decks gate capacity by effective width


def clen(s):
    """Capacity length of a text field. Monolingual: raw character
    count, exactly as before. Bilingual: effective width in
    Chinese-glyph units (engine/i18n.py text_width) against the same
    CAPACITY thresholds — English runs ~2x the characters at ~half
    the glyph width, so raw len() would fail every honest translation
    and no check at all would ship the overflow."""
    if _WIDTH_MODE and isinstance(s, str):
        return round(text_width(s), 1)
    return len(s)  # containers (bullet/item counts) are counts either way


GENERIC_TITLES = {'概述', '介绍', '总结', '背景', '现状', '问题', '方案', '结论', '目录',
                  'introduction', 'overview', 'summary', 'background', 'conclusion', 'agenda'}
SLOP = ['赋能', '颠覆', '革命性', '里程碑', '新篇章', '综上所述', '值得一提的是',
        '不难看出', '毋庸置疑', '全方位', '多维度', '生态闭环', '降维打击',
        '不仅仅是', '抓手', '闭环', '降本增效', '数智化', '一站式',
        'game-changer', 'revolutionary', 'cutting-edge', 'world-class', 'seamless',
        'delve', 'ever-evolving', 'unlock', 'harness']
EMOJI = re.compile(r'[\U0001F000-\U0001FAFF\u2728\u2764\uFE0F]')
PLACEHOLDERS = ['TODO', 'TBD', 'lorem', 'Lorem', '{{', '}}', 'xxx', 'XXX', '待补充', '占位']
# Image licenses the gate accepts; anything else (or a missing entry) means
# the picture's provenance is unknown — the image twin of facts.json.
ALLOWED_LICENSES = {'user', 'generated', 'cc0', 'public-domain', 'cc-by',
                    'cc-by-sa', 'free-commercial'}
CREDIT_LICENSES = {'cc-by', 'cc-by-sa'}


def lum(hexstr):
    h = hexstr.replace('#', '')
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast(a, b):
    la, lb = lum(a), lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def mix(h1, h2, t):
    """Blend two hex colors: t of the way from h1 to h2."""
    a, b = h1.replace('#', ''), h2.replace('#', '')
    return ''.join(f'{round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t):02X}'
                   for i in (0, 2, 4))


def heat_num(cell):
    """Parse a table cell for heat scaling: '45%', '1,280', '-8' -> float,
    anything else -> None. Booleans are not numbers."""
    if isinstance(cell, bool) or cell is None:
        return None
    try:
        return float(str(cell).strip().replace(',', '').rstrip('%').strip())
    except (ValueError, TypeError):
        return None


def heat_cap(style, page_bg):
    """Deepest heat tint whose number stays readable in ink: the largest t
    such that EVERY tint in [0, t] of the page_bg -> accent ramp keeps
    ink contrast >= 4.5. The scan stops at the first failure — the ramp
    crosses a luminance band where neither ink nor page-bg text reaches
    4.5 in 23 of 24 styles (only bold-editorial reads in ink all the way
    to full accent), so the largest passing t would jump the dead band
    and paint unreadable middle cells. The number is therefore always
    ink, never reversed out; the scale top is the deepest readable tint,
    not full accent. Worst case across styles is 0.40 (chalkboard)."""
    cap = 0.0
    for i in range(101):
        t = i / 100
        if contrast(style['ink'], mix(page_bg, style['accent'], t)) >= 4.5:
            cap = t
        else:
            break
    return cap


def all_text(item):
    out = []
    def walk(o, top=False):
        if isinstance(o, str):
            out.append(o)
        elif isinstance(o, dict):
            for k, v in o.items():
                # provenance metadata, not claims; 'note' is the speaker
                # note only at slide top level — a nested note (a logo
                # wall entry's one-liner) is on-page text and its
                # numbers are claims like any other
                if k == 'source' or (k == 'note' and top):
                    continue
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    walk(item, top=True)
    return '\n'.join(out)


def nav_targets(deck):
    """Internal navigation links (v1.47.0) — single source for lint and
    the builder, so what lint approves is exactly what gets linked.

    Agenda items link to their chapter: an explicit "target" on the item
    (the target slide's exact title — survives insertions — or a 1-based
    page number), or, with no target, an automatic match when the item
    text equals a section page's title. Appendix references link both
    ways: the see_appendix footer jumps to the appendix page, the
    appendix divider's entries jump to their A-N pages, and each
    appendix page carries a return link to its first referring body
    page (or to the divider when nothing refers to it).

    Returns (nav, p0, p1): nav = {'agenda': {(slide_i, item_i): target_i},
    'appendix': {label: slide_i}, 'referrer': {label: slide_i},
    'divider': slide_i or None}, indices 0-based."""
    slides = deck.get('slides', [])
    titles = [str(s.get('title', '')) for s in slides]
    agenda, p0, p1 = {}, [], []
    for i, s in enumerate(slides):
        if s.get('layout', 'bullets') != 'agenda':
            continue
        seen = {}
        for j, it in enumerate(s.get('items', [])):
            text = it.get('text', '') if isinstance(it, dict) else it
            target = it.get('target') if isinstance(it, dict) else None
            tag = f"slide {i + 1} (agenda) item {j}"
            dest = None
            if target is not None:
                if isinstance(target, bool) or not isinstance(
                        target, (str, int)):
                    p0.append(f"{tag}: target {target!r} — write the "
                              f"target slide's exact title or its 1-based "
                              f"page number")
                elif isinstance(target, int):
                    if not 1 <= target <= len(slides):
                        p0.append(f"{tag}: target page {target} outside "
                                  f"the deck's {len(slides)} slides")
                    elif target - 1 == i:
                        p0.append(f"{tag}: target is the agenda page "
                                  f"itself — a link to where the reader "
                                  f"already stands")
                    else:
                        dest = target - 1
                else:
                    hits = [k for k, t in enumerate(titles)
                            if t and t == target]
                    if not hits:
                        p0.append(f"{tag}: target {target!r} matches no "
                                  f"slide title — copy the target page's "
                                  f"title exactly, or use its page number")
                    elif len(hits) > 1:
                        p0.append(f"{tag}: target {target!r} matches "
                                  f"{len(hits)} slides — titles must be "
                                  f"unique to link by title; use the page "
                                  f"number")
                    elif hits[0] == i:
                        p0.append(f"{tag}: target is the agenda page "
                                  f"itself — a link to where the reader "
                                  f"already stands")
                    else:
                        dest = hits[0]
            else:
                hits = [k for k, sl in enumerate(slides)
                        if sl.get('layout') == 'section'
                        and titles[k] and titles[k] == text]
                if len(hits) == 1:
                    dest = hits[0]
                elif len(hits) > 1:
                    p1.append(f"{tag}: text matches {len(hits)} section "
                              f"pages, so no automatic link was made — "
                              f"add an explicit \"target\" to pick one")
            if dest is not None:
                if dest in seen:
                    p1.append(f"{tag}: links to the same page as item "
                              f"{seen[dest]} — two agenda entries jumping "
                              f"to one chapter usually means a target "
                              f"was copied and not updated")
                else:
                    seen[dest] = j
                agenda[(i, j)] = dest
    appendix, referrer, divider = {}, {}, None
    n = 0
    for i, s in enumerate(slides):
        if s.get('layout') == 'appendix' and divider is None:
            divider = i
        if s.get('appendix') and s.get('layout') != 'appendix':
            n += 1
            appendix[f"A-{n}"] = i
    for i, s in enumerate(slides):
        ref = s.get('see_appendix')
        if ref in appendix and ref not in referrer:
            referrer[ref] = i
    nav = {'agenda': agenda, 'appendix': appendix,
           'referrer': referrer, 'divider': divider}
    return nav, p0, p1


def _parse_date(s):
    """ISO YYYY-MM-DD or None — gantt dates are plan metadata, so a bad
    one is a hard failure, not a silent skip."""
    try:
        return date.fromisoformat(str(s))
    except (ValueError, TypeError):
        return None


def load_chart_csv(path):
    """Same CSV shape as the builder: header = [category, series...]."""
    import csv
    rows = [r for r in csv.reader(open(path, encoding='utf-8-sig')) if any(c.strip() for c in r)]
    header, body = rows[0], rows[1:]
    cats = [r[0] for r in body]
    series = [{'name': header[i],
               'values': [float(r[i].replace(',', '').replace('%', '')) for r in body]}
              for i in range(1, len(header))]
    return cats, series


NUMFMT_DATES = re.compile(
    r'\d{4}-\d{1,2}(?:-\d{1,2})?|\d{4} 年|\d{1,2} 月|\d{4} Q[1-4]|\b(?:19|20)\d{2}\b')
NUMFMT_FULLWIDTH = re.compile(r'[０-９]')


def _dec_places(nums):
    return {len(n.split('.')[1]) if '.' in n else 0 for n in nums}


def check_number_format(deck):
    """Deck-level P1 only (never P0): one deck, one way of writing each
    kind of number. Dates and years are stripped first (a plan date or a
    year label is metadata, not a number), and the scan covers the same
    text surface as the provenance probe (source lines and speaker notes
    excluded — the reader never sees them on the page). Six dimensions,
    each with one canonical form in METHOD「数字格式」:
    percent decimals (41% vs 41.0% must not mix), percent writing
    (数字 + % vs 百分之…), 百分点 decimals, money units (bare 万 vs
    万元), thousands separators (2,400 vs 2400), minus glyphs
    (全角 − is canonical, matching the builder's dumbbell/waterfall
    delta labels; 半角 -, en dash, 括号, 负字 must not mix with it),
    and full-width digits."""
    text = '\n'.join(all_text(s) for s in deck.get('slides', []))
    text = NUMFMT_DATES.sub(' ', text)
    out = []
    pcts = re.findall(r'(\d+(?:\.\d+)?)\s*%', text)
    decs = _dec_places(pcts)
    if len(decs) > 1:
        shown = []
        for d in sorted(decs):
            for p in pcts:
                if (len(p.split('.')[1]) if '.' in p else 0) == d:
                    shown.append(p + '%')
                    break
        out.append("deck: 数字格式：百分比小数位混排（" + " / ".join(shown) +
                   "）——全册统一 0 位或 1 位小数，见 METHOD「数字格式」")
    if '百分之' in text and pcts:
        out.append("deck: 数字格式：百分比写法混排（「百分之…」与 % 并存）"
                   "——全册统一用数字 + %，见 METHOD「数字格式」")
    pts = re.findall(r'(\d+(?:\.\d+)?)\s*个百分点', text)
    if len(_dec_places(pts)) > 1:
        out.append("deck: 数字格式：「百分点」小数位混排——与百分比同规，"
                   "全册统一 0 位或 1 位小数，见 METHOD「数字格式」")
    money = re.findall(r'(\d+(?:\.\d+)?)\s*(万元|亿元|万|亿|元)', text)
    units = {u for _, u in money}
    if '万' in units and '万元' in units:
        out.append("deck: 数字格式：金额单位混排（裸「万」与「万元」并存）"
                   "——≥1 万的金额全册统一用「万元」，见 METHOD「数字格式」")
    if '亿' in units and '亿元' in units:
        out.append("deck: 数字格式：金额单位混排（裸「亿」与「亿元」并存）"
                   "——≥1 亿的金额全册统一用「亿元」，见 METHOD「数字格式」")
    for u in sorted(units):
        if len(_dec_places([n for n, uu in money if uu == u])) > 1:
            out.append(f"deck: 数字格式：「{u}」金额小数位混排——同一单位"
                       f"全册统一小数位，见 METHOD「数字格式」")
    grouped = re.findall(r'\d{1,3}(?:,\d{3})+(?:\.\d+)?', text)
    bare_big = re.findall(r'(?<![\d,.])\d{5,}(?!\d)', text)
    if grouped and bare_big:
        out.append(f"deck: 数字格式：千分位混排（带逗号如 {grouped[0]}，"
                   f"与不带逗号的 {bare_big[0]} 并存）——全册二选一，大数"
                   f"优先换算成「万/万元」，见 METHOD「数字格式」")
    # trailing comma excluded: "58, e-commerce" is English prose
    # punctuation, not a thousands group; "12,34" still fails below
    for tok in set(re.findall(r'\d(?:[\d,]*\d)?', text)):
        if ',' in tok and not re.fullmatch(r'\d{1,3}(?:,\d{3})+(?:\.\d+)?', tok):
            out.append(f"deck: 数字格式：千分位分组错误「{tok}」——逗号"
                       f"只许每三位一组，见 METHOD「数字格式」")
            break
    neg = set()
    if re.search(r'(?<!\d)-(?=\d)', text):
        neg.add('半角 -')
    if re.search(r'−(?=\d)', text):
        neg.add('全角 −')
    if re.search(r'(?<!\d)–(?=\d)', text):
        neg.add('en dash –')
    if re.search(r'\(\s*-?\d+(?:\.\d+)?\s*\)', text):
        neg.add('括号 (8)')
    if re.search(r'负\s*\d', text):
        neg.add('「负」字')
    if len(neg) > 1:
        out.append("deck: 数字格式：负数写法混排（" + "、".join(sorted(neg)) +
                   " 并存）——全册统一用全角减号 −，变化量写 (+8) / (−8)，"
                   "见 METHOD「数字格式」")
    if NUMFMT_FULLWIDTH.search(text):
        out.append("deck: 数字格式：出现全角数字（如 １２８）——全册用半角"
                   "数字，见 METHOD「数字格式」")
    return out


# Mixed CJK/Latin typesetting (v1.41.0, METHOD「中西文混排」): the deck's
# Chinese text follows GB/T 15834 punctuation (full-width marks in Chinese
# sentences) plus pangu spacing (a space between Chinese and Latin words /
# numbers). What lint can measure in the source text is P1, never P0 — a
# spacing slip is a polish item the author may own for a proper noun.
# What it cannot measure is stated in METHOD as a known limit: line-start
# punctuation (避头尾) and hanging punctuation depend on the renderer's
# line breaking, which python-pptx does not control, so they stay a
# render-check item, not a source-text gate.
TYPESET_SKIP_KEYS = {  # machine fields, not on-page text
    'layout', 'type', 'icon', 'image', 'photo', 'svg', 'file', 'tone',
    'kind', 'mask', 'see_appendix', 'source', 'date', 'start', 'end',
    'data_ref', 'value_ref', 'pct_ref', 'data_file', 'format',
}
_CJK = r'[\u3400-\u9fff\uf900-\ufaff]'


def _typeset_text(deck):
    """On-page text only: speaker notes, source lines and machine fields
    (layout/icon/image paths/dates) are not typeset for the reader."""
    out = []
    def walk(o, top=False):
        if isinstance(o, str):
            out.append(o)
        elif isinstance(o, dict):
            for k, v in o.items():
                if k in TYPESET_SKIP_KEYS or (k == 'note' and top):
                    continue
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    for slide in deck.get('slides', []):
        if slide.get('layout') == 'agenda':
            # link targets are machine fields (a target title's spacing
            # is judged on its own page); a KPI progress "target" is
            # on-page text and stays in the check
            slide = dict(slide, items=[
                {k: v for k, v in it.items() if k != 'target'}
                if isinstance(it, dict) else it
                for it in slide.get('items', [])])
        walk(slide, top=True)
    text = '\n'.join(out)
    # URLs, e-mail addresses and `code spans` keep their own punctuation
    text = re.sub(r'https?://\S+|[\w.+-]+@[\w-]+\.[\w.]+|`[^`]*`', ' ', text)
    return text


def _snippet(text, m):
    lo, hi = max(0, m.start() - 8), min(len(text), m.end() + 8)
    return text[lo:hi].replace('\n', ' ')


def check_mixed_typesetting(deck):
    """Deck-level P1 only (never P0), one line per dimension, each with
    the offending snippet: half-width punctuation against Chinese,
    full-width Latin letters, missing CJK-Latin / CJK-number spacing,
    straight quotes in Chinese text, mixed quote styles, dash and
    ellipsis forms, spacing around full-width punctuation, doubled
    punctuation, mixed middots, ideographic spaces. Canonical forms are
    in METHOD「中西文混排」; exceptions that stay silent: digit:digit
    times (12:30), thousands commas, decimals, (+8) delta labels,
    number ranges with an en dash (2025–2026), % and degree signs
    hugging their number, apostrophes inside Latin words."""
    text = _typeset_text(deck)
    if not re.search(_CJK, text):
        return []  # a Latin-only deck has no mixed typesetting to check
    out = []
    def flag(pattern, msg, haystack=None):
        m = re.search(pattern, text if haystack is None else haystack)
        if m:
            src = text if haystack is None else haystack
            out.append(f"deck: 中西文混排：{msg}（如「{_snippet(src, m)}」）"
                       f"——见 METHOD「中西文混排」")
    # half-width , ; : ! ? . right after Chinese (digit:digit and
    # thousands commas never match: the char before is Chinese)
    flag(_CJK + r'[,;:!?]|' + _CJK + r'\.(?!\d)',
         '中文后贴半角标点，中文句中一律全角（，。；：！？）',
         haystack=text.replace('...', '…'))  # ... gets its own line below
    flag(r'\(' + _CJK + r'|' + _CJK + r'\)',
         '中文括号用了半角 ( )，一律全角（ ）（(+8) 变化量除外）')
    flag(r'[Ａ-Ｚａ-ｚ]', '出现全角拉丁字母，一律半角')
    flag(_CJK + r'[A-Za-z]|[A-Za-z]' + _CJK,
         '中文与英文词之间缺空格（盘古间距，如「用 PPT 汇报」）')
    flag(_CJK + r'\d|\d' + _CJK,
         '中文与数字之间缺空格（如「128 家」「2027 年」；41% 的 % 不加）')
    flag(r'"|' + _CJK + r"'|'" + _CJK,
         '中文里用了直引号，改弯引号“ ”或直角引号「 」（全册一种）')
    if re.search(r'[“”]', text) and re.search(r'[「」]', text):
        out.append('deck: 中西文混排：引号混用（“ ”与「 」并存）——全册只用'
                   '一种，见 METHOD「中西文混排」')
    flag(r'--|' + _CJK + r' - ' + _CJK + r'|' + _CJK + r'–' + _CJK,
         '破折号写成了 -- / - / –，一律单长 —（数字区间才用 –）')
    flag(r'\.\.\.|。。。', '省略号写成了 ... / 。。。，一律 ……')
    flag(r'[ \t][，。；：！？、）」』]|[（「『][ \t]',
         '全角标点前后多余空格（标点自带字身空隙，不再加）')
    flag(r'，，|(?<!。)。。(?!。)|；；|：：|、、', '标点重复')
    middots = {c for c in '·•・' if c in text}
    if len(middots) > 1:
        out.append('deck: 中西文混排：间隔号混用（' + ' / '.join(sorted(middots)) +
                   ' 并存）——全册统一 ·，见 METHOD「中西文混排」')
    flag(r'\u3000', '出现全角空格，一律半角空格')
    return out


# Photo direction (v1.38.0, METHOD「配图方向」): the judgment half (does the
# picture earn its page, temperature against the tokens, gaze and quiet
# zones) stays in review; what lint can measure is the slot geometry.
# Every photo slot cover-crops from the center (never stretches), so a
# photo's effective resolution is min(iw/slot_w, ih/slot_h) and the crop
# discards 1 - min(ia/sa, sa/ia) of the frame. Floors are P1, not P0:
# a soft or heavily cropped photo is a quality call the author may own,
# unlike a missing file or an unusable license above.
PHOTO_SLOTS = {  # layout -> (slot width in, slot height in), builder geometry
    'cover': (5.333, 7.5),  # variant 'image' right-edge panel only
    'image': (6.3, 4.3),
    'image-full': (13.333, 7.5),
    'statement': (4.35, 4.35),
}
PHOTO_MIN_PPI = 120        # projection floor; ~150 for print/zoom (METHOD)
PHOTO_MAX_CROP = 0.50      # cover-crop discarding over half the frame
PHOTO_MAX_BYTES = 6 * 1024 * 1024  # embedded as-is; the .pptx carries it


def check_photo(tag, proj, img, lay, style, duotone=False):
    """P1 photo-direction checks for one photo slot. SVG is vector and
    exempt; a missing file already drew its P0 in the provenance gate."""
    out = []
    path = proj / img
    if not path.exists() or path.suffix.lower() == '.svg':
        return out
    sw, sh = PHOTO_SLOTS[lay]
    try:
        from PIL import Image as PILImage
        with PILImage.open(path) as im:
            iw, ih = im.size
            try:
                orient = im.getexif().get(274)
            except Exception:
                orient = None
    except Exception:
        return [f"{tag}: photo {img} cannot be read as an image "
                f"(dimensions unknown) — replace it with a readable "
                f"JPEG/PNG; the builder will fail on this file"]
    if orient and orient != 1:
        out.append(f"{tag}: photo {img} carries EXIF orientation {orient} — "
                   f"bake the rotation into the pixels; renderers disagree "
                   f"on EXIF and the duotone path strips it")
        if orient in (5, 6, 7, 8):
            iw, ih = ih, iw  # intended display geometry
    ppi = min(iw / sw, ih / sh)
    if ppi < PHOTO_MIN_PPI:
        out.append(f"{tag}: photo {img} is {iw}x{ih} in a {sw:.1f}x{sh:.1f}in "
                   f"slot = {ppi:.0f} ppi effective (floor {PHOTO_MIN_PPI}; "
                   f"supply at least {int(sw * PHOTO_MIN_PPI + 0.5)}x"
                   f"{int(sh * PHOTO_MIN_PPI + 0.5)}px) — it will soften on "
                   f"projection and in print, see METHOD「配图方向」")
    ia, sa = iw / ih, sw / sh
    discard = 1 - min(ia / sa, sa / ia)
    if discard > PHOTO_MAX_CROP:
        out.append(f"{tag}: photo {img} aspect {ia:.2f} in a {sa:.2f} slot — "
                   f"the center cover-crop discards {discard:.0%} of the "
                   f"frame; pre-crop around the subject or pick a photo "
                   f"closer to the slot aspect")
    size = path.stat().st_size
    if size > PHOTO_MAX_BYTES:
        out.append(f"{tag}: photo {img} is {size / 1048576:.1f} MB and "
                   f"embeds as-is — resize to about twice the slot pixels "
                   f"({int(sw * 240)}x{int(sh * 240)}px is plenty) and save "
                   f"JPEG q80-88; PNG is for transparency and line art")
    if duotone and lum(style['bg']) < lum(style['ink']):
        # duotone maps luminance onto ink->bg; on a dark-ground style ink
        # is the light token, so dark areas render light — a negative.
        out.append(f"{tag}: duotone on a dark-ground style inverts the "
                   f"photo (dark areas map to the light ink token) — drop "
                   f"duotone here or rebuild in a light style, see "
                   f"METHOD「配图方向」")
    return out


def _semantic_form_errors(v, where):
    """P0s for a malformed "semantic" value (deck- or chart-level):
    true (cn 红涨绿跌) / false (opt out) / {"convention": "cn"|"intl"}
    are the only forms — a string like "cn" or an unknown key is a typo
    that would silently not paint, so it gates like annotations do."""
    if v is True or v is False:
        return []
    if isinstance(v, dict):
        out = [f"{where}: semantic has unknown key '{k}' "
               f"(only 'convention' — a typo would silently not paint)"
               for k in sorted(set(v) - {'convention'})]
        c = v.get('convention', 'cn')
        if c not in SEMANTIC_CONVENTIONS:
            out.append(f"{where}: semantic convention {c!r} is not "
                       f"'cn' （红涨绿跌） or 'intl' （绿涨红跌）")
        return out
    return [f"{where}: semantic must be true, false or "
            f"{{\"convention\": \"cn\"|\"intl\"}}, got {v!r}"]


def lint(project, style_name):
    """Gate a project. A bilingual deck (engine/i18n.py) is gated
    edition by edition — slot structure first, then every gate below
    on each resolved language, capacity by effective width — because
    the English edition is a separate deliverable that can overflow,
    drift its numbers, or lose a translation independently. Style and
    brand messages are shared and reported once, unprefixed."""
    proj = Path(project)
    deck = json.loads((proj / 'deck.json').read_text(encoding='utf-8'))
    langs, errs = deck_languages(deck)
    if errs:
        return errs, []
    if not langs:
        return _lint_deck(proj, deck, style_name)
    p0, p1 = validate_slots(deck, langs)
    seen_shared = set()
    for lang in langs:
        e0, e1 = _lint_deck(proj, resolve_lang(deck, lang), style_name,
                            width=True)
        for dst, msgs in ((p0, e0), (p1, e1)):
            for m in msgs:
                if m.startswith(('style ', 'brand.json')):
                    if m not in seen_shared:
                        seen_shared.add(m)
                        dst.append(m)
                else:
                    dst.append(f"[{lang}] {m}")
    return p0, p1


def _lint_deck(proj, deck, style_name, width=False):
    global _WIDTH_MODE
    _WIDTH_MODE = width
    style = json.loads((ROOT / 'styles' / style_name / 'style.json').read_text(encoding='utf-8'))
    facts = {}
    ff = proj / 'facts.json'
    if ff.exists():
        facts = json.loads(ff.read_text(encoding='utf-8'))
    assets = {}
    af = proj / 'assets.json'
    if af.exists():
        assets = json.loads(af.read_text(encoding='utf-8'))
    fact_displays = {v.get('display', '') for v in facts.values()} | set(facts.keys())
    p0, p1 = [], []
    # workbook bindings expand first (engine/data_pipeline.py): a bound
    # chart/table/KPI is then gated exactly like typed numbers — facts
    # provenance, capacity, heat readability all see the resolved values.
    # A binding that cannot resolve is a P0: the page would ship stale
    # or empty numbers.
    p0.extend(resolve_deck(deck, proj))

    # client VI layer (brand.json, engine/brand.py): the gates below run
    # on the EFFECTIVE style (style + brand tokens/fonts) — before
    # v1.31.0 lint never read brand.json, so a brand accent/font sailed
    # past the contrast and font-family gates the builder then shipped.
    # Forbidden colors, logo rules and brand-file typos gate here too.
    try:
        brand = load_brand(proj)
    except Exception as e:
        brand = {}
        p0.append(f"brand.json: unreadable ({e})")
    bp0, bp1 = validate_brand(brand, proj, style, deck)
    p0.extend(bp0)
    p1.extend(bp1)
    style = apply_brand(style, brand)

    # semantic colors (v1.50.0): deck-level "semantic" is the default
    # for every supported chart, chart-level overrides / opts out.
    # Form errors gate here (deck) and per chart (below); two
    # conventions in one deck warn — the reader learns 红涨 or 绿涨
    # once, a mid-deck swap reads as data. The derived pair's contrast
    # is checked once when any chart actually paints it (a brand
    # mid-tone bg is the only way it can fall under 3.0).
    if 'semantic' in deck:
        p0 += _semantic_form_errors(deck['semantic'], 'deck')
    _sem_convs = set()
    for _s in deck.get('slides', []):
        _ch = _s.get('chart') or {}
        _conv = resolve_semantic(_ch, deck)
        if _conv and _ch.get('type', 'bar') in SEMANTIC_TYPES:
            _sem_convs.add(_conv)
    if len(_sem_convs) > 1:
        p1.append("deck: semantic charts mix cn （红涨绿跌） and intl "
                  "（绿涨红跌） conventions — pick one per deck, the "
                  "reader learns the mapping once")
    if _sem_convs:
        for _nm, _hex in zip(('red', 'green'), semantic_pair(style)):
            for _gname, _g in (('bg', style['bg']),
                               ('surface', style.get('surface', style['bg']))):
                _cr = contrast(_hex, _g)
                if _cr < 3.0:
                    p1.append(f"style {style_name}: semantic {_nm} "
                              f"#{_hex} contrast {_cr:.2f} < 3.0 on "
                              f"{_gname} — the up/down marks would "
                              f"wash out (brand mid-tone ground?)")

    # style-level gates (on the effective style when brand.json present)
    fonts = {style.get('title_font'), style.get('body_font'), style.get('display_font')}
    fonts.discard(None)
    if len(fonts) > 3:
        p0.append(f"style {style_name}: {len(fonts)} font families > 3")
    cr = contrast(style['ink'], style['bg'])
    if cr < 4.5:
        p0.append(f"style {style_name}: ink/bg contrast {cr:.2f} < 4.5")
    cra = contrast(style['accent'], style['bg'])
    if cra < 3.0:
        p1.append(f"style {style_name}: accent/bg contrast {cra:.2f} < 3.0 (large text only)")
    crm = contrast(style['muted'], style['bg'])
    if crm < 4.5:  # muted carries footers/captions/sources — small text, full floor
        p1.append(f"style {style_name}: muted/bg contrast {crm:.2f} < 4.5 "
                  f"(muted is small text: footer, caption, source)")
    crs = contrast(style['ink'], style.get('surface', style['bg']))
    if crs < 4.5:  # surface hosts body text on "tone": "surface" pages
        p1.append(f"style {style_name}: ink/surface contrast {crs:.2f} < 4.5 "
                  f"(surface pages carry body text)")
    # dark-style elevation ladder (v1.36.0): a dark ground (bg luminance
    # < 0.20, the same line brand.py uses for reversed logos) must carry
    # surface2, one rung above surface, so panels on a surface page step
    # up instead of falling back to bg. surface2 hosts ink body text
    # (takeaway, table rows) and accent labels (story row, monogram),
    # never muted small text — muted stays on bg/surface, where its own
    # gate above already applies. Light styles define no surface2.
    if lum(style['bg']) < 0.20 and not style.get('surface2'):
        p1.append(f"style {style_name}: dark style has no surface2 "
                  f"elevation step — panels on surface/appendix pages "
                  f"fall back to bg; add surface2 one rung above surface")
    if style.get('surface2'):
        s2 = style['surface2']
        cr2 = contrast(style['ink'], s2)
        if cr2 < 4.5:
            p1.append(f"style {style_name}: ink/surface2 contrast "
                      f"{cr2:.2f} < 4.5 (surface2 panels carry body text)")
        cra2 = contrast(style['accent'], s2)
        if cra2 < 3.0:
            p1.append(f"style {style_name}: accent/surface2 contrast "
                      f"{cra2:.2f} < 3.0 (story labels sit on surface2)")
        if lum(style['bg']) < 0.20 and not (
                lum(style['bg']) < lum(style.get('surface', style['bg']))
                < lum(s2)):
            p1.append(f"style {style_name}: elevation ladder not monotonic "
                      f"— need bg < surface < surface2 in luminance, got "
                      f"{style['bg']} / {style.get('surface')} / {s2}")

    prev_lay = None
    content_lays = []
    tilted = []
    # appendix numbering (A-1, A-2… in deck order) — the same rule as the
    # builder: the divider (layout 'appendix') carries no label and is
    # not counted; see_appendix targets are checked against these labels
    appendix_labels = {}
    _n = 0
    for _i, _s in enumerate(deck.get('slides', [])):
        if _s.get('appendix') and _s.get('layout') != 'appendix':
            _n += 1
            appendix_labels[_i] = f"A-{_n}"
    # internal navigation (v1.47.0): agenda targets and appendix links
    # resolve through nav_targets — the same function the builder links
    # with, so a target lint accepts is a link that lands
    _nav, _nav0, _nav1 = nav_targets(deck)
    p0 += _nav0
    p1 += _nav1
    n_exec_summary = 0
    n_appendix_dividers = 0
    for idx, s in enumerate(deck.get('slides', []), 1):
        lay = s.get('layout', 'bullets')
        is_app = (idx - 1) in appendix_labels  # an appendix content page
        is_app_divider = lay == 'appendix'
        if lay not in ('cover', 'section', 'agenda', 'closing', 'image-full') \
                and not is_app and not is_app_divider:
            content_lays.append(lay)
        if prev_lay is not None and lay == prev_lay and lay != 'section' \
                and not is_app and not is_app_divider \
                and prev_lay not in ('appendix',) \
                and (idx - 2) not in appendix_labels:
            # backup pages repeat layouts by design (a run of tables is a
            # ledger, not monotony); the body rhythm rule skips them
            p1.append(f"slide {idx} ({lay}): same layout as previous slide — "
                      f"monotone rhythm reads as AI-templated; vary the layout")
        prev_lay = lay
        tag = f"slide {idx} ({lay})"
        cap0 = CAPACITY.get(lay)
        if cap0 is None:
            p0.append(f"{tag}: unknown layout")
            continue
        cap = dict(cap0)
        if is_app and lay in APPENDIX_CAPACITY:
            cap.update(APPENDIX_CAPACITY[lay])
        # layout variants (v1.43.0): cover/section/agenda compositions.
        # The variant changes composition only — never the style ground —
        # so break conditions hold; capacity follows the composition
        # (giant type holds fewer characters/items). Unknown values and
        # variants on other layouts are P0: a typo must not silently
        # render the default composition.
        variant = s.get('variant')
        VARIANTS = {'cover': ('giant', 'quiet', 'image'),
                    'section': ('giant', 'quiet'),
                    'agenda': ('columns', 'giant')}
        if variant is not None:
            if lay not in VARIANTS:
                p0.append(f"{tag}: variant '{variant}' — variants exist "
                          f"only on cover/section/agenda")
            elif variant not in VARIANTS[lay]:
                p0.append(f"{tag}: unknown variant '{variant}' for {lay} "
                          f"(allowed: {'/'.join(VARIANTS[lay])})")
            elif lay == 'cover' and variant == 'giant':
                cap['title'] = 24
            elif lay == 'section' and variant == 'giant':
                cap['title'] = 20
            elif lay == 'agenda' and variant == 'giant':
                cap['items'] = 4
        if lay == 'cover':
            if variant == 'image' and not s.get('image'):
                p0.append(f"{tag}: cover variant 'image' needs an 'image' "
                          f"file for the right-edge photo panel")
            if variant != 'image' and s.get('image'):
                p0.append(f"{tag}: cover carries an 'image' but variant is "
                          f"not 'image' — the photo would be silently "
                          f"dropped; set \"variant\": \"image\"")
            if s.get('duotone') and variant != 'image':
                p0.append(f"{tag}: duotone only applies to the cover "
                          f"'image' variant panel")
        if lay == 'agenda' and variant in ('columns', 'giant'):
            if any(isinstance(t, dict) and t.get('icon')
                   for t in s.get('items', [])):
                p0.append(f"{tag}: agenda icons render only in the default "
                          f"variant — drop the icons or the "
                          f"'{variant}' variant")
            if variant == 'columns' and len(s.get('items', [])) < 4:
                p1.append(f"{tag}: agenda 'columns' with "
                          f"{len(s.get('items', []))} items reads sparse — "
                          f"columns earn their place at 5-7 items; use the "
                          f"default or 'giant' variant")
        if lay in ('data', 'funnel') and s.get('chart', {}).get('data_file'):
            try:
                cats, sers = load_chart_csv(proj / s['chart']['data_file'])
                s = dict(s, chart=dict(s['chart'], categories=cats, series=sers))
            except Exception as e:
                p0.append(f"{tag}: data_file unreadable ({e})")
        title = s.get('title', '')
        if 'title' in cap and clen(title) > cap['title']:
            p0.append(f"{tag}: title {clen(title)} chars > capacity {cap['title']}")
        if width:
            # Bilingual completeness: fields whose CAPACITY entry the
            # monolingual gates never enforced (agenda item, two-col
            # bullet, table cell, KPI label) are exactly where a long
            # English rendering overflows first, so the bilingual
            # editions enforce them by effective width. Monolingual
            # decks keep their existing gates untouched.
            def _cap_text(val, capv, what):
                if isinstance(val, str) and clen(val) > capv:
                    p0.append(f"{tag}: {what} {clen(val)} width > "
                              f"capacity {capv}: {val[:24]}…")
            if lay == 'agenda':
                for it in s.get('items', []):
                    _cap_text(it.get('text') if isinstance(it, dict) else it,
                              cap['item'], 'agenda item')
            if lay == 'two-col':
                for col in s.get('columns', []):
                    for b in col.get('bullets', []):
                        _cap_text(b.get('text') if isinstance(b, dict) else b,
                                  cap['bullet'], 'column bullet')
                        if isinstance(b, dict):
                            _cap_text(b.get('detail'), 90, 'column detail')
            if lay == 'table':
                t = s.get('table', {})
                for h in t.get('headers', []):
                    _cap_text(h, cap['cell'], 'table header')
                for row in t.get('rows', []):
                    for cell in row:
                        _cap_text(cell, cap['cell'], 'table cell')
            if lay == 'kpi':
                for k in s.get('kpis', []):
                    _cap_text(k.get('label'), cap['label'], 'KPI label')
        if lay in ('bullets', 'image'):
            bs = s.get('bullets', [])
            if clen(bs) > cap['bullets']:
                p0.append(f"{tag}: {len(bs)} bullets > capacity {cap['bullets']}")
            for b in bs:
                t = b['text'] if isinstance(b, dict) else b
                if clen(t) > cap['bullet']:
                    p0.append(f"{tag}: bullet {clen(t)} chars > capacity {cap['bullet']}: {t[:20]}…")
                d = b.get('detail', '') if isinstance(b, dict) else ''
                if 'detail' in cap and clen(d) > cap['detail']:
                    p0.append(f"{tag}: detail {clen(d)} chars > capacity {cap['detail']}")
        if lay == 'two-col':
            for col in s.get('columns', []):
                if clen(col.get('bullets', [])) > cap['bullets_per_col']:
                    p0.append(f"{tag}: column bullets > {cap['bullets_per_col']}")
        if lay == 'matrix':
            # matrix: exactly 4 quadrants (TL/TR/BL/BR), each a short
            # headed list — 3-5 items, one line each; the grid is open
            # composition, so density is the only thing that can break it
            quads = s.get('quadrants', [])
            if len(quads) != 4:
                p0.append(f"{tag}: matrix takes exactly 4 quadrants, got {len(quads)}")
            for qi, q in enumerate(quads):
                if clen(q.get('label', '')) > cap['label']:
                    p0.append(f"{tag}: quadrant {qi} label "
                              f"{clen(q.get('label', ''))} chars > capacity {cap['label']}")
                items = q.get('items', [])
                if clen(items) > cap['items']:
                    p0.append(f"{tag}: quadrant {qi} has {len(items)} items > "
                              f"capacity {cap['items']} — a quadrant is a short list, not prose")
                for it in items:
                    t = it['text'] if isinstance(it, dict) else it
                    if clen(t) > cap['item']:
                        p0.append(f"{tag}: quadrant {qi} item {clen(t)} chars > "
                                  f"capacity {cap['item']}: {t[:20]}…")
                if not items:
                    p1.append(f"{tag}: quadrant {qi} ({q.get('label', '')}) is empty — "
                              f"an empty quadrant reads as unfinished")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int) and 0 <= hl < 4):
                p0.append(f"{tag}: matrix highlight {hl} outside the 4 quadrants")
            for ax in ('x_axis', 'y_axis'):
                for k, v in (s.get(ax) or {}).items():
                    if clen(v) > cap['axis']:
                        p0.append(f"{tag}: {ax}.{k} {clen(v)} chars > capacity {cap['axis']}")
        if lay == 'timeline':
            # timeline: 3-6 milestones on one rail — fewer is a bullets
            # page, more is a table or two phases; each milestone is the
            # same three lines (date / title / one line of detail), and
            # a milestone without a date is a step, not a point in time
            ms = s.get('milestones', [])
            if not 3 <= len(ms) <= cap['milestones']:
                p0.append(f"{tag}: timeline takes 3-6 milestones, got {len(ms)} — "
                          f"fewer is a bullets page, more is a table or "
                          f"one timeline per phase")
            for mi, m in enumerate(ms):
                if clen(m.get('date', '')) > cap['date']:
                    p0.append(f"{tag}: milestone {mi} date "
                              f"{clen(m.get('date', ''))} chars > capacity {cap['date']}")
                if clen(m.get('title', '')) > cap['label']:
                    p0.append(f"{tag}: milestone {mi} title "
                              f"{clen(m.get('title', ''))} chars > capacity {cap['label']}")
                if clen(m.get('desc', '')) > cap['desc']:
                    p0.append(f"{tag}: milestone {mi} desc "
                              f"{clen(m.get('desc', ''))} chars > capacity {cap['desc']}: "
                              f"{m.get('desc', '')[:20]}…")
                if not m.get('date'):
                    p1.append(f"{tag}: milestone {mi} has no date — a milestone "
                              f"without a date is a step, not a point in time")
                if not m.get('title'):
                    p1.append(f"{tag}: milestone {mi} has no title — a date alone "
                              f"is not a milestone")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                       and 0 <= hl < len(ms)):
                p0.append(f"{tag}: timeline highlight {hl} outside the milestones")
        if lay == 'gantt':
            # gantt: tasks as bars on a true time scale — the plan page.
            # 3-8 tasks (more is a sub-plan or one gantt per phase);
            # dates are ISO YYYY-MM-DD, a task with start == end is a
            # milestone diamond, the range (when given) must cover every
            # task, dependencies are finish-to-start (a successor that
            # starts before its predecessor ends makes the elbow run
            # backwards), and the today line only draws inside the range
            ts = s.get('tasks', [])
            if not 3 <= len(ts) <= cap['tasks']:
                p0.append(f"{tag}: gantt takes 3-8 tasks, got {len(ts)} — "
                          f"fewer is a bullets page, more is a sub-plan or "
                          f"one gantt per phase")
            starts, ends = [], []
            for ti, t in enumerate(ts):
                if clen(t.get('name', '')) > cap['name']:
                    p0.append(f"{tag}: task {ti} name "
                              f"{clen(t.get('name', ''))} chars > capacity {cap['name']}")
                sd, ed = _parse_date(t.get('start')), _parse_date(t.get('end'))
                if sd is None:
                    p0.append(f"{tag}: task {ti} start {t.get('start')!r} is not "
                              f"a YYYY-MM-DD date")
                if ed is None:
                    p0.append(f"{tag}: task {ti} end {t.get('end')!r} is not "
                              f"a YYYY-MM-DD date")
                if sd is not None and ed is not None and sd > ed:
                    p0.append(f"{tag}: task {ti} ends {t.get('end')} before it "
                              f"starts {t.get('start')} — a bar cannot run backwards")
                starts.append(sd)
                ends.append(ed)
            rng = s.get('range') or {}
            r0 = r1 = None
            if rng:
                r0, r1 = _parse_date(rng.get('start')), _parse_date(rng.get('end'))
                if r0 is None:
                    p0.append(f"{tag}: range start {rng.get('start')!r} is not "
                              f"a YYYY-MM-DD date")
                if r1 is None:
                    p0.append(f"{tag}: range end {rng.get('end')!r} is not "
                              f"a YYYY-MM-DD date")
                if r0 is not None and r1 is not None and r0 > r1:
                    p0.append(f"{tag}: range ends {rng.get('end')} before it "
                              f"starts {rng.get('start')}")
                if r0 is not None and r1 is not None:
                    for ti, (sd, ed) in enumerate(zip(starts, ends)):
                        if sd is not None and sd < r0:
                            p0.append(f"{tag}: task {ti} starts {sd} "
                                      f"before the range starts {rng.get('start')} — "
                                      f"the bar would fall off the chart")
                        if ed is not None and ed > r1:
                            p0.append(f"{tag}: task {ti} ends {ed} after the "
                                      f"range ends {rng.get('end')} — the bar "
                                      f"would fall off the chart")
            else:
                ok_s = [d for d in starts if d is not None]
                ok_e = [d for d in ends if d is not None]
                if ok_s and ok_e:
                    r0 = date(min(ok_s).year, min(ok_s).month, 1)
                    r1 = date(max(ok_e).year, max(ok_e).month, 1)
                    r1 = date(r1.year + (r1.month == 12), r1.month % 12 + 1, 1) \
                        - timedelta(days=1)
            for di, dep in enumerate(s.get('dependencies', []) or []):
                fi, ti = dep.get('from'), dep.get('to')
                if (not isinstance(fi, int) or isinstance(fi, bool)
                        or not isinstance(ti, int) or isinstance(ti, bool)
                        or not (0 <= fi < len(ts) and 0 <= ti < len(ts))):
                    p0.append(f"{tag}: dependency {di} references tasks "
                              f"outside 0-{len(ts) - 1}: {dep}")
                    continue
                if fi == ti:
                    p0.append(f"{tag}: dependency {di} links task {fi} to "
                              f"itself — a task cannot depend on itself")
                elif (starts[fi] is not None and ends[fi] is not None
                        and starts[ti] is not None and starts[ti] < ends[fi]):
                    p1.append(f"{tag}: dependency {fi} → {ti} overlaps: "
                              f"'{ts[ti].get('name', '')}' starts before "
                              f"'{ts[fi].get('name', '')}' ends — the elbow "
                              f"would run backwards; resequence or drop the link")
            today = s.get('today')
            if today is not None:
                td = _parse_date(today)
                if td is None:
                    p0.append(f"{tag}: today {today!r} is not a YYYY-MM-DD date")
                elif r0 is not None and r1 is not None and not (r0 <= td <= r1):
                    p1.append(f"{tag}: today {today} is outside the plan range "
                              f"{r0} – {r1} — the today line is not drawn")
            if r0 is not None and r1 is not None:
                months = (r1.year - r0.year) * 12 + (r1.month - r0.month) + 1
                if months > 14:
                    p1.append(f"{tag}: range spans {months} months — month "
                              f"labels crowd past ~14 months; split into one "
                              f"gantt per year or phase")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                       and 0 <= hl < len(ts)):
                p0.append(f"{tag}: gantt highlight {hl} outside the tasks")
        if lay == 'before-after':
            # before-after: one thing at two moments — both sides are
            # required (a missing side is not a warning, the page does
            # not exist without it); each side is a short headed list,
            # and the delta is a short change marker on the divider,
            # not a third column. highlight is a side index (0 = before,
            # 1 = after, default after) — the story side keeps the accent
            for side in ('before', 'after'):
                sd = s.get(side)
                if not sd:
                    p0.append(f"{tag}: before-after needs both a before and "
                              f"an after side, missing '{side}' — one side "
                              f"is a bullets page, not a comparison")
                    continue
                if clen(sd.get('label', '')) > cap['label']:
                    p0.append(f"{tag}: {side} label "
                              f"{clen(sd.get('label', ''))} chars > capacity {cap['label']}")
                items = sd.get('items', [])
                if not items:
                    p0.append(f"{tag}: {side} side is empty — a comparison "
                              f"with nothing on one side says nothing")
                if clen(items) > cap['items']:
                    p0.append(f"{tag}: {side} side has {len(items)} items > "
                              f"capacity {cap['items']} — a side is a short "
                              f"list, not prose")
                for it in items:
                    t = it['text'] if isinstance(it, dict) else it
                    if clen(t) > cap['item']:
                        p0.append(f"{tag}: {side} item {clen(t)} chars > "
                                  f"capacity {cap['item']}: {t[:20]}…")
                if not sd.get('label'):
                    p1.append(f"{tag}: {side} side has no label — the two "
                              f"sides need names or the reader cannot tell "
                              f"which is which")
            delta = s.get('delta')
            if delta is not None and clen(str(delta)) > cap['delta']:
                p0.append(f"{tag}: delta {clen(str(delta))} chars > capacity "
                          f"{cap['delta']} — the change marker sits on a "
                          f"hairline; keep it short (a number or an arrow)")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                       and 0 <= hl <= 1):
                p0.append(f"{tag}: before-after highlight {hl} outside 0-1 "
                          f"(0 = before, 1 = after)")
        if lay == 'org':
            # org / team: a roster with reporting lines — 2-5 groups
            # (one group is a bullets page, six columns of names is a
            # table or two pages), each group a label + a leader + up to
            # 5 members on one line each (name · role); the root is
            # optional (without one the columns are a team page).
            # Photos live on the root and the leaders only — members are
            # roster lines, and a photo the builder would silently drop
            # is a P0, not a shrug. Photo files go through the same
            # assets.json provenance gate as slide images (below).
            groups = s.get('groups', [])
            if not 2 <= len(groups) <= cap['groups']:
                p0.append(f"{tag}: org takes 2-{cap['groups']} groups, got "
                          f"{len(groups)} — one group is a bullets page, "
                          f"more is a table or one org page per division")

            def _person(p, who, name_cap, role_cap):
                if not isinstance(p, dict) or not p.get('name'):
                    p0.append(f"{tag}: {who} has no name — an org node "
                              f"without a name is a box in a diagram, "
                              f"use figure for structure")
                    return
                if clen(str(p['name'])) > name_cap:
                    p0.append(f"{tag}: {who} name {len(str(p['name']))} "
                              f"chars > capacity {name_cap}")
                if clen(str(p.get('role', ''))) > role_cap:
                    p0.append(f"{tag}: {who} role "
                              f"{clen(str(p.get('role', '')))} chars > "
                              f"capacity {role_cap}")
                if not p.get('role'):
                    p1.append(f"{tag}: {who} ({p.get('name', '')}) has no "
                              f"role — a name alone does not say what "
                              f"this person owns")
            if s.get('root') is not None:
                _person(s['root'], 'root', cap['root_name'],
                        cap['root_role'])
            for gi, g in enumerate(groups):
                if clen(str(g.get('label', ''))) > cap['label']:
                    p0.append(f"{tag}: group {gi} label "
                              f"{clen(str(g.get('label', '')))} chars > "
                              f"capacity {cap['label']}")
                if not g.get('label'):
                    p1.append(f"{tag}: group {gi} has no label — the "
                              f"column needs its department/direction "
                              f"name, the leader's role is not it")
                if not g.get('leader'):
                    p0.append(f"{tag}: group {gi} "
                              f"({g.get('label', '')}) has no leader — "
                              f"a group without a face is a list, not "
                              f"an org column")
                else:
                    _person(g['leader'], f"group {gi} leader",
                            cap['name'], cap['role'])
                members = g.get('members', [])
                if clen(members) > cap['members']:
                    p0.append(f"{tag}: group {gi} has {len(members)} "
                              f"members > capacity {cap['members']} — "
                              f"past five the roster is a table or an "
                              f"appendix page")
                for mi, m in enumerate(members):
                    m = {'name': m} if isinstance(m, str) else m
                    _person(m, f"group {gi} member {mi}",
                            cap['member_name'], cap['member_role'])
                    if isinstance(m, dict) and m.get('photo'):
                        p0.append(f"{tag}: group {gi} member {mi} carries "
                                  f"a photo — photos live on the root "
                                  f"and group leaders, members are "
                                  f"roster lines (all-photo team = one "
                                  f"group per person, no members)")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int)
                                       and not isinstance(hl, bool)
                                       and 0 <= hl < len(groups)):
                p0.append(f"{tag}: org highlight {hl} outside the groups")
        if lay == 'logo-wall':
            # logo wall: 4-12 clients/partners, every entry named (the
            # name is the alt text and the wordmark fallback), image
            # optional per entry. The builder recolors every logo to
            # one token, so brand colors are not a gate concern; what
            # is: a wall half real logos half typed names reads
            # unfinished (P1), and logo files go through the same
            # assets.json provenance gate as slide images (below).
            logos = [({'name': e} if isinstance(e, str) else e)
                     for e in s.get('logos', [])]
            if not 4 <= len(logos) <= cap['logos']:
                p0.append(f"{tag}: logo-wall takes 4-{cap['logos']} logos, "
                          f"got {len(logos)} — fewer is a mention in the "
                          f"title or bullets, more is a directory page "
                          f"or two walls")
            seen = set()
            for li, e in enumerate(logos):
                if not isinstance(e, dict) or not e.get('name'):
                    p0.append(f"{tag}: logo {li} has no name — the name "
                              f"is the alt text and the wordmark when "
                              f"no image file exists")
                    continue
                if clen(str(e['name'])) > cap['name']:
                    p0.append(f"{tag}: logo {li} name "
                              f"{clen(str(e['name']))} chars > capacity "
                              f"{cap['name']}")
                if clen(str(e.get('note', ''))) > cap['note']:
                    p0.append(f"{tag}: logo {li} note "
                              f"{clen(str(e.get('note', '')))} chars > "
                              f"capacity {cap['note']} — the note is "
                              f"one short line (industry / since when)")
                if e['name'] in seen:
                    p1.append(f"{tag}: logo '{e['name']}' appears twice "
                              f"— the same client twice pads the wall")
                seen.add(e['name'])
                img = e.get('image')
                if img and Path(str(img)).suffix.lower() not in (
                        '.png', '.jpg', '.jpeg', '.svg', '.webp'):
                    p0.append(f"{tag}: logo {li} image '{img}' is not "
                              f"png/jpg/svg/webp — the mono treatment "
                              f"reads those; convert the file first")
            with_img = sum(1 for e in logos
                           if isinstance(e, dict) and e.get('image'))
            if 0 < with_img < len(logos):
                p1.append(f"{tag}: {with_img} of {len(logos)} logos have "
                          f"image files, the rest render as typed "
                          f"wordmarks — a mixed wall reads unfinished; "
                          f"find the missing files or go all-wordmark")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int)
                                       and not isinstance(hl, bool)
                                       and 0 <= hl < len(logos)):
                p0.append(f"{tag}: logo-wall highlight {hl} outside "
                          f"the logos")
        if lay == 'agenda' and len(s.get('items', [])) > cap['items']:
            p0.append(f"{tag}: agenda items > {cap['items']}")
        if lay in ('data', 'funnel'):
            ch = s.get('chart', {})
            if 'semantic' in ch:
                p0 += _semantic_form_errors(ch['semantic'], tag)
            _sem = resolve_semantic(ch, deck)
            if _sem:
                _ct = ch.get('type', 'bar')
                if 'semantic' in ch and ch['semantic'] is not False \
                        and _ct not in SEMANTIC_TYPES:
                    p0.append(f"{tag}: semantic colors are not supported "
                              f"on '{_ct}' charts — sign/direction is "
                              f"the meaning only on waterfall/dumbbell/"
                              f"slope/lollipop/bar/hbar (combo bars are "
                              f"levels, line/composition/donut/waffle/"
                              f"scatter/funnel colors carry identity, "
                              f"not sign); drop semantic or change type")
                elif _ct in ('bar', 'hbar', 'column'):
                    if len(ch.get('series', [])) != 1:
                        p0.append(f"{tag}: semantic bar takes exactly 1 "
                                  f"series, got {len(ch.get('series', []))}"
                                  f" — sign color would erase series "
                                  f"identity; split the series or opt "
                                  f"out with \"semantic\": false")
                    if ch.get('highlight') is not None:
                        p0.append(f"{tag}: semantic bar cannot take "
                                  f"highlight — highlight is series-level "
                                  f"on native charts and there is one "
                                  f"series; mark the story in the title/"
                                  f"side, or use waterfall/dumbbell/"
                                  f"slope/lollipop where highlight marks "
                                  f"an entity")
                    _vals = [v for v in (ch.get('series') or [{}])[0]
                             .get('values', [])
                             if isinstance(v, (int, float))
                             and not isinstance(v, bool)]
                    if _vals and not (any(v > 0 for v in _vals)
                                      and any(v < 0 for v in _vals)):
                        p1.append(f"{tag}: semantic bar but every value "
                                  f"has the same sign — levels are not "
                                  f"changes; semantic colors belong on "
                                  f"signed deltas （同比增减）, otherwise "
                                  f"drop semantic")
                elif _ct == 'lollipop':
                    _vals = [v for v in (ch.get('series') or [{}])[0]
                             .get('values', [])
                             if isinstance(v, (int, float))
                             and not isinstance(v, bool)]
                    if _vals and not (any(v > 0 for v in _vals)
                                      and any(v < 0 for v in _vals)):
                        p1.append(f"{tag}: semantic lollipop but every "
                                  f"value has the same sign — levels are "
                                  f"not changes; semantic colors belong "
                                  f"on signed deltas （同比增减）, "
                                  f"otherwise drop semantic")
            if ch.get('annotations') is not None:
                # annotation layer (v1.40.0): band / bracket / callout —
                # the pointing commentary beyond direct labels. Only on
                # the categorical-x charts whose geometry the engine
                # owns (bar/line/combo/waterfall); at most 3 per chart,
                # at most 2 callouts, bands and brackets never overlap
                # (two tints / two bracket rows read as a second chart),
                # accent only via one "story" annotation. Text caps
                # keep commentary a phrase, not a paragraph — the
                # explanation belongs in side/takeaway. Numbers in
                # annotation text are claims: the provenance probe
                # below already sees them.
                anns = ch['annotations']
                ctype = ch.get('type', 'bar')
                ncats = len(ch.get('categories', []))
                if ctype not in ('bar', 'column', 'line', 'combo',
                                 'waterfall'):
                    p0.append(f"{tag}: annotations are not supported on "
                              f"'{ctype}' charts — band/bracket/callout "
                              f"need a categorical x axis (bar/line/"
                              f"combo/waterfall); put the commentary in "
                              f"side/takeaway instead")
                if not isinstance(anns, list) or not anns:
                    p0.append(f"{tag}: annotations must be a non-empty list")
                    anns = []
                if len(anns) > 3:
                    p0.append(f"{tag}: {len(anns)} annotations > 3 — one "
                              f"chart, one message; keep the pointing "
                              f"that earns its place")
                spans = {'band': [], 'bracket': []}
                n_callout = n_story = 0
                for ai, a in enumerate(anns):
                    if not isinstance(a, dict):
                        p0.append(f"{tag}: annotation {ai} is not an object")
                        continue
                    kind = a.get('kind')
                    if kind not in ('band', 'bracket', 'callout'):
                        p0.append(f"{tag}: annotation {ai} kind {kind!r} "
                                  f"is not band/bracket/callout")
                        continue
                    allowed = {'kind', 'text', 'story'} | (
                        {'at'} if kind == 'callout' else {'from', 'to'})
                    for k in sorted(set(a) - allowed):
                        p0.append(f"{tag}: annotation {ai} has unknown "
                                  f"key '{k}' (a typo would silently "
                                  f"not draw)")
                    text = a.get('text')
                    cap_text = 20 if kind == 'callout' else 12
                    if not isinstance(text, str) or not text.strip():
                        p0.append(f"{tag}: annotation {ai} ({kind}) needs "
                                  f"text — an unlabelled band/bracket/"
                                  f"leader points at nothing")
                    elif clen(text) > cap_text:
                        p0.append(f"{tag}: annotation {ai} ({kind}) text "
                                  f"{clen(text)} chars > {cap_text} — "
                                  f"commentary is a phrase; the sentence "
                                  f"belongs in side/takeaway")
                    if 'story' in a and not isinstance(a['story'], bool):
                        p0.append(f"{tag}: annotation {ai} story must be "
                                  f"true/false")
                    elif a.get('story'):
                        n_story += 1

                    def _idx(v):
                        return isinstance(v, int) and not isinstance(v, bool)
                    if kind == 'callout':
                        n_callout += 1
                        at = a.get('at')
                        if not _idx(at) or not 0 <= at < ncats:
                            p0.append(f"{tag}: annotation {ai} callout at "
                                      f"{at!r} outside the categories "
                                      f"(0-{ncats - 1})")
                    else:
                        i, j = a.get('from'), a.get('to')
                        if not _idx(i) or not _idx(j) or \
                                not 0 <= i <= j < ncats:
                            p0.append(f"{tag}: annotation {ai} {kind} "
                                      f"from {i!r} to {j!r} is not a "
                                      f"valid category span (0-{ncats - 1}, "
                                      f"from <= to)")
                        else:
                            if kind == 'bracket' and i == j:
                                p0.append(f"{tag}: annotation {ai} bracket "
                                          f"covers one category — a "
                                          f"bracket groups a span; point "
                                          f"at one category with a callout")
                            for (pi, pj) in spans[kind]:
                                if i <= pj and pi <= j:
                                    p0.append(f"{tag}: {kind} annotations "
                                              f"overlap ({pi}-{pj} and "
                                              f"{i}-{j}) — overlapping "
                                              f"{kind}s read as a second "
                                              f"chart; merge or drop one")
                            spans[kind].append((i, j))
                if n_callout > 2:
                    p0.append(f"{tag}: {n_callout} callouts > 2 — leaders "
                              f"everywhere is a diagram, not a chart; "
                              f"keep the two points that carry the story")
                if n_story > 1:
                    p1.append(f"{tag}: {n_story} story annotations — "
                              f"accent marks one story; the rest stay "
                              f"muted or the accent stops meaning "
                              f"anything")
            if ch.get('type') == 'waffle':
                # waffle: one whole drawn as 100 cells — its own discipline:
                # exactly 1 series, 1-5 categories, whole-number percents,
                # parts summing to exactly 100 (a single category is a rate
                # against the gray remainder, not a share)
                sers = ch.get('series', [])
                cats = ch.get('categories', [])
                if len(sers) != 1:
                    p0.append(f"{tag}: waffle takes exactly 1 series, got {len(sers)}")
                else:
                    vals = sers[0].get('values', [])
                    if len(cats) > 5:
                        p0.append(f"{tag}: waffle categories > 5 — 6 份以上的构成用柱状图")
                    if len(cats) != len(vals):
                        p0.append(f"{tag}: waffle categories ({len(cats)}) and values "
                                  f"({len(vals)}) do not match")
                    nums_ok = True
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: waffle value {v!r} is not a number")
                            nums_ok = False
                        elif v != int(v):
                            p0.append(f"{tag}: waffle value {v} is not a whole percent "
                                      f"(one cell = 1%)")
                            nums_ok = False
                        elif v < 1 or v > 100:
                            p0.append(f"{tag}: waffle value {v} outside 1-100")
                            nums_ok = False
                    if len(cats) >= 2 and len(cats) == len(vals) and nums_ok \
                            and abs(sum(vals) - 100) > 0.001:
                        p0.append(f"{tag}: waffle shares sum to {sum(vals):g}, not 100 — "
                                  f"a waffle is one whole of 100%")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: waffle highlight {hl} outside the categories")
            elif ch.get('type') == 'dumbbell':
                # dumbbell: one before/after pair per entity — its own
                # discipline: categories are exactly the two time points
                # (more is a slope's job, one is a snapshot), series are
                # the entities (<=8 lanes before the pairs stop reading),
                # every series must be exactly one pair of numbers, and
                # highlight is a series index (the same meaning as on the
                # native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(cats) != 2:
                    p0.append(f"{tag}: dumbbell takes exactly 2 time points "
                              f"(before/after), got {len(cats)} — one pair is "
                              f"the whole chart; a longer run is a slope or "
                              f"line chart")
                if not 1 <= len(sers) <= 8:
                    p0.append(f"{tag}: dumbbell takes 1-8 entities, got {len(sers)} — "
                              f"past 8 lanes the pairs stop reading; keep the "
                              f"movers or switch charts")
                for si, ser in enumerate(sers):
                    vals = ser.get('values', [])
                    if len(vals) != 2:
                        p0.append(f"{tag}: dumbbell series {si} ('{ser.get('name', '')}') "
                                  f"has {len(vals)} values for 2 time points")
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: dumbbell value {v!r} is not a number")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(sers)):
                    p0.append(f"{tag}: dumbbell highlight {hl} outside the series")
            elif ch.get('type') == 'waterfall':
                # waterfall: a start total bridged to an end total by signed
                # steps — its own discipline: exactly 1 series, 3-8 steps
                # (start + changes + end; fewer is a bar chart, more is a
                # table), every value a number, every middle step non-zero
                # (a zero step draws nothing), and the books must balance:
                # end == start + sum(changes), or the bridge lies.
                # highlight is a step index (the same meaning as on the
                # native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(sers) != 1:
                    p0.append(f"{tag}: waterfall takes exactly 1 series, got {len(sers)}")
                else:
                    vals = sers[0].get('values', [])
                    if not 3 <= len(cats) <= 8:
                        p0.append(f"{tag}: waterfall takes 3-8 steps, got {len(cats)} — "
                                  f"fewer is a bar chart, more is a table")
                    if len(cats) != len(vals):
                        p0.append(f"{tag}: waterfall steps ({len(cats)}) and values "
                                  f"({len(vals)}) do not match")
                    nums_ok = True
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: waterfall value {v!r} is not a number")
                            nums_ok = False
                    if len(cats) >= 3 and len(cats) == len(vals) and nums_ok:
                        for v in vals[1:-1]:
                            if v == 0:
                                p0.append(f"{tag}: waterfall step of 0 draws nothing — "
                                          f"drop it or use a bar chart")
                        if abs(vals[-1] - (vals[0] + sum(vals[1:-1]))) > 0.001:
                            p0.append(f"{tag}: waterfall does not reconcile: end "
                                      f"{vals[-1]:g} != start {vals[0]:g} + changes "
                                      f"{sum(vals[1:-1]):g} — the bridge must balance")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: waterfall highlight {hl} outside the steps")
            elif ch.get('type') == 'composition':
                # composition: one bar per group, each bar one whole of
                # 100% — its own discipline: categories are the parts
                # (2-5; more is a table), series are the groups (1-3
                # rows; more is a table), every row's shares are
                # percents summing to exactly 100, no zero part (it
                # draws nothing) and no 100 part (a whole bar is not a
                # composition), and highlight is a part index (the same
                # meaning as on the native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if not 2 <= len(cats) <= 5:
                    p0.append(f"{tag}: composition takes 2-5 parts, got {len(cats)} — "
                              f"one part is not a composition, 6+ is a table")
                if not 1 <= len(sers) <= 3:
                    p0.append(f"{tag}: composition takes 1-3 groups (rows), got "
                              f"{len(sers)} — more rows is a table")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 12:
                        p0.append(f"{tag}: composition part {ci} name "
                                  f"{clen(str(c))} chars > 12 — a part name "
                                  f"must fit its in-bar label and the legend")
                for si, ser in enumerate(sers):
                    if clen(str(ser.get('name', ''))) > 8:
                        p0.append(f"{tag}: composition group {si} name "
                                  f"'{ser.get('name', '')}' > 8 chars — the row "
                                  f"label column only fits a short name")
                    vals = ser.get('values', [])
                    if len(vals) != len(cats):
                        p0.append(f"{tag}: composition group {si} ('{ser.get('name', '')}') "
                                  f"has {len(vals)} values for {len(cats)} parts")
                    nums_ok = True
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: composition value {v!r} is not a number")
                            nums_ok = False
                        elif v <= 0 or v >= 100:
                            p0.append(f"{tag}: composition share {v:g} outside 0-100 "
                                      f"(exclusive) — a 0 part draws nothing and "
                                      f"a 100 part is the whole bar, not a mix")
                            nums_ok = False
                    if len(vals) == len(cats) and nums_ok \
                            and abs(sum(vals) - 100) > 0.01:
                        p0.append(f"{tag}: composition group {si} ('{ser.get('name', '')}') "
                                  f"shares sum to {sum(vals):g}, not 100 — every "
                                  f"bar is one whole of 100%")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: composition highlight {hl} outside the parts")
            elif ch.get('type') == 'donut':
                # donut: the only circular composition form — its own
                # discipline: exactly 1 series, 2-5 parts (more is a
                # table), percents summing to exactly 100, every part
                # >= 5 (a sliver draws nothing readable — fold it into
                # 其他）, part names short enough for the outside labels,
                # and highlight is REQUIRED: a donut without a story
                # part is a pie chart, and pie charts are banned
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(sers) != 1:
                    p0.append(f"{tag}: donut takes exactly 1 series, got {len(sers)}")
                else:
                    vals = sers[0].get('values', [])
                    if not 2 <= len(cats) <= 5:
                        p0.append(f"{tag}: donut takes 2-5 parts, got {len(cats)} — "
                                  f"one part is not a composition, 6+ is a table")
                    if len(cats) != len(vals):
                        p0.append(f"{tag}: donut parts ({len(cats)}) and values "
                                  f"({len(vals)}) do not match")
                    nums_ok = True
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: donut value {v!r} is not a number")
                            nums_ok = False
                        elif v < 5 or v >= 100:
                            p0.append(f"{tag}: donut share {v:g} outside 5-100 "
                                      f"(exclusive) — under 5% the arc is a "
                                      f"sliver; fold it into 其他")
                            nums_ok = False
                    if len(cats) >= 2 and len(cats) == len(vals) and nums_ok \
                            and abs(sum(vals) - 100) > 0.01:
                        p0.append(f"{tag}: donut shares sum to {sum(vals):g}, not 100 — "
                                  f"a donut is one whole of 100%")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 8:
                        p0.append(f"{tag}: donut part {ci} name "
                                  f"{clen(str(c))} chars > 8 — the outside "
                                  f"labels only fit a short name")
                hl = ch.get('highlight')
                if hl is None:
                    p0.append(f"{tag}: donut without a highlight is a pie chart — "
                              f"pie charts are banned; highlight the one part "
                              f"this page is about")
                elif not (isinstance(hl, int) and not isinstance(hl, bool)
                         and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: donut highlight {hl} outside the parts")
            elif ch.get('type') == 'slope':
                # slope: entities as lines between time points — its own
                # discipline: categories are the time points (2-4; more is
                # a line chart's job), series are the entities (<=8 lines
                # before it turns to string), every series must span every
                # time point, and highlight is a series index (the same
                # meaning as on the native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if not 2 <= len(cats) <= 4:
                    p0.append(f"{tag}: slope takes 2-4 time points, got {len(cats)} — "
                              f"one point is a snapshot, a longer run is a line chart")
                if not 1 <= len(sers) <= 8:
                    p0.append(f"{tag}: slope takes 1-8 entities, got {len(sers)} — "
                              f"past 8 lines it reads as string; keep the movers "
                              f"or switch charts")
                for si, ser in enumerate(sers):
                    vals = ser.get('values', [])
                    if len(vals) != len(cats):
                        p0.append(f"{tag}: slope series {si} ('{ser.get('name', '')}') "
                                  f"has {len(vals)} values for {len(cats)} time points")
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: slope value {v!r} is not a number")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(sers)):
                    p0.append(f"{tag}: slope highlight {hl} outside the series")
            elif ch.get('type') == 'lollipop':
                # lollipop: the lightweight bar chart — its own discipline:
                # exactly 1 series, categories are the ranked items (2-12;
                # one item is a KPI, more is a table), every value a
                # number, category names short enough for the left lane
                # column, and highlight is a category index in deck order
                # (the same meaning as on the native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(sers) != 1:
                    p0.append(f"{tag}: lollipop takes exactly 1 series, got {len(sers)}")
                else:
                    vals = sers[0].get('values', [])
                    if not 2 <= len(cats) <= 12:
                        p0.append(f"{tag}: lollipop takes 2-12 categories, got {len(cats)} — "
                                  f"one item is a KPI, past 12 lanes the stems "
                                  f"stop reading; keep the leaders or switch to "
                                  f"a table")
                    if len(cats) != len(vals):
                        p0.append(f"{tag}: lollipop categories ({len(cats)}) and values "
                                  f"({len(vals)}) do not match")
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: lollipop value {v!r} is not a number")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 10:
                        p0.append(f"{tag}: lollipop category {ci} name "
                                  f"{clen(str(c))} chars > 10 — the left lane "
                                  f"column only fits a short name")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: lollipop highlight {hl} outside the categories")
            elif ch.get('type') == 'small-multiples':
                # small multiples: one mini panel per entity on one
                # shared scale — its own discipline: categories are
                # the shared x axis (3-8; two points is a dumbbell's
                # job, 9+ crowds each mini panel), series are the
                # panels (2-6; one panel is a bar/line chart, 7+
                # panels shrink past reading), every panel spans all
                # categories with numbers, panel names present and
                # short (they head each panel), kind only bar/line,
                # and highlight is a PANEL index (the same meaning
                # as on the native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if not 2 <= len(sers) <= 6:
                    p0.append(f"{tag}: small-multiples takes 2-6 panels "
                              f"(series), got {len(sers)} — one panel is "
                              f"a bar/line chart, 7+ panels shrink past "
                              f"reading; keep the movers or use a table")
                if not 3 <= len(cats) <= 8:
                    p0.append(f"{tag}: small-multiples takes 3-8 shared "
                              f"categories, got {len(cats)} — two points "
                              f"is a dumbbell's job, 9+ crowds each panel")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 6:
                        p0.append(f"{tag}: small-multiples category {ci} "
                                  f"name {clen(str(c))} chars > 6 — the "
                                  f"shared labels sit in narrow panel slots")
                if ch.get('kind', 'bar') not in ('bar', 'line'):
                    p0.append(f"{tag}: small-multiples kind "
                              f"{ch.get('kind')!r} — only 'bar' (default) "
                              f"or 'line'")
                if clen(str(ch.get('unit', ''))) > 6:
                    p0.append(f"{tag}: small-multiples unit "
                              f"'{ch.get('unit')}' longer than 6 chars — "
                              f"it rides on the shared-scale line and "
                              f"every panel's end value")
                for si, ser in enumerate(sers):
                    vals = ser.get('values', [])
                    if len(vals) != len(cats):
                        p0.append(f"{tag}: small-multiples panel {si} "
                                  f"('{ser.get('name', '')}') has "
                                  f"{len(vals)} values for {len(cats)} "
                                  f"categories — every panel runs the "
                                  f"same shared axis")
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: small-multiples value {v!r} "
                                      f"is not a number")
                    name = str(ser.get('name', ''))
                    if not name:
                        p0.append(f"{tag}: small-multiples panel {si} "
                                  f"needs a name — the name heads the "
                                  f"panel, there is no legend")
                    elif clen(name) > 8:
                        p0.append(f"{tag}: small-multiples panel {si} "
                                  f"name '{name}' {clen(name)} chars > 8 "
                                  f"— the panel head only fits a short name")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(sers)):
                    p0.append(f"{tag}: small-multiples highlight {hl} "
                              f"outside the panels")
            elif ch.get('type') == 'sankey':
                # sankey: the flow-allocation chart — its own data
                # model (nodes + flows, no categories/series, so a
                # data_ref binding has nothing to bind and its
                # injected categories/series land here as unknown
                # keys). Discipline: 2-3 explicit columns (a 4th
                # column is a process diagram, figure's job), 1-5
                # nodes per column and 3-10 in all, 2-12 flows
                # between ADJACENT columns only (a skipping flow
                # bypasses the middle stage it claims to pass
                # through), every value a positive number, no
                # duplicate pair (merge them — one band per pair),
                # every node carries flow, and CONSERVATION: each
                # middle node passes on exactly what it receives
                # and the source column totals the sink column — a
                # sankey that does not balance is two bar charts
                # pretending to be a flow. Highlight is a FLOW index.
                # A flow under 1% of the total draws thinner than a
                # hairline: P1, fold it into 其他.
                for k in sorted(set(ch) - {'type', 'unit', 'highlight',
                                           'nodes', 'flows'}):
                    p0.append(f"{tag}: sankey chart has unknown key "
                              f"'{k}' (a typo would silently not draw; "
                              f"sankey takes nodes/flows, not "
                              f"categories/series/data_ref)")
                nodes = ch.get('nodes')
                flows = ch.get('flows')
                if not isinstance(nodes, list):
                    p0.append(f"{tag}: sankey needs a nodes list "
                              f"([{{name, column}}...])")
                    nodes = []
                if not isinstance(flows, list):
                    p0.append(f"{tag}: sankey needs a flows list "
                              f"([{{from, to, value}}...])")
                    flows = []
                if not 3 <= len(nodes) <= 10:
                    p0.append(f"{tag}: sankey takes 3-10 nodes, got "
                              f"{len(nodes)} — under 3 is a bar chart, "
                              f"past 10 the bands turn to spaghetti; "
                              f"fold the tail into 其他")
                if not 2 <= len(flows) <= 12:
                    p0.append(f"{tag}: sankey takes 2-12 flows, got "
                              f"{len(flows)} — one flow is a KPI, "
                              f"past 12 bands nobody can trace a path")
                if clen(str(ch.get('unit', ''))) > 6:
                    p0.append(f"{tag}: sankey unit '{ch.get('unit')}' "
                              f"longer than 6 chars — it rides on "
                              f"every node label")
                cols_of = []
                for ni, n in enumerate(nodes):
                    if not isinstance(n, dict):
                        p0.append(f"{tag}: sankey node {ni} is not "
                                  f"an object")
                        cols_of.append(None)
                        continue
                    for k in sorted(set(n) - {'name', 'column'}):
                        p0.append(f"{tag}: sankey node {ni} has "
                                  f"unknown key '{k}' (a typo would "
                                  f"silently not draw)")
                    name = str(n.get('name', ''))
                    if not name:
                        p0.append(f"{tag}: sankey node {ni} needs a "
                                  f"name — the name labels the bar, "
                                  f"there is no legend")
                    elif clen(name) > 8:
                        p0.append(f"{tag}: sankey node {ni} name "
                                  f"'{name}' {clen(name)} chars > 8 "
                                  f"— the beside-bar label only fits "
                                  f"a short name")
                    col = n.get('column')
                    if not (isinstance(col, int)
                            and not isinstance(col, bool)
                            and 0 <= col <= 2):
                        p0.append(f"{tag}: sankey node {ni} column "
                                  f"{col!r} — column is 0, 1 or 2 "
                                  f"(2 or 3 stages; a 4th stage is "
                                  f"a process diagram, use figure)")
                        col = None
                    cols_of.append(col)
                present = sorted({c for c in cols_of if c is not None})
                ncols = 0
                if present:
                    if present != list(range(len(present))) \
                            or len(present) < 2:
                        p0.append(f"{tag}: sankey columns "
                                  f"{present} — columns run 0..1 or "
                                  f"0..2 with no gaps (one column "
                                  f"is not a flow)")
                    else:
                        ncols = len(present)
                        for c in present:
                            cnt = cols_of.count(c)
                            if cnt > 5:
                                p0.append(f"{tag}: sankey column "
                                          f"{c} has {cnt} nodes > 5 "
                                          f"— past 5 bars the labels "
                                          f"collide; fold the tail "
                                          f"into 其他")
                inflow = [0.0] * len(nodes)
                outflow = [0.0] * len(nodes)
                seen_pairs = set()
                flows_ok = True
                for fi, f in enumerate(flows):
                    if not isinstance(f, dict):
                        p0.append(f"{tag}: sankey flow {fi} is not "
                                  f"an object")
                        flows_ok = False
                        continue
                    for k in sorted(set(f) - {'from', 'to', 'value'}):
                        p0.append(f"{tag}: sankey flow {fi} has "
                                  f"unknown key '{k}' (a typo would "
                                  f"silently not draw)")
                    a, b, v = f.get('from'), f.get('to'), f.get('value')
                    idx_ok = True
                    for lbl, ix in (('from', a), ('to', b)):
                        if not (isinstance(ix, int)
                                and not isinstance(ix, bool)
                                and 0 <= ix < len(nodes)):
                            p0.append(f"{tag}: sankey flow {fi} "
                                      f"{lbl} {ix!r} outside the "
                                      f"nodes (0-{len(nodes) - 1})")
                            idx_ok = False
                    if isinstance(v, bool) \
                            or not isinstance(v, (int, float)):
                        p0.append(f"{tag}: sankey flow {fi} value "
                                  f"{v!r} is not a number")
                        flows_ok = False
                        continue
                    if v <= 0:
                        p0.append(f"{tag}: sankey flow {fi} value "
                                  f"{v:g} must be > 0 — a zero or "
                                  f"negative flow draws no band; "
                                  f"drop it or fold it into 其他")
                        flows_ok = False
                        continue
                    if not idx_ok:
                        flows_ok = False
                        continue
                    if (a, b) in seen_pairs:
                        p0.append(f"{tag}: sankey flow {fi} repeats "
                                  f"{a}->{b} — one band per pair; "
                                  f"merge the two values")
                        flows_ok = False
                    seen_pairs.add((a, b))
                    ca, cb = cols_of[a], cols_of[b]
                    if ca is not None and cb is not None \
                            and cb != ca + 1:
                        p0.append(f"{tag}: sankey flow {fi} goes "
                                  f"column {ca}->{cb} — flows run "
                                  f"between adjacent columns only "
                                  f"(a skipping flow bypasses the "
                                  f"stage it claims to pass "
                                  f"through; a backwards flow is "
                                  f"a cycle, use figure)")
                        flows_ok = False
                    outflow[a] += v
                    inflow[b] += v
                if flows_ok and ncols:
                    for ni, n in enumerate(nodes):
                        if inflow[ni] == 0 and outflow[ni] == 0:
                            p0.append(f"{tag}: sankey node {ni} "
                                      f"('{n.get('name', '')}') "
                                      f"carries no flow — a bar "
                                      f"with no band is dead weight; "
                                      f"wire it or drop it")
                    total = sum(outflow[i] for i in range(len(nodes))
                                if cols_of[i] == 0)
                    sink = sum(inflow[i] for i in range(len(nodes))
                               if cols_of[i] == ncols - 1)
                    tol = 1e-6 * max(total, 1.0)
                    if abs(total - sink) > tol:
                        p0.append(f"{tag}: sankey does not "
                                  f"conserve: sources total "
                                  f"{total:g}, sinks total "
                                  f"{sink:g} — what flows in must "
                                  f"flow out; fix the values or "
                                  f"add the missing 其他 node")
                    for ni, n in enumerate(nodes):
                        if cols_of[ni] not in (0, ncols - 1) \
                                and abs(inflow[ni] - outflow[ni]) > tol:
                            p0.append(f"{tag}: sankey middle node "
                                      f"{ni} ('{n.get('name', '')}') "
                                      f"receives {inflow[ni]:g} "
                                      f"but passes on "
                                      f"{outflow[ni]:g} — a stage "
                                      f"cannot create or swallow "
                                      f"flow; balance it or add "
                                      f"the leak as its own flow")
                    if total > 0:
                        for fi, f in enumerate(flows):
                            if f['value'] < 0.01 * total:
                                p1.append(f"{tag}: sankey flow {fi} "
                                          f"is {f['value']:g} of "
                                          f"{total:g} total (<1%) — "
                                          f"the band draws thinner "
                                          f"than a hairline; fold it "
                                          f"into 其他")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int)
                                           and not isinstance(hl, bool)
                                           and 0 <= hl < len(flows)):
                    p0.append(f"{tag}: sankey highlight {hl} "
                              f"outside the flows")
            elif ch.get('type') == 'scatter':
                # scatter/bubble: the positioning chart — its own
                # discipline: series are the AXES (2 = scatter, 3 =
                # bubble with the 3rd sizing the bubbles by area), never
                # entities; categories are the plotted points (3-12 —
                # two points have no cloud and no outlier to read, use
                # dumbbell/slope; past 12 the labels collide), every
                # value a number, bubble sizes positive (a 0 bubble draws
                # nothing), point names short enough for the beside-dot
                # labels, axis names present (they ARE the axis titles,
                # unit included) and short, quadrants either true
                # (axis midpoints) or explicit thresholds inside the
                # data range, and highlight is a point index in deck
                # order (the same meaning as on the native charts)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(sers) not in (2, 3):
                    p0.append(f"{tag}: scatter takes 2 series (x, y) or 3 "
                              f"(x, y, bubble size), got {len(sers)} — "
                              f"series are the axes, not the entities")
                if not 3 <= len(cats) <= 12:
                    p0.append(f"{tag}: scatter takes 3-12 points, got {len(cats)} — "
                              f"two points have no cloud to read, past 12 "
                              f"the labels collide; keep the movers or "
                              f"switch to a table")
                xs, ys, zs = [], [], None
                nums_ok = True
                for si, ser in enumerate(sers):
                    vals = ser.get('values', [])
                    if len(vals) != len(cats):
                        p0.append(f"{tag}: scatter series {si} ('{ser.get('name', '')}') "
                                  f"has {len(vals)} values for {len(cats)} points")
                        nums_ok = False
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: scatter value {v!r} is not a number")
                            nums_ok = False
                    if si == 0:
                        xs = vals
                    elif si == 1:
                        ys = vals
                    else:
                        zs = vals
                        for v in vals:
                            if isinstance(v, (int, float)) and not isinstance(v, bool) \
                                    and v <= 0:
                                p0.append(f"{tag}: bubble size {v:g} must be > 0 — "
                                          f"a 0 bubble draws nothing")
                                nums_ok = False
                    if not str(ser.get('name', '')):
                        p0.append(f"{tag}: scatter series {si} needs a name — "
                                  f"the series name is the axis title (unit "
                                  f"included), an untitled axis is unreadable")
                    elif clen(str(ser.get('name', ''))) > 12:
                        p0.append(f"{tag}: scatter series {si} name "
                                  f"'{ser.get('name', '')}' > 12 chars — the "
                                  f"axis title only fits a short name with its unit")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 10:
                        p0.append(f"{tag}: scatter point {ci} name "
                                  f"{clen(str(c))} chars > 10 — the beside-dot "
                                  f"labels only fit a short name")
                if len(xs) == len(ys) == len(cats) and nums_ok and len(cats) >= 2:
                    if len(set(zip(xs, ys))) != len(cats):
                        p0.append(f"{tag}: two points share the same (x, y) — "
                                  f"they draw as one dot; jitter one or drop it")
                q = ch.get('quadrants')
                if q is not None and q is not True:
                    if not isinstance(q, dict) or set(q) - {'x', 'y'} \
                            or not all(k in q for k in ('x', 'y')):
                        p0.append(f"{tag}: scatter quadrants must be true or "
                                  f"{{'x': v, 'y': v}} — got {q!r}")
                    else:
                        for ax, vals in (('x', xs), ('y', ys)):
                            v = q[ax]
                            if isinstance(v, bool) or not isinstance(v, (int, float)):
                                p0.append(f"{tag}: scatter quadrant {ax}={v!r} "
                                          f"is not a number")
                            elif vals and nums_ok and not (min(vals) <= v <= max(vals)):
                                p0.append(f"{tag}: scatter quadrant {ax}={v:g} "
                                          f"outside the {ax} data range "
                                          f"{min(vals):g}-{max(vals):g} — a "
                                          f"reference line outside the cloud "
                                          f"divides nothing")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: scatter highlight {hl} outside the points")
            elif ch.get('type') == 'combo':
                # combo: one volume measure as bars on the left axis, one
                # rate measure as a line on the right axis — its own
                # discipline: exactly 2 series (series[0] = bars, left
                # axis; series[1] = line, right axis), 3-8 time
                # categories (2 is a dumbbell's job, 9+ crowds the
                # bars), every series spans all categories, bars are
                # volumes from 0 (a negative bar would hang below the
                # axis), the line may run anywhere (its axis takes a
                # nice floor like a line chart), both series need names
                # (the names ARE the axis titles, unit included), and
                # highlight is a category index — the story period
                # (the line is one thread, it never goes gray)
                cats = ch.get('categories', [])
                sers = ch.get('series', [])
                if len(sers) != 2:
                    p0.append(f"{tag}: combo takes exactly 2 series (bars + "
                              f"line), got {len(sers)} — one measure is a "
                              f"bar or line chart, three is two charts")
                if not 3 <= len(cats) <= 8:
                    p0.append(f"{tag}: combo takes 3-8 time points, got "
                              f"{len(cats)} — two points is a dumbbell's job, "
                              f"9+ bars crowd the line out")
                for ci, c in enumerate(cats):
                    if clen(str(c)) > 10:
                        p0.append(f"{tag}: combo category {ci} name "
                                  f"{clen(str(c))} chars > 10 — the label sits "
                                  f"in a narrow slot under the axis")
                for si, ser in enumerate(sers):
                    vals = ser.get('values', [])
                    if len(vals) != len(cats):
                        p0.append(f"{tag}: combo series {si} ('{ser.get('name', '')}') "
                                  f"has {len(vals)} values for {len(cats)} time points")
                    for v in vals:
                        if isinstance(v, bool) or not isinstance(v, (int, float)):
                            p0.append(f"{tag}: combo value {v!r} is not a number")
                        elif si == 0 and v < 0:
                            p0.append(f"{tag}: combo bar value {v:g} is negative — "
                                      f"bars start at 0, a negative bar hangs "
                                      f"below the axis")
                    name = str(ser.get('name', ''))
                    if not name:
                        p0.append(f"{tag}: combo series {si} needs a name — "
                                  f"the name is the axis title, unit included")
                    elif clen(name) > 12:
                        p0.append(f"{tag}: combo series {si} name "
                                  f"'{name}' {clen(name)} chars > 12 — the axis "
                                  f"title only fits a short name with its unit")
                hl = ch.get('highlight')
                if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                           and 0 <= hl < len(cats)):
                    p0.append(f"{tag}: combo highlight {hl} outside the time points")
            else:
                if clen(ch.get('categories', [])) > cap['categories']:
                    p0.append(f"{tag}: chart categories > {cap['categories']}")
                if clen(ch.get('series', [])) > cap['series']:
                    p0.append(f"{tag}: chart series > {cap['series']}")
                if len(ch.get('series', [])) >= 3 and ch.get('highlight') is None:
                    p1.append(f"{tag}: 3 series and no highlight — one chart, one message; "
                              f"gray the context or cut a series")
                if ch.get('type') == 'funnel':
                    sers = ch.get('series', [])
                    if len(sers) != 1:
                        p1.append(f"{tag}: funnel takes exactly 1 series, got {len(sers)}")
                    elif any(b > a for a, b in zip(sers[0].get('values', []),
                                                   sers[0].get('values', [])[1:])):
                        p1.append(f"{tag}: funnel values must not grow stage over stage — "
                                  f"a widening funnel is a data error or the wrong chart")
        # icons: one stroke family, referenced by name, must exist (P0) —
        # a missing icon renders as a hole in the page's rhythm
        icon_dir = Path(__file__).resolve().parent.parent / 'icons'
        icon_names = []
        if lay == 'kpi':
            icon_names = [k.get('icon') for k in s.get('kpis', []) if k.get('icon')]
        if lay == 'agenda':
            icon_names = [t.get('icon') for t in s.get('items', [])
                          if isinstance(t, dict) and t.get('icon')]
        if lay in ('data', 'funnel') and s.get('chart', {}).get('type') == 'waffle' \
                and s.get('chart', {}).get('icon'):
            icon_names.append(s['chart']['icon'])
        if lay == 'matrix':
            icon_names += [q.get('icon') for q in s.get('quadrants', [])
                           if q.get('icon')]
        for ic in icon_names:
            if not (icon_dir / f'{ic}.svg').exists():
                p0.append(f"{tag}: unknown icon '{ic}' (not in the bundled library)")
        note = s.get('note')
        if isinstance(note, dict):
            if len(note.get('points', [])) > 5:
                p1.append(f"{tag}: structured note has {len(note.get('points', []))} "
                          f"points > 5 — a page you cannot brief in 5 points is two pages")
            sec = note.get('seconds')
            if sec is not None and not (isinstance(sec, (int, float)) and sec > 0):
                p1.append(f"{tag}: note seconds must be a positive number")
        if lay == 'table':
            t = s.get('table', {})
            if clen(t.get('rows', [])) > cap['rows'] or clen(t.get('headers', [])) > cap['cols']:
                p0.append(f"{tag}: table exceeds {cap['rows']} rows / {cap['cols']} cols")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int) and not isinstance(hl, bool)
                                       and 0 <= hl < len(t.get('rows', []))):
                p0.append(f"{tag}: table highlight {hl} outside the rows "
                          f"(a heat table's story row, 0-based)")
            heat = t.get('heat')
            if heat is not None:
                # heat table: dense numbers get a same-hue depth scale —
                # fill = mix(page_bg, accent, t * heat_cap), number always ink.
                # heat is true (every column but the label column) or
                # {columns: [...], scale: 'column'|'table'}; 'column' (the
                # default) normalizes each column on its own min/max, for
                # columns in different units; 'table' shares one min/max
                # across all heat cells, only when they share a unit.
                if heat is True:
                    cols = list(range(1, len(t.get('headers', []))))
                    scale = 'column'
                elif isinstance(heat, dict):
                    cols, scale = heat.get('columns'), heat.get('scale', 'column')
                else:
                    p0.append(f"{tag}: table heat must be true or "
                              f"{{columns, scale?}}, got {heat!r}")
                    cols, scale = None, None
                if cols is not None:
                    if scale not in ('column', 'table'):
                        p0.append(f"{tag}: table heat scale must be 'column' or "
                                  f"'table', got {scale!r}")
                    if not isinstance(cols, list) or not cols:
                        p0.append(f"{tag}: table heat columns must be a non-empty "
                                  f"list of column indices, got {cols!r}")
                    else:
                        headers, rows = t.get('headers', []), t.get('rows', [])
                        vals = {}
                        for cj in cols:
                            if not isinstance(cj, int) or isinstance(cj, bool):
                                p0.append(f"{tag}: table heat column {cj!r} "
                                          f"is not an index")
                                continue
                            if cj == 0:
                                p0.append(f"{tag}: table heat must not include "
                                          f"column 0 — the row labels are text, "
                                          f"not values")
                                continue
                            if not 0 <= cj < len(headers):
                                p0.append(f"{tag}: table heat column {cj} outside "
                                          f"the {len(headers)} columns")
                                continue
                            col_vals = []
                            for ri, row in enumerate(rows):
                                if cj >= len(row):
                                    p0.append(f"{tag}: table row {ri} has no cell "
                                              f"for heat column {cj}")
                                    continue
                                v = heat_num(row[cj])
                                if v is None:
                                    p0.append(f"{tag}: table heat cell row {ri} "
                                              f"col {cj} '{row[cj]}' is not a number "
                                              f"— a heat column holds numbers only")
                                else:
                                    vals[(ri, cj)] = v
                                    col_vals.append(v)
                            if col_vals and scale == 'column' \
                                    and len(set(col_vals)) == 1:
                                p1.append(f"{tag}: table heat column {cj} "
                                          f"({headers[cj]}) has no variation "
                                          f"(all {col_vals[0]}) — a heat column "
                                          f"with nothing to compare is decoration")
                        if vals and scale == 'table' \
                                and len(set(vals.values())) == 1:
                            p1.append(f"{tag}: table heat has no variation across "
                                      f"all heat cells (all {next(iter(vals.values()))}) "
                                      f"— a heat table with nothing to compare is "
                                      f"decoration")
                        if vals and scale in ('column', 'table'):
                            # readability, recomputed with the builder's own
                            # cap math: every painted fill must keep its ink
                            # number at contrast >= 4.5
                            # page ground, mirroring builder page_bg:
                            # tone pages and (dark styles) appendix
                            # pages rest on surface (v1.36.0 ladder)
                            pbg = style.get('surface', style['bg']) \
                                if (s.get('tone') == 'surface'
                                    or (style.get('surface2')
                                        and (lay == 'appendix'
                                             or s.get('appendix')))) \
                                else style['bg']
                            hc = heat_cap(style, pbg)
                            for (ri, cj), v in vals.items():
                                if scale == 'table':
                                    lo = min(vals.values())
                                    hi = max(vals.values())
                                else:
                                    cvs = [vv for (rr, cc), vv in vals.items()
                                           if cc == cj]
                                    lo, hi = min(cvs), max(cvs)
                                tt = 0.5 if hi == lo else (v - lo) / (hi - lo)
                                fill = mix(pbg, style['accent'], tt * hc)
                                cr = contrast(style['ink'], fill)
                                if cr < 4.5:
                                    p0.append(f"{tag}: table heat cell row {ri} "
                                              f"col {cj} fill {fill} keeps ink at "
                                              f"contrast {cr:.2f} < 4.5")
        if lay == 'kpi' and clen(s.get('kpis', [])) > cap['kpis']:
            p0.append(f"{tag}: kpis > {cap['kpis']}")
        if lay == 'kpi':
            # KPI progress: pct is an integer 0-100 (a bar/ring filled to a
            # rounded percent is the honest label — same rule as waffle's
            # cells, a fractional percent would be a lie the eye cannot
            # check); kind is bar or ring; target is a short "目标 …" line
            for ki, k in enumerate(s.get('kpis', [])):
                pg = k.get('progress')
                if pg is None:
                    continue
                if not isinstance(pg, dict):
                    p0.append(f"{tag}: KPI {ki} progress must be an object "
                              f"{{pct, kind?, target?}}, got {pg!r}")
                    continue
                pct = pg.get('pct')
                if (not isinstance(pct, int) or isinstance(pct, bool)
                        or not 0 <= pct <= 100):
                    p0.append(f"{tag}: KPI {ki} progress pct must be an "
                              f"integer 0-100, got {pct!r}")
                if pg.get('kind', 'bar') not in ('bar', 'ring'):
                    p0.append(f"{tag}: KPI {ki} progress kind must be 'bar' "
                              f"or 'ring', got {pg.get('kind')!r} — a ring is "
                              f"a progress indicator, not a gauge dial")
                tgt = pg.get('target')
                if tgt is not None and clen(str(tgt)) > cap['target']:
                    p0.append(f"{tag}: KPI {ki} progress target "
                              f"{clen(str(tgt))} chars > capacity "
                              f"{cap['target']} — the target sits under a "
                              f"thin bar, keep it to a number")
        if lay == 'quote':
            if clen(s.get('quote', '')) > cap['quote']:
                p0.append(f"{tag}: quote {clen(s.get('quote',''))} chars > capacity {cap['quote']}")
            if not s.get('attribution'):
                p1.append(f"{tag}: quote without attribution — a quotation with "
                          f"no source is a claim with no provenance")
        if lay == 'statement':
            if clen(s.get('big', '')) > cap['big']:
                p0.append(f"{tag}: big {clen(s.get('big',''))} chars > capacity {cap['big']}")
            if clen(s.get('body', '')) > cap['body']:
                p0.append(f"{tag}: body {clen(s.get('body',''))} chars > capacity {cap['body']}")
        if lay == 'exec-summary':
            # exec-summary: one governing thought + grouped support + the
            # ask — the McKinsey synthesis page. The conclusion is the
            # title (≤28 chars, one assertion); supports are 2-4 headed
            # evidence lines (3 is the standard — two is thin, four is a
            # list, five is a dump); actions are 1-2 ask lines. The page
            # is the deck's front door: a second one is a second front
            # door (deck-level P1, below), not a capacity failure here.
            n_exec_summary += 1
            sups = s.get('supports', [])
            if len(sups) < 2:
                p0.append(f"{tag}: exec-summary needs 2-4 supporting points, "
                          f"got {len(sups)} — one point is a statement page, "
                          f"not a summary")
            elif len(sups) > cap['supports']:
                p0.append(f"{tag}: exec-summary has {len(sups)} supporting "
                          f"points > capacity {cap['supports']} — past four "
                          f"the synthesis is a list; cut or move points to "
                          f"the body")
            elif len(sups) != 3:
                p1.append(f"{tag}: exec-summary has {len(sups)} supporting "
                          f"points, standard is 3 — two is thin, four is a "
                          f"list; check the grouping is MECE before keeping it")
            for si, sup in enumerate(sups):
                if clen(str(sup.get('heading', ''))) > cap['heading']:
                    p0.append(f"{tag}: support {si} heading "
                              f"{clen(str(sup.get('heading', '')))} chars > "
                              f"capacity {cap['heading']}")
                if clen(str(sup.get('evidence', ''))) > cap['evidence']:
                    p0.append(f"{tag}: support {si} evidence "
                              f"{clen(str(sup.get('evidence', '')))} chars > "
                              f"capacity {cap['evidence']}: "
                              f"{str(sup.get('evidence', ''))[:20]}…")
            acts = s.get('actions', [])
            if not acts:
                p0.append(f"{tag}: exec-summary without actions — a summary "
                          f"that asks for nothing is a cover page; write the "
                          f"one or two things the reader should do")
            elif len(acts) > cap['actions']:
                p0.append(f"{tag}: exec-summary has {len(acts)} actions > "
                          f"capacity {cap['actions']} — the ask is one or "
                          f"two lines, the rest belongs in the closing page")
            for ai, a in enumerate(acts):
                if clen(str(a)) > cap['action']:
                    p0.append(f"{tag}: action {ai} "
                              f"{clen(str(a))} chars > capacity {cap['action']}: "
                              f"{str(a)[:20]}…")
        if lay == 'decision':
            # decision: the ruling page — question, 2-3 options each
            # with a gain AND a cost, one recommended (highlight,
            # required: no recommendation is a menu, not a decision),
            # and a verdict naming the price accepted. An option
            # without a cost is a sales pitch, so gain/cost are P0.
            if not s.get('question'):
                p0.append(f"{tag}: decision without a question — state "
                          f"what is to be decided, or the options float")
            elif clen(str(s['question'])) > cap['question']:
                p0.append(f"{tag}: question {len(str(s['question']))} "
                          f"chars > capacity {cap['question']}")
            opts = s.get('options', [])
            if not 2 <= len(opts) <= cap['options']:
                p0.append(f"{tag}: decision takes 2-{cap['options']} "
                          f"options, got {len(opts)} — one option is an "
                          f"announcement, four is a catalogue; cut to "
                          f"the real contenders")
            names = []
            for oi, opt in enumerate(opts):
                if not isinstance(opt, dict) or not opt.get('name'):
                    p0.append(f"{tag}: option {oi} has no name")
                    continue
                names.append(str(opt['name']))
                if clen(str(opt['name'])) > cap['name']:
                    p0.append(f"{tag}: option {oi} name "
                              f"{clen(str(opt['name']))} chars > "
                              f"capacity {cap['name']}")
                for key in ('gain', 'cost'):
                    if not opt.get(key):
                        p0.append(f"{tag}: option {oi} "
                                  f"「{opt['name']}」 has no {key} — "
                                  f"every option states what it buys "
                                  f"and what it costs")
                    elif clen(str(opt[key])) > cap[key]:
                        p0.append(f"{tag}: option {oi} {key} "
                                  f"{clen(str(opt[key]))} chars > "
                                  f"capacity {cap[key]}: "
                                  f"{str(opt[key])[:20]}…")
            if len(set(names)) != len(names):
                p1.append(f"{tag}: duplicate option names — the same "
                          f"option twice is padding, not a choice")
            hl = s.get('highlight')
            if hl is None:
                p0.append(f"{tag}: decision without highlight — mark "
                          f"the recommended option; a decision page "
                          f"that recommends nothing asks the room to "
                          f"do the analysis")
            elif not (isinstance(hl, int) and not isinstance(hl, bool)
                      and 0 <= hl < len(opts)):
                p0.append(f"{tag}: decision highlight {hl} outside "
                          f"the options")
            if not s.get('verdict'):
                p0.append(f"{tag}: decision without a verdict — the "
                          f"bottom line states the recommendation and "
                          f"the cost being accepted")
            elif clen(str(s['verdict'])) > cap['verdict']:
                p0.append(f"{tag}: verdict {len(str(s['verdict']))} "
                          f"chars > capacity {cap['verdict']}")
        if lay == 'risk':
            # risk: one row per risk — name, probability, impact,
            # mitigation, owner. Levels are 高/中/低 only (no numeric
            # scores: a 5x5 heat grid is false precision, and
            # red/amber/green is three new hues). A risk without a
            # mitigation is a worry (P0); without an owner it is
            # nobody's job (P1).
            risks = s.get('risks', [])
            if not 3 <= len(risks) <= cap['risks']:
                p0.append(f"{tag}: risk takes 3-{cap['risks']} risks, "
                          f"got {len(risks)} — one or two risks belong "
                          f"in the takeaway, six is a register for the "
                          f"appendix")
            for ri, r in enumerate(risks):
                if not isinstance(r, dict) or not r.get('name'):
                    p0.append(f"{tag}: risk {ri} has no name")
                    continue
                if clen(str(r['name'])) > cap['name']:
                    p0.append(f"{tag}: risk {ri} name "
                              f"{clen(str(r['name']))} chars > "
                              f"capacity {cap['name']}")
                for key in ('probability', 'impact'):
                    if r.get(key) not in RISK_LEVELS:
                        p0.append(f"{tag}: risk {ri} {key} "
                                  f"{r.get(key)!r} is not 高/中/低 "
                                  f"(High/Medium/Low) — levels are "
                                  f"words, not scores")
                if not r.get('mitigation'):
                    p0.append(f"{tag}: risk {ri} 「{r['name']}」 has "
                              f"no mitigation — naming a risk without "
                              f"the response is a worry, not a plan")
                elif clen(str(r['mitigation'])) > cap['mitigation']:
                    p0.append(f"{tag}: risk {ri} mitigation "
                              f"{clen(str(r['mitigation']))} chars > "
                              f"capacity {cap['mitigation']}: "
                              f"{str(r['mitigation'])[:20]}…")
                if not r.get('owner'):
                    p1.append(f"{tag}: risk {ri} 「{r['name']}」 has "
                              f"no owner — an unowned risk is nobody's "
                              f"job; name who watches it")
                elif clen(str(r['owner'])) > cap['owner']:
                    p0.append(f"{tag}: risk {ri} owner "
                              f"{clen(str(r['owner']))} chars > "
                              f"capacity {cap['owner']}")
            if risks and all(isinstance(r, dict)
                             and RISK_LEVELS.get(r.get('probability')) == 3
                             and RISK_LEVELS.get(r.get('impact')) == 3
                             for r in risks):
                p1.append(f"{tag}: every risk is 高 probability and 高 "
                          f"impact — when everything is top priority, "
                          f"nothing is; re-grade honestly")
            hl = s.get('highlight')
            if hl is not None and not (isinstance(hl, int)
                                       and not isinstance(hl, bool)
                                       and 0 <= hl < len(risks)):
                p0.append(f"{tag}: risk highlight {hl} outside the risks")
        if lay == 'appendix':
            # appendix divider: the door into the back matter — it lists
            # the appendix contents (auto-numbered A-1… by the builder, in
            # listed order, matching the appendix pages' own numbering).
            # An empty directory is a door to nowhere.
            n_appendix_dividers += 1
            items = s.get('items', [])
            if not items:
                p0.append(f"{tag}: appendix divider with no items — the "
                          f"divider lists the appendix contents; a bare "
                          f"divider is a section page, use that layout")
            if clen(items) > cap['items']:
                p0.append(f"{tag}: appendix divider lists {len(items)} items "
                          f"> capacity {cap['items']} — past eight the "
                          f"directory is a table of contents, split the "
                          f"appendix or drop the minor exhibits")
            for ii, it in enumerate(items):
                if clen(str(it.get('title', ''))) > cap['item']:
                    p0.append(f"{tag}: appendix item {ii} title "
                              f"{clen(str(it.get('title', '')))} chars > "
                              f"capacity {cap['item']}")
                if clen(str(it.get('desc', ''))) > cap['desc']:
                    p0.append(f"{tag}: appendix item {ii} desc "
                              f"{clen(str(it.get('desc', '')))} chars > "
                              f"capacity {cap['desc']}")
        # body → appendix reference: "see_appendix": "A-2" renders as a
        # footer pointer ("详见附录 A-2"). The target must exist — a
        # pointer to a missing appendix is a broken cross-reference, and
        # a malformed label ("附录 2", "A2", a page number) never resolves.
        ref = s.get('see_appendix')
        if ref is not None:
            if not isinstance(ref, str) or not re.fullmatch(r'A-\d+', ref):
                p0.append(f"{tag}: see_appendix {ref!r} is not an appendix "
                          f"label — write it as 'A-1', 'A-2'… (the label "
                          f"the appendix page itself carries)")
            elif ref not in set(appendix_labels.values()):
                p0.append(f"{tag}: see_appendix {ref!r} points at an "
                          f"appendix page that does not exist — the deck "
                          f"has {len(appendix_labels)} appendix page(s): "
                          f"{', '.join(sorted(appendix_labels.values())) or 'none'}")
        # appendix pages must carry their provenance on the page: a backup
        # exhibit without a source line is a number with no home (the body
        # rule is only a P1; in the appendix the source IS the page's
        # reason to exist, so it is a P0 here)
        if is_app and lay in ('data', 'funnel', 'table') and not s.get('source') \
                and not s.get('user_data'):
            p0.append(f"{tag}: appendix page without source line — a backup "
                      f"exhibit exists to be checked; cite the ledger or "
                      f"table it came from")
        tilt = s.get('tilt')
        if tilt:
            tilted.append(idx)
            if abs(float(tilt)) > 20:
                p1.append(f"{tag}: tilt {tilt}° is past the controlled-break "
                          f"range — a break is a nudge (≤20°), not a tumble")
        if lay == 'figure' and s.get('svg'):
            svg_p = proj / s['svg']
            if svg_p.exists():
                svg_text = svg_p.read_text(encoding='utf-8')
                boxed = len(re.findall(r'<rect[^>]*\bstroke\s*=', svg_text))
                if boxed >= 3:
                    p1.append(f"{tag}: figure SVG has {boxed} stroked boxes — "
                              f"a row of bordered boxes is the loudest diagram "
                              f"tell; recompose openly (baseline + numerals + "
                              f"whitespace, no box array)")
                # diagram complexity budget (loose lines):
                # accent is a focal system, not a paint bucket; a diagram
                # needing 30 labels is two diagrams
                n_acc = svg_text.count('{{ACCENT}}')
                if n_acc > 10:
                    p1.append(f"{tag}: figure SVG uses accent {n_acc} times — "
                              f"accent marks 1-2 focal elements per diagram, "
                              f"not a signaling system")
                n_text = svg_text.count('<text')
                if n_text > 30:
                    p1.append(f"{tag}: figure SVG has {n_text} text elements — "
                              f"past the complexity budget; split into "
                              f"overview + detail diagrams")
                n_path = svg_text.count('<path')
                if n_path > 14:
                    p1.append(f"{tag}: figure SVG has {n_path} paths — "
                              f"connector overload (budget ~12); simplify "
                              f"the routing or split the diagram")
                if re.search(r'(?:fill|stroke)="(?!#)\{\{', svg_text):
                    p1.append(f"{tag}: figure SVG has a token without its '#' "
                              f"(write fill=\"#{{{{ACCENT}}}}\") — the color "
                              f"will not survive substitution")
        # image provenance (the facts.json gate, for pictures): the file must
        # exist, and unless the slide is the user's own material it must be
        # registered in assets.json with a usable license. Never scrape an
        # image of unknown provenance into a deck.
        org_photos = []
        if lay == 'org':
            people = [s.get('root') or {}] + [
                g.get('leader') or {} for g in s.get('groups', [])]
            org_photos = [p['photo'] for p in people
                          if isinstance(p, dict) and p.get('photo')]
        if lay == 'logo-wall':
            org_photos = [e['image'] for e in s.get('logos', [])
                          if isinstance(e, dict) and e.get('image')]
        for img in ([s['image']] if lay in ('image', 'image-full',
                                            'statement', 'cover')
                    and s.get('image') else []) + org_photos:
            if not (proj / img).exists():
                p0.append(f"{tag}: image file missing: {img}")
            elif not s.get('user_data'):
                reg = assets.get(img)
                if reg is None:
                    p1.append(f"{tag}: image not registered in assets.json: {img} "
                              f"(register source + license)")
                else:
                    lic = str(reg.get('license', '')).strip().lower()
                    if lic not in ALLOWED_LICENSES:
                        p0.append(f"{tag}: image license '{reg.get('license')}' not usable: {img} "
                                  f"(allowed: user / generated / CC0 / public-domain / "
                                  f"CC-BY / CC-BY-SA / free-commercial)")
                    elif lic in CREDIT_LICENSES and not reg.get('credit'):
                        p1.append(f"{tag}: {lic.upper()} image without attribution credit: {img}")
        # photo direction: measurable slot geometry (resolution floor,
        # crop loss, embedded weight, EXIF, duotone inversion) — P1 only,
        # and it applies to the user's own photos too: user_data exempts
        # provenance marking, not a soft picture. The caption is the
        # relevance receipt on an evidence page (and its alt text).
        if lay in PHOTO_SLOTS and s.get('image'):
            p1.extend(check_photo(tag, proj, s['image'], lay, style,
                                  duotone=bool(s.get('duotone'))))
            if lay == 'image' and not s.get('caption'):
                p1.append(f"{tag}: image page without a caption — name what "
                          f"the picture proves (it is also the alt text); a "
                          f"photo that needs no caption is decoration, see "
                          f"METHOD「配图方向」")

        text = all_text(s)
        for ph in PLACEHOLDERS:
            if ph in text:
                p0.append(f"{tag}: placeholder leak '{ph}'")
        if EMOJI.search(text):
            p0.append(f"{tag}: emoji in slide text — the loudest AI tell; "
                      f"use a shape, icon file or nothing")
        for w in SLOP:
            if w in text:
                p1.append(f"{tag}: anti-slop phrase '{w}'")
        # AI writes suspiciously even-length bullets; real writing varies
        blists = []
        if lay in ('bullets', 'image'):
            blists.append(s.get('bullets', []))
        if lay == 'two-col':
            blists += [c.get('bullets', []) for c in s.get('columns', [])]
        for bl in blists:
            lens = [clen((b['text'] if isinstance(b, dict) else b).replace('**', ''))
                    for b in bl]
            if len(lens) >= 4 and max(lens) - min(lens) <= 4:
                p1.append(f"{tag}: bullet lengths nearly identical "
                          f"({min(lens)}-{max(lens)} chars) — AI-even; vary them")
        if lay not in ('cover', 'section', 'closing', 'agenda', 'quote', 'image-full'):
            if title.strip().lower() in GENERIC_TITLES or clen(title.strip()) < 6:
                p1.append(f"{tag}: title is generic, use a full assertion sentence: '{title}'")
            if lay in ('data', 'funnel', 'table', 'kpi') and not s.get('source') and lay != 'kpi' \
                    and not s.get('user_data') and not is_app:
                p1.append(f"{tag}: data slide without source line")
            if lay == 'kpi':
                for k in s.get('kpis', []):
                    if not k.get('source') and not k.get('user_data') \
                            and not s.get('user_data'):
                        p1.append(f"{tag}: KPI '{k.get('label','')}' without source")
        if not s.get('note') and lay not in ('cover',):
            p1.append(f"{tag}: no speaker note")
        # number provenance (kickers and chart category labels are not claims;
        # slides/items flagged user_data carry the user's own numbers, which
        # need no registration or source marking — only cited data does)
        if facts and not s.get('user_data'):
            probe = dict(s)
            probe.pop('kicker', None)
            probe.pop('see_appendix', None)  # "A-2" is a label, not a claim
            if lay == 'agenda':
                # an item's link target names another slide (its title
                # may carry numbers) — navigation metadata, not a claim
                # on this page; the target page's own probe checks them
                import copy
                probe = copy.deepcopy(probe)
                for _it in probe.get('items', []):
                    if isinstance(_it, dict):
                        _it.pop('target', None)
            if lay == 'data' and 'chart' in probe:
                ch2 = dict(probe['chart'])
                ch2.pop('categories', None)
                # sankey node names are labels like categories; the
                # flow values and node totals join chart_nums below
                ch2.pop('nodes', None)
                probe = dict(probe, chart=ch2)
            if lay == 'table' and 'table' in probe:
                probe = dict(probe, table={'headers': probe['table'].get('headers', [])})
            if lay == 'org':
                # photo paths are file metadata, not claims — a digit in
                # a headshot filename is not an unregistered number
                import copy
                probe = copy.deepcopy(probe)
                for p in [probe.get('root') or {}] + [
                        g.get('leader') or {}
                        for g in probe.get('groups', [])]:
                    if isinstance(p, dict):
                        p.pop('photo', None)
            if lay == 'logo-wall':
                # same rule for logo file paths; names and notes stay
                # in the probe — "合作 3 年" under a logo is a claim
                import copy
                probe = copy.deepcopy(probe)
                for e in probe.get('logos', []):
                    if isinstance(e, dict):
                        e.pop('image', None)
            if lay == 'gantt':
                # plan dates are schedule metadata, not claims — only the
                # task names (and title/takeaway) carry checkable numbers;
                # dates, range, today, dependencies and the highlight
                # index never enter the numbers probe
                probe = {'title': s.get('title', ''),
                         'takeaway': s.get('takeaway', ''),
                         'tasks': [{'name': t.get('name', '')}
                                   for t in s.get('tasks', [])]}
            nums = set(re.findall(r'\d+(?:\.\d+)?\s?%|\d+(?:\.\d+)?', all_text(probe)))
            chart_nums = set()
            if lay in ('data', 'funnel'):
                for ser in s.get('chart', {}).get('series', []):
                    chart_nums |= {str(v) for v in ser.get('values', [])}
                if s.get('chart', {}).get('type') == 'sankey':
                    # flow values are the chart data; node totals are
                    # their sums, printed beside every bar — a title
                    # citing either is citing the chart, not a claim
                    chs = s['chart']
                    tot = {}
                    for f in chs.get('flows', []):
                        if isinstance(f, dict) and isinstance(
                                f.get('value'), (int, float)) \
                                and not isinstance(f.get('value'), bool):
                            chart_nums.add(f"{f['value']:g}")
                            for k in ('from', 'to'):
                                tot[f.get(k)] = tot.get(f.get(k), 0) \
                                    + f['value']
                    # middle nodes count in+out; the printed total is
                    # one side, half the accumulated sum
                    cols = {i: n.get('column') for i, n in
                            enumerate(chs.get('nodes', []))
                            if isinstance(n, dict)}
                    ncols = (max([c for c in cols.values()
                                  if isinstance(c, int)], default=0) + 1)
                    for i, t in tot.items():
                        chart_nums.add(f"{t:g}")
                        if cols.get(i) not in (0, ncols - 1):
                            chart_nums.add(f"{t / 2:g}")
            for n in nums:
                nn = n.replace(' ', '')
                if nn in chart_nums or any(nn in d.replace(' ', '') for d in fact_displays if d):
                    continue
                p0.append(f"{tag}: unregistered number '{n}' (not in facts.json / chart data)")
    # deck-level rhythm: every page is composed for its content — if one
    # layout (usually bullets) swallows the deck, the pages were templated,
    # not designed
    if len(content_lays) >= 6:
        from collections import Counter
        top, cnt = Counter(content_lays).most_common(1)[0]
        if cnt / len(content_lays) > 0.6:
            p1.append(f"deck: layout '{top}' on {cnt}/{len(content_lays)} content slides — "
                      f"one layout swallowing the deck reads as template fill-in; "
                      f"recompose pages around their content (see SKILL 版式决策表)")
    # controlled break, deck level: a break only reads as a break when the
    # rest of the deck holds the grid — tilted pages past ~40% are noise
    n_slides = len(deck.get('slides', []))
    if n_slides and len(tilted) > max(1, round(0.4 * n_slides)):
        p1.append(f"deck: {len(tilted)}/{n_slides} slides carry a tilt — a break "
                  f"on every page is not a break, it is noise; keep one tilted "
                  f"element on at most a third of the pages")
    # one executive summary per deck: the synthesis is the deck's front
    # door — a second one is a second front door, not a second argument
    if n_exec_summary > 1:
        p1.append(f"deck: {n_exec_summary} exec-summary pages — one per deck, "
                  f"at the front; a second summary is a second front door, "
                  f"fold it into the closing page or cut it")
    # appendix directory vs appendix pages: the divider lists what exists
    if n_appendix_dividers:
        n_listed = sum(len(s.get('items', [])) for s in deck.get('slides', [])
                       if s.get('layout') == 'appendix')
        if n_listed != len(appendix_labels):
            p1.append(f"deck: appendix divider lists {n_listed} item(s) but the "
                      f"deck has {len(appendix_labels)} appendix page(s) — "
                      f"the directory and the back matter must agree, or "
                      f"the reader flips to a page that is not listed")
    # number-format consistency (P1 only, never P0): one deck, one way of
    # writing each kind of number — thousands separators, units, decimal
    # places, minus signs and percent writing must not mix. Dates and years
    # are stripped first (a plan date is metadata, not a number).
    p1.extend(check_number_format(deck))
    p1.extend(check_mixed_typesetting(deck))
    # eyebrow discipline: a kicker above every heading
    # is a template reflex — kickers mark real chapters, not every page.
    # Appendix pages are reference, not the talk — their kickers (usually
    # just "附录") do not count toward the body ratio.
    content = [s for s in deck.get('slides', [])
               if s.get('layout') not in ('cover', 'closing', 'image-full', 'appendix')
               and not s.get('appendix')]
    kicked = [s for s in content if s.get('kicker')]
    if len(content) >= 5 and len(kicked) / len(content) > 0.7:
        p1.append(f"deck: kickers on {len(kicked)}/{len(content)} content slides — "
                  f"an eyebrow above every heading reads as template; keep "
                  f"kickers for real section starts")
    return p0, p1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('project')
    ap.add_argument('--style', default='swiss-grid')
    args = ap.parse_args()
    p0, p1 = lint(args.project, args.style)
    for m in p0:
        print(f"P0 FAIL  {m}")
    for m in p1:
        print(f"P1 warn  {m}")
    print(f"lint: {len(p0)} P0, {len(p1)} P1 -> {'FAIL' if p0 else 'PASS'}")
    sys.exit(1 if p0 else 0)


if __name__ == '__main__':
    main()
