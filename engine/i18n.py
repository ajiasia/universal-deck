#!/usr/bin/env python3
"""universal-deck bilingual sync (v1.49.0): one source, two decks.

A bilingual deck declares its languages once at the top level --

    "languages": ["zh", "en"]

(first entry = default) -- and every piece of visible text that differs
between the two editions is written as a slot instead of a plain string:

    "title": {"zh": "小店模型跑通", "en": "The small-store model works"}

Layout, data, highlight, facts and assets are shared; only text swaps.
One build emits both PPTX files (build_pptx.py --lang zh|en|all, default
all for a bilingual deck); lint gates BOTH resolved editions, so an
English overflow or an unregistered number in the translation fails the
same way it would in the Chinese original.

Capacity is width, not character count. The CAPACITY table in lint.py
was calibrated in Chinese characters (one glyph = one em); an English
rendering of the same sentence runs about twice the characters at about
half the glyph width. Gating English text by raw len() would make every
honest translation overflow, and gating it by nothing would ship the
overflow this feature exists to prevent -- so bilingual decks are gated
by effective width (text_width below): full-width glyph 1.0,
Latin/digit/punctuation ~0.52, space 0.3. The thresholds themselves do
not move; a monolingual deck keeps the exact raw-length gates it had.

Rules this module enforces (lint P0 unless noted):
- "languages" must be exactly ["zh", "en"] in some order (the engine
  chrome -- today/actions/risk headers/footer pointers -- exists in
  those two languages; a third would ship Chinese chrome).
- A slot is a dict whose keys are a subset of {zh, en} with string
  values. A slot missing a declared language, an empty translation, a
  non-string value, or an unknown language key is a P0: the other
  edition would silently ship a blank or the wrong language.
- Slots without a "languages" declaration are a P0 (nothing would ever
  resolve them -- the builder would print the dict).
- Plain Chinese strings in a bilingual deck ship untranslated in the
  English edition: lint P1 per slide (machine fields exempt). Plain
  Latin text is not flagged -- brand names and units are legitimately
  shared.
- Numbers must survive translation: the multiset of numbers in the zh
  and en sides of a slot must match (P1 -- unit conversion is a human
  call, but it must be a deliberate one). The facts provenance probe
  still runs on each edition separately.
"""
import copy
import re
import unicodedata
from collections import Counter

KNOWN_LANGS = ('zh', 'en')

# Engine chrome: labels the builder prints itself, per language. The
# English forms are kept short where the box was sized for two Chinese
# glyphs (risk probability/impact columns are 0.9in wide).
CHROME = {
    'zh': {
        'see_appendix': '详见附录 {ref}',
        'back_to_page': '← 返回第 {n} 页',
        'back_to_index': '← 返回附录目录',
        'note_purpose': '【目的】',
        'note_transition': '【转场】',
        'note_seconds': '【时长】约 {n} 秒',
        'today': '今日',
        'remainder': '其余',
        'waffle_cell': '1 格 = 1%',
        'shared_scale': '共同尺度 {lo}–{hi}{unit}',
        'bubble_size': '气泡大小 = {name}',
        'image_missing': '[图片缺失: {path}]',
        'actions': '建议动作',
        'decision_question': '要拍板',
        'recommended': '  推荐',
        'gain': '收益',
        'cost': '代价',
        'verdict': '推荐与代价',
        'risk_cols': ['风险', '概率', '影响', '应对', '责任人'],
        'up': '涨',
        'down': '跌',
    },
    'en': {
        'see_appendix': 'See appendix {ref}',
        'back_to_page': '← Back to p. {n}',
        'back_to_index': '← Appendix index',
        'note_purpose': '[Purpose] ',
        'note_transition': '[Transition] ',
        'note_seconds': '[Timing] ~{n}s',
        'today': 'Today',
        'remainder': 'Rest',
        'waffle_cell': '1 cell = 1%',
        'shared_scale': 'Shared scale {lo}–{hi}{unit}',
        'bubble_size': 'bubble size = {name}',
        'image_missing': '[image missing: {path}]',
        'actions': 'Recommended actions',
        'decision_question': 'Decision',
        'recommended': '  Recommended',
        'gain': 'Gain',
        'cost': 'Cost',
        'verdict': 'Recommendation & price',
        'risk_cols': ['Risk', 'Prob.', 'Impact', 'Response', 'Owner'],
        'up': 'Up',
        'down': 'Down',
    },
}

# Risk levels are input values, not chrome: the author slots them
# ({"zh": "高", "en": "High"}), so both vocabularies must read.
RISK_LEVELS = {'高': 3, '中': 2, '低': 1, 'High': 3, 'Medium': 2, 'Low': 1}

# Fields whose values are machine metadata, never visible prose: a plain
# Chinese value here is not untranslated text.
MACHINE_KEYS = {
    'layout', 'variant', 'icon', 'image', 'file', 'photo', 'type', 'kind',
    'tone', 'scale', 'see_appendix', 'placement', 'pages', 'data_file',
    'data_ref', 'value_ref', 'pct_ref', 'format', 'edge', 'tilt',
    'languages', '_base', '_lang',
}

_CJK = re.compile(r'[㐀-鿿豈-﫿]')
_NUM = re.compile(r'\d+(?:\.\d+)?')


def is_slot(obj):
    """A text slot: dict keyed only by known language codes."""
    return (isinstance(obj, dict) and bool(obj)
            and set(obj) <= set(KNOWN_LANGS))


def _slot_like(obj):
    """Dict that touches a language code but is not a clean slot --
    e.g. {"zh": ..., "fr": ...}: almost certainly a slot typo, never a
    legitimate deck structure (no layout field is named zh/en)."""
    return isinstance(obj, dict) and bool(set(obj) & set(KNOWN_LANGS))


def _count_slots(obj):
    if is_slot(obj):
        return 1
    if isinstance(obj, dict):
        return sum(_count_slots(v) for v in obj.values())
    if isinstance(obj, list):
        return sum(_count_slots(v) for v in obj)
    return 0


def deck_languages(deck):
    """(langs, errors): the declared languages, [] when monolingual.
    Errors are P0 strings; on error langs is [] and callers must not
    resolve (the deck is broken, not monolingual)."""
    declared = deck.get('languages')
    slots = _count_slots(deck)
    if declared is None:
        if slots:
            return [], [f"deck: {slots} bilingual slot(s) "
                        f"({{'zh': …, 'en': …}}) but no \"languages\" "
                        f"declaration — add \"languages\": [\"zh\", \"en\"] "
                        f"at the top level, or the slots never resolve"]
        return [], []
    if (not isinstance(declared, list) or len(declared) != 2
            or set(declared) != set(KNOWN_LANGS)):
        return [], [f"deck: \"languages\" must be exactly "
                    f"[\"zh\", \"en\"] in some order (first = default), "
                    f"got {declared!r} — the engine chrome exists in "
                    f"those two languages only"]
    return list(declared), []


def _path_label(path):
    """('slides', 3, 'title') -> 'slide 4 title'; meta stays meta."""
    if len(path) >= 2 and path[0] == 'slides' and isinstance(path[1], int):
        rest = '.'.join(str(p) for p in path[2:])
        return f"slide {path[1] + 1}" + (f" {rest}" if rest else '')
    return '.'.join(str(p) for p in path) or 'deck'


def validate_slots(deck, langs):
    """(p0, p1) for slot structure, untranslated plain Chinese, and
    number parity across each slot. Walks the unresolved deck once."""
    p0, p1 = [], []
    plain_cjk = {}
    n_slots = 0

    def walk(obj, path, key=None):
        nonlocal n_slots
        if _slot_like(obj):
            n_slots += 1
            where = _path_label(path)
            extra = set(obj) - set(KNOWN_LANGS)
            if extra:
                p0.append(f"{where}: bilingual slot has unknown key(s) "
                          f"{sorted(extra)} — a slot is exactly "
                          f"{{\"zh\": …, \"en\": …}}")
                return
            for lang in langs:
                v = obj.get(lang)
                if v is None:
                    p0.append(f"{where}: bilingual slot is missing its "
                              f"\"{lang}\" text — the {lang} edition "
                              f"would ship a blank")
                elif not isinstance(v, str):
                    p0.append(f"{where}: bilingual slot \"{lang}\" is "
                              f"{type(v).__name__}, not text")
                elif not v.strip():
                    p0.append(f"{where}: bilingual slot \"{lang}\" is "
                              f"empty — an empty translation ships a "
                              f"blank in the {lang} edition")
            zh, en = obj.get('zh'), obj.get('en')
            if isinstance(zh, str) and isinstance(en, str) \
                    and zh.strip() and en.strip():
                nz = Counter(_NUM.findall(zh.replace(',', '')))
                ne = Counter(_NUM.findall(en.replace(',', '')))
                if nz != ne:
                    p1.append(f"{where}: numbers differ across the slot "
                              f"— zh {sorted(nz.elements())} vs en "
                              f"{sorted(ne.elements())}; translation "
                              f"must not change the claim (unit "
                              f"conversion is deliberate or it is drift)")
            return
        if isinstance(obj, dict):
            for k, v in obj.items():
                walk(v, path + (k,), key=k)
        elif isinstance(obj, list):
            for i, v in enumerate(obj):
                walk(v, path + (i,), key=key)
        elif isinstance(obj, str) and key not in MACHINE_KEYS \
                and _CJK.search(obj):
            slide = path[1] if len(path) >= 2 and path[0] == 'slides' \
                and isinstance(path[1], int) else 'meta'
            plain_cjk.setdefault(slide, []).append(obj)

    walk(deck, ())
    if langs and n_slots == 0:
        p1.append("deck: \"languages\" declares a bilingual deck but no "
                  "text is slotted — both editions will be identical; "
                  "slot the visible text as {\"zh\": …, \"en\": …} or "
                  "drop the declaration")
    for slide, examples in sorted(plain_cjk.items(),
                                  key=lambda kv: str(kv[0])):
        where = 'meta' if slide == 'meta' else f"slide {slide + 1}"
        ex = examples[0]
        ex = ex if len(ex) <= 24 else ex[:24] + '…'
        p1.append(f"{where}: {len(examples)} plain Chinese string(s) "
                  f"outside bilingual slots (e.g. 「{ex}」) — they ship "
                  f"untranslated in the en edition; slot them as "
                  f"{{\"zh\": …, \"en\": …}}")
    return p0, p1


def resolve_lang(deck, lang):
    """Deep copy of the deck with every slot replaced by its `lang`
    text. Assumes validate_slots passed; a missing side resolves to
    the other language rather than crashing the build (lint already
    reported it as P0)."""
    def rec(obj):
        if is_slot(obj):
            if lang in obj:
                return obj[lang]
            return next(iter(obj.values()))
        if isinstance(obj, dict):
            return {k: rec(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [rec(v) for v in obj]
        return obj
    out = rec(copy.deepcopy(deck))
    out.pop('languages', None)
    out['_lang'] = lang
    return out


def text_width(s):
    """Effective width in Chinese-glyph units: full-width 1.0, space
    0.3, everything else 0.52 (average Latin advance is ~0.5 em)."""
    w = 0.0
    for ch in str(s):
        if ch == ' ':
            w += 0.3
        elif unicodedata.east_asian_width(ch) in ('W', 'F'):
            w += 1.0
        else:
            w += 0.52
    return w


def chrome(lang, key, **fmt):
    text = CHROME.get(lang, CHROME['zh'])[key]
    return text.format(**fmt) if fmt and isinstance(text, str) else text
