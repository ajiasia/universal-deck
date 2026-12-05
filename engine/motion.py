#!/usr/bin/env python3
"""universal-deck motion engine: slide transitions + entrance animations,
injected as PresentationML XML (python-pptx has no animation API).

Two modes, chosen per deck (see SKILL.md):
  - static (default): no <p:transition>, no <p:timing> — plain editable slides.
  - motion: every slide gets a transition; content elements get entrance
    animations choreographed after motion-graphics (MG) practice:
      * entrances ease OUT (decel) — never linear;
      * one focal move at a time, groups stagger by ~120ms;
      * text rises a few % of slide height while fading in ("rise");
      * charts wipe in left-to-right like a draw-on;
      * durations scale with weight: chrome 400ms, body 500ms, hero 650ms.

Timing-tree structure follows PowerPoint's own export shape (mainSeq,
clickEffect / afterEffect leaves, set-visibility + animEffect pairs, bldLst),
cross-checked against the ppt-master animation module (see NOTICE.md).

Config resolution order (later wins):
  built-in defaults < style.json "motion" < deck.json "motion" < CLI --motion
A "motion" dict in deck.json implies enabled unless it sets "enabled": false.
A "motion" dict in style.json only tunes defaults; it does not enable motion.
"""
from xml.sax.saxutils import escape

P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'

# name -> (element, attrs) for <p:transition>
TRANSITIONS = {
    'fade':  ('fade', {'thruBlk': '1'}),
    'push':  ('push', {'dir': 'r'}),
    'wipe':  ('wipe', {'dir': 'r'}),
    'cover': ('cover', {'dir': 'r'}),
    'split': ('split', {'orient': 'horz', 'dir': 'out'}),
}

# name -> dict(presetID, presetSubtype, filter or None, motion or None)
# preset IDs per ECMA-376 / PowerPoint native catalog:
#   appear=1, fly=2, fade=10, wipe=22, float-in (modern)=42.
EFFECTS = {
    'appear': {'preset': 1, 'subtype': 0, 'filter': None},
    'fade':   {'preset': 10, 'subtype': 0, 'filter': 'fade'},
    'fly':    {'preset': 2, 'subtype': 4, 'filter': 'slide(fromBottom)'},
    'wipe':   {'preset': 22, 'subtype': 1, 'filter': 'wipe(left)'},
    # MG workhorse: fade + gentle rise with ease-out (animMotion, decel=100%).
    'rise':   {'preset': 42, 'subtype': 4, 'filter': 'fade',
               'motion': {'from_y': 0.07, 'by_y': -0.07}},
}

DEFAULTS = {
    'enabled': False,
    'transition': 'fade',        # fade|push|wipe|cover|split|none
    'transition_dur': 0.55,      # seconds
    'entrance': 'rise',          # default entrance effect for text blocks
    'trigger': 'auto',           # auto = cascade on slide entry | click = per step
    'stagger': 0.12,             # seconds between staggered steps
    'dur': 0.5,                  # default entrance duration, seconds
}


def resolve_config(style_motion=None, deck_motion=None, cli=None):
    cfg = dict(DEFAULTS)
    if isinstance(style_motion, dict):
        cfg.update({k: v for k, v in style_motion.items() if k in DEFAULTS})
    if deck_motion is False:
        cfg['enabled'] = False
    elif isinstance(deck_motion, dict):
        cfg.update({k: v for k, v in deck_motion.items() if k in DEFAULTS})
        cfg.setdefault('enabled', True)
        if 'enabled' not in deck_motion:
            cfg['enabled'] = True
    if cli == 'on':
        cfg['enabled'] = True
    elif cli == 'off':
        cfg['enabled'] = False
    if cfg['transition'] not in TRANSITIONS and cfg['transition'] != 'none':
        cfg['transition'] = 'fade'
    if cfg['entrance'] not in EFFECTS:
        cfg['entrance'] = 'rise'
    if cfg['trigger'] not in ('auto', 'click'):
        cfg['trigger'] = 'auto'
    return cfg


def transition_xml(cfg):
    """<p:transition> fragment, or None for transition 'none'."""
    name = cfg.get('transition', 'fade')
    if name == 'none' or name not in TRANSITIONS:
        return None
    elem, attrs = TRANSITIONS[name]
    dur_ms = int(float(cfg.get('transition_dur', 0.55)) * 1000)
    attr_str = ''.join(f' {k}="{escape(str(v), {chr(34): "&quot;"})}"'
                       for k, v in attrs.items())
    return (f'<p:transition xmlns:p="{P_NS}" xmlns:p14="{P14}" spd="med" p14:dur="{dur_ms}">'
            f'<p:{elem}{attr_str}/></p:transition>')


class _Ids:
    def __init__(self, start=3):
        self.n = start

    def next(self):
        v = self.n
        self.n += 1
        return v


def _tgt(spid, rng):
    if rng is None:
        return f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
    st, en = rng
    return (f'<p:tgtEl><p:spTgt spid="{spid}"><p:txEl>'
            f'<p:pRg st="{st}" end="{en}"/></p:txEl></p:spTgt></p:tgtEl>')


def _effect_nodes(spid, rng, effect, dur_ms, ids):
    """set-visibility (+ animEffect / animMotion) nodes for one target."""
    info = EFFECTS.get(effect, EFFECTS['fade'])
    tgt = _tgt(spid, rng)
    set_id = ids.next()
    out = [f'''<p:set><p:cBhvr><p:cTn id="{set_id}" dur="1" fill="hold">
<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{tgt}
<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>
<p:to><p:strVal val="visible"/></p:to></p:set>''']
    if info['filter'] is not None:
        eff_id = ids.next()
        out.append(f'''<p:animEffect transition="in" filter="{info['filter']}"><p:cBhvr>
<p:cTn id="{eff_id}" dur="{dur_ms}"/>{tgt}</p:cBhvr></p:animEffect>''')
    if info.get('motion'):
        m = info['motion']
        mid = ids.next()
        out.append(f'''<p:animMotion origin="layout" ptsTypes="TL" rAng="0"><p:cBhvr>
<p:cTn id="{mid}" dur="{dur_ms}" fill="hold" decel="100000"/>{tgt}
<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>
</p:cBhvr><p:from x="0" y="{m['from_y']}"/><p:by x="0" y="{m['by_y']}"/></p:animMotion>''')
    return ''.join(out)


def _leaf_par(spid, rng, effect, dur_ms, node_type, ids):
    info = EFFECTS.get(effect, EFFECTS['fade'])
    leaf_id = ids.next()
    nodes = _effect_nodes(spid, rng, effect, dur_ms, ids)
    return (f'<p:par><p:cTn id="{leaf_id}" presetID="{info["preset"]}" '
            f'presetClass="entr" presetSubtype="{info["subtype"]}" fill="hold" '
            f'grpId="0" nodeType="{node_type}">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{nodes}</p:childTnLst></p:cTn></p:par>')


def timing_xml(steps, cfg):
    """Build <p:timing> for one slide.

    steps: [{targets: [(spid, rng|None), ...], effect: str|None,
             dur: seconds|None, delay: seconds|None}, ...] in play order.
    Returns None when there is nothing to animate.
    """
    steps = [s for s in steps if s.get('targets')]
    if not steps:
        return None
    ids = _Ids(3)
    default_dur = int(float(cfg.get('dur', 0.5)) * 1000)
    stagger_ms = int(float(cfg.get('stagger', 0.12)) * 1000)
    built = []  # (targets, effect, dur_ms, delay_ms)
    for s in steps:
        built.append((s['targets'], s.get('effect') or cfg.get('entrance', 'rise'),
                      int(float(s['dur']) * 1000) if s.get('dur') else default_dur,
                      int(float(s['delay']) * 1000) if s.get('delay') is not None
                      else stagger_ms))

    if cfg.get('trigger') == 'click':
        step_xml = []
        for targets, effect, dur_ms, _delay in built:
            wrap_id, mid_id = ids.next(), ids.next()
            leaves = []
            for i, (spid, rng) in enumerate(targets):
                leaves.append(_leaf_par(spid, rng, effect, dur_ms,
                                        'clickEffect' if i == 0 else 'withEffect', ids))
            step_xml.append(
                f'<p:par><p:cTn id="{wrap_id}" fill="hold">'
                f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
                f'<p:childTnLst><p:par><p:cTn id="{mid_id}" fill="hold">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst>{"".join(leaves)}</p:childTnLst>'
                f'</p:cTn></p:par></p:childTnLst></p:cTn></p:par>')
        main_steps = ''.join(step_xml)
    else:  # auto: one wrapper, steps chain after-previous with stagger delays
        outer_id = ids.next()
        inner = []
        elapsed, prev_dur = 0, 0
        for i, (targets, effect, dur_ms, delay_ms) in enumerate(built):
            elapsed = delay_ms if i == 0 else elapsed + prev_dur + delay_ms
            wrap_id = ids.next()
            leaves = ''.join(_leaf_par(spid, rng, effect, dur_ms, 'afterEffect', ids)
                             for spid, rng in targets)
            inner.append(
                f'<p:par><p:cTn id="{wrap_id}" fill="hold">'
                f'<p:stCondLst><p:cond delay="{elapsed}"/></p:stCondLst>'
                f'<p:childTnLst>{leaves}</p:childTnLst></p:cTn></p:par>')
            prev_dur = dur_ms
        main_steps = (
            f'<p:par><p:cTn id="{outer_id}" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/>'
            f'<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f'<p:childTnLst>{"".join(inner)}</p:childTnLst></p:cTn></p:par>')

    spids = []
    for targets, _e, _d, _dl in built:
        for spid, _rng in targets:
            if spid not in spids:
                spids.append(spid)
    bld = ''.join(f'<p:bldP spid="{s}" grpId="0"/>' for s in spids)
    return (f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par>'
            f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
            f'<p:childTnLst><p:seq concurrent="1" nextAc="seek">'
            f'<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
            f'<p:childTnLst>{main_steps}</p:childTnLst></p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
            f'<p:bldLst>{bld}</p:bldLst></p:timing>')
