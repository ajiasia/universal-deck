#!/usr/bin/env python3
"""universal-deck plan: validate deck.json layout choices against capacities and
write plan.json (the layout plan layer, separate from content and style).

Slides may set "locked": true in deck.json — plan keeps them untouched and the
agent must not re-plan them (borrowed mechanism: locked pages survive re-runs).

Usage: python3 engine/plan.py <project_dir>
"""
import json, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lint import CAPACITY, lint  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
SUGGEST = {  # when a layout overflows, suggest a roomier one
    'bullets': 'two-col', 'kpi': 'data', 'table': 'data', 'quote': 'bullets',
}


def main():
    proj = Path(sys.argv[1])
    deck = json.loads((proj / 'deck.json').read_text(encoding='utf-8'))
    plan = {'meta': deck.get('meta', {}), 'slides': []}
    for i, s in enumerate(deck.get('slides', []), 1):
        lay = s.get('layout', 'bullets')
        plan['slides'].append({
            'page': i, 'layout': lay, 'title': s.get('title', '')[:40],
            'capacity': CAPACITY.get(lay, {}),
            'locked': bool(s.get('locked', False)),
            'suggest_if_overflow': SUGGEST.get(lay),
        })
    (proj / 'plan.json').write_text(json.dumps(plan, ensure_ascii=False, indent=2),
                                    encoding='utf-8')
    print(f"plan.json written: {len(plan['slides'])} slides")
    p0, p1 = lint(proj, 'swiss-grid')
    print(f"capacity/provenance check vs default style: {len(p0)} P0, {len(p1)} P1")
    for m in p0:
        print(f"  P0 {m}")


if __name__ == '__main__':
    main()
