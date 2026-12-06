#!/usr/bin/env python3
"""Ghost deck: the titles-only outline of a project, for storyline
confirmation BEFORE any layout work (borrowed from luobo-ppt's ghost
draft and the Minto ghost-deck test).

Read only the kicker + assertion-title sequence: if the story does not
read end-to-end from titles alone, no layout will save it. Prints the
communication contract from plan.json when present (audience / intent /
outcome / core message / setting), then one line per slide, then the
total planned speaking time from structured notes.

Usage: python engine/ghost.py <project-dir>
"""
import json, sys
from pathlib import Path


def main():
    proj = Path(sys.argv[1] if len(sys.argv) > 1 else '.')
    deck = json.loads((proj / 'deck.json').read_text(encoding='utf-8'))
    plan_p = proj / 'plan.json'
    plan = json.loads(plan_p.read_text(encoding='utf-8')) if plan_p.exists() else {}
    out = [f"# 幽灵稿 · {deck.get('title') or plan.get('meta', {}).get('title', '')}", '']
    c = plan.get('contract') or {}
    if c:
        labels = {'audience': '受众', 'intent': '意图', 'outcome': '预期结果',
                  'core_message': '核心信息', 'setting': '使用场景'}
        out.append('## 沟通契约')
        out += [f"- {labels[k]}：{c[k]}" for k in labels if c.get(k)]
        out.append('')
    out.append('## 标题序列（只读标题，故事要能读通）')
    total_sec = 0
    for i, s in enumerate(deck.get('slides', []), 1):
        lay = s.get('layout', 'bullets')
        title = s.get('title') or s.get('big') or s.get('quote', '')[:30]
        kick = f"{s['kicker']} — " if s.get('kicker') else ''
        note = s.get('note')
        sec = note.get('seconds') if isinstance(note, dict) else None
        if sec:
            total_sec += sec
        out.append(f"{i:02d} [{lay}] {kick}{title}" + (f"（{sec}s）" if sec else ''))
    if total_sec:
        out += ['', f"计划总时长：约 {total_sec // 60} 分 {total_sec % 60} 秒"
                f"（来自结构化备注的 seconds 汇总）"]
    print('\n'.join(out))


if __name__ == '__main__':
    main()
