#!/usr/bin/env python3
"""universal-deck scorecard: one-page quality report for a deck (v1.48.0).

Aggregates the checks that already exist — lint gates (P0/P1, incl. the
number-format and mixed-typesetting P1s broken out), ghost storyline
(title-chain hints, missing evidence anchors) and density rhythm,
audit_color normal-vision / colorblind / grayscale / projection
checks, and
speaker-notes coverage — into a single verdict, so "这本 deck 质量如何"
has one answer instead of five tool runs.

Verdict discipline (no invented numeric score — a fake 87/100 would
hide which dimension failed):
  不可交付      any lint P0 (the hard gate, same as lint's exit 1)
  需处理        P1s, hard color collisions (no direct-label cover),
                storyline hints / missing anchors, rhythm hints
  可交付·带提示  only marginal pairs, label-covered collisions,
                grayscale/print notes, or missing speaker notes
  可交付        everything clean
This is a report, not a new gate: exit code mirrors lint (1 iff P0),
so it can stand in for lint in a delivery checklist without changing
what blocks delivery. The underlying tools remain the source of truth
for details; every dimension here names the command that expands it.

Usage: python3 engine/scorecard.py <project_dir> [--style <name>]
           [--json] [--out <file.md>]
"""
import argparse, contextlib, io, json, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lint import lint  # noqa: E402
from i18n import deck_languages, resolve_lang  # noqa: E402  (bilingual, v1.49.0)
from ghost import storyline_check  # noqa: E402
from audit_color import cvd_audit, gray_audit, projection_audit  # noqa: E402
from data_pipeline import resolve_deck  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
OK, NOTE, FIX, FAIL = '✓', '提示', '需处理', '✕'


def _quiet(fn, *a, **kw):
    """Run a printing audit, keep only its structured return."""
    with contextlib.redirect_stdout(io.StringIO()):
        return fn(*a, **kw)


def _pair_dim(name, res, fail_word, cmd):
    if not res or 'error' in res:
        return {'name': name, 'status': FIX,
                'detail': f"未跑成（{(res or {}).get('error', 'no result')}）",
                'cmd': cmd}
    hard, soft = res['fail_hard'], res['fail'] - res['fail_hard']
    if hard:
        status = FIX
    elif soft or res['warn']:
        status = NOTE
    else:
        status = OK
    detail = (f"{res['pages']} 页数据图：{fail_word} {res['fail']} 对"
              f"（无直标兜底 {hard}）、勉强 {res['warn']} 对")
    return {'name': name, 'status': status, 'detail': detail, 'cmd': cmd,
            'findings': res['findings']}


def scorecard(project, style_name):
    proj = Path(project)
    deck = json.loads((proj / 'deck.json').read_text(encoding='utf-8'))
    slides = deck.get('slides', [])
    deck_path = str(proj / 'deck.json')

    p0, p1 = lint(project, style_name)
    fmt = [m for m in p1 if '数字格式' in m or '混排' in m]
    # storyline/density read resolved numbers, like ghost itself
    resolved = json.loads(json.dumps(deck))
    _langs, _errs = deck_languages(resolved)
    if _langs:  # bilingual: storyline reads the default edition;
        resolved = resolve_lang(resolved, _langs[0])  # lint gates both
    resolve_deck(resolved, proj)
    story = storyline_check(resolved.get('slides', []))
    vision = _quiet(cvd_audit, style_name, deck_path, vision=True)
    cvd = _quiet(cvd_audit, style_name, deck_path)
    gray = _quiet(gray_audit, style_name, deck_path)
    proj = _quiet(projection_audit, style_name, deck_path)

    dims = []
    dims.append({'name': '门禁 lint', 'status': FAIL if p0 else (FIX if p1 else OK),
                 'detail': f"P0 {len(p0)} · P1 {len(p1)}"
                           + ('（P0 不清零不交付）' if p0 else ''),
                 'cmd': f"lint.py {project} --style {style_name}",
                 'items': [f'P0 {m}' for m in p0] + [f'P1 {m}' for m in p1]})
    dims.append({'name': '数字格式 + 中西文混排',
                 'status': FIX if fmt else OK,
                 'detail': f"混排 P1 {len(fmt)} 条" if fmt else '全册一种写法',
                 'cmd': 'lint.py（P1 子集，见上行）', 'items': fmt})
    story_bad = len(story['hints']) + len(story['missing'])
    dims.append({'name': '故事线（标题链 + 证据锚点）',
                 'status': FIX if story_bad else OK,
                 'detail': (f"主链 {story['chain_pages']} 页：标题提示 "
                            f"{len(story['hints'])}、无证据锚点 "
                            f"{len(story['missing'])} 页"
                            + (f"（{story['missing']}）" if story['missing'] else '')),
                 'cmd': f"ghost.py {project}",
                 'items': story['hints']})
    c = story['counts']
    dims.append({'name': '密度节奏',
                 'status': FIX if story['rhythm'] else OK,
                 'detail': (f"正文 {story['body_pages']} 页：呼吸 {c['呼吸']} / "
                            f"中 {c['中']} / 高 {c['高']}；节奏提示 "
                            f"{len(story['rhythm'])}"),
                 'cmd': f"ghost.py {project}", 'items': story['rhythm']})
    dims.append(_pair_dim('分类色 · 普通视觉', vision, '撞色',
                          f"audit_color.py {style_name} --vision --deck {deck_path}"))
    dims.append(_pair_dim('分类色 · 色盲三档', cvd, '撞色',
                          f"audit_color.py {style_name} --cvd --deck {deck_path}"))
    gdim = _pair_dim('灰度 / 讲义打印', gray, '撞值',
                     f"audit_color.py {style_name} --gray --deck {deck_path}")
    # grayscale only binds when the deck is printed as a handout
    # (METHOD「讲义/打印形态」: 纯放映可跳过) — cap at 提示 so a
    # screen-only deck is not told 需处理 over print collisions.
    if gdim['status'] == FIX:
        gdim['status'] = NOTE
        gdim['detail'] += '（打讲义才需处理，纯放映可跳过）'
    if gray and 'error' not in gray and gray.get('style_notes'):
        gdim['detail'] += '；' + '；'.join(gray['style_notes'])
        if gdim['status'] == OK:
            gdim['status'] = NOTE
    dims.append(gdim)
    if not proj or 'error' in proj:
        pdim = {'name': '投影安全（亮会议室）', 'status': FIX,
                'detail': f"未跑成（{(proj or {}).get('error', 'no result')}）",
                'cmd': f"audit_color.py {style_name} --projection --deck {deck_path}"}
    else:
        # projection washout is a room scenario, not a deck defect —
        # cap at 提示 like grayscale (METHOD「投影安全」: 先治房间);
        # a dimmed room makes most of it moot.
        pdim = {'name': '投影安全（亮会议室）',
                'status': NOTE if (proj['fail'] or proj['warn']) else OK,
                'detail': (f"flare {proj['flare']:g}：会死/会消失 "
                           f"{proj['fail']} 项、吃力/发淡 {proj['warn']} 项"
                           + ('（先治房间：关灯拉窗帘；暗室放映可跳过）'
                              if proj['fail'] or proj['warn'] else '')),
                'cmd': f"audit_color.py {style_name} --projection --deck {deck_path}"}
    dims.append(pdim)
    missing_notes = (gray or {}).get('notes_missing', [])
    dims.append({'name': '讲稿备注覆盖',
                 'status': NOTE if missing_notes else OK,
                 'detail': (f"{len(slides) - len(missing_notes)}/{len(slides)} 页"
                            + (f"，缺备注 {missing_notes}" if missing_notes else '')),
                 'cmd': f"audit_color.py {style_name} --gray --deck {deck_path}"})

    if p0:
        verdict = '不可交付'
    elif any(d['status'] == FIX for d in dims):
        verdict = '需处理'
    elif any(d['status'] == NOTE for d in dims):
        verdict = '可交付 · 带提示'
    else:
        verdict = '可交付'
    return {'project': str(project), 'style': style_name,
            'title': deck.get('title') or deck.get('meta', {}).get('title', ''),
            'pages': len(slides), 'verdict': verdict,
            'p0': len(p0), 'p1': len(p1), 'dimensions': dims}


def render(card):
    lines = [f"# deck 评分卡 · {card['title'] or card['project']}",
             f"风格 {card['style']} · {card['pages']} 页 · "
             f"**结论：{card['verdict']}**", '',
             '| 维度 | 状态 | 结果 | 展开命令 |',
             '|---|---|---|---|']
    for d in card['dimensions']:
        lines.append(f"| {d['name']} | {d['status']} | {d['detail']} "
                     f"| `engine/{d['cmd']}` |")
    seen, todo = set(), []
    for d in card['dimensions']:  # fmt dim repeats lint items — list once
        for it in d.get('items', []):
            key = it[3:] if it.startswith(('P0 ', 'P1 ')) else it
            if key not in seen:
                seen.add(key)
                todo.append((d['name'], it))
    if todo:
        lines += ['', '## 待处理（逐条）']
        lines += [f"- [{name}] {it}" for name, it in todo]
    lines += ['', '评分卡是汇总报告、不是新门禁：退出码与 lint 一致'
                  '（有 P0 才为 1）；各维度细节以展开命令的输出为准。']
    return '\n'.join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('project')
    ap.add_argument('--style', default='swiss-grid')
    ap.add_argument('--json', action='store_true')
    ap.add_argument('--out', help='also write the markdown report here')
    args = ap.parse_args()
    if not (ROOT / 'styles' / args.style / 'style.json').exists():
        print(f"unknown style {args.style!r} — see styles/ for the 24 names")
        sys.exit(2)
    card = scorecard(args.project, args.style)
    print(json.dumps(card, ensure_ascii=False, indent=2) if args.json
          else render(card))
    if args.out:
        Path(args.out).write_text(render(card) + '\n', encoding='utf-8')
    sys.exit(1 if card['p0'] else 0)


if __name__ == '__main__':
    main()
