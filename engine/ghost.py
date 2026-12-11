#!/usr/bin/env python3
"""Ghost deck: the titles-only outline of a project, for storyline
confirmation BEFORE any layout work (the ghost-draft step, after the
Minto ghost-deck test).

Read only the kicker + assertion-title sequence: if the story does not
read end-to-end from titles alone, no layout will save it. Prints the
communication contract from plan.json when present (audience / intent /
outcome / core message / setting), then one line per slide, then the
total planned speaking time from structured notes.

v1.22.0 adds the storyline check (故事线检验): a horizontal check of
the title chain (titles read as one argument: each a conclusion, no
repeats, no leaps) and a vertical check of title vs content (each
slide's evidence anchor must support its title). Both are advisory
checklists printed for a human reviewer — NOT lint gates: ghost never
fails a deck, it only points at what to re-read. Machine-detectable
signals (duplicate adjacent titles, topic-style titles, missing
evidence anchor) are flagged as 提示; the leap / support judgements
stay human, in the checklist at the end.

v1.42.0 adds the density-rhythm check (页面密度节奏): a per-page
density curve estimated from visible text + element count, flagging
runs of 3+ high-density pages and decks with no breathing page.
Advisory like the rest of ghost — rhythm is a judgement, not a gate.

Usage: python engine/ghost.py <project-dir> [--lang zh|en]
       (bilingual deck: default language unless --lang picks one)
"""
import json, re, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lint import GENERIC_TITLES  # noqa: E402  (same topic-title set as the lint P1)
from data_pipeline import resolve_deck  # noqa: E402  (workbook bindings, v1.30.0)
from i18n import deck_languages, resolve_lang  # noqa: E402  (bilingual, v1.49.0)

# Structural pages carry no claim: their titles are labels, not links
# in the argument chain. The appendix divider is a door, not a claim;
# appendix pages are reference, listed separately below.
CHAIN_SKIP = {'cover', 'agenda', 'section', 'image-full', 'appendix'}


def slide_title(s):
    return s.get('title') or s.get('big') or s.get('quote', '')[:30]


def _clean(text):
    return re.sub(r'[\s，。、；：！？!?.,;:·\-—–/]+', '', text or '')


def _short(text, n=40):
    t = (text or '').replace('**', '').strip()
    return t if len(t) <= n else t[:n] + '…'


def _first_text(bullets):
    if not bullets:
        return ''
    b = bullets[0]
    return b.get('text', '') if isinstance(b, dict) else str(b)


def evidence_anchor(s):
    """One line of what this slide offers as proof of its title:
    takeaway first, then the layout's own evidence (first bullet /
    highlight target / KPI values / table headers). Empty means the
    page has nothing to check its title against."""
    lay = s.get('layout', 'bullets')
    if s.get('takeaway'):
        return f"结论条：{_short(s['takeaway'])}"
    if lay == 'bullets':
        return f"首条要点：{_short(_first_text(s.get('bullets')))}" if s.get('bullets') else ''
    if lay == 'two-col':
        parts = [_short(_first_text(c.get('bullets')))
                 for c in s.get('columns', []) if c.get('bullets')]
        return '两栏首条：' + ' / '.join(parts) if parts else ''
    if lay in ('data', 'funnel'):
        ch = s.get('chart', {})
        if ch.get('type') == 'sankey':
            # highlight 指流序号；无高亮时锚点是最大的一条流
            nodes = ch.get('nodes', [])
            flows = [f for f in ch.get('flows', [])
                     if isinstance(f, dict)]
            names = [str(n.get('name', '')) if isinstance(n, dict)
                     else '' for n in nodes]
            hi = ch.get('highlight')
            if flows and isinstance(hi, int) and 0 <= hi < len(flows):
                f, lbl = flows[hi], '高亮流'
            elif flows:
                f = max(flows, key=lambda f: f.get('value', 0)
                        if isinstance(f.get('value'), (int, float))
                        else 0)
                lbl = '最大流'
            else:
                return f"侧栏解读：{_short(s.get('side', ''))}" \
                    if s.get('side') else ''
            a = names[f['from']] if 0 <= f.get('from', -1) < len(names) else ''
            b = names[f['to']] if 0 <= f.get('to', -1) < len(names) else ''
            return (f"{lbl}：{_short(a, 8)}→{_short(b, 8)} "
                    f"{f.get('value', '')}{ch.get('unit', '')}")
        hi = ch.get('highlight')
        cats = ch.get('categories', [])
        sers = ch.get('series', [])
        # highlight 指类别序号的图型：funnel（阶段）、waffle / composition /
        # donut / lollipop / scatter（份、类别、点）、waterfall（步骤）、
        # combo（时点）；其余图型（bar / line / slope / dumbbell /
        # small-multiples 面板）指系列序号。
        anchor = ''
        if isinstance(hi, int) and ch.get('type') in (
                'funnel', 'waffle', 'composition', 'donut', 'lollipop',
                'scatter', 'waterfall', 'combo'):
            target = cats[hi] if hi < len(cats) else ''
            anchor = f"图表高亮：{_short(str(target))}" if target else ''
        elif isinstance(hi, int) and sers and hi < len(sers):
            anchor = f"图表高亮：{_short(sers[hi].get('name', ''))}"
        elif sers:
            anchor = '图表：' + '、'.join(_short(x.get('name', '')) for x in sers[:3])
        if anchor:
            return anchor
        return f"侧栏解读：{_short(s.get('side', ''))}" if s.get('side') else ''
    if lay == 'kpi':
        ks = [f"{k.get('value', '')}{k.get('label', '')}" for k in s.get('kpis', [])]
        return 'KPI：' + '、'.join(_short(x, 14) for x in ks) if ks else ''
    if lay == 'table':
        heads = s.get('table', {}).get('headers', [])
        return '表头：' + '、'.join(_short(h, 10) for h in heads) if heads else ''
    if lay == 'matrix':
        qs = s.get('quadrants', [])
        hi = s.get('highlight')
        if isinstance(hi, int) and hi < len(qs):
            q = qs[hi]
            return f"高亮象限「{_short(q.get('label', ''), 12)}」首条：{_short(_first_text(q.get('items')))}"
        return f"首象限「{_short(qs[0].get('label', ''), 12)}」首条：{_short(_first_text(qs[0].get('items')))}" if qs else ''
    if lay == 'timeline':
        ms = s.get('milestones', [])
        hi = s.get('highlight')
        if isinstance(hi, int) and hi < len(ms):
            return f"关键节点：{_short(ms[hi].get('title', ''))}"
        return f"首节点：{_short(ms[0].get('title', ''))}" if ms else ''
    if lay == 'gantt':
        ts = s.get('tasks', [])
        hi = s.get('highlight')
        if isinstance(hi, int) and hi < len(ts):
            return f"关键任务：{_short(ts[hi].get('name', ''))}"
        return f"首任务：{_short(ts[0].get('name', ''))}" if ts else ''
    if lay == 'org':
        gs = s.get('groups', [])
        hi = s.get('highlight')
        if isinstance(hi, int) and hi < len(gs):
            g = gs[hi]
            lead = (g.get('leader') or {}).get('name', '')
            return (f"高亮组「{_short(g.get('label', ''), 8)}」"
                    + (f"负责人：{_short(lead, 8)}" if lead else ''))
        root = (s.get('root') or {}).get('name', '')
        labels = '、'.join(_short(g.get('label', ''), 8) for g in gs[:5])
        if root or labels:
            return '组织：' + (f"{_short(root, 8)} → " if root else '') + labels
        return ''
    if lay == 'logo-wall':
        logos = [({'name': e} if isinstance(e, str) else e)
                 for e in s.get('logos', [])]
        names = [str(e.get('name', '')) for e in logos
                 if isinstance(e, dict) and e.get('name')]
        hi = s.get('highlight')
        if isinstance(hi, int) and hi < len(names):
            return f"高亮客户：{_short(names[hi], 16)}（共 {len(names)} 家）"
        return ('客户墙：' + '、'.join(_short(x, 10) for x in names[:4])
                + (f" 等 {len(names)} 家" if len(names) > 4 else '')) if names else ''
    if lay == 'before-after':
        return f"变化标记：{_short(s.get('delta', ''))}" if s.get('delta') else ''
    if lay == 'figure':
        return f"图注：{_short(s.get('caption', ''))}" if s.get('caption') else ''
    if lay == 'quote':
        return f"出处：{_short(s.get('attribution', ''))}" if s.get('attribution') else ''
    if lay == 'statement':
        return f"巨字：{_short(s.get('big', ''), 12)}" if s.get('big') else ''
    if lay == 'exec-summary':
        sups = s.get('supports', [])
        first = sups[0].get('heading', '') if sups else ''
        return (f"结论：{_short(s.get('title', ''), 24)}"
                + (f" → 首条支撑「{_short(first, 12)}」" if first else ''))
    if lay == 'decision':
        opts = s.get('options', [])
        hi = s.get('highlight')
        rec = (opts[hi].get('name', '') if isinstance(hi, int)
               and not isinstance(hi, bool) and 0 <= hi < len(opts)
               and isinstance(opts[hi], dict) else '')
        if rec or s.get('verdict'):
            return (f"推荐「{_short(rec, 12)}」"
                    + (f"：{_short(s.get('verdict', ''))}"
                       if s.get('verdict') else ''))
        return f"要拍板：{_short(s.get('question', ''))}" if s.get('question') else ''
    if lay == 'risk':
        risks = [r for r in s.get('risks', []) if isinstance(r, dict)]
        if not risks:
            return ''
        hi = s.get('highlight')
        if isinstance(hi, int) and not isinstance(hi, bool) \
                and 0 <= hi < len(risks):
            r = risks[hi]
            return (f"故事风险「{_short(r.get('name', ''), 16)}」"
                    f"应对：{_short(r.get('mitigation', ''))}")
        top = next((r for r in risks if r.get('probability') == '高'
                    and r.get('impact') == '高'), risks[0])
        return (f"首要风险「{_short(top.get('name', ''), 16)}」"
                f"应对：{_short(top.get('mitigation', ''))}")
    if lay == 'appendix':
        items = s.get('items', [])
        return ('附录目录：' + '、'.join(_short(i.get('title', ''), 12)
                                      for i in items[:3])) if items else ''
    if lay == 'image':
        if s.get('bullets'):
            return f"首条要点：{_short(_first_text(s.get('bullets')))}"
        return f"图注：{_short(s.get('caption', ''))}" if s.get('caption') else ''
    if lay == 'closing':
        pts = s.get('points', [])
        return '行动项：' + '、'.join(_short(p, 16) for p in pts[:3]) if pts else ''
    return ''


# --- 页面密度节奏（v1.42.0）-------------------------------------------
# 密度分 = 可见字数 + 8×元素数 + 3×数值个数（数值封顶 12 个：一张图
# 12 个点不比 6 个点密一倍，点是扫的、字是读的）。不计讲稿备注、出处行
# 与机器字段；gantt 的 start/end 是排期元数据、页面上只印月份轴，不计。
# figure / image 的图内元素不在 deck.json 里，这类页的密度分是下限。
# 档位按示例 deck 与各版式容量上限校准：呼吸 <100（封面/章节/巨字/引言/
# 全幅图天然是呼吸页）、中 100–260、高 >260（接近容量上限的满页）。
# 附录页密度高是本职（台账备查），列进曲线但不进节奏判断。
DENSITY_SKIP = {'note', 'source', 'image', 'photo', 'icon', 'layout',
                'kicker', 'see_appendix', 'user_data', 'appendix',
                'locked', 'tone', 'highlight', 'type', 'kind', 'pct',
                'value_ref', 'data_ref', 'story', 'start', 'end', 'today'}
BREATHING_LAYOUTS = {'cover', 'section', 'statement', 'quote', 'image-full'}


def _density_walk(o):
    chars = items = nums = 0
    if isinstance(o, dict):
        for k, v in o.items():
            if k in DENSITY_SKIP:
                continue
            c, i, n = _density_walk(v)
            chars += c
            items += i
            nums += n
    elif isinstance(o, list):
        # 纯数值列只按数值计（不与元素数重复计）；其余列表每项一个元素。
        if not all(isinstance(v, (int, float)) and not isinstance(v, bool)
                   for v in o):
            items += min(len(o), 12)
        for v in o:
            c, i, n = _density_walk(v)
            chars += c
            items += i
            nums += n
    elif isinstance(o, str):
        chars += len(o.replace('**', ''))
    elif isinstance(o, (int, float)) and not isinstance(o, bool):
        nums += 1
    return chars, items, nums


def slide_density(s):
    """(score, tier) with tier in 呼吸 / 中 / 高."""
    if s.get('layout') == 'agenda':
        # link targets name other slides; they are not on this page
        s = dict(s, items=[
            {k: v for k, v in it.items() if k != 'target'}
            if isinstance(it, dict) else it
            for it in s.get('items', [])])
    chars, items, nums = _density_walk(s)
    score = chars + 8 * items + 3 * min(nums, 12)
    if s.get('layout', 'bullets') in BREATHING_LAYOUTS or score < 100:
        return score, '呼吸'
    return score, ('高' if score > 260 else '中')


def storyline_check(slides):
    """Machine-detectable storyline + density signals, structured
    (scorecard, v1.48.0): title-chain hints, pages without an evidence
    anchor, density tiers and rhythm hints. Same rules the printed
    ghost sections use — one source, two renderings."""
    appendix_idx = set()
    _n = 0
    for _i, _s in enumerate(slides):
        if _s.get('appendix') and _s.get('layout') != 'appendix':
            _n += 1
            appendix_idx.add(_i)
    chain = [(i, s) for i, s in enumerate(slides, 1)
             if s.get('layout', 'bullets') not in CHAIN_SKIP
             and (i - 1) not in appendix_idx]
    hints = []
    for (i1, s1), (i2, s2) in zip(chain, chain[1:]):
        t1, t2 = _clean(slide_title(s1)), _clean(slide_title(s2))
        if not t1 or not t2:
            continue
        common = 0
        for a, b in zip(t1, t2):
            if a == b:
                common += 1
            else:
                break
        if t1 == t2 or t1 in t2 or t2 in t1 or common >= 6:
            hints.append(f"提示：第 {i1}、{i2} 页标题疑似重复（「{slide_title(s1)}」/「{slide_title(s2)}」）"
                         f"——同一结论讲了两遍，合并或改写其中一页")
    for i, s in chain:
        t = (slide_title(s) or '').strip()
        if t.lower() in GENERIC_TITLES or len(t) < 6:
            hints.append(f"提示：第 {i} 页标题是话题词不是结论句（「{t}」）"
                         f"——改写成带结论的断言句（lint 同款 P1 规则，这里只提示）")
    missing = [i for i, s in chain if not evidence_anchor(s)]
    tiers = []
    for i, s in enumerate(slides, 1):
        score, tier = slide_density(s)
        is_app = (i - 1) in appendix_idx or s.get('layout') == 'appendix'
        tiers.append((i, tier, is_app, score))
    body = [(i, t) for i, t, a, _ in tiers if not a]
    rhythm = []
    run = []
    for i, t in body + [(None, None)]:
        if t == '高':
            run.append(i)
        else:
            if len(run) >= 3:
                rhythm.append(f"提示：第 {run[0]}–{run[-1]} 页连续 {len(run)} 页"
                              f"高密度——拆一页、砍一页，或在中间插呼吸页"
                              f"（巨字/引言/章节）让听众喘口气")
            run = []
    content = [(i, t) for i, t in body
               if slides[i - 1].get('layout', 'bullets') != 'cover']
    if len(content) >= 8 and not any(t == '呼吸' for _, t in content):
        rhythm.append(f"提示：正文 {len(content)} 页没有一页呼吸页——全程一个"
                      f"密度讲到底，听众没有转场与消化的地方；把最重要"
                      f"的结论抽一页巨字，或按章节插入章节页")
    else:
        stretch = []
        for i, t in content + [(None, '呼吸')]:
            if t != '呼吸':
                stretch.append(i)
            else:
                if len(stretch) >= 13:
                    rhythm.append(f"提示：第 {stretch[0]}–{stretch[-1]} 页连续 "
                                  f"{len(stretch)} 页无呼吸页——中段插一页"
                                  f"巨字/引言/章节，或把一页内容页做轻")
                stretch = []
    counts = {t: sum(1 for _, x in body if x == t) for t in ('呼吸', '中', '高')}
    return {'chain_pages': len(chain), 'hints': hints, 'missing': missing,
            'tiers': tiers, 'body_pages': len(body), 'counts': counts,
            'rhythm': rhythm}


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--lang')]
    lang = None
    for a in sys.argv[1:]:
        if a.startswith('--lang='):
            lang = a.split('=', 1)[1]
        elif a == '--lang':
            i = sys.argv.index(a)
            lang = sys.argv[i + 1] if i + 1 < len(sys.argv) else None
            if lang in args:
                args.remove(lang)
    proj = Path(args[0] if args else '.')
    deck = json.loads((proj / 'deck.json').read_text(encoding='utf-8'))
    langs, lang_errs = deck_languages(deck)
    for e in lang_errs:
        print(f'⚠ bilingual: {e}', file=sys.stderr)
    if langs:
        deck = resolve_lang(deck, lang if lang in langs else langs[0])
    for e in resolve_deck(deck, proj):  # anchors read resolved numbers
        print(f'⚠ data pipeline: {e}', file=sys.stderr)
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
    slides = deck.get('slides', [])
    for i, s in enumerate(slides, 1):
        lay = s.get('layout', 'bullets')
        title = slide_title(s)
        kick = f"{s['kicker']} — " if s.get('kicker') else ''
        note = s.get('note')
        sec = note.get('seconds') if isinstance(note, dict) else None
        if sec:
            total_sec += sec
        out.append(f"{i:02d} [{lay}] {kick}{title}" + (f"（{sec}s）" if sec else ''))
    if total_sec:
        out += ['', f"计划总时长：约 {total_sec // 60} 分 {total_sec % 60} 秒"
                f"（来自结构化备注的 seconds 汇总）"]

    # --- 故事线检验（v1.22.0）：横向标题链 + 纵向标题-内容对照 ---
    # 提示是机器能看见的疑点，不是门禁：ghost 从不拦 deck，只指给人看。
    # 附录页不进主标题链（v1.29.0）：附录是备查不是论证，另列一段。
    appendix_labels = {}
    _n = 0
    for _i, _s in enumerate(slides):
        if _s.get('appendix') and _s.get('layout') != 'appendix':
            _n += 1
            appendix_labels[_i] = f"A-{_n}"
    chain = [(i, s) for i, s in enumerate(slides, 1)
             if s.get('layout', 'bullets') not in CHAIN_SKIP
             and (i - 1) not in appendix_labels]
    app_chain = [(i, s) for i, s in enumerate(slides, 1)
                 if (i - 1) in appendix_labels]
    out += ['', '## 故事线检验（横向：标题链）',
            '只读下面这串标题，它应当是一句接一句的完整论证：每页标题是',
            '结论句，相邻两页不重复、不跳跃。封面/目录/章节/全幅图页与附录',
            '（分节页与附录页）不进链，附录另列在下面一节。']
    for i, s in chain:
        out.append(f"{i:02d} {slide_title(s)}")
    check = storyline_check(slides)
    hints = check['hints']
    out.append('横向三问（人来判断，机器判不了）：'
               '① 每页标题单独读是不是一句结论？'
               '② 相邻两页之间有没有逻辑跳跃（缺了中间一环）？'
               '③ 整条链读下来，结论是不是一步步推向核心信息？')
    out += hints if hints else ['（机器未发现重复/话题式标题）']

    out += ['', '## 故事线检验（纵向：标题 ↔ 内容）',
            '每页标题下面应当有撑得起它的东西：结论条、首条要点、高亮的',
            '图表目标、KPI、表头——读一行就知道这页靠什么证明标题。']
    missing = check['missing']
    for i, s in chain:
        anchor = evidence_anchor(s)
        if anchor:
            out.append(f"{i:02d} {slide_title(s)} → {anchor}")
        else:
            out.append(f"{i:02d} {slide_title(s)} → ⚠ 无可核对的证据锚点"
                       f"（无结论条/要点/高亮目标——标题靠什么立住？）")
    out.append('纵向三问（人来判断）：① 这页内容能不能证明本页标题？'
               '② 标题里的关键数字/判断，在正文或图表里找得到吗？'
               '③ 删掉这页，标题链会不会断（不断就是多余的页）？')
    if missing:
        out.append(f"提示：第 {', '.join(str(i) for i in missing)} 页无证据锚点"
                   f"——先补结论条或首条要点，再谈标题站不站得住")
    # --- 页面密度节奏（v1.42.0）：密度曲线 + 节奏提示，建议级非门禁 ---
    out += ['', '## 页面密度节奏（密度曲线）',
            '每页密度分 = 可见字数 + 元素量估算，分呼吸 / 中 / 高三档：',
            '呼吸页（封面/章节/巨字/引言/全幅图，或分 <100）是听众喘气与',
            '转场的地方，高密度页（>260，接近容量上限）是费脑子的地方。',
            '附录页列出但不进节奏判断（台账密是本职）；figure / image 的',
            '图内元素不在 deck.json 里，其密度分只是下限。']
    tiers = check['tiers']
    for i, tier, is_app, score in tiers:
        s = slides[i - 1]
        bar = '█' * max(1, min(20, round(score / 20)))
        out.append(f"{i:02d} [{s.get('layout', 'bullets')}] {bar} {score} {tier}"
                   + ('（附录，不计节奏）' if is_app else ''))
    body = [(i, t) for i, t, a, _ in tiers if not a]
    rhythm = check['rhythm']
    counts = check['counts']
    out.append(f"正文 {len(body)} 页：呼吸 {counts['呼吸']} / 中 {counts['中']} / "
               f"高 {counts['高']}。节奏一问（人来判断）：高密度页是不是都"
               f"值得费脑子，呼吸页是不是落在转折处而不是凑数？")
    out += rhythm if rhythm else ['（机器未发现连续高密度或无呼吸页）']
    if app_chain:
        out += ['', '## 附录（不进主标题链：备查，不是论证）',
                '附录页的标题是查阅标签，不是论证环节：只列标题与证据锚点，',
                '供读者按正文页脚的「详见附录 A-N」翻查。编号按附录页出现顺序。']
        for i, s in app_chain:
            anchor = evidence_anchor(s)
            lab = appendix_labels[i - 1]
            if anchor:
                out.append(f"{lab}（第 {i} 页）{slide_title(s)} → {anchor}")
            else:
                out.append(f"{lab}（第 {i} 页）{slide_title(s)} → ⚠ 无可核对的"
                           f"证据锚点（附录页也要有出处行，见 lint 附录 P0）")
    print('\n'.join(out))


if __name__ == '__main__':
    main()
