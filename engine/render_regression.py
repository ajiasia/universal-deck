#!/usr/bin/env python3
"""universal-deck render regression: catch unintended visual changes.

Builds a project in every style (or the ones named), renders each deck to
page PNGs through LibreOffice + pdftoppm, and diffs the pixels page by
page against a stored baseline. The point is the engine-change workflow:
touch build_pptx.py, rerun this, and see exactly which pages of which
styles moved — instead of eyeballing a few renders and hoping the other
other styles did not shift.

Usage:
  python3 engine/render_regression.py [project] [--dir <state_dir>]
      [--styles a,b] [--dpi 72] [--jobs 4] [--threshold 16]
      [--update-baseline] [--compare-only] [--fail-on-diff]

  project          deck project dir (default: examples/business)
  --dir            where baseline/ current/ diff/ and the reports live
                   (default: <project>/out/render-regression). Point it at
                   a bookkeeping dir to keep baselines out of the repo.
  --update-baseline  after a successful render, replace the baseline with
                   the current renders. Only do this after reading the
                   diff report: it declares the new look intentional.
  --compare-only   skip build/render; re-diff current/ against baseline/
                   (fast report regeneration, threshold experiments).
  --fail-on-diff   exit 1 when any page changed / was added / was removed.
                   Default exit is 0 — this is an audit tool, not a gate,
                   same contract as audit_color.py. A missing baseline or
                   a failed render exits 2 either way.

A page counts as changed when any pixel's largest channel difference
exceeds --threshold (default 16/255: above antialiasing noise from a
renderer patch, far below a moved element or a swapped token). Changed
pages get an amplified difference image under diff/<style>/NN.png.

The baseline is tied to the rendering environment (LibreOffice version,
installed fonts): rerun --update-baseline after upgrading either, or
every page will "change" at once. The manifest records what made it.
"""
import argparse
import hashlib
import json
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path

from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parent.parent


def fail(message):
    print(message, file=sys.stderr)
    raise SystemExit(2)
ENGINE = Path(__file__).resolve().parent


def all_styles():
    return sorted(p.name for p in (ROOT / 'styles').iterdir()
                  if (p / 'style.json').exists())


def pixel_hash(path):
    with Image.open(path) as im:
        im = im.convert('RGB')
        return hashlib.sha256(f'{im.size}'.encode() + im.tobytes()).hexdigest()


def run(cmd, what):
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        tail = (proc.stderr or proc.stdout).strip().splitlines()[-8:]
        fail(f'{what} failed (exit {proc.returncode}):\n  '
                         + '\n  '.join(tail))
    return proc


def build_one(args):
    project, style, pptx = args
    run([sys.executable, str(ENGINE / 'build_pptx.py'), str(project),
         '--style', style, '--out', str(pptx), '--motion', 'off'],
        f'build {style}')
    return style


def render(project, styles, current, work, dpi, jobs):
    """Build every style, convert to PDF in one LibreOffice batch, then
    rasterize. Returns {style: [page png paths]} under current/."""
    for tool in ('soffice', 'pdftoppm'):
        if not shutil.which(tool):
            fail(f'{tool} not found on PATH — render regression '
                             'needs LibreOffice + poppler (pdftoppm)')
    pptx_dir, pdf_dir, raw_dir = work / 'pptx', work / 'pdf', work / 'raw'
    for d in (pptx_dir, pdf_dir, raw_dir):
        d.mkdir(parents=True, exist_ok=True)
    jobs_list = [(project, s, pptx_dir / f'{s}.pptx') for s in styles]
    with ThreadPoolExecutor(max_workers=jobs) as pool:
        list(pool.map(build_one, jobs_list))
    # soffice converts serially inside one process, so split the styles
    # across parallel processes; each gets a private profile dir so a
    # LibreOffice the user has open (or a parallel run) cannot lock us out.
    chunks = [styles[i::jobs] for i in range(min(jobs, len(styles)))]

    def convert(chunk):
        idx, group = chunk
        run(['soffice',
             f'-env:UserInstallation=file://{work}/lo-profile-{idx}',
             '--headless', '--convert-to', 'pdf', '--outdir', str(pdf_dir)]
            + [str(pptx_dir / f'{s}.pptx') for s in group],
            f'LibreOffice PDF conversion (chunk {idx})')

    with ThreadPoolExecutor(max_workers=jobs) as pool:
        list(pool.map(convert, enumerate(chunks)))
    for s in styles:
        if not (pdf_dir / f'{s}.pdf').exists():
            fail(f'LibreOffice produced no PDF for {s}')

    def rasterize(style):
        run(['pdftoppm', '-png', '-r', str(dpi),
             str(pdf_dir / f'{style}.pdf'), str(raw_dir / style)],
            f'pdftoppm {style}')
        pages = sorted(raw_dir.glob(f'{style}-*.png'))
        if not pages:
            fail(f'pdftoppm produced no pages for {style}')
        dest = current / style
        dest.mkdir(parents=True, exist_ok=True)
        out = []
        for i, page in enumerate(pages, 1):
            target = dest / f'{i:02d}.png'
            shutil.move(str(page), target)
            out.append(target)
        return style, out

    with ThreadPoolExecutor(max_workers=jobs) as pool:
        return dict(pool.map(rasterize, styles))


def page_inventory(root, styles):
    inv = {}
    for s in styles:
        d = root / s
        inv[s] = sorted(d.glob('*.png')) if d.is_dir() else []
    return inv


def diff_page(base, cur, threshold, diff_out):
    """Pixel stats for one page pair; writes an amplified diff image."""
    with Image.open(base) as a, Image.open(cur) as b:
        a, b = a.convert('RGB'), b.convert('RGB')
        if a.size != b.size:
            return {'changed_pct': 100.0, 'mean_max_diff': None,
                    'max_diff': None,
                    'note': f'size {a.size} -> {b.size}'}
        delta = ImageChops.difference(a, b)
        r, g, bl = delta.split()
        worst = ImageChops.lighter(ImageChops.lighter(r, g), bl)
        hist = worst.histogram()  # index = largest channel difference
        total = a.size[0] * a.size[1]
        changed = sum(hist[threshold + 1:])
        mean = sum(i * n for i, n in enumerate(hist)) / total
        maxd = max(i for i, n in enumerate(hist) if n)
        if changed:
            diff_out.parent.mkdir(parents=True, exist_ok=True)
            delta.point(lambda v: min(255, v * 4)).save(diff_out)
        return {'changed_pct': round(changed / total * 100, 3),
                'mean_max_diff': round(mean, 3), 'max_diff': maxd}


def compare(baseline, current, diff_dir, styles, threshold):
    if diff_dir.exists():
        shutil.rmtree(diff_dir)
    base_inv = page_inventory(baseline, styles)
    cur_inv = page_inventory(current, styles)
    # Styles present in the baseline but not requested this run still count
    # as removed only when the run claims to cover everything; a partial
    # --styles run compares just its slice.
    report = {'styles': {}, 'totals': {'pages': 0, 'unchanged': 0,
                                        'changed': 0, 'added': 0,
                                        'removed': 0}}
    for s in styles:
        base = {p.name: p for p in base_inv[s]}
        cur = {p.name: p for p in cur_inv[s]}
        entry = {'pages': len(cur), 'unchanged': 0, 'changed': [],
                 'added': [], 'removed': []}
        for name in sorted(cur):
            if name not in base:
                entry['added'].append(name)
            elif pixel_hash(base[name]) == pixel_hash(cur[name]):
                entry['unchanged'] += 1
            else:
                stats = diff_page(base[name], cur[name], threshold,
                                  diff_dir / s / name)
                if stats['changed_pct'] == 0:
                    entry['unchanged'] += 1  # sub-threshold noise only
                else:
                    entry['changed'].append({'page': name, **stats})
        entry['removed'] = sorted(set(base) - set(cur))
        entry['changed'].sort(key=lambda c: -c['changed_pct'])
        report['styles'][s] = entry
        t = report['totals']
        t['pages'] += entry['pages']
        t['unchanged'] += entry['unchanged']
        t['changed'] += len(entry['changed'])
        t['added'] += len(entry['added'])
        t['removed'] += len(entry['removed'])
    return report


def write_reports(state, report, meta):
    totals = report['totals']
    payload = {'meta': meta, **report}
    (state / 'report.json').write_text(
        json.dumps(payload, ensure_ascii=False, indent=1), encoding='utf-8')
    lines = [
        '# 渲染回归报告',
        '',
        f"- 时间：{meta['ran_at']} · 项目：{meta['project']} · "
        f"dpi {meta['dpi']} · 像素阈值 >{meta['threshold']}",
        f"- 共 {len(report['styles'])} 种风格 / {totals['pages']} 页："
        f"未变 {totals['unchanged']}，变化 {totals['changed']}，"
        f"新增 {totals['added']}，消失 {totals['removed']}",
        '',
        '| 风格 | 页数 | 未变 | 变化 | 新增 | 消失 | 最重一页 |',
        '|---|---|---|---|---|---|---|',
    ]
    for s, e in report['styles'].items():
        worst = (f"{e['changed'][0]['page']} "
                 f"{e['changed'][0]['changed_pct']}%" if e['changed'] else '—')
        lines.append(f"| {s} | {e['pages']} | {e['unchanged']} | "
                     f"{len(e['changed'])} | {len(e['added'])} | "
                     f"{len(e['removed'])} | {worst} |")
    changed = [(s, c) for s, e in report['styles'].items()
               for c in e['changed']]
    if changed:
        lines += ['', '## 变化页（按变化像素占比降序）', '',
                  '| 风格 | 页 | 变化像素 | 平均最大通道差 | 最大差 |',
                  '|---|---|---|---|---|']
        for s, c in sorted(changed, key=lambda x: -x[1]['changed_pct']):
            lines.append(f"| {s} | {c['page']} | {c['changed_pct']}% | "
                         f"{c['mean_max_diff']} | {c['max_diff']} |")
        lines += ['', '差异图（差值 ×4 放大）在 `diff/<风格>/<页>.png`；'
                  '确认变化是有意的之后，用 `--update-baseline` 把当前'
                  '渲染升为新基线。']
    else:
        lines += ['', '全部页面与基线一致（阈值内）。']
    (state / 'report.md').write_text('\n'.join(lines) + '\n',
                                     encoding='utf-8')


def main():
    ap = argparse.ArgumentParser(
        description='Render every style and diff pages against a baseline '
                    '(audit tool, not a gate).')
    ap.add_argument('project', nargs='?', default=str(ROOT / 'examples' / 'business'))
    ap.add_argument('--dir', default=None,
                    help='state dir for baseline/current/diff/reports '
                         '(default <project>/out/render-regression)')
    ap.add_argument('--styles', default=None,
                    help='comma-separated subset (default: all styles)')
    ap.add_argument('--dpi', type=int, default=72)
    ap.add_argument('--jobs', type=int, default=4)
    ap.add_argument('--threshold', type=int, default=16,
                    help='channel difference above which a pixel counts '
                         'as changed (default 16)')
    ap.add_argument('--update-baseline', action='store_true')
    ap.add_argument('--compare-only', action='store_true')
    ap.add_argument('--fail-on-diff', action='store_true')
    args = ap.parse_args()

    project = Path(args.project).resolve()
    if not (project / 'deck.json').exists():
        fail(f'no deck.json in {project}')
    styles = ([s.strip() for s in args.styles.split(',') if s.strip()]
              if args.styles else all_styles())
    unknown = [s for s in styles if s not in all_styles()]
    if unknown:
        fail(f'unknown style(s): {", ".join(unknown)}')
    state = (Path(args.dir).resolve() if args.dir
             else project / 'out' / 'render-regression')
    baseline, current = state / 'baseline', state / 'current'
    state.mkdir(parents=True, exist_ok=True)

    if not args.compare_only:
        if current.exists():
            shutil.rmtree(current)
        current.mkdir(parents=True)
        work = state / '.work'
        if work.exists():
            shutil.rmtree(work)
        work.mkdir()
        try:
            rendered = render(project, styles, current, work,
                              args.dpi, max(1, args.jobs))
        finally:
            shutil.rmtree(work, ignore_errors=True)
        pages = sum(len(v) for v in rendered.values())
        print(f'rendered {len(styles)} styles / {pages} pages '
              f'at {args.dpi} dpi -> {current}')
    elif not current.is_dir():
        fail(f'--compare-only but no current renders in {current}')

    if args.update_baseline:
        # Replace only the styles this run rendered, so a partial
        # --styles update cannot silently drop the rest of the baseline.
        baseline.mkdir(parents=True, exist_ok=True)
        for s in styles:
            dest = baseline / s
            if dest.exists():
                shutil.rmtree(dest)
            shutil.copytree(current / s, dest)
        manifest = {
            'updated_at': datetime.now(timezone.utc).isoformat(),
            'project': str(project), 'dpi': args.dpi,
            'styles': {s: len(page_inventory(baseline, [s])[s])
                       for s in sorted(p.name for p in baseline.iterdir()
                                       if p.is_dir())},
        }
        (baseline / 'manifest.json').write_text(
            json.dumps(manifest, ensure_ascii=False, indent=1),
            encoding='utf-8')
        print(f'baseline updated: {len(styles)} style(s) -> {baseline}')

    if not baseline.is_dir() or not any(baseline.iterdir()):
        fail('no baseline yet — run once with '
                         '--update-baseline to create it, then plain runs '
                         'diff against it')
    manifest_path = baseline / 'manifest.json'
    if manifest_path.exists() and not args.compare_only:
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        if manifest.get('dpi') != args.dpi:
            print(f"warning: baseline was rendered at {manifest.get('dpi')} "
                  f'dpi, this run at {args.dpi} — expect size diffs')

    report = compare(baseline, current, state / 'diff', styles,
                     args.threshold)
    meta = {'ran_at': datetime.now(timezone.utc).isoformat(),
            'project': str(project), 'dpi': args.dpi,
            'threshold': args.threshold, 'styles': styles}
    write_reports(state, report, meta)
    t = report['totals']
    print(f"diff: {t['pages']} pages — unchanged {t['unchanged']}, "
          f"changed {t['changed']}, added {t['added']}, "
          f"removed {t['removed']}")
    for s, e in report['styles'].items():
        if e['changed'] or e['added'] or e['removed']:
            worst = (f", worst {e['changed'][0]['page']} "
                     f"{e['changed'][0]['changed_pct']}%"
                     if e['changed'] else '')
            print(f"  {s}: changed {len(e['changed'])}, "
                  f"added {len(e['added'])}, removed {len(e['removed'])}{worst}")
    print(f'report: {state / "report.md"}')
    if args.fail_on_diff and (t['changed'] or t['added'] or t['removed']):
        sys.exit(1)


if __name__ == '__main__':
    main()
