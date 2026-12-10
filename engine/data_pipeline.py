#!/usr/bin/env python3
"""universal-deck data pipeline: one workbook feeds the whole deck.

deck.json declares the sources once, at the top level:

    "data": {"files": {"sales": "data/sales.xlsx", "ops": "data/ops.csv"}}

and any number of slides bind to cells in those files instead of copying
numbers into JSON:

    chart:  "chart": {"type": "bar",
                      "data_ref": {"file": "sales", "sheet": "月度",
                                   "range": "A1:C7"}}
            (or {"file": "sales", "table": "MonthlySales"} for an Excel
            Table, or {"file": "sales", "named_range": "Monthly"})
    table:  "table": {"data_ref": {"file": "sales", "sheet": "区域",
                                   "range": "A1:D6"}, "heat": true}
    kpi:    {"value_ref": {"file": "sales", "sheet": "汇总", "cell": "B2",
                           "format": "{:.0f} 家"}, "label": "门店数",
             "progress": {"pct_ref": {"file": "sales", "sheet": "汇总",
                                      "cell": "B3"}, "target": "目标 158 家"}}

A range's first row is the header: for a chart it is
[category label, series names...] with one row per category (the same
shape as the older per-chart CSV "data_file"); for a table it is the
header row and the rest are body rows. Change a cell, rebuild, and every
slide bound to it updates — the workbook is the single source of truth,
deck.json keeps only the bindings.

Provenance is unchanged: resolution happens before lint/build, so a
resolved KPI number is checked against facts.json exactly like a typed
one, chart/table numbers ride the existing chart-data exemption, and
user_data slides stay exempt and unmarked. A binding is not a source
citation: cited data still needs facts.json + a source line.

.xlsx reading uses openpyxl with data_only=True: formula cells contribute
their cached value from the last Excel save. A formula cell that was
never calculated by Excel has no cached value and is an error, not a
silent zero. Percent-formatted cells read as percent numbers (0.45
formatted as % becomes 45), matching the deck convention that chart
values and KPI percents are written 45, not 0.45.
"""
import csv
import re
from datetime import date, datetime
from pathlib import Path

_REF_KEYS = {'file', 'sheet', 'range', 'table', 'named_range', 'cell', 'format'}
_A1 = re.compile(r'^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$')
_RANGE = re.compile(r'^\$?[A-Za-z]{1,3}\$?[1-9]\d*:\$?[A-Za-z]{1,3}\$?[1-9]\d*$')


class _RefError(Exception):
    pass


def _col_idx(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1  # 0-based


def _parse_cell(ref):
    m = _A1.match(str(ref).strip())
    if not m:
        raise _RefError(f"cell {ref!r} is not an A1 reference like 'B2'")
    return int(m.group(2)) - 1, _col_idx(m.group(1))  # row, col (0-based)


def _parse_range(ref):
    ref = str(ref).strip()
    if _A1.match(ref):  # a single cell is a 1x1 range
        r, c = _parse_cell(ref)
        return r, c, r, c
    if not _RANGE.match(ref):
        raise _RefError(f"range {ref!r} is not an A1 range like 'A1:C7'")
    a, b = ref.split(':')
    r1, c1 = _parse_cell(a)
    r2, c2 = _parse_cell(b)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


class _Source:
    """One registered file: an .xlsx workbook (many sheets) or a .csv
    (one sheet). Grids are lists of rows of (value, number_format)."""

    def __init__(self, name, path):
        self.name, self.path = name, Path(path)
        self._wb = None
        self._csv_rows = None

    def _workbook(self):
        if self._wb is None:
            try:
                import openpyxl
            except ImportError:
                raise _RefError(
                    "reading .xlsx needs openpyxl — pip install -r "
                    "requirements.txt (CSV sources work without it)")
            try:
                self._wb = openpyxl.load_workbook(
                    self.path, data_only=True)
            except Exception as e:
                raise _RefError(f"cannot read workbook {self.path}: {e}")
        return self._wb

    def _sheet(self, sheet):
        wb = self._workbook()
        if sheet is None:
            return wb.worksheets[0]
        if sheet not in wb.sheetnames:
            raise _RefError(
                f"sheet {sheet!r} not in {self.path.name} "
                f"(sheets: {', '.join(wb.sheetnames)})")
        return wb[sheet]

    def _csv_grid(self):
        if self._csv_rows is None:
            with open(self.path, encoding='utf-8-sig', newline='') as f:
                self._csv_rows = [[(c, None) for c in row]
                                  for row in csv.reader(f)]
        return self._csv_rows

    def grid(self, ref):
        """Resolve a ref to a grid of (value, number_format) rows."""
        suffix = self.path.suffix.lower()
        if suffix == '.csv':
            if ref.get('table') or ref.get('named_range'):
                raise _RefError(
                    f"{self.path.name} is a CSV — table/named_range refs "
                    f"need an .xlsx workbook; use sheet+range or cell")
            rows = self._csv_grid()
            return self._slice(rows, ref)
        if suffix not in ('.xlsx', '.xlsm'):
            raise _RefError(
                f"data file {self.path.name}: only .xlsx/.xlsm/.csv "
                f"sources are supported")
        wb = self._workbook()
        if ref.get('table'):
            name = ref['table']
            for ws in wb.worksheets:
                if name in ws.tables:
                    if ref.get('sheet') and ref['sheet'] != ws.title:
                        raise _RefError(
                            f"table {name!r} is on sheet {ws.title!r}, "
                            f"not {ref['sheet']!r}")
                    return self._ws_slice(ws, ws.tables[name].ref)
            raise _RefError(f"Excel table {name!r} not found in "
                            f"{self.path.name}")
        if ref.get('named_range'):
            name = ref['named_range']
            dn = wb.defined_names.get(name)
            if dn is None:
                raise _RefError(f"named range {name!r} not found in "
                                f"{self.path.name}")
            dests = list(dn.destinations)
            if len(dests) != 1:
                raise _RefError(
                    f"named range {name!r} spans {len(dests)} areas — "
                    f"bind one contiguous range per chart/table")
            sheet, coord = dests[0]
            return self._ws_slice(wb[sheet], coord.replace('$', ''))
        ws = self._sheet(ref.get('sheet'))
        if ref.get('cell'):
            r, c = _parse_cell(ref['cell'])
            cell = ws.cell(row=r + 1, column=c + 1)
            return [[(cell.value, cell.number_format)]]
        if ref.get('range'):
            return self._ws_slice(ws, ref['range'])
        raise _RefError("ref needs one of range / table / named_range / cell")

    def _ws_slice(self, ws, range_ref):
        r1, c1, r2, c2 = _parse_range(range_ref)
        return [[(ws.cell(row=r + 1, column=c + 1).value,
                  ws.cell(row=r + 1, column=c + 1).number_format)
                 for c in range(c1, c2 + 1)]
                for r in range(r1, r2 + 1)]

    def _slice(self, rows, ref):
        if ref.get('cell'):
            r, c = _parse_cell(ref['cell'])
            r1, c1, r2, c2 = r, c, r, c
        elif ref.get('range'):
            r1, c1, r2, c2 = _parse_range(ref['range'])
        else:
            raise _RefError("ref needs range or cell")
        out = []
        for r in range(r1, r2 + 1):
            row = rows[r] if r < len(rows) else []
            out.append([row[c] if c < len(row) else (None, None)
                        for c in range(c1, c2 + 1)])
        return out


def _trim(grid):
    """Drop trailing all-empty rows/columns (a range drawn a row too
    tall in Excel should not invent an empty category)."""
    def empty(cell):
        return cell[0] is None or (isinstance(cell[0], str)
                                   and not cell[0].strip())
    while grid and all(empty(c) for c in grid[-1]):
        grid = grid[:-1]
    while grid and grid[0] and all(empty(row[-1]) for row in grid):
        grid = [row[:-1] for row in grid]
    return grid


def _is_percent(fmt):
    return bool(fmt) and '%' in fmt


def _num(cell, where):
    """A grid cell as a chart/KPI number. Percent-formatted cells read
    as percent numbers; text numbers may carry commas and a % sign."""
    v, fmt = cell
    if isinstance(v, bool) or v is None:
        raise _RefError(f"{where}: empty or non-numeric cell — a bound "
                        f"range must hold numbers (a formula cell needs "
                        f"a cached value: open and save in Excel once)")
    if isinstance(v, (int, float)):
        return v * 100 if _is_percent(fmt) else v
    s = str(v).strip().replace(',', '')
    pct = s.endswith('%')
    if pct:
        s = s[:-1].strip()
    try:
        return float(s)
    except ValueError:
        raise _RefError(f"{where}: {v!r} is not a number")


def _minus(text):
    """Bound numbers print with the deck-wide full-width minus − (METHOD
    「数字格式」), not the ASCII hyphen Python formatting emits."""
    return re.sub(r'(?<!\d)-(?=\d)', '−', text)


def _label(cell):
    v, _ = cell
    if v is None:
        return ''
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time().isoformat() == '00:00:00' \
            else v.isoformat(sep=' ')
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return _minus(str(int(v)))
    if isinstance(v, float):
        return _minus(str(v).strip())
    return str(v).strip()


def _display(cell):
    """A grid cell as table text, honoring the cell's own formatting
    where it is unambiguous: percent, thousands grouping, decimals."""
    v, fmt = cell
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, (int, float)):
        if _is_percent(fmt):
            dec = len(fmt.split('%')[0].split('.')[-1].rstrip('0')) \
                if '.' in fmt.split('%')[0] else 0
            return _minus(f"{v * 100:.{dec}f}%")
        if fmt and '#,##0' in fmt:
            dec = sum(ch in '0#' for ch in fmt.split('.')[-1]) \
                if '.' in fmt else 0
            return _minus(f"{v:,.{dec}f}")
        if fmt and re.fullmatch(r'0\.0+', fmt.strip()):
            return _minus(f"{v:.{len(fmt.strip()) - 2}f}")
        return _minus(f"{v:g}")
    return _label(cell)


def _chart_from_grid(grid, where):
    grid = _trim(grid)
    if len(grid) < 2 or len(grid[0]) < 2:
        raise _RefError(f"{where}: chart range needs a header row plus "
                        f"at least one data row and one series column")
    header = [_label(c) for c in grid[0]]
    if any(not h for h in header[1:]):
        raise _RefError(f"{where}: every series column needs a header name")
    cats, series = [], [{'name': header[i], 'values': []}
                        for i in range(1, len(header))]
    for ri, row in enumerate(grid[1:], 2):
        cats.append(_label(row[0]))
        for ci in range(1, len(header)):
            cell = row[ci] if ci < len(row) else (None, None)
            series[ci - 1]['values'].append(
                _num(cell, f"{where} row {ri} col {ci + 1}"))
    if any(not c for c in cats):
        raise _RefError(f"{where}: every category row needs a label")
    return cats, series


def _table_from_grid(grid, where):
    grid = _trim(grid)
    if len(grid) < 2:
        raise _RefError(f"{where}: table range needs a header row plus "
                        f"at least one body row")
    headers = [_label(c) for c in grid[0]]
    if any(not h for h in headers):
        raise _RefError(f"{where}: every table column needs a header")
    rows = [[_display(c) for c in row] for row in grid[1:]]
    return headers, rows


def _sources(deck, base):
    """deck['data']['files'] -> {name: _Source}; errors as strings."""
    spec = deck.get('data') or {}
    files = {}
    if isinstance(spec, dict):
        files = spec.get('files') or {}
        if spec.get('workbook'):  # shorthand for a single workbook
            files = dict(files, workbook=spec['workbook'])
    sources, errors = {}, []
    if not isinstance(files, dict):
        return {}, ["deck: data.files must be an object {name: path}"]
    for name, rel in files.items():
        path = Path(base) / str(rel)
        if not path.exists():
            errors.append(f"deck: data file {name!r} not found: {rel}")
        else:
            sources[name] = _Source(name, path)
    return sources, errors


def _pick(sources, ref, where):
    if not isinstance(ref, dict):
        raise _RefError(f"{where}: ref must be an object, got {ref!r}")
    unknown = set(ref) - _REF_KEYS
    if unknown:
        raise _RefError(f"{where}: unknown ref key(s) "
                        f"{', '.join(sorted(unknown))} — a ref is "
                        f"{{file?, sheet?, range|table|named_range|cell, "
                        f"format?}}")
    name = ref.get('file')
    if name is None:
        if len(sources) == 1:
            name = next(iter(sources))
        elif not sources:
            raise _RefError(f"{where}: no data files declared — add "
                            f"deck-level \"data\": {{\"files\": {{...}}}}")
        else:
            raise _RefError(f"{where}: ref must name its file "
                            f"({', '.join(sorted(sources))})")
    if name not in sources:
        raise _RefError(f"{where}: data file {name!r} is not declared "
                        f"in deck data.files")
    return sources[name]


def resolve_deck(deck, base):
    """Expand every data_ref / value_ref / pct_ref in place.

    Returns a list of error strings (empty on success). Bindings are
    removed as they resolve, so downstream gates never see A1 notation
    as slide text; a failed binding leaves empty data behind and its
    error is the report — callers must not build on errors.
    """
    sources, errors = _sources(deck, base)
    for idx, s in enumerate(deck.get('slides', []), 1):
        lay = s.get('layout', 'bullets')
        tag = f"slide {idx} ({lay})"
        ch = s.get('chart') if isinstance(s.get('chart'), dict) else None
        if ch is not None and 'data_ref' in ch:
            ref = ch.pop('data_ref')
            try:
                if ch.get('data_file'):
                    raise _RefError(f"{tag}: chart has both data_file and "
                                    f"data_ref — one source per chart")
                if ch.get('categories') or ch.get('series'):
                    raise _RefError(f"{tag}: chart has inline "
                                    f"categories/series and a data_ref — "
                                    f"the workbook is the source, delete "
                                    f"the copied numbers")
                src = _pick(sources, ref, tag)
                cats, sers = _chart_from_grid(src.grid(ref), tag)
                ch['categories'], ch['series'] = cats, sers
            except _RefError as e:
                errors.append(str(e))
                ch.setdefault('categories', [])
                ch.setdefault('series', [])
        t = s.get('table') if isinstance(s.get('table'), dict) else None
        if t is not None and 'data_ref' in t:
            ref = t.pop('data_ref')
            try:
                if t.get('headers') or t.get('rows'):
                    raise _RefError(f"{tag}: table has inline headers/rows "
                                    f"and a data_ref — the workbook is "
                                    f"the source, delete the copied cells")
                src = _pick(sources, ref, tag)
                headers, rows = _table_from_grid(src.grid(ref), tag)
                t['headers'], t['rows'] = headers, rows
            except _RefError as e:
                errors.append(str(e))
                t.setdefault('headers', [])
                t.setdefault('rows', [])
        for ki, k in enumerate(s.get('kpis', []) or []):
            if not isinstance(k, dict):
                continue
            if 'value_ref' in k:
                ref = k.pop('value_ref')
                where = f"{tag} KPI {ki}"
                try:
                    if k.get('value'):
                        raise _RefError(f"{where}: KPI has both value and "
                                        f"value_ref — one source per number")
                    src = _pick(sources, ref, where)
                    if not ref.get('cell'):
                        raise _RefError(f"{where}: value_ref needs a cell")
                    cell = src.grid(ref)[0][0]
                    fmt = ref.get('format')
                    if fmt:
                        v = _num(cell, where) \
                            if not isinstance(cell[0], str) else cell[0]
                        try:
                            k['value'] = _minus(str(fmt).format(v))
                        except (ValueError, IndexError, KeyError) as e:
                            raise _RefError(
                                f"{where}: format {fmt!r} does not fit "
                                f"the cell value ({e}) — write it like "
                                f"'{{:.0f}} 家' or '{{}}%'")
                    else:
                        k['value'] = _display(cell)
                    if not k['value']:
                        raise _RefError(f"{where}: bound cell is empty")
                except _RefError as e:
                    errors.append(str(e))
                    k.setdefault('value', '')
            pg = k.get('progress') if isinstance(k.get('progress'), dict) \
                else None
            if pg is not None and 'pct_ref' in pg:
                ref = pg.pop('pct_ref')
                where = f"{tag} KPI {ki} progress"
                try:
                    if 'pct' in pg:
                        raise _RefError(f"{where}: progress has both pct "
                                        f"and pct_ref — one source per number")
                    src = _pick(sources, ref, where)
                    if not ref.get('cell'):
                        raise _RefError(f"{where}: pct_ref needs a cell")
                    v = _num(src.grid(ref)[0][0], where)
                    if abs(v - round(v)) > 1e-9:
                        raise _RefError(
                            f"{where}: pct cell is {v:g}, not a whole "
                            f"percent — round it in the workbook or bind "
                            f"a rounded cell")
                    pg['pct'] = int(round(v))
                except _RefError as e:
                    errors.append(str(e))
                    pg.setdefault('pct', 0)
    return errors
