#!/usr/bin/env python3
"""Verify, in desktop Excel, that an .xlsx file and the page's table are the same table.

Two uses:
  - build.py --xlsx wrote the .xlsx from the table: give the same table as build.py was given (--input, or --base with
    or without --state) and the .xlsx file.
  - build.py --from-xlsx read the table from the .xlsx: add --source, and give the HTML it made (--base) or the JSON
    (--input). What the reader replaced or left out on purpose, and reported, counts as an expected difference
    (scripts/read_xlsx.cjs is run again on the file to know what that was); printing is not compared.

For each sheet it
  1. builds the same cells natively in Excel from the table (the reference; the same builder as verify_excel_paste.py),
  2. opens the .xlsx file read-only in the same hidden Excel,
  3. compares value, type, formula, number format, font, colours, fill, alignment, wrap, indent, merge, link and all four
     borders cell by cell, and compares column widths, row heights, frozen panes, gridlines, zoom, the active sheet,
     pictures and (unless --source) printing with what the page shows (CSS pixels x 0.75 = points),
  4. reports any repair Excel had to make to open the file.

Requires Windows, desktop Excel, PowerShell 7 (pwsh) and Node.js 18+. It starts a hidden Excel and does not use the
clipboard; the user's open workbooks are not touched. Exit code: 0 = no unexpected difference, 1 = unexpected
differences, 2 = cannot run here (not Windows / no Excel / no pwsh).
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.dont_write_bytecode = True  # importing build.py and verify_excel_paste.py must not leave __pycache__ files
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build  # noqa: E402  (same folder)
import verify_excel_paste as paste  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
CHECK = ROOT / 'scripts' / 'excel_check'
# Excel keeps widths and heights in whole screen pixels: one pixel is 0.75pt at 100% display scaling and 0.6pt at 125%.
SIZE_TOLERANCE = 0.8
# Picture positions add up the rounding of every column and row before them.
POSITION_TOLERANCE = 3.0


def width_px(sheet, c):
    widths = sheet.get('colWidths') or []
    return widths[c] if c < len(widths) and widths[c] is not None else 96


def height_px(sheet, r):
    heights = sheet.get('rowHeights') or []
    return heights[r] if r < len(heights) and heights[r] is not None else 22


def fitted_rows(workbook, sheet):
    """The rows (0-based) without a height whose letters need more than the default, as scripts/xlsx.cjs finds them."""
    heights = sheet.get('rowHeights') or []
    base = {**(workbook.get('defaultStyle') or {}), **(sheet.get('defaultStyle') or {})}
    rows = set()
    for address, cell in (sheet.get('cells') or {}).items():
        letters, number = re.fullmatch(r'([A-Z]+)(\d+)', address).groups()
        r, c = int(number) - 1, 0
        for letter in letters:
            c = c * 26 + ord(letter) - 64
        merge = next((m for m in sheet.get('merges') or [] if m['r1'] <= r <= m['r2'] and m['c1'] <= c - 1 <= m['c2']), None)
        if (r < len(heights) and heights[r] is not None) or (merge and merge['r1'] != merge['r2']):
            continue
        style = {**base, **(cell.get('s') or {})}
        shown = cell.get('t') == 'f' or cell.get('v') != ''
        if shown and (style.get('size', 11) > 11 or not merge and style.get('wrap')):
            rows.add(r)
    return rows


def anchor(sheet, picture):
    """The cell (0-based) and offset in px where the picture's top-left corner lies, as scripts/xlsx.cjs places it."""
    r, c, x, y = picture['r'], picture['c'], picture['x'], picture['y']
    while c < sheet['cols'] - 1 and x >= width_px(sheet, c):
        x -= width_px(sheet, c)
        c += 1
    while y >= height_px(sheet, r):
        y -= height_px(sheet, r)
        r += 1
    return r, c, x, y


def as_list(value):
    return value if isinstance(value, list) else [] if value is None else [value]


def page_drawings(workbook, sheet_id):
    """The sheet's pictures and shapes where the page has them (scripts/excel_check/drawings.cjs)."""
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / 'workbook.json'
        path.write_text(json.dumps(workbook, ensure_ascii=False), encoding='utf-8')
        result = subprocess.run(['node', str(CHECK / 'drawings.cjs'), str(path), sheet_id], capture_output=True, check=False)
    if result.returncode != 0:
        raise RuntimeError(result.stderr.decode('utf-8', 'replace'))
    return json.loads(result.stdout.decode('utf-8'))


def check_sheet(workbook, sheet, info, source_notes=None, drawings=None):
    """(unexpected, expected) differences of the sheet's view, sizes, pictures, shapes and printing between Excel and the page.

    source_notes: the reader's notes for this sheet when the .xlsx is the file the table was read from, else None.
    drawings: the sheet's pictures and shapes as scripts/excel_check/drawings.cjs gives them (worked out when not given).
    """
    problems, expected = [], []
    sheet_notes = (source_notes or {}).get('sheet', [])
    col_reason, row_reason = {}, {}
    for n in sheet_notes:
        for c in n.get('cols', []) if n['item'] == 'colWidth' else []:
            col_reason.setdefault(c, n['reason'])
        for r in n.get('rows', []) if n['item'] == 'rowHeight' else []:
            row_reason.setdefault(r, n['reason'])
    reasons = {n['item']: n['reason'] for n in sheet_notes}

    def differ(item, page, excel, why=None):
        (expected if why else problems).append({'item': item, 'page': page, 'excel': excel, **({'reason': why} if why else {})})

    if info['repairs']:
        differ('Excelによる修復', '修復なしで開く', ' / '.join(x[:300] for x in as_list(info['repairs'])))
    names = [s['name'] for s in workbook['sheets']]
    if as_list(info['sheetNames']) != names:
        differ('シートの名前と順番', names, info['sheetNames'])
    active = next(s['name'] for s in workbook['sheets'] if s['id'] == workbook['activeSheet'])
    if info['activeSheet'] != active:
        differ('開いたときのシート', active, info['activeSheet'])
    widths, heights = as_list(info['colWidths']), as_list(info['rowHeights'])
    for c, got in enumerate(widths):
        want = width_px(sheet, c) * 0.75
        if abs(got - want) > SIZE_TOLERANCE:
            letter = paste.col_name(c + 1)
            differ(f'列 {letter} の幅（pt）', want, got, col_reason.get(letter) or reasons.get('colWidthAll'))
    # A written file leaves such rows to Excel to fit (scripts/xlsx.cjs needsHeight); the page fits them on screen.
    fitted = set() if source_notes is not None else fitted_rows(workbook, sheet)
    for r, got in enumerate(heights):
        want = height_px(sheet, r) * 0.75
        if abs(got - want) > SIZE_TOLERANCE:
            fit = 'Excelが中の文字に合わせて決める高さ' if r in fitted else None
            differ(f'{r + 1} 行目の高さ（pt）', want, got, row_reason.get(r + 1) or reasons.get('rowHeightAll') or fit)
    freeze = sheet.get('freeze') or {}
    rows, cols = freeze.get('rows', 0), freeze.get('cols', 0)
    # Excel's SplitRow / SplitColumn count the frozen rows and columns, which start at topRow / leftCol when the panes
    # were frozen while scrolled.
    split_row = rows - freeze.get('topRow', 0) if rows else 0
    split_col = cols - freeze.get('leftCol', 0) if cols else 0
    want_freeze = {'freeze': bool(rows or cols), 'splitRow': split_row, 'splitColumn': split_col} if rows or cols else {'freeze': False}
    got_freeze = {'freeze': info['freeze'], 'splitRow': info['splitRow'], 'splitColumn': info['splitColumn']} if info['freeze'] else {'freeze': False}
    if got_freeze != want_freeze:
        differ('枠の固定', want_freeze, got_freeze, reasons.get('freeze'))
    if info['gridlines'] != (sheet.get('gridlines') is not False):
        differ('枠線の表示', sheet.get('gridlines') is not False, info['gridlines'])
    # Each sheet's own zoom; a sheet without one has the book's (older books have one zoom for every sheet): core.js sheetView.
    zoom = round((sheet.get('view') or {}).get('zoom', (workbook.get('view') or {}).get('zoom', 100)))
    if info['zoom'] != zoom:
        differ('倍率（%）', zoom, info['zoom'], reasons.get('zoom'))
    # Printing (only for files this skill wrote): A4 portrait, every column on one page width, pages down as needed.
    page = info.get('page')
    if page and source_notes is None:
        want_page = {'paperSize': 9, 'orientation': 1, 'zoom': False, 'fitWide': 1, 'fitTall': False}
        got_page = {k: page.get(k) for k in want_page}
        if got_page != want_page:
            differ('印刷の設定（A4縦、すべての列を1ページに印刷）', want_page, got_page)
    # Pictures and shapes, in the order they are drawn, those in groups too (scripts/excel_check/drawings.cjs gives where
    # the page has them): where they are and how large before they are turned, the turn as seen, their own flips, their
    # own text (a text shown from cells, by textLink or bind, is what the cells show, which this does not compute), and
    # what a connector connects. An object's place is its anchor's corner in Excel's columns and rows, and from there
    # its place in its group on the page.
    if drawings is None:
        drawings = page_drawings(workbook, sheet['id'])
    objects, want_list = as_list(info.get('objects')), drawings
    if 'pictures' in reasons:
        got_pictures = [o for o in objects if o.get('picture')]
        if len(got_pictures) != sum(1 for o in want_list if o['kind'] == 'picture'):
            differ('画像の数', sum(1 for o in want_list if o['kind'] == 'picture'), len(got_pictures), reasons['pictures'])
        objects, want_list = [o for o in objects if not o.get('picture')], [o for o in want_list if o['kind'] != 'picture']
    if len(objects) != len(want_list):
        differ('図形と画像の数', len(want_list), len(objects))
    names = {o['name']: i for i, o in enumerate(objects)}
    for i, (want_obj, got) in enumerate(zip(want_list, objects)):
        root = want_obj['root']
        r, c, x, y = anchor(sheet, root)
        lefts, tops = as_list(info.get('colLefts')), as_list(info.get('rowTops'))
        corner_left = (lefts[c] if c < len(lefts) else sum(widths[k] if k < len(widths) else width_px(sheet, k) * 0.75 for k in range(c))) + x * 0.75
        corner_top = (tops[r] if r < len(tops) else sum(heights[k] if k < len(heights) else height_px(sheet, k) * 0.75 for k in range(r))) + y * 0.75
        left, top = corner_left + (want_obj['left'] - root['left']) * 0.75, corner_top + (want_obj['top'] - root['top']) * 0.75
        kind = '画像' if want_obj['kind'] == 'picture' else '図形'
        want = {'種類': kind, '左': left, '上': top, '幅': want_obj['w'] * 0.75, '高さ': want_obj['h'] * 0.75, '回転': want_obj['rotation'] % 360,
                '左右反転': want_obj['flipH'], '上下反転': want_obj['flipV']}
        have = {'種類': '画像' if got.get('picture') else '図形', '左': got['left'], '上': got['top'], '幅': got['width'], '高さ': got['height'], '回転': got['rotation'] % 360,
                '左右反転': got['flipH'] != 0, '上下反転': got['flipV'] != 0}
        if want_obj.get('text') is not None:
            want['文字'], have['文字'] = want_obj['text'], (got.get('text') or '').replace('\r\n', '\n').replace('\r', '\n')
        if want_obj.get('name') is not None and 'name' in got:
            want['名前'], have['名前'] = want_obj['name'], got['name']
        if 'fill' in want_obj and 'fill' in got:
            # Excel gives a colour as one number, blue first (BGR).
            colour = lambda v: v if v in ('none', None) else '#%02x%02x%02x' % (v & 255, (v >> 8) & 255, (v >> 16) & 255)
            want['塗り'], have['塗り'] = want_obj['fill'], colour(got['fill'])
            want['枠線'], have['枠線'] = want_obj['line'], colour(got['line'])
            if want_obj['line'] != 'none':
                want['枠線の太さ'], have['枠線の太さ'] = want_obj['lineWidth'], got.get('lineWeight')
        for end in ('from', 'to'):
            label = '始点のつながり' if end == 'from' else '終点のつながり'
            link, made = want_obj.get(end), got.get(end)
            want[label] = [link['index'] + 1, link['site']] if link else None
            have[label] = [names[made['name']] + 1 if made['name'] in names else made['name'], made['site']] if made else None
        tolerance = {'左': POSITION_TOLERANCE, '上': POSITION_TOLERANCE, '幅': SIZE_TOLERANCE, '高さ': SIZE_TOLERANCE, '回転': 0.5, '枠線の太さ': 0.05}
        bad = [k for k in want if (min(abs(want[k] - have[k]), 360 - abs(want[k] - have[k])) > tolerance[k] if k == '回転' else
                                   abs(want[k] - have[k]) > tolerance[k] if k in tolerance else want[k] != have[k])]
        # A connector connected to shapes in columns or rows the page sizes otherwise (told above) is routed again between
        # them where the page has them, as Excel would route it if those columns or rows changed.
        rerouted = (want_obj.get('from') or want_obj.get('to')) and set(bad) <= {'左', '上', '幅', '高さ'} and (col_reason or row_reason or 'colWidthAll' in reasons or 'rowHeightAll' in reasons)
        if bad:
            differ(f'{kind} {i + 1}（{want_obj["id"]}）の' + '・'.join(bad), want, have,
                   '列の幅か行の高さが Excel と違うので、つないだ図形の間を結び直した' if rerouted else None)
    return problems, expected


def page_font(workbook, sheet, address):
    """The font name the page gives the cell: the book's default style, then the sheet's, then the cell's own."""
    style = {**(workbook.get('defaultStyle') or {}), **(sheet.get('defaultStyle') or {}), **((sheet['cells'].get(address) or {}).get('s') or {})}
    return style.get('font', 'Yu Gothic')


def split_cells(unexpected, workbook, sheet, source_notes=None):
    """(unexpected, conflicts, expected) of the cell differences verify_excel_paste.compare found.

    conflicts are borders two neighbouring cells give differently (a data problem Excel cannot keep); expected are the
    fields the reader replaced on purpose (source_notes: its notes for the sheet; None for a file this skill wrote).
    A cell whose text needs another font for some characters (Japanese text in Arial) has no single font name when it is
    built in Excel; when the file's font is then the page's, that is no difference.
    """
    notes = (source_notes or {}).get('cells', {})
    replaced = {a: {f for n in ns for f in n['fields']} for a, ns in notes.items()}
    why = {a: '、'.join(dict.fromkeys(n['reason'] for n in ns)) for a, ns in notes.items()}
    cells, conflicts, expected = [], [], []
    for d in unexpected:
        if d['field'] == 'font' and d['excel'] is None and d['pasted'] == page_font(workbook, sheet, d['cell']):
            continue
        if d['field'] in replaced.get(d['cell'], set()):
            expected.append({**d, 'reason': why[d['cell']]})
        elif 'cause' in d:
            conflicts.append(d)
        else:
            cells.append(d)
    return cells, conflicts, expected


def reader_notes(xlsx):
    """What scripts/read_xlsx.cjs replaced or left out, by sheet name: {cells: {A1: [{fields, reason}]}, sheet: [...]}."""
    result = subprocess.run(['node', str(ROOT / 'scripts' / 'read_xlsx.cjs'), str(xlsx)], capture_output=True, check=False)
    if result.returncode:
        raise ValueError(result.stderr.decode('utf-8', 'replace').strip())
    return json.loads(result.stdout.decode('utf-8'))['notes']


def load_workbook(args):
    """The table the .xlsx file was made from, read as build.py read it: the shorthand of --input made into cells, or
    the HTML (--base) with the state applied (--state)."""
    if args.input:
        return build.read_input(args.input)
    workbook = build.apply_state(args.base, args.state, mode='verify') if args.state else build.read_base(args.base)
    build.validate(workbook)
    return workbook


def main():
    build.utf8_output()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--xlsx', required=True, type=Path, help='build.py --xlsx で書き出したファイル（--source なら、HTMLを作った元のファイル）')
    ap.add_argument('--input', type=Path, help='ブック JSON')
    ap.add_argument('--base', type=Path, help='このスキルで生成した HTML')
    ap.add_argument('--state', type=Path, help='ブラウザーで編集した後の状態テキスト（xlsx をこれで作ったとき）')
    ap.add_argument('--source', action='store_true', help='--xlsx が、build.py --from-xlsx でHTMLを作った元のファイルのとき')
    ap.add_argument('--out', help='結果フォルダ（省略時は一時フォルダ）')
    args = ap.parse_args()
    if bool(args.input) == bool(args.base) or (args.state and not args.base):
        ap.error('--input か --base（xlsx を状態テキストで作ったなら --state も）を、build.py と同じに指定してください。')
    if sys.platform != 'win32' or not shutil.which('pwsh') or not shutil.which('node'):
        print('この環境では検証できません（Windows、PowerShell 7 の pwsh、Node.js、デスクトップ版 Excel が必要）。', file=sys.stderr)
        return 2
    if not args.xlsx.is_file():
        print(f'エラー: xlsx ファイルがありません: {args.xlsx}', file=sys.stderr)
        return 1
    try:
        workbook = load_workbook(args)
        import_notes = reader_notes(args.xlsx) if args.source else None
    except (ValueError, KeyError, TypeError, OSError) as exc:
        print('エラー: ' + str(exc), file=sys.stderr)
        return 1

    out = Path(args.out) if args.out else Path(tempfile.mkdtemp(prefix='excel-xlsx-check-'))
    out.mkdir(parents=True, exist_ok=True)
    wb_path = out / 'workbook.json'
    wb_path.write_text(json.dumps(workbook, ensure_ascii=False), encoding='utf-8')
    pwsh = ['pwsh', '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', str(CHECK / 'excel.ps1')]
    summary, total = [], 0
    for sheet in workbook['sheets']:
        base = out / re.sub(r'[^\w-]', '_', sheet['id'])
        # The range and the notes on borders that two neighbouring cells give differently (a data problem Excel cannot
        # keep). The other notes are about pasting and do not apply to a file.
        info = json.loads(paste.run(['node', str(CHECK / 'clipboard.cjs'), str(wb_path), sheet['id'], paste.used_range(sheet), str(base) + '.range'], '範囲の計算'))
        meta = json.loads(Path(str(base) + '.range.notes.json').read_text(encoding='utf-8'))
        notes = {a: kind for a, kind in meta['notes'].items() if kind == 'border-conflict'}
        box = ['-R1', str(meta['r1']), '-C1', str(meta['c1']), '-R2', str(meta['r2']), '-C2', str(meta['c2'])]
        try:
            paste.run(pwsh + ['-Mode', 'xlsx', '-Workbook', str(wb_path), '-Sheet', sheet['id'], '-Xlsx', str(args.xlsx.resolve()), '-SheetName', sheet['name'],
                              '-Rows', str(sheet['rows']), '-Cols', str(sheet['cols']), '-Out', str(base)] + box, 'Excel での照合')
        except RuntimeError as exc:
            if 'Excel.Application' in str(exc) or '80040154' in str(exc):
                print('デスクトップ版 Excel を起動できません。この環境では検証できません。', file=sys.stderr)
                return 2
            raise
        unexpected, _, _ = paste.compare(str(base) + '.native.json', str(base) + '.xlsx.json', notes)
        source_notes = (import_notes or {}).get(sheet['name'], {'cells': {}, 'sheet': []}) if args.source else None
        cells, conflicts, expected = split_cells(unexpected, workbook, sheet, source_notes)
        sheet_info = json.loads(Path(str(base) + '.sheet.json').read_text(encoding='utf-8-sig'))
        drawings = json.loads(paste.run(['node', str(CHECK / 'drawings.cjs'), str(wb_path), sheet['id']], '図形の位置の計算'))
        sheet_problems, sheet_expected = check_sheet(workbook, sheet, sheet_info, source_notes, drawings)
        total += len(cells) + len(sheet_problems)
        summary.append({'sheet': sheet['name'], 'range': info['range'], 'cells': cells, 'conflicts': conflicts, 'sheetProblems': sheet_problems,
                        'expected': expected + sheet_expected, 'pageSetupRead': bool(sheet_info.get('page'))})

    what = 'HTMLを作った元の xlsx' if args.source else 'xlsx'
    lines = ['# xlsx 検証', '', f'Excel（デスクトップ版）で、表を直接作った状態と、{what}を開いた状態をセルごとに比べた。'
             '列幅・行の高さ・枠の固定・枠線・倍率・画像は、HTML の値（px × 0.75 = pt）と比べた。', '']
    for s in summary:
        lines += [f'## {s["sheet"]}（{s["range"]}）', '', f'- セルの想定外の差: {len(s["cells"])} 件', f'- シートの想定外の差: {len(s["sheetProblems"])} 件',
                  f'- 仕様どおりの差（読み込みで置き換えた所）: {len(s["expected"])} 件', '']
        if s['cells']:
            lines += [f'| セル | 項目 | Excel で作った表 | {what} |', '|---|---|---|---|']
            lines += [f'| {d["cell"]} | {d["label"]} | {d["excel"]!r} | {d["pasted"]!r} |' for d in s['cells'][:200]] + ['']
        if s['sheetProblems']:
            lines += [f'| 項目 | HTML | {what}を開いた Excel |', '|---|---|---|']
            lines += [f'| {d["item"]} | {d["page"]!r} | {d["excel"]!r} |' for d in s['sheetProblems'][:200]] + ['']
        if s['expected']:
            lines += ['仕様どおりの差:', ''] + [f'- {d.get("cell", "")} {d.get("label", d.get("item", ""))}：{d["reason"]}' for d in s['expected'][:200]] + ['']
        if s['conflicts']:
            lines += ['隣り合うセルの同じ境界に、異なる罫線を指定している箇所がある（データの問題）。Excel はセルの辺ごとに線を1本しか持てない。', '']
            lines += [f'- {d["cell"]}（{d["label"]}）' for d in s['conflicts'][:50]] + ['']
    report = out / 'report.md'
    report.write_text('\n'.join(lines), encoding='utf-8')
    (out / 'report.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
    for s in summary:
        print(f'{s["sheet"]} {s["range"]}: セルの想定外の差 {len(s["cells"])} 件 / シートの想定外の差 {len(s["sheetProblems"])} 件'
              + (f' / 仕様どおりの差 {len(s["expected"])} 件' if s['expected'] else '')
              + (f' / 罫線の食い違い {len(s["conflicts"])} 件' if s['conflicts'] else '')
              + ('' if s['pageSetupRead'] or args.source else ' / 印刷の設定は読めなかった（プリンターがない環境など）'))
    print(f'報告: {report}')
    return 1 if total else 0


if __name__ == '__main__':
    sys.exit(main())
