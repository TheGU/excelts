"""Re-saves workbooks with ExcelTS and compares each copy with its original through openpyxl.

Usage: python3 test/resave-readback.py <folder>...
Run from the repository root after npm run build. Files over 5 MB are skipped and listed.
"""

import json
import queue
import re
import subprocess
import sys
import tempfile
import threading
import warnings
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter

MAX_BYTES = 5 * 1024 * 1024
STALL_SECONDS = 15
WORKERS = 3
MAX_COLUMNS = 16384
FORMAT_PARTS = ('font', 'fill', 'border', 'fmt', 'align', 'prot')

# Files openpyxl opens and ExcelTS rejects on purpose. A listed file that is accepted fails the run.
EXPECTED_REJECTIONS = {
    'missing-bits.xlsx': 'the package has no workbook part, so ExcelJS returns an empty workbook',
}
# Differences ExcelJS shares or the README lists, by file name and kind.
# An entry that no longer occurs in a checked file fails the run.
EXPECTED = {}


def expect(kind, reason, *files):
    EXPECTED.update({(file, kind): reason for file in files})


DEFAULT_FONT = 'as in ExcelJS, the workbook default becomes Calibri 11'
expect(
    'default format',
    DEFAULT_FONT,
    '1519293514-KRISHNAPATNAM_LINE_UP.xlsx',
    'bogus-defined-name.xlsx',
    'dateIssue.xlsx',
    'formulas.xlsx',
    'google-sheets.xlsx',
    'libre-calc-as-excel-2007-365.xlsx',
    'libre-calc-as-office-open-xml-spreadsheet.xlsx',
    'many-columns.xlsx',
    'shared_string_with_escape.xlsx',
    'test-issue-1575.xlsx',
    'test-issue-163.xlsx',
    'test-issue-176.xlsx',
    'test-issue-257.xlsx',
    'test-issue-623.xlsx',
    'default_format02.xlsx',
    'default_format03.xlsx',
    'default_format04.xlsx',
    'default_format05.xlsx',
    'default_format06.xlsx',
    'default_format08.xlsx',
    'default_format09.xlsx',
    'default_format10.xlsx',
    'default_format11.xlsx',
    'default_format12.xlsx',
    'default_format13.xlsx',
    'default_format14.xlsx',
    'default_format15.xlsx',
    'excel2003_style01.xlsx',
    'excel2003_style02.xlsx',
    'excel2003_style03.xlsx',
    'excel2003_style04.xlsx',
    'excel2003_style05.xlsx',
    'excel2003_style06.xlsx',
    'excel2003_style07.xlsx',
    'excel2003_style08.xlsx',
    'technic.xlsx',
    'theme02.xlsx',
    'theme03.xlsx',
    'theme04.xlsx',
)
expect(
    'font',
    'as in ExcelJS, cells without a format take Calibri 11',
    '1519293514-KRISHNAPATNAM_LINE_UP.xlsx',
    'test-issue-623.xlsx',
)
expect(
    'names',
    'as in ExcelJS, names that point to #REF! are dropped',
    '1519293514-KRISHNAPATNAM_LINE_UP.xlsx',
    'test-issue-877.xlsx',
    'test-issue-880.xlsx',
)
expect(
    'names',
    'relative references become absolute; ExcelJS drops the whole name',
    'defined_name03.xlsx',
)
expect(
    'link',
    'as in ExcelJS, the location of a link to another file or page is dropped',
    'hyperlink06.xlsx',
    'hyperlink09.xlsx',
    'hyperlink23.xlsx',
    'hyperlink24.xlsx',
    'hyperlink25.xlsx',
    'hyperlink26.xlsx',
    'hyperlink27.xlsx',
)
expect(
    'value',
    'as in ExcelJS, an empty linked cell is written with an empty string',
    'test-issue-877.xlsx',
)
expect(
    'cf',
    'as the README lists, rules such as beginsWith are left out, as ExcelJS cannot write them',
    'cond_format25.xlsx',
)
expect(
    'print',
    'openpyxl cannot read the whole row or column in the original; ExcelJS writes NaN there',
    'print_area03.xlsx',
    'print_area05.xlsx',
)

# Writes one JSON line per [source, copy] pair read from stdin.
RESAVE = """
import { pathToFileURL } from 'node:url';
const module = await import(pathToFileURL('lib/index.js').href);
const { Workbook } = module.Workbook ? module : module.default;
let input = '';
for await (const chunk of process.stdin) input += chunk;
for (const [source, copy] of JSON.parse(input)) {
  let error = null;
  try {
    const book = new Workbook();
    await book.xlsx.readFile(source);
    await book.xlsx.writeFile(copy);
  } catch (caught) {
    error = String(caught?.message ?? caught).split('\\n')[0].slice(0, 200);
  }
  process.stdout.write(`${JSON.stringify({ error })}\\n`);
}
"""


def resave(pairs, root):
    """Returns one error or None per pair. A stalled or crashed file is recorded as failed."""
    errors = []
    while len(errors) < len(pairs):
        child = subprocess.Popen(
            ['node', '--input-type=module', '-e', RESAVE],
            cwd=root,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
        )
        child.stdin.write(json.dumps(pairs[len(errors) :]).encode())
        child.stdin.close()
        lines = queue.Queue()

        def pump(stream=child.stdout, lines=lines):
            for line in stream:
                lines.put(line)
            lines.put(None)

        threading.Thread(target=pump, daemon=True).start()
        while len(errors) < len(pairs):
            try:
                line = lines.get(timeout=STALL_SECONDS)
            except queue.Empty:
                errors.append(f'no result after {STALL_SECONDS} s')
                break
            if line is None:
                errors.append(f'Node exited with {child.wait()}')
                break
            errors.append(json.loads(line)['error'])
        child.kill()
        child.wait()
    return errors


def color(value):
    if value is None:
        return None
    key = {'rgb': 'rgb', 'theme': 'theme', 'indexed': 'indexed'}.get(value.type, 'auto')
    return (value.type, getattr(value, key), round(value.tint or 0, 6))


def side(value):
    if value is None or value.style is None:
        return None
    return (value.style, color(value.color))


def cell_format(cell):
    font = cell.font
    font_color = color(font.color)
    # Theme color 1 is the text color, which the default Calibri 11 font also has without a color.
    if (font.name, font.sz, font_color) == ('Calibri', 11, ('theme', 1, 0)):
        font_color = None
    fill_type = getattr(cell.fill, 'fill_type', None)
    border = cell.border
    align = cell.alignment
    return (
        (
            font.name,
            font.sz,
            bool(font.b),
            bool(font.i),
            font.u,
            bool(font.strike),
            font.vertAlign,
            font_color,
        ),
        (fill_type, color(getattr(cell.fill, 'fgColor', None)) if fill_type else None),
        tuple(side(getattr(border, x)) for x in ('left', 'right', 'top', 'bottom', 'diagonal')),
        cell.number_format,
        (
            # "general" and "bottom" are the alignments of a cell that names none.
            None if align.horizontal == 'general' else align.horizontal,
            None if align.vertical == 'bottom' else align.vertical,
            align.textRotation or 0,
            bool(align.wrapText),
            align.indent or 0,
            bool(align.shrinkToFit),
        ),
        (cell.protection.locked, cell.protection.hidden),
    )


def text(value):
    # _xHHHH_ is the file format's escape for a character, which openpyxl can leave encoded.
    return re.sub(r'_x([0-9A-Fa-f]{4})_', lambda m: chr(int(m[1], 16)), value)


def plain(value):
    if isinstance(value, str):
        return repr(text(value))
    # 1.0 and 1 are the same number.
    if isinstance(value, float) and value.is_integer():
        return repr(int(value))
    if type(value).__name__ in ('ArrayFormula', 'DataTableFormula'):
        return repr(dict(value.__dict__))
    return repr(value)


def link(value):
    target, location = value.target, value.location
    # "#Sheet!A1" and "Sheet!A1" name the same place in this workbook.
    location = location.removeprefix('#') if location else location
    if target and target.startswith('#') and location in (None, target[1:]):
        target, location = None, target[1:]
    return (target, location, value.tooltip)


def columns(sheet):
    """Column settings as merged ranges, so split and clipped ranges compare equal."""
    spans = []
    for letter, column in sheet.column_dimensions.items():
        first = column.min or openpyxl.utils.column_index_from_string(letter)
        last = min(column.max or first, MAX_COLUMNS)
        settings = (round(column.width, 4), bool(column.hidden), column.outlineLevel or 0)
        spans.append((first, last, settings))
    merged = []
    for first, last, settings in sorted(spans):
        if merged and merged[-1][1] + 1 >= first and merged[-1][2] == settings:
            merged[-1][1] = max(merged[-1][1], last)
        else:
            merged.append([first, last, settings])
    return {
        f'{get_column_letter(first)}:{get_column_letter(last)}': settings
        for first, last, settings in merged
    }


def names(owner):
    return {name: defined.value for name, defined in owner.defined_names.items()}


def validations(sheet):
    return sorted(
        (
            # One validation over several areas applies the same rule as one per area.
            (
                str(area),
                rule.type,
                # "between" is the operator of a validation that names none.
                rule.operator or 'between',
                rule.formula1,
                rule.formula2,
                rule.errorStyle,
                bool(rule.allowBlank),
            )
            for rule in sheet.data_validations.dataValidation
            for area in rule.sqref.ranges
        ),
        key=repr,
    )


def page(setup):
    # The file format's defaults mean the same whether written or left out.
    return (
        setup.orientation or 'portrait',
        setup.paperSize,
        100 if setup.scale is None else setup.scale,
        1 if setup.fitToWidth is None else setup.fitToWidth,
        1 if setup.fitToHeight is None else setup.fitToHeight,
        setup.firstPageNumber,
    )


def snapshot(path):
    """Everything compared: {(kind, sheet): {place: value}} and each sheet's cell formats."""
    book = openpyxl.load_workbook(path, rich_text=True)
    facts = {
        ('sheets', ''): {'': [(s.title, s.sheet_state) for s in book.worksheets]},
        ('names', ''): names(book),
    }
    formats = {}
    default = None
    for sheet in book.worksheets:
        title = sheet.title
        default = cell_format(Cell(sheet))
        values, links, comments, styles = {}, {}, {}, {}
        # Only stored cells: the full grid of a sheet that uses XFD1048576 does not fit in memory.
        for cell in list(sheet._cells.values()):
            place = cell.coordinate
            if cell.value is not None:
                values[place] = plain(cell.value)
            if cell.hyperlink:
                links[place] = link(cell.hyperlink)
                # openpyxl shows the target as the value of an empty linked cell.
                if cell.value in (cell.hyperlink.target, cell.hyperlink.location):
                    values[place] = repr(links[place][0] or links[place][1])
            if cell.comment:
                comments[place] = cell.comment.text
            # A cell left out here has the workbook's default format, like a cell that is absent.
            style = cell_format(cell) if cell.has_style else default
            if style != default:
                styles[place] = style
        rows = {}
        for number, row in sheet.row_dimensions.items():
            settings = (row.height, bool(row.hidden), row.outlineLevel or 0)
            if settings != (None, False, 0):
                rows[number] = settings
        for kind, value in (
            ('value', values),
            ('link', links),
            ('comment', comments),
            ('row', rows),
            ('col', columns(sheet)),
            ('names', names(sheet)),
            ('merge', {'': sorted(str(m) for m in sheet.merged_cells.ranges)}),
            ('filter', {'': sheet.auto_filter.ref}),
            ('freeze', {'': sheet.freeze_panes}),
            ('dv', {'': validations(sheet)}),
            (
                'cf',
                {
                    '': sorted(
                        (str(x.sqref), q.type, q.operator, tuple(q.formula), q.priority)
                        for x in sheet.conditional_formatting
                        for q in x.rules
                    )
                },
            ),
            ('images', {'': len(sheet._images)}),
            (
                'tables',
                {
                    '': sorted(
                        (t.name, t.ref, [c.name for c in t.tableColumns])
                        for t in sheet.tables.values()
                    )
                },
            ),
            (
                'print',
                {'': (str(sheet.print_area), sheet.print_title_rows, sheet.print_title_cols)},
            ),
            ('page', {'': page(sheet.page_setup)}),
            (
                'header',
                {
                    '': (
                        sheet.oddHeader.center.text,
                        sheet.oddHeader.left.text,
                        sheet.oddFooter.center.text,
                    )
                },
            ),
            (
                'protect',
                {
                    '': (
                        sheet.protection.sheet,
                        sheet.protection.password,
                        sheet.protection.hashValue,
                    )
                },
            ),
            ('tab', {'': color(sheet.sheet_properties.tabColor)}),
            ('breaks', {'': [b.id for b in sheet.row_breaks.brk]}),
        ):
            facts[(kind, title)] = value
        formats[title] = styles
    return facts, formats, default


def differences(original, copy):
    """Returns {kind: [(place, original value, copied value), ...]}."""
    found = {}

    def add(kind, sheet, place, before, after):
        where = '!'.join(str(x) for x in (sheet, place) if x != '')
        found.setdefault(kind, []).append((where, before, after))

    (facts, formats, default), (new_facts, new_formats, new_default) = original, copy
    for key in {**facts, **new_facts}:
        before, after = facts.get(key, {}), new_facts.get(key, {})
        for place in {**before, **after}:
            if before.get(place) != after.get(place):
                add(key[0], key[1], place, before.get(place), after.get(place))
    if default and new_default and default != new_default:
        add('default format', '', '', default, new_default)
    for sheet in {**formats, **new_formats}:
        before, after = formats.get(sheet, {}), new_formats.get(sheet, {})
        for place in {**before, **after}:
            # Each side falls back to its own default. A changed default is reported above.
            if place not in before and place not in after:
                continue
            old = before.get(place, default)
            new = after.get(place, new_default)
            for kind, a, b in zip(FORMAT_PARTS, old, new):
                if a != b:
                    add(kind, sheet, place, a, b)
    return found


def compare(pair):
    """Returns (state, detail) for one [source, copy, re-save error]."""
    source, copy, error = pair
    warnings.filterwarnings('ignore')
    try:
        original = snapshot(source)
    except Exception as caught:
        return 'unreadable', f'{type(caught).__name__}: {caught}'[:200]
    if error is not None:
        return 'rejected', error
    try:
        copied = snapshot(copy)
    except Exception as caught:
        return 'bad copy', f'{type(caught).__name__}: {caught}'[:200]
    return 'compared', differences(original, copied)


def collect(folders):
    files, skipped = set(), {}
    for folder in folders:
        root = Path(folder).resolve()
        if not root.is_dir():
            raise SystemExit(f'Not a folder: {folder}')
        for file in root.rglob('*'):
            if file.suffix.lower() not in ('.xlsx', '.xlsm') or not file.is_file():
                continue
            size = file.stat().st_size
            if size > MAX_BYTES:
                skipped[file] = size
            else:
                files.add(file)
    return sorted(files), skipped


def main():
    folders = sys.argv[1:]
    if not folders:
        raise SystemExit('Usage: python3 test/resave-readback.py <folder>...')
    root = Path(__file__).resolve().parent.parent
    if not (root / 'lib' / 'index.js').exists():
        raise SystemExit('Run npm run build before the re-save check')
    files, skipped = collect(folders)
    if not files:
        raise SystemExit('No .xlsx or .xlsm files found')
    if skipped:
        print(f'skipped {len(skipped)} files over 5 MB:')
        for file, size in sorted(skipped.items()):
            print(f'  {file} ({size / 1024 / 1024:.1f} MB)')
    print(f'checking {len(files)} files with ExcelTS and openpyxl {openpyxl.__version__}')
    try:
        import PIL  # noqa: F401
    except ImportError:
        print('Pillow is not installed, so openpyxl cannot compare pictures')

    with tempfile.TemporaryDirectory() as directory:
        pairs = [
            (str(file), str(Path(directory, f'{i}{file.suffix.lower()}')))
            for i, file in enumerate(files)
        ]
        errors = resave(pairs, root)
        jobs = [(*pair, error) for pair, error in zip(pairs, errors)]
        with ProcessPoolExecutor(WORKERS) as pool:
            results = list(pool.map(compare, jobs, chunksize=8))

    problems, expected, occurred, checked = [], {}, set(), set()
    counts = {'compared': 0, 'unreadable': 0, 'rejected': 0, 'bad copy': 0}
    for file, error, (state, detail) in zip(files, errors, results):
        counts[state] += 1
        name = file.name
        if name in EXPECTED_REJECTIONS and error is None:
            problems.append(f'stale expected rejection: {file}')
        if state == 'rejected':
            if name in EXPECTED_REJECTIONS:
                print(f'expected rejection: {file}: {EXPECTED_REJECTIONS[name]}')
            else:
                problems.append(f're-save failed: {file}: {detail}')
        elif state == 'bad copy':
            problems.append(f'openpyxl cannot open the copy: {file}: {detail}')
        elif state == 'compared':
            checked.add(name)
            for kind, entries in sorted(detail.items()):
                if (name, kind) in EXPECTED:
                    occurred.add((name, kind))
                    expected.setdefault((kind, EXPECTED[name, kind]), []).append(name)
                    continue
                place, before, after = min(entries, key=repr)
                more = f' (and {len(entries) - 1} more)' if len(entries) > 1 else ''
                problems.append(
                    f'lost: {file}: {kind} {place}: {before!r:.150} -> {after!r:.150}{more}'
                )
    for name, kind in EXPECTED:
        if name in checked and (name, kind) not in occurred:
            problems.append(f'stale expected entry: {name}: {kind}')

    for (kind, reason), names_found in expected.items():
        print(f'expected {kind} [{len(names_found)}]: {reason}')
    for line in problems:
        print(line)
    print(
        f'compared {counts["compared"]}; openpyxl cannot read {counts["unreadable"]} originals; '
        f'ExcelTS rejected {counts["rejected"]}; problems: {len(problems)}'
    )
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
