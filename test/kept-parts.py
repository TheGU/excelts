"""Re-saves workbooks with ExcelTS and compares their charts, shapes and pivot tables with the originals.

Usage: python3 test/kept-parts.py <folder>...
Run from the repository root after npm run build. The comparison uses canonical XML, relationships
and content types. It decides by its own rules which objects the copy must have.
"""

import hashlib
import importlib
import posixpath
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from io import BytesIO
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
base = importlib.import_module('resave-readback')

OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
RELS = '{http://schemas.openxmlformats.org/package/2006/relationships}'
TYPES = '{http://schemas.openxmlformats.org/package/2006/content-types}'
SHEET = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
DRAWING = '{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}'
MAIN = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
CHART = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
COMPAT = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
ANCHORS = {DRAWING + name for name in ('oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor')}
GRAPHICS = {
    'http://schemas.openxmlformats.org/drawingml/2006/chart': 'chart',
    'http://schemas.microsoft.com/office/drawing/2014/chartex': 'chartex',
    'http://schemas.openxmlformats.org/drawingml/2006/diagram': 'diagram',
}
KEPT_TYPES = {
    OFFICE + '/' + name
    for name in (
        'chart chartUserShapes image hyperlink themeOverride package diagramData diagramLayout '
        'diagramQuickStyle diagramColors pivotCacheDefinition pivotCacheRecords'
    ).split()
} | {
    'http://schemas.microsoft.com/office/2014/relationships/chartEx',
    'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
    'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
    'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
}


class Dropped(Exception):
    """An object that ExcelTS leaves out on purpose."""


class Package:
    def __init__(self, source):
        self.zip = zipfile.ZipFile(source)
        self.names = set(self.zip.namelist())
        types = ET.fromstring(self.zip.read('[Content_Types].xml'))
        self.overrides = {
            item.get('PartName').lstrip('/').lower(): item.get('ContentType')
            for item in types.findall(TYPES + 'Override')
        }
        self.defaults = {
            item.get('Extension').lower(): item.get('ContentType')
            for item in types.findall(TYPES + 'Default')
        }

    def content_type(self, path):
        extension = path.rsplit('.', 1)[-1].lower()
        return self.overrides.get(path.lower()) or self.defaults.get(extension)

    def relationships(self, path):
        folder, name = posixpath.split(path)
        rels = posixpath.join(folder, '_rels', name + '.rels')
        if rels not in self.names:
            return {}
        result = {}
        for item in ET.fromstring(self.zip.read(rels)).findall(RELS + 'Relationship'):
            target, mode = item.get('Target'), item.get('TargetMode', 'Internal')
            if mode == 'Internal' and not target.startswith('#'):
                target = posixpath.normpath(posixpath.join('/', folder, target)).lstrip('/')
            assert item.get('Id') not in result, f'repeated ID in {rels}'
            result[item.get('Id')] = (item.get('Type'), target, mode)
        return result

    def sheets(self):
        """Yields the name and path of each worksheet."""
        rels = self.relationships('xl/workbook.xml')
        root = ET.fromstring(self.zip.read('xl/workbook.xml'))
        for sheet in root.iter(SHEET + 'sheet'):
            kind, path, _ = rels[sheet.get(f'{{{OFFICE}}}id')]
            if kind == OFFICE + '/worksheet':
                yield sheet.get('name'), path

    def formats(self):
        """The number formats and differential formats that pivot tables name by index."""
        root = ET.fromstring(self.zip.read('xl/styles.xml'))
        codes = {
            item.get('numFmtId'): item.get('formatCode')
            for item in root.iterfind(f'{SHEET}numFmts/{SHEET}numFmt')
        }
        styles = []
        for item in root.iterfind(f'{SHEET}dxfs/{SHEET}dxf'):
            for number in item.iter(SHEET + 'numFmt'):
                del number.attrib['numFmtId']
            styles.append(canonical(item))
        return codes, styles


def canonical(element):
    return ET.canonicalize(ET.tostring(element, encoding='unicode'), rewrite_prefixes=True)


def bindings(data):
    """The prefixes of each element in document order. Some attributes name them in their text."""
    scopes, result, pending = [{}], [], []
    for event, value in ET.iterparse(BytesIO(data), events=('start', 'end', 'start-ns')):
        if event == 'start-ns':
            pending.append(value)
        elif event == 'start':
            scopes.append({**scopes[-1], **dict(pending)})
            pending = []
            result.append(scopes[-1])
        else:
            scopes.pop()
    return result


def parse(data):
    root = ET.fromstring(data)
    for element, scope in zip(root.iter(), bindings(data), strict=True):
        for key in ('Requires', COMPAT + 'Ignorable', COMPAT + 'MustUnderstand'):
            if key in element.attrib:
                names = element.get(key).split()
                element.set(key, ' '.join(sorted(scope.get(name, name) for name in names)))
    return root


def describe(package, path, kind, seen=()):
    """Everything a part means, without its path. Two parts with equal results are the same."""
    if path in seen:
        raise Dropped('cycle')
    if path not in package.names:
        raise Dropped('missing part')
    data = package.zip.read(path)
    rels = package.relationships(path)
    if not data.lstrip()[:200].startswith(b'<') and b'<?xml' not in data[:200]:
        return (package.content_type(path), hashlib.sha256(data).hexdigest())
    root = parse(data)
    check(root)
    # Printer settings depend on one computer.
    for element in root.iter(CHART + 'pageSetup'):
        element.attrib.pop(f'{{{OFFICE}}}id', None)
    if kind == OFFICE + '/pivotCacheDefinition':
        source = root.find(SHEET + 'cacheSource')
        if source is None or source.get('type') == 'external':
            raise Dropped('external pivot source')
    if 'pivot' in kind:
        named_formats(package, root)
    used = resolve(package, path, rels, root, seen)
    for key, (type_, *_) in rels.items():
        # Relationships that the markup does not name, such as chart styles.
        if key not in used and type_ in KEPT_TYPES:
            used[key] = target(package, rels[key], (*seen, path))
    return (package.content_type(path), canonical(root), tuple(sorted(used.items())))


def named_formats(package, root):
    """Replaces the numbers of formats by their meaning, or by nothing if the file has none."""
    codes, styles = package.formats()
    for element in root.iter():
        number = element.get('numFmtId')
        if number and int(number) > 163:
            meaning = codes.get(number)
            element.set('numFmtId', f'code {meaning}') if meaning else element.attrib.pop('numFmtId')
        index = element.get('dxfId')
        if index:
            known = int(index) < len(styles)
            element.set('dxfId', styles[int(index)]) if known else element.attrib.pop('dxfId')
    # They name rules of the sheet by a priority that the writer assigns again.
    for element in root.findall(SHEET + 'conditionalFormats'):
        root.remove(element)


def target(package, rel, seen):
    kind, path, mode = rel
    if kind not in KEPT_TYPES:
        raise Dropped('needs ' + kind.rsplit('/', 1)[-1])
    if kind.endswith('/hyperlink'):
        return (kind, path, mode)
    if mode != 'Internal':
        raise Dropped('external ' + kind.rsplit('/', 1)[-1])
    return (kind, describe(package, path, kind, seen))


def resolve(package, path, rels, root, seen):
    """Finds what each relationship ID leads to."""
    used = {}
    for element in root.iter():
        for key, value in element.attrib.items():
            if key.startswith(f'{{{OFFICE}}}') and value:
                if value not in rels:
                    raise Dropped('missing relationship')
                used[value] = target(package, rels[value], (*seen, path))
    return used


def check(root):
    for element in root.iter():
        if element.tag.endswith('}compatExt'):
            raise Dropped('form control or embedded object')
        if element.tag == MAIN + 'graphicData' and element.get('uri') not in GRAPHICS:
            raise Dropped('graphic ' + element.get('uri', 'without type'))


def label(anchor):
    names = {element.tag.rsplit('}', 1)[-1] for element in anchor.iter()}
    for element in anchor.iter(MAIN + 'graphicData'):
        return GRAPHICS.get(element.get('uri'), 'other graphic')
    return next((name for name in ('grpSp', 'cxnSp', 'sp', 'pic') if name in names), 'other')


def is_picture(anchor):
    return anchor.tag != DRAWING + 'absoluteAnchor' and anchor.find(DRAWING + 'pic') is not None


def drawn(package, path):
    """Yields each object of a drawing except plain pictures, with None in place of those."""
    root = parse(package.zip.read(path))
    rels = package.relationships(path)
    for item in root:
        if item.tag in ANCHORS and is_picture(item):
            yield 'picture', None
            continue
        try:
            check(item)
            used = resolve(package, path, rels, item, ())
            relids(package, rels, item, used)
            for element in item.iter():
                for key in element.attrib:
                    if key.startswith(f'{{{OFFICE}}}') and element.get(key):
                        element.set(key, repr(used[element.get(key)]))
            # The writer rebuilds the four numbers of a corner.
            for corner in [*item.iter(DRAWING + 'from'), *item.iter(DRAWING + 'to')]:
                corner.text = None
                for number in corner:
                    number.text, number.tail = str(int(number.text)), None
            item.tail = None
            yield label(item), canonical(item)
        except Dropped as reason:
            yield label(item), reason


def relids(package, rels, item, used):
    """SmartArt names its cached drawing in the data part, by an ID of the sheet's drawing."""
    for element in item.iter('{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds'):
        data = rels[element.get(f'{{{OFFICE}}}dm')][1]
        root = parse(package.zip.read(data))
        for extension in root.iter():
            if extension.tag.endswith('}dataModelExt'):
                rel = rels[extension.get('relId')]
                used[element.get(f'{{{OFFICE}}}dm')] = (
                    re.sub('relId="[^"]*"', '', repr(used[element.get(f'{{{OFFICE}}}dm')])),
                    target(package, rel, ()),
                )


def pivots(package, path):
    ids = {}
    book = ET.fromstring(package.zip.read('xl/workbook.xml'))
    links = package.relationships('xl/workbook.xml')
    for item in book.iterfind(f'{SHEET}pivotCaches/{SHEET}pivotCache'):
        ids[item.get('cacheId')] = links[item.get(f'{{{OFFICE}}}id')][1]
    for kind, table, _ in package.relationships(path).values():
        if kind != OFFICE + '/pivotTable':
            continue
        try:
            root = parse(package.zip.read(table))
            named_formats(package, root)
            definition = ids.get(root.attrib.pop('cacheId'))
            caches = [
                rel
                for rel in package.relationships(table).values()
                if rel[0] == OFFICE + '/pivotCacheDefinition'
            ]
            assert [rel[1] for rel in caches] == [definition], 'cacheId and relationship differ'
            yield 'pivot table', repr((
                package.content_type(table), canonical(root), target(package, caches[0], ())
            ))
        except Dropped as reason:
            yield 'pivot table', reason


def objects(package):
    result = {}
    for name, path in package.sheets():
        rels = package.relationships(path)
        root = ET.fromstring(package.zip.read(path))
        element = root.find(SHEET + 'drawing')
        items = []
        if element is not None:
            items += drawn(package, rels[element.get(f'{{{OFFICE}}}id')][1])
        result[name] = [*items, *pivots(package, path)]
    return result


def depends_on_2007(package):
    """Excel and LibreOffice read what a chart leaves out in the way of the version named here."""
    if not any(name.startswith('xl/charts/chart') for name in package.names):
        return False
    return any(
        name in package.names and mark in package.zip.read(name)
        for name, mark in (
            ('docProps/app.xml', b'<AppVersion>12.'),
            ('xl/workbook.xml', b' lastEdited="4"'),
        )
    )


def validate(package):
    """Every reference inside the written package leads somewhere, and every part has a type."""
    assert len(package.names) == len(package.zip.namelist()), 'repeated part'
    reached = {'[Content_Types].xml'}
    for name in package.names:
        assert name == '[Content_Types].xml' or package.content_type(name), f'no type: {name}'
        if not name.endswith('.rels'):
            continue
        reached.add(name)
        folder, file = posixpath.split(name)
        source = posixpath.join(posixpath.dirname(folder), file[: -len('.rels')])
        rels = package.relationships(source)
        for _, path, mode in rels.values():
            if mode == 'Internal' and not path.startswith('#'):
                assert path in package.names, f'{source} refers to {path}'
                reached.add(path)
        if source.endswith('.xml'):
            for element in ET.fromstring(package.zip.read(source)).iter():
                for key, value in element.attrib.items():
                    if key.startswith(f'{{{OFFICE}}}') and value:
                        assert value in rels, f'{source} has no {value}'
    lost = [name for name in package.names - reached if not name.startswith('xl/media/')]
    assert not lost, f'nothing refers to {lost}'
    for path in package.names:
        if re.fullmatch(r'xl/drawings/drawing\d+\.xml', path):
            root = ET.fromstring(package.zip.read(path))
            taken = Counter(
                element.get('id')
                for anchor in root
                if is_picture(anchor)
                for element in anchor.iter(DRAWING + 'cNvPr')
            )
            others = {
                element.get('id')
                for anchor in root
                if not is_picture(anchor)
                for element in anchor.iter(DRAWING + 'cNvPr')
            }
            assert not taken.keys() & others, f'a picture shares its ID in {path}'


def readable(path):
    """What openpyxl finds: the kind and place of each chart, and the name of each pivot table."""
    book = openpyxl.load_workbook(path)
    return {
        sheet.title: (
            sorted((type(c).__name__, c.anchor._from.row, c.anchor._from.col) for c in sheet._charts),
            sorted((p.name, p.cache.cacheSource.type) for p in sheet._pivots),
        )
        for sheet in book.worksheets
    }


def compare(job):
    source, copy, error = job
    counts, problems = Counter(), []
    try:
        before = objects(Package(source))
    except Exception as caught:  # noqa: BLE001 - a broken original is reported as such
        return counts, [], f'{type(caught).__name__}: {caught}'
    old = depends_on_2007(Package(source))
    found = [kind for items in before.values() for kind, _ in items if kind != 'picture']
    if error:
        return counts, [f're-save failed: {error}'] if found else [], None
    try:
        package = Package(copy)
        validate(package)
        after = objects(package)
        if old and any(kind == 'chart' for items in after.values() for kind, _ in items):
            assert depends_on_2007(package), 'the version of Excel is lost'
    except Exception as caught:  # noqa: BLE001
        return counts, [f'bad copy: {type(caught).__name__}: {caught}'], None
    # Sheet names can lose characters. Their order stays.
    for (name, items), copied in zip(before.items(), after.values(), strict=True):
        for kind, state in items:
            if isinstance(state, Dropped):
                counts[kind, f'dropped: {state}'] += 1
        expected = [item for item in items if not isinstance(item[1], Dropped)]
        if [kind for kind, _ in expected] != [kind for kind, _ in copied]:
            problems.append(
                f'{name}: {Counter(k for k, _ in expected)} became {Counter(k for k, _ in copied)}'
            )
            continue
        for (kind, left), (_, right) in zip(expected, copied, strict=True):
            if left == right:
                if kind != 'picture':
                    counts[kind, 'kept'] += 1
            else:
                at = next((i for i, (a, b) in enumerate(zip(left, right)) if a != b), -1)
                start = max(0, at - 60)
                problems.append(
                    f'{name}: {kind} differs: {left[start:at + 60]!r} / {right[start:at + 60]!r}'
                )
    if found and not problems:
        try:
            left = readable(source)
        except Exception:  # noqa: BLE001
            counts['openpyxl', 'cannot read the original'] += 1
            return counts, problems, None
        try:
            right = readable(copy)
        except Exception as caught:  # noqa: BLE001
            return counts, [f'openpyxl cannot read the copy: {caught}'], None
        if left != right:
            problems.append(f'openpyxl reads {left} and then {right}'[:400])
        counts['openpyxl', 'reads the same charts and pivot tables'] += 1
    return counts, problems, None


def main():
    folders = sys.argv[1:]
    if not folders:
        raise SystemExit('Usage: python3 test/kept-parts.py <folder>...')
    root = Path(__file__).resolve().parent.parent
    if not (root / 'lib' / 'index.js').exists():
        raise SystemExit('Run npm run build first')
    files, skipped = base.collect(folders)
    for file in skipped:
        print(f'skipped, over 5 MB: {file}')
    with tempfile.TemporaryDirectory() as directory:
        pairs = [
            (str(file), str(Path(directory, f'{i}{file.suffix.lower()}')))
            for i, file in enumerate(files)
        ]
        errors = base.resave(pairs, root)
        jobs = [(*pair, error) for pair, error in zip(pairs, errors)]
        with ProcessPoolExecutor(base.WORKERS) as pool:
            results = list(pool.map(compare, jobs, chunksize=8))
    totals, failed, touched = Counter(), 0, 0
    for file, (counts, problems, unreadable) in zip(files, results):
        totals += counts
        touched += any(kind != 'openpyxl' for kind, _ in counts)
        if unreadable:
            print(f'cannot read the original: {file}: {unreadable}')
        for problem in problems:
            failed += 1
            print(f'{file.name}: {problem}')
    print(f'{len(files)} files, {touched} with charts, shapes or pivot tables')
    for (kind, state), count in sorted(totals.items()):
        print(f'{count:6} {kind}: {state}')
    print(f'problems: {failed}')
    return 1 if failed else 0


if __name__ == '__main__':
    sys.exit(main())
