"""Compare saved XLSX content directly without expanding styled empty rows."""
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET
from math import isclose

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def canonical(node):
    return (node.tag, tuple(sorted((k,v) for k,v in node.attrib.items() if not k.endswith('}uid'))), node.text or '', tuple(canonical(c) for c in node))
def load(path):
    z = ZipFile(path)
    styles = ET.fromstring(z.read('xl/styles.xml'))
    fonts = list(styles.find('s:fonts', NS))
    fills = list(styles.find('s:fills', NS))
    borders = list(styles.find('s:borders', NS))
    numbers = {int(n.attrib['numFmtId']): n.attrib['formatCode'] for n in styles.findall('s:numFmts/s:numFmt', NS)}
    formats = []
    for xf in styles.find('s:cellXfs', NS):
        attrs = dict(xf.attrib)
        for key, table in [('fontId', fonts), ('fillId', fills), ('borderId', borders)]:
            attrs[key] = canonical(table[int(attrs.get(key, 0))])
        fmt = int(attrs.get('numFmtId', 0)); attrs['numFmtId'] = numbers.get(fmt, fmt)
        formats.append((tuple(sorted(attrs.items())), tuple(canonical(c) for c in xf)))
    strings = []
    if 'xl/sharedStrings.xml' in z.namelist():
        strings = [''.join(e.itertext()) for e in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    book = ET.fromstring(z.read('xl/workbook.xml'))
    names = [n.attrib['name'] for n in book.find('s:sheets', NS)]
    rels = {r.attrib['Id']: r.attrib['Target'] for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    paths = [rels[n.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']] for n in book.find('s:sheets', NS)]
    paths = [p.lstrip('/') if p.startswith('/') else 'xl/' + p for p in paths]
    return z, formats, strings, book, names, paths

root = Path(__file__).parent / 'performance-work'
a = load(root / 'baseline.xlsx'); b = load(root / 'optimized.xlsx')
assert a[4] == b[4], 'Sheet order changed'
assert canonical(a[3].find('s:definedNames', NS)) == canonical(b[3].find('s:definedNames', NS)), 'Named ranges changed'
checked = 0
style_pairs = set()
for name, ap, bp in zip(a[4], a[5], b[5]):
    left = ET.fromstring(a[0].read(ap)); right = ET.fromstring(b[0].read(bp))
    lc = {c.attrib['r']: c for c in left.findall('s:sheetData/s:row/s:c', NS)}
    rc = {c.attrib['r']: c for c in right.findall('s:sheetData/s:row/s:c', NS)}
    # Empty unstyled cells have the same visible meaning whether Excel serialized them or not.
    for address in lc.keys() | rc.keys():
        x, y = lc.get(address), rc.get(address)
        def value(c, strings):
            if c is None: return None
            v = c.findtext('s:v', default=None, namespaces=NS)
            if c.attrib.get('t') == 's': return strings[int(v)]
            if v is None: return None
            if c.attrib.get('t', 'n') == 'n': return float(v)
            return v
        xv, yv = value(x, a[2]), value(y, b[2])
        if isinstance(xv, float) and isinstance(yv, float):
            assert isclose(xv, yv, rel_tol=1e-14, abs_tol=0), (name, address, 'value')
        else:
            assert xv == yv, (name, address, 'value', xv, yv)
        xi = int(x.attrib.get('s', 0)) if x is not None else 0
        yi = int(y.attrib.get('s', 0)) if y is not None else 0
        if (xi, yi) not in style_pairs:
            assert a[1][xi] == b[1][yi], (name, address, 'style', xi, yi)
            style_pairs.add((xi, yi))
        checked += 1
    for tag in ['mergeCells', 'autoFilter', 'sheetViews', 'sheetFormatPr', 'cols']:
        x, y = left.find('s:' + tag, NS), right.find('s:' + tag, NS)
        assert (canonical(x) if x is not None else None) == (canonical(y) if y is not None else None), (name, tag)
    xrows = [tuple(sorted(r.attrib.items())) for r in left.findall('s:sheetData/s:row', NS)]
    yrows = [tuple(sorted(r.attrib.items())) for r in right.findall('s:sheetData/s:row', NS)]
    assert xrows == yrows, (name, 'row dimensions')
    assert [canonical(c) for c in left.findall('s:conditionalFormatting', NS)] == [canonical(c) for c in right.findall('s:conditionalFormatting', NS)], (name, 'conditional formatting')
# Comments and conditional fill/font definitions are independent of cell style IDs.
for path in a[0].namelist():
    if path.startswith('xl/comments') and path.endswith('.xml'):
        assert canonical(ET.fromstring(a[0].read(path))) == canonical(ET.fromstring(b[0].read(path))), path
astyle = ET.fromstring(a[0].read('xl/styles.xml')).find('s:dxfs', NS)
bstyle = ET.fromstring(b[0].read('xl/styles.xml')).find('s:dxfs', NS)
assert canonical(astyle) == canonical(bstyle), 'Conditional styles changed'
print(f'PASS {len(a[4])} sheets and {checked:,} serialized cells preserve values, formats, colors, borders, comments, merged ranges, filters, views, named ranges and conditional formatting')
