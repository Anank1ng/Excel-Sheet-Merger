from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from pathlib import PurePosixPath
import posixpath
import re
from urllib.parse import unquote

from lxml import etree as ET

MAX_INPUT = 50 * 1024**2
MAX_EXPANDED = 200 * 1024**2
MAX_OUTPUT = 150 * 1024**2
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS = {'s': MAIN}


def parse(data):
    return ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))


def xml(root):
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def relpath(part):
    if not part:
        return '_rels/.rels'
    folder, name = posixpath.split(part)
    return posixpath.join(folder, '_rels', name + '.rels')


def target_path(part, target):
    target = unquote(target.split('#', 1)[0])
    if not target:
        return part
    if target.startswith('/'):
        return posixpath.normpath(target.lstrip('/'))
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def is_external(rel):
    return rel.get('TargetMode', '').lower() == 'external'


def relationship_kind(rel):
    return rel.get('Type', '').rsplit('/', 1)[-1]


def safe_name(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .')
    if re.fullmatch(r'(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])', name):
        name = '_' + name
    return name[:120].rstrip(' .') or 'Sheet'


class ExcelPackage:
    def __init__(self, data):
        if len(data) > MAX_INPUT:
            raise ValueError('Maksimum ukuran file 50 MB.')
        with ZipFile(BytesIO(data)) as z:
            entries = [i for i in z.infolist() if not i.is_dir()]
            if len(entries) > 20000 or sum(i.file_size for i in entries) > MAX_EXPANDED:
                raise ValueError('Ukuran workbook setelah ekstraksi terlalu besar.')
            if len({i.filename for i in entries}) != len(entries):
                raise ValueError('Workbook berisi nama part duplikat.')
            self.parts = {i.filename: z.read(i) for i in entries}
        blocked = ('xl/pivot', 'xl/slicer', 'xl/timeline', 'xl/querytables/', 'xl/externallinks/', 'xl/model/', 'xl/activex/', 'xl/embeddings/', 'xl/richdata/', 'xl/threadedcomments/', 'xl/persons/', 'xl/vbaproject', '_xmlsignatures/')
        if any(n.lower().startswith(blocked) or n.lower() in ('xl/connections.xml', 'xl/metadata.xml') for n in self.parts):
            raise ValueError('Workbook memiliki fitur kompleks yang belum aman dipisah (misalnya pivot, query, external link, macro, atau dynamic array).')
        self.workbook_path = 'xl/workbook.xml'
        self.workbook_rels = relpath(self.workbook_path)
        self.workbook = parse(self.parts[self.workbook_path])
        if self.workbook.tag != '{' + MAIN + '}workbook':
            raise ValueError('Hanya format Excel .xlsx standar yang didukung.')
        self.rels = parse(self.parts[self.workbook_rels])
        self.sheet_list = self.workbook.find('s:sheets', NS)
        if self.sheet_list is None or not len(self.sheet_list):
            raise ValueError('Workbook tidak memiliki sheet.')
        self.by_id = {r.get('Id'): r for r in self.rels}
        self.sheets = []
        for index, sheet in enumerate(self.sheet_list):
            rid = sheet.get('{' + REL + '}id')
            rel = self.by_id.get(rid)
            if rel is None or is_external(rel):
                raise ValueError('Relasi sheet tidak valid.')
            kind = relationship_kind(rel)
            if kind != 'worksheet':
                raise ValueError('Chart sheet atau tipe sheet non-worksheet belum didukung.')
            part = target_path(self.workbook_path, rel.get('Target'))
            if part not in self.parts:
                raise ValueError('Part sheet tidak ditemukan.')
            self.sheets.append({'index': index, 'name': sheet.get('name'), 'state': sheet.get('state', 'visible'), 'rid': rid, 'part': part})
        self.shared_path = next((target_path(self.workbook_path, r.get('Target')) for r in self.rels if relationship_kind(r) == 'sharedStrings' and not is_external(r)), None)

    def _reachable(self, parts):
        keep = {'[Content_Types].xml'}
        visited = set()
        pending = ['']
        while pending:
            part = pending.pop()
            if part in visited:
                continue
            visited.add(part)
            if part:
                if part not in parts:
                    raise ValueError('Workbook memiliki relasi internal yang rusak: ' + part)
                keep.add(part)
            rp = relpath(part)
            if rp not in parts:
                continue
            keep.add(rp)
            for rel in parse(parts[rp]):
                if not is_external(rel):
                    target = target_path(part, rel.get('Target', ''))
                    if target:
                        pending.append(target)
        return keep

    def _trim_strings(self, parts, sheet, path):
        if not self.shared_path:
            return False
        root = parse(parts[self.shared_path])
        items = root.findall('s:si', NS)
        cells = sheet.xpath('.//s:c[@t="s"]/s:v', namespaces=NS)
        used = sorted({int(c.text) for c in cells})
        if any(i < 0 or i >= len(items) for i in used):
            raise ValueError('Shared string index tidak valid.')
        if used == list(range(len(items))):
            return False
        mapping = {old: new for new, old in enumerate(used)}
        for i, item in enumerate(items):
            if i not in mapping:
                root.remove(item)
        root.set('count', str(len(cells)))
        root.set('uniqueCount', str(len(used)))
        changed = False
        for cell in cells:
            old = int(cell.text)
            new = mapping[old]
            if old != new:
                cell.text = str(new)
                changed = True
        parts[self.shared_path] = xml(root)
        return changed

    def split(self, index):
        info = self.sheets[index]
        parts = self.parts.copy()
        wb = parse(parts[self.workbook_path])
        rels = parse(parts[self.workbook_rels])
        sheets = wb.find('s:sheets', NS)
        for i, item in enumerate(list(sheets)):
            if i != index:
                sheets.remove(item)
            else:
                item.attrib.pop('state', None)
        removed = {s['rid'] for s in self.sheets if s['index'] != index}
        for rel in list(rels):
            if rel.get('Id') in removed or relationship_kind(rel) == 'calcChain':
                rels.remove(rel)
        for view in wb.findall('s:bookViews/s:workbookView', NS):
            view.set('activeTab', '0')
            view.set('firstSheet', '0')
        names = wb.find('s:definedNames', NS)
        if names is not None:
            for name in list(names):
                local = name.get('localSheetId')
                if local is not None:
                    if local != str(index):
                        names.remove(name)
                    else:
                        name.set('localSheetId', '0')
            if not len(names):
                wb.remove(names)
        parts[self.workbook_path] = xml(wb)
        parts[self.workbook_rels] = xml(rels)
        path = info['part']
        sheet = parse(parts[path])
        changed = self._trim_strings(parts, sheet, path)
        for view in sheet.findall('s:sheetViews/s:sheetView', NS):
            if view.get('tabSelected') not in ('1', 'true'):
                view.set('tabSelected', '1')
                changed = True
        if changed:
            parts[path] = xml(sheet)
        if 'docProps/app.xml' in parts:
            props = parse(parts['docProps/app.xml'])
            for child in list(props):
                if ET.QName(child).localname in ('HeadingPairs', 'TitlesOfParts'):
                    props.remove(child)
            parts['docProps/app.xml'] = xml(props)
        keep = self._reachable(parts)
        for other in self.sheets:
            if other['index'] != index and other['part'] in keep:
                raise ValueError('Sheet lain masih dibutuhkan oleh relasi internal workbook.')
        types = parse(parts['[Content_Types].xml'])
        for item in list(types):
            if item.tag == '{' + CT + '}Override' and unquote(item.get('PartName', '').lstrip('/')) not in keep:
                types.remove(item)
        parts['[Content_Types].xml'] = xml(types)
        output = BytesIO()
        with ZipFile(output, 'w', ZIP_DEFLATED) as z:
            for part, data in parts.items():
                if part in keep:
                    z.writestr(part, data)
        return output.getvalue()

    def filenames(self, indices, prefix=''):
        used = set()
        result = []
        for index in indices:
            base = safe_name(prefix + self.sheets[index]['name'])
            name = base + '.xlsx'
            n = 2
            while name.casefold() in used:
                name = f'{base} ({n}).xlsx'
                n += 1
            used.add(name.casefold())
            result.append((index, name))
        return result


def split_selected(package, plan, progress=None):
    files = []
    total = 0
    archive = BytesIO()
    with ZipFile(archive, 'w') as z:
        for i, (index, name) in enumerate(plan):
            data = package.split(index)
            total += len(data)
            if total > MAX_OUTPUT:
                raise ValueError('Total output melebihi 150 MB. Pilih lebih sedikit sheet.')
            z.writestr(name, data)
            files.append((name, data))
            if progress:
                progress(i + 1, len(plan))
    return files, archive.getvalue()
