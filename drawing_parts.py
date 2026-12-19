"""Keep original worksheet drawing XML and media outside openpyxl's lossy round-trip."""

from io import BytesIO
from pathlib import PurePosixPath
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET

from splitter import (
    CT,
    MAIN,
    REL,
    is_external,
    parse,
    relationship_kind,
    relpath,
    target_path,
    xml,
)

PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "[Content_Types].xml"
BOOK = "xl/workbook.xml"


def links(archive, part):
    path = relpath(part)
    return parse(archive.read(path)) if path in archive.NameToInfo else ()


def worksheet_drawings(archive):
    sheets = {
        rel.get("Id"): target_path(BOOK, rel.get("Target"))
        for rel in links(archive, BOOK)
        if relationship_kind(rel) == "worksheet"
    }
    found = {}
    for tab in parse(archive.read(BOOK)).findall(f"{{{MAIN}}}sheets/{{{MAIN}}}sheet"):
        part = sheets.get(tab.get(f"{{{REL}}}id"))
        if not part:
            continue
        for rel in links(archive, part):
            if relationship_kind(rel) == "drawing":
                if is_external(rel) or tab.get("name") in found:
                    raise ValueError(
                        "Relasi drawing eksternal atau ganda belum didukung."
                    )
                found[tab.get("name")] = target_path(part, rel.get("Target"))
    return found


def prepare_source(file):
    raw = file.getvalue()
    with ZipFile(BytesIO(raw)) as archive:
        found = worksheet_drawings(archive)
        if not found:
            return raw, found
        # Avoid parsing unsupported shapes or recompressing images in openpyxl.
        out = BytesIO()
        with ZipFile(out, "w", ZIP_DEFLATED) as target:
            for path in archive.namelist():
                if path.startswith(("xl/media/", "xl/charts/", "xl/drawings/drawing")):
                    continue
                data = archive.read(path)
                if path.startswith("xl/worksheets/_rels/") and path.endswith(".rels"):
                    root = parse(data)
                    for rel in list(root):
                        if relationship_kind(rel) == "drawing":
                            root.remove(rel)
                    data = xml(root)
                target.writestr(path, data)
        return out.getvalue(), found


def copy_parts(src, index, selected, parts, types, remap):
    content = parse(src.read(TYPES))
    overrides = {
        x.get("PartName"): x.get("ContentType") for x in content if x.get("PartName")
    }
    defaults = {
        x.get("Extension").lower(): x.get("ContentType")
        for x in content
        if x.get("Extension")
    }
    copied = {}

    def transfer(path, kind):
        if path in copied:
            return copied[path]
        folder = {
            "drawing": "drawings",
            "image": "media",
            "chart": "charts",
            "chartStyle": "charts",
            "chartColorStyle": "charts",
        }.get(kind)
        if not folder or not path.startswith(f"xl/{folder}/"):
            raise ValueError(
                f"Objek {kind} belum dapat disalin. Periksa objek pada sheet terpilih."
            )
        ext = PurePosixPath(path).suffix.lower()
        mime = overrides.get("/" + path) or defaults.get(ext[1:])
        if not mime or (kind == "image" and not mime.startswith("image/")):
            raise ValueError(f"Tipe objek tidak valid: {path}")
        dest = f"xl/{folder}/merge{index}_{len(copied)}{ext}"
        copied[path] = dest
        ET.SubElement(types, f"{{{CT}}}Override", PartName="/" + dest, ContentType=mime)
        data = src.read(path)
        if kind in ("drawing", "chart"):
            root = parse(data)
            changed = False
            for formula in root.iter("{*}f"):
                if formula.text:
                    formula.text = remap(formula.text)
                    changed = True
            if changed:
                data = xml(root)
        parts[dest] = data
        relations = links(src, path)
        if len(relations):
            for rel in relations:
                child = relationship_kind(rel)
                if is_external(rel):
                    if child == "hyperlink":
                        continue
                    raise ValueError(
                        "Gambar atau grafik dengan sumber eksternal belum didukung."
                    )
                rel.set(
                    "Target",
                    "/" + transfer(target_path(path, rel.get("Target")), child),
                )
            parts[relpath(dest)] = xml(relations)
        return dest

    for number, path in selected:
        drawing = transfer(path, "drawing")
        sheet = f"xl/worksheets/sheet{number}.xml"
        root = parse(parts[sheet])
        rp = relpath(sheet)
        relations = (
            parse(parts[rp])
            if rp in parts
            else ET.Element(f"{{{PACKAGE}}}Relationships", nsmap={None: PACKAGE})
        )
        rid = f"rMergeDrawing{number}"
        ET.SubElement(
            relations,
            f"{{{PACKAGE}}}Relationship",
            Id=rid,
            Type=REL + "/drawing",
            Target="/" + drawing,
        )
        node = ET.Element(f"{{{MAIN}}}drawing", {f"{{{REL}}}id": rid})
        following = {
            "legacyDrawing",
            "legacyDrawingHF",
            "picture",
            "oleObjects",
            "controls",
            "webPublishItems",
            "tableParts",
            "extLst",
        }
        position = next(
            (j for j, elem in enumerate(root) if ET.QName(elem).localname in following),
            len(root),
        )
        root.insert(position, node)
        parts[sheet] = xml(root)
        parts[rp] = xml(relations)


def restore_drawings(buf, files, selected, remap):
    with ZipFile(buf) as archive:
        parts = {part: archive.read(part) for part in archive.namelist()}
    types = parse(parts[TYPES])
    for i, tabs in selected.items():
        with ZipFile(BytesIO(files[i].getvalue())) as source:
            copy_parts(source, i, tabs, parts, types, lambda formula: remap(i, formula))
    parts[TYPES] = xml(types)
    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for path, data in parts.items():
            archive.writestr(path, data)
    return output
