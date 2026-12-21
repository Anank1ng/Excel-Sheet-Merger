"""Merge standard XLSX worksheets. Reject ambiguous formula dependencies."""

import re
from copy import copy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter, quote_sheetname

from sheet_rules import copy_rules
from excel_styles import finalize_styles
from drawing_parts import prepare_source, restore_drawings
from splitter import MAX_INPUT, MAX_EXPANDED, MAX_OUTPUT

INVALID = re.compile(r"[\\/*?:\[\]\x00-\x1f]")
REF = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)")


def check_names(names):
    seen = set()
    for name in names:
        if (
            not name.strip()
            or len(name) > 31
            or INVALID.search(name)
            or name.startswith("'")
            or name.endswith("'")
            or name.casefold() == "history"
        ):
            raise ValueError(
                f"Nama sheet tidak valid: {name!r}. Maksimal 31 karakter, tanpa / \\ ? * : [ ] atau apostrof di ujung."
            )
        if name.casefold() in seen:
            raise ValueError(f"Nama sheet duplikat: {name}")
        seen.add(name.casefold())


def suggest(items, method, prefix="", suffix=""):
    names = []
    seen = {"history"}
    for i, (filename, sheet) in enumerate(items, 1):
        stem = Path(filename).stem
        value = [stem, sheet, f"{stem} - {sheet}", f"Sheet {i:02}", sheet][method]
        base = INVALID.sub("_", prefix + value + suffix).strip(" '") or "Sheet"
        name = base[:31].rstrip(" '")
        count = 1
        while name.casefold() in seen:
            count += 1
            tag = f" ({count})"
            name = base[: 31 - len(tag)] + tag
        seen.add(name.casefold())
        names.append(name)
    return names


def inspect_files(files):
    expanded = 0
    if sum(f.size for f in files) > MAX_INPUT:
        raise ValueError("Total unggahan maksimal 50 MB.")
    result = []
    for f in files:
        with ZipFile(BytesIO(f.getvalue())) as archive:
            expanded += sum(i.file_size for i in archive.infolist())
            if expanded > MAX_EXPANDED or len(archive.infolist()) > 20000:
                raise ValueError("Workbook terlalu besar setelah ekstraksi.")
            for part in archive.namelist():
                if part.lower().startswith(
                    (
                        "xl/pivot",
                        "xl/externallinks",
                        "xl/vba",
                        "xl/embeddings",
                        "xl/querytables",
                        "xl/slicer",
                        "xl/activex",
                        "xl/connections",
                        "xl/model/",
                        "_xmlsignatures",
                    )
                ):
                    raise ValueError(
                        f"{f.name}: {part} belum didukung. Gunakan salinan tanpa objek tersebut."
                    )
        book = load_workbook(BytesIO(f.getvalue()), read_only=True)
        if book.chartsheets:
            raise ValueError("Chart sheet belum didukung.")
        result.append(book.sheetnames)
        book.close()
    return result


def rewrite(cell, mapping, rows=None, cols=None):
    return rewrite_formula(cell.value, mapping, rows, cols)


def rewrite_formula(value, mapping, rows=None, cols=None):
    if not isinstance(value, str):
        raise ValueError("Formula array belum didukung.")
    tokens = Tokenizer(value).items
    for token in tokens:
        if token.type == "FUNC" and token.value.upper().split(".")[-1] in (
            "INDIRECT(",
            "OFFSET(",
        ):
            raise ValueError("Referensi dinamis tidak dapat dipetakan.")
        if token.subtype != "RANGE":
            continue
        sheet, sep, address = token.value.rpartition("!")
        prefix = ""
        if sep:
            key = (
                sheet.strip()[1:-1].replace("''", "'")
                if sheet.startswith("'")
                else sheet
            )
            if key.casefold() not in mapping:
                raise ValueError(
                    f"Sertakan sheet {key} dari file yang sama atau periksa referensinya."
                )
            prefix = quote_sheetname(mapping[key.casefold()]) + "!"
        parts = address.split(":")
        if not all(REF.fullmatch(p) for p in parts):
            if rows is None and re.fullmatch(
                r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+", address
            ):
                token.value = prefix + address
                continue
            raise ValueError(f"Referensi belum didukung: {address}")
        if rows is None:
            token.value = prefix + address
            continue
        converted = []
        coords = []
        for p in parts:
            a, b, c, d = REF.fullmatch(p).groups()
            col, row = column_index_from_string(b), int(d)
            if col not in cols or row not in rows:
                raise ValueError(f"Referensi {p} berada di luar data yang disalin.")
            coords.append((col, row))
            converted.append(f"{a}{get_column_letter(cols[col])}{c}{rows[row]}")
        if len(coords) == 2:
            (x, y), (u, v) = coords
            if rows[v] - rows[y] != v - y or any(
                cols[j] - cols[x] != j - x for j in range(min(x, u), max(x, u) + 1)
            ):
                raise ValueError(
                    "Rentang formula berubah akibat filter atau urutan kolom."
                )
        token.value = prefix + ":".join(converted)
    return "=" + "".join(t.value for t in tokens)


def style(src, dst):
    if src.has_style:
        cache = dst.parent.parent._merge_styles
        key = (id(src.parent.parent), tuple(src._style))
        if key in cache:
            dst._style = copy(cache[key])
            return
        for attr in (
            "font",
            "fill",
            "border",
            "alignment",
            "protection",
            "number_format",
        ):
            setattr(dst, attr, copy(getattr(src, attr)))
        dst._style.quotePrefix = src._style.quotePrefix
        cache[key] = copy(dst._style)


def transfer(src, dst, mapping, rows=None, cols=None, template=None):
    if src.data_type == "f":
        try:
            dst.value = rewrite(src, mapping, rows, cols)
        except ValueError as exc:
            raise ValueError(f"{src.parent.title}!{src.coordinate}: {exc}") from exc
    else:
        dst.value = copy(src.value)
        dst.data_type = src.data_type
    style(template if template is not None else src, dst)
    if src.comment:
        dst.comment = copy(src.comment)
    if src.hyperlink:
        if src.hyperlink.location or (src.hyperlink.target or "").startswith("#"):
            raise ValueError("Tautan internal belum didukung.")
        dst.hyperlink = copy(src.hyperlink)


def dimension(src, dst):
    for key in src:
        dim = copy(src[key])
        dim.parent = dst.worksheet
        dim._style = None
        style(src[key], dim)
        dst[key] = dim


def separate(ws, out, mapping):
    dimension(ws.column_dimensions, out.column_dimensions)
    dimension(ws.row_dimensions, out.row_dimensions)
    out.sheet_format = copy(ws.sheet_format)
    out.sheet_properties = copy(ws.sheet_properties)
    out.views = copy(ws.views)
    out.sheet_view.tabSelected = False
    out.page_setup = copy(ws.page_setup)
    out.page_margins = copy(ws.page_margins)
    out.print_options = copy(ws.print_options)
    out.auto_filter = copy(ws.auto_filter)
    out.print_title_rows = ws.print_title_rows
    out.print_title_cols = ws.print_title_cols
    if ws.print_area:
        out.print_area = [str(r) for r in ws._print_area.ranges]
    for table in ws.tables.values():
        if any(
            col.calculatedColumnFormula or col.totalsRowFormula
            for col in table.tableColumns
        ):
            raise ValueError("Formula Excel Table belum didukung.")
        clone = table
        clone.name = clone.displayName = (
            f"Table_{len(out.parent.worksheets)}_{len(out.tables)+1}"
        )
        out.add_table(clone)
    for (r, c), cell in ws._cells.items():
        transfer(cell, out.cell(r, c), mapping)
    for area in ws.merged_cells.ranges:
        out.merge_cells(str(area))
    copy_rules(ws, out, lambda text: rewrite_formula(text, mapping))
    out.sheet_state = ws.sheet_state


def append_tables(sources, out, opt):
    header, start, skip = opt["header"], opt["start"], opt["skip"]
    if start <= header:
        raise ValueError("Baris data harus setelah header.")
    seen = set()
    cursor = 1
    excluded = 0
    for index, (filename, ws, _) in enumerate(sources):
        last = ws.max_row - skip
        if last < start:
            raise ValueError(f"{filename} / {ws.title}: tidak ada baris data.")
        if any(
            area.max_row >= header and area.min_row <= last
            for area in ws.merged_cells.ranges
        ):
            raise ValueError(
                "Single Sheet memerlukan tabel tanpa sel gabungan di header dan data."
            )
        width = max(
            (
                c
                for (r, c), cell in ws._cells.items()
                if r >= header and r <= last and cell.value is not None
            ),
            default=0,
        )
        if not width or width * last > 3000000:
            raise ValueError("Tabel kosong atau terlalu besar.")
        keys = [
            str(ws.cell(header, c).value or "").strip().casefold()
            for c in range(1, width + 1)
        ]
        if "" in keys or len(set(keys)) != width:
            raise ValueError(f"{filename}: header kosong atau duplikat.")
        if index == 0:
            first = ws
            base = keys
            dimension(ws.column_dimensions, out.column_dimensions)
            extra = [
                label
                for key, label in [
                    ("number", "No."),
                    ("file", "Source File"),
                    ("sheet", "Source Sheet"),
                ]
                if opt.get(key)
            ]
            if width + len(extra) > 16384 or set(base).intersection(
                x.casefold() for x in extra
            ):
                raise ValueError(
                    "Kolom tambahan melebihi batas atau namanya sudah ada."
                )
            for j, label in enumerate(extra, width + 1):
                out.cell(1, j, label)
                out.column_dimensions[get_column_letter(j)].width = 24
        if width != len(base) or (not opt.get("position") and set(keys) != set(base)):
            raise ValueError(
                f"{filename} / {ws.title}: kolom tidak cocok. Periksa header dan jumlah kolom."
            )
        order = {k: i for i, k in enumerate(base, 1)}
        cols = {
            j: j if opt.get("position") else order[k] for j, k in enumerate(keys, 1)
        }
        rows = {header: 1}
        for r in range(start, last + 1):
            values = [None] * width
            for c, d in cols.items():
                cell = ws.cell(r, c)
                values[d - 1] = (
                    (cell.data_type, str(cell.value))
                    if cell.value is not None
                    else None
                )
            key = tuple(values)
            if (opt.get("blank") and not any(values)) or (
                opt.get("dedup") and key in seen
            ):
                excluded += 1
                continue
            if opt.get("dedup"):
                seen.add(key)
            cursor += 1
            if cursor > 1048576:
                raise ValueError("Jumlah baris melebihi batas Excel.")
            rows[r] = cursor
        try:
            copy_rules(
                ws,
                out,
                lambda text: rewrite_formula(
                    text, {ws.title.casefold(): out.title}, rows, cols
                ),
                rows,
                cols,
                bool(index),
            )
        except ValueError as exc:
            raise ValueError(f"{filename} / {ws.title}: {exc}") from exc
        for r, target in rows.items():
            if target == 1 and index:
                continue
            if r in ws.row_dimensions:
                out.row_dimensions[target].height = ws.row_dimensions[r].height
            for c, d in cols.items():
                template = (
                    first.cell(start, d) if opt.get("uniform") and target > 1 else None
                )
                transfer(
                    ws.cell(r, c),
                    out.cell(target, d),
                    {ws.title.casefold(): out.title},
                    rows,
                    cols,
                    template,
                )
                if template is not None and ws.protection.sheet:
                    out.cell(target, d).protection = copy(ws.cell(r, c).protection)
            if target > 1:
                for j, label in enumerate(extra, width + 1):
                    val = {
                        "No.": target - 1,
                        "Source File": filename,
                        "Source Sheet": ws.title,
                    }[label]
                    dest = out.cell(target, j, val)
                    if isinstance(val, str):
                        dest.data_type = "s"
    if cursor == 1:
        raise ValueError("Tidak ada data tersisa.")
    out.freeze_panes = "A2"
    return f"{cursor-1:,} baris data · {excluded:,} baris kosong/duplikat dilewati"


def merge(files, plan, opt=None, progress=None):
    check_names([opt["name"]] if opt else [name for _, _, name in plan])
    books = {}
    sources = []
    maps = {}
    result = Workbook()
    result._merge_styles = {}
    result.remove(result.active)
    cached = {}
    drawings = {}
    selected = {}
    for number, (i, sheet, name) in enumerate(plan, 1):
        if i not in books:
            raw, drawings[i] = prepare_source(files[i])
            books[i] = load_workbook(BytesIO(raw), rich_text=True)
            if opt and opt.get("values"):
                cached[i] = load_workbook(BytesIO(raw), data_only=True)
        if sheet in drawings[i]:
            selected.setdefault(i, []).append((number, drawings[i][sheet]))
        ws = books[i][sheet]
        if opt and opt.get("values"):
            for coord, cell in ws._cells.items():
                if cell.data_type == "f":
                    source = cached[i][sheet].cell(*coord)
                    if source.value is None:
                        raise ValueError(
                            f"{sheet}!{cell.coordinate}: tidak ada hasil rumus tersimpan. Hitung ulang lalu simpan di Excel."
                        )
                    cell.value = source.value
                    cell.data_type = source.data_type
        maps.setdefault(i, {})[sheet.casefold()] = name
        sources.append((files[i].name, ws, name))
    first = sources[0][1].parent
    result.loaded_theme = first.loaded_theme
    result.epoch = first.epoch
    notes = []
    if any(b.loaded_theme != first.loaded_theme for b in books.values()):
        notes.append("Tema file berbeda. Warna dan font mengikuti tema pertama.")
    if opt and any(ws.tables for _, ws, _ in sources):
        notes.append(
            "Excel Table digabung sebagai sel biasa tanpa filter dan gaya tabel."
        )
    if opt:
        summary = append_tables(sources, result.create_sheet(opt["name"]), opt)
    else:
        for j, ((i, _, _), (_, ws, name)) in enumerate(zip(plan, sources), 1):
            try:
                separate(ws, result.create_sheet(name), maps[i])
            except ValueError as exc:
                raise ValueError(f"{files[i].name} / {ws.title}: {exc}") from exc
            if progress:
                progress(j / len(plan))
        visible = next(
            (w for w in result if w.sheet_state == "visible"), result.worksheets[0]
        )
        visible.sheet_state = "visible"
        result.active = visible
        summary = f"{len(plan)} sheet"
    buf = BytesIO()
    result.save(buf)
    if selected and opt:
        notes.append(
            "Single Sheet hanya menumpuk tabel. Gambar, bentuk dan grafik tidak ikut disalin. Gunakan Separate Sheets untuk mempertahankannya."
        )
    elif selected:

        def remap(i, formula):
            return rewrite_formula("=" + formula.lstrip("="), maps[i])[1:]

        buf = restore_drawings(buf, files, selected, remap)
    buf = finalize_styles(buf)
    if buf.tell() > MAX_OUTPUT:
        raise ValueError("Hasil melebihi 150 MB.")
    preview = []
    if opt:
        preview = [
            [str(v) if v is not None else "" for v in row]
            for row in result.active.iter_rows(
                max_row=min(result.active.max_row, 11),
                max_col=min(result.active.max_column, 30),
                values_only=True,
            )
        ]
    return buf.getvalue(), summary, notes, preview
