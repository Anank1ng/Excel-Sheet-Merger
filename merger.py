from copy import copy, deepcopy
from io import BytesIO
from zipfile import ZipFile
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from theme_support import ThemeResolver


def read_workbook(data):
    with ZipFile(BytesIO(data)) as z:
        if sum(i.file_size for i in z.infolist()) > 300 * 1024**2:
            raise ValueError('Ukuran workbook setelah ekstraksi melebihi 300 MB.')
        names = z.namelist()
        if any(n.startswith(('xl/pivot', 'xl/slicer', 'xl/queryTables/', 'xl/externalLinks/', 'xl/model/', 'xl/activeX/', 'xl/embeddings/')) or n == 'xl/connections.xml' for n in names):
            raise ValueError('Workbook berisi fitur lanjutan yang belum didukung (pivot, koneksi, atau objek tertanam).')
        if any(n.startswith('xl/drawings/') for n in names):
            raise ValueError('Workbook berisi drawing, chart, atau gambar. Penyalinan tanpa kehilangan objek belum didukung.')
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter('always')
        book = load_workbook(BytesIO(data), data_only=False, rich_text=True)
    if caught:
        book.close()
        raise ValueError('Workbook memuat fitur yang berpotensi hilang: ' + str(caught[0].message))
    if book.chartsheets:
        raise ValueError('Chart sheet belum didukung.')
    return book


def unique_title(name, used):
    title = name
    n = 2
    while title.casefold() in used:
        suffix = f' ({n})'
        title = name[:31-len(suffix)] + suffix
        n += 1
    used.add(title.casefold())
    return title


def plan_sheets(books, selections):
    used = set()
    return [(i, title, unique_title(title, used)) for i, book in enumerate(books)
            for title in book.sheetnames if title in selections[i]]


def copy_style(source, target, resolver):
    if source.has_style or resolver.theme_changed or resolver.palette_changed:
        for attr in ('font', 'fill', 'border', 'alignment', 'number_format', 'protection'):
            setattr(target, attr, resolver.resolve(copy(getattr(source, attr))))
        target.quotePrefix = source.quotePrefix
        target.pivotButton = source.pivotButton


def copy_sheet(src, dst, resolver):
    for (row, col), cell in src._cells.items():
        if isinstance(cell, MergedCell):
            continue
        new = dst.cell(row, col)
        new.value = resolver.resolve(deepcopy(cell.value))
        new.data_type = cell.data_type
        copy_style(cell, new, resolver)
        if cell.hyperlink:
            new.hyperlink = copy(cell.hyperlink)
        if cell.comment:
            new.comment = copy(cell.comment)
    for old_dims, new_dims in ((src.row_dimensions, dst.row_dimensions), (src.column_dimensions, dst.column_dimensions)):
        for key, dim in old_dims.items():
            new = copy(dim)
            new.parent = dst
            new._style = None
            copy_style(dim, new, resolver)
            new_dims[key] = new
    for merged in src.merged_cells.ranges:
        dst.merge_cells(str(merged))
    for (row, col), cell in src._cells.items():
        if isinstance(cell, MergedCell):
            copy_style(cell, dst.cell(row, col), resolver)
    for attr in ('sheet_format', 'sheet_properties', 'views', 'auto_filter', 'data_validations', 'protection', 'page_margins', 'page_setup', 'print_options', 'row_breaks', 'col_breaks', 'HeaderFooter'):
        setattr(dst, attr, resolver.resolve(deepcopy(getattr(src, attr))))
    dst.page_setup._parent = dst
    dst.sheet_state = src.sheet_state
    dst.print_area = src.print_area or None
    dst.print_title_rows = src.print_title_rows
    dst.print_title_cols = src.print_title_cols
    for region in src.conditional_formatting:
        for rule in src.conditional_formatting[region]:
            new_rule = resolver.resolve(deepcopy(rule))
            resolver.resolve(new_rule.dxf)
            new_rule.dxfId = None
            dst.conditional_formatting.add(str(region.sqref), new_rule)
    for table in src.tables.values():
        dst.add_table(deepcopy(table))
    dst.defined_names = deepcopy(src.defined_names)


def merge_workbooks(books, selections):
    plan = plan_sheets(books, selections)
    if not plan:
        raise ValueError('Pilih minimal satu sheet.')
    active_books = [books[i] for i in dict.fromkeys(i for i, _, _ in plan)]
    first = active_books[0]
    if not any(books[i][old].sheet_state == 'visible' for i, old, _ in plan):
        raise ValueError('Pilih minimal satu sheet yang tidak tersembunyi.')
    if any(b.defined_names for b in active_books) or any(books[i][old].defined_names for i, old, _ in plan):
        raise ValueError('Defined names kustom belum didukung secara aman.')
    table_names = set()
    for i, old, new in plan:
        ws = books[i][old]
        for table in ws.tables.values():
            key = table.name.casefold()
            if key in table_names:
                raise ValueError(f'Nama tabel duplikat: {table.name}. Ubah nama tabel pada file sumber terlebih dahulu.')
            table_names.add(key)
        formulas = [c.value for c in ws._cells.values() if c.data_type == 'f']
        risky_formula = any(not isinstance(f, str) or any(token in f.upper() for token in ('!', '[', 'INDIRECT', 'CELL(', 'SHEET(', 'SHEETS(')) for f in formulas)
        if risky_formula and (any(a != b for j, a, b in plan if j == i) or len(selections[i]) != len(books[i].sheetnames)):
            raise ValueError(f'{old}: terdapat formula dan sheet sumber dihapus atau diganti nama. Proses dibatalkan untuk menghindari perubahan referensi.')
    result = Workbook()
    result.remove(result.active)
    result.loaded_theme = first.loaded_theme
    result.epoch = first.epoch
    result._colors = copy(first._colors)
    resolvers = {i: ThemeResolver(books[i], first) for i, _, _ in plan}
    for i, old, new in plan:
        copy_sheet(books[i][old], result.create_sheet(new), resolvers[i])
    result.active = next(i for i, ws in enumerate(result.worksheets) if ws.sheet_state == 'visible')
    output = BytesIO()
    result.save(output)
    return output.getvalue(), plan
