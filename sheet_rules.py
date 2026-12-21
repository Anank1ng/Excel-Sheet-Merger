"""Copy standard Excel worksheet rules without sharing workbook-specific IDs."""

from copy import deepcopy
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange


def project(ranges, rows, cols, skip_header):
    if rows is None:
        return deepcopy(ranges)
    result = MultiCellRange()
    for area in ranges.ranges:
        rr = [
            new
            for old, new in rows.items()
            if area.min_row <= old <= area.max_row and not (skip_header and new == 1)
        ]
        cc = sorted(
            new for old, new in cols.items() if area.min_col <= old <= area.max_col
        )
        if not rr or not cc:
            continue
        start = previous = cc[0]
        for col in cc[1:] + [None]:
            if col != previous + 1:
                result.add(
                    CellRange(
                        min_col=start,
                        max_col=previous,
                        min_row=min(rr),
                        max_row=max(rr),
                    )
                )
                start = col
            previous = col
    return result


def copy_rules(ws, out, rewrite, rows=None, cols=None, skip_header=False):
    if rows is None or not skip_header:
        out.protection = deepcopy(ws.protection)
    elif (
        ws.protection.sheet or out.protection.sheet
    ) and ws.protection != out.protection:
        raise ValueError(
            "Pengaturan proteksi antar-sheet berbeda. Gunakan Separate Sheets agar masing-masing proteksi tetap berlaku."
        )

    def formula(text):
        if not text:
            return text
        leading = text.startswith("=")
        mapped = rewrite(text if leading else "=" + text)
        return mapped if leading else mapped[1:]

    if rows is None:
        out.data_validations = deepcopy(ws.data_validations)
        out.data_validations.dataValidation = []
    for original in ws.data_validations.dataValidation:
        ranges = project(original.sqref, rows, cols, skip_header)
        if not ranges:
            continue
        check = deepcopy(original)
        check.sqref = ranges
        try:
            check.formula1 = formula(check.formula1)
            check.formula2 = formula(check.formula2)
        except ValueError as e:
            raise ValueError(f"Validasi data {original.sqref}: {e}") from e
        out.add_data_validation(check)

    priority_base = out.conditional_formatting.max_priority
    highest = priority_base
    for block in ws.conditional_formatting:
        ranges = project(block.sqref, rows, cols, skip_header)
        if not ranges:
            continue
        target = deepcopy(block)
        target.sqref = ranges
        target.rules = []
        for original in block.rules:
            rule = deepcopy(original)
            # openpyxl registers the differential style in the destination on save.
            rule.dxfId = None
            rule.priority += priority_base
            highest = max(highest, rule.priority)
            try:
                rule.formula = [formula(f) for f in rule.formula]
                for obj in (rule.colorScale, rule.dataBar, rule.iconSet):
                    if obj:
                        for threshold in obj.cfvo:
                            if threshold.type == "formula":
                                threshold.val = formula(threshold.val)
            except ValueError as e:
                raise ValueError(f"Format bersyarat {block.sqref}: {e}") from e
            out.conditional_formatting.add(target, rule)
    out.conditional_formatting.max_priority = max(
        highest, out.conditional_formatting.max_priority
    )
