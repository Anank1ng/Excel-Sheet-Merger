"""Make cell formatting explicit for Excel readers that rely on apply flags."""
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED

from splitter import MAIN, parse, xml


def explicit_styles(data):
    root = parse(data)
    xfs = root.find(f"{{{MAIN}}}cellXfs")
    if xfs is None:
        return data
    for xf in xfs:
        for index, flag in (
            ("fillId", "applyFill"),
            ("borderId", "applyBorder"),
            ("numFmtId", "applyNumberFormat"),
            ("fontId", "applyFont"),
        ):
            if int(xf.get(index, "0")) and flag not in xf.attrib:
                xf.set(flag, "1")
    return xml(root)


def finalize_styles(buf):
    output = BytesIO()
    with ZipFile(buf) as src, ZipFile(output, "w", ZIP_DEFLATED) as dst:
        for path in src.namelist():
            data = src.read(path)
            if path == "xl/styles.xml":
                data = explicit_styles(data)
            dst.writestr(path, data)
    return output
