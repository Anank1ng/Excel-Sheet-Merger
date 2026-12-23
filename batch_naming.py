"""Filename-only transformations. Workbook bytes are never parsed or saved."""

import re
from collections import Counter
from io import BytesIO
from pathlib import Path
from unicodedata import normalize
from zipfile import ZipFile, ZIP_STORED

from naming import normalize_filename

METHODS = ("Free Text", "Fixed Text", "Sequential List", "Auto Numbering")
NO_ORIGINAL = "Tanpa nama asli"
BASE_METHODS = (NO_ORIGINAL, "Nama asli", "Fixed Text", "Find & Replace")
EXTENSIONS = ("xlsx", "xls", "xlsm", "xlsb")


def natural_key(name):
    # Ignore the extension so Report.xlsx sorts before Report (1).xlsx.
    stem = Path(name).stem
    return tuple(
        (1, int(x)) if x.isascii() and x.isdigit() else (0, x.casefold())
        for x in re.split(r"([0-9]+)", stem)
    )


def sequence(text, count):
    # Preserve missing entries so periods can never silently shift a row.
    values = (
        [v.strip() for v in re.split(r"[,\n\t]", text.replace("\r\n", "\n").strip())]
        if text.strip()
        else []
    )
    if len(values) != count or not all(values):
        raise ValueError(
            f"Butuh {count} nilai, terisi {sum(bool(v) for v in values)} dari {len(values)} posisi. Isi satu nilai per file tanpa posisi kosong."
        )
    return values


def plan_names(originals, edits, base, components, separator):
    count = len(originals)
    errors = []
    columns = []
    for item in components:
        method = item["method"]
        if method == "Sequential List":
            try:
                values = sequence(item["text"], count)
            except ValueError as exc:
                errors.append(f'{item["label"]} — {exc}')
                values = [""] * count
        elif method == "Auto Numbering":
            values = [
                str(item["start"] + i).zfill(item["digits"]) for i in range(count)
            ]
        elif method == "Fixed Text":
            values = [item["text"]] * count
        else:
            values = [row.get(item["id"]) or "" for row in edits]
        columns.append((item["side"], values))
    names = []
    issues = []
    if base["method"] == "Find & Replace" and not base["find"]:
        errors.append("Isi teks yang ingin diganti.")
    for i, (src, row) in enumerate(zip(originals, edits, strict=True)):
        stem, ext = Path(src).stem, Path(src).suffix
        if base["method"] == NO_ORIGINAL:
            stem = ""
        elif base["method"] == "Fixed Text":
            stem = base["text"]
        elif base["method"] == "Find & Replace" and base["find"]:
            stem = stem.replace(base["find"], base["replace"])
        stem = (row.get("base") or "").strip() or stem
        if stem.lower().endswith(ext.lower()):
            stem = stem[: -len(ext)]
        parts = (
            [v[i] for side, v in columns if side == "Prefix"]
            + [stem]
            + [v[i] for side, v in columns if side == "Suffix"]
        )
        final = (row.get("final") or "").strip() or separator.join(
            p.strip() for p in parts if p.strip()
        )
        try:
            if ext[1:].lower() not in EXTENSIONS:
                raise ValueError("Ekstensi Excel tidak didukung.")
            if Path(final).suffix[
                1:
            ].lower() in EXTENSIONS and not final.lower().endswith(ext.lower()):
                raise ValueError(f"Pertahankan ekstensi {ext}.")
            names.append(normalize_filename(final, ext.lower())[: -len(ext)] + ext)
            issues.append("")
        except ValueError as exc:
            names.append(final)
            issues.append(str(exc))
    keys = [normalize("NFC", n).casefold() for n in names]
    totals = Counter(keys)
    for i, key in enumerate(keys):
        if totals[key] > 1 and not issues[i]:
            issues[i] = "Nama duplikat"
    return names, issues, errors


def archive(files, names):
    buf = BytesIO()
    with ZipFile(buf, "w", compression=ZIP_STORED) as z:
        for f, name in zip(files, names, strict=True):
            z.writestr(name, f.getbuffer())
    return buf.getvalue()
