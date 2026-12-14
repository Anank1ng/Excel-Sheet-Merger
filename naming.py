import re

INVALID = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED = re.compile(r'^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)', re.IGNORECASE)


def normalize_filename(value, extension):
    if not isinstance(value, str) or not value.strip():
        raise ValueError('Nama file tidak boleh kosong.')
    name = value.strip()
    if name.lower().endswith(extension):
        name = name[:-len(extension)].strip()
    if not name or name in ('.', '..') or name.endswith('.') or INVALID.search(name):
        raise ValueError('Nama file tidak valid: ' + repr(value))
    if RESERVED.match(name):
        raise ValueError('Nama file merupakan nama khusus Windows: ' + name)
    if len((name + extension).encode('utf-8')) > 240:
        raise ValueError('Nama file terlalu panjang: ' + name)
    return name + extension


def rename_plan(plan, names):
    if len(plan) != len(names):
        raise ValueError('Jumlah nama file tidak sesuai dengan jumlah output.')
    used = set()
    result = []
    for (group, _), value in zip(plan, names):
        name = normalize_filename(value, '.xlsx')
        if name.casefold() in used:
            raise ValueError('Nama file duplikat: ' + name + '. Gunakan nama yang berbeda.')
        used.add(name.casefold())
        result.append((group, name))
    return result
