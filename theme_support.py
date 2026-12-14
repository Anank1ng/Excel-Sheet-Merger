from xml.etree import ElementTree as ET

from openpyxl.styles.colors import Color, COLOR_INDEX
from openpyxl.styles.fonts import Font
from openpyxl.cell.text import InlineFont
from openpyxl.writer.theme import theme_xml
from openpyxl.descriptors.serialisable import Serialisable


class ThemeResolver:
    def __init__(self, book, target):
        self.theme_changed = book.loaded_theme != target.loaded_theme
        self.palette_changed = book._colors != target._colors
        self.palette = book._colors or COLOR_INDEX
        self.colors = {}
        self.fonts = {}
        if self.theme_changed:
            ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
            root = ET.fromstring(book.loaded_theme or theme_xml)
            scheme = root.find('.//a:clrScheme', ns)
            for i, name in enumerate(('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink')):
                entry = scheme.find('a:' + name, ns) if scheme is not None else None
                if entry is not None and len(entry):
                    node = entry[0]
                    value = node.get('lastClr') if node.tag.endswith('sysClr') else node.get('val') if node.tag.endswith('srgbClr') else None
                    if value and len(value) == 6:
                        self.colors[i] = 'FF' + value
            for name in ('major', 'minor'):
                latin = root.find(f'.//a:fontScheme/a:{name}Font/a:latin', ns)
                if latin is not None and latin.get('typeface'):
                    self.fonts[name] = latin.get('typeface')

    def resolve(self, obj):
        if not (self.theme_changed or self.palette_changed):
            return obj
        if isinstance(obj, Color):
            rgb = None
            if obj.type == 'theme' and self.theme_changed:
                rgb = self.colors.get(obj.theme)
            elif obj.type == 'indexed' and self.palette_changed and 0 <= obj.indexed < 64 and obj.indexed < len(self.palette):
                rgb = self.palette[obj.indexed]
            if rgb:
                obj.type = 'rgb'
                obj.rgb = rgb
            return obj
        if isinstance(obj, (Font, InlineFont)) and self.theme_changed and obj.scheme in self.fonts:
            if isinstance(obj, Font):
                obj.name = self.fonts[obj.scheme]
            else:
                obj.rFont = self.fonts[obj.scheme]
            obj.scheme = None
        if isinstance(obj, Serialisable):
            for name in obj.__elements__:
                self.resolve(getattr(obj, name, None))
        elif isinstance(obj, (list, tuple)):
            for item in obj:
                self.resolve(item)
        return obj
