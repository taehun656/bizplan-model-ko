"""Render and audit the serialized English XLSM, preserving its native Excel objects."""
from copy import deepcopy
import os
import posixpath
import re
import tempfile
from collections import Counter
from functools import lru_cache
from hashlib import sha256
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

HANGUL = re.compile(r"[\u1100-\u11FF\u3130-\u318F\uA960-\uA97F\uAC00-\uD7FF\uFFA0-\uFFDC]")
ESCAPE = re.compile(r"_x([0-9a-fA-F]{4})_")
TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "template.en.xlsm"


STARTER_VBA_SHA256 = "ade2ce36001a98f716b2223c3c83973ebcf7e8134302d67ce4ed293f48628473"


def _macro_sources(binary, audit=None):
    import warnings
    import pyparsing
    with warnings.catch_warnings():
        # Some oletools releases initialize their grammar with deprecated pyparsing aliases.
        # Scope the filter to this parser import; genuine model or extractor warnings still surface.
        parser_warning = getattr(pyparsing, "PyparsingDeprecationWarning", None)
        if parser_warning is not None:
            warnings.simplefilter("ignore", parser_warning)
        from oletools.olevba import VBA_Parser
    parser = VBA_Parser("vbaProject.bin", data=binary)
    try:
        extracted = {}
        for _, _, module, source in parser.extract_macros():
            if audit:
                audit(module, module)
                audit(module, source)
            # Document modules emitted by Excel can contain only Attribute records.
            code = "\n".join(line.rstrip() for line in source.splitlines()
                             if line.strip() and not line.lstrip().startswith("Attribute "))
            if code:
                extracted[module] = code
        if not extracted:
            raise ValueError("No executable VBA modules found")
        return extracted
    finally:
        parser.close()


@lru_cache(maxsize=1)
def _trusted_binary():
    with ZipFile(TEMPLATE) as z:
        return z.read("xl/vbaProject.bin")


def scan_english_package(path, allowed_text=()):
    approved = sorted({v for v in allowed_text if isinstance(v, str) and HANGUL.search(v)},
                      key=len, reverse=True)
    permitted = re.compile("|".join(map(re.escape, approved))) if approved else None
    counts, examples, errors = Counter(), [], []

    def examine(part, location, value, allow_user=True):
        if not value:
            return
        # OOXML string escapes and hyperlink targets can encode characters.
        decoded = ESCAPE.sub(lambda match: chr(int(match[1], 16)), unquote(value))
        if permitted and allow_user:
            decoded = permitted.sub("", decoded)
        bad = HANGUL.findall(decoded)
        if bad:
            counts[part] += len(bad)
            if len(examples) < 15:
                examples.append(f"{part} {location}: " + " ".join(f"U+{ord(c):04X}" for c in bad[:8]))

    with ZipFile(path) as z:
        for part in z.namelist():
            if not part.endswith((".xml", ".vml", ".rels")):
                continue
            root = ET.fromstring(z.read(part))
            allows_source = not (part == "xl/styles.xml" or part.startswith(("xl/theme/", "xl/ctrlProps/")))
            rich_text = set()
            for container in root.iter():
                if container.tag.rsplit("}", 1)[-1] in ("si", "is", "p", "text"):
                    runs = [n for n in container.iter() if n.tag.rsplit("}", 1)[-1] == "t"]
                    if runs:
                        rich_text.update(runs)
                        examine(part, "rich text", "".join(n.text or "" for n in runs), allows_source)
            for node in root.iter():
                tag = node.tag.rsplit("}", 1)[-1]
                if node not in rich_text:
                    examine(part, tag, node.text, allows_source)
                examine(part, tag, node.tail, allows_source)
                for key, value in node.attrib.items():
                    attr = key.rsplit("}", 1)[-1]
                    allows_field = allows_source and not (tag == "dataValidation" and attr in
                                                           {"error", "errorTitle", "prompt", "promptTitle"})
                    examine(part, tag + "@" + attr, value, allows_field)
        if "xl/vbaProject.bin" not in z.namelist():
            errors.append("The English workbook is missing its VBA project.")
        else:
            binary = z.read("xl/vbaProject.bin")
            try:
                trust = _trusted_binary()
                try:
                    actual = _macro_sources(binary, lambda loc, raw: examine("xl/vbaProject.bin", loc, raw, False))
                except ImportError:
                    if binary != trust or sha256(binary).hexdigest() != STARTER_VBA_SHA256:
                        raise
                else:
                    expected = actual if binary == trust else _macro_sources(trust)
                    if actual != expected:
                        errors.append("Executable VBA differs from the English template.")
                    if sha256(trust).hexdigest() != STARTER_VBA_SHA256:
                        errors.append("The English template VBA fingerprint is not the certified starter version.")
            except Exception as exc:
                errors.append("Unable to certify executable English VBA. Install oletools and "
                              f"keep assets/template.en.xlsm with the skill ({type(exc).__name__}).")
    if approved:
        from english_provenance import source_collisions
        for sheet, address, disputed in source_collisions(path, approved):
            counts["worksheet provenance"] += len(HANGUL.findall(disputed))
            if len(examples) < 15:
                examples.append(f"{sheet}!{address}: fixed caption conflicts with an input label.")
    return {"characters": sum(counts.values()), "parts": dict(counts),
            "examples": examples, "errors": errors}


# Keep the original XML namespace prefixes. Excel extension parts use those prefixes
# inside mc:Ignorable and mc:Requires values as well as in element names.
_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_CELL = re.compile(r"^\$?([A-Z]+)\$?(\d+)$")
_SHEET_RANGE = re.compile(r"^(?:'((?:[^']|'')+)'|([^!]+))!(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$")
_OFFICE_TEXT = {
    "표준": "Normal", "하이퍼링크": "Hyperlink", "워크시트": "Worksheets",
    "이름 지정된 범위": "Named Ranges", "Office 테마": "Office Theme",
    "차트_연도별매출": "Chart_AnnualRevenue", "차트_브리지": "Chart_RevenueBridge",
    "차트_DSCR": "Chart_Scenarios", "차트_월별": "Chart_MonthlyResults",
    "차트_현금차입": "Chart_CashAndDebt", "현재_통합_문서": "ThisWorkbook",
}


def _coordinates(address):
    match = _CELL.fullmatch(address)
    if match is None:
        raise ValueError(f"Invalid A1 cell address in workbook: {address}")
    column = 0
    for char in match[1]:
        column = column * 26 + ord(char) - ord("A") + 1
    return int(match[2]), column


def _strings(node, tag):
    return [child for child in node.iter(tag)
            if child.getparent().tag.rsplit("}", 1)[-1] != "rPh"]


def _set_string(nodes, value):
    if not nodes:
        return
    if "".join(n.text or "" for n in nodes) != value:
        # Keep run properties on the first visible run when the translated
        # sentence cannot be split at the original character boundaries.
        first = next((n for n in nodes if n.text), nodes[0])
        for n in nodes:
            n.text = value if n is first else ""
        if value.strip() != value:
            first.set(_SPACE, "preserve")
    # Excel can reject an entire workbook when formatting runs extend past
    # the translated text. Remove zero-length runs, retaining every visible run.
    for node in nodes:
        run = node.getparent()
        if node.text or run is None or run.tag.rsplit("}", 1)[-1] != "r":
            continue
        container = run.getparent()
        container.remove(run)
        if container.tag in {_MAIN + "si", _MAIN + "is"} and not container.findall(_MAIN + "r"):
            container.insert(0, container.makeelement(_MAIN + "t"))


def _sheet_parts(archive, workbook):
    from lxml import etree
    relationships = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    by_id = {rel.get("Id"): rel.get("Target") for rel in relationships}
    sheets = {}
    for node in workbook.iter(_MAIN + "sheet"):
        target = by_id[node.get(_RID)]
        part = target[1:] if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
        sheets[node.get("name")] = part
    return sheets


def _format_code(value):
    # Preserve Excel's escaped characters, format sections and conditional colors.
    if value in {"yyyy-mm", "yyyy/mm"}:
        return "[$-409]mmm yyyy"
    return (value.replace("배", "x").replace("%p", " pp").replace("yyyy/mm/dd", "yyyy-mm-dd")
            .replace("yyyy/mm", "yyyy-mm").replace("[$-412]", "[$-409]")
            .replace("[$-ko-KR]", "[$-en-US]"))


def _caption_widths(root, checks):
    """Read serialized Excel column widths, widening the Checks caption band only."""
    widths = {}
    for col in list(root.findall(".//" + _MAIN + "col")):
        first, last = int(col.get("min")), int(col.get("max"))
        width = float(col.get("width", 8.43))
        if checks and first <= 6 and last >= 3:
            # One native <col> can cover the indentation gutter, caption and
            # status columns. Split its interval and retain all other attributes.
            parent = col.getparent()
            index = parent.index(col)
            parent.remove(col)
            for lo, hi, new_width in ((first, min(last, 2), width),
                                      (max(first, 3), min(last, 6), max(width, 11.5)),
                                      (max(first, 7), last, width)):
                if lo > hi:
                    continue
                band = deepcopy(col)
                band.set("min", str(lo))
                band.set("max", str(hi))
                band.set("width", str(new_width))
                parent.insert(index, band)
                index += 1
                widths.update(dict.fromkeys(range(lo, min(hi, 16) + 1), new_width))
        else:
            widths.update(dict.fromkeys(range(first, min(last, 16) + 1), width))
    return widths


def _wrapped_lines(value, pixels, measure):
    """Count native Arial word wraps and explicit line breaks at this pixel width."""
    lines = 0
    for paragraph in value.split("\n"):
        used = 0
        lines += 1
        for word in paragraph.split():
            word_width = measure(word)
            if used and used + measure(" ") + word_width > pixels:
                used = 0
                lines += 1
            if word_width > pixels:
                for char in word:
                    char_width = measure(char)
                    if used and used + char_width > pixels:
                        lines += 1
                        used = 0
                    used += char_width
            else:
                used += (measure(" ") if used else 0) + word_width
    return lines


class _EnglishPackage:
    def __init__(self, archive, model, locale):
        from lxml import etree
        self.archive, self.model, self.locale = archive, model, locale
        self.parts, self.cell_values = {}, {}
        self.workbook = etree.fromstring(archive.read("xl/workbook.xml"))
        self.wrap_styles = {}
        if "xl/styles.xml" in archive.namelist():
            styles = etree.fromstring(archive.read("xl/styles.xml"))
            fonts = styles.find(_MAIN + "fonts")
            for index, xf in enumerate(styles.find(_MAIN + "cellXfs")):
                alignment = xf.find(_MAIN + "alignment")
                if alignment is not None and alignment.get("wrapText") in {"1", "true"}:
                    font = fonts[int(xf.get("fontId", 0))]
                    size = font.find(_MAIN + "sz")
                    bold = font.find(_MAIN + "b")
                    self.wrap_styles[index] = (float(size.get("val")) if size is not None else 10,
                                               bold is not None and bold.get("val", "1") != "0")
        self.sheets = _sheet_parts(archive, self.workbook)
        self.names = locale.sheet_names(model.sheets)
        if set(self.names) != set(self.sheets):
            raise ValueError("Physical sheet names differ from the prepared model.")
        new_names = list(self.names.values())
        if len({s.casefold() for s in new_names}) != len(new_names) or any(
                not s or len(s) > 31 or re.search(r"[\\/:*?\[\]]", s) for s in new_names):
            raise ValueError("The English worksheet names are invalid or ambiguous.")
        self.string_table = None
        self.source_strings, self.translated_strings, self.string_ids = [], [], {}
        self.string_count = 0
        if "xl/sharedStrings.xml" in archive.namelist():
            self.string_table = etree.fromstring(archive.read("xl/sharedStrings.xml"))
            self.source_strings = self.string_table.findall(_MAIN + "si")
        self.meta_columns = []
        for name, column in (("META_Sheets", 1), ("META_Inputs", 3), ("META_Checks", 2)):
            if name in model.names:
                sheet, addr = model.names[name]
                first, last = addr.split(":")
                self.meta_columns.append((sheet, _coordinates(first)[0] + 1, _coordinates(last)[0], column))

    def text(self, value):
        if value in _OFFICE_TEXT:
            return _OFFICE_TEXT[value]
        return self.locale.text(value)

    def formula(self, value):
        if not value:
            return value
        equals = value.startswith("=")
        translated = self.locale.formula(value if equals else "=" + value, self.names)
        return translated if equals else translated.removeprefix("=")

    def cell_text(self, sheet, row, col, value):
        if sheet == "스타일 가이드" and col == 6 and ", " in value:
            names = value.split(", ")
            if all(name in self.names for name in names):
                return ", ".join(self.names[name] for name in names)
        if sheet == "기준값갱신":
            # The VBA buttons split these ordinary strings at "!" and pass the
            # first piece directly to Worksheets(). Formula quoting is incorrect here.
            address = _SHEET_RANGE.fullmatch(value)
            if address:
                original = (address[1] or address[2]).replace("''", "'")
                if original in self.names:
                    return self.names[original] + "!" + value.rsplit("!", 1)[1]
        if value in self.names:
            if any(s == sheet and r0 <= row <= r1 and c == col for s, r0, r1, c in self.meta_columns):
                return self.names[value]
        return self.locale.cell_text(sheet, row, col, value, self.model)

    def shared(self, index, sheet, row, col):
        original = self.source_strings[index]
        nodes = _strings(original, _MAIN + "t")
        value = self.cell_text(sheet, row, col, "".join(n.text or "" for n in nodes))
        key = (index, value)
        if key not in self.string_ids:
            dest = deepcopy(original)
            _set_string(_strings(dest, _MAIN + "t"), value)
            for node in dest.findall(_MAIN + "rPh") + dest.findall(_MAIN + "phoneticPr"):
                dest.remove(node)
            self.string_ids[key] = len(self.translated_strings)
            self.translated_strings.append(dest)
        self.string_count += 1
        return self.string_ids[key], value

    def save_xml(self, part, root):
        from lxml import etree
        self.parts[part] = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)

    def fit_captions(self, sheet, root):
        """Size English input and check rows after their final, localized text is known."""
        import win32gui
        is_checks = sheet == "검증"
        widths = _caption_widths(root, is_checks)
        merge_ends = {}
        for merged in root.iter(_MAIN + "mergeCell"):
            first, last = merged.get("ref").split(":")
            row, col = _coordinates(first)
            end_row, end_col = _coordinates(last)
            if row == end_row:
                merge_ends[row, col] = end_col
        dc = win32gui.CreateCompatibleDC(0)
        original_font = win32gui.GetCurrentObject(dc, 6)  # OBJ_FONT
        fonts = {}

        def select_font(points, bold):
            key = (points, bold)
            if key not in fonts:
                font = win32gui.LOGFONT()
                font.lfHeight = -round(points * 96 / 72)
                font.lfWeight = 700 if bold else 400
                font.lfFaceName = "Arial"
                fonts[key] = win32gui.CreateFontIndirect(font)
            win32gui.SelectObject(dc, fonts[key])

        @lru_cache(maxsize=4096)
        def measure(word, points, bold):
            select_font(points, bold)
            return win32gui.GetTextExtentPoint32(dc, word)[0]

        try:
            digit = measure("0", 10, False)
            check_count = len(getattr(self.model, "checks", ()))
            for row_node in root.iter(_MAIN + "row"):
                row = int(row_node.get("r"))
                if row < 4 or row_node.get("hidden") == "1":
                    continue
                height = 0
                for cell in row_node.findall(_MAIN + "c"):
                    _, col = _coordinates(cell.get("r"))
                    if col > (7 if is_checks else 15):
                        continue
                    text = self.cell_values.get((sheet, row, col))
                    font = self.wrap_styles.get(int(cell.get("s", 0)))
                    if not text or not font:
                        continue
                    end = merge_ends.get((row, col), col)
                    # OOXML widths already include the Excel digit-unit padding.
                    pixels = max(10, sum(int(widths.get(i, 8.43) * digit + 0.5)
                                         for i in range(col, end + 1)) - 6)
                    points, bold = font
                    lines = _wrapped_lines(text, pixels, lambda word: measure(word, points, bold))
                    height = max(height, 3.5 + lines * 1.5 * points)
                if height:
                    previous = float(row_node.get("ht", 15))
                    if is_checks and 8 <= row < 8 + check_count:
                        previous = 19  # Reflow the primary check list at its new width.
                    row_node.set("ht", str(min(409, max(previous, height))))
                    row_node.set("customHeight", "1")
        finally:
            win32gui.SelectObject(dc, original_font)
            for handle in fonts.values():
                win32gui.DeleteObject(handle)
            win32gui.DeleteDC(dc)

    def worksheet(self, sheet, part):
        from lxml import etree
        root = etree.fromstring(self.archive.read(part))
        for c in root.iter(_MAIN + "c"):
            row, col = _coordinates(c.get("r"))
            v, kind = c.find(_MAIN + "v"), c.get("t")
            try:
                if kind == "s" and v is not None:
                    index, value = self.shared(int(v.text), sheet, row, col)
                    v.text = str(index)
                elif kind == "inlineStr":
                    nodes = _strings(c.find(_MAIN + "is"), _MAIN + "t")
                    value = self.cell_text(sheet, row, col, "".join(n.text or "" for n in nodes))
                    _set_string(nodes, value)
                elif kind == "str" and v is not None and v.text is not None:
                    value = self.cell_text(sheet, row, col, v.text)
                    v.text = value
                else:
                    continue
            except (ValueError, KeyError) as exc:
                raise ValueError(f"{sheet}!{c.get('r')}: {exc}") from exc
            self.cell_values[sheet, row, col] = value
        if sheet in {"검증", "전제사항"}:
            self.fit_captions(sheet, root)
        self.xml_surfaces(part, root)
        self.save_xml(part, root)

    def chart_caches(self, root):
        # A string cache can contain a customer-supplied segment name which
        # happens to equal a generated label. The linked cell is authoritative.
        for ref in root.xpath("//*[local-name()='strRef']"):
            f = ref.find("{*}f")
            match = _SHEET_RANGE.fullmatch(f.text) if f is not None and f.text else None
            if match:
                sheet = (match[1] or match[2]).replace("''", "'")
                row, col = _coordinates(match[3])
                endrow, endcol = _coordinates(match[4] or match[3])
            for pt in ref.findall(".//{*}pt"):
                node = pt.find("{*}v")
                if node is None or node.text is None:
                    continue
                value = None
                if match:
                    idx = int(pt.get("idx"))
                    if row == endrow:
                        value = self.cell_values.get((sheet, row, col + idx))
                    elif col == endcol:
                        value = self.cell_values.get((sheet, row + idx, col))
                node.text = value if value is not None else self.text(node.text)

    def xml_surfaces(self, part, root):
        for paragraph in root.xpath("//*[local-name()='p' and namespace-uri()='http://schemas.openxmlformats.org/drawingml/2006/main']"):
            nodes = paragraph.findall(".//{*}t")
            if nodes:
                source = "".join(t.text or "" for t in nodes)
                _set_string(nodes, self.text(source))
        for node in root.iter():
            tag = node.tag.rsplit("}", 1)[-1]
            if tag in {"rFont", "name"} and node.getparent() is not None and (
                    node.getparent().tag in {_MAIN + "font", _MAIN + "rPr"}):
                node.set("val", "Arial")
            elif tag == "scheme" and node.getparent() is not None and (
                    node.getparent().tag in {_MAIN + "font", _MAIN + "rPr"}):
                node.getparent().remove(node)
            elif tag == "charset" and node.getparent() is not None and (
                    node.getparent().tag in {_MAIN + "font", _MAIN + "rPr"}):
                node.set("val", "0")
            if "typeface" in node.attrib:
                node.set("typeface", "Arial")
            if "face" in node.attrib:
                node.set("face", "Arial")
            if "formatCode" in node.attrib:
                node.set("formatCode", _format_code(node.get("formatCode")))
            if tag == "formatCode" and node.text:
                node.text = _format_code(node.text)
            if tag in {"f", "formula", "formula1", "formula2", "definedName",
                       "FmlaLink", "FmlaRange", "FmlaTxbx"} and node.text:
                node.text = self.formula(node.text)
            elif tag == "lpstr" and node.text:
                # Extended properties also list sheet-local defined names such
                # as "Results!Print_Area". These are workbook part titles.
                tab, bang, local_name = node.text.rpartition("!")
                original = tab[1:-1].replace("''", "'") if tab.startswith("'") and tab.endswith("'") else tab
                if bang and original in self.names:
                    node.text = self.names[original] + bang + local_name
                else:
                    node.text = self.names[node.text] if node.text in self.names else self.text(node.text)
            elif tag in {"oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"} and node.text:
                node.text = self.text(re.sub(r'&"[^",]+,', '&"Arial,', node.text))
            elif tag not in {"t", "v", "formatCode"} and node.text and HANGUL.search(node.text):
                node.text = self.text(node.text)
            elif tag in {"t", "v"} and node.text and HANGUL.search(node.text):
                # Rich text, shared strings and linked chart caches are already
                # handled in context. Only direct chart literal caches remain.
                if part.startswith("xl/charts/") and tag == "v" and not node.xpath("ancestor::*[local-name()='strRef']"):
                    node.text = self.text(node.text)
            for key, value in list(node.attrib.items()):
                if tag == "hyperlink" and key == "location":
                    node.set(key, self.formula(value))
                    continue
                if key == "style" and "font-family" in value.lower():
                    value = re.sub(r"(?i)(font-family\s*:\s*)[^;]+", r"\g<1>Arial", value)
                    node.set(key, value)
                if HANGUL.search(value):
                    if tag == "sheet" and key == "name":
                        continue  # Already assigned its physical, possibly user-supplied name.
                    node.set(key, self.text(value))

    def render(self):
        from lxml import etree
        for sheet, part in self.sheets.items():
            self.worksheet(sheet, part)
        for node in self.workbook.iter(_MAIN + "sheet"):
            node.set("name", self.names[node.get("name")])
        self.xml_surfaces("xl/workbook.xml", self.workbook)
        self.save_xml("xl/workbook.xml", self.workbook)
        if self.string_table is not None:
            for original in self.source_strings:
                self.string_table.remove(original)
            for index, node in enumerate(self.translated_strings):
                self.string_table.insert(index, node)
            self.string_table.set("count", str(self.string_count))
            self.string_table.set("uniqueCount", str(len(self.translated_strings)))
            self.xml_surfaces("xl/sharedStrings.xml", self.string_table)
            self.save_xml("xl/sharedStrings.xml", self.string_table)
        for part in self.archive.namelist():
            if part in self.parts or not part.endswith((".xml", ".vml", ".rels")):
                continue
            if part == "xl/calcChain.xml":
                continue  # Cell coordinates and sheet IDs are independent of display names.
            root = etree.fromstring(self.archive.read(part))
            if part.startswith("xl/charts/"):
                self.chart_caches(root)
            self.xml_surfaces(part, root)
            self.save_xml(part, root)


def render_english_package(path, model, locale):
    """Localize the final native workbook atomically, without reserializing its VBA."""
    path = Path(path)
    staged = None
    try:
        with ZipFile(path) as original:
            package = _EnglishPackage(original, model, locale)
            package.render()
            with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".english-", suffix=".xlsm", delete=False) as temp:
                staged = Path(temp.name)
                with ZipFile(temp, "w") as target:
                    target.comment = original.comment
                    for item in original.infolist():
                        data = package.parts.get(item.filename)
                        target.writestr(item, original.read(item) if data is None else data)
        audit = scan_english_package(staged, getattr(locale, "user_text", ()))
        if audit["characters"] or audit["errors"]:
            details = " | ".join([*audit["examples"], *audit["errors"]])
            raise ValueError(f"English workbook validation failed with {audit['characters']} untranslated characters. {details}")
        os.replace(staged, path)
    finally:
        if staged is not None:
            staged.unlink(missing_ok=True)
