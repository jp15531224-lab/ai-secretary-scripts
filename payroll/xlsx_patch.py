"""Surgical .xlsx patcher.

Edits cell values directly inside the worksheet XML text and leaves every other
byte of the package untouched (styles, merged cells, column widths, row heights,
print settings, printerSettings*.bin, comments/VML, x14 data-validation lists,
defined names, calcChain ...).

Why not openpyxl: it silently drops the x14 data-validation lists (the
手当名 drop-down that points to 表3), rewrites comments/VML and discards
printerSettings binaries, i.e. it changes the workbook's behaviour/appearance.
"""
import re, zipfile, html
from collections import OrderedDict

NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def col2num(col):
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def split_ref(ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    return m.group(1), int(m.group(2))


def fmt_num(v):
    if isinstance(v, bool):
        raise TypeError("bool not supported")
    if float(v).is_integer():
        return str(int(v))
    return repr(float(v))


class XlsxPackage:
    def __init__(self, path):
        self.path = path
        self.infos = []
        self.data = OrderedDict()
        with zipfile.ZipFile(path) as z:
            for info in z.infolist():
                self.infos.append(info)
                self.data[info.filename] = z.read(info.filename)
        self._text = {}
        self.changed = set()
        self.log = []
        self._map_sheets()
        self._load_sst()

    # ---------- helpers ----------
    def text(self, name):
        if name not in self._text:
            self._text[name] = self.data[name].decode("utf-8")
        return self._text[name]

    def set_text(self, name, t):
        self._text[name] = t
        self.changed.add(name)

    def _map_sheets(self):
        wb = self.text("xl/workbook.xml")
        rels = self.text("xl/_rels/workbook.xml.rels")
        rid2t = {}
        for m in re.finditer(r"<Relationship ([^>]*)/>", rels):
            a = m.group(1)
            i = re.search(r'Id="([^"]+)"', a).group(1)
            t = re.search(r'Target="([^"]+)"', a).group(1)
            rid2t[i] = "xl/" + t.lstrip("/").replace("xl/", "", 1) if not t.startswith("/") else t.lstrip("/")
        self.sheet_xml = OrderedDict()
        for m in re.finditer(r'<sheet name="([^"]+)"[^>]*r:id="([^"]+)"', wb):
            self.sheet_xml[html.unescape(m.group(1))] = rid2t[m.group(2)]

    def _load_sst(self):
        t = self.text("xl/sharedStrings.xml")
        items = re.findall(r"<si>(.*?)</si>", t, flags=re.S)
        self.sst = []
        for it in items:
            it = re.sub(r"<rPh\b.*?</rPh>", "", it, flags=re.S)   # drop furigana runs
            self.sst.append(html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", it, flags=re.S))))

    def _sst_index(self, s):
        if s in self.sst:
            return self.sst.index(s)
        t = self.text("xl/sharedStrings.xml")
        esc = html.escape(s, quote=False)
        sp = ' xml:space="preserve"' if s != s.strip() or "\n" in s else ""
        t = t.replace("</sst>", f"<si><t{sp}>{esc}</t></si></sst>")
        self.sst.append(s)
        n = len(self.sst)
        t = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{n}"', t, count=1)
        m = re.search(r'<sst[^>]* count="(\d+)"', t)
        if m:
            t = re.sub(r'(<sst[^>]* )count="\d+"', lambda mm: f'{mm.group(1)}count="{int(m.group(1)) + 1}"', t, count=1)
        self.set_text("xl/sharedStrings.xml", t)
        return n - 1

    def _find_cell(self, xml, ref):
        m = re.search(r'<c r="%s"(?=[ >/])[^>]*?(?:/>|>.*?</c>)' % ref, xml, flags=re.S)
        return m

    def get_cell_xml(self, sheet, ref):
        xml = self.text(self.sheet_xml[sheet])
        m = self._find_cell(xml, ref)
        return m.group(0) if m else None

    # ---------- edits ----------
    def set_value(self, sheet, ref, value, allow_overwrite=False):
        """Write a constant (number / str / None=clear) into a NON-formula cell. Keeps the style (s=)."""
        name = self.sheet_xml[sheet]
        xml = self.text(name)
        m = self._find_cell(xml, ref)
        if m is None:
            raise KeyError(f"{sheet}!{ref}: cell element not found (insertion not enabled)")
        old = m.group(0)
        if "<f" in old:
            raise PermissionError(f"{sheet}!{ref} contains a formula - refusing to overwrite: {old[:120]}")
        if ("<v>" in old or "<is>" in old) and not allow_overwrite:
            raise PermissionError(f"{sheet}!{ref} already has a value; pass allow_overwrite=True: {old}")
        head = re.match(r"<c ([^>]*?)/?>", old).group(1).rstrip("/").strip()
        attrs = re.sub(r'\s*t="[^"]*"', "", head)
        if value is None:
            new = f"<c {attrs}/>"
        elif isinstance(value, str):
            idx = self._sst_index(value)
            new = f'<c {attrs} t="s"><v>{idx}</v></c>'
        else:
            new = f"<c {attrs}><v>{fmt_num(value)}</v></c>"
        xml = xml[:m.start()] + new + xml[m.end():]
        self.set_text(name, xml)
        self.log.append(dict(sheet=sheet, ref=ref, kind="input", old=old, new=new, value=value))

    def replace_formula(self, sheet, ref, value=None, formula=None):
        """APPROVED change only: replace a (non-shared) formula cell of the target block with a constant
        `value` or a new `formula`. Style (s=) is kept. Shared formulas are refused."""
        name = self.sheet_xml[sheet]
        xml = self.text(name)
        m = self._find_cell(xml, ref)
        old = m.group(0)
        if "<f" not in old:
            raise ValueError(f"{sheet}!{ref} is not a formula cell")
        if 't="shared"' in old:
            raise PermissionError(f"{sheet}!{ref} is a shared formula - refusing")
        head = re.match(r"<c ([^>]*?)>", old).group(1)
        attrs = re.sub(r'\s*t="[^"]*"', "", head)
        if formula is not None:
            new = f'<c {attrs} t="str"><f>{html.escape(formula, quote=False)}</f><v/></c>'
        elif isinstance(value, str):
            new = f'<c {attrs} t="s"><v>{self._sst_index(value)}</v></c>'
        else:
            new = f"<c {attrs}><v>{fmt_num(value)}</v></c>"
        xml = xml[:m.start()] + new + xml[m.end():]
        self.set_text(name, xml)
        self.log.append(dict(sheet=sheet, ref=ref, kind="approved_formula_change", old=old, new=new,
                             value=formula if formula is not None else value))

    def set_cached(self, sheet, ref, value):
        """Refresh the cached result <v> of a FORMULA cell (formula text untouched)."""
        name = self.sheet_xml[sheet]
        xml = self.text(name)
        m = self._find_cell(xml, ref)
        old = m.group(0)
        if "<f" not in old:
            raise ValueError(f"{sheet}!{ref} is not a formula cell")
        head = re.match(r"<c ([^>]*?)>", old).group(1)
        attrs = re.sub(r'\s*t="[^"]*"', "", head)
        fpart = re.search(r"<f.*?(?:/>|</f>)", old, flags=re.S).group(0)
        if isinstance(value, str):
            v = "<v/>" if value == "" else f"<v>{html.escape(value, quote=False)}</v>"
            new = f'<c {attrs} t="str">{fpart}{v}</c>'
        else:
            new = f"<c {attrs}>{fpart}<v>{fmt_num(value)}</v></c>"
        if new != old:
            xml = xml[:m.start()] + new + xml[m.end():]
            self.set_text(name, xml)
            self.log.append(dict(sheet=sheet, ref=ref, kind="cached", old=old, new=new, value=value))

    def formula_cells(self, sheet):
        xml = self.text(self.sheet_xml[sheet])
        out = {}
        for m in re.finditer(r'<c r="([A-Z]+\d+)"(?=[ >/])[^>]*?(?:/>|>(.*?)</c>)', xml, flags=re.S):
            if m.group(2) and "<f" in m.group(2):
                out[m.group(1)] = m.group(0)
        return out

    def set_full_calc_on_load(self):
        t = self.text("xl/workbook.xml")
        if "fullCalcOnLoad" not in t:
            t2 = re.sub(r"<calcPr ([^>]*?)/>", r'<calcPr \1 fullCalcOnLoad="1"/>', t, count=1)
            self.set_text("xl/workbook.xml", t2)
            self.log.append(dict(sheet="(workbook)", ref="calcPr", kind="setting",
                                 old=re.search(r"<calcPr[^>]*/>", t).group(0),
                                 new=re.search(r"<calcPr[^>]*/>", t2).group(0), value=None))

    def save(self, out):
        if out == self.path:
            raise PermissionError("refusing to overwrite the source workbook")
        with zipfile.ZipFile(out, "w") as z:
            for info in self.infos:
                name = info.filename
                b = self._text[name].encode("utf-8") if name in self.changed else self.data[name]
                zi = zipfile.ZipInfo(name, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                z.writestr(zi, b)
