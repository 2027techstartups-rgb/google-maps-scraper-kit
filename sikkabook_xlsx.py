"""Minimal .xlsx reader and writer for sikkabook_wrapper.py (standard library only).

Every cell is written as text, so phone numbers keep their digits and scraped text that
starts with "=" is never run as a formula. The reader also accepts workbooks re-saved by Excel.
"""
import os
import posixpath
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "application/vnd.openxmlformats-officedocument.spreadsheetml"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
XESC = re.compile(r"_x([0-9A-Fa-f]{4})_")


class XlsxError(Exception):
    pass


def _col(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _col_index(ref):
    n = 0
    for ch in re.match(r"[A-Za-z]*", ref or "").group(0).upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _enc(v):
    s = BAD_XML.sub("", "" if v is None else str(v))[:32000]
    s = re.sub(r"_(x[0-9A-Fa-f]{4}_)", r"_x005F_\1", s)
    return escape(s).replace("\r", "&#13;")


def _dec(s):
    return XESC.sub(lambda m: chr(int(m.group(1), 16)), s or "")


def write_xlsx(path, header, rows, widths=None):
    """Write one sheet atomically: the old file stays intact until the new one is complete."""
    widths = widths or [20] * len(header)
    body = []
    for r, row in enumerate([header] + list(rows), 1):
        style = ' s="1"' if r == 1 else ""
        cells = "".join(f'<c r="{_col(i)}{r}" t="inlineStr"{style}><is><t xml:space="preserve">{_enc(v)}</t></is></c>'
                        for i, v in enumerate(row))
        body.append(f'<row r="{r}">{cells}</row>')
    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1))
    ref = f"A1:{_col(len(header) - 1)}{len(body)}"
    parts = {
        "[Content_Types].xml":
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{CT}.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CT}.worksheet+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{CT}.styles+xml"/></Types>',
        "_rels/.rels":
            f'<Relationships xmlns="{PNS}"><Relationship Id="rId1" Type="{RNS}/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml":
            f'<workbook xmlns="{NS}" xmlns:r="{RNS}"><sheets>'
            '<sheet name="Leads" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels":
            f'<Relationships xmlns="{PNS}">'
            f'<Relationship Id="rId1" Type="{RNS}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{RNS}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml":
            f'<styleSheet xmlns="{NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        "xl/worksheets/sheet1.xml":
            f'<worksheet xmlns="{NS}"><dimension ref="{ref}"/><sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
            f'<cols>{cols}</cols><sheetData>{"".join(body)}</sheetData><autoFilter ref="{ref}"/></worksheet>',
    }
    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".sikkabook-", suffix=".tmp", dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for name, xml in parts.items():
                z.writestr(name, HEAD + xml)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _text(node):
    if node is None:
        return ""
    out = []
    for child in node:
        if child.tag == f"{{{NS}}}t":
            out.append(child.text or "")
        elif child.tag == f"{{{NS}}}r":
            out.extend(t.text or "" for t in child.findall(f"{{{NS}}}t"))
    return _dec("".join(out))


def _target(base, target):
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base, target))


def read_xlsx(path):
    """Rows of the workbook's only sheet as lists of strings."""
    try:
        with zipfile.ZipFile(path) as z:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            rels = {r.get("Id"): r for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
            sheets = wb.findall(f"{{{NS}}}sheets/{{{NS}}}sheet")
            if len(sheets) != 1:
                raise XlsxError(f"{path} has {len(sheets)} sheets; expected exactly one so no data is lost")
            shared = []
            for r in rels.values():
                if r.get("Type", "").endswith("/sharedStrings"):
                    root = ET.fromstring(z.read(_target("xl", r.get("Target"))))
                    shared = [_text(si) for si in root.findall(f"{{{NS}}}si")]
            sheet = ET.fromstring(z.read(_target("xl", rels[sheets[0].get(f"{{{RNS}}}id")].get("Target"))))
            rows = []
            for row in sheet.iter(f"{{{NS}}}row"):
                vals = []
                for c in row.findall(f"{{{NS}}}c"):
                    i = _col_index(c.get("r")) if c.get("r") else len(vals)
                    kind, v = c.get("t"), c.findtext(f"{{{NS}}}v") or ""
                    if kind == "s":
                        val = shared[int(v)]
                    elif kind == "inlineStr":
                        val = _text(c.find(f"{{{NS}}}is"))
                    elif kind == "str":
                        val = _dec(v)
                    else:
                        val = v
                        if kind in (None, "n") and re.fullmatch(r"\d+(\.\d+)?([eE]\+?\d+)?", v):
                            val = str(int(float(v))) if "e" in v.lower() else v.split(".")[0] if re.fullmatch(r"\d+\.0*", v) else v
                    if val == "":
                        continue
                    vals.extend([""] * (i + 1 - len(vals)))
                    vals[i] = val
                if vals:
                    rows.append(vals)
            return rows
    except (zipfile.BadZipFile, KeyError, IndexError, ValueError, ET.ParseError) as e:
        raise XlsxError(f"{path} is not a readable .xlsx file ({e.__class__.__name__})") from e
