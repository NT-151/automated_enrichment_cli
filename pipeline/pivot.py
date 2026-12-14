"""Add real Excel PivotTables to an .xlsx saved by openpyxl (which cannot create them itself).

The pivot cache is written with its records *and* refreshOnLoad="1", so Excel rebuilds the
tables from the source sheet every time the file is opened.
"""
from __future__ import annotations

import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CT = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _q(v) -> str:
    return escape(str(v), {'"': "&quot;"})


def _col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


@dataclass
class Cache:
    sheet: str                 # source worksheet title
    headers: list[str]
    rows: list[list]           # values; numeric columns must be int/float throughout

    def __post_init__(self):
        self.numeric = [all(isinstance(r[j], (int, float)) for r in self.rows) for j in range(len(self.headers))]
        self.items: list[list[str]] = []
        for j in range(len(self.headers)):
            seen: dict[str, None] = {}
            if not self.numeric[j]:
                for r in self.rows:
                    seen.setdefault(str(r[j]), None)
            self.items.append(list(seen))

    def ref(self) -> str:
        return f"A1:{_col(len(self.headers))}{len(self.rows) + 1}"


@dataclass
class Pivot:
    name: str
    cache: int                         # index into the cache list
    top: int                           # 1-based row of the pivot's top-left cell
    left: int                          # 1-based column
    row_field: int
    row_order: list[str]               # display order of the row items (all items)
    data: list[tuple]                  # (caption, field index, "sum"|"average"|"count", numFmtId|None)
    col_field: int | None = None
    col_order: list[str] = field(default_factory=list)
    grand_totals: bool = False


def _cache_xml(c: Cache, rid: str) -> tuple[str, str]:
    fields = []
    for j, h in enumerate(c.headers):
        if c.numeric[j]:
            vals = [r[j] for r in c.rows] or [0]
            is_int = all(float(v).is_integer() for v in vals)
            int_attr = ' containsInteger="1"' if is_int else ""
            fields.append(
                f'<cacheField name="{_q(h)}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" '
                f'containsString="0" containsNumber="1"{int_attr} '
                f'minValue="{min(vals)}" maxValue="{max(vals)}"/></cacheField>')
        else:
            items = "".join(f'<s v="{_q(v)}"/>' for v in c.items[j])
            fields.append(f'<cacheField name="{_q(h)}" numFmtId="0"><sharedItems count="{len(c.items[j])}">'
                          f'{items}</sharedItems></cacheField>')
    definition = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<pivotCacheDefinition xmlns="{NS}" xmlns:r="{RNS}" r:id="{rid}" refreshOnLoad="1" '
        f'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(c.rows)}">'
        f'<cacheSource type="worksheet"><worksheetSource ref="{c.ref()}" sheet="{_q(c.sheet)}"/></cacheSource>'
        f'<cacheFields count="{len(c.headers)}">{"".join(fields)}</cacheFields></pivotCacheDefinition>')
    index = [{v: i for i, v in enumerate(items)} for items in c.items]
    recs = []
    for r in c.rows:
        cells = "".join(f'<n v="{v}"/>' if c.numeric[j] else f'<x v="{index[j][str(v)]}"/>' for j, v in enumerate(r))
        recs.append(f"<r>{cells}</r>")
    records = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               f'<pivotCacheRecords xmlns="{NS}" xmlns:r="{RNS}" count="{len(c.rows)}">{"".join(recs)}</pivotCacheRecords>')
    return definition, records


def _items_xml(order_idx: list[int]) -> str:
    return f'<items count="{len(order_idx) + 1}">' + "".join(f'<item x="{i}"/>' for i in order_idx) + '<item t="default"/></items>'


def _axis_items(n: int, grand: bool) -> str:
    parts = ["<i><x/></i>"] + [f'<i><x v="{k}"/></i>' for k in range(1, n)]
    if grand:
        parts.append('<i t="grand"><x/></i>')
    return "".join(parts)


def _pivot_xml(p: Pivot, c: Cache, cache_id: int) -> str:
    row_idx = [c.items[p.row_field].index(v) for v in p.row_order]
    col_idx = [c.items[p.col_field].index(v) for v in p.col_order] if p.col_field is not None else []
    data_fields = {d[1] for d in p.data}
    pf = []
    for j in range(len(c.headers)):
        attrs = ""
        inner = ""
        if j == p.row_field:
            attrs += ' axis="axisRow"'
            inner = _items_xml(row_idx)
        elif j == p.col_field:
            attrs += ' axis="axisCol"'
            inner = _items_xml(col_idx)
        if j in data_fields:
            attrs += ' dataField="1"'
        pf.append(f'<pivotField{attrs} showAll="0">{inner}</pivotField>' if inner else f'<pivotField{attrs} showAll="0"/>')

    n_rows = len(row_idx)
    if p.col_field is None:  # values laid out across the columns
        k = len(p.data)
        hdr = 1 if k > 1 else 0  # Excel shows a 'Values' caption row when there are several values
        ref = f"{_col(p.left)}{p.top}:{_col(p.left + k)}{p.top + hdr + n_rows + (1 if p.grand_totals else 0)}"
        location = f'<location ref="{ref}" firstHeaderRow="1" firstDataRow="{1 + hdr}" firstDataCol="1"/>'
        if k > 1:
            col_items = "<i><x/></i>" + "".join(f'<i i="{m}"><x v="{m}"/></i>' for m in range(1, k))
            cols = f'<colFields count="1"><field x="-2"/></colFields><colItems count="{k}">{col_items}</colItems>'
        else:
            cols = '<colItems count="1"><i/></colItems>'
    else:
        m = len(col_idx) + (1 if p.grand_totals else 0)
        ref = f"{_col(p.left)}{p.top}:{_col(p.left + m)}{p.top + 1 + n_rows + (1 if p.grand_totals else 0)}"
        location = f'<location ref="{ref}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>'
        cols = (f'<colFields count="1"><field x="{p.col_field}"/></colFields>'
                f'<colItems count="{m}">{_axis_items(len(col_idx), p.grand_totals)}</colItems>')
    rows = (f'<rowFields count="1"><field x="{p.row_field}"/></rowFields>'
            f'<rowItems count="{n_rows + (1 if p.grand_totals else 0)}">{_axis_items(n_rows, p.grand_totals)}</rowItems>')
    dfs = []
    for cap, fld, fn, fmt in p.data:
        a = f' subtotal="{fn}"' if fn != "sum" else ""
        a += f' numFmtId="{fmt}"' if fmt is not None else ""
        dfs.append(f'<dataField name="{_q(cap)}" fld="{fld}"{a} baseField="0" baseItem="0"/>')
    g = "" if p.grand_totals else ' rowGrandTotals="0" colGrandTotals="0"'
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<pivotTableDefinition xmlns="{NS}" name="{_q(p.name)}" cacheId="{cache_id}" applyNumberFormats="0" '
            f'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
            f'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" '
            f'useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" '
            f'multipleFieldFilters="0"{g}>{location}<pivotFields count="{len(c.headers)}">{"".join(pf)}</pivotFields>'
            f'{rows}{cols}<dataFields count="{len(p.data)}">{"".join(dfs)}</dataFields>'
            f'<pivotTableStyleInfo name="PivotStyleMedium2" showRowHeaders="1" showColHeaders="1" '
            f'showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')


def add_pivots(xlsx: Path, target_sheet: str, caches: list[Cache], pivots: list[Pivot]):
    tmp = Path(tempfile.mkdtemp())
    try:
        with zipfile.ZipFile(xlsx) as z:
            z.extractall(tmp)
        wb_xml = (tmp / "xl/workbook.xml").read_text("utf-8")
        wb_rels_p = tmp / "xl/_rels/workbook.xml.rels"
        wb_rels = wb_rels_p.read_text("utf-8")

        # locate the target sheet's part
        m = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="(rId\d+)"' % re.escape(_q(target_sheet)), wb_xml) or \
            re.search(r'<sheet [^>]*name="%s"[^>]*/>' % re.escape(_q(target_sheet)), wb_xml)
        rid = re.search(r'r:id="(rId\d+)"', m.group(0)).group(1)
        target = re.search(r'<Relationship[^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, wb_rels) or \
            re.search(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, wb_rels)
        sheet_path = target.group(1).lstrip("/")
        sheet_path = sheet_path if sheet_path.startswith("xl/") else "xl/" + sheet_path
        sheet_file = Path(sheet_path).name

        used = [int(x) for x in re.findall(r'Id="rId(\d+)"', wb_rels)]
        next_rid = max(used, default=0) + 1
        overrides = []
        pc_xml = []
        (tmp / "xl/pivotCache/_rels").mkdir(parents=True, exist_ok=True)
        (tmp / "xl/pivotTables/_rels").mkdir(parents=True, exist_ok=True)
        for i, c in enumerate(caches, 1):
            d, r = _cache_xml(c, "rId1")
            (tmp / f"xl/pivotCache/pivotCacheDefinition{i}.xml").write_text(d, "utf-8")
            (tmp / f"xl/pivotCache/pivotCacheRecords{i}.xml").write_text(r, "utf-8")
            (tmp / f"xl/pivotCache/_rels/pivotCacheDefinition{i}.xml.rels").write_text(
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{REL}pivotCacheRecords" Target="pivotCacheRecords{i}.xml"/></Relationships>', "utf-8")
            wb_rels = wb_rels.replace("</Relationships>",
                                      f'<Relationship Id="rId{next_rid}" Type="{REL}pivotCacheDefinition" '
                                      f'Target="pivotCache/pivotCacheDefinition{i}.xml"/></Relationships>')
            pc_xml.append(f'<pivotCache cacheId="{i}" r:id="rId{next_rid}"/>')
            next_rid += 1
            overrides += [(f"/xl/pivotCache/pivotCacheDefinition{i}.xml", CT + "pivotCacheDefinition+xml"),
                          (f"/xl/pivotCache/pivotCacheRecords{i}.xml", CT + "pivotCacheRecords+xml")]
        wb_xml = wb_xml.replace("</workbook>", f'<pivotCaches>{"".join(pc_xml)}</pivotCaches></workbook>')
        if 'xmlns:r=' not in re.search(r"<workbook\b[^>]*>", wb_xml).group(0):
            wb_xml = wb_xml.replace("<workbook ", f'<workbook xmlns:r="{RNS}" ', 1)

        sheet_rels_p = tmp / "xl/worksheets/_rels" / f"{sheet_file}.rels"
        sheet_rels_p.parent.mkdir(parents=True, exist_ok=True)
        sheet_rels = sheet_rels_p.read_text("utf-8") if sheet_rels_p.exists() else \
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        srid = max([int(x) for x in re.findall(r'Id="rId(\d+)"', sheet_rels)], default=0) + 1
        for k, p in enumerate(pivots, 1):
            (tmp / f"xl/pivotTables/pivotTable{k}.xml").write_text(_pivot_xml(p, caches[p.cache], p.cache + 1), "utf-8")
            (tmp / f"xl/pivotTables/_rels/pivotTable{k}.xml.rels").write_text(
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{REL}pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition{p.cache + 1}.xml"/></Relationships>', "utf-8")
            sheet_rels = sheet_rels.replace("</Relationships>",
                                            f'<Relationship Id="rId{srid}" Type="{REL}pivotTable" '
                                            f'Target="../pivotTables/pivotTable{k}.xml"/></Relationships>')
            srid += 1
            overrides.append((f"/xl/pivotTables/pivotTable{k}.xml", CT + "pivotTable+xml"))
        sheet_rels_p.write_text(sheet_rels, "utf-8")
        (tmp / "xl/workbook.xml").write_text(wb_xml, "utf-8")
        wb_rels_p.write_text(wb_rels, "utf-8")

        ct_p = tmp / "[Content_Types].xml"
        ct = ct_p.read_text("utf-8")
        ct = ct.replace("</Types>", "".join(f'<Override PartName="{a}" ContentType="{b}"/>' for a, b in overrides) + "</Types>")
        ct_p.write_text(ct, "utf-8")

        out = xlsx.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(ct_p, "[Content_Types].xml")  # must come first
            for f in sorted(tmp.rglob("*")):
                if f.is_file() and f != ct_p:
                    z.write(f, f.relative_to(tmp).as_posix())
        out.replace(xlsx)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
