"""
Lightweight zero-dependency OOXML (.xlsx) workbook builder with financial-modeling styles,
formulas, freeze panes, column widths, and number formats.
"""

from __future__ import annotations

import datetime as _dt
import html
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


def col_letter(idx: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    res = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res.append(chr(65 + rem))
    return "".join(reversed(res))


def cell_ref(row: int, col: int) -> str:
    return f"{col_letter(col)}{row}"


# Number format IDs
NUM_FMTS = {
    "general": 0,
    "int": 164,
    "dec2": 165,
    "usd": 166,
    "usd2": 167,
    "pct1": 168,
    "pct2": 169,
    "mult": 170,
    "inr2": 171,
    "inr": 172,
    "yr": 173,
}

# Font IDs
FONTS = {
    "black": 0,
    "header_white": 1,
    "title_navy": 2,
    "italic_slate": 3,
    "input_blue": 4,
    "link_green": 5,
    "bold_black": 6,
    "bold_blue": 7,
    "bold_green": 8,
    "bold_navy": 9,
}

# Fill IDs
FILLS = {
    "none": 0,
    "navy": 2,
    "section": 3,
    "zebra": 4,
    "total": 5,
    "pass": 6,
    "warn": 7,
    "fail": 8,
}

# Border IDs
BORDERS = {
    "none": 0,
    "thin": 1,
    "total": 2,
    "header": 3,
}


@dataclass
class CellData:
    value: Any = None
    style: int = 0
    is_formula: bool = False


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], CellData] = field(default_factory=dict)
    col_widths: dict[int, float] = field(default_factory=dict)
    row_heights: dict[int, float] = field(default_factory=dict)
    merges: list[tuple[int, int, int, int]] = field(default_factory=list)
    freeze_row: int = 0
    freeze_col: int = 0
    show_grid: bool = True

    def set(self, row: int, col: int, value: Any, style: int = 0) -> None:
        is_formula = isinstance(value, str) and value.startswith("=")
        self.cells[(row, col)] = CellData(value=value, style=style, is_formula=is_formula)

    def set_row(self, row: int, values: list[Any], start_col: int = 1, styles: list[int] | int = 0) -> None:
        for i, val in enumerate(values):
            st = styles[i] if isinstance(styles, list) else styles
            self.set(row, start_col + i, val, style=st)

    def merge(self, r1: int, c1: int, r2: int, c2: int) -> None:
        self.merges.append((r1, c1, r2, c2))

    def freeze(self, row: int = 0, col: int = 0) -> None:
        self.freeze_row = row
        self.freeze_col = col


class StyleRegistry:
    """Deduplicates cellXf combinations of (font, fill, border, num_fmt, align, wrap)."""

    def __init__(self) -> None:
        self.xfs: list[tuple[int, int, int, int, str, bool]] = []
        self._map: dict[tuple[int, int, int, int, str, bool], int] = {}
        # Register default style 0
        self.get()

    def get(
        self,
        font: str = "black",
        fill: str = "none",
        border: str = "none",
        num_fmt: str = "general",
        align: str = "left",
        wrap: bool = False,
    ) -> int:
        key = (
            FONTS[font],
            FILLS[fill],
            BORDERS[border],
            NUM_FMTS[num_fmt],
            align,
            wrap,
        )
        if key not in self._map:
            idx = len(self.xfs)
            self.xfs.append(key)
            self._map[key] = idx
        return self._map[key]

    def to_xml(self) -> str:
        num_fmts_xml = """
  <numFmts count="10">
    <numFmt numFmtId="164" formatCode="#,##0"/>
    <numFmt numFmtId="165" formatCode="#,##0.00"/>
    <numFmt numFmtId="166" formatCode="$#,##0;($#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="167" formatCode="$#,##0.00;($#,##0.00);&quot;-&quot;"/>
    <numFmt numFmtId="168" formatCode="0.0%"/>
    <numFmt numFmtId="169" formatCode="0.00%"/>
    <numFmt numFmtId="170" formatCode="0.00&quot;x&quot;"/>
    <numFmt numFmtId="171" formatCode="&quot;₹&quot;#,##0.00"/>
    <numFmt numFmtId="172" formatCode="&quot;₹&quot;#,##0"/>
    <numFmt numFmtId="173" formatCode="0"/>
  </numFmts>"""

        fonts_xml = """
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF1A202C"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FF1B365D"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF4A5568"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF0000FF"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF00703C"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF1A202C"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF0000FF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF00703C"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1B365D"/><name val="Calibri"/></font>
  </fonts>"""

        fills_xml = """
  <fills count="9">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1B365D"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF2F7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE6F4EA"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF7E0"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE8E6"/></patternFill></fill>
  </fills>"""

        borders_xml = """
  <borders count="4">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9E2EC"/></left>
      <right style="thin"><color rgb="FFD9E2EC"/></right>
      <top style="thin"><color rgb="FFD9E2EC"/></top>
      <bottom style="thin"><color rgb="FFD9E2EC"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/>
      <top style="thin"><color rgb="FF1B365D"/></top>
      <bottom style="double"><color rgb="FF1B365D"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/><top/>
      <bottom style="medium"><color rgb="FF1B365D"/></bottom>
      <diagonal/>
    </border>
  </borders>"""

        xf_entries = []
        for font_id, fill_id, border_id, num_fmt_id, align, wrap in self.xfs:
            wrap_attr = ' wrapText="1"' if wrap else ""
            xf_entries.append(
                f'<xf numFmtId="{num_fmt_id}" fontId="{font_id}" fillId="{fill_id}" '
                f'borderId="{border_id}" xfId="0" applyNumberFormat="1" applyFont="1" '
                f'applyFill="1" applyBorder="1" applyAlignment="1">'
                f'<alignment horizontal="{align}" vertical="center"{wrap_attr}/>'
                f"</xf>"
            )
        cell_xfs_xml = (
            f'  <cellXfs count="{len(xf_entries)}">\n    '
            + "\n    ".join(xf_entries)
            + "\n  </cellXfs>"
        )

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f"{num_fmts_xml}{fonts_xml}{fills_xml}{borders_xml}\n"
            '  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>\n'
            f"{cell_xfs_xml}\n"
            '  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>\n'
            "</styleSheet>"
        )


class Workbook:
    def __init__(self) -> None:
        self.sheets: list[Sheet] = []
        self.styles = StyleRegistry()

    def add_sheet(self, name: str) -> Sheet:
        if len(name) > 31:
            name = name[:31]
        sheet = Sheet(name=name)
        self.sheets.append(sheet)
        return sheet

    def save(self, filepath: str | Path) -> Path:
        path = Path(filepath)
        shared_strings: list[str] = []
        ss_index: dict[str, int] = {}

        def intern(s: str) -> int:
            if s not in ss_index:
                ss_index[s] = len(shared_strings)
                shared_strings.append(s)
            return ss_index[s]

        sheet_xmls: list[str] = []
        for sheet in self.sheets:
            sheet_xmls.append(self._build_sheet_xml(sheet, intern))

        ss_xml = self._build_shared_strings_xml(shared_strings)
        styles_xml = self.styles.to_xml()
        wb_xml = self._build_workbook_xml()
        wb_rels_xml = self._build_workbook_rels_xml()
        root_rels_xml = self._build_root_rels_xml()
        content_types_xml = self._build_content_types_xml()

        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml)
            zf.writestr("_rels/.rels", root_rels_xml)
            zf.writestr("xl/workbook.xml", wb_xml)
            zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
            zf.writestr("xl/styles.xml", styles_xml)
            zf.writestr("xl/sharedStrings.xml", ss_xml)
            for idx, sxml in enumerate(sheet_xmls, start=1):
                zf.writestr(f"xl/worksheets/sheet{idx}.xml", sxml)
        return path

    @staticmethod
    def _escape_xml_text(s: str) -> str:
        # Strip illegal XML control characters
        cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
        return html.escape(cleaned, quote=False)

    def _build_shared_strings_xml(self, strings: list[str]) -> str:
        items = []
        for s in strings:
            esc = self._escape_xml_text(s)
            items.append(f'<si><t xml:space="preserve">{esc}</t></si>')
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{len(strings)}" uniqueCount="{len(strings)}">'
            + "".join(items)
            + "</sst>"
        )

    def _build_sheet_xml(self, sheet: Sheet, intern) -> str:
        # Sheet views & freeze panes
        grid_attr = ' showGridLines="0"' if not sheet.show_grid else ""
        if sheet.freeze_row > 0 or sheet.freeze_col > 0:
            top_left = cell_ref(sheet.freeze_row + 1, sheet.freeze_col + 1)
            y_split = f' ySplit="{sheet.freeze_row}"' if sheet.freeze_row > 0 else ""
            x_split = f' xSplit="{sheet.freeze_col}"' if sheet.freeze_col > 0 else ""
            active_pane = "bottomRight" if (sheet.freeze_row and sheet.freeze_col) else ("bottomLeft" if sheet.freeze_row else "topRight")
            pane_xml = (
                f'<pane{x_split}{y_split} topLeftCell="{top_left}" '
                f'activePane="{active_pane}" state="frozen"/>'
            )
            views_xml = (
                f'<sheetViews><sheetView tabSelected="1" workbookViewId="0"{grid_attr}>'
                f"{pane_xml}</sheetView></sheetViews>"
            )
        else:
            views_xml = f'<sheetViews><sheetView workbookViewId="0"{grid_attr}/></sheetViews>'

        # Columns
        cols_xml = ""
        if sheet.col_widths:
            col_tags = []
            for c_idx in sorted(sheet.col_widths):
                w = sheet.col_widths[c_idx]
                col_tags.append(f'<col min="{c_idx}" max="{c_idx}" width="{w:.2f}" customWidth="1"/>')
            cols_xml = "<cols>" + "".join(col_tags) + "</cols>"

        # Rows
        rows_dict: dict[int, list[tuple[int, CellData]]] = {}
        for (r, c), cell in sheet.cells.items():
            rows_dict.setdefault(r, []).append((c, cell))

        row_xmls = []
        for r in sorted(rows_dict):
            ht_attr = f' ht="{sheet.row_heights[r]}" customHeight="1"' if r in sheet.row_heights else ""
            c_tags = []
            for c, cell in sorted(rows_dict[r], key=lambda x: x[0]):
                ref = cell_ref(r, c)
                s_attr = f' s="{cell.style}"'
                if cell.is_formula:
                    formula_str = self._escape_xml_text(cell.value[1:])
                    c_tags.append(f'<c r="{ref}"{s_attr}><f>{formula_str}</f></c>')
                elif cell.value is None:
                    c_tags.append(f'<c r="{ref}"{s_attr}/>')
                elif isinstance(cell.value, bool):
                    b_val = "1" if cell.value else "0"
                    c_tags.append(f'<c r="{ref}"{s_attr} t="b"><v>{b_val}</v></c>')
                elif isinstance(cell.value, (int, float)):
                    c_tags.append(f'<c r="{ref}"{s_attr}><v>{cell.value}</v></c>')
                else:
                    idx = intern(str(cell.value))
                    c_tags.append(f'<c r="{ref}"{s_attr} t="s"><v>{idx}</v></c>')
            row_xmls.append(f'<row r="{r}"{ht_attr}>' + "".join(c_tags) + "</row>")

        merges_xml = ""
        if sheet.merges:
            m_tags = [
                f'<mergeCell ref="{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"/>'
                for r1, c1, r2, c2 in sheet.merges
            ]
            merges_xml = f'<mergeCells count="{len(m_tags)}">' + "".join(m_tags) + "</mergeCells>"

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
            f"{views_xml}\n"
            '<sheetFormatPr defaultRowHeight="18"/>\n'
            f"{cols_xml}\n"
            "<sheetData>\n" + "\n".join(row_xmls) + "\n</sheetData>\n"
            f"{merges_xml}\n"
            '<pageSetup orientation="landscape" paperSize="9"/>\n'
            "</worksheet>"
        )

    def _build_workbook_xml(self) -> str:
        sheet_tags = []
        for idx, s in enumerate(self.sheets, start=1):
            esc_name = html.escape(s.name, quote=True)
            sheet_tags.append(f'<sheet name="{esc_name}" sheetId="{idx}" r:id="rId{idx}"/>')
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
            "<sheets>" + "".join(sheet_tags) + "</sheets>\n"
            '<calcPr calcId="191029" fullCalcOnLoad="1"/>\n'
            "</workbook>"
        )

    def _build_workbook_rels_xml(self) -> str:
        rels = []
        n = len(self.sheets)
        for idx in range(1, n + 1):
            rels.append(
                f'<Relationship Id="rId{idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
        rels.append(
            f'<Relationship Id="rId{n + 1}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        rels.append(
            f'<Relationship Id="rId{n + 2}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
            'Target="sharedStrings.xml"/>'
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            + "\n".join(rels)
            + "\n</Relationships>"
        )

    @staticmethod
    def _build_root_rels_xml() -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            '  <Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>\n'
            "</Relationships>"
        )

    def _build_content_types_xml(self) -> str:
        overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
        ]
        for idx in range(1, len(self.sheets) + 1):
            overrides.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
            '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.relationships"/>\n'
            '  <Default Extension="xml" ContentType="application/xml"/>\n  '
            + "\n  ".join(overrides)
            + "\n</Types>"
        )
