# -*- coding: utf-8 -*-
"""Surgical Excel (.xlsx) editing helpers.

We intentionally do NOT load/save the workbook with openpyxl, because the
workbook's data-validation dropdowns live in x14 extension blocks that a full
openpyxl round-trip would destroy. Instead we edit only the specific rows we
need to change, leaving every other byte of the file identical.

Supported operations:
  * read table structure + rows of a sheet
  * append a row into a table (fill first fully-empty table row, else extend)
  * append with a red "changed" style (styles.xml string surgery)
  * update specific cells of an existing row (e.g. IP / network columns)
  * delete calcChain (Excel rebuilds it silently)
"""
import copy
import re
import shutil
import time
import xml.etree.ElementTree
import zipfile
from xml.sax.saxutils import escape

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

import os


def _is_number(v):
    try:
        float(v)
        return True
    except (TypeError, ValueError):
        return False


def _dedupe_xf_attrs(styles_xml):
    """Drop repeated attributes inside <xf ...> tags (first one wins).
    Repairs styles.xml written by older versions that duplicated applyFont."""
    def fix(m):
        seen = set()

        def keep(a):
            name = a.group(1)
            if name in seen:
                return ""
            seen.add(name)
            return a.group(0)
        return re.sub(r'\s([\w:]+)="[^"]*"', keep, m.group(0))
    return re.sub(r"<xf\b[^>]*>", fix, styles_xml)


class SheetEditor:
    """Edits one .xlsx file. Read it to self.data = {part: bytes}."""

    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path, "r") as z:
            self.parts = {n: z.read(n) for n in z.namelist()}
        self._map_sheets()
        self._map_tables()
        self.calc_chain_deleted = False

    # ---------------- internal mapping ----------------
    def _map_sheets(self):
        """sheet name -> part name (xl/worksheets/sheetN.xml)"""
        wb = self.parts["xl/workbook.xml"].decode("utf-8")
        rels_xml = self.parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
        rel_map = {}
        for m in re.finditer(r'<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"[^>]*/>', rels_xml):
            rel_map[m.group(1)] = m.group(2)
        self.sheet_map = {}
        for m in re.finditer(
            r'<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb
        ):
            target = rel_map.get(m.group(2), "")
            target = target.replace("worksheets/", "xl/worksheets/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            self.sheet_map[m.group(1)] = {"rels": f"xl/worksheets/_rels/{os.path.basename(target)}.rels",
                                          "xml": target}

    def _map_tables(self):
        """table part name -> displayName, and sheet -> its table part"""
        self.table_map = {}
        for n, data in self.parts.items():
            if re.match(r"xl/tables/table\d+\.xml$", n):
                m = re.search(r'displayName="([^"]+)"', data.decode("utf-8"))
                if m:
                    self.table_map[n] = m.group(1)
        self.sheet_tables = {}   # sheet name -> part name
        for sheet, smeta in self.sheet_map.items():
            rels = self.parts.get(smeta["rels"])
            if not rels:
                continue
            rels_xml = rels.decode("utf-8")
            for m in re.finditer(
                r'Target="\.\./tables/(table\d+\.xml)"', rels_xml
            ):
                part = f"xl/tables/{m.group(1)}"
                if part in self.table_map:
                    self.sheet_tables[sheet] = part
                    break

    # ---------------- table info ----------------
    def table_ref_bytes(self, sheet):
        """Return dict with table position + headers. Handles single-cell refs."""
        part = self.sheet_tables[sheet]
        xml = self.parts[part].decode("utf-8")
        m = re.search(r'<table\b[^>]*ref="([^"]+)"', xml)
        if not m:
            raise ValueError(f"no ref in {part}")
        ref_value = m.group(1)
        if ":" in ref_value:
            c1, c2 = ref_value.split(":")
        else:
            c1 = c2 = ref_value  # header-only table (no data row yet)
        col1m, col2m = re.match(r"([A-Z]+)(\d+)", c1), re.match(r"([A-Z]+)(\d+)", c2)
        headers = [h.group(1) for h in re.finditer(r'<tableColumn[^>]*name="([^"]*)"', xml)]
        return {"part": part, "xml": xml, "ref_value": ref_value,
                "row1": int(col1m.group(2)), "row2": int(col2m.group(2)),
                "col1": col1m.group(1), "col2": col2m.group(1),
                "headers": headers}

    # ---------------- reading rows ----------------
    def read_table_rows(self, sheet):
        """list of dict(header -> value) for the data rows (header row = sheet row 1)."""
        info = self.table_ref_bytes(sheet)
        sheet_xml = self.parts[self.sheet_map[sheet]["xml"]].decode("utf-8")
        # shared strings (read-only usage)
        sst = []
        if "xl/sharedStrings.xml" in self.parts:
            sx = self.parts["xl/sharedStrings.xml"].decode("utf-8")
            for m in re.finditer(r"<si\b.*?(?:</si>|/>)", sx, re.DOTALL):
                texts = re.findall(r"<t(?:\b[^>]*)?>(.*?)</t>", m.group(0), re.DOTALL)
                sst.append("".join(texts) if texts else "")
        col_letters = self._col_range(info["col1"], info["col2"])
        ordered_letters = sorted(col_letters, key=lambda s: (len(s), s))
        header_by_letter = {l: h for h, l in zip(info["headers"], ordered_letters)}
        rows = []
        for rmatch in re.finditer(r'<row\b[^>]*r="(\d+)"[^>]*(?:/>|>(.*?)</row>)', sheet_xml, re.DOTALL):
            r = int(rmatch.group(1))
            if r <= info["row1"] or r > info["row2"]:
                continue
            body = rmatch.group(2) or ""
            vals = {}
            nonempty = 0
            for cm in re.finditer(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", body, re.DOTALL):
                attrs, inner = cm.group(1), cm.group(2) or ""
                cmref = re.search(r'r="([A-Z]+)(\d+)"', attrs)
                if not cmref or cmref.group(1) not in col_letters:
                    continue
                letter = cmref.group(1)
                typ = re.search(r't="([^"]+)"', attrs)
                val = None
                counts_as_data = True
                if typ and typ.group(1) == "s":
                    vm = re.search(r"<v>(\d+)</v>", inner)
                    if vm:
                        val = sst[int(vm.group(1))]
                elif typ and typ.group(1) == "inlineStr":
                    texts = re.findall(r"<t(?:\b[^>]*)?>(.*?)</t>", inner, re.DOTALL)
                    val = "".join(texts)
                elif typ and typ.group(1) == "str":
                    # formula with a string result -> formula marker
                    fm = re.search(r"<f\b[^>]*>(.*?)</f>", inner, re.DOTALL)
                    if fm:
                        val = "=" + fm.group(1)
                        counts_as_data = False
                else:
                    fm = re.search(r"<f\b[^>]*>(.*?)</f>", inner, re.DOTALL)
                    if fm:
                        # formula cell (numeric cached or not) -> formula marker
                        val = "=" + fm.group(1)
                        counts_as_data = False
                    else:
                        vm = re.search(r"<v>([^<]*)</v>", inner)
                        if vm:
                            val = vm.group(1)
                            if _is_number(val):
                                f = float(val)
                                val = int(f) if f == int(f) else f
                if val not in (None, "") and counts_as_data:
                    nonempty += 1
                vals[header_by_letter.get(letter, letter)] = val
            empty = nonempty == 0
            rows.append({"row": r, "values": vals, "empty": empty})
        # map col letter -> header
        return rows, ordered_letters, header_by_letter, info

    @staticmethod
    def _col_range(c1, c2):
        def cnum(s):
            n = 0
            for ch in s:
                n = n * 26 + ord(ch) - 64
            return n

        def lnum(n):
            s = ""
            while n:
                n, r = divmod(n - 1, 26)
                s = chr(65 + r) + s
            return s

        return {lnum(i) for i in range(cnum(c1), cnum(c2) + 1)}

    # ---------------- writing ----------------
    def _cell_xml(self, ref, value, style, col_index):
        s_attr = f' s="{style}"' if style is not None else ""
        if value is None or value == "":
            # still emit the cell with only style to preserve borders/banding
            if style is not None:
                return f'<c r="{ref}"{s_attr}/>'
            return ""
        if isinstance(value, bool):
            return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'
        if isinstance(value, (int, float)):
            return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'
        if isinstance(value, str) and value.startswith("="):
            return f'<c r="{ref}"{s_attr}><f>{escape(value[1:])}</f></c>'
        if isinstance(value, str) and _is_number(value):
            return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'
        return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'

    def _ensure_calcchain_removal(self):
        if "xl/calcChain.xml" in self.parts:
            del self.parts["xl/calcChain.xml"]
            ct = self.parts["[Content_Types].xml"].decode("utf-8")
            ct = re.sub(r'<Override[^>]*calcChain[^>]*/>', '', ct)
            self.parts["[Content_Types].xml"] = ct.encode("utf-8")
            rels = self.parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
            rels = re.sub(r'<Relationship\b[^>]*calcChain[^>]*/>', '', rels)
            self.parts["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
            self.calc_chain_deleted = True

    def _style_for_row(self, sheet, template_row, col_letters):
        """copy style indices from an existing row, per column."""
        sheet_xml = self.parts[self.sheet_map[sheet]["xml"]].decode("utf-8")
        styles = {}
        m = None
        for m in re.finditer(r'<row\b[^>]*r="(\d+)"[^>]*>(.*?)</row>', sheet_xml, re.DOTALL):
            if int(m.group(1)) == template_row:
                break
        if m is None:
            return {c: None for c in col_letters}
        for cm in re.finditer(r"<c\b([^>]*?)/?>", m.group(2)):
            attrs = cm.group(1)
            ref = re.search(r'r="([A-Z]+)\d+"', attrs)
            s = re.search(r' s="(\d+)"', attrs)
            if ref:
                styles[ref.group(1)] = int(s.group(1)) if s else None
        return styles

    # ---------------- red / blue style ----------------
    def _variant_style(self, base_style, fill_rgb, font_color, bold):
        """append a variant of base_style (new fill+font) to styles.xml, return index."""
        sx = self.parts["xl/styles.xml"].decode("utf-8")

        fills = re.search(r"<fills\b[^>]*>(.*?)</fills>", sx, re.DOTALL)
        fonts = re.search(r"<fonts\b[^>]*>(.*?)</fonts>", sx, re.DOTALL)
        xfs = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", sx, re.DOTALL)
        if not (fills and fonts and xfs):
            return base_style
        fill_count = len(re.findall(r"<fill\b", fills.group(1)))
        font_count = len(re.findall(r"<font\b", fonts.group(1)))
        xf_list = re.findall(r"<xf\b[^>]*(?:/>|>.*?</xf>)", xfs.group(1), re.DOTALL)
        try:
            base_xf = xf_list[base_style] if base_style is not None and base_style < len(xf_list) else \
                xf_list[0]
        except IndexError:
            return base_style

        sx_new = sx
        sx_new = sx_new.replace("</fills>",
            '<fill><patternFill patternType="solid">'
            '<fgColor rgb="%s"/><bgColor indexed="64"/></patternFill></fill></fills>' % fill_rgb)
        btag = "<b/>" if bold else ""
        sx_new = sx_new.replace("</fonts>",
            '<font>%s<color rgb="%s"/><name val="Calibri"/><family val="2"/>'
            '<scheme val="minor"/></font></fonts>' % (btag, font_color))

        new_xf = base_xf
        # strip any existing fill/font refs AND their apply flags (re-adding
        # applyFill/applyFont while the base already had them made a duplicate
        # attribute = invalid XML, which Excel offers to "repair"), then point
        # them at our variants
        new_xf = re.sub(r'\s(?:fillId|fontId|applyFill|applyFont)="[^"]*"', '', new_xf)
        new_xf = re.sub(r'(<xf\b)',
                        r'\1 fillId="%d" fontId="%d" applyFill="1" applyFont="1"' % (fill_count, font_count),
                        new_xf, count=1)
        xf_index = len(re.findall(r"<xf\b", xfs.group(1)))
        sx_new = sx_new.replace("</cellXfs>", new_xf + "</cellXfs>")
        self.parts["xl/styles.xml"] = _dedupe_xf_attrs(sx_new).encode("utf-8")
        return xf_index

    def _get_red_style(self, base_style):
        return self._variant_style(base_style, "FFFFC7CE", "FF9C0006", True)

    def _get_blue_style(self, base_style):
        return self._variant_style(base_style, "FFDDEBF7", "FF1F4E79", False)

    # ---------------- list sheet ----------------
    def append_list_cell(self, col, value):
        """Append one value cell to the List sheet's column `col` (plain cell,
        no style like the other data cells). Extends dropdown sources."""
        part = self.sheet_map["List"]["xml"]
        x = self.parts[part].decode("utf-8")
        rows = [int(m.group(1)) for m in re.finditer(r'<row\b[^>]*r="(\d+)"', x)]
        nr = (max(rows) + 1) if rows else 2
        cell = self._cell_xml(f"{col}{nr}", value, None, 0)
        if not cell:
            return
        x = x[:x.find("</sheetData>")] + '<row r="%d">%s</row>' % (nr, cell) + x[x.find("</sheetData>"):]
        self.parts[part] = x.encode("utf-8")

    # ---------------- append ----------------
    def append_rows(self, sheet, rows, red_row_indexes=(), formulas_by_header=None,
                    red_headers_by_index=None, blue_row_indexes=()):
        """rows: list of dict(header -> value). Appends to the sheet's table.
        red_row_indexes: indexes (into rows) that get the red style.
        red_headers_by_index: dict(index -> set of headers to paint red);
        when given for a row index, ONLY those columns are painted red
        (otherwise the whole row is).
        formulas_by_header: dict(header -> callable(row_number)->formula) like Lookup.
        Returns list of sheet row numbers written."""
        info = self.table_ref_bytes(sheet)
        part = info["part"]
        table_xml = info["xml"]
        all_rows, col_letters, header_by_letter, _ = self.read_table_rows(sheet)
        ordered = sorted(set(col_letters) | set(header_by_letter),
                         key=lambda s: (len(s), s))
        letter_by_header = {h: l for l, h in header_by_letter.items()}
        for i, h in enumerate(info["headers"]):  # fill in blank-row letters too
            if h not in letter_by_header and i < len(ordered):
                letter_by_header[h] = ordered[i]
        letters = [letter_by_header.get(h) for h in info["headers"]]

        # find first fully empty data row inside table
        target_row = None
        for rd in all_rows:
            if rd["empty"]:
                target_row = rd["row"]
                break
        extend = target_row is None
        if target_row is None:
            target_row = info["row2"] + 1

        # template row = last non-empty row (for styles + row height)
        template_row = None
        for rd in reversed(all_rows):
            if not rd["empty"]:
                template_row = rd["row"]
                break
        template_row = template_row or info["row1"]

        # formulas snapshot: grab <f> of each column from the last non-empty row;
        # new rows inherit the formulas (e.g. the Lookup XLOOKUP column), shifted
        formulas = {}
        sheet_xml = self.parts[self.sheet_map[sheet]["xml"]].decode("utf-8")
        last_row_xml = None
        for m in re.finditer(r'<row\b[^>]*r="(\d+)"[^>]*>(.*?)</row>', sheet_xml, re.DOTALL):
            if int(m.group(1)) == template_row:
                last_row_xml = m.group(2)
                break
        if last_row_xml:
            for cm in re.finditer(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", last_row_xml, re.DOTALL):
                attrs, inner = cm.group(1), cm.group(2) or ""
                ref = re.search(r'r="([A-Z]+)\d+"', attrs)
                fm = re.search(r"<f\b[^>]*>(.*?)</f>", inner, re.DOTALL)
                if fm and ref and ref.group(1) not in formulas:
                    formulas[ref.group(1)] = fm.group(1)

        # red styles per column (apply once per red row, reuse indices)
        red_cache = {}
        red_styles = {}
        base_styles = self._style_for_row(sheet, template_row, set(letters))
        red_headers_by_index = red_headers_by_index or {}
        for ri in red_row_indexes:
            only = red_headers_by_index.get(ri)  # None/absent -> whole row
            for li, l in enumerate(letters):
                if only is not None and info["headers"][li] not in only:
                    continue
                base = base_styles.get(l)
                if base not in red_cache:
                    red_cache[base] = self._get_red_style(base)
                red_styles[(ri, l)] = red_cache[base]

        # light blue for program-added rows (red takes priority per cell)
        blue_cache = {}
        blue_styles = {}
        for ri in blue_row_indexes:
            if ri in red_row_indexes:
                continue  # fully-red rows don't get blue anywhere
            for l in letters:
                base = base_styles.get(l)
                if base not in blue_cache:
                    blue_cache[base] = self._get_blue_style(base)
                blue_styles[(ri, l)] = blue_cache[base]

        delta = target_row - template_row
        written = []
        current = target_row
        sheet_xml = self.parts[self.sheet_map[sheet]["xml"]].decode("utf-8")

        for ri, values in enumerate(rows):
            r = current
            row_cells = []
            for li, l in enumerate(letters):
                if l is None:
                    continue
                header = info["headers"][li]
                val = values.get(header)
                formula_tpl = formulas.get(l)
                if formula_tpl and (val is None or val == ""):
                    # inherit the row formula (shifted to the new row)
                    f2 = self._shift_formula_rows(formula_tpl, delta)
                    val = "=" + f2
                red_style = red_styles.get((ri, l))
                style = red_style if red_style is not None else blue_styles.get((ri, l))
                if style is None:
                    style = base_styles.get(l)
                row_cells.append(self._cell_xml(f"{l}{r}", val, style, li))
            row_xml = '<row r="%d" ht="%s" customHeight="1">%s</row>' % (
                r, "18.5", "".join(row_cells))
            # replace existing empty row element or insert
            pat = re.compile(r'(<row\b[^>]*r="%d"[^>]*)(?:/>|>.*?</row>)' % r, re.DOTALL)
            if pat.search(sheet_xml):
                sheet_xml = pat.sub(lambda m: row_xml, sheet_xml, count=1)
            else:
                idx = sheet_xml.find("</sheetData>")
                sheet_xml = sheet_xml[:idx] + row_xml + sheet_xml[idx:]
            written.append(r)
            current += 1
        # update dimension + table ref if extending
        dim = re.search(r'<dimension ref="([^"]+)"/>', sheet_xml)
        if dim and extend:
            newdim = self._expand_ref(dim.group(1), rows_n=len(rows))
            sheet_xml = sheet_xml.replace(dim.group(0), f'<dimension ref="{newdim}"/>', 1)
        self.parts[self.sheet_map[sheet]["xml"]] = sheet_xml.encode("utf-8")

        if extend:
            new_ref = f'{info["col1"]}{info["row1"]}:{info["col2"]}{info["row2"] + len(rows)}'
            table_xml = table_xml.replace(f'ref="{info["ref_value"]}"', f'ref="{new_ref}"', 1)
            self.parts[part] = table_xml.encode("utf-8")

        self._ensure_calcchain_removal()
        self.last_written = written
        return written

    @staticmethod
    def _shift_formula_rows(formula, delta):
        if delta == 0:
            return formula
        def rep(m):
            col, row = m.group(1), int(m.group(2))
            return f"{col}{row + delta}"
        return re.sub(r'(?<![\$A-Za-z0-9_])([A-Z]{1,3})(\d+)\b(?!["!])', rep, formula)

    @staticmethod
    def _expand_ref(ref, rows_n=1):
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
        return f"{m.group(1)}{m.group(2)}:{m.group(3)}{int(m.group(4)) + rows_n}"

    # ---------------- update existing cells ----------------
    def update_cells(self, sheet, row, values, red=False):
        """Set values for cells in a given sheet row. Values: header->value."""
        info = self.table_ref_bytes(sheet)
        sheet_xml = self.parts[self.sheet_map[sheet]["xml"]].decode("utf-8")
        all_rows, col_letters, header_by_letter, _ = self.read_table_rows(sheet)
        template_row = None
        for rd in all_rows:
            if not rd["empty"]:
                template_row = rd["row"]
                break
        template_row = template_row or info["row1"]
        base_styles = self._style_for_row(sheet, template_row,
                                          set(header_by_letter))

        mrow = re.compile(r'<row\b[^>]*r="%d"[^>]*>(.*?)</row>' % row, re.DOTALL)
        m = mrow.search(sheet_xml)
        if not m:
            raise ValueError(f"row {row} not found in {sheet}")

        new_body = m.group(1)
        for header, val in values.items():
            letter = header_by_letter.get(header)
            if not letter:
                continue
            style = None
            cs = re.compile(r'<c\b([^>]*r="%s%d"[^>]*?)(?:/>|>(.*?)</c>)' % (letter, row), re.DOTALL)
            cm = cs.search(new_body)
            if cm:
                # preserve existing style
                sm = re.search(r' s="(\d+)"', cm.group(1))
                style = int(sm.group(1)) if sm else base_styles.get(letter)
                # remove existing cell, and append new one at end of row
                new_body = cs.sub("", new_body, count=1)
            if red:
                style = self._get_red_style(base_styles.get(letter))
            new_cell = self._cell_xml(f"{letter}{row}", val, style, 0)
            new_body = new_body + new_cell
        sheet_xml = sheet_xml[:m.start(1)] + new_body + sheet_xml[m.end(1):]
        self.parts[self.sheet_map[sheet]["xml"]] = sheet_xml.encode("utf-8")
        self._ensure_calcchain_removal()

    # ---------------- save ----------------
    def save(self, path=None):
        out = path or self.path
        tmp = out + ".tmp_%d" % int(time.time() * 1000)
        try:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
                for name, data in self.parts.items():
                    z.writestr(name, data)
            # antivirus/Excel may hold the target for a moment right after a
            # previous write — retry a few times before giving up
            for attempt in range(12):
                try:
                    os.replace(tmp, out)
                    break
                except PermissionError:
                    if attempt == 11:
                        raise
                    time.sleep(0.75)
        except OSError:
            # target locked (e.g. open in Excel) — don't leave the tmp behind
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            raise
        return out
